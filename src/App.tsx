import { useCallback, useEffect, useRef, useState } from 'react';
import mammoth from 'mammoth';
import {
  Download,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Home,
  Moon,
  Presentation,
  Save,
  Sun,
  WifiOff,
} from 'lucide-react';
import { ExcelEditor } from './components/ExcelEditor';
import { HomeView } from './components/HomeView';
import { InstallModal } from './components/InstallModal';
import { PdfImageViewer } from './components/PdfImageViewer';
import { SlidesEditor } from './components/SlidesEditor';
import { ToastList, type ToastItem } from './components/Toast';
import { WordEditor } from './components/WordEditor';
import { useOnlineStatus, usePWAInstall } from './hooks/usePWAInstall';
import type { AppView, OfficeDocument, PresentationData, WorkbookData } from './types/office';
import { createEmptyWorkbook, parseWorkbookBuffer } from './utils/excelEngine';
import { parsePptxBuffer } from './utils/pptxParser';
import {
  SAMPLE_OFFICIAL_LETTER_HTML,
  SAMPLE_REPORT_HTML,
  createDefaultDocuments,
  createSampleBudgetWorkbook,
  createSamplePresentation,
  deleteStoredDocument,
  listStoredDocuments,
  saveStoredDocument,
} from './utils/storage';

const APP_ACCENT: Record<AppView, string> = {
  home: '#185ABD',
  word: '#185ABD',
  excel: '#107C41',
  ppt: '#C43E1C',
  pdf: '#B91C1C',
  image: '#334155',
};

export default function App() {
  const [view, setView] = useState<AppView>('home');
  const [documents, setDocuments] = useState<OfficeDocument[]>([]);
  const [activeDoc, setActiveDoc] = useState<OfficeDocument | null>(null);
  const [isDark, setIsDark] = useState(() => {
    try {
      return localStorage.getItem('khmer_office_theme') === 'dark';
    } catch {
      return false;
    }
  });
  const [installOpen, setInstallOpen] = useState(false);
  const [draggingFile, setDraggingFile] = useState(false);
  const [toasts, setToasts] = useState<ToastItem[]>([]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const toastSeqRef = useRef(0);
  const saveTimerRef = useRef<number | null>(null);

  const isOnline = useOnlineStatus();
  const { isInstallable, isInstalled, install } = usePWAInstall();

  const notify = useCallback((message: string, tone: 'info' | 'success' | 'error' = 'info') => {
    const id = ++toastSeqRef.current;
    setToasts((prev) => [...prev.slice(-2), { id, message, tone }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3200);
  }, []);

  // Load persisted docs from IndexedDB (seed samples on first run)
  useEffect(() => {
    listStoredDocuments().then(async (stored) => {
      if (stored.length > 0) {
        setDocuments(stored);
      } else {
        const defaults = createDefaultDocuments();
        setDocuments(defaults);
        for (const d of defaults) {
          await saveStoredDocument(d);
        }
      }
    });
  }, []);

  // Sync dark mode class on <html>
  useEffect(() => {
    document.documentElement.classList.toggle('dark', isDark);
    try {
      localStorage.setItem('khmer_office_theme', isDark ? 'dark' : 'light');
    } catch {
      // Ignore
    }
  }, [isDark]);

  // Debounced auto-save to IndexedDB whenever activeDoc changes
  const persistDoc = useCallback((doc: OfficeDocument, immediate = false) => {
    setDocuments((prev) => {
      const exists = prev.some((d) => d.id === doc.id);
      const next = exists ? prev.map((d) => (d.id === doc.id ? doc : d)) : [doc, ...prev];
      next.sort((a, b) => b.updatedAt - a.updatedAt);
      return next;
    });
    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    if (immediate) {
      saveStoredDocument(doc);
    } else {
      saveTimerRef.current = window.setTimeout(() => {
        saveStoredDocument(doc);
      }, 450);
    }
  }, []);

  const openDocument = (doc: OfficeDocument) => {
    setActiveDoc(doc);
    setView(doc.kind);
  };

  const handleSaveManual = () => {
    if (!activeDoc) return;
    const updated = { ...activeDoc, updatedAt: Date.now() };
    setActiveDoc(updated);
    persistDoc(updated, true);
    notify('បានរក្សាទុកក្នុងឧបករណ៍រួចរាល់', 'success');
  };

  const handleCreateNew = (kind: 'word' | 'excel' | 'ppt') => {
    const id = `${kind}-${Date.now()}`;
    let doc: OfficeDocument;
    if (kind === 'word') {
      doc = {
        id,
        kind: 'word',
        title: 'ឯកសារថ្មី',
        updatedAt: Date.now(),
        wordHtml: '<p>ចាប់ផ្តើមសរសេរអត្ថបទនៅទីនេះ...</p>',
        wordMode: 'editable',
      };
    } else if (kind === 'excel') {
      doc = {
        id,
        kind: 'excel',
        title: 'តារាងបញ្ជីថ្មី',
        updatedAt: Date.now(),
        workbook: createEmptyWorkbook(),
      };
    } else {
      doc = {
        id,
        kind: 'ppt',
        title: 'បទបង្ហាញថ្មី',
        updatedAt: Date.now(),
        presentation: {
          widthPx: 960,
          heightPx: 540,
          slides: [
            {
              id: 'slide-1',
              background: 'linear-gradient(135deg, #0F2C59 0%, #185ABD 100%)',
              elements: [
                {
                  id: 't-1',
                  kind: 'text',
                  x: 8,
                  y: 30,
                  w: 84,
                  h: 22,
                  text: 'ចំណងជើងបទបង្ហាញ',
                  fontSize: 44,
                  bold: true,
                  color: '#FFFFFF',
                  align: 'left',
                },
                {
                  id: 't-2',
                  kind: 'text',
                  x: 8,
                  y: 54,
                  w: 80,
                  h: 18,
                  text: 'សេចក្តីអធិប្បាយខ្លីៗនៅទីនេះ',
                  fontSize: 22,
                  color: '#DBEAFE',
                  align: 'left',
                },
              ],
            },
          ],
        },
      };
    }
    setActiveDoc(doc);
    persistDoc(doc, true);
    setView(kind);
    notify('បានបង្កើតឯកសារថ្មី', 'success');
  };

  const handleLoadTemplate = (templateId: 'official_letter' | 'report' | 'budget' | 'project_deck') => {
    const id = `tpl-${templateId}-${Date.now()}`;
    let doc: OfficeDocument;
    if (templateId === 'official_letter') {
      doc = {
        id,
        kind: 'word',
        title: 'លិខិតរដ្ឋបាល',
        updatedAt: Date.now(),
        wordHtml: SAMPLE_OFFICIAL_LETTER_HTML,
        wordMode: 'editable',
      };
    } else if (templateId === 'report') {
      doc = {
        id,
        kind: 'word',
        title: 'របាយការណ៍ប្រចាំខែ',
        updatedAt: Date.now(),
        wordHtml: SAMPLE_REPORT_HTML,
        wordMode: 'editable',
      };
    } else if (templateId === 'budget') {
      doc = {
        id,
        kind: 'excel',
        title: 'តារាងចំណូលចំណាយប្រចាំខែ',
        updatedAt: Date.now(),
        workbook: createSampleBudgetWorkbook(),
      };
    } else {
      doc = {
        id,
        kind: 'ppt',
        title: 'បទបង្ហាញគម្រោង',
        updatedAt: Date.now(),
        presentation: createSamplePresentation(),
      };
    }
    setActiveDoc(doc);
    persistDoc(doc, true);
    setView(doc.kind);
  };

  const handleDeleteDoc = async (id: string) => {
    setDocuments((prev) => prev.filter((d) => d.id !== id));
    await deleteStoredDocument(id);
    if (activeDoc?.id === id) {
      setActiveDoc(null);
      setView('home');
    }
    notify('បានលុបឯកសារ', 'info');
  };

  // Universal High-Fidelity File Importer
  const handleImportFile = async (file: File | undefined) => {
    if (!file) return;
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    const baseTitle = file.name.replace(/\.[^/.]+$/, '');
    notify(`កំពុងអាន "${file.name}"...`, 'info');

    try {
      // 1. Word (.docx) -> Dual-engine: docx-preview faithful binary + mammoth editable HTML
      if (ext === 'docx') {
        const buffer = await file.arrayBuffer();
        let cleanHtml = '';
        try {
          const res = await mammoth.convertToHtml({ arrayBuffer: buffer.slice(0) });
          cleanHtml = res.value || '';
        } catch {
          cleanHtml = '';
        }
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'word',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          binaryData: buffer,
          wordHtml: cleanHtml,
          wordMode: 'faithful',
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        notify('បានបើក .docx ដោយរក្សាទម្រង់ដើម', 'success');
        return;
      }

      // 2. Excel / Spreadsheets (.xlsx, .xls, .xlsm, .ods, .csv, .tsv)
      if (['xlsx', 'xls', 'xlsm', 'ods', 'csv', 'tsv'].includes(ext)) {
        const buffer = await file.arrayBuffer();
        const workbook = await parseWorkbookBuffer(buffer, ext);
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'excel',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          workbook,
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        if (workbook.macros?.hasMacros) {
          const modCount = workbook.macros.modules.length;
          notify(
            `បានបើក .XLSM (${workbook.sheets.length} សន្លឹក) · រកឃើញ VBA Macro (${modCount} ម៉ូឌុល) និងរក្សាទុកពេលនាំចេញ`,
            'success'
          );
        } else {
          notify(`បានបើកតារាង ${workbook.sheets.length} សន្លឹក ជាមួយរូបមន្ត Excel 2026`, 'success');
        }
        return;
      }

      // 3. PowerPoint (.pptx) -> Real XML slide parser (positions, colors, images, tables, notes)
      if (ext === 'pptx') {
        const buffer = await file.arrayBuffer();
        const presentation = await parsePptxBuffer(buffer);
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'ppt',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          presentation,
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        notify(`បានបើកបទបង្ហាញ ${presentation.slides.length} ស្លាយ`, 'success');
        return;
      }

      // 4. PDF -> Cross-platform pdf.js crisp canvas viewer + search + signature stamps
      if (ext === 'pdf') {
        const buffer = await file.arrayBuffer();
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'pdf',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          binaryData: buffer,
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        notify('បានបើកឯកសារ PDF ទម្រង់ដើម', 'success');
        return;
      }

      // 5. Images
      if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'svg'].includes(ext)) {
        const dataUrl = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(String(reader.result));
          reader.onerror = () => reject(reader.error);
          reader.readAsDataURL(file);
        });
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'image',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          imageDataUrl: dataUrl,
          mimeType: file.type,
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        notify('បានបើករូបភាពទម្រង់ដើម', 'success');
        return;
      }

      // 6. HTML / TXT / legacy .doc
      if (['html', 'htm', 'txt', 'doc', 'md'].includes(ext)) {
        const text = await file.text();
        const html =
          ext === 'txt' || ext === 'md'
            ? `<p>${text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br/>')}</p>`
            : text;
        const doc: OfficeDocument = {
          id: `imp-${Date.now()}`,
          kind: 'word',
          title: baseTitle,
          fileName: file.name,
          updatedAt: Date.now(),
          wordHtml: html,
          wordMode: 'editable',
          sizeBytes: file.size,
        };
        openDocument(doc);
        persistDoc(doc, true);
        notify('បានបើកឯកសារអត្ថបទ', 'success');
        return;
      }

      notify('សូមជ្រើសឯកសារ .docx, .xlsx, .csv, .pptx, .pdf, .html ឬរូបភាព', 'info');
    } catch (err) {
      console.error('Import error:', err);
      notify('មិនអាចអានឯកសារនេះបានទេ។ សូមពិនិត្យទម្រង់ឯកសារម្តងទៀត។', 'error');
    }
  };

  // Drag & Drop handlers
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    if (!draggingFile) setDraggingFile(true);
  };
  const handleDragLeave = (e: React.DragEvent) => {
    if (e.currentTarget.contains(e.relatedTarget as Node)) return;
    setDraggingFile(false);
  };
  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDraggingFile(false);
    const file = e.dataTransfer.files?.[0];
    if (file) handleImportFile(file);
  };

  const navItems: { id: AppView; label: string; icon: typeof Home; color: string }[] = [
    { id: 'home', label: 'ដើម', icon: Home, color: 'text-[#185ABD] dark:text-[#60A5FA]' },
    { id: 'word', label: 'Word', icon: FileText, color: 'text-[#185ABD] dark:text-[#60A5FA]' },
    { id: 'excel', label: 'Excel', icon: FileSpreadsheet, color: 'text-[#107C41] dark:text-[#34D399]' },
    { id: 'ppt', label: 'Slides', icon: Presentation, color: 'text-[#C43E1C] dark:text-[#FB923C]' },
  ];

  const handleNavClick = (target: AppView) => {
    if (target === 'home') {
      setView('home');
      return;
    }
    if (activeDoc && activeDoc.kind === target) {
      setView(target);
      return;
    }
    const latest = documents.find((d) => d.kind === target);
    if (latest) {
      openDocument(latest);
    } else if (target === 'word' || target === 'excel' || target === 'ppt') {
      handleCreateNew(target);
    }
  };

  return (
    <div
      className="h-screen flex flex-col overflow-hidden bg-[#F4F5F7] dark:bg-[#111318] text-slate-900 dark:text-slate-100"
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      {/* Top Bar */}
      <header
        className="no-print h-12 px-3 sm:px-4 flex items-center justify-between gap-4 border-b border-black/10 text-white shrink-0 z-30 transition-colors"
        style={{ backgroundColor: APP_ACCENT[view] }}
      >
        {/* Left: Brand Wordmark / Editable active document title */}
        <div className="flex items-center gap-3 min-w-0">
          <button
            onClick={() => setView('home')}
            className="text-sm font-bold tracking-tight whitespace-nowrap shrink-0 hover:opacity-90 cursor-pointer"
          >
            ខ្មែរ Office 2026
          </button>
          {view !== 'home' && activeDoc && (
            <>
              <span className="text-white/40 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <input
                type="text"
                value={activeDoc.title}
                onChange={(e) => {
                  const updated = { ...activeDoc, title: e.target.value, updatedAt: Date.now() };
                  setActiveDoc(updated);
                  persistDoc(updated);
                }}
                aria-label="ឈ្មោះឯកសារ"
                className="hidden sm:block text-xs font-medium bg-transparent border-b border-transparent hover:border-white/40 focus:border-white outline-none text-white/95 w-48 lg:w-72 truncate"
              />
            </>
          )}
        </div>

        {/* Right: Clean Functional Controls */}
        <div className="flex items-center gap-1.5 shrink-0">
          <button
            onClick={() => fileInputRef.current?.click()}
            className="h-8 px-2.5 rounded-md bg-white/15 hover:bg-white/25 text-xs font-medium inline-flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            title="បើកឯកសារ"
          >
            <FolderOpen className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">បើក</span>
          </button>

          {view !== 'home' && activeDoc && (view === 'word' || view === 'excel' || view === 'ppt') && (
            <button
              onClick={handleSaveManual}
              className="h-8 px-2.5 rounded-md bg-white/15 hover:bg-white/25 text-xs font-medium inline-flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              title="រក្សាទុក"
            >
              <Save className="w-3.5 h-3.5" />
              <span className="hidden md:inline">រក្សាទុក</span>
            </button>
          )}

          {!isInstalled && (
            <button
              onClick={() => setInstallOpen(true)}
              className="h-8 px-2.5 rounded-md bg-white text-slate-900 hover:bg-slate-100 text-xs font-semibold inline-flex items-center gap-1.5 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              title="ដំឡើងកម្មវិធីលើទូរសព្ទ"
            >
              <Download className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">ដំឡើងកម្មវិធី</span>
            </button>
          )}

          <button
            onClick={() => setIsDark((d) => !d)}
            className="h-8 w-8 rounded-md hover:bg-white/20 flex items-center justify-center transition-colors shrink-0 cursor-pointer"
            title="ប្តូរពន្លឺ ងងឹត/ភ្លឺ"
            aria-label="ប្តូរពន្លឺ"
          >
            {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
        </div>
      </header>

      {/* Body Layout */}
      <div className="flex-1 flex overflow-hidden relative">
        {/* Desktop App Switcher Rail */}
        <aside className="no-print hidden md:flex flex-col items-center w-16 bg-white dark:bg-[#1A1E25] border-r border-slate-200 dark:border-slate-800 py-3 gap-1.5 shrink-0">
          {navItems.map((item) => {
            const Icon = item.icon;
            const active = view === item.id;
            return (
              <button
                key={item.id}
                onClick={() => handleNavClick(item.id)}
                className={`w-12 h-12 rounded-xl flex flex-col items-center justify-center gap-0.5 transition-colors cursor-pointer ${
                  active
                    ? 'bg-slate-100 dark:bg-slate-800 font-semibold ' + item.color
                    : 'text-slate-500 dark:text-slate-400 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                }`}
              >
                <Icon className="w-4 h-4" />
                <span className="text-[10px] leading-tight">{item.label}</span>
              </button>
            );
          })}
        </aside>

        {/* Active Workspace */}
        <main className="flex-1 flex flex-col overflow-hidden pb-14 md:pb-0">
          {view === 'home' && (
            <HomeView
              documents={documents}
              onOpenFile={() => fileInputRef.current?.click()}
              onCreateNew={handleCreateNew}
              onLoadTemplate={handleLoadTemplate}
              onOpenDoc={openDocument}
              onDeleteDoc={handleDeleteDoc}
            />
          )}

          {view === 'word' && activeDoc && (
            <WordEditor
              docId={activeDoc.id}
              title={activeDoc.title}
              initialHtml={activeDoc.wordHtml || ''}
              binaryData={activeDoc.binaryData}
              initialMode={activeDoc.wordMode || (activeDoc.binaryData ? 'faithful' : 'editable')}
              onChangeHtml={(html) => {
                const updated = { ...activeDoc, wordHtml: html, updatedAt: Date.now() };
                setActiveDoc(updated);
                persistDoc(updated);
              }}
              onSwitchMode={(mode) => {
                const updated = { ...activeDoc, wordMode: mode };
                setActiveDoc(updated);
                persistDoc(updated, true);
              }}
              onNotify={notify}
            />
          )}

          {view === 'excel' && activeDoc && activeDoc.workbook && (
            <ExcelEditor
              title={activeDoc.title}
              workbook={activeDoc.workbook}
              onChangeWorkbook={(wb: WorkbookData) => {
                const updated = { ...activeDoc, workbook: wb, updatedAt: Date.now() };
                setActiveDoc(updated);
                persistDoc(updated);
              }}
              onNotify={notify}
            />
          )}

          {view === 'ppt' && activeDoc && activeDoc.presentation && (
            <SlidesEditor
              title={activeDoc.title}
              presentation={activeDoc.presentation}
              onChangePresentation={(pres: PresentationData) => {
                const updated = { ...activeDoc, presentation: pres, updatedAt: Date.now() };
                setActiveDoc(updated);
                persistDoc(updated);
              }}
              onNotify={notify}
            />
          )}

          {(view === 'pdf' || view === 'image') && activeDoc && (
            <PdfImageViewer
              mode={view}
              fileName={activeDoc.fileName || activeDoc.title}
              binaryData={activeDoc.binaryData}
              imageDataUrl={activeDoc.imageDataUrl}
              onNotify={notify}
            />
          )}
        </main>
      </div>

      {/* Mobile Bottom Navigation */}
      <nav className="no-print md:hidden fixed bottom-0 left-0 right-0 h-14 bg-white dark:bg-[#1A1E25] border-t border-slate-200 dark:border-slate-800 flex items-center justify-around z-30">
        {navItems.map((item) => {
          const Icon = item.icon;
          const active = view === item.id;
          return (
            <button
              key={item.id}
              onClick={() => handleNavClick(item.id)}
              className={`flex flex-col items-center justify-center gap-0.5 px-3 py-1 cursor-pointer ${
                active ? item.color + ' font-semibold' : 'text-slate-500 dark:text-slate-400'
              }`}
            >
              <Icon className="w-4 h-4" />
              <span className="text-[10px]">{item.label}</span>
            </button>
          );
        })}
        <button
          onClick={() => fileInputRef.current?.click()}
          className="flex flex-col items-center justify-center gap-0.5 px-3 py-1 text-slate-500 dark:text-slate-400 cursor-pointer"
        >
          <FolderOpen className="w-4 h-4" />
          <span className="text-[10px]">បើក</span>
        </button>
      </nav>

      {/* Drag-and-Drop Overlay */}
      {draggingFile && (
        <div className="no-print fixed inset-0 z-[80] bg-[#185ABD]/90 text-white flex flex-col items-center justify-center gap-3 pointer-events-none">
          <FolderOpen className="w-12 h-12" />
          <p className="text-lg font-semibold">ទម្លាក់ឯកសារនៅទីនេះដើម្បីបើក</p>
          <p className="text-xs text-white/80">.docx · .xlsx · .xlsm · .csv · .pptx · .pdf · រូបភាព</p>
        </div>
      )}

      {/* Offline Banner */}
      {!isOnline && (
        <div className="no-print fixed bottom-16 md:bottom-4 left-4 z-40 px-3 py-1.5 rounded-lg bg-amber-600 text-white text-xs font-medium shadow-lg flex items-center gap-2">
          <WifiOff className="w-3.5 h-3.5" />
          <span>កំពុងដំណើរការក្រៅបណ្តាញ (Offline)</span>
        </div>
      )}

      {/* Hidden Universal File Input */}
      <input
        ref={fileInputRef}
        type="file"
        className="hidden"
        accept=".docx,.doc,.xlsx,.xls,.xlsm,.ods,.csv,.tsv,.pptx,.pdf,.html,.htm,.txt,.md,.png,.jpg,.jpeg,.webp,.gif,.svg"
        onChange={(e) => {
          handleImportFile(e.target.files?.[0]);
          e.target.value = '';
        }}
      />

      <InstallModal
        open={installOpen}
        onClose={() => setInstallOpen(false)}
        isInstallable={isInstallable}
        isInstalled={isInstalled}
        onInstall={install}
      />

      <ToastList toasts={toasts} />
    </div>
  );
}
