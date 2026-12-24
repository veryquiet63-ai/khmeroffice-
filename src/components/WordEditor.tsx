import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  Download,
  Eye,
  FileEdit,
  Image as ImageIcon,
  Indent,
  Italic,
  Link as LinkIcon,
  List,
  ListOrdered,
  Minus,
  Outdent,
  PenLine,
  Printer,
  Redo2,
  Search,
  Strikethrough,
  Table as TableIcon,
  Underline,
  Undo2,
  X,
} from 'lucide-react';
import { SignatureModal } from './SignatureModal';

interface WordEditorProps {
  docId: string;
  title: string;
  initialHtml: string;
  binaryData?: ArrayBuffer;
  initialMode: 'faithful' | 'editable';
  onChangeHtml: (html: string) => void;
  onSwitchMode: (mode: 'faithful' | 'editable') => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

type WordTab = 'home' | 'insert' | 'layout';

const KHMER_FONTS = [
  'Kantumruy Pro',
  'Noto Sans Khmer',
  'Battambang',
  'Hanuman',
  'Moul',
  'Siemreap',
  'Times New Roman',
  'Arial',
];

export function WordEditor({
  docId,
  title,
  initialHtml,
  binaryData,
  initialMode,
  onChangeHtml,
  onSwitchMode,
  onNotify,
}: WordEditorProps) {
  const editorRef = useRef<HTMLDivElement | null>(null);
  const faithfulRef = useRef<HTMLDivElement | null>(null);
  const fileImgRef = useRef<HTMLInputElement | null>(null);

  const [tab, setTab] = useState<WordTab>('home');
  const [zoom, setZoom] = useState(100);
  const [margins, setMargins] = useState('20mm 18mm');
  const [lineHeight, setLineHeight] = useState('1.75');
  const [pageBg, setPageBg] = useState('#FFFFFF');
  const [landscape, setLandscape] = useState(false);
  const [sigOpen, setSigOpen] = useState(false);
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [stats, setStats] = useState({ words: 0, chars: 0, pages: 1 });
  const [renderError, setRenderError] = useState<string | null>(null);
  const [rendering, setRendering] = useState(false);
  const [faithfulEditable, setFaithfulEditable] = useState(true);

  const hasBinaryDocx = Boolean(binaryData && binaryData.byteLength > 0);
  const activeMode = hasBinaryDocx ? initialMode : 'editable';

  // Render original .docx with docx-preview for near-100% Word layout fidelity
  useEffect(() => {
    if (activeMode !== 'faithful' || !binaryData || !faithfulRef.current) return;
    let cancelled = false;
    setRendering(true);
    setRenderError(null);
    faithfulRef.current.innerHTML = '';

    renderAsync(binaryData.slice(0), faithfulRef.current, undefined, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      experimental: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
    })
      .then(() => {
        if (cancelled || !faithfulRef.current) return;
        const sections = faithfulRef.current.querySelectorAll('section.docx');
        sections.forEach((sec) => {
          sec.setAttribute('contenteditable', faithfulEditable ? 'true' : 'false');
        });
        updateStatsFromElement(faithfulRef.current);
      })
      .catch((err) => {
        if (!cancelled) {
          console.error('docx-preview render error:', err);
          setRenderError('មិនអាចបង្ហាញទម្រង់ដើមនៃឯកសារនេះបានទេ។ សូមប្តូរទៅ «កែប្រែ HTML»។');
        }
      })
      .finally(() => {
        if (!cancelled) setRendering(false);
      });

    return () => {
      cancelled = true;
    };
  }, [docId, activeMode, binaryData]);

  // Update editable toggle inside faithful docx pages
  useEffect(() => {
    if (!faithfulRef.current || activeMode !== 'faithful') return;
    const sections = faithfulRef.current.querySelectorAll('section.docx');
    sections.forEach((sec) => sec.setAttribute('contenteditable', faithfulEditable ? 'true' : 'false'));
  }, [faithfulEditable, activeMode]);

  // Populate clean editable HTML editor when switching docs/modes
  useEffect(() => {
    if (activeMode !== 'editable' || !editorRef.current) return;
    if (editorRef.current.innerHTML !== initialHtml) {
      editorRef.current.innerHTML = initialHtml || '<p></p>';
    }
    updateStatsFromElement(editorRef.current);
  }, [docId, activeMode]);

  const updateStatsFromElement = (el: HTMLElement | null) => {
    if (!el) return;
    const text = (el.innerText || '').trim();
    const words = text ? text.split(/\s+/).length : 0;
    const chars = text.length;
    const sections = el.querySelectorAll('section.docx').length;
    const pages = sections > 0 ? sections : Math.max(1, Math.ceil(el.scrollHeight / 1080));
    setStats({ words, chars, pages });
  };

  const getActiveContainer = () => (activeMode === 'faithful' ? faithfulRef.current : editorRef.current);

  const exec = (cmd: string, val?: string) => {
    const container = getActiveContainer();
    if (!container) return;
    if (activeMode === 'editable') container.focus();
    document.execCommand(cmd, false, val);
    syncCurrentHtml();
  };

  const syncCurrentHtml = () => {
    const container = getActiveContainer();
    if (!container) return;
    updateStatsFromElement(container);
    if (activeMode === 'editable') {
      onChangeHtml(container.innerHTML);
    }
  };

  const insertTable = () => {
    const html = `<table>
      <thead><tr><th>ល.រ</th><th>បរិយាយ</th><th>ចំនួន</th><th>កំណត់សម្គាល់</th></tr></thead>
      <tbody>
        <tr><td>1</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
        <tr><td>2</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
      </tbody>
    </table><p><br/></p>`;
    exec('insertHTML', html);
  };

  const handleImageUpload = (file: File | undefined) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        exec('insertHTML', `<p><img src="${reader.result}" alt="${file.name}" style="max-width:100%;height:auto;" /></p>`);
        onNotify('បានបញ្ចូលរូបភាពរួចរាល់', 'success');
      }
    };
    reader.readAsDataURL(file);
  };

  const insertLink = () => {
    const url = window.prompt('បញ្ចូលតំណភ្ជាប់ (URL):', 'https://');
    if (url && /^https?:\/\//i.test(url)) {
      exec('createLink', url);
    }
  };

  const insertSignature = (dataUrl: string) => {
    exec('insertHTML', `<div style="margin:8px 0;"><img src="${dataUrl}" alt="ហត្ថលេខា" style="height:64px;width:auto;" /></div>`);
    onNotify('បានបញ្ចូលហត្ថលេខាក្នុងឯកសារ', 'success');
  };

  const handleReplaceAll = () => {
    if (!findQuery) return;
    const target = getActiveContainer();
    if (!target) return;
    const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT);
    let count = 0;
    let node: Text | null;
    while ((node = walker.nextNode() as Text | null)) {
      if (node.nodeValue && node.nodeValue.includes(findQuery)) {
        const parts = node.nodeValue.split(findQuery);
        count += parts.length - 1;
        node.nodeValue = parts.join(replaceQuery);
      }
    }
    syncCurrentHtml();
    onNotify(count > 0 ? `បានជំនួសចំនួន ${count} កន្លែង` : 'រកមិនឃើញពាក្យនេះទេ', count > 0 ? 'success' : 'info');
  };

  const exportDoc = () => {
    const safeTitle = (title || 'document').trim().replace(/[\\/:*?"<>|]/g, '_');
    // If faithful original binary exists and user wants original file back
    if (activeMode === 'faithful' && binaryData && !faithfulEditable) {
      const blob = new Blob([binaryData], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      downloadBlob(blob, `${safeTitle}.docx`);
      onNotify('បានទាញយកឯកសារ .docx ដើម', 'success');
      return;
    }

    const bodyHtml = activeMode === 'faithful' ? faithfulRef.current?.innerHTML || initialHtml : editorRef.current?.innerHTML || initialHtml;
    const docHtml = `<!DOCTYPE html>
<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta charset="utf-8"><title>${safeTitle}</title>
<style>
  body { font-family: 'Kantumruy Pro', 'Noto Sans Khmer', sans-serif; line-height: ${lineHeight}; color: #111827; }
  table { border-collapse: collapse; width: 100%; }
  td, th { border: 1px solid #9CA3AF; padding: 6px 10px; }
</style></head>
<body>${bodyHtml}</body></html>`;
    const blob = new Blob(['\ufeff', docHtml], { type: 'application/msword' });
    downloadBlob(blob, `${safeTitle}.doc`);
    onNotify('បានទាញយកឯកសារ .DOC រួចរាល់', 'success');
  };

  const exportOriginalDocx = () => {
    if (!binaryData) return;
    const safeTitle = (title || 'document').trim().replace(/[\\/:*?"<>|]/g, '_');
    const blob = new Blob([binaryData], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    downloadBlob(blob, `${safeTitle}.docx`);
    onNotify('បានទាញយកឯកសារ .docx ដើម', 'success');
  };

  const btnCls =
    'inline-flex items-center justify-center gap-1.5 h-8 px-2 rounded-md text-xs text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer';

  return (
    <div className="flex-1 flex flex-col overflow-hidden bg-[#F1F3F6] dark:bg-[#111318]">
      {/* Ribbon Tabs */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 sm:px-4 pt-1.5 flex items-center justify-between gap-2 shrink-0 overflow-x-auto">
        <div className="flex items-center gap-4 text-xs">
          {(
            [
              ['home', 'ទំព័រដើម'],
              ['insert', 'បញ្ចូល'],
              ['layout', 'ទម្រង់ទំព័រ'],
            ] as [WordTab, string][]
          ).map(([id, label]) => (
            <button
              key={id}
              onClick={() => setTab(id)}
              className={`pb-2 border-b-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                tab === id
                  ? 'border-[#185ABD] text-[#185ABD] dark:text-[#60A5FA] font-semibold'
                  : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        <div className="flex items-center gap-1.5 pb-1.5 shrink-0">
          {hasBinaryDocx && (
            <div className="flex items-center p-0.5 rounded-lg bg-slate-100 dark:bg-slate-800 text-[11px]">
              <button
                onClick={() => onSwitchMode('faithful')}
                className={`px-2.5 py-1 rounded-md flex items-center gap-1 whitespace-nowrap cursor-pointer transition-colors ${
                  activeMode === 'faithful'
                    ? 'bg-white dark:bg-[#252B36] text-[#185ABD] dark:text-[#60A5FA] font-semibold shadow-xs'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                <Eye className="w-3 h-3" />
                ទម្រង់ដើម
              </button>
              <button
                onClick={() => onSwitchMode('editable')}
                className={`px-2.5 py-1 rounded-md flex items-center gap-1 whitespace-nowrap cursor-pointer transition-colors ${
                  activeMode === 'editable'
                    ? 'bg-white dark:bg-[#252B36] text-[#185ABD] dark:text-[#60A5FA] font-semibold shadow-xs'
                    : 'text-slate-600 dark:text-slate-400'
                }`}
              >
                <FileEdit className="w-3 h-3" />
                កែប្រែ HTML
              </button>
            </div>
          )}
          <button onClick={() => setFindOpen((v) => !v)} className={btnCls} title="ស្វែងរក និងជំនួស">
            <Search className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">ស្វែងរក</span>
          </button>
          <button onClick={() => setSigOpen(true)} className={`${btnCls} text-[#185ABD] dark:text-[#60A5FA] font-medium`}>
            <PenLine className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">ហត្ថលេខា</span>
          </button>
          {hasBinaryDocx && (
            <button onClick={exportOriginalDocx} className={btnCls} title="ទាញយក .docx ដើម">
              <Download className="w-3.5 h-3.5" />
              <span className="hidden md:inline">.DOCX</span>
            </button>
          )}
          <button onClick={exportDoc} className={`${btnCls} text-[#185ABD] dark:text-[#60A5FA] font-semibold`}>
            <Download className="w-3.5 h-3.5" />
            <span>.DOC</span>
          </button>
          <button onClick={() => window.print()} className={btnCls} title="បោះពុម្ព / រក្សាទុក PDF">
            <Printer className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">PDF</span>
          </button>
        </div>
      </div>

      {/* Ribbon Toolbar */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 sm:px-4 py-1.5 flex items-center gap-1 overflow-x-auto shrink-0">
        {tab === 'home' && (
          <>
            <button onClick={() => exec('undo')} className={btnCls} title="ត្រឡប់ក្រោយ">
              <Undo2 className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('redo')} className={btnCls} title="ធ្វើឡើងវិញ">
              <Redo2 className="w-3.5 h-3.5" />
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <select
              onChange={(e) => exec('fontName', e.target.value)}
              defaultValue="Kantumruy Pro"
              className="h-8 text-xs border border-slate-200 dark:border-slate-700 rounded-md px-2 bg-white dark:bg-[#111318] text-slate-800 dark:text-slate-100 outline-none shrink-0"
            >
              {KHMER_FONTS.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
            <select
              onChange={(e) => exec('fontSize', e.target.value)}
              defaultValue="3"
              className="h-8 text-xs border border-slate-200 dark:border-slate-700 rounded-md px-2 bg-white dark:bg-[#111318] text-slate-800 dark:text-slate-100 outline-none shrink-0"
            >
              <option value="2">12px</option>
              <option value="3">14px</option>
              <option value="4">18px</option>
              <option value="5">22px</option>
              <option value="6">28px</option>
            </select>
            <select
              onChange={(e) => exec('formatBlock', e.target.value)}
              defaultValue="P"
              className="h-8 text-xs border border-slate-200 dark:border-slate-700 rounded-md px-2 bg-white dark:bg-[#111318] text-slate-800 dark:text-slate-100 outline-none shrink-0"
            >
              <option value="P">អត្ថបទធម្មតា</option>
              <option value="H1">ចំណងជើង H1</option>
              <option value="H2">ចំណងជើង H2</option>
              <option value="H3">ចំណងជើង H3</option>
            </select>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => exec('bold')} className={btnCls} title="ដិត">
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('italic')} className={btnCls} title="ទ្រេត">
              <Italic className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('underline')} className={btnCls} title="គូសបន្ទាត់ក្រោម">
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('strikeThrough')} className={btnCls} title="គូសកាត់">
              <Strikethrough className="w-3.5 h-3.5" />
            </button>
            <label className="inline-flex items-center gap-1 h-8 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌អក្សរ">
              <span className="text-xs font-semibold text-slate-700 dark:text-slate-200">A</span>
              <input
                type="color"
                defaultValue="#111827"
                onChange={(e) => exec('foreColor', e.target.value)}
                className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
              />
            </label>
            <label className="inline-flex items-center gap-1 h-8 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌ហាយឡាយ">
              <span className="text-[11px] font-medium px-1 rounded bg-amber-200 text-slate-900">ab</span>
              <input
                type="color"
                defaultValue="#FEF08A"
                onChange={(e) => exec('hiliteColor', e.target.value)}
                className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
              />
            </label>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => exec('justifyLeft')} className={btnCls} title="តម្រឹមឆ្វេង">
              <AlignLeft className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('justifyCenter')} className={btnCls} title="តម្រឹមកណ្តាល">
              <AlignCenter className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('justifyRight')} className={btnCls} title="តម្រឹមស្តាំ">
              <AlignRight className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('justifyFull')} className={btnCls} title="តម្រឹមស្មើសងខាង">
              <AlignJustify className="w-3.5 h-3.5" />
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => exec('insertUnorderedList')} className={btnCls} title="បញ្ជីចំណុច">
              <List className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('insertOrderedList')} className={btnCls} title="បញ្ជីលេខ">
              <ListOrdered className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('outdent')} className={btnCls} title="បន្ថយចូលបន្ទាត់">
              <Outdent className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => exec('indent')} className={btnCls} title="បន្ថែមចូលបន្ទាត់">
              <Indent className="w-3.5 h-3.5" />
            </button>
          </>
        )}

        {tab === 'insert' && (
          <>
            <button onClick={insertTable} className={btnCls}>
              <TableIcon className="w-3.5 h-3.5" />
              <span>តារាង</span>
            </button>
            <button onClick={() => fileImgRef.current?.click()} className={btnCls}>
              <ImageIcon className="w-3.5 h-3.5" />
              <span>រូបភាព</span>
            </button>
            <button onClick={insertLink} className={btnCls}>
              <LinkIcon className="w-3.5 h-3.5" />
              <span>តំណភ្ជាប់</span>
            </button>
            <button onClick={() => exec('insertHorizontalRule')} className={btnCls}>
              <Minus className="w-3.5 h-3.5" />
              <span>បន្ទាត់ខណ្ឌ</span>
            </button>
            <button onClick={() => setSigOpen(true)} className={`${btnCls} text-[#185ABD] dark:text-[#60A5FA] font-medium`}>
              <PenLine className="w-3.5 h-3.5" />
              <span>ហត្ថលេខាឌីជីថល</span>
            </button>
            <input
              ref={fileImgRef}
              type="file"
              accept="image/*"
              className="hidden"
              onChange={(e) => {
                handleImageUpload(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
          </>
        )}

        {tab === 'layout' && (
          <>
            {activeMode === 'faithful' ? (
              <button
                onClick={() => setFaithfulEditable((v) => !v)}
                className={`${btnCls} ${faithfulEditable ? 'bg-[#185ABD]/10 text-[#185ABD] font-semibold' : ''}`}
              >
                {faithfulEditable ? 'បិទការកែប្រែលើទម្រង់ដើម' : 'បើកការកែប្រែលើទម្រង់ដើម'}
              </button>
            ) : (
              <>
                <button onClick={() => setMargins('20mm 18mm')} className={btnCls}>
                  គែមធម្មតា
                </button>
                <button onClick={() => setMargins('12mm 12mm')} className={btnCls}>
                  គែមតូច
                </button>
                <button onClick={() => setMargins('25mm 25mm')} className={btnCls}>
                  គែមធំ
                </button>
                <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
                <button onClick={() => setLineHeight('1.45')} className={btnCls}>
                  គម្លាត 1.45
                </button>
                <button onClick={() => setLineHeight('1.75')} className={btnCls}>
                  គម្លាត 1.75
                </button>
                <button onClick={() => setLineHeight('2.1')} className={btnCls}>
                  គម្លាត 2.1
                </button>
                <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
                <button onClick={() => setLandscape((v) => !v)} className={btnCls}>
                  {landscape ? 'បញ្ឈរ (Portrait)' : 'ផ្តេក (Landscape)'}
                </button>
                <button onClick={() => setPageBg('#FFFFFF')} className={btnCls}>
                  ផ្ទៃស
                </button>
                <button onClick={() => setPageBg('#FFFDF5')} className={btnCls}>
                  ផ្ទៃក្រដាសទន់
                </button>
              </>
            )}
          </>
        )}
      </div>

      {/* Find & Replace Bar */}
      {findOpen && (
        <div className="no-print bg-slate-50 dark:bg-[#171A21] border-b border-slate-200 dark:border-slate-800 px-4 py-2 flex flex-wrap items-center gap-2 text-xs shrink-0">
          <input
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
            placeholder="ស្វែងរកពាក្យ..."
            className="h-8 px-2.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] text-slate-900 dark:text-slate-100 outline-none focus:ring-1 focus:ring-[#185ABD]"
          />
          <input
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
            placeholder="ជំនួសដោយ..."
            className="h-8 px-2.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] text-slate-900 dark:text-slate-100 outline-none focus:ring-1 focus:ring-[#185ABD]"
          />
          <button
            onClick={handleReplaceAll}
            className="h-8 px-3 rounded-md bg-[#185ABD] text-white font-medium hover:bg-[#10418A] cursor-pointer"
          >
            ជំនួសទាំងអស់
          </button>
          <button
            onClick={() => setFindOpen(false)}
            className="h-8 w-8 rounded-md flex items-center justify-center text-slate-500 hover:bg-slate-200 dark:hover:bg-slate-800 ml-auto cursor-pointer"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Document Viewport */}
      <div className="flex-1 overflow-auto p-3 sm:p-6 md:p-8 print-only-root">
        {activeMode === 'faithful' ? (
          <div className="flex flex-col items-center">
            {rendering && (
              <div className="py-12 text-sm text-slate-500 dark:text-slate-400">កំពុងរៀបចំទម្រង់ដើមនៃឯកសារ .docx...</div>
            )}
            {renderError && (
              <div className="max-w-md my-8 p-4 rounded-lg bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-800 text-xs text-red-700 dark:text-red-300 text-center space-y-2">
                <p>{renderError}</p>
                <button
                  onClick={() => onSwitchMode('editable')}
                  className="px-3 py-1.5 rounded-md bg-[#185ABD] text-white font-medium cursor-pointer"
                >
                  ប្តូរទៅកែប្រែ HTML
                </button>
              </div>
            )}
            <div
              ref={faithfulRef}
              onInput={syncCurrentHtml}
              className="docx-faithful-host print-only-root"
              style={{
                transform: zoom !== 100 ? `scale(${zoom / 100})` : undefined,
                transformOrigin: 'top center',
              }}
            />
          </div>
        ) : (
          <div className="flex justify-center">
            <div
              ref={editorRef}
              contentEditable
              suppressContentEditableWarning
              onInput={syncCurrentHtml}
              className="word-a4-page print-only-root"
              style={{
                width: landscape ? '297mm' : '210mm',
                minHeight: landscape ? '210mm' : '297mm',
                padding: margins,
                lineHeight,
                backgroundColor: pageBg,
                transform: zoom !== 100 ? `scale(${zoom / 100})` : undefined,
              }}
            />
          </div>
        )}
      </div>

      {/* Status Bar */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-t border-slate-200 dark:border-slate-800 px-4 py-1.5 flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400 shrink-0 tabular-nums">
        <div className="flex items-center gap-2">
          <span>ទំព័រ {stats.pages}</span>
          <span aria-hidden="true">·</span>
          <span>ពាក្យ {stats.words}</span>
          <span aria-hidden="true">·</span>
          <span>តួអក្សរ {stats.chars}</span>
          {activeMode === 'faithful' && (
            <>
              <span aria-hidden="true">·</span>
              <span className="text-[#185ABD] dark:text-[#60A5FA] font-medium">
                {faithfulEditable ? 'ទម្រង់ដើម (.docx) កែប្រែបាន' : 'ទម្រង់ដើម (.docx)'}
              </span>
            </>
          )}
        </div>
        <div className="hidden sm:flex items-center gap-2">
          <input
            type="range"
            min={60}
            max={160}
            step={5}
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            className="w-24 accent-[#185ABD]"
          />
          <span className="w-10 text-right font-mono">{zoom}%</span>
        </div>
      </div>

      <SignatureModal open={sigOpen} onClose={() => setSigOpen(false)} onConfirm={insertSignature} />
    </div>
  );
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}
