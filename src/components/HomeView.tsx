import { useState } from 'react';
import {
  Calculator,
  ChevronRight,
  FileImage,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Layers,
  Presentation,
  ScrollText,
  Search,
  Trash2,
} from 'lucide-react';
import type { DocKind, OfficeDocument } from '../types/office';
import { formatFileSize, formatRelativeDate } from '../utils/numberFormat';

interface HomeViewProps {
  documents: OfficeDocument[];
  onOpenFile: () => void;
  onCreateNew: (kind: 'word' | 'excel' | 'ppt') => void;
  onLoadTemplate: (templateId: 'official_letter' | 'report' | 'budget' | 'project_deck') => void;
  onOpenDoc: (doc: OfficeDocument) => void;
  onDeleteDoc: (id: string) => void;
}

const KIND_META: Record<DocKind, { label: string; icon: typeof FileText; color: string }> = {
  word: { label: 'Word', icon: FileText, color: 'text-[#185ABD] bg-[#EBF3FC] dark:bg-blue-950/60 dark:text-[#60A5FA]' },
  excel: { label: 'Excel', icon: FileSpreadsheet, color: 'text-[#107C41] bg-[#E8F5E9] dark:bg-emerald-950/60 dark:text-[#34D399]' },
  ppt: { label: 'Slides', icon: Presentation, color: 'text-[#C43E1C] bg-[#FDECE8] dark:bg-orange-950/60 dark:text-[#FB923C]' },
  pdf: { label: 'PDF', icon: FileText, color: 'text-[#B91C1C] bg-[#FEF2F2] dark:bg-red-950/60 dark:text-[#F87171]' },
  image: { label: 'រូបភាព', icon: FileImage, color: 'text-slate-700 bg-slate-100 dark:bg-slate-800 dark:text-slate-300' },
};

const FILTERS: { id: 'all' | DocKind; label: string }[] = [
  { id: 'all', label: 'ទាំងអស់' },
  { id: 'word', label: 'Word' },
  { id: 'excel', label: 'Excel' },
  { id: 'ppt', label: 'Slides' },
  { id: 'pdf', label: 'PDF' },
];

export function HomeView({
  documents,
  onOpenFile,
  onCreateNew,
  onLoadTemplate,
  onOpenDoc,
  onDeleteDoc,
}: HomeViewProps) {
  const [search, setSearch] = useState('');
  const [filter, setFilter] = useState<'all' | DocKind>('all');

  const filtered = documents.filter((d) => {
    const matchKind = filter === 'all' || d.kind === filter;
    const matchText = !search.trim() || d.title.toLowerCase().includes(search.trim().toLowerCase());
    return matchKind && matchText;
  });

  return (
    <div className="flex-1 overflow-y-auto bg-[#F4F5F7] dark:bg-[#111318]">
      <div className="max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-8">
        {/* Primary Hero Action Area */}
        <section className="rounded-xl bg-white dark:bg-[#1A1E25] border border-slate-200 dark:border-slate-800 p-6 sm:p-8 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-6">
          <div className="max-w-xl space-y-2">
            <h1 className="text-xl sm:text-2xl font-bold tracking-tight text-slate-900 dark:text-slate-50 text-balance">
              កន្លែងធ្វើការឯកសារខ្មែរ រក្សាទម្រង់ដើម និងរូបមន្តពេញលេញ
            </h1>
            <p className="text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
              បើក និងកែប្រែឯកសារ Word (.docx), Excel (.xlsx/.xlsm/.csv), Slides (.pptx) និង PDF ដោយគាំទ្ររូបមន្ត Excel 2026 (XLOOKUP, FILTER, UNIQUE, IFS...), ក្រាហ្វ, Macro VBA inspector និងការរក្សាទុកក្នុងឧបករណ៍ផ្ទាល់។
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            <button
              onClick={onOpenFile}
              className="h-10 px-4 rounded-lg bg-[#185ABD] hover:bg-[#10418A] text-white text-sm font-semibold inline-flex items-center gap-2 transition-colors whitespace-nowrap cursor-pointer"
            >
              <FolderOpen className="w-4 h-4" />
              <span>បើកឯកសារ</span>
            </button>
            <button
              onClick={() => onCreateNew('word')}
              className="h-10 px-3.5 rounded-lg border border-slate-300 dark:border-slate-700 text-slate-800 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs font-medium inline-flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <FileText className="w-3.5 h-3.5 text-[#185ABD]" />
              <span>Word ថ្មី</span>
            </button>
            <button
              onClick={() => onCreateNew('excel')}
              className="h-10 px-3.5 rounded-lg border border-slate-300 dark:border-slate-700 text-slate-800 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs font-medium inline-flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-[#107C41]" />
              <span>Excel ថ្មី</span>
            </button>
            <button
              onClick={() => onCreateNew('ppt')}
              className="h-10 px-3.5 rounded-lg border border-slate-300 dark:border-slate-700 text-slate-800 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800 text-xs font-medium inline-flex items-center gap-1.5 transition-colors whitespace-nowrap cursor-pointer"
            >
              <Presentation className="w-3.5 h-3.5 text-[#C43E1C]" />
              <span>ស្លាយថ្មី</span>
            </button>
          </div>
        </section>

        {/* Quick Templates */}
        <section className="space-y-3">
          <div className="flex items-center justify-between">
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              គំរូឯកសារខ្មែរ
            </h2>
            <span className="text-xs text-slate-500 dark:text-slate-400">
              ជ្រើសរើសដើម្បីចាប់ផ្តើមភ្លាមៗ
            </span>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {[
              {
                id: 'official_letter' as const,
                title: 'លិខិតរដ្ឋបាល',
                desc: 'បាវចនា និងទម្រង់ពាក្យស្នើសុំ',
                kind: 'Word',
                icon: ScrollText,
                iconCls: 'text-[#185ABD] bg-[#EBF3FC] dark:bg-blue-950/60 dark:text-[#60A5FA]',
              },
              {
                id: 'report' as const,
                title: 'របាយការណ៍ប្រចាំខែ',
                desc: 'តារាងសកម្មភាព និងផែនការ',
                kind: 'Word',
                icon: FileText,
                iconCls: 'text-[#185ABD] bg-[#EBF3FC] dark:bg-blue-950/60 dark:text-[#60A5FA]',
              },
              {
                id: 'budget' as const,
                title: 'តារាងចំណូលចំណាយ',
                desc: '២ សន្លឹក · SUMIF, AVERAGEIF, IF',
                kind: 'Excel',
                icon: Calculator,
                iconCls: 'text-[#107C41] bg-[#E8F5E9] dark:bg-emerald-950/60 dark:text-[#34D399]',
              },
              {
                id: 'project_deck' as const,
                title: 'បទបង្ហាញគម្រោង',
                desc: 'ស្លាយ 16:9 · រូបរាង & កំណត់ចំណាំ',
                kind: 'Slides',
                icon: Layers,
                iconCls: 'text-[#C43E1C] bg-[#FDECE8] dark:bg-orange-950/60 dark:text-[#FB923C]',
              },
            ].map((tpl) => {
              const Icon = tpl.icon;
              return (
                <button
                  key={tpl.id}
                  onClick={() => onLoadTemplate(tpl.id)}
                  className="text-left p-4 rounded-xl bg-white dark:bg-[#1A1E25] border border-slate-200 dark:border-slate-800 hover:border-slate-400 dark:hover:border-slate-600 transition-colors cursor-pointer flex flex-col gap-3"
                >
                  <div className="flex items-center justify-between">
                    <div className={`w-9 h-9 rounded-lg flex items-center justify-center ${tpl.iconCls}`}>
                      <Icon className="w-4 h-4" />
                    </div>
                    <span className="text-[11px] text-slate-400 dark:text-slate-500">{tpl.kind}</span>
                  </div>
                  <div>
                    <div className="text-sm font-semibold text-slate-900 dark:text-slate-100">{tpl.title}</div>
                    <div className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">{tpl.desc}</div>
                  </div>
                </button>
              );
            })}
          </div>
        </section>

        {/* Recent Files */}
        <section className="rounded-xl bg-white dark:bg-[#1A1E25] border border-slate-200 dark:border-slate-800 overflow-hidden">
          <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-3 flex-wrap">
              <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                ឯកសារថ្មីៗ
              </h2>
              <div className="flex items-center gap-0.5 p-0.5 rounded-lg bg-slate-100 dark:bg-slate-800/80">
                {FILTERS.map((f) => (
                  <button
                    key={f.id}
                    onClick={() => setFilter(f.id)}
                    className={`px-2.5 py-1 rounded-md text-[11px] font-medium transition-colors cursor-pointer whitespace-nowrap ${
                      filter === f.id
                        ? 'bg-white dark:bg-[#252B36] text-slate-900 dark:text-slate-100 shadow-xs'
                        : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
                    }`}
                  >
                    {f.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="relative w-full sm:w-60">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="ស្វែងរកឯកសារ..."
                className="w-full h-8 pl-8 pr-3 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] text-xs text-slate-900 dark:text-slate-100 outline-none focus:ring-1 focus:ring-[#185ABD]"
              />
            </div>
          </div>

          {filtered.length === 0 ? (
            <div className="py-12 px-4 text-center space-y-2">
              <p className="text-sm text-slate-500 dark:text-slate-400">
                មិនមានឯកសារត្រូវនឹងការស្វែងរកទេ
              </p>
              <button
                onClick={onOpenFile}
                className="text-xs font-medium text-[#185ABD] dark:text-[#60A5FA] hover:underline cursor-pointer"
              >
                បើកឯកសារពីឧបករណ៍របស់អ្នក
              </button>
            </div>
          ) : (
            <div className="divide-y divide-slate-100 dark:divide-slate-800/80">
              {filtered.map((doc) => {
                const meta = KIND_META[doc.kind];
                const Icon = meta.icon;
                const size = formatFileSize(doc.sizeBytes);
                return (
                  <div
                    key={doc.id}
                    onClick={() => onOpenDoc(doc)}
                    className="group px-4 sm:px-5 py-3 flex items-center justify-between gap-3 hover:bg-slate-50 dark:hover:bg-slate-800/50 cursor-pointer transition-colors"
                  >
                    <div className="flex items-center gap-3 min-w-0">
                      <div className={`w-9 h-9 rounded-lg flex items-center justify-center shrink-0 ${meta.color}`}>
                        <Icon className="w-4 h-4" />
                      </div>
                      <div className="min-w-0">
                        <div className="text-sm font-medium text-slate-900 dark:text-slate-100 truncate">
                          {doc.title}
                        </div>
                        <div className="text-xs text-slate-500 dark:text-slate-400 flex items-center gap-1.5 tabular-nums">
                          <span>{meta.label}</span>
                          <span aria-hidden="true">·</span>
                          <span>{formatRelativeDate(doc.updatedAt)}</span>
                          {size && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span>{size}</span>
                            </>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        onClick={(e) => {
                          e.stopPropagation();
                          onDeleteDoc(doc.id);
                        }}
                        className="opacity-0 group-hover:opacity-100 focus:opacity-100 w-8 h-8 rounded-md flex items-center justify-center text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/40 transition-all cursor-pointer"
                        title="លុបឯកសារ"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                      <ChevronRight className="w-4 h-4 text-slate-400" />
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </section>

        {/* Supported Formats Footer Note */}
        <footer className="text-xs text-slate-500 dark:text-slate-400 flex flex-wrap items-center justify-between gap-2 pb-4">
          <span>
            ទម្រង់ឯកសារដែលគាំទ្រ: .docx · .xlsx · .xlsm · .xls · .csv · .ods · .pptx · .pdf · .html · .txt · PNG/JPG
          </span>
          <span>អាចទាញទម្លាក់ឯកសារចូលកម្មវិធីបានផ្ទាល់</span>
        </footer>
      </div>
    </div>
  );
}
