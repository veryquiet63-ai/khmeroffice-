import { useState } from 'react';
import {
  Bookmark,
  Code2,
  Download,
  ListChecks,
  Plus,
  ShieldCheck,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import type {
  ConditionalFormatRule,
  DataValidationRule,
  DefinedName,
  SheetData,
  WorkbookData,
} from '../types/office';
import { formatFileSize } from '../utils/numberFormat';

export type ExcelDrawerType = 'macros' | 'cf' | 'validation' | 'names' | null;

interface ExcelDrawersProps {
  drawer: ExcelDrawerType;
  onClose: () => void;
  workbook: WorkbookData;
  sheet: SheetData;
  selectionRef: string;
  onAddCfRule: (rule: ConditionalFormatRule) => void;
  onDeleteCfRule: (id: string) => void;
  onAddValidationRule: (rule: DataValidationRule) => void;
  onDeleteValidationRule: (idx: number) => void;
  onAddDefinedName: (dn: DefinedName) => void;
  onDeleteDefinedName: (idx: number) => void;
  onJumpToRef: (ref: string) => void;
  onExportXlsm: () => void;
}

const CF_PRESETS = [
  { label: 'បៃតង (ល្អ)', bg: '#DCFCE7', color: '#166534' },
  { label: 'ក្រហម (ប្រយ័ត្ន)', bg: '#FEE2E2', color: '#991B1B' },
  { label: 'លឿង (មធ្យម)', bg: '#FEF3C7', color: '#92400E' },
  { label: 'ខៀវ (សម្គាល់)', bg: '#DBEAFE', color: '#1E40AF' },
];

export function ExcelDrawers({
  drawer,
  onClose,
  workbook,
  sheet,
  selectionRef,
  onAddCfRule,
  onDeleteCfRule,
  onAddValidationRule,
  onDeleteValidationRule,
  onAddDefinedName,
  onDeleteDefinedName,
  onJumpToRef,
  onExportXlsm,
}: ExcelDrawersProps) {
  // Conditional Formatting form state
  const [cfType, setCfType] = useState<'cellIs' | 'containsText' | 'dataBar'>('cellIs');
  const [cfOp, setCfOp] = useState<NonNullable<ConditionalFormatRule['operator']>>('greaterThan');
  const [cfVal1, setCfVal1] = useState('0');
  const [cfVal2, setCfVal2] = useState('');
  const [cfPresetIdx, setCfPresetIdx] = useState(0);
  const [cfBarColor, setCfBarColor] = useState('#107C41');

  // Data Validation form state
  const [dvType, setDvType] = useState<DataValidationRule['type']>('list');
  const [dvFormula1, setDvFormula1] = useState('បានបង់,កំពុងរង់ចាំ,មិនទាន់បង់');
  const [dvPrompt, setDvPrompt] = useState('');

  // Defined Name form state
  const [dnName, setDnName] = useState('');
  const [dnRef, setDnRef] = useState('');

  if (!drawer) return null;

  const quoteSheet = (name: string) =>
    /[^A-Za-z0-9_]/.test(name) ? `'${name.replace(/'/g, "''")}'` : name;

  const defaultFullRef = `${quoteSheet(sheet.name)}!${selectionRef}`;
  const macroInfo = workbook.macros;
  const cfRules = sheet.conditionalFormats || [];
  const dvRules = sheet.dataValidations || [];
  const definedNames = workbook.definedNames || [];

  const titleMap: Record<Exclude<ExcelDrawerType, null>, { label: string; Icon: typeof Code2 }> = {
    macros: { label: 'VBA Macro Inspector (.xlsm)', Icon: Code2 },
    cf: { label: 'ទម្រង់តាមលក្ខខណ្ឌ', Icon: Sparkles },
    validation: { label: 'ផ្ទៀងផ្ទាត់ទិន្នន័យ (Dropdown)', Icon: ListChecks },
    names: { label: 'ឈ្មោះតំបន់ (Name Manager)', Icon: Bookmark },
  };
  const { label, Icon } = titleMap[drawer];

  return (
    <aside className="no-print w-full sm:w-80 bg-white dark:bg-[#181C23] border-l border-slate-200 dark:border-slate-800 flex flex-col shrink-0 z-20 max-h-[55vh] sm:max-h-none absolute sm:static bottom-0 left-0 right-0 sm:inset-auto shadow-xl sm:shadow-none">
      <div className="h-10 px-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 text-xs font-semibold text-slate-900 dark:text-slate-100 min-w-0">
          <Icon className="w-3.5 h-3.5 text-[#107C41] dark:text-[#34D399] shrink-0" />
          <span className="truncate">{label}</span>
        </div>
        <button
          onClick={onClose}
          className="w-7 h-7 rounded-md flex items-center justify-center text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0"
          aria-label="បិទ"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-3.5 space-y-4 text-xs">
        {/* === MACROS INSPECTOR === */}
        {drawer === 'macros' && (
          <>
            <div className="p-3 rounded-lg bg-emerald-50 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900/60 space-y-1.5">
              <div className="flex items-center gap-1.5 font-semibold text-emerald-800 dark:text-emerald-300">
                <ShieldCheck className="w-4 h-4 shrink-0" />
                <span>ការពារសុវត្ថិភាព និងរក្សា Macro ដើម</span>
              </div>
              <p className="text-[11px] leading-relaxed text-emerald-900/80 dark:text-emerald-200/80">
                កម្មវិធីមិនដំណើរការកូដ VBA ក្នុងកម្មវិធីរុករកដើម្បីសុវត្ថិភាពទេ ប៉ុន្តែអាចពិនិត្យបញ្ជីម៉ូឌុល និងរក្សា <span className="font-mono">vbaProject.bin</span> ដើមទាំងស្រុងពេលនាំចេញជា <span className="font-mono">.xlsm</span>។
              </p>
            </div>

            {macroInfo?.hasMacros ? (
              <div className="space-y-3">
                <div className="flex items-center justify-between py-2 border-b border-slate-100 dark:border-slate-800">
                  <span className="text-slate-500 dark:text-slate-400">ទំហំ VBA Project</span>
                  <span className="font-mono font-semibold tabular-nums text-slate-900 dark:text-slate-100">
                    {formatFileSize(macroInfo.vbaSizeBytes) || `${macroInfo.vbaSizeBytes} B`}
                  </span>
                </div>

                <div className="space-y-1.5">
                  <div className="font-semibold text-slate-700 dark:text-slate-300">
                    ម៉ូឌុល ({macroInfo.modules.length})
                  </div>
                  {macroInfo.modules.length > 0 ? (
                    <div className="space-y-1">
                      {macroInfo.modules.map((m, i) => (
                        <div
                          key={`${m}-${i}`}
                          className="px-2.5 py-1.5 rounded-md bg-slate-50 dark:bg-[#111318] border border-slate-200 dark:border-slate-800 font-mono text-[11px] text-slate-800 dark:text-slate-200"
                        >
                          {m}
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="text-[11px] text-slate-500">រកមិនឃើញឈ្មោះម៉ូឌុលជាអក្សរ ASCII</p>
                  )}
                </div>

                <div className="space-y-1.5">
                  <div className="font-semibold text-slate-700 dark:text-slate-300">
                    Sub / Function ({macroInfo.procedures.length})
                  </div>
                  {macroInfo.procedures.length > 0 ? (
                    <div className="max-h-48 overflow-y-auto space-y-1">
                      {macroInfo.procedures.map((p, i) => (
                        <div
                          key={`${p}-${i}`}
                          className="px-2.5 py-1 rounded-md bg-slate-50 dark:bg-[#111318] border border-slate-200 dark:border-slate-800 font-mono text-[11px] text-[#107C41] dark:text-[#34D399] truncate"
                        >
                          {p}
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="text-[11px] text-slate-500">មិនមានបញ្ជី Sub/Function ដែលអានបានដោយផ្ទាល់</p>
                  )}
                </div>
              </div>
            ) : (
              <div className="py-6 text-center text-slate-500 dark:text-slate-400 space-y-1">
                <p>ឯកសារនេះមិនមាន VBA Macro ទេ។</p>
                <p className="text-[11px]">អ្នកនៅតែអាចនាំចេញជា .xlsm បានធម្មតា។</p>
              </div>
            )}

            <button
              onClick={onExportXlsm}
              className="w-full h-9 rounded-lg bg-[#107C41] hover:bg-[#0A5A2F] text-white font-semibold inline-flex items-center justify-center gap-1.5 cursor-pointer transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              <span>នាំចេញ .XLSM {macroInfo?.vbaBase64 ? '(រក្សា Macro)' : ''}</span>
            </button>
          </>
        )}

        {/* === CONDITIONAL FORMATTING === */}
        {drawer === 'cf' && (
          <>
            <div className="space-y-2.5 pb-3 border-b border-slate-200 dark:border-slate-800">
              <div className="font-semibold text-slate-800 dark:text-slate-200">
                បន្ថែមវិធានលើ <span className="font-mono text-[#107C41] dark:text-[#34D399]">{selectionRef}</span>
              </div>
              <select
                value={cfType}
                onChange={(e) => setCfType(e.target.value as 'cellIs' | 'containsText' | 'dataBar')}
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
              >
                <option value="cellIs">ប្រៀបធៀបតម្លៃក្រឡា (Cell Value)</option>
                <option value="containsText">មានអត្ថបទ (Contains Text)</option>
                <option value="dataBar">របារទិន្នន័យ (Data Bar)</option>
              </select>

              {cfType === 'cellIs' && (
                <div className="space-y-2">
                  <select
                    value={cfOp}
                    onChange={(e) => setCfOp(e.target.value as NonNullable<ConditionalFormatRule['operator']>)}
                    className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
                  >
                    <option value="greaterThan">ធំជាង (&gt;)</option>
                    <option value="lessThan">តូចជាង (&lt;)</option>
                    <option value="greaterThanOrEqual">ធំជាង ឬស្មើ (&gt;=)</option>
                    <option value="lessThanOrEqual">តូចជាង ឬស្មើ (&lt;=)</option>
                    <option value="equal">ស្មើ (=)</option>
                    <option value="notEqual">មិនស្មើ (&lt;&gt;)</option>
                    <option value="between">ចន្លោះ (Between)</option>
                  </select>
                  <div className="flex gap-2">
                    <input
                      value={cfVal1}
                      onChange={(e) => setCfVal1(e.target.value)}
                      placeholder="តម្លៃទី ១"
                      className="flex-1 min-w-0 h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
                    />
                    {cfOp === 'between' && (
                      <input
                        value={cfVal2}
                        onChange={(e) => setCfVal2(e.target.value)}
                        placeholder="តម្លៃទី ២"
                        className="flex-1 min-w-0 h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
                      />
                    )}
                  </div>
                </div>
              )}

              {cfType === 'containsText' && (
                <input
                  value={cfVal1}
                  onChange={(e) => setCfVal1(e.target.value)}
                  placeholder="ពាក្យត្រូវស្វែងរក..."
                  className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
                />
              )}

              {cfType === 'dataBar' ? (
                <label className="flex items-center justify-between h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700">
                  <span>ពណ៌របារ</span>
                  <input
                    type="color"
                    value={cfBarColor}
                    onChange={(e) => setCfBarColor(e.target.value)}
                    className="w-6 h-5 border-0 bg-transparent cursor-pointer"
                  />
                </label>
              ) : (
                <div className="grid grid-cols-2 gap-1.5">
                  {CF_PRESETS.map((p, idx) => (
                    <button
                      key={p.label}
                      type="button"
                      onClick={() => setCfPresetIdx(idx)}
                      style={{ backgroundColor: p.bg, color: p.color }}
                      className={`h-7 px-2 rounded-md text-[11px] font-medium cursor-pointer border ${
                        cfPresetIdx === idx ? 'border-slate-900 dark:border-white' : 'border-transparent'
                      }`}
                    >
                      {p.label}
                    </button>
                  ))}
                </div>
              )}

              <button
                type="button"
                onClick={() => {
                  const preset = CF_PRESETS[cfPresetIdx];
                  onAddCfRule({
                    id: `cf-${Date.now()}`,
                    sqref: selectionRef,
                    type: cfType,
                    operator: cfType === 'cellIs' ? cfOp : undefined,
                    value1: cfType === 'dataBar' ? undefined : cfVal1,
                    value2: cfType === 'cellIs' && cfOp === 'between' ? cfVal2 : undefined,
                    bg: cfType === 'dataBar' ? undefined : preset.bg,
                    color: cfType === 'dataBar' ? undefined : preset.color,
                    barColor: cfType === 'dataBar' ? cfBarColor : undefined,
                    bold: cfType !== 'dataBar',
                  });
                }}
                className="w-full h-8 rounded-md bg-[#107C41] hover:bg-[#0A5A2F] text-white font-semibold inline-flex items-center justify-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>បន្ថែមវិធាន</span>
              </button>
            </div>

            <div className="space-y-1.5">
              <div className="font-semibold text-slate-600 dark:text-slate-400">
                វិធានបច្ចុប្បន្ន ({cfRules.length})
              </div>
              {cfRules.length === 0 ? (
                <p className="text-[11px] text-slate-400">មិនទាន់មានវិធាននៅលើសន្លឹកនេះទេ។</p>
              ) : (
                cfRules.map((r) => (
                  <div
                    key={r.id}
                    className="p-2 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="font-mono text-[11px] font-semibold text-slate-800 dark:text-slate-200 truncate">
                        {r.sqref}
                      </div>
                      <div className="text-[11px] text-slate-500 truncate">
                        {r.type === 'dataBar'
                          ? 'Data Bar'
                          : r.type === 'containsText'
                            ? `មាន "${r.value1}"`
                            : `${r.operator} ${r.value1 ?? ''}${r.value2 ? ` .. ${r.value2}` : ''}`}
                      </div>
                    </div>
                    <button
                      onClick={() => onDeleteCfRule(r.id)}
                      className="text-slate-400 hover:text-red-500 p-1 cursor-pointer shrink-0"
                      title="លុបវិធាន"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))
              )}
            </div>
          </>
        )}

        {/* === DATA VALIDATION === */}
        {drawer === 'validation' && (
          <>
            <div className="space-y-2.5 pb-3 border-b border-slate-200 dark:border-slate-800">
              <div className="font-semibold text-slate-800 dark:text-slate-200">
                បង្កើត Dropdown លើ <span className="font-mono text-[#107C41] dark:text-[#34D399]">{selectionRef}</span>
              </div>
              <select
                value={dvType}
                onChange={(e) => setDvType(e.target.value as DataValidationRule['type'])}
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
              >
                <option value="list">បញ្ជីជ្រើសរើស (Dropdown List)</option>
                <option value="whole">ចំនួនគត់ (Whole Number)</option>
                <option value="decimal">លេខទសភាគ (Decimal)</option>
                <option value="textLength">ប្រវែងអក្សរ (Text Length)</option>
              </select>
              <input
                value={dvFormula1}
                onChange={(e) => setDvFormula1(e.target.value)}
                placeholder={dvType === 'list' ? 'ឧ. បានបង់,មិនទាន់បង់ ឬ $E$2:$E$6' : 'តម្លៃអប្បបរមា'}
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] font-mono text-[11px] outline-none"
              />
              <input
                value={dvPrompt}
                onChange={(e) => setDvPrompt(e.target.value)}
                placeholder="សារណែនាំ (ស្រេចចិត្ត)"
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
              />
              <button
                type="button"
                onClick={() => {
                  const trimmed = dvFormula1.trim();
                  if (!trimmed) return;
                  const normalizedF1 =
                    dvType === 'list' && !trimmed.startsWith('"') && !trimmed.includes('!') && !trimmed.includes('$') && trimmed.includes(',')
                      ? `"${trimmed}"`
                      : trimmed;
                  onAddValidationRule({
                    sqref: selectionRef,
                    type: dvType,
                    formula1: normalizedF1,
                    allowBlank: true,
                    prompt: dvPrompt.trim() || undefined,
                  });
                }}
                className="w-full h-8 rounded-md bg-[#107C41] hover:bg-[#0A5A2F] text-white font-semibold inline-flex items-center justify-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>រក្សាទុក Validation</span>
              </button>
            </div>

            <div className="space-y-1.5">
              <div className="font-semibold text-slate-600 dark:text-slate-400">
                Validation បច្ចុប្បន្ន ({dvRules.length})
              </div>
              {dvRules.length === 0 ? (
                <p className="text-[11px] text-slate-400">មិនទាន់មាន Data Validation ទេ។</p>
              ) : (
                dvRules.map((r, idx) => (
                  <div
                    key={`${r.sqref}-${idx}`}
                    className="p-2 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="font-mono text-[11px] font-semibold text-slate-800 dark:text-slate-200 truncate">
                        {r.sqref} · {r.type}
                      </div>
                      <div className="font-mono text-[10px] text-slate-500 truncate">{r.formula1}</div>
                    </div>
                    <button
                      onClick={() => onDeleteValidationRule(idx)}
                      className="text-slate-400 hover:text-red-500 p-1 cursor-pointer shrink-0"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))
              )}
            </div>
          </>
        )}

        {/* === NAME MANAGER (DEFINED NAMES) === */}
        {drawer === 'names' && (
          <>
            <div className="space-y-2 pb-3 border-b border-slate-200 dark:border-slate-800">
              <div className="font-semibold text-slate-800 dark:text-slate-200">
                បន្ថែមឈ្មោះតំបន់ (Named Range)
              </div>
              <input
                value={dnName}
                onChange={(e) => setDnName(e.target.value)}
                placeholder="ឈ្មោះ (ឧ. VAT_RATE ឬ SalesData)"
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] font-mono text-[11px] outline-none"
              />
              <input
                value={dnRef}
                onChange={(e) => setDnRef(e.target.value)}
                placeholder={defaultFullRef}
                className="w-full h-8 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] font-mono text-[11px] outline-none"
              />
              <button
                type="button"
                onClick={() => {
                  const cleanName = dnName.trim().replace(/\s+/g, '_');
                  if (!cleanName) return;
                  onAddDefinedName({ name: cleanName, ref: (dnRef.trim() || defaultFullRef) });
                  setDnName('');
                  setDnRef('');
                }}
                className="w-full h-8 rounded-md bg-[#107C41] hover:bg-[#0A5A2F] text-white font-semibold inline-flex items-center justify-center gap-1 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>បន្ថែមឈ្មោះ</span>
              </button>
            </div>

            <div className="space-y-1.5">
              <div className="font-semibold text-slate-600 dark:text-slate-400">
                ឈ្មោះដែលបានកំណត់ ({definedNames.length})
              </div>
              {definedNames.length === 0 ? (
                <p className="text-[11px] text-slate-400">មិនទាន់មាន Named Range ទេ។</p>
              ) : (
                definedNames.map((d, idx) => (
                  <div
                    key={`${d.name}-${idx}`}
                    className="p-2 rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] flex items-center justify-between gap-2"
                  >
                    <button
                      onClick={() => onJumpToRef(d.ref)}
                      className="min-w-0 text-left cursor-pointer"
                      title="ទៅកាន់ទីតាំង"
                    >
                      <div className="font-mono text-[11px] font-semibold text-[#107C41] dark:text-[#34D399] truncate">
                        {d.name}
                      </div>
                      <div className="font-mono text-[10px] text-slate-500 truncate">{d.ref}</div>
                    </button>
                    <button
                      onClick={() => onDeleteDefinedName(idx)}
                      className="text-slate-400 hover:text-red-500 p-1 cursor-pointer shrink-0"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))
              )}
            </div>
          </>
        )}
      </div>
    </aside>
  );
}
