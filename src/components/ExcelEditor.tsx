import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpZA,
  Bold,
  Check,
  Download,
  Grid,
  Italic,
  Merge,
  Minus,
  Plus,
  Redo2,
  Search,
  Sigma,
  Snowflake,
  Trash2,
  Underline,
  Undo2,
  WrapText,
  X,
} from 'lucide-react';
import type { CellStyle, SheetData, WorkbookData } from '../types/office';
import {
  EXCEL_FORMULA_CATALOG,
  createEmptySheet,
  createWorkbookEvaluator,
  exportSheetToCsv,
  exportWorkbookToXlsx,
} from '../utils/excelEngine';
import { colIndexToLetter, formatCellDisplay } from '../utils/numberFormat';

interface ExcelEditorProps {
  title: string;
  workbook: WorkbookData;
  onChangeWorkbook: (wb: WorkbookData) => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

interface CellCoord {
  r: number;
  c: number;
}

export function ExcelEditor({ title, workbook, onChangeWorkbook, onNotify }: ExcelEditorProps) {
  const [selected, setSelected] = useState<CellCoord>({ r: 0, c: 0 });
  const [rangeEnd, setRangeEnd] = useState<CellCoord>({ r: 0, c: 0 });
  const [editing, setEditing] = useState(false);
  const [editValue, setEditValue] = useState('');
  const [history, setHistory] = useState<WorkbookData[]>([]);
  const [future, setFuture] = useState<WorkbookData[]>([]);
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [renamingSheet, setRenamingSheet] = useState<number | null>(null);
  const [renameText, setRenameText] = useState('');
  const [showFormulaMenu, setShowFormulaMenu] = useState(false);
  const [showAutocomplete, setShowAutocomplete] = useState(false);

  const formulaInputRef = useRef<HTMLInputElement | null>(null);
  const gridContainerRef = useRef<HTMLDivElement | null>(null);
  const isSelectingRef = useRef(false);
  const resizeRef = useRef<{ col: number; startX: number; startW: number } | null>(null);

  const sheetIdx = Math.min(workbook.activeSheetIdx, workbook.sheets.length - 1);
  const sheet: SheetData = workbook.sheets[sheetIdx];

  // Live formula recalculation across ALL sheets via fast-formula-parser (supports Excel functions & cross-sheet refs)
  const evaluatedValues = useMemo(() => {
    const evaluator = createWorkbookEvaluator(workbook);
    return evaluator.evaluateSheet(sheetIdx);
  }, [workbook, sheetIdx]);

  // Merge lookup maps for fast O(1) rendering
  const { mergeOriginMap, mergeHiddenSet } = useMemo(() => {
    const origin = new Map<string, { rowSpan: number; colSpan: number }>();
    const hidden = new Set<string>();
    for (const m of sheet.merges) {
      origin.set(`${m.s.r},${m.s.c}`, {
        rowSpan: m.e.r - m.s.r + 1,
        colSpan: m.e.c - m.s.c + 1,
      });
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r !== m.s.r || c !== m.s.c) hidden.add(`${r},${c}`);
        }
      }
    }
    return { mergeOriginMap: origin, mergeHiddenSet: hidden };
  }, [sheet.merges]);

  const rawSelectedVal = sheet.rows[selected.r]?.[selected.c];
  const selectedStr = rawSelectedVal === null || rawSelectedVal === undefined ? '' : String(rawSelectedVal);

  useEffect(() => {
    if (!editing) {
      setEditValue(selectedStr);
    }
  }, [selected, sheetIdx, selectedStr, editing]);

  // Selection range stats for status bar
  const selectionBounds = useMemo(() => {
    return {
      r1: Math.min(selected.r, rangeEnd.r),
      r2: Math.max(selected.r, rangeEnd.r),
      c1: Math.min(selected.c, rangeEnd.c),
      c2: Math.max(selected.c, rangeEnd.c),
    };
  }, [selected, rangeEnd]);

  const selectionStats = useMemo(() => {
    const nums: number[] = [];
    let nonEmpty = 0;
    for (let r = selectionBounds.r1; r <= selectionBounds.r2; r++) {
      for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) {
        const v = evaluatedValues[r]?.[c];
        if (v !== null && v !== undefined && v !== '') {
          nonEmpty++;
          if (typeof v === 'number' && Number.isFinite(v)) nums.push(v);
        }
      }
    }
    if (nonEmpty <= 1 && nums.length === 0) return null;
    const sum = nums.reduce((a, b) => a + b, 0);
    return {
      count: nonEmpty,
      sum: nums.length ? sum : null,
      avg: nums.length ? sum / nums.length : null,
      min: nums.length ? Math.min(...nums) : null,
      max: nums.length ? Math.max(...nums) : null,
    };
  }, [selectionBounds, evaluatedValues]);

  // Autocomplete suggestions when typing a formula
  const formulaSuggestions = useMemo(() => {
    if (!editValue.startsWith('=')) return [];
    const match = editValue.match(/([A-Z]+)$/i);
    if (!match) return [];
    const prefix = match[1].toUpperCase();
    return EXCEL_FORMULA_CATALOG.filter((f) => f.name.startsWith(prefix)).slice(0, 6);
  }, [editValue]);

  const commitWorkbook = (next: WorkbookData, recordHistory = true) => {
    if (recordHistory) {
      setHistory((h) => [...h.slice(-24), workbook]);
      setFuture([]);
    }
    onChangeWorkbook(next);
  };

  const updateCurrentSheet = (updater: (s: SheetData) => SheetData, recordHistory = true) => {
    const nextSheets = workbook.sheets.map((s, i) => (i === sheetIdx ? updater(s) : s));
    commitWorkbook({ ...workbook, sheets: nextSheets }, recordHistory);
  };

  const parseInputValue = (val: string): string | number | boolean | null => {
    if (val === '') return null;
    if (val.startsWith('=')) return val;
    if (val.toUpperCase() === 'TRUE') return true;
    if (val.toUpperCase() === 'FALSE') return false;
    const trimmed = val.trim();
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
      const n = Number(trimmed);
      if (Number.isFinite(n)) return n;
    }
    return val;
  };

  const commitCellValue = (r: number, c: number, val: string) => {
    updateCurrentSheet((s) => {
      const nextRows = s.rows.map((row, ri) => {
        if (ri !== r) return row;
        const copy = [...row];
        copy[c] = parseInputValue(val);
        return copy;
      });
      return { ...s, rows: nextRows };
    });
    setEditing(false);
    setShowAutocomplete(false);
  };

  const undo = () => {
    if (history.length === 0) return;
    const prev = history[history.length - 1];
    setHistory((h) => h.slice(0, -1));
    setFuture((f) => [workbook, ...f.slice(0, 24)]);
    onChangeWorkbook(prev);
  };

  const redo = () => {
    if (future.length === 0) return;
    const next = future[0];
    setFuture((f) => f.slice(1));
    setHistory((h) => [...h.slice(-24), workbook]);
    onChangeWorkbook(next);
  };

  const applyStyleToSelection = (updater: (prev: CellStyle) => CellStyle) => {
    updateCurrentSheet((s) => {
      const nextStyles = { ...s.styles };
      for (let r = selectionBounds.r1; r <= selectionBounds.r2; r++) {
        for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) {
          const k = `${r},${c}`;
          nextStyles[k] = updater(nextStyles[k] || {});
        }
      }
      return { ...s, styles: nextStyles };
    });
  };

  const selectedStyle = sheet.styles[`${selected.r},${selected.c}`] || {};

  // Keyboard navigation & shortcuts
  useEffect(() => {
    const onGlobalKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const inInput = target?.tagName === 'INPUT' || target?.tagName === 'TEXTAREA' || target?.isContentEditable;

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z' && !inInput) {
        e.preventDefault();
        if (e.shiftKey) redo();
        else undo();
        return;
      }
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'y' && !inInput) {
        e.preventDefault();
        redo();
        return;
      }
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'c' && !inInput) {
        const lines: string[] = [];
        for (let r = selectionBounds.r1; r <= selectionBounds.r2; r++) {
          const cols: string[] = [];
          for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) {
            const val = sheet.rows[r]?.[c];
            cols.push(val === null || val === undefined ? '' : String(val));
          }
          lines.push(cols.join('\t'));
        }
        navigator.clipboard?.writeText(lines.join('\n')).catch(() => {});
        return;
      }

      if (inInput) return;

      const maxR = sheet.rows.length - 1;
      const maxC = (sheet.rows[0]?.length ?? 1) - 1;

      if (e.key === 'ArrowDown') {
        e.preventDefault();
        const next = { r: Math.min(maxR, selected.r + 1), c: selected.c };
        setSelected(next);
        if (!e.shiftKey) setRangeEnd(next);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        const next = { r: Math.max(0, selected.r - 1), c: selected.c };
        setSelected(next);
        if (!e.shiftKey) setRangeEnd(next);
      } else if (e.key === 'ArrowRight' || e.key === 'Tab') {
        e.preventDefault();
        const next = { r: selected.r, c: Math.min(maxC, selected.c + 1) };
        setSelected(next);
        if (!e.shiftKey) setRangeEnd(next);
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault();
        const next = { r: selected.r, c: Math.max(0, selected.c - 1) };
        setSelected(next);
        if (!e.shiftKey) setRangeEnd(next);
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault();
        setEditing(true);
        setTimeout(() => formulaInputRef.current?.focus(), 0);
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        updateCurrentSheet((s) => {
          const nextRows = s.rows.map((row, ri) => {
            if (ri < selectionBounds.r1 || ri > selectionBounds.r2) return row;
            const copy = [...row];
            for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) copy[c] = null;
            return copy;
          });
          return { ...s, rows: nextRows };
        });
      } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        setEditing(true);
        setEditValue(e.key);
        setShowAutocomplete(e.key === '=');
        setTimeout(() => formulaInputRef.current?.focus(), 0);
      }
    };

    window.addEventListener('keydown', onGlobalKeyDown);
    return () => window.removeEventListener('keydown', onGlobalKeyDown);
  });

  // Paste TSV multi-cell data
  const handlePaste = (e: React.ClipboardEvent) => {
    const target = e.target as HTMLElement | null;
    if (target?.tagName === 'INPUT') return;
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    const pastedRows = text.replace(/\r/g, '').split('\n').filter((l, i, arr) => l.length > 0 || i < arr.length - 1);
    updateCurrentSheet((s) => {
      const nextRows = s.rows.map((r) => [...r]);
      pastedRows.forEach((line, dr) => {
        const cols = line.split('\t');
        const tr = selected.r + dr;
        if (tr >= nextRows.length) return;
        cols.forEach((cellVal, dc) => {
          const tc = selected.c + dc;
          if (tc < nextRows[tr].length) nextRows[tr][tc] = parseInputValue(cellVal);
        });
      });
      return { ...s, rows: nextRows };
    });
    onNotify('បានបិទភ្ជាប់ទិន្នន័យ', 'success');
  };

  // Column resize pointer drag
  useEffect(() => {
    const onMove = (e: PointerEvent) => {
      if (!resizeRef.current) return;
      const { col, startX, startW } = resizeRef.current;
      const newW = Math.max(48, Math.min(460, startW + (e.clientX - startX)));
      const nextWidths = [...sheet.colWidths];
      nextWidths[col] = newW;
      updateCurrentSheet((s) => ({ ...s, colWidths: nextWidths }), false);
    };
    const onUp = () => {
      resizeRef.current = null;
      isSelectingRef.current = false;
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
  });

  // Auto Formula helper
  const insertAutoFunction = (fnName: string) => {
    setShowFormulaMenu(false);
    const colLetter = colIndexToLetter(selected.c);
    // Find contiguous cells above
    let startRow = selected.r - 1;
    while (startRow >= 0 && sheet.rows[startRow]?.[selected.c] !== null && sheet.rows[startRow]?.[selected.c] !== '') {
      startRow--;
    }
    const rStart = Math.max(1, startRow + 2);
    const rEnd = Math.max(1, selected.r);
    if (selected.r === 0 || rEnd < rStart) {
      setEditing(true);
      setEditValue(`=${fnName}(`);
      formulaInputRef.current?.focus();
      return;
    }
    const formula = `=${fnName}(${colLetter}${rStart}:${colLetter}${rEnd})`;
    commitCellValue(selected.r, selected.c, formula);
  };

  const toggleMerge = () => {
    const { r1, r2, c1, c2 } = selectionBounds;
    if (r1 === r2 && c1 === c2) {
      // Unmerge if currently merged
      updateCurrentSheet((s) => ({
        ...s,
        merges: s.merges.filter((m) => !(m.s.r === r1 && m.s.c === c1)),
      }));
      return;
    }
    updateCurrentSheet((s) => {
      const filtered = s.merges.filter(
        (m) => m.e.r < r1 || m.s.r > r2 || m.e.c < c1 || m.s.c > c2
      );
      filtered.push({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } });
      return { ...s, merges: filtered };
    });
    onNotify('បានបញ្ចូលក្រឡា (Merge)', 'success');
  };

  const sortColumn = (asc: boolean) => {
    const startR = sheet.freezeRow || 0;
    const col = selected.c;
    updateCurrentSheet((s) => {
      const headerRows = s.rows.slice(0, startR);
      const bodyRows = s.rows.slice(startR);
      const nonEmptyIdx: number[] = [];
      bodyRows.forEach((row, i) => {
        if (row.some((v) => v !== null && v !== undefined && v !== '')) nonEmptyIdx.push(i);
      });
      if (nonEmptyIdx.length <= 1) return s;
      const lastIdx = nonEmptyIdx[nonEmptyIdx.length - 1];
      const toSort = bodyRows.slice(0, lastIdx + 1);
      const tail = bodyRows.slice(lastIdx + 1);

      toSort.sort((a, b) => {
        const va = a[col];
        const vb = b[col];
        if (va === null || va === '') return 1;
        if (vb === null || vb === '') return -1;
        const na = Number(va);
        const nb = Number(vb);
        if (!isNaN(na) && !isNaN(nb)) return asc ? na - nb : nb - na;
        return asc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
      });
      return { ...s, rows: [...headerRows, ...toSort, ...tail] };
    });
    onNotify(asc ? 'បានតម្រៀប A → Z' : 'បានតម្រៀប Z → A', 'success');
  };

  const addRow = () => {
    updateCurrentSheet((s) => ({
      ...s,
      rows: [...s.rows, new Array(s.rows[0]?.length ?? 14).fill(null)],
      rowHeights: [...s.rowHeights, 28],
    }));
  };

  const addCol = () => {
    updateCurrentSheet((s) => ({
      ...s,
      rows: s.rows.map((r) => [...r, null]),
      colWidths: [...s.colWidths, 110],
    }));
  };

  const handleReplaceAll = () => {
    if (!findQuery) return;
    let count = 0;
    updateCurrentSheet((s) => ({
      ...s,
      rows: s.rows.map((row) =>
        row.map((val) => {
          if (typeof val === 'string' && val.includes(findQuery)) {
            const parts = val.split(findQuery);
            count += parts.length - 1;
            return parts.join(replaceQuery);
          }
          return val;
        })
      ),
    }));
    onNotify(count > 0 ? `បានជំនួស ${count} ក្រឡា` : 'រកមិនឃើញទិន្នន័យ', count > 0 ? 'success' : 'info');
  };

  const addSheet = () => {
    const newName = `Sheet${workbook.sheets.length + 1}`;
    commitWorkbook({
      sheets: [...workbook.sheets, createEmptySheet(newName)],
      activeSheetIdx: workbook.sheets.length,
    });
    setSelected({ r: 0, c: 0 });
    setRangeEnd({ r: 0, c: 0 });
  };

  const deleteSheet = (idx: number) => {
    if (workbook.sheets.length <= 1) {
      onNotify('ត្រូវមានយ៉ាងតិច ១ សន្លឹក', 'error');
      return;
    }
    const nextSheets = workbook.sheets.filter((_, i) => i !== idx);
    commitWorkbook({
      sheets: nextSheets,
      activeSheetIdx: Math.max(0, Math.min(idx, nextSheets.length - 1)),
    });
  };

  const saveRenameSheet = (idx: number) => {
    const clean = renameText.trim();
    setRenamingSheet(null);
    if (!clean) return;
    const oldName = workbook.sheets[idx].name;
    if (clean === oldName) return;
    const nextSheets = workbook.sheets.map((s, i) => (i === idx ? { ...s, name: clean } : s));
    commitWorkbook({ ...workbook, sheets: nextSheets });
  };

  const activeRefLabel = `${colIndexToLetter(selected.c)}${selected.r + 1}`;
  const btnCls =
    'inline-flex items-center justify-center gap-1 h-8 px-2 rounded-md text-xs text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer';

  return (
    <div className="flex-1 flex flex-col overflow-hidden bg-white dark:bg-[#14171D]" onPaste={handlePaste}>
      {/* Ribbon Toolbar */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-1 overflow-x-auto shrink-0">
        <button onClick={undo} disabled={history.length === 0} className={`${btnCls} disabled:opacity-35`} title="ត្រឡប់ក្រោយ">
          <Undo2 className="w-3.5 h-3.5" />
        </button>
        <button onClick={redo} disabled={future.length === 0} className={`${btnCls} disabled:opacity-35`} title="ធ្វើឡើងវិញ">
          <Redo2 className="w-3.5 h-3.5" />
        </button>
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <button
          onClick={() => applyStyleToSelection((p) => ({ ...p, bold: !p.bold }))}
          className={`${btnCls} ${selectedStyle.bold ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="ដិត"
        >
          <Bold className="w-3.5 h-3.5" />
        </button>
        <button
          onClick={() => applyStyleToSelection((p) => ({ ...p, italic: !p.italic }))}
          className={`${btnCls} ${selectedStyle.italic ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="ទ្រេត"
        >
          <Italic className="w-3.5 h-3.5" />
        </button>
        <button
          onClick={() => applyStyleToSelection((p) => ({ ...p, underline: !p.underline }))}
          className={`${btnCls} ${selectedStyle.underline ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="គូសបន្ទាត់ក្រោម"
        >
          <Underline className="w-3.5 h-3.5" />
        </button>
        <label className="inline-flex items-center gap-1 h-8 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌អក្សរ">
          <span className="text-xs font-semibold text-slate-700 dark:text-slate-200">A</span>
          <input
            type="color"
            value={selectedStyle.color || '#111827'}
            onChange={(e) => applyStyleToSelection((p) => ({ ...p, color: e.target.value }))}
            className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
          />
        </label>
        <label className="inline-flex items-center gap-1 h-8 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌ផ្ទៃក្រឡា">
          <span className="w-3.5 h-3.5 rounded-xs border border-slate-300" style={{ backgroundColor: selectedStyle.bg || '#FFFFFF' }} />
          <input
            type="color"
            value={selectedStyle.bg || '#FFFFFF'}
            onChange={(e) => applyStyleToSelection((p) => ({ ...p, bg: e.target.value }))}
            className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
          />
        </label>
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'left' }))} className={btnCls} title="ឆ្វេង">
          <AlignLeft className="w-3.5 h-3.5" />
        </button>
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'center' }))} className={btnCls} title="កណ្តាល">
          <AlignCenter className="w-3.5 h-3.5" />
        </button>
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'right' }))} className={btnCls} title="ស្តាំ">
          <AlignRight className="w-3.5 h-3.5" />
        </button>
        <button
          onClick={() => applyStyleToSelection((p) => ({ ...p, wrap: !p.wrap }))}
          className={`${btnCls} ${selectedStyle.wrap ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="Wrap Text"
        >
          <WrapText className="w-3.5 h-3.5" />
        </button>
        <button
          onClick={() => applyStyleToSelection((p) => ({ ...p, border: !p.border }))}
          className={`${btnCls} ${selectedStyle.border ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="ស៊ុមក្រឡា"
        >
          <Grid className="w-3.5 h-3.5" />
        </button>
        <button onClick={toggleMerge} className={btnCls} title="Merge / Unmerge Cells">
          <Merge className="w-3.5 h-3.5" />
          <span className="hidden lg:inline">Merge</span>
        </button>
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '#,##0" ៛"' }))} className={btnCls} title="រៀល">
          ៛
        </button>
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '$#,##0.00' }))} className={btnCls} title="ដុល្លារ">
          $
        </button>
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '0.0%' }))} className={btnCls} title="ភាគរយ">
          %
        </button>
        <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '#,##0.00' }))} className={btnCls} title="លេខទសភាគ">
          .00
        </button>
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <div className="relative shrink-0">
          <button
            onClick={() => setShowFormulaMenu((v) => !v)}
            className={`${btnCls} text-[#107C41] dark:text-[#34D399] font-semibold`}
          >
            <Sigma className="w-3.5 h-3.5" />
            <span>AutoSum</span>
          </button>
          {showFormulaMenu && (
            <div className="absolute left-0 top-9 z-40 w-44 rounded-lg bg-white dark:bg-[#1E232B] border border-slate-200 dark:border-slate-700 shadow-lg py-1 text-xs">
              {['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].map((fn) => (
                <button
                  key={fn}
                  onClick={() => insertAutoFunction(fn)}
                  className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 font-mono text-slate-800 dark:text-slate-200 cursor-pointer"
                >
                  ={fn}()
                </button>
              ))}
            </div>
          )}
        </div>
        <button onClick={() => sortColumn(true)} className={btnCls} title="តម្រៀប A-Z">
          <ArrowDownAZ className="w-3.5 h-3.5" />
        </button>
        <button onClick={() => sortColumn(false)} className={btnCls} title="តម្រៀប Z-A">
          <ArrowUpZA className="w-3.5 h-3.5" />
        </button>
        <button
          onClick={() => updateCurrentSheet((s) => ({ ...s, freezeRow: s.freezeRow ? 0 : 1 }))}
          className={`${btnCls} ${sheet.freezeRow ? 'bg-[#107C41]/15 text-[#107C41]' : ''}`}
          title="បង្កកជួរទី ១"
        >
          <Snowflake className="w-3.5 h-3.5" />
        </button>
        <button onClick={() => setFindOpen((v) => !v)} className={btnCls} title="ស្វែងរក">
          <Search className="w-3.5 h-3.5" />
        </button>
        <button onClick={addRow} className={btnCls} title="បន្ថែមជួរដេក">
          <Plus className="w-3.5 h-3.5" />
          <span className="hidden xl:inline">ជួរដេក</span>
        </button>
        <button onClick={addCol} className={btnCls} title="បន្ថែមជួរឈរ">
          <Plus className="w-3.5 h-3.5" />
          <span className="hidden xl:inline">ជួរឈរ</span>
        </button>

        <div className="ml-auto flex items-center gap-1 shrink-0 pl-2">
          <button
            onClick={() => {
              exportWorkbookToXlsx(workbook, title || 'workbook');
              onNotify('បាននាំចេញ .XLSX ដោយរក្សារូបមន្ត', 'success');
            }}
            className={`${btnCls} bg-[#107C41] hover:bg-[#0A5A2F] text-white! font-semibold px-2.5`}
          >
            <Download className="w-3.5 h-3.5" />
            <span>.XLSX</span>
          </button>
          <button
            onClick={() => {
              exportSheetToCsv(sheet, evaluatedValues, title || sheet.name);
              onNotify('បាននាំចេញ .CSV រួចរាល់', 'success');
            }}
            className={`${btnCls} text-[#107C41] dark:text-[#34D399] font-medium`}
          >
            .CSV
          </button>
        </div>
      </div>

      {/* Find & Replace */}
      {findOpen && (
        <div className="no-print bg-slate-50 dark:bg-[#171A21] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex flex-wrap items-center gap-2 text-xs shrink-0">
          <input
            value={findQuery}
            onChange={(e) => setFindQuery(e.target.value)}
            placeholder="ស្វែងរក..."
            className="h-7 px-2.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
          />
          <input
            value={replaceQuery}
            onChange={(e) => setReplaceQuery(e.target.value)}
            placeholder="ជំនួសដោយ..."
            className="h-7 px-2.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
          />
          <button onClick={handleReplaceAll} className="h-7 px-3 rounded-md bg-[#107C41] text-white font-medium cursor-pointer">
            ជំនួសទាំងអស់
          </button>
          <button onClick={() => setFindOpen(false)} className="h-7 w-7 flex items-center justify-center text-slate-500 ml-auto cursor-pointer">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Formula Bar with live autocomplete */}
      <div className="no-print relative bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-2 shrink-0">
        <span className="min-w-12 h-7 px-2 inline-flex items-center justify-center text-xs font-mono font-semibold rounded-md bg-slate-100 dark:bg-slate-800 text-slate-800 dark:text-slate-200 border border-slate-200 dark:border-slate-700">
          {activeRefLabel}
        </span>
        <span className="text-xs font-serif italic text-slate-400 select-none">fx</span>
        <div className="relative flex-1 min-w-0">
          <input
            ref={formulaInputRef}
            type="text"
            value={editing ? editValue : selectedStr}
            onFocus={() => setEditing(true)}
            onChange={(e) => {
              setEditing(true);
              setEditValue(e.target.value);
              setShowAutocomplete(e.target.value.startsWith('='));
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                commitCellValue(selected.r, selected.c, editValue);
                const next = { r: Math.min(sheet.rows.length - 1, selected.r + 1), c: selected.c };
                setSelected(next);
                setRangeEnd(next);
              } else if (e.key === 'Escape') {
                setEditing(false);
                setEditValue(selectedStr);
                setShowAutocomplete(false);
                formulaInputRef.current?.blur();
              }
            }}
            placeholder="បញ្ចូលតម្លៃ ឬរូបមន្ត (ឧ. =SUM(D2:D7), =IF(E2>=D2,&quot;ល្អ&quot;,&quot;ទាប&quot;), =VLOOKUP(...))"
            className="w-full h-7 px-2.5 text-xs font-mono rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] text-slate-900 dark:text-slate-100 outline-none focus:ring-1 focus:ring-[#107C41]"
          />
          {showAutocomplete && formulaSuggestions.length > 0 && (
            <div className="absolute left-0 top-8 z-50 w-full max-w-md rounded-lg bg-white dark:bg-[#1E232B] border border-slate-200 dark:border-slate-700 shadow-lg py-1">
              {formulaSuggestions.map((f) => (
                <button
                  key={f.name}
                  type="button"
                  onMouseDown={(e) => {
                    e.preventDefault();
                    setEditValue((prev) => prev.replace(/([A-Z]+)$/i, `${f.name}(`));
                    setShowAutocomplete(false);
                  }}
                  className="w-full px-3 py-1.5 text-left hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center justify-between gap-3 cursor-pointer"
                >
                  <span className="font-mono text-xs font-semibold text-[#107C41] dark:text-[#34D399]">{f.syntax}</span>
                  <span className="text-[11px] text-slate-500 dark:text-slate-400 truncate">{f.desc}</span>
                </button>
              ))}
            </div>
          )}
        </div>
        <button
          onClick={() => commitCellValue(selected.r, selected.c, editing ? editValue : selectedStr)}
          className="h-7 px-2.5 rounded-md bg-[#107C41] hover:bg-[#0A5A2F] text-white text-xs font-semibold flex items-center justify-center cursor-pointer"
          title="អនុវត្ត"
        >
          <Check className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Spreadsheet Grid */}
      <div ref={gridContainerRef} className="flex-1 overflow-auto relative bg-white dark:bg-[#14171D]">
        <table className="sheet-table text-xs tabular-nums">
          <thead>
            <tr>
              <th className="sticky top-0 left-0 z-30 w-11 min-w-11 h-7 bg-slate-100 dark:bg-[#1F242D] border-r border-b border-slate-300 dark:border-slate-700" />
              {sheet.rows[0]?.map((_, c) => {
                const w = sheet.colWidths[c] || 110;
                const isColSelected = c >= selectionBounds.c1 && c <= selectionBounds.c2;
                return (
                  <th
                    key={c}
                    style={{ width: w, minWidth: w }}
                    className={`sticky top-0 z-20 h-7 font-medium select-none border-r border-b border-slate-300 dark:border-slate-700 relative ${
                      isColSelected
                        ? 'bg-[#E8F5E9] dark:bg-emerald-950/60 text-[#107C41] dark:text-[#34D399] font-semibold'
                        : 'bg-slate-100 dark:bg-[#1F242D] text-slate-600 dark:text-slate-300'
                    }`}
                  >
                    {colIndexToLetter(c)}
                    <div
                      onPointerDown={(e) => {
                        e.stopPropagation();
                        resizeRef.current = { col: c, startX: e.clientX, startW: w };
                      }}
                      className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-[#107C41]/50"
                    />
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {sheet.rows.map((row, r) => {
              const rowH = sheet.rowHeights[r] || 28;
              const isRowSelected = r >= selectionBounds.r1 && r <= selectionBounds.r2;
              const isFrozen = Boolean(sheet.freezeRow && r < sheet.freezeRow);
              return (
                <tr key={r} style={{ height: rowH }}>
                  <td
                    className={`sticky left-0 ${isFrozen ? 'z-20' : 'z-10'} w-11 min-w-11 text-center font-medium select-none border-r border-b border-slate-300 dark:border-slate-700 ${
                      isRowSelected
                        ? 'bg-[#E8F5E9] dark:bg-emerald-950/60 text-[#107C41] dark:text-[#34D399] font-semibold'
                        : 'bg-slate-100 dark:bg-[#1F242D] text-slate-500 dark:text-slate-400'
                    }`}
                    style={isFrozen ? { top: 28 + r * 28 } : undefined}
                  >
                    {r + 1}
                  </td>
                  {row.map((_, c) => {
                    const key = `${r},${c}`;
                    if (mergeHiddenSet.has(key)) return null;
                    const mergeSpan = mergeOriginMap.get(key);
                    const st = sheet.styles[key] || {};
                    const evalVal = evaluatedValues[r]?.[c];
                    const display = formatCellDisplay(evalVal, st.numFmt);
                    const isError = typeof display === 'string' && display.startsWith('#');
                    const isActive = selected.r === r && selected.c === c;
                    const inSel =
                      r >= selectionBounds.r1 &&
                      r <= selectionBounds.r2 &&
                      c >= selectionBounds.c1 &&
                      c <= selectionBounds.c2;

                    const defaultAlign = typeof evalVal === 'number' ? 'right' : 'left';
                    const align = st.align || defaultAlign;

                    return (
                      <td
                        key={c}
                        colSpan={mergeSpan?.colSpan}
                        rowSpan={mergeSpan?.rowSpan}
                        onPointerDown={() => {
                          if (editing && (selected.r !== r || selected.c !== c)) {
                            commitCellValue(selected.r, selected.c, editValue);
                          }
                          setSelected({ r, c });
                          setRangeEnd({ r, c });
                          isSelectingRef.current = true;
                        }}
                        onPointerEnter={() => {
                          if (isSelectingRef.current) setRangeEnd({ r, c });
                        }}
                        onDoubleClick={() => {
                          setSelected({ r, c });
                          setRangeEnd({ r, c });
                          setEditing(true);
                          setEditValue(sheet.rows[r]?.[c] == null ? '' : String(sheet.rows[r][c]));
                          setTimeout(() => formulaInputRef.current?.focus(), 0);
                        }}
                        className={`px-2 py-0.5 cursor-cell select-none border-r border-b ${
                          st.border
                            ? 'border-slate-400 dark:border-slate-500'
                            : 'border-slate-200 dark:border-slate-800'
                        } ${st.wrap ? 'whitespace-normal leading-snug' : 'whitespace-nowrap overflow-hidden text-ellipsis'} ${
                          isError ? 'text-red-600 dark:text-red-400 font-semibold' : ''
                        } ${inSel && !isActive ? 'bg-[#107C41]/10 dark:bg-emerald-500/15' : ''} ${
                          isFrozen ? 'sticky z-10' : ''
                        }`}
                        style={{
                          backgroundColor:
                            inSel && !isActive ? undefined : st.bg ? st.bg : undefined,
                          color: isError
                            ? undefined
                            : st.color
                              ? st.color
                              : undefined,
                          fontWeight: st.bold ? 700 : 400,
                          fontStyle: st.italic ? 'italic' : 'normal',
                          textDecoration: st.underline ? 'underline' : 'none',
                          textAlign: align,
                          verticalAlign: st.vAlign || 'middle',
                          fontSize: st.fontSize ? `${st.fontSize}px` : undefined,
                          outline: isActive ? '2px solid #107C41' : undefined,
                          outlineOffset: isActive ? '-2px' : undefined,
                          top: isFrozen ? 28 + r * 28 : undefined,
                        }}
                      >
                        {display}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* Sheet Tabs + Live Selection Summary Bar */}
      <div className="no-print bg-slate-50 dark:bg-[#1A1E25] border-t border-slate-200 dark:border-slate-800 px-2 py-1 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-1 overflow-x-auto min-w-0">
          {workbook.sheets.map((s, idx) => {
            const active = idx === sheetIdx;
            return (
              <div
                key={`${s.name}-${idx}`}
                className={`group flex items-center gap-1 px-2.5 h-7 rounded-md text-xs transition-colors shrink-0 ${
                  active
                    ? 'bg-white dark:bg-[#252B36] text-[#107C41] dark:text-[#34D399] font-semibold border border-slate-200 dark:border-slate-700'
                    : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800 cursor-pointer'
                }`}
                onClick={() => {
                  commitWorkbook({ ...workbook, activeSheetIdx: idx }, false);
                  setSelected({ r: 0, c: 0 });
                  setRangeEnd({ r: 0, c: 0 });
                }}
                onDoubleClick={() => {
                  setRenamingSheet(idx);
                  setRenameText(s.name);
                }}
              >
                {renamingSheet === idx ? (
                  <input
                    autoFocus
                    value={renameText}
                    onChange={(e) => setRenameText(e.target.value)}
                    onBlur={() => saveRenameSheet(idx)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') saveRenameSheet(idx);
                      if (e.key === 'Escape') setRenamingSheet(null);
                    }}
                    className="w-24 bg-transparent outline-none text-xs"
                  />
                ) : (
                  <span>{s.name}</span>
                )}
                {workbook.sheets.length > 1 && active && (
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      deleteSheet(idx);
                    }}
                    className="ml-0.5 text-slate-400 hover:text-red-500 cursor-pointer"
                    title="លុបសន្លឹក"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                )}
              </div>
            );
          })}
          <button
            onClick={addSheet}
            className="h-7 w-7 rounded-md flex items-center justify-center text-slate-500 hover:bg-slate-200 dark:hover:bg-slate-800 shrink-0 cursor-pointer"
            title="បន្ថែមសន្លឹកថ្មី"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>

        {selectionStats && (
          <div className="hidden md:flex items-center gap-3 text-[11px] text-slate-600 dark:text-slate-300 font-mono tabular-nums pr-2 shrink-0">
            <span>រាប់: {selectionStats.count}</span>
            {selectionStats.sum !== null && (
              <>
                <span aria-hidden="true">·</span>
                <span>សរុប: {formatCellDisplay(selectionStats.sum, '#,##0.##')}</span>
                <span aria-hidden="true">·</span>
                <span>មធ្យម: {formatCellDisplay(selectionStats.avg, '#,##0.##')}</span>
                <span aria-hidden="true">·</span>
                <span>
                  {formatCellDisplay(selectionStats.min, '#,##0.##')}
                  <Minus className="w-2.5 h-2.5 inline mx-0.5" />
                  {formatCellDisplay(selectionStats.max, '#,##0.##')}
                </span>
              </>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
