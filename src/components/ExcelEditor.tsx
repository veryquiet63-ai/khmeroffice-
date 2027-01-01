import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowUpZA,
  BarChart3,
  Bold,
  Bookmark,
  Check,
  Code2,
  Columns,
  Download,
  Eraser,
  ExternalLink,
  Eye,
  EyeOff,
  Filter,
  Grid,
  Italic,
  Link2,
  ListChecks,
  Merge,
  MessageSquare,
  Minus,
  Plus,
  Printer,
  Redo2,
  Rows,
  Search,
  Sigma,
  Snowflake,
  Sparkles,
  Strikethrough,
  Trash2,
  Underline,
  Undo2,
  WrapText,
  X,
} from 'lucide-react';
import type {
  CellStyle,
  ConditionalFormatRule,
  DataValidationRule,
  DefinedName,
  SheetData,
  WorkbookData,
} from '../types/office';
import {
  EXCEL_FORMULA_CATALOG,
  createEmptySheet,
  createWorkbookEvaluator,
  evaluateConditionalFormat,
  exportSheetToCsv,
  exportWorkbookToXlsm,
  exportWorkbookToXlsx,
  isCellInSqref,
  parseRangeRef,
  resolveValidationListOptions,
} from '../utils/excelEngine';
import { colIndexToLetter, formatCellDisplay } from '../utils/numberFormat';
import { ExcelChartModal } from './ExcelChartModal';
import { ExcelDrawers, type ExcelDrawerType } from './ExcelDrawers';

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

type RibbonTab = 'home' | 'insert' | 'data' | 'view' | 'macro';

const CHART_PALETTE = ['#107C41', '#185ABD', '#C43E1C', '#D97706', '#7C3AED', '#0891B2'];
const ROW_HEADER_W = 44;
const COL_HEADER_H = 28;

function sanitizeHyperlink(raw?: string): { type: 'external' | 'internal' | 'invalid'; target: string } {
  if (!raw) return { type: 'invalid', target: '' };
  const trimmed = raw.trim();
  if (trimmed.startsWith('#')) return { type: 'internal', target: trimmed.slice(1) };
  if (/^(https?:\/\/|mailto:)/i.test(trimmed)) return { type: 'external', target: trimmed };
  if (/^[a-z0-9.-]+\.[a-z]{2,}(\/|$)/i.test(trimmed)) return { type: 'external', target: `https://${trimmed}` };
  return { type: 'invalid', target: '' };
}

function extractPrecedentRefs(formula: string): { r1: number; c1: number; r2: number; c2: number }[] {
  if (!formula.startsWith('=')) return [];
  const refs: { r1: number; c1: number; r2: number; c2: number }[] = [];
  const regex = /(?:'[^']+'!|[A-Za-z0-9_]+!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?/gi;
  let m: RegExpExecArray | null;
  while ((m = regex.exec(formula)) !== null) {
    // Skip cross-sheet refs for current-sheet highlight
    if (m[0].includes('!')) continue;
    const rangeStr = m[3] && m[4] ? `${m[1]}${m[2]}:${m[3]}${m[4]}` : `${m[1]}${m[2]}`;
    const parsed = parseRangeRef(rangeStr);
    if (parsed) refs.push({ r1: parsed.r1, c1: parsed.c1, r2: parsed.r2, c2: parsed.c2 });
  }
  return refs;
}

export function ExcelEditor({ title, workbook, onChangeWorkbook, onNotify }: ExcelEditorProps) {
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>('home');
  const [selected, setSelected] = useState<CellCoord>({ r: 0, c: 0 });
  const [rangeEnd, setRangeEnd] = useState<CellCoord>({ r: 0, c: 0 });
  const [editing, setEditing] = useState(false);
  const [editValue, setEditValue] = useState('');
  const [history, setHistory] = useState<WorkbookData[]>([]);
  const [future, setFuture] = useState<WorkbookData[]>([]);

  // Panels & modals
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [renamingSheet, setRenamingSheet] = useState<number | null>(null);
  const [renameText, setRenameText] = useState('');
  const [showFormulaMenu, setShowFormulaMenu] = useState(false);
  const [showAutocomplete, setShowAutocomplete] = useState(false);
  const [drawer, setDrawer] = useState<ExcelDrawerType>(null);
  const [chartOpen, setChartOpen] = useState(false);

  // View toggles
  const [showFormulas, setShowFormulas] = useState(false);
  const [showHidden, setShowHidden] = useState(false);
  const [showHiddenSheets, setShowHiddenSheets] = useState(false);

  // Cell Comment & Hyperlink editors
  const [commentEditor, setCommentEditor] = useState<{ r: number; c: number; text: string; author: string } | null>(null);
  const [linkEditor, setLinkEditor] = useState<{ r: number; c: number; url: string } | null>(null);

  // AutoFilter state per sheet index: map col -> allowed string values (null = all allowed)
  const [filterBySheet, setFilterBySheet] = useState<Record<number, Record<number, Set<string>>>>({});
  const [openFilterCol, setOpenFilterCol] = useState<number | null>(null);
  const [filterSearch, setFilterSearch] = useState('');

  const formulaInputRef = useRef<HTMLInputElement | null>(null);
  const isSelectingRef = useRef(false);
  const colResizeRef = useRef<{ col: number; startX: number; startW: number } | null>(null);
  const rowResizeRef = useRef<{ row: number; startY: number; startH: number } | null>(null);

  const sheetIdx = Math.min(workbook.activeSheetIdx, workbook.sheets.length - 1);
  const sheet: SheetData = workbook.sheets[sheetIdx];

  // Shared evaluator memoized per workbook so both grid & Data Validation list refs stay fast
  const evaluator = useMemo(() => createWorkbookEvaluator(workbook), [workbook]);
  const evaluatedValues = useMemo(() => evaluator.evaluateSheet(sheetIdx), [evaluator, sheetIdx]);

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

  const hiddenRowSet = useMemo(() => new Set(sheet.hiddenRows || []), [sheet.hiddenRows]);
  const hiddenColSet = useMemo(() => new Set(sheet.hiddenCols || []), [sheet.hiddenCols]);

  // Parse AutoFilter range
  const autoFilterRange = useMemo(() => {
    return sheet.autoFilterRef ? parseRangeRef(sheet.autoFilterRef) : null;
  }, [sheet.autoFilterRef]);

  const activeSheetFilters = useMemo(() => filterBySheet[sheetIdx] || {}, [filterBySheet, sheetIdx]);

  // Compute rows hidden by active AutoFilter
  const filteredOutRows = useMemo(() => {
    const out = new Set<number>();
    if (!autoFilterRange) return out;
    const filterEntries = Object.entries(activeSheetFilters);
    if (filterEntries.length === 0) return out;
    for (let r = autoFilterRange.r1 + 1; r <= Math.min(autoFilterRange.r2, sheet.rows.length - 1); r++) {
      for (const [colStr, allowed] of filterEntries) {
        const c = Number(colStr);
        const val = evaluatedValues[r]?.[c];
        const key = val === null || val === undefined || val === '' ? '(ទទេ)' : String(val);
        if (!allowed.has(key)) {
          out.add(r);
          break;
        }
      }
    }
    return out;
  }, [autoFilterRange, activeSheetFilters, evaluatedValues, sheet.rows.length]);

  // Cumulative sticky offsets for Freeze Panes (row + col)
  const frozenTopOffsets = useMemo(() => {
    const arr: number[] = [];
    let y = COL_HEADER_H;
    const count = sheet.freezeRow || 0;
    for (let r = 0; r < count; r++) {
      arr.push(y);
      if (showHidden || (!hiddenRowSet.has(r) && !filteredOutRows.has(r))) {
        y += sheet.rowHeights[r] || 28;
      }
    }
    return arr;
  }, [sheet.freezeRow, sheet.rowHeights, hiddenRowSet, filteredOutRows, showHidden]);

  const frozenLeftOffsets = useMemo(() => {
    const arr: number[] = [];
    let x = ROW_HEADER_W;
    const count = sheet.freezeCol || 0;
    for (let c = 0; c < count; c++) {
      arr.push(x);
      if (showHidden || !hiddenColSet.has(c)) {
        x += sheet.colWidths[c] || 110;
      }
    }
    return arr;
  }, [sheet.freezeCol, sheet.colWidths, hiddenColSet, showHidden]);

  const rawSelectedVal = sheet.rows[selected.r]?.[selected.c];
  const selectedStr = rawSelectedVal === null || rawSelectedVal === undefined ? '' : String(rawSelectedVal);

  useEffect(() => {
    if (!editing) {
      setEditValue(selectedStr);
    }
  }, [selected, sheetIdx, selectedStr, editing]);

  // Selection range bounds & reference string
  const selectionBounds = useMemo(() => {
    return {
      r1: Math.min(selected.r, rangeEnd.r),
      r2: Math.max(selected.r, rangeEnd.r),
      c1: Math.min(selected.c, rangeEnd.c),
      c2: Math.max(selected.c, rangeEnd.c),
    };
  }, [selected, rangeEnd]);

  const selectionRef = useMemo(() => {
    const { r1, r2, c1, c2 } = selectionBounds;
    const a = `${colIndexToLetter(c1)}${r1 + 1}`;
    const b = `${colIndexToLetter(c2)}${r2 + 1}`;
    return a === b ? a : `${a}:${b}`;
  }, [selectionBounds]);

  // Highlighted precedent cells while editing a formula
  const precedentRanges = useMemo(() => {
    if (!editing || !editValue.startsWith('=')) return [];
    return extractPrecedentRefs(editValue);
  }, [editing, editValue]);

  const isCellPrecedent = (r: number, c: number) => {
    for (const p of precedentRanges) {
      if (r >= p.r1 && r <= p.r2 && c >= p.c1 && c <= p.c2) return true;
    }
    return false;
  };

  // Selection range stats for status bar
  const selectionStats = useMemo(() => {
    const nums: number[] = [];
    let nonEmpty = 0;
    for (let r = selectionBounds.r1; r <= selectionBounds.r2; r++) {
      for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) {
        if (filteredOutRows.has(r)) continue;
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
  }, [selectionBounds, evaluatedValues, filteredOutRows]);

  // Autocomplete suggestions when typing a formula
  const formulaSuggestions = useMemo(() => {
    if (!editValue.startsWith('=')) return [];
    const match = editValue.match(/([A-Z]+)$/i);
    if (!match) return [];
    const prefix = match[1].toUpperCase();
    return EXCEL_FORMULA_CATALOG.filter((f) => f.name.startsWith(prefix)).slice(0, 7);
  }, [editValue]);

  // Build chart data from current selection (labels + numeric series)
  const chartData = useMemo(() => {
    if (!chartOpen) return { labels: [], series: [] };
    const { r1, r2, c1, c2 } = selectionBounds;
    const rowsCount = r2 - r1 + 1;
    const colsCount = c2 - c1 + 1;
    if (rowsCount < 1 || colsCount < 1) return { labels: [], series: [] };

    const firstRowHasText = Array.from({ length: colsCount }, (_, dc) => evaluatedValues[r1]?.[c1 + dc]).some(
      (v) => typeof v === 'string' && v.trim() !== '' && Number.isNaN(Number(v))
    );
    const dataStartR = colsCount > 1 && rowsCount > 1 && firstRowHasText ? r1 + 1 : r1;

    if (colsCount === 1) {
      const labels: string[] = [];
      const values: number[] = [];
      for (let r = dataStartR; r <= r2; r++) {
        labels.push(`ជួរ ${r + 1}`);
        const v = evaluatedValues[r]?.[c1];
        values.push(typeof v === 'number' && Number.isFinite(v) ? v : Number(v) || 0);
      }
      const header = dataStartR > r1 ? String(evaluatedValues[r1]?.[c1] || colIndexToLetter(c1)) : colIndexToLetter(c1);
      return { labels, series: [{ name: header, values, color: CHART_PALETTE[0] }] };
    }

    const labels: string[] = [];
    for (let r = dataStartR; r <= r2; r++) {
      const lv = evaluatedValues[r]?.[c1];
      labels.push(lv === null || lv === undefined || lv === '' ? `ជួរ ${r + 1}` : String(lv));
    }

    const series: { name: string; values: number[]; color: string }[] = [];
    for (let c = c1 + 1; c <= c2; c++) {
      const vals: number[] = [];
      let hasNum = false;
      for (let r = dataStartR; r <= r2; r++) {
        const raw = evaluatedValues[r]?.[c];
        const n = typeof raw === 'number' ? raw : Number(String(raw ?? '').replace(/[,$\s៛]/g, ''));
        if (!Number.isNaN(n) && Number.isFinite(n)) {
          hasNum = true;
          vals.push(n);
        } else {
          vals.push(0);
        }
      }
      if (hasNum) {
        const name =
          dataStartR > r1 && evaluatedValues[r1]?.[c] != null
            ? String(evaluatedValues[r1][c])
            : colIndexToLetter(c);
        series.push({
          name,
          values: vals,
          color: CHART_PALETTE[series.length % CHART_PALETTE.length],
        });
      }
    }
    return { labels, series };
  }, [chartOpen, selectionBounds, evaluatedValues]);

  // Unique values for the currently open AutoFilter column popover
  const openFilterOptions = useMemo(() => {
    if (openFilterCol === null || !autoFilterRange) return [];
    const seen = new Set<string>();
    for (let r = autoFilterRange.r1 + 1; r <= Math.min(autoFilterRange.r2, sheet.rows.length - 1); r++) {
      const v = evaluatedValues[r]?.[openFilterCol];
      seen.add(v === null || v === undefined || v === '' ? '(ទទេ)' : String(v));
    }
    const q = filterSearch.trim().toLowerCase();
    return Array.from(seen)
      .filter((s) => !q || s.toLowerCase().includes(q))
      .sort((a, b) => a.localeCompare(b));
  }, [openFilterCol, autoFilterRange, evaluatedValues, sheet.rows.length, filterSearch]);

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

  const clearSelectionFormat = () => {
    updateCurrentSheet((s) => {
      const nextStyles = { ...s.styles };
      for (let r = selectionBounds.r1; r <= selectionBounds.r2; r++) {
        for (let c = selectionBounds.c1; c <= selectionBounds.c2; c++) {
          delete nextStyles[`${r},${c}`];
        }
      }
      return { ...s, styles: nextStyles };
    });
    onNotify('បានសម្អាតទម្រង់ក្រឡា', 'info');
  };

  const selectedStyle = sheet.styles[`${selected.r},${selected.c}`] || {};

  // Keyboard navigation & shortcuts
  useEffect(() => {
    const onGlobalKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const inInput =
        target?.tagName === 'INPUT' ||
        target?.tagName === 'TEXTAREA' ||
        target?.tagName === 'SELECT' ||
        target?.isContentEditable;

      if ((e.metaKey || e.ctrlKey) && e.key === '`') {
        e.preventDefault();
        setShowFormulas((v) => !v);
        return;
      }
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
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setFindOpen(true);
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
    if (target?.tagName === 'INPUT' || target?.tagName === 'TEXTAREA') return;
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    const pastedRows = text
      .replace(/\r/g, '')
      .split('\n')
      .filter((l, i, arr) => l.length > 0 || i < arr.length - 1);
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

  // Column & Row resize pointer drag
  useEffect(() => {
    const onMove = (e: PointerEvent) => {
      if (colResizeRef.current) {
        const { col, startX, startW } = colResizeRef.current;
        const newW = Math.max(44, Math.min(480, startW + (e.clientX - startX)));
        const nextWidths = [...sheet.colWidths];
        nextWidths[col] = newW;
        updateCurrentSheet((s) => ({ ...s, colWidths: nextWidths }), false);
      } else if (rowResizeRef.current) {
        const { row, startY, startH } = rowResizeRef.current;
        const newH = Math.max(20, Math.min(180, startH + (e.clientY - startY)));
        const nextHeights = [...sheet.rowHeights];
        nextHeights[row] = newH;
        updateCurrentSheet((s) => ({ ...s, rowHeights: nextHeights }), false);
      }
    };
    const onUp = () => {
      colResizeRef.current = null;
      rowResizeRef.current = null;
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
    if (['XLOOKUP', 'UNIQUE', 'IFS', 'FILTER', 'TEXTJOIN'].includes(fnName)) {
      setEditing(true);
      setEditValue(`=${fnName}(`);
      setShowAutocomplete(true);
      formulaInputRef.current?.focus();
      return;
    }
    const colLetter = colIndexToLetter(selected.c);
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
    commitCellValue(selected.r, selected.c, `=${fnName}(${colLetter}${rStart}:${colLetter}${rEnd})`);
  };

  const toggleMerge = () => {
    const { r1, r2, c1, c2 } = selectionBounds;
    if (r1 === r2 && c1 === c2) {
      updateCurrentSheet((s) => ({
        ...s,
        merges: s.merges.filter((m) => !(m.s.r === r1 && m.s.c === c1)),
      }));
      return;
    }
    updateCurrentSheet((s) => {
      const filtered = s.merges.filter((m) => m.e.r < r1 || m.s.r > r2 || m.e.c < c1 || m.s.c > c2);
      filtered.push({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } });
      return { ...s, merges: filtered };
    });
    onNotify('បានបញ្ចូលក្រឡា (Merge)', 'success');
  };

  const sortColumn = (asc: boolean) => {
    const startR = autoFilterRange ? autoFilterRange.r1 + 1 : sheet.freezeRow || 0;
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
        if (!Number.isNaN(na) && !Number.isNaN(nb)) return asc ? na - nb : nb - na;
        return asc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
      });
      return { ...s, rows: [...headerRows, ...toSort, ...tail] };
    });
    onNotify(asc ? 'បានតម្រៀប A → Z' : 'បានតម្រៀប Z → A', 'success');
  };

  const toggleAutoFilter = () => {
    if (sheet.autoFilterRef) {
      updateCurrentSheet((s) => ({ ...s, autoFilterRef: undefined }));
      setFilterBySheet((prev) => {
        const copy = { ...prev };
        delete copy[sheetIdx];
        return copy;
      });
      setOpenFilterCol(null);
      onNotify('បានបិទ AutoFilter', 'info');
      return;
    }
    let ref = selectionRef;
    if (selectionBounds.r1 === selectionBounds.r2 && selectionBounds.c1 === selectionBounds.c2) {
      // Auto-detect used table bounds
      let maxR = 0;
      let maxC = 0;
      sheet.rows.forEach((row, r) =>
        row.forEach((v, c) => {
          if (v !== null && v !== undefined && v !== '') {
            if (r > maxR) maxR = r;
            if (c > maxC) maxC = c;
          }
        })
      );
      ref = `A1:${colIndexToLetter(maxC)}${Math.max(1, maxR + 1)}`;
    }
    updateCurrentSheet((s) => ({ ...s, autoFilterRef: ref }));
    onNotify(`បានបើក AutoFilter (${ref})`, 'success');
  };

  const fillDown = () => {
    const { r1, r2, c1, c2 } = selectionBounds;
    if (r2 <= r1) {
      onNotify('សូមជ្រើសរើសយ៉ាងតិច ២ ជួរដេកដើម្បី Fill Down', 'info');
      return;
    }
    updateCurrentSheet((s) => {
      const nextRows = s.rows.map((r) => [...r]);
      for (let r = r1 + 1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          nextRows[r][c] = nextRows[r1][c];
        }
      }
      return { ...s, rows: nextRows };
    });
    onNotify('បានចម្លងចុះក្រោម (Fill Down)', 'success');
  };

  const insertRowAbove = () => {
    const at = selected.r;
    updateCurrentSheet((s) => {
      const cols = s.rows[0]?.length ?? 14;
      const nextRows = [...s.rows.slice(0, at), new Array(cols).fill(null), ...s.rows.slice(at)];
      const nextHeights = [...s.rowHeights.slice(0, at), 28, ...s.rowHeights.slice(at)];
      return { ...s, rows: nextRows, rowHeights: nextHeights };
    });
  };

  const deleteSelectedRow = () => {
    if (sheet.rows.length <= 2) return;
    const at = selected.r;
    updateCurrentSheet((s) => ({
      ...s,
      rows: s.rows.filter((_, i) => i !== at),
      rowHeights: s.rowHeights.filter((_, i) => i !== at),
    }));
  };

  const insertColLeft = () => {
    const at = selected.c;
    updateCurrentSheet((s) => ({
      ...s,
      rows: s.rows.map((r) => [...r.slice(0, at), null, ...r.slice(at)]),
      colWidths: [...s.colWidths.slice(0, at), 110, ...s.colWidths.slice(at)],
    }));
  };

  const deleteSelectedCol = () => {
    if ((sheet.rows[0]?.length ?? 0) <= 2) return;
    const at = selected.c;
    updateCurrentSheet((s) => ({
      ...s,
      rows: s.rows.map((r) => r.filter((_, i) => i !== at)),
      colWidths: s.colWidths.filter((_, i) => i !== at),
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

  const handleJumpToRef = (ref: string) => {
    const parsed = parseRangeRef(ref);
    if (!parsed) {
      onNotify(`មិនអាចលោតទៅ "${ref}" បានទេ`, 'info');
      return;
    }
    if (parsed.sheetName) {
      const idx = workbook.sheets.findIndex((s) => s.name === parsed.sheetName);
      if (idx >= 0) commitWorkbook({ ...workbook, activeSheetIdx: idx }, false);
    }
    setSelected({ r: parsed.r1, c: parsed.c1 });
    setRangeEnd({ r: parsed.r2, c: parsed.c2 });
    setDrawer(null);
  };

  const addSheet = () => {
    const newName = `Sheet${workbook.sheets.length + 1}`;
    commitWorkbook({
      ...workbook,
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
      ...workbook,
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

  const handleExportXlsm = async () => {
    try {
      await exportWorkbookToXlsm(workbook, title || 'workbook');
      onNotify(
        workbook.macros?.vbaBase64
          ? 'បាននាំចេញ .XLSM ដោយរក្សា VBA Macro ដើម'
          : 'បាននាំចេញ .XLSM រួចរាល់',
        'success'
      );
    } catch (err) {
      console.error('Export XLSM failed:', err);
      onNotify('មិនអាចនាំចេញ .XLSM បានទេ', 'error');
    }
  };

  const saveComment = () => {
    if (!commentEditor) return;
    const key = `${commentEditor.r},${commentEditor.c}`;
    updateCurrentSheet((s) => {
      const nextComments = { ...(s.comments || {}) };
      if (!commentEditor.text.trim()) {
        delete nextComments[key];
      } else {
        nextComments[key] = { author: commentEditor.author.trim() || 'User', text: commentEditor.text.trim() };
      }
      return { ...s, comments: Object.keys(nextComments).length ? nextComments : undefined };
    });
    setCommentEditor(null);
  };

  const saveHyperlink = () => {
    if (!linkEditor) return;
    const key = `${linkEditor.r},${linkEditor.c}`;
    const raw = linkEditor.url.trim();
    if (raw && sanitizeHyperlink(raw).type === 'invalid') {
      onNotify('សូមបញ្ចូលតំណ https://, http://, mailto: ឬ #Sheet!A1', 'error');
      return;
    }
    updateCurrentSheet((s) => {
      const nextLinks = { ...(s.hyperlinks || {}) };
      if (!raw) delete nextLinks[key];
      else nextLinks[key] = raw;
      return { ...s, hyperlinks: Object.keys(nextLinks).length ? nextLinks : undefined };
    });
    setLinkEditor(null);
  };

  const hasHiddenItems = hiddenRowSet.size > 0 || hiddenColSet.size > 0;
  const hiddenSheetCount = workbook.sheets.filter((s) => s.hidden).length;
  const hasMacroContext = Boolean(workbook.isXlsm || workbook.macros?.hasMacros);

  const btnCls =
    'inline-flex items-center justify-center gap-1 h-7 px-2 rounded-md text-xs text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer';
  const activeBtnCls = 'bg-[#107C41]/15 text-[#107C41] dark:text-[#34D399] font-medium';

  const tabs: { id: RibbonTab; label: string }[] = [
    { id: 'home', label: 'ទំព័រដើម' },
    { id: 'insert', label: 'បញ្ចូល' },
    { id: 'data', label: 'ទិន្នន័យ' },
    { id: 'view', label: 'មើល' },
    ...(hasMacroContext ? [{ id: 'macro' as RibbonTab, label: workbook.macros?.hasMacros ? `Macro (${workbook.macros.modules.length})` : 'Macro' }] : []),
  ];

  const showGrid = sheet.showGridlines ?? true;

  return (
    <div className="flex-1 flex flex-col overflow-hidden bg-white dark:bg-[#14171D]" onPaste={handlePaste}>
      {/* Ribbon Tab Strip + Export Actions */}
      <div className="no-print bg-slate-50 dark:bg-[#161920] border-b border-slate-200 dark:border-slate-800 px-3 flex items-center justify-between gap-2 shrink-0 h-9">
        <div className="flex items-center gap-0.5 overflow-x-auto min-w-0 h-full">
          {tabs.map((t) => {
            const active = ribbonTab === t.id;
            return (
              <button
                key={t.id}
                onClick={() => setRibbonTab(t.id)}
                className={`h-full px-3 text-xs whitespace-nowrap shrink-0 cursor-pointer border-b-2 transition-colors ${
                  active
                    ? 'border-[#107C41] text-[#107C41] dark:text-[#34D399] font-semibold bg-white dark:bg-[#1A1E25]'
                    : 'border-transparent text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
                }`}
              >
                {t.label}
              </button>
            );
          })}
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            onClick={handleExportXlsm}
            className={`inline-flex items-center gap-1 h-6 px-2 rounded-md text-[11px] font-semibold cursor-pointer transition-colors ${
              hasMacroContext
                ? 'bg-[#107C41] hover:bg-[#0A5A2F] text-white'
                : 'text-[#107C41] dark:text-[#34D399] hover:bg-emerald-50 dark:hover:bg-emerald-950/40'
            }`}
            title="នាំចេញ .XLSM (រក្សា Macro VBA ដើម)"
          >
            <Download className="w-3 h-3" />
            <span>.XLSM</span>
          </button>
          <button
            onClick={() => {
              exportWorkbookToXlsx(workbook, title || 'workbook');
              onNotify('បាននាំចេញ .XLSX ដោយរក្សារូបមន្ត', 'success');
            }}
            className={`inline-flex items-center gap-1 h-6 px-2 rounded-md text-[11px] font-semibold cursor-pointer transition-colors ${
              !hasMacroContext
                ? 'bg-[#107C41] hover:bg-[#0A5A2F] text-white'
                : 'text-[#107C41] dark:text-[#34D399] hover:bg-emerald-50 dark:hover:bg-emerald-950/40'
            }`}
            title="នាំចេញ .XLSX"
          >
            <Download className="w-3 h-3" />
            <span>.XLSX</span>
          </button>
          <button
            onClick={() => {
              exportSheetToCsv(sheet, evaluatedValues, title || sheet.name);
              onNotify('បាននាំចេញ .CSV រួចរាល់', 'success');
            }}
            className="inline-flex items-center h-6 px-2 rounded-md text-[11px] font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 cursor-pointer"
          >
            .CSV
          </button>
        </div>
      </div>

      {/* Ribbon Command Bar */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-1 overflow-x-auto shrink-0 min-h-10">
        {ribbonTab === 'home' && (
          <>
            <button onClick={undo} disabled={history.length === 0} className={`${btnCls} disabled:opacity-35`} title="ត្រឡប់ក្រោយ">
              <Undo2 className="w-3.5 h-3.5" />
            </button>
            <button onClick={redo} disabled={future.length === 0} className={`${btnCls} disabled:opacity-35`} title="ធ្វើឡើងវិញ">
              <Redo2 className="w-3.5 h-3.5" />
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, bold: !p.bold }))} className={`${btnCls} ${selectedStyle.bold ? activeBtnCls : ''}`} title="ដិត">
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, italic: !p.italic }))} className={`${btnCls} ${selectedStyle.italic ? activeBtnCls : ''}`} title="ទ្រេត">
              <Italic className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, underline: !p.underline }))} className={`${btnCls} ${selectedStyle.underline ? activeBtnCls : ''}`} title="គូសបន្ទាត់ក្រោម">
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, strike: !p.strike }))} className={`${btnCls} ${selectedStyle.strike ? activeBtnCls : ''}`} title="គូសឆូត">
              <Strikethrough className="w-3.5 h-3.5" />
            </button>
            <label className="inline-flex items-center gap-1 h-7 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌អក្សរ">
              <span className="text-xs font-semibold text-slate-700 dark:text-slate-200">A</span>
              <input
                type="color"
                value={selectedStyle.color || '#111827'}
                onChange={(e) => applyStyleToSelection((p) => ({ ...p, color: e.target.value }))}
                className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
              />
            </label>
            <label className="inline-flex items-center gap-1 h-7 px-1.5 rounded-md hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer shrink-0" title="ពណ៌ផ្ទៃក្រឡា">
              <span className="w-3.5 h-3.5 rounded-xs border border-slate-300" style={{ backgroundColor: selectedStyle.bg || '#FFFFFF' }} />
              <input
                type="color"
                value={selectedStyle.bg || '#FFFFFF'}
                onChange={(e) => applyStyleToSelection((p) => ({ ...p, bg: e.target.value }))}
                className="w-4 h-4 border-0 p-0 bg-transparent cursor-pointer"
              />
            </label>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'left' }))} className={`${btnCls} ${selectedStyle.align === 'left' ? activeBtnCls : ''}`} title="ឆ្វេង">
              <AlignLeft className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'center' }))} className={`${btnCls} ${selectedStyle.align === 'center' ? activeBtnCls : ''}`} title="កណ្តាល">
              <AlignCenter className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, align: 'right' }))} className={`${btnCls} ${selectedStyle.align === 'right' ? activeBtnCls : ''}`} title="ស្តាំ">
              <AlignRight className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, wrap: !p.wrap }))} className={`${btnCls} ${selectedStyle.wrap ? activeBtnCls : ''}`} title="Wrap Text">
              <WrapText className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, border: !p.border }))} className={`${btnCls} ${selectedStyle.border ? activeBtnCls : ''}`} title="ស៊ុមក្រឡា">
              <Grid className="w-3.5 h-3.5" />
            </button>
            <button onClick={toggleMerge} className={btnCls} title="Merge / Unmerge">
              <Merge className="w-3.5 h-3.5" />
              <span className="hidden lg:inline">Merge</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '#,##0" ៛"' }))} className={btnCls} title="រៀល">៛</button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '$#,##0.00' }))} className={btnCls} title="ដុល្លារ">$</button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '0.0%' }))} className={btnCls} title="ភាគរយ">%</button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: '#,##0.00' }))} className={btnCls} title="លេខទសភាគ">.00</button>
            <button onClick={() => applyStyleToSelection((p) => ({ ...p, numFmt: undefined }))} className={btnCls} title="General">General</button>
            <button onClick={clearSelectionFormat} className={btnCls} title="សម្អាតទម្រង់">
              <Eraser className="w-3.5 h-3.5" />
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <div className="relative shrink-0">
              <button onClick={() => setShowFormulaMenu((v) => !v)} className={`${btnCls} text-[#107C41] dark:text-[#34D399] font-semibold`}>
                <Sigma className="w-3.5 h-3.5" />
                <span>រូបមន្ត</span>
              </button>
              {showFormulaMenu && (
                <div className="fixed sm:absolute left-3 sm:left-0 top-auto sm:top-8 z-50 w-48 rounded-lg bg-white dark:bg-[#1E232B] border border-slate-200 dark:border-slate-700 shadow-lg py-1 text-xs">
                  {['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'XLOOKUP', 'UNIQUE', 'FILTER', 'IFS'].map((fn) => (
                    <button
                      key={fn}
                      onClick={() => insertAutoFunction(fn)}
                      className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 font-mono text-slate-800 dark:text-slate-200 cursor-pointer flex items-center justify-between"
                    >
                      <span>={fn}()</span>
                      {['XLOOKUP', 'UNIQUE', 'FILTER', 'IFS'].includes(fn) && (
                        <span className="text-[10px] font-sans text-[#107C41] dark:text-[#34D399]">2026</span>
                      )}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </>
        )}

        {ribbonTab === 'insert' && (
          <>
            <button onClick={() => setChartOpen(true)} className={`${btnCls} text-[#107C41] dark:text-[#34D399] font-semibold`}>
              <BarChart3 className="w-3.5 h-3.5" />
              <span>បង្កើតក្រាហ្វ (Chart)</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button
              onClick={() => {
                const existing = sheet.comments?.[`${selected.r},${selected.c}`];
                setCommentEditor({
                  r: selected.r,
                  c: selected.c,
                  text: existing?.text || '',
                  author: existing?.author || 'អ្នកប្រើប្រាស់',
                });
              }}
              className={btnCls}
            >
              <MessageSquare className="w-3.5 h-3.5" />
              <span>កំណត់ចំណាំ (Note)</span>
            </button>
            <button
              onClick={() => {
                const existing = sheet.hyperlinks?.[`${selected.r},${selected.c}`];
                setLinkEditor({ r: selected.r, c: selected.c, url: existing || '' });
              }}
              className={btnCls}
            >
              <Link2 className="w-3.5 h-3.5" />
              <span>តំណភ្ជាប់ (Hyperlink)</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={insertRowAbove} className={btnCls}>
              <Rows className="w-3.5 h-3.5" />
              <span>បញ្ចូលជួរដេក</span>
            </button>
            <button onClick={deleteSelectedRow} className={btnCls}>
              <Trash2 className="w-3.5 h-3.5 text-red-500" />
              <span>លុបជួរដេក</span>
            </button>
            <button onClick={insertColLeft} className={btnCls}>
              <Columns className="w-3.5 h-3.5" />
              <span>បញ្ចូលជួរឈរ</span>
            </button>
            <button onClick={deleteSelectedCol} className={btnCls}>
              <Trash2 className="w-3.5 h-3.5 text-red-500" />
              <span>លុបជួរឈរ</span>
            </button>
          </>
        )}

        {ribbonTab === 'data' && (
          <>
            <button onClick={() => sortColumn(true)} className={btnCls}>
              <ArrowDownAZ className="w-3.5 h-3.5" />
              <span>តម្រៀប A → Z</span>
            </button>
            <button onClick={() => sortColumn(false)} className={btnCls}>
              <ArrowUpZA className="w-3.5 h-3.5" />
              <span>តម្រៀប Z → A</span>
            </button>
            <button onClick={toggleAutoFilter} className={`${btnCls} ${sheet.autoFilterRef ? activeBtnCls : ''}`}>
              <Filter className="w-3.5 h-3.5" />
              <span>AutoFilter</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => setDrawer(drawer === 'validation' ? null : 'validation')} className={`${btnCls} ${drawer === 'validation' ? activeBtnCls : ''}`}>
              <ListChecks className="w-3.5 h-3.5" />
              <span>Data Validation</span>
            </button>
            <button onClick={() => setDrawer(drawer === 'cf' ? null : 'cf')} className={`${btnCls} ${drawer === 'cf' ? activeBtnCls : ''}`}>
              <Sparkles className="w-3.5 h-3.5" />
              <span>Conditional Formatting</span>
            </button>
            <button onClick={() => setDrawer(drawer === 'names' ? null : 'names')} className={`${btnCls} ${drawer === 'names' ? activeBtnCls : ''}`}>
              <Bookmark className="w-3.5 h-3.5" />
              <span>Name Manager</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={fillDown} className={btnCls}>
              <ArrowDownToLine className="w-3.5 h-3.5" />
              <span>Fill Down</span>
            </button>
            <button onClick={() => setFindOpen((v) => !v)} className={`${btnCls} ${findOpen ? activeBtnCls : ''}`}>
              <Search className="w-3.5 h-3.5" />
              <span>ស្វែងរក & ជំនួស</span>
            </button>
          </>
        )}

        {ribbonTab === 'view' && (
          <>
            <button
              onClick={() => updateCurrentSheet((s) => ({ ...s, freezeRow: s.freezeRow ? 0 : Math.max(1, selected.r) }))}
              className={`${btnCls} ${sheet.freezeRow ? activeBtnCls : ''}`}
            >
              <Snowflake className="w-3.5 h-3.5" />
              <span>{sheet.freezeRow ? `ដោះបង្កកជួរដេក (${sheet.freezeRow})` : 'បង្កកជួរដេក'}</span>
            </button>
            <button
              onClick={() => updateCurrentSheet((s) => ({ ...s, freezeCol: s.freezeCol ? 0 : Math.max(1, selected.c) }))}
              className={`${btnCls} ${sheet.freezeCol ? activeBtnCls : ''}`}
            >
              <Snowflake className="w-3.5 h-3.5" />
              <span>{sheet.freezeCol ? `ដោះបង្កកជួរឈរ (${sheet.freezeCol})` : 'បង្កកជួរឈរ'}</span>
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button
              onClick={() => updateCurrentSheet((s) => ({ ...s, showGridlines: !(s.showGridlines ?? true) }))}
              className={`${btnCls} ${showGrid ? activeBtnCls : ''}`}
            >
              <Grid className="w-3.5 h-3.5" />
              <span>បន្ទាត់ក្រឡា</span>
            </button>
            <button onClick={() => setShowFormulas((v) => !v)} className={`${btnCls} ${showFormulas ? activeBtnCls : ''}`} title="Ctrl+`">
              <Code2 className="w-3.5 h-3.5" />
              <span>បង្ហាញរូបមន្ត</span>
            </button>
            {(hasHiddenItems || showHidden) && (
              <button onClick={() => setShowHidden((v) => !v)} className={`${btnCls} ${showHidden ? activeBtnCls : ''}`}>
                {showHidden ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
                <span>{showHidden ? 'លាក់ជួរដែលបានលាក់' : 'បង្ហាញជួរដែលលាក់'}</span>
              </button>
            )}
            {hiddenSheetCount > 0 && (
              <button onClick={() => setShowHiddenSheets((v) => !v)} className={`${btnCls} ${showHiddenSheets ? activeBtnCls : ''}`}>
                <Eye className="w-3.5 h-3.5" />
                <span>សន្លឹកលាក់ ({hiddenSheetCount})</span>
              </button>
            )}
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <button onClick={() => window.print()} className={btnCls}>
              <Printer className="w-3.5 h-3.5" />
              <span>បោះពុម្ព / PDF</span>
            </button>
          </>
        )}

        {ribbonTab === 'macro' && (
          <>
            <button
              onClick={() => setDrawer(drawer === 'macros' ? null : 'macros')}
              className={`${btnCls} ${drawer === 'macros' ? activeBtnCls : ''}`}
            >
              <Code2 className="w-3.5 h-3.5 text-[#107C41]" />
              <span>ពិនិត្យមើល VBA Macro ({workbook.macros?.modules.length || 0} ម៉ូឌុល)</span>
            </button>
            <button onClick={handleExportXlsm} className={`${btnCls} font-semibold text-[#107C41] dark:text-[#34D399]`}>
              <Download className="w-3.5 h-3.5" />
              <span>នាំចេញ .XLSM {workbook.macros?.vbaBase64 ? '(រក្សា Macro ដើម)' : ''}</span>
            </button>
            <span className="text-[11px] text-slate-500 dark:text-slate-400 pl-2 whitespace-nowrap">
              សុវត្ថិភាព: កូដ VBA មិនដំណើរការក្នុងកម្មវិធីរុករកទេ ប៉ុន្តែរក្សាទុកដើមទាំងស្រុង។
            </span>
          </>
        )}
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

      {/* Comment / Note inline editor bar */}
      {commentEditor && (
        <div className="no-print bg-amber-50 dark:bg-amber-950/30 border-b border-amber-200 dark:border-amber-900/60 px-3 py-1.5 flex flex-wrap items-center gap-2 text-xs shrink-0">
          <span className="font-mono font-semibold text-amber-800 dark:text-amber-300">
            កំណត់ចំណាំ {colIndexToLetter(commentEditor.c)}{commentEditor.r + 1}:
          </span>
          <input
            value={commentEditor.text}
            onChange={(e) => setCommentEditor({ ...commentEditor, text: e.target.value })}
            placeholder="សរសេរកំណត់ចំណាំ (ទុកទទេដើម្បីលុប)..."
            className="flex-1 min-w-44 h-7 px-2.5 rounded-md border border-amber-300 dark:border-amber-800 bg-white dark:bg-[#111318] outline-none"
          />
          <button onClick={saveComment} className="h-7 px-3 rounded-md bg-[#107C41] text-white font-medium cursor-pointer">
            រក្សាទុក
          </button>
          <button onClick={() => setCommentEditor(null)} className="h-7 w-7 flex items-center justify-center text-slate-500 cursor-pointer">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Hyperlink inline editor bar */}
      {linkEditor && (
        <div className="no-print bg-blue-50 dark:bg-blue-950/30 border-b border-blue-200 dark:border-blue-900/60 px-3 py-1.5 flex flex-wrap items-center gap-2 text-xs shrink-0">
          <span className="font-mono font-semibold text-blue-800 dark:text-blue-300">
            Hyperlink {colIndexToLetter(linkEditor.c)}{linkEditor.r + 1}:
          </span>
          <input
            value={linkEditor.url}
            onChange={(e) => setLinkEditor({ ...linkEditor, url: e.target.value })}
            placeholder="https://example.com ឬ #Sheet2!A1"
            className="flex-1 min-w-48 h-7 px-2.5 rounded-md border border-blue-300 dark:border-blue-800 bg-white dark:bg-[#111318] font-mono outline-none"
          />
          <button onClick={saveHyperlink} className="h-7 px-3 rounded-md bg-[#185ABD] text-white font-medium cursor-pointer">
            រក្សាទុក
          </button>
          <button onClick={() => setLinkEditor(null)} className="h-7 w-7 flex items-center justify-center text-slate-500 cursor-pointer">
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Formula Bar with live autocomplete */}
      <div className="no-print relative bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-2 shrink-0">
        <span className="min-w-16 h-7 px-2 inline-flex items-center justify-center text-xs font-mono font-semibold rounded-md bg-slate-100 dark:bg-slate-800 text-slate-800 dark:text-slate-200 border border-slate-200 dark:border-slate-700 shrink-0">
          {selectionRef}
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
            placeholder='បញ្ចូលតម្លៃ ឬរូបមន្ត Excel 2026 (ឧ. =XLOOKUP(...), =FILTER(...), =SUM(D2:D7), =IFS(...))'
            className="w-full h-7 px-2.5 text-xs font-mono rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] text-slate-900 dark:text-slate-100 outline-none focus:ring-1 focus:ring-[#107C41]"
          />
          {showAutocomplete && formulaSuggestions.length > 0 && (
            <div className="absolute left-0 top-8 z-50 w-full max-w-lg rounded-lg bg-white dark:bg-[#1E232B] border border-slate-200 dark:border-slate-700 shadow-lg py-1">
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
                  <span className="font-mono text-xs font-semibold text-[#107C41] dark:text-[#34D399] truncate">{f.syntax}</span>
                  <span className="text-[11px] text-slate-500 dark:text-slate-400 shrink-0">{f.desc}</span>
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

      {/* Main Grid + Side Drawer */}
      <div className="flex-1 flex overflow-hidden relative">
        <div className="flex-1 overflow-auto relative bg-white dark:bg-[#14171D]">
          <table className="sheet-table text-xs tabular-nums">
            <thead>
              <tr>
                <th
                  style={{ width: ROW_HEADER_W, minWidth: ROW_HEADER_W, height: COL_HEADER_H }}
                  className="sticky top-0 left-0 z-40 bg-slate-100 dark:bg-[#1F242D] border-r border-b border-slate-300 dark:border-slate-700"
                />
                {sheet.rows[0]?.map((_, c) => {
                  if (!showHidden && hiddenColSet.has(c)) return null;
                  const w = sheet.colWidths[c] || 110;
                  const isColSelected = c >= selectionBounds.c1 && c <= selectionBounds.c2;
                  const isFrozenCol = Boolean(sheet.freezeCol && c < sheet.freezeCol);
                  return (
                    <th
                      key={c}
                      style={{
                        width: w,
                        minWidth: w,
                        height: COL_HEADER_H,
                        left: isFrozenCol ? frozenLeftOffsets[c] : undefined,
                      }}
                      className={`sticky top-0 ${isFrozenCol ? 'z-30' : 'z-20'} font-medium select-none border-r border-b border-slate-300 dark:border-slate-700 ${
                        isColSelected
                          ? 'bg-[#E8F5E9] dark:bg-emerald-950/60 text-[#107C41] dark:text-[#34D399] font-semibold'
                          : 'bg-slate-100 dark:bg-[#1F242D] text-slate-600 dark:text-slate-300'
                      } ${hiddenColSet.has(c) ? 'opacity-50' : ''}`}
                    >
                      {colIndexToLetter(c)}
                      <div
                        onPointerDown={(e) => {
                          e.stopPropagation();
                          colResizeRef.current = { col: c, startX: e.clientX, startW: w };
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
                if (!showHidden && hiddenRowSet.has(r)) return null;
                if (filteredOutRows.has(r)) return null;
                const rowH = sheet.rowHeights[r] || 28;
                const isRowSelected = r >= selectionBounds.r1 && r <= selectionBounds.r2;
                const isFrozenRow = Boolean(sheet.freezeRow && r < sheet.freezeRow);
                return (
                  <tr key={r} style={{ height: rowH }}>
                    <td
                      className={`sticky left-0 ${isFrozenRow ? 'z-30' : 'z-10'} text-center font-medium select-none border-r border-b border-slate-300 dark:border-slate-700 relative ${
                        isRowSelected
                          ? 'bg-[#E8F5E9] dark:bg-emerald-950/60 text-[#107C41] dark:text-[#34D399] font-semibold'
                          : 'bg-slate-100 dark:bg-[#1F242D] text-slate-500 dark:text-slate-400'
                      } ${hiddenRowSet.has(r) ? 'opacity-50' : ''}`}
                      style={{
                        width: ROW_HEADER_W,
                        minWidth: ROW_HEADER_W,
                        top: isFrozenRow ? frozenTopOffsets[r] : undefined,
                      }}
                    >
                      {r + 1}
                      <div
                        onPointerDown={(e) => {
                          e.stopPropagation();
                          rowResizeRef.current = { row: r, startY: e.clientY, startH: rowH };
                        }}
                        className="absolute left-0 right-0 bottom-0 h-1 cursor-row-resize hover:bg-[#107C41]/50"
                      />
                    </td>
                    {row.map((rawVal, c) => {
                      if (!showHidden && hiddenColSet.has(c)) return null;
                      const key = `${r},${c}`;
                      if (mergeHiddenSet.has(key)) return null;
                      const mergeSpan = mergeOriginMap.get(key);
                      const st = sheet.styles[key] || {};
                      const evalVal = evaluatedValues[r]?.[c];
                      const cf = evaluateConditionalFormat(sheet.conditionalFormats, r, c, evalVal, evaluatedValues);

                      const display =
                        showFormulas && typeof rawVal === 'string' && rawVal.startsWith('=')
                          ? rawVal
                          : formatCellDisplay(evalVal, st.numFmt);
                      const isError = typeof display === 'string' && display.startsWith('#');
                      const isActive = selected.r === r && selected.c === c;
                      const inSel =
                        r >= selectionBounds.r1 &&
                        r <= selectionBounds.r2 &&
                        c >= selectionBounds.c1 &&
                        c <= selectionBounds.c2;
                      const isPrecedent = isCellPrecedent(r, c);
                      const isFrozenCol = Boolean(sheet.freezeCol && c < sheet.freezeCol);

                      const defaultAlign = typeof evalVal === 'number' ? 'right' : 'left';
                      const align = st.align || defaultAlign;

                      const comment = sheet.comments?.[key];
                      const rawLink = sheet.hyperlinks?.[key];
                      const linkInfo = sanitizeHyperlink(rawLink);

                      // Check Data Validation list rule for active cell
                      const listRule =
                        isActive && sheet.dataValidations
                          ? sheet.dataValidations.find((dv) => dv.type === 'list' && isCellInSqref(r, c, dv.sqref))
                          : undefined;
                      const listOptions = listRule
                        ? resolveValidationListOptions(listRule, workbook, sheet, evaluator)
                        : [];

                      // AutoFilter dropdown icon on header row
                      const isFilterHeader =
                        autoFilterRange &&
                        r === autoFilterRange.r1 &&
                        c >= autoFilterRange.c1 &&
                        c <= autoFilterRange.c2;
                      const colFiltered = Boolean(activeSheetFilters[c]);

                      const bgStyle =
                        inSel && !isActive
                          ? undefined
                          : cf?.bg
                            ? cf.bg
                            : st.bg
                              ? st.bg
                              : undefined;

                      const bgImage =
                        cf?.dataBarPct !== undefined && !isActive
                          ? `linear-gradient(to right, ${cf.barColor || '#107C41'}33 ${cf.dataBarPct}%, transparent ${cf.dataBarPct}%)`
                          : undefined;

                      const textDeco = [
                        st.underline || linkInfo.type !== 'invalid' ? 'underline' : '',
                        st.strike ? 'line-through' : '',
                      ]
                        .filter(Boolean)
                        .join(' ') || 'none';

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
                            setEditValue(rawVal == null ? '' : String(rawVal));
                            setTimeout(() => formulaInputRef.current?.focus(), 0);
                          }}
                          className={`relative px-2 py-0.5 cursor-cell select-none ${
                            st.border
                              ? 'border border-slate-400 dark:border-slate-500'
                              : showGrid
                                ? 'border-r border-b border-slate-200 dark:border-slate-800'
                                : 'border-r border-b border-transparent'
                          } ${st.wrap ? 'whitespace-normal leading-snug' : 'whitespace-nowrap overflow-hidden text-ellipsis'} ${
                            isError ? 'text-red-600 dark:text-red-400 font-semibold' : ''
                          } ${inSel && !isActive ? 'bg-[#107C41]/10 dark:bg-emerald-500/15' : ''} ${
                            isFrozenRow || isFrozenCol ? 'sticky bg-white dark:bg-[#14171D]' : ''
                          } ${isFrozenRow && isFrozenCol ? 'z-20' : isFrozenRow || isFrozenCol ? 'z-10' : ''} ${
                            isPrecedent ? 'ring-1 ring-inset ring-amber-500 bg-amber-500/10' : ''
                          }`}
                          style={{
                            backgroundColor: bgStyle,
                            backgroundImage: bgImage,
                            color: isError
                              ? undefined
                              : linkInfo.type !== 'invalid'
                                ? '#185ABD'
                                : cf?.color
                                  ? cf.color
                                  : st.color
                                    ? st.color
                                    : undefined,
                            fontWeight: cf?.bold || st.bold ? 700 : 400,
                            fontStyle: st.italic ? 'italic' : 'normal',
                            fontFamily: st.fontFamily || undefined,
                            textDecoration: textDeco,
                            textAlign: align,
                            verticalAlign: st.vAlign || 'middle',
                            fontSize: st.fontSize ? `${st.fontSize}px` : undefined,
                            borderTop: st.borderTop || undefined,
                            borderBottom: st.borderBottom || undefined,
                            borderLeft: st.borderLeft || undefined,
                            borderRight: st.borderRight || undefined,
                            outline: isActive ? '2px solid #107C41' : undefined,
                            outlineOffset: isActive ? '-2px' : undefined,
                            top: isFrozenRow ? frozenTopOffsets[r] : undefined,
                            left: isFrozenCol ? frozenLeftOffsets[c] : undefined,
                          }}
                        >
                          <div className="flex items-center justify-between gap-1 w-full min-w-0">
                            <span
                              className="flex-1 min-w-0 truncate"
                              style={{ textAlign: align }}
                            >
                              {linkInfo.type === 'external' ? (
                                <a
                                  href={linkInfo.target}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  onClick={(e) => e.stopPropagation()}
                                  className="inline-flex items-center gap-0.5 hover:opacity-80"
                                >
                                  <span className="truncate">{display || linkInfo.target}</span>
                                  <ExternalLink className="w-2.5 h-2.5 shrink-0 opacity-70" />
                                </a>
                              ) : linkInfo.type === 'internal' ? (
                                <button
                                  type="button"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    handleJumpToRef(linkInfo.target);
                                  }}
                                  className="underline cursor-pointer truncate"
                                >
                                  {display || linkInfo.target}
                                </button>
                              ) : (
                                display
                              )}
                            </span>

                            {/* Active Data Validation dropdown trigger */}
                            {listOptions.length > 0 && (
                              <select
                                aria-label="ជ្រើសរើសតម្លៃ"
                                value={rawVal == null ? '' : String(rawVal)}
                                onPointerDown={(e) => e.stopPropagation()}
                                onChange={(e) => commitCellValue(r, c, e.target.value)}
                                className="w-4 h-4 rounded-xs border border-slate-300 dark:border-slate-600 bg-white dark:bg-[#1E232B] text-slate-700 dark:text-slate-200 text-[10px] cursor-pointer shrink-0"
                              >
                                <option value="">—</option>
                                {listOptions.map((opt, oi) => (
                                  <option key={`${opt}-${oi}`} value={opt}>
                                    {opt}
                                  </option>
                                ))}
                              </select>
                            )}

                            {/* AutoFilter header button */}
                            {isFilterHeader && (
                              <button
                                type="button"
                                onPointerDown={(e) => {
                                  e.stopPropagation();
                                  setFilterSearch('');
                                  setOpenFilterCol(openFilterCol === c ? null : c);
                                }}
                                className={`w-4 h-4 rounded-xs flex items-center justify-center shrink-0 cursor-pointer border ${
                                  colFiltered
                                    ? 'bg-[#107C41] text-white border-[#107C41]'
                                    : 'bg-white/90 dark:bg-slate-800 text-slate-500 border-slate-300 dark:border-slate-600 hover:text-[#107C41]'
                                }`}
                                title="ច្រោះទិន្នន័យ"
                              >
                                <Filter className="w-2.5 h-2.5" />
                              </button>
                            )}
                          </div>

                          {/* Comment / Note indicator triangle */}
                          {comment && (
                            <button
                              type="button"
                              onPointerDown={(e) => {
                                e.stopPropagation();
                                setCommentEditor({ r, c, text: comment.text, author: comment.author || 'User' });
                              }}
                              title={`${comment.author ? comment.author + ': ' : ''}${comment.text}`}
                              className="no-print absolute top-0 right-0 w-0 h-0 border-t-[7px] border-t-amber-500 border-l-[7px] border-l-transparent cursor-pointer"
                            />
                          )}

                          {/* AutoFilter dropdown popover */}
                          {isFilterHeader && openFilterCol === c && (
                            <div
                              onPointerDown={(e) => e.stopPropagation()}
                              className="no-print absolute right-0 top-full mt-1 z-50 w-52 rounded-lg bg-white dark:bg-[#1E232B] border border-slate-200 dark:border-slate-700 shadow-xl p-2 space-y-2 text-left text-xs font-normal"
                            >
                              <input
                                value={filterSearch}
                                onChange={(e) => setFilterSearch(e.target.value)}
                                placeholder="ស្វែងរកក្នុងជួរឈរ..."
                                className="w-full h-7 px-2 rounded-md border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] outline-none"
                              />
                              <div className="flex items-center justify-between text-[11px]">
                                <button
                                  type="button"
                                  onClick={() =>
                                    setFilterBySheet((prev) => {
                                      const sMap = { ...(prev[sheetIdx] || {}) };
                                      delete sMap[c];
                                      return { ...prev, [sheetIdx]: sMap };
                                    })
                                  }
                                  className="text-[#107C41] dark:text-[#34D399] hover:underline cursor-pointer"
                                >
                                  បង្ហាញទាំងអស់
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setOpenFilterCol(null)}
                                  className="text-slate-400 hover:text-slate-700 cursor-pointer"
                                >
                                  បិទ
                                </button>
                              </div>
                              <div className="max-h-40 overflow-y-auto space-y-1">
                                {openFilterOptions.map((opt) => {
                                  const currentSet = activeSheetFilters[c];
                                  const checked = !currentSet || currentSet.has(opt);
                                  return (
                                    <label key={opt} className="flex items-center gap-2 px-1 py-0.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer">
                                      <input
                                        type="checkbox"
                                        checked={checked}
                                        onChange={() => {
                                          setFilterBySheet((prev) => {
                                            const sMap = { ...(prev[sheetIdx] || {}) };
                                            const next = new Set(sMap[c] ? sMap[c] : openFilterOptions);
                                            if (next.has(opt)) next.delete(opt);
                                            else next.add(opt);
                                            if (next.size === openFilterOptions.length) delete sMap[c];
                                            else sMap[c] = next;
                                            return { ...prev, [sheetIdx]: sMap };
                                          });
                                        }}
                                      />
                                      <span className="truncate">{opt}</span>
                                    </label>
                                  );
                                })}
                              </div>
                            </div>
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {/* Side Drawers (Macros, Conditional Formatting, Data Validation, Name Manager) */}
        <ExcelDrawers
          drawer={drawer}
          onClose={() => setDrawer(null)}
          workbook={workbook}
          sheet={sheet}
          selectionRef={selectionRef}
          onAddCfRule={(rule: ConditionalFormatRule) => {
            updateCurrentSheet((s) => ({
              ...s,
              conditionalFormats: [...(s.conditionalFormats || []), rule],
            }));
            onNotify('បានបន្ថែម Conditional Formatting', 'success');
          }}
          onDeleteCfRule={(id: string) => {
            updateCurrentSheet((s) => ({
              ...s,
              conditionalFormats: (s.conditionalFormats || []).filter((r) => r.id !== id),
            }));
          }}
          onAddValidationRule={(rule: DataValidationRule) => {
            updateCurrentSheet((s) => ({
              ...s,
              dataValidations: [...(s.dataValidations || []), rule],
            }));
            onNotify('បានរក្សាទុក Data Validation', 'success');
          }}
          onDeleteValidationRule={(idx: number) => {
            updateCurrentSheet((s) => ({
              ...s,
              dataValidations: (s.dataValidations || []).filter((_, i) => i !== idx),
            }));
          }}
          onAddDefinedName={(dn: DefinedName) => {
            commitWorkbook({
              ...workbook,
              definedNames: [...(workbook.definedNames || []), dn],
            });
            onNotify(`បានបន្ថែមឈ្មោះ "${dn.name}"`, 'success');
          }}
          onDeleteDefinedName={(idx: number) => {
            commitWorkbook({
              ...workbook,
              definedNames: (workbook.definedNames || []).filter((_, i) => i !== idx),
            });
          }}
          onJumpToRef={handleJumpToRef}
          onExportXlsm={handleExportXlsm}
        />
      </div>

      {/* Sheet Tabs + Live Selection Summary Bar */}
      <div className="no-print bg-slate-50 dark:bg-[#1A1E25] border-t border-slate-200 dark:border-slate-800 px-2 py-1 flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-1 overflow-x-auto min-w-0">
          {workbook.sheets.map((s, idx) => {
            if (s.hidden && !showHiddenSheets) return null;
            const active = idx === sheetIdx;
            return (
              <div
                key={`${s.name}-${idx}`}
                style={s.tabColor ? { borderBottom: `2px solid ${s.tabColor}` } : undefined}
                className={`group flex items-center gap-1 px-2.5 h-7 rounded-md text-xs transition-colors shrink-0 ${
                  active
                    ? 'bg-white dark:bg-[#252B36] text-[#107C41] dark:text-[#34D399] font-semibold border border-slate-200 dark:border-slate-700'
                    : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800 cursor-pointer'
                } ${s.hidden ? 'opacity-55 italic' : ''}`}
                onClick={() => {
                  commitWorkbook({ ...workbook, activeSheetIdx: idx }, false);
                  setSelected({ r: 0, c: 0 });
                  setRangeEnd({ r: 0, c: 0 });
                  setOpenFilterCol(null);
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

        <div className="hidden md:flex items-center gap-3 text-[11px] text-slate-600 dark:text-slate-300 font-mono tabular-nums pr-2 shrink-0">
          {workbook.macros?.hasMacros && (
            <button
              onClick={() => {
                setRibbonTab('macro');
                setDrawer('macros');
              }}
              className="text-[#107C41] dark:text-[#34D399] font-sans font-medium hover:underline cursor-pointer"
            >
              VBA ({workbook.macros.modules.length})
            </button>
          )}
          {selectionStats && (
            <>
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
            </>
          )}
        </div>
      </div>

      {/* Interactive Chart Modal */}
      <ExcelChartModal
        open={chartOpen}
        onClose={() => setChartOpen(false)}
        title={`ក្រាហ្វ — ${sheet.name} (${selectionRef})`}
        labels={chartData.labels}
        series={chartData.series}
      />
    </div>
  );
}
