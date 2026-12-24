import FormulaParser from 'fast-formula-parser';
import * as XLSX from 'xlsx';
import type { CellMerge, CellStyle, SheetData, WorkbookData } from '../types/office';

const MIN_ROWS = 30;
const MIN_COLS = 14;
const MAX_IMPORT_ROWS = 500;
const MAX_IMPORT_COLS = 52;

function normalizeHexColor(rgb?: string): string | undefined {
  if (!rgb || typeof rgb !== 'string') return undefined;
  const clean = rgb.replace(/^#/, '').trim();
  if (clean.length === 8) return `#${clean.slice(2)}`; // ARGB -> RGB
  if (clean.length === 6) return `#${clean}`;
  return undefined;
}

function excelColWidthToPx(col?: XLSX.ColInfo): number {
  if (!col) return 108;
  if (col.wpx && col.wpx > 0) return Math.min(480, Math.max(40, Math.round(col.wpx)));
  if (col.wch && col.wch > 0) return Math.min(480, Math.max(40, Math.round(col.wch * 8.2 + 12)));
  return 108;
}

function extractStyle(cell: XLSX.CellObject | undefined): CellStyle | null {
  if (!cell) return null;
  const style: CellStyle = {};
  const s = cell.s as
    | {
        font?: { bold?: boolean; italic?: boolean; underline?: boolean; sz?: number; color?: { rgb?: string } };
        fill?: { fgColor?: { rgb?: string }; bgColor?: { rgb?: string }; patternType?: string };
        alignment?: { horizontal?: string; vertical?: string; wrapText?: boolean };
        border?: { top?: unknown; bottom?: unknown; left?: unknown; right?: unknown };
      }
    | undefined;

  if (cell.z && typeof cell.z === 'string' && cell.z !== 'General') {
    style.numFmt = cell.z;
  }

  if (s) {
    if (s.font?.bold) style.bold = true;
    if (s.font?.italic) style.italic = true;
    if (s.font?.underline) style.underline = true;
    if (s.font?.sz) style.fontSize = Math.min(28, Math.max(10, Math.round(s.font.sz * 1.15)));
    const fc = normalizeHexColor(s.font?.color?.rgb);
    if (fc && fc.toUpperCase() !== '#000000') style.color = fc;

    if (s.fill?.patternType !== 'none') {
      const bg = normalizeHexColor(s.fill?.fgColor?.rgb);
      if (bg && bg.toUpperCase() !== '#FFFFFF' && bg.toUpperCase() !== '#000000') {
        style.bg = bg;
      }
    }

    if (s.alignment?.horizontal === 'left' || s.alignment?.horizontal === 'center' || s.alignment?.horizontal === 'right') {
      style.align = s.alignment.horizontal;
    }
    if (s.alignment?.vertical === 'top' || s.alignment?.vertical === 'bottom') {
      style.vAlign = s.alignment.vertical;
    } else if (s.alignment?.vertical === 'center') {
      style.vAlign = 'middle';
    }
    if (s.alignment?.wrapText) style.wrap = true;
    if (s.border && (s.border.top || s.border.bottom || s.border.left || s.border.right)) {
      style.border = true;
    }
  }

  return Object.keys(style).length > 0 ? style : null;
}

export function parseWorkbookBuffer(buffer: ArrayBuffer): WorkbookData {
  const wb = XLSX.read(buffer, {
    type: 'array',
    cellFormula: true,
    cellStyles: true,
    cellNF: true,
    cellDates: false,
    sheetStubs: true,
  });

  const sheets: SheetData[] = wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name];
    const ref = ws['!ref'];
    const range = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

    const rowCount = Math.min(MAX_IMPORT_ROWS, Math.max(MIN_ROWS, range.e.r + 6));
    const colCount = Math.min(MAX_IMPORT_COLS, Math.max(MIN_COLS, range.e.c + 3));

    const rows: (string | number | boolean | null)[][] = [];
    const styles: Record<string, CellStyle> = {};

    for (let r = 0; r < rowCount; r++) {
      const rowArr: (string | number | boolean | null)[] = [];
      for (let c = 0; c < colCount; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr] as XLSX.CellObject | undefined;
        if (!cell) {
          rowArr.push(null);
          continue;
        }
        if (cell.f) {
          rowArr.push(cell.f.startsWith('=') ? cell.f : `=${cell.f}`);
        } else if (cell.t === 'n' && typeof cell.v === 'number') {
          rowArr.push(cell.v);
        } else if (cell.t === 'b' && typeof cell.v === 'boolean') {
          rowArr.push(cell.v);
        } else if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
          rowArr.push(typeof cell.v === 'number' || typeof cell.v === 'boolean' ? cell.v : String(cell.v));
        } else {
          rowArr.push(null);
        }

        const st = extractStyle(cell);
        if (st) {
          styles[`${r},${c}`] = st;
        }
      }
      rows.push(rowArr);
    }

    const merges: CellMerge[] = (ws['!merges'] || [])
      .filter((m) => m.e.r < rowCount && m.e.c < colCount)
      .map((m) => ({
        s: { r: m.s.r, c: m.s.c },
        e: { r: m.e.r, c: m.e.c },
      }));

    const colWidths: number[] = [];
    for (let c = 0; c < colCount; c++) {
      colWidths.push(excelColWidthToPx(ws['!cols']?.[c]));
    }

    const rowHeights: number[] = [];
    for (let r = 0; r < rowCount; r++) {
      const info = ws['!rows']?.[r];
      if (info?.hpx && info.hpx > 0) rowHeights.push(Math.min(180, Math.max(22, Math.round(info.hpx))));
      else if (info?.hpt && info.hpt > 0) rowHeights.push(Math.min(180, Math.max(22, Math.round(info.hpt * 1.33))));
      else rowHeights.push(28);
    }

    return {
      name,
      rows,
      styles,
      merges,
      colWidths,
      rowHeights,
      freezeRow: 0,
    };
  });

  if (sheets.length === 0) {
    sheets.push(createEmptySheet('Sheet1'));
  }

  return { sheets, activeSheetIdx: 0 };
}

export function createEmptySheet(name = 'Sheet1', rowCount = 35, colCount = 14): SheetData {
  return {
    name,
    rows: Array.from({ length: rowCount }, () => new Array(colCount).fill(null)),
    styles: {},
    merges: [],
    colWidths: new Array(colCount).fill(110),
    rowHeights: new Array(rowCount).fill(28),
    freezeRow: 0,
  };
}

export function createEmptyWorkbook(): WorkbookData {
  return {
    sheets: [createEmptySheet('Sheet1')],
    activeSheetIdx: 0,
  };
}

function normalizeRawCell(cell: string | number | boolean | null | undefined): string | number | boolean | null {
  if (cell === null || cell === undefined || cell === '') return null;
  if (typeof cell === 'string') {
    if (cell.startsWith('=')) return cell;
    const trimmed = cell.trim();
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
      const num = Number(trimmed);
      if (Number.isFinite(num)) return num;
    }
    return cell;
  }
  return cell;
}

/**
 * Evaluates a workbook via fast-formula-parser (MIT, zero license limits) with memoization,
 * circular-reference detection, cross-sheet references, and quoted Unicode/Khmer sheet names.
 */
export function createWorkbookEvaluator(workbook: WorkbookData) {
  const sheetByName = new Map<string, SheetData>();
  workbook.sheets.forEach((s) => sheetByName.set(s.name, s));
  const cache = new Map<string, unknown>();
  const visiting = new Set<string>();

  const evalCell = (sheetName: string, r0: number, c0: number): unknown => {
    const key = `${sheetName}!${r0},${c0}`;
    if (cache.has(key)) return cache.get(key);
    if (visiting.has(key)) return '#CYCLE!';

    const sheet = sheetByName.get(sheetName);
    if (!sheet) return '#REF!';
    const raw = normalizeRawCell(sheet.rows[r0]?.[c0]);
    if (raw === null || typeof raw !== 'string' || !raw.startsWith('=')) {
      cache.set(key, raw);
      return raw;
    }

    visiting.add(key);
    let result: unknown;
    try {
      const parser = new FormulaParser({
        onCell: ({ sheet: s, row, col }: { sheet: string; row: number; col: number }) =>
          evalCell(s || sheetName, row - 1, col - 1),
        onRange: (ref: { sheet: string; from: { row: number; col: number }; to: { row: number; col: number } }) => {
          const targetSheet = ref.sheet || sheetName;
          const out: unknown[][] = [];
          const maxR = Math.min(ref.to.row, (sheetByName.get(targetSheet)?.rows.length ?? 0));
          const maxC = Math.min(ref.to.col, (sheetByName.get(targetSheet)?.rows[0]?.length ?? 0));
          for (let r = ref.from.row; r <= maxR; r++) {
            const rowArr: unknown[] = [];
            for (let c = ref.from.col; c <= maxC; c++) {
              rowArr.push(evalCell(targetSheet, r - 1, c - 1));
            }
            out.push(rowArr);
          }
          return out;
        },
      });
      result = parser.parse(raw.slice(1), { sheet: sheetName, row: r0 + 1, col: c0 + 1 });
    } catch (err: unknown) {
      const e = err as { _error?: string; message?: string };
      result = e?._error || '#ERROR!';
    }
    visiting.delete(key);
    cache.set(key, result);
    return result;
  };

  return {
    getValue: (sheetName: string, r0: number, c0: number) => evalCell(sheetName, r0, c0),
    evaluateSheet: (sheetIdx: number): unknown[][] => {
      const s = workbook.sheets[sheetIdx];
      if (!s) return [];
      return s.rows.map((row, r) => row.map((_, c) => evalCell(s.name, r, c)));
    },
  };
}

/**
 * Export workbook back to real .xlsx preserving formulas, merges, column widths, row heights, and number formats.
 */
export function exportWorkbookToXlsx(workbook: WorkbookData, fileName: string): void {
  const wb = XLSX.utils.book_new();
  const evaluator = createWorkbookEvaluator(workbook);

  workbook.sheets.forEach((sheet, sIdx) => {
    const ws: XLSX.WorkSheet = {};
    let maxR = 0;
    let maxC = 0;

    for (let r = 0; r < sheet.rows.length; r++) {
      for (let c = 0; c < sheet.rows[r].length; c++) {
        const raw = sheet.rows[r][c];
        if (raw === null || raw === undefined || raw === '') continue;
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;

        const addr = XLSX.utils.encode_cell({ r, c });
        const st = sheet.styles[`${r},${c}`];
        let cell: XLSX.CellObject;

        if (typeof raw === 'string' && raw.startsWith('=')) {
          const val = evaluator.getValue(sheet.name, r, c);
          const formula = raw.slice(1);
          if (typeof val === 'number') {
            cell = { t: 'n', v: val, f: formula };
          } else if (typeof val === 'boolean') {
            cell = { t: 'b', v: val, f: formula };
          } else {
            cell = { t: 's', v: val != null ? String(val) : '', f: formula };
          }
        } else if (typeof raw === 'number') {
          cell = { t: 'n', v: raw };
        } else if (typeof raw === 'boolean') {
          cell = { t: 'b', v: raw };
        } else if (typeof raw === 'string' && /^-?\d+(\.\d+)?$/.test(raw.trim())) {
          cell = { t: 'n', v: Number(raw.trim()) };
        } else {
          cell = { t: 's', v: String(raw) };
        }

        if (st?.numFmt) {
          cell.z = st.numFmt;
        }
        ws[addr] = cell;
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
    if (sheet.merges.length > 0) {
      ws['!merges'] = sheet.merges.map((m) => ({
        s: { r: m.s.r, c: m.s.c },
        e: { r: m.e.r, c: m.e.c },
      }));
    }
    ws['!cols'] = sheet.colWidths.slice(0, maxC + 1).map((wpx) => ({ wpx }));
    ws['!rows'] = sheet.rowHeights.slice(0, maxR + 1).map((hpx) => ({ hpx }));

    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31) || `Sheet${sIdx + 1}`);
  });

  const safeName = fileName.replace(/\.xlsx$/i, '') || 'spreadsheet';
  XLSX.writeFile(wb, `${safeName}.xlsx`);
}

export function exportSheetToCsv(sheet: SheetData, values: unknown[][], fileName: string): void {
  let maxR = 0;
  let maxC = 0;
  for (let r = 0; r < sheet.rows.length; r++) {
    for (let c = 0; c < sheet.rows[r].length; c++) {
      if (sheet.rows[r][c] !== null && sheet.rows[r][c] !== undefined && sheet.rows[r][c] !== '') {
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
  }
  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const cells: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const val = values[r]?.[c];
      const str = val === null || val === undefined ? '' : String(val);
      cells.push(`"${str.replace(/"/g, '""')}"`);
    }
    lines.push(cells.join(','));
  }
  const blob = new Blob(['\ufeff', lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${fileName.replace(/\.csv$/i, '') || 'sheet'}.csv`;
  a.click();
  URL.revokeObjectURL(url);
}

export interface FormulaSuggestion {
  name: string;
  syntax: string;
  desc: string;
}

export const EXCEL_FORMULA_CATALOG: FormulaSuggestion[] = [
  { name: 'SUM', syntax: 'SUM(A1:A10)', desc: 'បូកសរុបតម្លៃទាំងអស់' },
  { name: 'SUMIF', syntax: 'SUMIF(range, criteria, sum_range)', desc: 'បូកសរុបតាមលក្ខខណ្ឌ' },
  { name: 'SUMIFS', syntax: 'SUMIFS(sum_range, range1, crit1, ...)', desc: 'បូកសរុបតាមលក្ខខណ្ឌច្រើន' },
  { name: 'AVERAGE', syntax: 'AVERAGE(A1:A10)', desc: 'គណនាមធ្យមភាគ' },
  { name: 'AVERAGEIF', syntax: 'AVERAGEIF(range, criteria, avg_range)', desc: 'មធ្យមភាគតាមលក្ខខណ្ឌ' },
  { name: 'COUNT', syntax: 'COUNT(A1:A10)', desc: 'រាប់ចំនួនក្រឡាជាលេខ' },
  { name: 'COUNTA', syntax: 'COUNTA(A1:A10)', desc: 'រាប់ក្រឡាដែលមិនទទេ' },
  { name: 'COUNTIF', syntax: 'COUNTIF(range, criteria)', desc: 'រាប់តាមលក្ខខណ្ឌ' },
  { name: 'IF', syntax: 'IF(condition, true_val, false_val)', desc: 'លក្ខខណ្ឌ បើពិត/មិនពិត' },
  { name: 'IFS', syntax: 'IFS(cond1, val1, cond2, val2)', desc: 'លក្ខខណ្ឌច្រើនជាន់' },
  { name: 'IFERROR', syntax: 'IFERROR(value, fallback)', desc: 'ជំនួសតម្លៃបើមាន Error' },
  { name: 'VLOOKUP', syntax: 'VLOOKUP(key, table, col, FALSE)', desc: 'ស្វែងរកទិន្នន័យតាមជួរឈរ' },
  { name: 'HLOOKUP', syntax: 'HLOOKUP(key, table, row, FALSE)', desc: 'ស្វែងរកទិន្នន័យតាមជួរដេក' },
  { name: 'INDEX', syntax: 'INDEX(range, row, col)', desc: 'ទាញតម្លៃតាមទីតាំង' },
  { name: 'MATCH', syntax: 'MATCH(value, range, 0)', desc: 'រកលេខរៀងទីតាំងតម្លៃ' },
  { name: 'MAX', syntax: 'MAX(A1:A10)', desc: 'រកតម្លៃខ្ពស់បំផុត' },
  { name: 'MIN', syntax: 'MIN(A1:A10)', desc: 'រកតម្លៃទាបបំផុត' },
  { name: 'ROUND', syntax: 'ROUND(number, decimals)', desc: 'បង្គត់លេខ' },
  { name: 'ABS', syntax: 'ABS(number)', desc: 'តម្លៃដាច់ខាត' },
  { name: 'CONCAT', syntax: 'CONCAT(A1, " ", B1)', desc: 'ភ្ជាប់អត្ថបទ' },
  { name: 'LEFT', syntax: 'LEFT(text, num)', desc: 'កាត់អក្សរពីខាងឆ្វេង' },
  { name: 'RIGHT', syntax: 'RIGHT(text, num)', desc: 'កាត់អក្សរពីខាងស្តាំ' },
  { name: 'MID', syntax: 'MID(text, start, num)', desc: 'កាត់អក្សរពីកណ្តាល' },
  { name: 'LEN', syntax: 'LEN(text)', desc: 'រាប់ប្រវែងតួអក្សរ' },
  { name: 'UPPER', syntax: 'UPPER(text)', desc: 'បម្លែងជាអក្សរធំ' },
  { name: 'LOWER', syntax: 'LOWER(text)', desc: 'បម្លែងជាអក្សរតូច' },
  { name: 'TRIM', syntax: 'TRIM(text)', desc: 'លុបដកឃ្លាលើស' },
  { name: 'TODAY', syntax: 'TODAY()', desc: 'កាលបរិច្ឆេទថ្ងៃនេះ' },
  { name: 'YEAR', syntax: 'YEAR(date)', desc: 'ទាញយកឆ្នាំ' },
  { name: 'MONTH', syntax: 'MONTH(date)', desc: 'ទាញយកខែ' },
  { name: 'DAY', syntax: 'DAY(date)', desc: 'ទាញយកថ្ងៃ' },
  { name: 'PMT', syntax: 'PMT(rate, nper, pv)', desc: 'គណនាប្រាក់បង់រំលស់' },
];
