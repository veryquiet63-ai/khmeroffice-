import FormulaParser from 'fast-formula-parser';
import * as XLSX from 'xlsx';
import type {
  CellComment,
  CellMerge,
  CellStyle,
  ConditionalFormatRule,
  DataValidationRule,
  DefinedName,
  SheetData,
  WorkbookData,
} from '../types/office';
import {
  EXCEL_FORMULA_CATALOG,
  createExcel2026Functions,
  normalizeExcelFormula,
} from './excelFunctions';
import { enrichWorkbookFromArchive, injectVbaProjectIntoXlsm } from './xlsmXmlParser';

export { EXCEL_FORMULA_CATALOG };
export type { FormulaSuggestion } from './excelFunctions';

const MIN_ROWS = 30;
const MIN_COLS = 14;
const MAX_IMPORT_ROWS = 1500;
const MAX_IMPORT_COLS = 52;

function excelColWidthToPx(col?: XLSX.ColInfo): number {
  if (!col) return 108;
  if (col.wpx && col.wpx > 0) return Math.min(480, Math.max(40, Math.round(col.wpx)));
  if (col.wch && col.wch > 0) return Math.min(480, Math.max(40, Math.round(col.wch * 8.2 + 12)));
  return 108;
}

export function isCellInSqref(r0: number, c0: number, sqref: string): boolean {
  if (!sqref) return false;
  const parts = sqref.split(/\s+/);
  for (const part of parts) {
    const cleaned = part.replace(/\$/g, '');
    const [a, b] = cleaned.split(':');
    const p1 = parseA1(a);
    if (!p1) continue;
    const p2 = b ? parseA1(b) : p1;
    if (!p2) continue;
    const rMin = Math.min(p1.r, p2.r);
    const rMax = Math.max(p1.r, p2.r);
    const cMin = Math.min(p1.c, p2.c);
    const cMax = Math.max(p1.c, p2.c);
    if (r0 >= rMin && r0 <= rMax && c0 >= cMin && c0 <= cMax) return true;
  }
  return false;
}

export function parseA1(ref?: string): { r: number; c: number } | null {
  if (!ref) return null;
  const m = ref.trim().match(/^\$?([A-Z]+)\$?(\d+)$/i);
  if (!m) return null;
  let c = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i++) c = c * 26 + (letters.charCodeAt(i) - 64);
  return { r: Number(m[2]) - 1, c: c - 1 };
}

export function parseRangeRef(
  ref: string
): { r1: number; c1: number; r2: number; c2: number; sheetName?: string } | null {
  if (!ref) return null;
  let sheetName: string | undefined;
  let local = ref.trim();
  const bang = local.lastIndexOf('!');
  if (bang >= 0) {
    sheetName = local.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    local = local.slice(bang + 1);
  }
  const [a, b] = local.replace(/\$/g, '').split(':');
  const p1 = parseA1(a);
  if (!p1) return null;
  const p2 = b ? parseA1(b) : p1;
  if (!p2) return null;
  return {
    sheetName,
    r1: Math.min(p1.r, p2.r),
    r2: Math.max(p1.r, p2.r),
    c1: Math.min(p1.c, p2.c),
    c2: Math.max(p1.c, p2.c),
  };
}

/**
 * Resolves dropdown list options for a DataValidationRule (literal "A,B,C" or cell range "$E$1:$E$5").
 */
export function resolveValidationListOptions(
  rule: DataValidationRule,
  workbook: WorkbookData,
  activeSheet: SheetData,
  evaluator: ReturnType<typeof createWorkbookEvaluator>
): string[] {
  if (rule.type !== 'list' || !rule.formula1) return [];
  const f1 = rule.formula1.trim();
  if (f1.startsWith('"') && f1.endsWith('"')) {
    return f1
      .slice(1, -1)
      .split(',')
      .map((s) => s.trim())
      .filter((s) => s.length > 0);
  }
  const range = parseRangeRef(f1);
  if (range) {
    const targetSheet = range.sheetName
      ? workbook.sheets.find((s) => s.name === range.sheetName) || activeSheet
      : activeSheet;
    const opts: string[] = [];
    for (let r = range.r1; r <= Math.min(range.r2, targetSheet.rows.length - 1); r++) {
      for (let c = range.c1; c <= Math.min(range.c2, (targetSheet.rows[r]?.length ?? 1) - 1); c++) {
        const v = evaluator.getValue(targetSheet.name, r, c);
        if (v !== null && v !== undefined && String(v).trim() !== '') {
          opts.push(String(v));
        }
      }
    }
    return opts;
  }
  if (f1.includes(',')) {
    return f1.split(',').map((s) => s.trim()).filter(Boolean);
  }
  return [];
}

/**
 * Evaluates Conditional Formatting rules for a specific cell and returns dynamic style + optional dataBar %.
 */
export function evaluateConditionalFormat(
  rules: ConditionalFormatRule[] | undefined,
  r0: number,
  c0: number,
  value: unknown,
  evaluatedValues: unknown[][]
): { bg?: string; color?: string; bold?: boolean; dataBarPct?: number; barColor?: string } | null {
  if (!rules || rules.length === 0) return null;
  let result: { bg?: string; color?: string; bold?: boolean; dataBarPct?: number; barColor?: string } | null = null;

  for (const rule of rules) {
    if (!isCellInSqref(r0, c0, rule.sqref)) continue;

    if (rule.type === 'dataBar' && typeof value === 'number' && Number.isFinite(value)) {
      const range = parseRangeRef(rule.sqref.split(/\s+/)[0]);
      if (range) {
        let min = 0;
        let max = 0;
        for (let r = range.r1; r <= Math.min(range.r2, evaluatedValues.length - 1); r++) {
          for (let c = range.c1; c <= Math.min(range.c2, (evaluatedValues[r]?.length ?? 1) - 1); c++) {
            const v = evaluatedValues[r]?.[c];
            if (typeof v === 'number' && Number.isFinite(v)) {
              if (v < min) min = v;
              if (v > max) max = v;
            }
          }
        }
        const span = max - min || 1;
        const pct = Math.max(0, Math.min(100, ((value - min) / span) * 100));
        result = { ...(result || {}), dataBarPct: pct, barColor: rule.barColor || '#107C41' };
      }
      continue;
    }

    if (rule.type === 'containsText' && rule.value1) {
      const needle = rule.value1.replace(/^"|"$/g, '').toLowerCase();
      if (needle && String(value ?? '').toLowerCase().includes(needle)) {
        result = { ...(result || {}), bg: rule.bg, color: rule.color, bold: rule.bold };
      }
      continue;
    }

    if (rule.type === 'cellIs' && rule.value1 !== undefined) {
      const vNum = typeof value === 'number' ? value : Number(String(value ?? '').replace(/[,$\s៛]/g, ''));
      const t1 = Number(String(rule.value1).replace(/^"|"$/g, ''));
      const t2 = rule.value2 !== undefined ? Number(String(rule.value2).replace(/^"|"$/g, '')) : NaN;
      let match = false;
      if (!Number.isNaN(vNum) && !Number.isNaN(t1)) {
        switch (rule.operator) {
          case 'greaterThan':
            match = vNum > t1;
            break;
          case 'lessThan':
            match = vNum < t1;
            break;
          case 'greaterThanOrEqual':
            match = vNum >= t1;
            break;
          case 'lessThanOrEqual':
            match = vNum <= t1;
            break;
          case 'equal':
            match = vNum === t1;
            break;
          case 'notEqual':
            match = vNum !== t1;
            break;
          case 'between':
            match = !Number.isNaN(t2) && vNum >= Math.min(t1, t2) && vNum <= Math.max(t1, t2);
            break;
        }
      } else if (rule.operator === 'equal') {
        match = String(value ?? '').toLowerCase() === String(rule.value1).replace(/^"|"$/g, '').toLowerCase();
      } else if (rule.operator === 'notEqual') {
        match = String(value ?? '').toLowerCase() !== String(rule.value1).replace(/^"|"$/g, '').toLowerCase();
      }
      if (match) {
        result = { ...(result || {}), bg: rule.bg, color: rule.color, bold: rule.bold };
      }
    }
  }
  return result;
}

/**
 * Full-fidelity Excel / XLSM workbook parser combining SheetJS + JSZip XML enrichment.
 * Supports .xlsx, .xlsm (including VBA inspection & preservation), .xls, .ods, .csv, .tsv.
 */
export async function parseWorkbookBuffer(buffer: ArrayBuffer, ext = 'xlsx'): Promise<WorkbookData> {
  const lowerExt = ext.toLowerCase();
  const isZipSpreadsheet = ['xlsx', 'xlsm', 'xltx', 'xltm'].includes(lowerExt);

  const wb = XLSX.read(buffer, {
    type: 'array',
    cellFormula: true,
    cellStyles: true,
    cellNF: true,
    cellDates: false,
    sheetStubs: true,
    bookVBA: true,
  });

  const enrichment = isZipSpreadsheet
    ? await enrichWorkbookFromArchive(buffer, wb.SheetNames)
    : { sheetsByName: {} };

  // Extract Defined Names / Named Ranges
  const definedNames: DefinedName[] = (wb.Workbook?.Names || [])
    .filter((n) => n?.Name && n?.Ref && !n.Name.startsWith('_xlnm.'))
    .map((n) => ({ name: n.Name, ref: n.Ref }));

  const sheets: SheetData[] = wb.SheetNames.map((name, sIdx) => {
    const ws = wb.Sheets[name];
    const xmlExtra = enrichment.sheetsByName[name];
    const ref = ws['!ref'];
    const range = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

    const rowCount = Math.min(MAX_IMPORT_ROWS, Math.max(MIN_ROWS, range.e.r + 6));
    const colCount = Math.min(MAX_IMPORT_COLS, Math.max(MIN_COLS, range.e.c + 3));

    const rows: (string | number | boolean | null)[][] = [];
    const styles: Record<string, CellStyle> = { ...(xmlExtra?.styles || {}) };
    const comments: Record<string, CellComment> = {};
    const hyperlinks: Record<string, string> = {};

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
          const norm = normalizeExcelFormula(cell.f);
          rowArr.push(norm.startsWith('=') ? norm : `=${norm}`);
        } else if (cell.t === 'n' && typeof cell.v === 'number') {
          rowArr.push(cell.v);
        } else if (cell.t === 'b' && typeof cell.v === 'boolean') {
          rowArr.push(cell.v);
        } else if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
          rowArr.push(typeof cell.v === 'number' || typeof cell.v === 'boolean' ? cell.v : String(cell.v));
        } else {
          rowArr.push(null);
        }

        // Preserve SheetJS number format if XML style didn't already capture it
        if (cell.z && typeof cell.z === 'string' && cell.z !== 'General') {
          const key = `${r},${c}`;
          styles[key] = { ...(styles[key] || {}), numFmt: styles[key]?.numFmt || cell.z };
        }

        // Comments / Notes
        if (Array.isArray(cell.c) && cell.c.length > 0) {
          const first = cell.c[0] as { a?: string; t?: string };
          if (first?.t) {
            comments[`${r},${c}`] = { author: first.a, text: String(first.t).trim() };
          }
        }

        // Hyperlinks
        const link = cell.l as { Target?: string } | undefined;
        if (link?.Target) {
          hyperlinks[`${r},${c}`] = link.Target;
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

    const sheetMeta = wb.Workbook?.Sheets?.[sIdx] as { Hidden?: number } | undefined;

    return {
      name,
      rows,
      styles,
      merges,
      colWidths,
      rowHeights,
      freezeRow: xmlExtra?.freezeRow || 0,
      freezeCol: xmlExtra?.freezeCol || 0,
      comments: Object.keys(comments).length ? comments : undefined,
      hyperlinks: Object.keys(hyperlinks).length ? hyperlinks : undefined,
      dataValidations: xmlExtra?.dataValidations?.length ? xmlExtra.dataValidations : undefined,
      conditionalFormats: xmlExtra?.conditionalFormats?.length ? xmlExtra.conditionalFormats : undefined,
      autoFilterRef: xmlExtra?.autoFilterRef,
      hiddenRows: xmlExtra?.hiddenRows?.length ? xmlExtra.hiddenRows : undefined,
      hiddenCols: xmlExtra?.hiddenCols?.length ? xmlExtra.hiddenCols : undefined,
      hidden: Boolean(sheetMeta?.Hidden),
      tabColor: xmlExtra?.tabColor,
      showGridlines: xmlExtra?.showGridlines ?? true,
    };
  });

  if (sheets.length === 0) {
    sheets.push(createEmptySheet('Sheet1'));
  }

  const firstVisible = Math.max(
    0,
    sheets.findIndex((s) => !s.hidden)
  );

  return {
    sheets,
    activeSheetIdx: firstVisible,
    definedNames: definedNames.length ? definedNames : undefined,
    macros: enrichment.macros,
    isXlsm: lowerExt === 'xlsm' || Boolean(enrichment.macros?.hasMacros),
    sourceExt: lowerExt,
  };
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
    freezeCol: 0,
    showGridlines: true,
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

const CUSTOM_EXCEL_2026_FUNCTIONS = createExcel2026Functions();

/**
 * Evaluates a workbook via fast-formula-parser (MIT) extended with modern Excel 2026 functions
 * (XLOOKUP, XMATCH, IFS, SWITCH, IFNA, TEXTJOIN, FILTER, UNIQUE, SORT, MINIFS, MAXIFS, SUMPRODUCT, etc.),
 * Named Ranges, memoization, circular-ref detection, and quoted Khmer/Unicode sheet names.
 */
export function createWorkbookEvaluator(workbook: WorkbookData) {
  const sheetByName = new Map<string, SheetData>();
  workbook.sheets.forEach((s) => sheetByName.set(s.name, s));
  const namedMap = new Map<string, string>();
  (workbook.definedNames || []).forEach((d) => namedMap.set(d.name.toUpperCase(), d.ref));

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
      let normalized = normalizeExcelFormula(raw.slice(1));
      // Substitute scalar literal Defined Names (e.g. TAX = 2) outside quoted strings
      if (namedMap.size > 0) {
        const parts = normalized.split(/("(?:[^"]|"")*")/g);
        normalized = parts
          .map((seg, i) => {
            if (i % 2 === 1) return seg;
            return seg.replace(/\b([A-Za-z_][A-Za-z0-9_.]*)\b/g, (tok) => {
              const ref = namedMap.get(tok.toUpperCase());
              if (ref && /^-?\d+(\.\d+)?$/.test(ref.trim())) return `(${ref.trim()})`;
              return tok;
            });
          })
          .join('');
      }
      const parser = new FormulaParser({
        functions: CUSTOM_EXCEL_2026_FUNCTIONS,
        onVariable: (name: string, curSheet: string) => {
          const ref = namedMap.get(name.toUpperCase());
          if (!ref) return null;
          const parsedRange = parseRangeRef(ref);
          if (!parsedRange) return null;
          const target = parsedRange.sheetName || curSheet || sheetName;
          if (parsedRange.r1 === parsedRange.r2 && parsedRange.c1 === parsedRange.c2) {
            return { sheet: target, row: parsedRange.r1 + 1, col: parsedRange.c1 + 1 };
          }
          return {
            sheet: target,
            from: { row: parsedRange.r1 + 1, col: parsedRange.c1 + 1 },
            to: { row: parsedRange.r2 + 1, col: parsedRange.c2 + 1 },
          };
        },
        onCell: ({ sheet: s, row, col }: { sheet: string; row: number; col: number }) =>
          evalCell(s || sheetName, row - 1, col - 1),
        onRange: (ref: { sheet: string; from: { row: number; col: number }; to: { row: number; col: number } }) => {
          const targetSheet = ref.sheet || sheetName;
          const out: unknown[][] = [];
          const maxR = Math.min(ref.to.row, sheetByName.get(targetSheet)?.rows.length ?? 0);
          const maxC = Math.min(ref.to.col, sheetByName.get(targetSheet)?.rows[0]?.length ?? 0);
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
      result = parser.parse(normalized, { sheet: sheetName, row: r0 + 1, col: c0 + 1 });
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

function buildSheetJsWorkbook(workbook: WorkbookData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const evaluator = createWorkbookEvaluator(workbook);

  workbook.sheets.forEach((sheet, sIdx) => {
    const ws: XLSX.WorkSheet = {};
    let maxR = 0;
    let maxC = 0;

    for (let r = 0; r < sheet.rows.length; r++) {
      for (let c = 0; c < sheet.rows[r].length; c++) {
        const raw = sheet.rows[r][c];
        const comment = sheet.comments?.[`${r},${c}`];
        const link = sheet.hyperlinks?.[`${r},${c}`];
        if ((raw === null || raw === undefined || raw === '') && !comment && !link) continue;
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;

        const addr = XLSX.utils.encode_cell({ r, c });
        const st = sheet.styles[`${r},${c}`];
        let cell: XLSX.CellObject;

        if (typeof raw === 'string' && raw.startsWith('=')) {
          const val = evaluator.getValue(sheet.name, r, c);
          const formula = raw.slice(1);
          if (typeof val === 'number') cell = { t: 'n', v: val, f: formula };
          else if (typeof val === 'boolean') cell = { t: 'b', v: val, f: formula };
          else cell = { t: 's', v: val != null ? String(val) : '', f: formula };
        } else if (typeof raw === 'number') {
          cell = { t: 'n', v: raw };
        } else if (typeof raw === 'boolean') {
          cell = { t: 'b', v: raw };
        } else if (typeof raw === 'string' && /^-?\d+(\.\d+)?$/.test(raw.trim())) {
          cell = { t: 'n', v: Number(raw.trim()) };
        } else {
          cell = { t: 's', v: raw == null ? '' : String(raw) };
        }

        if (st?.numFmt) cell.z = st.numFmt;
        if (comment) cell.c = [{ a: comment.author || 'User', t: comment.text }];
        if (link) cell.l = { Target: link };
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
    if (sheet.autoFilterRef) ws['!autofilter'] = { ref: sheet.autoFilterRef };
    ws['!cols'] = sheet.colWidths.slice(0, maxC + 1).map((wpx, idx) => ({
      wpx,
      hidden: sheet.hiddenCols?.includes(idx) || undefined,
    }));
    ws['!rows'] = sheet.rowHeights.slice(0, maxR + 1).map((hpx, idx) => ({
      hpx,
      hidden: sheet.hiddenRows?.includes(idx) || undefined,
    }));

    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31) || `Sheet${sIdx + 1}`);
  });

  if (workbook.definedNames && workbook.definedNames.length > 0) {
    wb.Workbook = wb.Workbook || {};
    wb.Workbook.Names = workbook.definedNames.map((d) => ({ Name: d.name, Ref: d.ref }));
  }

  return wb;
}

export function exportWorkbookToXlsx(workbook: WorkbookData, fileName: string): void {
  const wb = buildSheetJsWorkbook(workbook);
  const safeName = fileName.replace(/\.(xlsx|xlsm)$/i, '') || 'spreadsheet';
  XLSX.writeFile(wb, `${safeName}.xlsx`);
}

/**
 * Exports workbook to .xlsm preserving original VBA macro binary (xl/vbaProject.bin) when present.
 */
export async function exportWorkbookToXlsm(workbook: WorkbookData, fileName: string): Promise<void> {
  const wb = buildSheetJsWorkbook(workbook);
  const rawArr = XLSX.write(wb, { type: 'array', bookType: 'xlsm', bookVBA: true }) as ArrayBuffer;
  const safeName = fileName.replace(/\.(xlsx|xlsm)$/i, '') || 'workbook';

  let blob: Blob;
  if (workbook.macros?.vbaBase64) {
    blob = await injectVbaProjectIntoXlsm(rawArr, workbook.macros.vbaBase64);
  } else {
    blob = new Blob([rawArr], { type: 'application/vnd.ms-excel.sheet.macroEnabled.12' });
  }

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${safeName}.xlsm`;
  a.click();
  URL.revokeObjectURL(url);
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
