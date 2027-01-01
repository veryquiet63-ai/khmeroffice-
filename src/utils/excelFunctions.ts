/**
 * Modern Excel 2026 formula normalization and custom functions pack for fast-formula-parser.
 * Covers _xlfn./_xlws. prefixes emitted by Excel 2019–2026 / .xlsm workbooks and implements
 * XLOOKUP, XMATCH, IFS, SWITCH, IFNA, TEXTJOIN, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, MINIFS,
 * MAXIFS, FILTER, UNIQUE, SORT, SEQUENCE, CHOOSECOLS, CHOOSEROWS, TAKE, DROP, VSTACK,
 * HSTACK, SUMPRODUCT, EOMONTH, EDATE, NETWORKDAYS, VALUE.
 */

export function normalizeExcelFormula(raw: string): string {
  if (!raw) return raw;
  // Strip Excel XML future-function prefixes so modern formulas calculate cleanly
  return raw
    .replace(/_xlfn\._xlws\./gi, '')
    .replace(/_xlfn\./gi, '')
    .replace(/_xlws\./gi, '')
    .replace(/_xlpm\./gi, '');
}

type ArgWrap = { value?: unknown; isArray?: boolean; isRangeRef?: boolean; isCellRef?: boolean } | unknown;

function unwrap(arg: ArgWrap): unknown {
  if (arg && typeof arg === 'object' && 'value' in (arg as Record<string, unknown>)) {
    return (arg as { value: unknown }).value;
  }
  return arg;
}

function to2D(v: unknown): unknown[][] {
  if (!Array.isArray(v)) return [[v]];
  if (v.length === 0) return [];
  if (Array.isArray(v[0])) return v as unknown[][];
  return (v as unknown[]).map((item) => [item]);
}

function flatten(v: unknown): unknown[] {
  if (!Array.isArray(v)) return [v];
  return v.flat(Infinity);
}

function toNum(v: unknown): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null || v === undefined || v === '') return NaN;
  const cleaned = String(v).replace(/[,$\s៛]/g, '');
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : NaN;
}

function matchesCriteria(cellVal: unknown, criteria: unknown): boolean {
  if (criteria === null || criteria === undefined) return cellVal === null || cellVal === undefined || cellVal === '';
  const critStr = String(criteria);
  const opMatch = critStr.match(/^(<=|>=|<>|<|>|=)(.*)$/);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const cn = toNum(cellVal);
    const rn = toNum(rhsRaw);
    if (!Number.isNaN(cn) && !Number.isNaN(rn)) {
      if (op === '>') return cn > rn;
      if (op === '<') return cn < rn;
      if (op === '>=') return cn >= rn;
      if (op === '<=') return cn <= rn;
      if (op === '<>') return cn !== rn;
      if (op === '=') return cn === rn;
    }
    const cs = String(cellVal ?? '').toLowerCase();
    const rs = rhsRaw.toLowerCase();
    if (op === '=') return cs === rs;
    if (op === '<>') return cs !== rs;
    if (op === '>') return cs > rs;
    if (op === '<') return cs < rs;
    if (op === '>=') return cs >= rs;
    if (op === '<=') return cs <= rs;
  }
  // Wildcard support (* and ?)
  if (critStr.includes('*') || critStr.includes('?')) {
    const escaped = critStr.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
    return new RegExp(`^${escaped}$`, 'i').test(String(cellVal ?? ''));
  }
  const cn = toNum(cellVal);
  const rn = toNum(criteria);
  if (!Number.isNaN(cn) && !Number.isNaN(rn)) return cn === rn;
  return String(cellVal ?? '').toLowerCase() === critStr.toLowerCase();
}

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);

function serialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH_MS + serial * 86400000);
}

function dateToSerial(d: Date): number {
  return Math.floor((Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()) - EXCEL_EPOCH_MS) / 86400000);
}

export function createExcel2026Functions(): Record<string, (...args: unknown[]) => unknown> {
  return {
    XLOOKUP: (...rawArgs: unknown[]) => {
      const lookupVal = unwrap(rawArgs[0]);
      const lookupArr = flatten(unwrap(rawArgs[1]));
      const returnArr = flatten(unwrap(rawArgs[2]));
      const ifNotFound = rawArgs.length > 3 ? unwrap(rawArgs[3]) : '#N/A';
      const matchMode = rawArgs.length > 4 ? Number(unwrap(rawArgs[4]) ?? 0) : 0;
      const searchMode = rawArgs.length > 5 ? Number(unwrap(rawArgs[5]) ?? 1) : 1;

      const indices = lookupArr.map((_, i) => i);
      if (searchMode === -1) indices.reverse();

      let hit = -1;
      if (matchMode === 0) {
        hit = indices.find((i) => matchesCriteria(lookupArr[i], lookupVal)) ?? -1;
      } else if (matchMode === 2) {
        hit = indices.find((i) => matchesCriteria(lookupArr[i], String(lookupVal ?? ''))) ?? -1;
      } else if (matchMode === -1 || matchMode === 1) {
        const targetNum = toNum(lookupVal);
        let bestDiff = Infinity;
        for (const i of indices) {
          const val = toNum(lookupArr[i]);
          if (Number.isNaN(val) || Number.isNaN(targetNum)) continue;
          if (val === targetNum) {
            hit = i;
            break;
          }
          if (matchMode === -1 && val < targetNum && targetNum - val < bestDiff) {
            bestDiff = targetNum - val;
            hit = i;
          }
          if (matchMode === 1 && val > targetNum && val - targetNum < bestDiff) {
            bestDiff = val - targetNum;
            hit = i;
          }
        }
      }
      if (hit < 0) return ifNotFound ?? '#N/A';
      return returnArr[hit] ?? null;
    },

    XMATCH: (...rawArgs: unknown[]) => {
      const lookupVal = unwrap(rawArgs[0]);
      const lookupArr = flatten(unwrap(rawArgs[1]));
      const matchMode = rawArgs.length > 2 ? Number(unwrap(rawArgs[2]) ?? 0) : 0;
      const searchMode = rawArgs.length > 3 ? Number(unwrap(rawArgs[3]) ?? 1) : 1;

      const indices = lookupArr.map((_, i) => i);
      if (searchMode === -1) indices.reverse();
      if (matchMode === 0 || matchMode === 2) {
        const hit = indices.find((i) => matchesCriteria(lookupArr[i], lookupVal));
        return hit !== undefined ? hit + 1 : '#N/A';
      }
      const target = toNum(lookupVal);
      for (const i of indices) {
        const v = toNum(lookupArr[i]);
        if (v === target || (matchMode === -1 && v <= target) || (matchMode === 1 && v >= target)) {
          return i + 1;
        }
      }
      return '#N/A';
    },

    IFS: (...rawArgs: unknown[]) => {
      for (let i = 0; i + 1 < rawArgs.length; i += 2) {
        const cond = unwrap(rawArgs[i]);
        if (cond === true || (typeof cond === 'number' && cond !== 0)) {
          return unwrap(rawArgs[i + 1]);
        }
      }
      return '#N/A';
    },

    SWITCH: (...rawArgs: unknown[]) => {
      const expr = unwrap(rawArgs[0]);
      const rest = rawArgs.slice(1);
      for (let i = 0; i + 1 < rest.length; i += 2) {
        const cand = unwrap(rest[i]);
        if (expr === cand || String(expr ?? '').toLowerCase() === String(cand ?? '').toLowerCase()) {
          return unwrap(rest[i + 1]);
        }
      }
      return rest.length % 2 === 1 ? unwrap(rest[rest.length - 1]) : '#N/A';
    },

    IFNA: (...rawArgs: unknown[]) => {
      const val = unwrap(rawArgs[0]);
      if (val === '#N/A') return unwrap(rawArgs[1]);
      return val;
    },

    TEXTJOIN: (...rawArgs: unknown[]) => {
      const delim = String(unwrap(rawArgs[0]) ?? '');
      const ignoreEmpty = Boolean(unwrap(rawArgs[1]));
      const items = rawArgs.slice(2).flatMap((a) => flatten(unwrap(a)));
      const filtered = ignoreEmpty
        ? items.filter((v) => v !== null && v !== undefined && String(v) !== '')
        : items;
      return filtered.map((v) => (v === null || v === undefined ? '' : String(v))).join(delim);
    },

    TEXTBEFORE: (...rawArgs: unknown[]) => {
      const text = String(unwrap(rawArgs[0]) ?? '');
      const delim = String(unwrap(rawArgs[1]) ?? '');
      const instance = rawArgs.length > 2 ? Number(unwrap(rawArgs[2]) ?? 1) : 1;
      if (!delim) return '';
      const parts = text.split(delim);
      if (parts.length <= 1) return '#N/A';
      if (instance > 0) return instance <= parts.length - 1 ? parts.slice(0, instance).join(delim) : '#N/A';
      const idx = parts.length + instance;
      return idx > 0 ? parts.slice(0, idx).join(delim) : '#N/A';
    },

    TEXTAFTER: (...rawArgs: unknown[]) => {
      const text = String(unwrap(rawArgs[0]) ?? '');
      const delim = String(unwrap(rawArgs[1]) ?? '');
      const instance = rawArgs.length > 2 ? Number(unwrap(rawArgs[2]) ?? 1) : 1;
      if (!delim) return text;
      const parts = text.split(delim);
      if (parts.length <= 1) return '#N/A';
      if (instance > 0) return instance <= parts.length - 1 ? parts.slice(instance).join(delim) : '#N/A';
      const idx = parts.length + instance;
      return idx >= 0 && idx < parts.length ? parts.slice(idx).join(delim) : '#N/A';
    },

    TEXTSPLIT: (...rawArgs: unknown[]) => {
      const text = String(unwrap(rawArgs[0]) ?? '');
      const colDelim = String(unwrap(rawArgs[1]) ?? ',');
      return text.split(colDelim).join(' | ');
    },

    MINIFS: (...rawArgs: unknown[]) => {
      const target = flatten(unwrap(rawArgs[0]));
      let best = Infinity;
      let found = false;
      for (let i = 0; i < target.length; i++) {
        let ok = true;
        for (let p = 1; p + 1 < rawArgs.length; p += 2) {
          const rArr = flatten(unwrap(rawArgs[p]));
          const crit = unwrap(rawArgs[p + 1]);
          if (!matchesCriteria(rArr[i], crit)) {
            ok = false;
            break;
          }
        }
        if (ok) {
          const n = toNum(target[i]);
          if (!Number.isNaN(n)) {
            found = true;
            if (n < best) best = n;
          }
        }
      }
      return found ? best : 0;
    },

    MAXIFS: (...rawArgs: unknown[]) => {
      const target = flatten(unwrap(rawArgs[0]));
      let best = -Infinity;
      let found = false;
      for (let i = 0; i < target.length; i++) {
        let ok = true;
        for (let p = 1; p + 1 < rawArgs.length; p += 2) {
          const rArr = flatten(unwrap(rawArgs[p]));
          const crit = unwrap(rawArgs[p + 1]);
          if (!matchesCriteria(rArr[i], crit)) {
            ok = false;
            break;
          }
        }
        if (ok) {
          const n = toNum(target[i]);
          if (!Number.isNaN(n)) {
            found = true;
            if (n > best) best = n;
          }
        }
      }
      return found ? best : 0;
    },

    SUMPRODUCT: (...rawArgs: unknown[]) => {
      const arrays = rawArgs.map((a) => flatten(unwrap(a)));
      if (arrays.length === 0) return 0;
      const len = arrays[0].length;
      let total = 0;
      for (let i = 0; i < len; i++) {
        let prod = 1;
        for (const arr of arrays) {
          const n = toNum(arr[i]);
          prod *= Number.isNaN(n) ? 0 : n;
        }
        total += prod;
      }
      return total;
    },

    UNIQUE: (...rawArgs: unknown[]) => {
      const flat = flatten(unwrap(rawArgs[0])).filter((v) => v !== null && v !== undefined && v !== '');
      const seen = new Set<string>();
      const out: unknown[] = [];
      for (const item of flat) {
        const key = String(item).toLowerCase();
        if (!seen.has(key)) {
          seen.add(key);
          out.push(item);
        }
      }
      return out.length === 1 ? out[0] : out.join(', ');
    },

    FILTER: (...rawArgs: unknown[]) => {
      const arr = flatten(unwrap(rawArgs[0]));
      const inc = flatten(unwrap(rawArgs[1]));
      const ifEmpty = rawArgs.length > 2 ? unwrap(rawArgs[2]) : '#CALC!';
      const matches = arr.filter((_, i) => Boolean(inc[i]));
      if (matches.length === 0) return ifEmpty;
      return matches.length === 1 ? matches[0] : matches.join(', ');
    },

    SORT: (...rawArgs: unknown[]) => {
      const arr = flatten(unwrap(rawArgs[0])).filter((v) => v !== null && v !== undefined && v !== '');
      const order = rawArgs.length > 2 ? Number(unwrap(rawArgs[2]) ?? 1) : 1;
      arr.sort((a, b) => {
        const na = toNum(a);
        const nb = toNum(b);
        const cmp = !Number.isNaN(na) && !Number.isNaN(nb) ? na - nb : String(a).localeCompare(String(b));
        return order < 0 ? -cmp : cmp;
      });
      return arr.length === 1 ? arr[0] : arr.join(', ');
    },

    SEQUENCE: (...rawArgs: unknown[]) => {
      const rows = Math.max(1, Number(unwrap(rawArgs[0]) ?? 1));
      const start = rawArgs.length > 2 ? Number(unwrap(rawArgs[2]) ?? 1) : 1;
      const step = rawArgs.length > 3 ? Number(unwrap(rawArgs[3]) ?? 1) : 1;
      return Array.from({ length: Math.min(rows, 50) }, (_, i) => start + i * step).join(', ');
    },

    TAKE: (...rawArgs: unknown[]) => {
      const mat = to2D(unwrap(rawArgs[0]));
      const n = Number(unwrap(rawArgs[1]) ?? 1);
      const sliced = n >= 0 ? mat.slice(0, n) : mat.slice(n);
      return sliced.flat().join(', ');
    },

    DROP: (...rawArgs: unknown[]) => {
      const mat = to2D(unwrap(rawArgs[0]));
      const n = Number(unwrap(rawArgs[1]) ?? 1);
      const sliced = n >= 0 ? mat.slice(n) : mat.slice(0, Math.max(0, mat.length + n));
      return sliced.flat().join(', ');
    },

    VSTACK: (...rawArgs: unknown[]) => {
      return rawArgs.flatMap((a) => flatten(unwrap(a))).filter((v) => v !== null && v !== undefined).join(', ');
    },

    HSTACK: (...rawArgs: unknown[]) => {
      return rawArgs.flatMap((a) => flatten(unwrap(a))).filter((v) => v !== null && v !== undefined).join(' | ');
    },

    CHOOSECOLS: (...rawArgs: unknown[]) => {
      const mat = to2D(unwrap(rawArgs[0]));
      const cols = rawArgs.slice(1).map((c) => Number(unwrap(c)));
      const out = mat.map((row) => cols.map((ci) => (ci > 0 ? row[ci - 1] : row[row.length + ci])));
      return out.length === 1 && out[0].length === 1 ? out[0][0] : out.flat().join(', ');
    },

    CHOOSEROWS: (...rawArgs: unknown[]) => {
      const mat = to2D(unwrap(rawArgs[0]));
      const rows = rawArgs.slice(1).map((r) => Number(unwrap(r)));
      const out = rows.map((ri) => (ri > 0 ? mat[ri - 1] : mat[mat.length + ri])).filter(Boolean);
      return out.length === 1 && out[0].length === 1 ? out[0][0] : out.flat().join(', ');
    },

    VALUE: (...rawArgs: unknown[]) => {
      const n = toNum(unwrap(rawArgs[0]));
      return Number.isNaN(n) ? '#VALUE!' : n;
    },

    EOMONTH: (...rawArgs: unknown[]) => {
      const serial = toNum(unwrap(rawArgs[0]));
      const months = Number(unwrap(rawArgs[1]) ?? 0);
      if (Number.isNaN(serial)) return '#VALUE!';
      const d = serialToDate(serial);
      const target = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0));
      return dateToSerial(target);
    },

    EDATE: (...rawArgs: unknown[]) => {
      const serial = toNum(unwrap(rawArgs[0]));
      const months = Number(unwrap(rawArgs[1]) ?? 0);
      if (Number.isNaN(serial)) return '#VALUE!';
      const d = serialToDate(serial);
      const target = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months, d.getUTCDate()));
      return dateToSerial(target);
    },

    NETWORKDAYS: (...rawArgs: unknown[]) => {
      const start = toNum(unwrap(rawArgs[0]));
      const end = toNum(unwrap(rawArgs[1]));
      if (Number.isNaN(start) || Number.isNaN(end)) return '#VALUE!';
      const s = Math.min(start, end);
      const e = Math.max(start, end);
      let count = 0;
      for (let d = s; d <= e; d++) {
        const day = serialToDate(d).getUTCDay();
        if (day !== 0 && day !== 6) count++;
      }
      return start <= end ? count : -count;
    },

    REGEXTEST: (...rawArgs: unknown[]) => {
      const text = String(unwrap(rawArgs[0]) ?? '');
      const pattern = String(unwrap(rawArgs[1]) ?? '');
      try {
        return new RegExp(pattern, 'i').test(text);
      } catch {
        return '#VALUE!';
      }
    },
  };
}

export interface FormulaSuggestion {
  name: string;
  syntax: string;
  desc: string;
}

export const EXCEL_FORMULA_CATALOG: FormulaSuggestion[] = [
  // Excel 2026 Modern Lookup & Dynamic Arrays
  { name: 'XLOOKUP', syntax: 'XLOOKUP(val, lookup, return, [not_found])', desc: 'ស្វែងរកទំនើប (Excel 2026)' },
  { name: 'XMATCH', syntax: 'XMATCH(val, range, [match_mode])', desc: 'រកទីតាំងទំនើប' },
  { name: 'FILTER', syntax: 'FILTER(range, condition, [if_empty])', desc: 'ច្រោះទិន្នន័យតាមលក្ខខណ្ឌ' },
  { name: 'UNIQUE', syntax: 'UNIQUE(range)', desc: 'ទាញតម្លៃមិនស្ទួន' },
  { name: 'SORT', syntax: 'SORT(range, [col], [order])', desc: 'តម្រៀបទិន្នន័យស្វ័យប្រវត្តិ' },
  { name: 'TEXTJOIN', syntax: 'TEXTJOIN(delim, ignore_empty, range)', desc: 'ភ្ជាប់អត្ថបទច្រើនក្រឡា' },
  { name: 'TEXTBEFORE', syntax: 'TEXTBEFORE(text, delim)', desc: 'ទាញអក្សរមុនសញ្ញាខណ្ឌ' },
  { name: 'TEXTAFTER', syntax: 'TEXTAFTER(text, delim)', desc: 'ទាញអក្សរក្រោយសញ្ញាខណ្ឌ' },
  { name: 'SWITCH', syntax: 'SWITCH(expr, val1, res1, [default])', desc: 'ជ្រើសរើសលទ្ធផលតាមករណី' },
  { name: 'IFS', syntax: 'IFS(cond1, val1, cond2, val2)', desc: 'លក្ខខណ្ឌច្រើនជាន់' },
  { name: 'IFNA', syntax: 'IFNA(value, fallback)', desc: 'ជំនួសតម្លៃបើ #N/A' },
  { name: 'MINIFS', syntax: 'MINIFS(min_range, crit_range, crit)', desc: 'តម្លៃទាបបំផុតតាមលក្ខខណ្ឌ' },
  { name: 'MAXIFS', syntax: 'MAXIFS(max_range, crit_range, crit)', desc: 'តម្លៃខ្ពស់បំផុតតាមលក្ខខណ្ឌ' },
  { name: 'SUMPRODUCT', syntax: 'SUMPRODUCT(range1, range2)', desc: 'ផលបូកនៃផលគុណ' },
  { name: 'SEQUENCE', syntax: 'SEQUENCE(rows, [cols], [start], [step])', desc: 'បង្កើតលេខរៀងស្វ័យប្រវត្តិ' },
  // Core Math, Stats & Logic
  { name: 'SUM', syntax: 'SUM(A1:A10)', desc: 'បូកសរុបតម្លៃទាំងអស់' },
  { name: 'SUMIF', syntax: 'SUMIF(range, criteria, sum_range)', desc: 'បូកសរុបតាមលក្ខខណ្ឌ' },
  { name: 'SUMIFS', syntax: 'SUMIFS(sum_range, range1, crit1, ...)', desc: 'បូកសរុបតាមលក្ខខណ្ឌច្រើន' },
  { name: 'AVERAGE', syntax: 'AVERAGE(A1:A10)', desc: 'គណនាមធ្យមភាគ' },
  { name: 'AVERAGEIF', syntax: 'AVERAGEIF(range, criteria, avg_range)', desc: 'មធ្យមភាគតាមលក្ខខណ្ឌ' },
  { name: 'COUNT', syntax: 'COUNT(A1:A10)', desc: 'រាប់ចំនួនក្រឡាជាលេខ' },
  { name: 'COUNTA', syntax: 'COUNTA(A1:A10)', desc: 'រាប់ក្រឡាដែលមិនទទេ' },
  { name: 'COUNTIF', syntax: 'COUNTIF(range, criteria)', desc: 'រាប់តាមលក្ខខណ្ឌ' },
  { name: 'COUNTIFS', syntax: 'COUNTIFS(range1, crit1, ...)', desc: 'រាប់តាមលក្ខខណ្ឌច្រើន' },
  { name: 'IF', syntax: 'IF(condition, true_val, false_val)', desc: 'លក្ខខណ្ឌ បើពិត/មិនពិត' },
  { name: 'IFERROR', syntax: 'IFERROR(value, fallback)', desc: 'ជំនួសតម្លៃបើមាន Error' },
  { name: 'AND', syntax: 'AND(cond1, cond2)', desc: 'ពិតទាំងអស់' },
  { name: 'OR', syntax: 'OR(cond1, cond2)', desc: 'ពិតយ៉ាងតិចមួយ' },
  { name: 'VLOOKUP', syntax: 'VLOOKUP(key, table, col, FALSE)', desc: 'ស្វែងរកតាមជួរឈរ' },
  { name: 'HLOOKUP', syntax: 'HLOOKUP(key, table, row, FALSE)', desc: 'ស្វែងរកតាមជួរដេក' },
  { name: 'INDEX', syntax: 'INDEX(range, row, col)', desc: 'ទាញតម្លៃតាមទីតាំង' },
  { name: 'MATCH', syntax: 'MATCH(value, range, 0)', desc: 'រកលេខរៀងទីតាំងតម្លៃ' },
  { name: 'MAX', syntax: 'MAX(A1:A10)', desc: 'រកតម្លៃខ្ពស់បំផុត' },
  { name: 'MIN', syntax: 'MIN(A1:A10)', desc: 'រកតម្លៃទាបបំផុត' },
  { name: 'ROUND', syntax: 'ROUND(number, decimals)', desc: 'បង្គត់លេខ' },
  { name: 'ROUNDUP', syntax: 'ROUNDUP(number, decimals)', desc: 'បង្គត់ឡើង' },
  { name: 'ROUNDDOWN', syntax: 'ROUNDDOWN(number, decimals)', desc: 'បង្គត់ចុះ' },
  { name: 'ABS', syntax: 'ABS(number)', desc: 'តម្លៃដាច់ខាត' },
  { name: 'CONCAT', syntax: 'CONCAT(A1, " ", B1)', desc: 'ភ្ជាប់អត្ថបទ' },
  { name: 'LEFT', syntax: 'LEFT(text, num)', desc: 'កាត់អក្សរពីខាងឆ្វេង' },
  { name: 'RIGHT', syntax: 'RIGHT(text, num)', desc: 'កាត់អក្សរពីខាងស្តាំ' },
  { name: 'MID', syntax: 'MID(text, start, num)', desc: 'កាត់អក្សរពីកណ្តាល' },
  { name: 'LEN', syntax: 'LEN(text)', desc: 'រាប់ប្រវែងតួអក្សរ' },
  { name: 'UPPER', syntax: 'UPPER(text)', desc: 'បម្លែងជាអក្សរធំ' },
  { name: 'LOWER', syntax: 'LOWER(text)', desc: 'បម្លែងជាអក្សរតូច' },
  { name: 'TRIM', syntax: 'TRIM(text)', desc: 'លុបដកឃ្លាលើស' },
  { name: 'VALUE', syntax: 'VALUE(text)', desc: 'បម្លែងអត្ថបទជាលេខ' },
  { name: 'TODAY', syntax: 'TODAY()', desc: 'កាលបរិច្ឆេទថ្ងៃនេះ' },
  { name: 'YEAR', syntax: 'YEAR(date)', desc: 'ទាញយកឆ្នាំ' },
  { name: 'MONTH', syntax: 'MONTH(date)', desc: 'ទាញយកខែ' },
  { name: 'DAY', syntax: 'DAY(date)', desc: 'ទាញយកថ្ងៃ' },
  { name: 'EOMONTH', syntax: 'EOMONTH(date, months)', desc: 'ថ្ងៃចុងខែ' },
  { name: 'EDATE', syntax: 'EDATE(date, months)', desc: 'បន្ថែម/ដកខែ' },
  { name: 'NETWORKDAYS', syntax: 'NETWORKDAYS(start, end)', desc: 'រាប់ថ្ងៃធ្វើការ' },
  { name: 'PMT', syntax: 'PMT(rate, nper, pv)', desc: 'គណនាប្រាក់បង់រំលស់' },
];
