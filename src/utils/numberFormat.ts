/**
 * Lightweight Excel number formatter supporting currencies, percentages,
 * thousands separators, fixed decimals, and Excel serial dates.
 */

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);

export function isDateFormat(fmt?: string): boolean {
  if (!fmt) return false;
  const cleaned = fmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').toLowerCase();
  return /[ymdhs]/.test(cleaned) && !cleaned.includes('0.0') && !cleaned.includes('#,##');
}

export function excelSerialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH_MS + serial * 86400000);
}

export function formatExcelDate(date: Date, fmt: string): string {
  const dd = String(date.getUTCDate()).padStart(2, '0');
  const d = String(date.getUTCDate());
  const mm = String(date.getUTCMonth() + 1).padStart(2, '0');
  const m = String(date.getUTCMonth() + 1);
  const yyyy = String(date.getUTCFullYear());
  const yy = yyyy.slice(-2);
  const HH = String(date.getUTCHours()).padStart(2, '0');
  const MM = String(date.getUTCMinutes()).padStart(2, '0');

  const monthsShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  let out = fmt.replace(/"([^"]*)"/g, '$1').replace(/\[[^\]]*\]/g, '');
  if (/yyyy/i.test(out)) out = out.replace(/yyyy/gi, yyyy);
  else if (/yy/i.test(out)) out = out.replace(/yy/gi, yy);
  if (/mmm/i.test(out)) out = out.replace(/mmm/gi, monthsShort[date.getUTCMonth()]);
  else if (/mm/i.test(out)) out = out.replace(/mm/i, mm);
  else if (/\bm\b/i.test(out)) out = out.replace(/\bm\b/i, m);
  if (/dd/i.test(out)) out = out.replace(/dd/gi, dd);
  else if (/\bd\b/i.test(out)) out = out.replace(/\bd\b/i, d);
  if (/hh/i.test(out)) out = out.replace(/hh/gi, HH);
  if (/:mm/i.test(out)) out = out.replace(/:mm/i, ':' + MM);
  return out.trim() || `${yyyy}-${mm}-${dd}`;
}

export function formatCellDisplay(value: unknown, numFmt?: string): string {
  if (value === null || value === undefined || value === '') return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'object' && value !== null && 'value' in value && 'type' in value) {
    // HyperFormula DetailedCellError
    return String((value as { value: unknown }).value ?? '#ERROR!');
  }
  if (typeof value !== 'number') return String(value);
  if (!Number.isFinite(value)) return '#NUM!';

  if (!numFmt || numFmt === 'General' || numFmt === '@') {
    const rounded = Math.abs(value) < 1e-10 ? 0 : Math.round(value * 1e10) / 1e10;
    return String(rounded);
  }

  // Handle date formats
  if (isDateFormat(numFmt) && value > 1 && value < 2958465) {
    return formatExcelDate(excelSerialToDate(value), numFmt);
  }

  // Split positive;negative;zero formats
  const sections = numFmt.split(';');
  const activeFmt = value < 0 && sections[1] ? sections[1] : value === 0 && sections[2] ? sections[2] : sections[0];
  const isNeg = value < 0;
  const absVal = Math.abs(value);

  // Percentage
  if (activeFmt.includes('%')) {
    const decMatch = activeFmt.match(/\.([0#]+)/);
    const decimals = decMatch ? decMatch[1].length : 0;
    const pct = (absVal * 100).toLocaleString('en-US', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    });
    return `${isNeg ? '-' : ''}${pct}%`;
  }

  // Strip quoted literal prefixes/suffixes cleanly
  let prefix = '';
  let suffix = '';
  const cleanFmt = activeFmt.replace(/\[[^\]]*\]/g, '').replace(/_/g, '').replace(/\*/g, '');
  if (cleanFmt.includes('$') && cleanFmt.indexOf('$') < Math.max(0, cleanFmt.search(/[0#]/))) {
    prefix = '$';
  } else if (cleanFmt.includes('៛') && cleanFmt.indexOf('៛') < Math.max(0, cleanFmt.search(/[0#]/))) {
    prefix = '៛';
  }
  if (cleanFmt.includes('៛') && cleanFmt.indexOf('៛') > cleanFmt.search(/[0#]/)) {
    suffix = ' ៛';
  } else if (cleanFmt.includes('KHR')) {
    suffix = ' KHR';
  } else if (cleanFmt.includes('USD')) {
    suffix = ' USD';
  }

  const useGrouping = cleanFmt.includes(',');
  const decMatch = cleanFmt.match(/\.([0#]+)/);
  const decimals = decMatch ? decMatch[1].length : 0;
  const minDecimals = decMatch ? (decMatch[1].match(/0/g)?.length ?? 0) : 0;

  const formattedNum = absVal.toLocaleString('en-US', {
    useGrouping,
    minimumFractionDigits: minDecimals,
    maximumFractionDigits: decimals,
  });

  const parensNeg = isNeg && sections[1]?.includes('(') && sections[1]?.includes(')');
  if (parensNeg) return `(${prefix}${formattedNum}${suffix})`;
  return `${isNeg ? '-' : ''}${prefix}${formattedNum}${suffix}`;
}

export function colIndexToLetter(idx: number): string {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function letterToColIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function formatFileSize(bytes?: number): string {
  if (!bytes || bytes <= 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function formatRelativeDate(ts: number): string {
  const diff = Date.now() - ts;
  const mins = Math.floor(diff / 60000);
  if (mins < 1) return 'អម្បាញ់មិញ';
  if (mins < 60) return `${mins} នាទីមុន`;
  const hours = Math.floor(mins / 60);
  if (hours < 24) return `${hours} ម៉ោងមុន`;
  const days = Math.floor(hours / 24);
  if (days === 1) return 'ម្សិលមិញ';
  if (days < 7) return `${days} ថ្ងៃមុន`;
  const d = new Date(ts);
  return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
}
