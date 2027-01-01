import JSZip from 'jszip';
import type {
  CellStyle,
  ConditionalFormatRule,
  DataValidationRule,
  MacroInfo,
} from '../types/office';

const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  14: 'yyyy-mm-dd',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy-mm-dd h:mm',
  37: '#,##0;(#,##0)',
  38: '#,##0;[Red](#,##0)',
  41: '#,##0',
  42: '$#,##0',
  43: '#,##0.00',
  44: '$#,##0.00',
};

const INDEXED_COLORS: Record<number, string> = {
  0: '#000000', 1: '#FFFFFF', 2: '#FF0000', 3: '#00FF00', 4: '#0000FF',
  5: '#FFFF00', 6: '#FF00FF', 7: '#00FFFF', 8: '#000000', 9: '#FFFFFF',
  10: '#FF0000', 11: '#00FF00', 12: '#0000FF', 13: '#FFFF00', 14: '#FF00FF',
  15: '#00FFFF', 16: '#800000', 17: '#008000', 18: '#000080', 19: '#808000',
  20: '#800080', 21: '#008080', 22: '#C0C0C0', 23: '#808080', 24: '#9999FF',
  25: '#993366', 26: '#FFFFCC', 27: '#CCFFFF', 28: '#660066', 29: '#FF8080',
  30: '#0066CC', 31: '#CCCCFF', 40: '#00CCFF', 41: '#CCFFFF', 42: '#CCFFCC',
  43: '#FFFF99', 44: '#99CCFF', 45: '#FF99CC', 46: '#CC99FF', 47: '#FFCC99',
  48: '#3366FF', 49: '#33CCCC', 50: '#99CC00', 51: '#FFCC00', 52: '#FF9900',
  53: '#FF6600', 54: '#666699', 55: '#969696', 56: '#003366', 57: '#339966',
  64: '#000000', 65: '#FFFFFF',
};

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

function getByLocal(parent: Element | Document, name: string): Element[] {
  const out: Element[] = [];
  const list = parent.getElementsByTagName('*');
  for (let i = 0; i < list.length; i++) {
    if (list[i].localName === name) out.push(list[i]);
  }
  return out;
}

function firstByLocal(parent: Element | Document, name: string): Element | null {
  const list = parent.getElementsByTagName('*');
  for (let i = 0; i < list.length; i++) {
    if (list[i].localName === name) return list[i];
  }
  return null;
}

function directChild(parent: Element, name: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === name) return parent.children[i];
  }
  return null;
}

function applyTint(hex: string, tint: number): string {
  const clean = hex.replace('#', '');
  if (clean.length !== 6 || !tint) return hex;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const adjust = (c: number) =>
    tint > 0 ? Math.round(c + (255 - c) * tint) : Math.round(c * (1 + tint));
  const toHex = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0');
  return `#${toHex(adjust(r))}${toHex(adjust(g))}${toHex(adjust(b))}`;
}

function resolveColorNode(node: Element | null, themeColors: string[]): string | undefined {
  if (!node) return undefined;
  const rgb = node.getAttribute('rgb');
  if (rgb) {
    const clean = rgb.replace('#', '');
    if (clean.length === 8) return `#${clean.slice(2)}`;
    if (clean.length === 6) return `#${clean}`;
  }
  const theme = node.getAttribute('theme');
  if (theme !== null && theme !== '') {
    const idx = Number(theme);
    // Excel swaps 0<->1 and 2<->3 in theme palette mapping inside SpreadsheetML
    const mappedIdx = idx === 0 ? 1 : idx === 1 ? 0 : idx === 2 ? 3 : idx === 3 ? 2 : idx;
    const base = themeColors[mappedIdx] || themeColors[idx];
    if (base) {
      const tint = Number(node.getAttribute('tint') || '0');
      return tint ? applyTint(base, tint) : base;
    }
  }
  const indexed = node.getAttribute('indexed');
  if (indexed !== null && indexed !== '') {
    return INDEXED_COLORS[Number(indexed)];
  }
  return undefined;
}

function parseCellRefToZeroBased(ref: string): { r: number; c: number } | null {
  const m = ref.match(/^\$?([A-Z]+)\$?(\d+)$/i);
  if (!m) return null;
  let c = 0;
  const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i++) c = c * 26 + (letters.charCodeAt(i) - 64);
  return { r: Number(m[2]) - 1, c: c - 1 };
}

function extractVbaSummary(bytes: Uint8Array): MacroInfo {
  // Scan ASCII strings inside OLE2 vbaProject.bin safely (no execution!) to list module/procedure names
  let ascii = '';
  const limit = Math.min(bytes.length, 512 * 1024);
  for (let i = 0; i < limit; i++) {
    const ch = bytes[i];
    ascii += ch >= 32 && ch <= 126 ? String.fromCharCode(ch) : '\n';
  }

  const modules = new Set<string>();
  const procedures = new Set<string>();

  const modRe = /Attribute\s+VB_Name\s*=\s*"([^"]+)"/g;
  let m: RegExpExecArray | null;
  while ((m = modRe.exec(ascii)) !== null) {
    if (m[1]) modules.add(m[1].trim());
  }

  const procRe = /(?:^|\n|\s)(?:Public\s+|Private\s+)?(?:Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]{2,48})\s*\(/g;
  while ((m = procRe.exec(ascii)) !== null) {
    const name = m[1];
    if (name && !/^(End|Exit|Call)$/.test(name)) procedures.add(name);
  }

  // Encode base64 safely in chunks for lossless .xlsm export
  let binStr = '';
  const chunk = 8192;
  for (let i = 0; i < bytes.length; i += chunk) {
    binStr += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  const vbaBase64 = btoa(binStr);

  return {
    hasMacros: true,
    vbaSizeBytes: bytes.byteLength,
    modules: Array.from(modules).slice(0, 40),
    procedures: Array.from(procedures).slice(0, 60),
    vbaBase64,
  };
}

export interface SheetXmlEnrichment {
  styles: Record<string, CellStyle>;
  dataValidations: DataValidationRule[];
  conditionalFormats: ConditionalFormatRule[];
  autoFilterRef?: string;
  freezeRow: number;
  freezeCol: number;
  hiddenRows: number[];
  hiddenCols: number[];
  tabColor?: string;
  showGridlines: boolean;
}

export interface ArchiveEnrichment {
  sheetsByName: Record<string, SheetXmlEnrichment>;
  macros?: MacroInfo;
}

/**
 * Inspects an .xlsx or .xlsm ZIP archive directly to recover rich styles (theme colors + tint,
 * borders, fonts, fills, alignments), Data Validation dropdowns, Conditional Formatting rules,
 * AutoFilter, Freeze Panes, Hidden rows/cols, and VBA Macro metadata (xl/vbaProject.bin).
 */
export async function enrichWorkbookFromArchive(
  buffer: ArrayBuffer,
  sheetNames: string[]
): Promise<ArchiveEnrichment> {
  const result: ArchiveEnrichment = { sheetsByName: {} };
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    return result;
  }

  // 1. Check VBA Macros (xl/vbaProject.bin)
  const vbaFile = zip.file('xl/vbaProject.bin');
  if (vbaFile) {
    const vbaBytes = await vbaFile.async('uint8array');
    result.macros = extractVbaSummary(vbaBytes);
  }

  if (typeof DOMParser === 'undefined') {
    return result;
  }

  // 2. Theme colors
  const themeColors: string[] = [
    '#FFFFFF', '#000000', '#EEECE1', '#1F497D', '#4F81BD', '#C0504D',
    '#9BBB59', '#8064A2', '#4BACC6', '#F79646', '#0000FF', '#800080',
  ];
  const themeFile = zip.file('xl/theme/theme1.xml');
  if (themeFile) {
    const tDoc = parseXml(await themeFile.async('text'));
    const scheme = firstByLocal(tDoc, 'clrScheme');
    if (scheme) {
      const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
      order.forEach((tag, idx) => {
        const node = directChild(scheme, tag);
        if (!node) return;
        const srgb = firstByLocal(node, 'srgbClr');
        const sys = firstByLocal(node, 'sysClr');
        const hex = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
        if (hex && hex.length === 6) themeColors[idx] = `#${hex}`;
      });
    }
  }

  // 3. Parse xl/styles.xml
  const numFmts: Record<number, string> = { ...BUILTIN_NUM_FMTS };
  const fonts: { bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; size?: number; color?: string; name?: string }[] = [];
  const fills: (string | undefined)[] = [];
  const borders: { top?: string; bottom?: string; left?: string; right?: string; any?: boolean }[] = [];
  const dxfs: Partial<CellStyle>[] = [];
  const cellXfs: CellStyle[] = [];

  const stylesFile = zip.file('xl/styles.xml');
  if (stylesFile) {
    const sDoc = parseXml(await stylesFile.async('text'));

    getByLocal(sDoc, 'numFmt').forEach((n) => {
      const id = Number(n.getAttribute('numFmtId'));
      const code = n.getAttribute('formatCode');
      if (!Number.isNaN(id) && code) numFmts[id] = code;
    });

    const fontsNode = firstByLocal(sDoc, 'fonts');
    if (fontsNode) {
      getByLocal(fontsNode, 'font').forEach((f) => {
        const sz = firstByLocal(f, 'sz');
        const clr = firstByLocal(f, 'color');
        const name = firstByLocal(f, 'name');
        const b = directChild(f, 'b');
        const it = directChild(f, 'i');
        const u = directChild(f, 'u');
        const s = directChild(f, 'strike');
        fonts.push({
          bold: b !== null && b.getAttribute('val') !== '0' && b.getAttribute('val') !== 'false',
          italic: it !== null && it.getAttribute('val') !== '0' && it.getAttribute('val') !== 'false',
          underline: u !== null && u.getAttribute('val') !== 'none',
          strike: s !== null && s.getAttribute('val') !== '0' && s.getAttribute('val') !== 'false',
          size: sz ? Number(sz.getAttribute('val')) : undefined,
          color: resolveColorNode(clr, themeColors),
          name: name?.getAttribute('val') || undefined,
        });
      });
    }

    const fillsNode = firstByLocal(sDoc, 'fills');
    if (fillsNode) {
      getByLocal(fillsNode, 'fill').forEach((fill) => {
        const pat = firstByLocal(fill, 'patternFill');
        const pt = pat?.getAttribute('patternType');
        if (!pat || !pt || pt === 'none') {
          fills.push(undefined);
          return;
        }
        const fg = directChild(pat, 'fgColor');
        fills.push(resolveColorNode(fg, themeColors));
      });
    }

    const bordersNode = firstByLocal(sDoc, 'borders');
    if (bordersNode) {
      getByLocal(bordersNode, 'border').forEach((b) => {
        const parseEdge = (tag: string): string | undefined => {
          const edge = directChild(b, tag);
          if (!edge) return undefined;
          const st = edge.getAttribute('style');
          if (!st || st === 'none') return undefined;
          const col = resolveColorNode(directChild(edge, 'color'), themeColors) || '#94A3B8';
          const width = st === 'medium' || st === 'thick' ? '2px' : '1px';
          const kind = st === 'dashed' ? 'dashed' : st === 'dotted' ? 'dotted' : 'solid';
          return `${width} ${kind} ${col}`;
        };
        const top = parseEdge('top');
        const bottom = parseEdge('bottom');
        const left = parseEdge('left');
        const right = parseEdge('right');
        borders.push({ top, bottom, left, right, any: Boolean(top || bottom || left || right) });
      });
    }

    // DXFs (differential styles used by Conditional Formatting)
    const dxfsNode = firstByLocal(sDoc, 'dxfs');
    if (dxfsNode) {
      getByLocal(dxfsNode, 'dxf').forEach((dxf) => {
        const st: Partial<CellStyle> = {};
        const f = firstByLocal(dxf, 'font');
        if (f) {
          if (directChild(f, 'b')) st.bold = true;
          const fc = resolveColorNode(firstByLocal(f, 'color'), themeColors);
          if (fc) st.color = fc;
        }
        const fill = firstByLocal(dxf, 'fill');
        if (fill) {
          const bg =
            resolveColorNode(firstByLocal(fill, 'bgColor'), themeColors) ||
            resolveColorNode(firstByLocal(fill, 'fgColor'), themeColors);
          if (bg) st.bg = bg;
        }
        dxfs.push(st);
      });
    }

    const xfsNode = firstByLocal(sDoc, 'cellXfs');
    if (xfsNode) {
      getByLocal(xfsNode, 'xf').forEach((xf) => {
        const st: CellStyle = {};
        const numFmtId = Number(xf.getAttribute('numFmtId') || '0');
        const fmt = numFmts[numFmtId];
        if (fmt && fmt !== 'General') st.numFmt = fmt;

        const font = fonts[Number(xf.getAttribute('fontId') || '0')];
        if (font) {
          if (font.bold) st.bold = true;
          if (font.italic) st.italic = true;
          if (font.underline) st.underline = true;
          if (font.strike) st.strike = true;
          if (font.size) st.fontSize = Math.min(28, Math.max(10, Math.round(font.size * 1.15)));
          if (font.color && font.color.toUpperCase() !== '#000000') st.color = font.color;
          if (font.name && /khmer|battambang|hanuman|moul|kantumruy|siemreap/i.test(font.name)) {
            st.fontFamily = font.name;
          }
        }

        const bg = fills[Number(xf.getAttribute('fillId') || '0')];
        if (bg && bg.toUpperCase() !== '#FFFFFF') st.bg = bg;

        const bdr = borders[Number(xf.getAttribute('borderId') || '0')];
        if (bdr?.any) {
          st.border = true;
          if (bdr.top) st.borderTop = bdr.top;
          if (bdr.bottom) st.borderBottom = bdr.bottom;
          if (bdr.left) st.borderLeft = bdr.left;
          if (bdr.right) st.borderRight = bdr.right;
        }

        const alignNode = directChild(xf, 'alignment');
        if (alignNode) {
          const h = alignNode.getAttribute('horizontal');
          if (h === 'left' || h === 'center' || h === 'right') st.align = h;
          const v = alignNode.getAttribute('vertical');
          if (v === 'top' || v === 'bottom') st.vAlign = v;
          else if (v === 'center') st.vAlign = 'middle';
          if (alignNode.getAttribute('wrapText') === '1') st.wrap = true;
        }

        cellXfs.push(st);
      });
    }
  }

  // 4. Map sheet names to their exact worksheet XML file paths via workbook.xml + rels
  const sheetPathByName: Record<string, string> = {};
  const wbXmlFile = zip.file('xl/workbook.xml');
  const wbRelsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (wbXmlFile && wbRelsFile) {
    const relDoc = parseXml(await wbRelsFile.async('text'));
    const relMap: Record<string, string> = {};
    getByLocal(relDoc, 'Relationship').forEach((r) => {
      const id = r.getAttribute('Id');
      const target = r.getAttribute('Target');
      if (id && target) {
        relMap[id] = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
      }
    });
    const wbDoc = parseXml(await wbXmlFile.async('text'));
    getByLocal(wbDoc, 'sheet').forEach((s) => {
      const name = s.getAttribute('name');
      const rId =
        s.getAttribute('r:id') ||
        s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      if (name && rId && relMap[rId]) sheetPathByName[name] = relMap[rId];
    });
  }

  // 5. Enrich each worksheet XML
  for (let i = 0; i < sheetNames.length; i++) {
    const sName = sheetNames[i];
    const xmlPath = sheetPathByName[sName] || `xl/worksheets/sheet${i + 1}.xml`;
    const file = zip.file(xmlPath);
    if (!file) continue;

    const doc = parseXml(await file.async('text'));
    const styles: Record<string, CellStyle> = {};
    const hiddenRows: number[] = [];
    const hiddenCols: number[] = [];
    let freezeRow = 0;
    let freezeCol = 0;
    let showGridlines = true;
    let tabColor: string | undefined;

    // Sheet properties / tabColor
    const tcNode = firstByLocal(doc, 'tabColor');
    if (tcNode) tabColor = resolveColorNode(tcNode, themeColors);

    // SheetView: gridlines & freeze panes
    const sheetView = firstByLocal(doc, 'sheetView');
    if (sheetView) {
      if (sheetView.getAttribute('showGridLines') === '0') showGridlines = false;
      const pane = firstByLocal(sheetView, 'pane');
      if (pane && (pane.getAttribute('state') === 'frozen' || pane.getAttribute('state') === 'frozenSplit')) {
        freezeRow = Math.min(20, Math.round(Number(pane.getAttribute('ySplit') || '0')));
        freezeCol = Math.min(10, Math.round(Number(pane.getAttribute('xSplit') || '0')));
      }
    }

    // Hidden columns
    getByLocal(doc, 'col').forEach((colEl) => {
      if (colEl.getAttribute('hidden') === '1') {
        const min = Number(colEl.getAttribute('min') || '1') - 1;
        const max = Number(colEl.getAttribute('max') || String(min + 1)) - 1;
        for (let c = min; c <= Math.min(max, 60); c++) hiddenCols.push(c);
      }
    });

    // Cell style indices & hidden rows
    getByLocal(doc, 'row').forEach((rowEl) => {
      const rIdx = Number(rowEl.getAttribute('r') || '0') - 1;
      if (rIdx >= 0 && rowEl.getAttribute('hidden') === '1') hiddenRows.push(rIdx);
      const cells = rowEl.children;
      for (let ci = 0; ci < cells.length; ci++) {
        const cEl = cells[ci];
        if (cEl.localName !== 'c') continue;
        const ref = cEl.getAttribute('r');
        const sAttr = cEl.getAttribute('s');
        if (!ref || sAttr === null) continue;
        const st = cellXfs[Number(sAttr)];
        if (!st || Object.keys(st).length === 0) continue;
        const pos = parseCellRefToZeroBased(ref);
        if (pos) styles[`${pos.r},${pos.c}`] = st;
      }
    });

    // AutoFilter
    const autoFilterEl = firstByLocal(doc, 'autoFilter');
    const autoFilterRef = autoFilterEl?.getAttribute('ref') || undefined;

    // Data Validations (dropdown lists & constraints)
    const dataValidations: DataValidationRule[] = [];
    getByLocal(doc, 'dataValidation').forEach((dv) => {
      const sqref = dv.getAttribute('sqref');
      const type = dv.getAttribute('type') as DataValidationRule['type'];
      if (!sqref || !type) return;
      const f1 = firstByLocal(dv, 'formula1')?.textContent || undefined;
      const f2 = firstByLocal(dv, 'formula2')?.textContent || undefined;
      dataValidations.push({
        sqref,
        type,
        formula1: f1,
        formula2: f2,
        operator: dv.getAttribute('operator') || undefined,
        allowBlank: dv.getAttribute('allowBlank') !== '0',
        promptTitle: dv.getAttribute('promptTitle') || undefined,
        prompt: dv.getAttribute('prompt') || undefined,
        errorMessage: dv.getAttribute('error') || undefined,
      });
    });

    // Conditional Formatting rules
    const conditionalFormats: ConditionalFormatRule[] = [];
    getByLocal(doc, 'conditionalFormatting').forEach((cf, cfIdx) => {
      const sqref = cf.getAttribute('sqref');
      if (!sqref) return;
      getByLocal(cf, 'cfRule').forEach((rule, rIdx) => {
        const rType = rule.getAttribute('type');
        const dxfId = rule.getAttribute('dxfId');
        const dxf = dxfId !== null ? dxfs[Number(dxfId)] : undefined;
        const formulas = getByLocal(rule, 'formula').map((f) => f.textContent || '');

        if (rType === 'dataBar') {
          const barCol = resolveColorNode(firstByLocal(rule, 'color'), themeColors) || '#107C41';
          conditionalFormats.push({
            id: `cf-${cfIdx}-${rIdx}`,
            sqref,
            type: 'dataBar',
            barColor: barCol,
          });
        } else if (rType === 'colorScale') {
          conditionalFormats.push({
            id: `cf-${cfIdx}-${rIdx}`,
            sqref,
            type: 'colorScale',
            barColor: '#107C41',
          });
        } else if (rType === 'containsText') {
          const txt = rule.getAttribute('text') || formulas[0] || '';
          conditionalFormats.push({
            id: `cf-${cfIdx}-${rIdx}`,
            sqref,
            type: 'containsText',
            value1: txt,
            bg: dxf?.bg || '#FEF3C7',
            color: dxf?.color || '#92400E',
            bold: dxf?.bold,
          });
        } else if (rType === 'cellIs') {
          const op = (rule.getAttribute('operator') || 'equal') as ConditionalFormatRule['operator'];
          conditionalFormats.push({
            id: `cf-${cfIdx}-${rIdx}`,
            sqref,
            type: 'cellIs',
            operator: op,
            value1: formulas[0],
            value2: formulas[1],
            bg: dxf?.bg || '#E8F5E9',
            color: dxf?.color || '#0B5A2F',
            bold: dxf?.bold,
          });
        }
      });
    });

    result.sheetsByName[sName] = {
      styles,
      dataValidations,
      conditionalFormats,
      autoFilterRef,
      freezeRow,
      freezeCol,
      hiddenRows,
      hiddenCols,
      tabColor,
      showGridlines,
    };
  }

  return result;
}

/**
 * Injects the original xl/vbaProject.bin back into an exported .xlsm ZIP buffer
 * so Excel macros remain 100% preserved on round-trip download.
 */
export async function injectVbaProjectIntoXlsm(
  xlsmBuffer: ArrayBuffer,
  vbaBase64: string
): Promise<Blob> {
  const zip = await JSZip.loadAsync(xlsmBuffer);
  const binStr = atob(vbaBase64);
  const bytes = new Uint8Array(binStr.length);
  for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
  zip.file('xl/vbaProject.bin', bytes);

  // Ensure Content_Types declares vbaProject.bin
  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    let ct = await ctFile.async('text');
    if (!ct.includes('vbaProject.bin')) {
      ct = ct.replace(
        '</Types>',
        '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
      );
      zip.file('[Content_Types].xml', ct);
    }
  }

  // Ensure workbook.xml.rels links vbaProject.bin
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    let rels = await relsFile.async('text');
    if (!rels.includes('vbaProject.bin')) {
      rels = rels.replace(
        '</Relationships>',
        '<Relationship Id="rIdVbaProject" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'
      );
      zip.file('xl/_rels/workbook.xml.rels', rels);
    }
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  });
}
