export type AppView = 'home' | 'word' | 'excel' | 'ppt' | 'pdf' | 'image';

export type DocKind = 'word' | 'excel' | 'ppt' | 'pdf' | 'image';

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  bg?: string;
  fontFamily?: string;
  align?: 'left' | 'center' | 'right';
  vAlign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  fontSize?: number;
  numFmt?: string;
  border?: boolean;
  borderTop?: string;
  borderBottom?: string;
  borderLeft?: string;
  borderRight?: string;
  textRotation?: number;
}

export interface CellMerge {
  s: { r: number; c: number };
  e: { r: number; c: number };
}

export interface CellComment {
  author?: string;
  text: string;
}

export interface DataValidationRule {
  sqref: string;
  type: 'list' | 'whole' | 'decimal' | 'textLength' | 'date' | 'custom';
  formula1?: string;
  formula2?: string;
  operator?: string;
  allowBlank?: boolean;
  promptTitle?: string;
  prompt?: string;
  errorMessage?: string;
}

export interface ConditionalFormatRule {
  id: string;
  sqref: string;
  type: 'cellIs' | 'containsText' | 'dataBar' | 'colorScale';
  operator?:
    | 'greaterThan'
    | 'lessThan'
    | 'greaterThanOrEqual'
    | 'lessThanOrEqual'
    | 'equal'
    | 'notEqual'
    | 'between';
  value1?: string;
  value2?: string;
  bg?: string;
  color?: string;
  barColor?: string;
  bold?: boolean;
}

export interface DefinedName {
  name: string;
  ref: string;
}

export interface MacroInfo {
  hasMacros: boolean;
  vbaSizeBytes: number;
  modules: string[];
  procedures: string[];
  /** Raw base64 of xl/vbaProject.bin for lossless .xlsm re-export */
  vbaBase64?: string;
}

export interface SheetData {
  name: string;
  /** 2D array of raw cell values (strings starting with "=" are formulas, numbers, booleans, or null) */
  rows: (string | number | boolean | null)[][];
  /** Keyed by "r,c" (0-indexed) */
  styles: Record<string, CellStyle>;
  merges: CellMerge[];
  colWidths: number[];
  rowHeights: number[];
  freezeRow?: number;
  freezeCol?: number;
  /** Optional Excel 2026 / XLSM metadata */
  comments?: Record<string, CellComment>;
  hyperlinks?: Record<string, string>;
  dataValidations?: DataValidationRule[];
  conditionalFormats?: ConditionalFormatRule[];
  autoFilterRef?: string;
  hiddenRows?: number[];
  hiddenCols?: number[];
  hidden?: boolean;
  tabColor?: string;
  showGridlines?: boolean;
}

export interface WorkbookData {
  sheets: SheetData[];
  activeSheetIdx: number;
  definedNames?: DefinedName[];
  macros?: MacroInfo;
  isXlsm?: boolean;
  sourceExt?: string;
}

export interface SlideElement {
  id: string;
  kind: 'text' | 'shape' | 'image' | 'table';
  /** Percentage coordinates relative to slide width/height (0-100) */
  x: number;
  y: number;
  w: number;
  h: number;
  text?: string;
  fontSize?: number; // px relative to 960x540 base slide
  color?: string;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  bg?: string;
  borderColor?: string;
  borderRadius?: number;
  shapeType?: 'rect' | 'roundRect' | 'ellipse' | 'line';
  src?: string;
  tableRows?: string[][];
}

export interface SlideItem {
  id: string;
  background: string; // CSS color or gradient
  backgroundImage?: string;
  elements: SlideElement[];
  notes?: string;
}

export interface PresentationData {
  widthPx: number;
  heightPx: number;
  slides: SlideItem[];
}

export interface OfficeDocument {
  id: string;
  kind: DocKind;
  title: string;
  fileName?: string;
  updatedAt: number;
  /** Word editor */
  wordHtml?: string;
  /** Original binary buffer stored for faithful .docx rendering or .pdf viewing/download */
  binaryData?: ArrayBuffer;
  wordMode?: 'faithful' | 'editable';
  /** Excel workbook */
  workbook?: WorkbookData;
  /** PowerPoint deck */
  presentation?: PresentationData;
  /** Image preview */
  imageDataUrl?: string;
  mimeType?: string;
  /** Size metadata for display */
  sizeBytes?: number;
}

export interface PdfSignatureStamp {
  id: string;
  pageNum: number; // 1-indexed
  xPct: number; // 0-100
  yPct: number; // 0-100
  wPct: number; // 0-100
  dataUrl: string;
}
