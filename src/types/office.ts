export type AppView = 'home' | 'word' | 'excel' | 'ppt' | 'pdf' | 'image';

export type DocKind = 'word' | 'excel' | 'ppt' | 'pdf' | 'image';

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
  vAlign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  fontSize?: number;
  numFmt?: string;
  border?: boolean;
}

export interface CellMerge {
  s: { r: number; c: number };
  e: { r: number; c: number };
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
}

export interface WorkbookData {
  sheets: SheetData[];
  activeSheetIdx: number;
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
