declare module 'fast-formula-parser' {
  export interface CellPosition {
    sheet: string;
    row: number;
    col: number;
  }

  export interface RangeRef {
    sheet: string;
    from: { row: number; col: number };
    to: { row: number; col: number };
  }

  export interface FormulaParserConfig {
    onCell?: (ref: CellPosition) => unknown;
    onRange?: (ref: RangeRef) => unknown[][];
    onVariable?: (name: string, sheetName: string) => unknown;
    functions?: Record<string, (...args: unknown[]) => unknown>;
    functionsNeedContext?: Record<string, (...args: unknown[]) => unknown>;
  }

  export default class FormulaParser {
    constructor(config?: FormulaParserConfig);
    parse(formula: string, position?: CellPosition, allowReturnArray?: boolean): unknown;
  }
}
