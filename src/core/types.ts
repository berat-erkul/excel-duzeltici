export type CellValue = string | number | boolean | Date | null;
export type Column = { index: number; header: string }; // index is 1-based
export type TemplateProfile = {
  sheetName: string;
  headerRow: number;
  firstDataRow: number;
  columns: Column[];
};
export type Row = { sourceRow: number; cells: CellValue[] }; // cells align with Table.columns
export type Table = { headerRow: number; columns: Column[]; rows: Row[]; warnings: Warning[] };
export type Mapping = {
  source: number;
  target: number | null;
  confidence: 'exact' | 'fuzzy' | 'none';
}; // Column.index values
export type Rule =
  | { kind: 'trim'; columns: number[] }
  | { kind: 'case'; columns: number[]; mode: 'upper' | 'lower' | 'title' | 'sentence' }
  | { kind: 'date'; columns: number[]; order: 'DMY' | 'MDY' | 'YMD' | null }
  | { kind: 'regex'; columns: number[]; pattern: string; flags: string; replacement: string }
  | { kind: 'split'; column: number; delimiter: string; targets: number[] };
export type Change = {
  sourceRow: number;
  column: string;
  before: CellValue;
  after: CellValue;
  rule: Rule['kind'];
};
export type Warning = {
  sourceRow?: number;
  column?: string;
  code: string;
  message: string;
}; // message is Turkish
