export interface SheetInfo {
  name: string;
  rows: number;
  cols: number;
  selected: boolean;
}

export interface ExcelFile {
  id: string;
  name: string;
  size: number;
  status: 'parsing' | 'ready' | 'error';
  error?: string;
  sheets: SheetInfo[];
  /** false for legacy .xls/.xlsb/.csv, where only values can be recovered. */
  stylesPreserved: boolean;
}

export type MergeMode = 'append' | 'multi';

export interface MergeSettings {
  mode: MergeMode;
  /** Option A: keep the header from the first sheet, drop it from the rest. */
  preserveHeaders: boolean;
  /** How many leading rows count as the header block. */
  headerRows: number;
  addSourceFile: boolean;
  addSourceSheet: boolean;
  skipEmptyRows: boolean;
  /** Option B: prefix each tab with its source file name. */
  prefixSheetNames: boolean;
  fileName: string;
}

export interface SelectedSheet {
  fileId: string;
  fileName: string;
  sheetName: string;
}

export interface MergeResult {
  blob: Blob;
  fileName: string;
  sheetCount: number;
  rowCount: number;
}
