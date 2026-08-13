import * as XLSX from 'xlsx';
import type { ExcelFile, MergeResult, MergeSettings, SelectedSheet, SheetInfo } from '../types';

/**
 * Parsed workbooks are big and non-serializable, so they live here rather than
 * in React state. The UI only holds the lightweight `ExcelFile` descriptors.
 */
const workbooks = new Map<string, XLSX.WorkBook>();

export type CellValue = string | number | boolean | Date | null;
type Row = CellValue[];

export function forgetWorkbook(fileId: string) {
  workbooks.delete(fileId);
}

export function forgetAllWorkbooks() {
  workbooks.clear();
}

function sheetDimensions(ws: XLSX.WorkSheet): { rows: number; cols: number } {
  if (!ws['!ref']) return { rows: 0, cols: 0 };
  const range = XLSX.utils.decode_range(ws['!ref']);
  return {
    rows: range.e.r - range.s.r + 1,
    cols: range.e.c - range.s.c + 1,
  };
}

/** Read a file and register its workbook. Returns the descriptor for the UI. */
export async function parseFile(file: File, id: string): Promise<ExcelFile> {
  const base = { id, name: file.name, size: file.size };
  try {
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: 'array', cellDates: true, cellStyles: true });
    workbooks.set(id, wb);

    const sheets: SheetInfo[] = wb.SheetNames.map((name) => {
      const { rows, cols } = sheetDimensions(wb.Sheets[name]);
      return { name, rows, cols, selected: rows > 0 };
    });

    if (sheets.length === 0) {
      return { ...base, status: 'error', error: 'No worksheets found', sheets: [] };
    }
    return { ...base, status: 'ready', sheets };
  } catch (err) {
    return {
      ...base,
      status: 'error',
      error: err instanceof Error ? err.message : 'Could not read this file',
      sheets: [],
    };
  }
}

function readRows(fileId: string, sheetName: string, skipEmptyRows: boolean): Row[] {
  const wb = workbooks.get(fileId);
  if (!wb) return [];
  const ws = wb.Sheets[sheetName];
  if (!ws) return [];
  return XLSX.utils.sheet_to_json<Row>(ws, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: !skipEmptyRows,
  });
}

const ILLEGAL_SHEET_CHARS = /[:\\/?*[\]]/g;
const MAX_SHEET_NAME = 31;

const cleanName = (s: string) => s.replace(ILLEGAL_SHEET_CHARS, '-').trim();

/**
 * Excel tab names: max 31 chars, no `: \ / ? * [ ]`, unique per workbook.
 * When a file-name prefix doesn't fit, the prefix is what gets clipped — the
 * sheet name and the disambiguating suffix always survive, so the tabs stay
 * tellable apart.
 */
function buildSheetName(
  sheetName: string,
  fileBase: string,
  usePrefix: boolean,
  taken: Set<string>,
): string {
  const sheet = cleanName(sheetName).slice(0, MAX_SHEET_NAME) || 'Sheet';
  const prefix = cleanName(fileBase);

  const attempt = (n: number) => {
    const suffix = n > 1 ? ` (${n})` : '';
    const room = MAX_SHEET_NAME - suffix.length;
    const budget = room - sheet.length - 3; // 3 = " - "
    if (!usePrefix || budget < 1) return `${sheet.slice(0, room)}${suffix}`;
    return `${prefix.slice(0, budget)} - ${sheet}${suffix}`;
  };

  let n = 1;
  let candidate = attempt(n);
  while (taken.has(candidate.toLowerCase())) {
    n += 1;
    candidate = attempt(n);
  }
  taken.add(candidate.toLowerCase());
  return candidate;
}

function stripExtension(fileName: string): string {
  return fileName.replace(/\.(xlsx|xlsm|xlsb|xls|csv)$/i, '');
}

function isBlankRow(row: Row): boolean {
  return row.every((cell) => cell === null || cell === undefined || cell === '');
}

/** Let the browser repaint so the progress bar actually moves. */
const yieldToUi = () => new Promise((resolve) => setTimeout(resolve, 0));

interface MergeArgs {
  selection: SelectedSheet[];
  settings: MergeSettings;
  onProgress?: (done: number, total: number) => void;
}

/** Option A — stack every selected sheet into one worksheet. */
async function mergeAppend({ selection, settings, onProgress }: MergeArgs) {
  const { preserveHeaders, headerRows, addSourceFile, addSourceSheet, skipEmptyRows } = settings;
  const body: { row: Row; file: string; sheet: string }[] = [];
  let header: Row | null = null;

  for (let i = 0; i < selection.length; i += 1) {
    const { fileId, fileName, sheetName } = selection[i];
    let rows = readRows(fileId, sheetName, skipEmptyRows);
    if (skipEmptyRows) rows = rows.filter((row) => !isBlankRow(row));

    if (preserveHeaders) {
      const head = rows.slice(0, headerRows);
      rows = rows.slice(headerRows);
      if (header === null && head.length > 0) {
        // Flatten a multi-row header block into the single header line.
        header = head[0].slice();
        for (let r = 1; r < head.length; r += 1) {
          head[r].forEach((cell, c) => {
            if (cell !== null && cell !== '') header![c] = cell;
          });
        }
      }
    }

    for (const row of rows) {
      body.push({ row, file: fileName, sheet: sheetName });
    }

    onProgress?.(i + 1, selection.length);
    await yieldToUi();
  }

  // Pad every row out to the widest one so the source columns line up.
  const width = body.reduce((max, entry) => Math.max(max, entry.row.length), header?.length ?? 0);
  const out: Row[] = [];

  const withSource = (row: Row, file: string | null, sheet: string | null): Row => {
    const padded = row.slice();
    while (padded.length < width) padded.push(null);
    if (addSourceFile) padded.push(file);
    if (addSourceSheet) padded.push(sheet);
    return padded;
  };

  if (header) out.push(withSource(header, 'Source File', 'Source Sheet'));
  for (const entry of body) out.push(withSource(entry.row, entry.file, entry.sheet));

  const ws = XLSX.utils.aoa_to_sheet(out, { cellDates: true });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Consolidated');
  return { wb, sheetCount: 1, rowCount: out.length };
}

/** Option B — one tab per selected sheet, formatting preserved. */
async function mergeMultiSheet({ selection, settings, onProgress }: MergeArgs) {
  const wb = XLSX.utils.book_new();
  const taken = new Set<string>();
  let rowCount = 0;

  for (let i = 0; i < selection.length; i += 1) {
    const { fileId, fileName, sheetName } = selection[i];
    const source = workbooks.get(fileId)?.Sheets[sheetName];
    if (!source) continue;

    const name = buildSheetName(sheetName, stripExtension(fileName), settings.prefixSheetNames, taken);
    XLSX.utils.book_append_sheet(wb, source, name);
    rowCount += sheetDimensions(source).rows;

    onProgress?.(i + 1, selection.length);
    await yieldToUi();
  }

  return { wb, sheetCount: wb.SheetNames.length, rowCount };
}

export async function mergeSheets(args: MergeArgs): Promise<MergeResult> {
  if (args.selection.length === 0) throw new Error('Select at least one sheet to merge.');

  const { wb, sheetCount, rowCount } =
    args.settings.mode === 'append' ? await mergeAppend(args) : await mergeMultiSheet(args);

  if (wb.SheetNames.length === 0) throw new Error('Nothing to write — the selected sheets are empty.');

  const buffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  const name = args.settings.fileName.trim() || 'consolidated_export';
  return {
    blob,
    fileName: name.toLowerCase().endsWith('.xlsx') ? name : `${name}.xlsx`,
    sheetCount,
    rowCount,
  };
}

export function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
