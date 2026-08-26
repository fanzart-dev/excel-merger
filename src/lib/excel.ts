import type { Workbook as StyledWorkbook, Worksheet as StyledWorksheet, Style } from 'exceljs';
import type { WorkBook as PlainWorkbook } from 'xlsx';
import type { ExcelFile, MergeResult, MergeSettings, SelectedSheet, SheetInfo } from '../types';

/**
 * Two engines, on purpose:
 *
 * - ExcelJS reads AND writes cell styles, row heights, column widths and merges,
 *   so it handles .xlsx/.xlsm and does all the writing.
 * - SheetJS is the only one that reads legacy .xls/.xlsb, but its Community
 *   Edition writes a single hardcoded font and cannot emit styles at all — so it
 *   is used purely to pull values out of formats ExcelJS can't open.
 *
 * Both are loaded on demand to keep the initial page light.
 */
let exceljsPromise: Promise<typeof import('exceljs')> | null = null;
let sheetjsPromise: Promise<typeof import('xlsx')> | null = null;

const loadExcelJs = () => (exceljsPromise ??= import('exceljs').then((m) => m.default ?? m));
const loadSheetJs = () => (sheetjsPromise ??= import('xlsx'));

/** Parsed workbooks are big and non-serializable, so they live outside React state. */
type Parsed =
  | { kind: 'styled'; wb: StyledWorkbook }
  | { kind: 'plain'; wb: PlainWorkbook };

const workbooks = new Map<string, Parsed>();

export function forgetWorkbook(fileId: string) {
  workbooks.delete(fileId);
}

export function forgetAllWorkbooks() {
  workbooks.clear();
}

/* ------------------------------------------------------------------ *
 * Normalized shape both engines are read into
 * ------------------------------------------------------------------ */

type CellValue = unknown;

interface NormCell {
  value: CellValue;
  style?: Partial<Style>;
}

interface NormRow {
  cells: (NormCell | null)[];
  height?: number;
  blank: boolean;
}

interface NormMerge {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

interface NormSheet {
  rows: NormRow[];
  widths: (number | undefined)[];
  merges: NormMerge[];
  /** false for legacy .xls/.csv, where only values could be recovered. */
  styled: boolean;
}

const STYLE_CAPABLE = /\.(xlsx|xlsm)$/i;

/* ------------------------------------------------------------------ *
 * Parsing
 * ------------------------------------------------------------------ */

export async function parseFile(file: File, id: string): Promise<ExcelFile> {
  const base = { id, name: file.name, size: file.size };
  try {
    const data = await file.arrayBuffer();

    if (STYLE_CAPABLE.test(file.name)) {
      const ExcelJS = await loadExcelJs();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(data);
      workbooks.set(id, { kind: 'styled', wb });

      // Nothing is selected by default — picking the sheets is the user's call.
      const sheets: SheetInfo[] = wb.worksheets.map((ws) => {
        const { lastRow, lastCol } = contentBounds(ws);
        return { name: ws.name, rows: lastRow, cols: lastCol, selected: false };
      });
      if (sheets.length === 0) {
        return { ...base, status: 'error', error: 'No worksheets found', sheets: [], stylesPreserved: true };
      }
      return { ...base, status: 'ready', sheets, stylesPreserved: true };
    }

    // Legacy / plain formats — values only.
    const XLSX = await loadSheetJs();
    const wb = XLSX.read(data, { type: 'array', cellDates: true });
    workbooks.set(id, { kind: 'plain', wb });

    const sheets: SheetInfo[] = wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      if (!ws?.['!ref']) return { name, rows: 0, cols: 0, selected: false };
      const r = XLSX.utils.decode_range(ws['!ref']);
      return { name, rows: r.e.r - r.s.r + 1, cols: r.e.c - r.s.c + 1, selected: false };
    });
    if (sheets.length === 0) {
      return { ...base, status: 'error', error: 'No worksheets found', sheets: [], stylesPreserved: false };
    }
    return { ...base, status: 'ready', sheets, stylesPreserved: false };
  } catch (err) {
    return {
      ...base,
      status: 'error',
      error: err instanceof Error ? err.message : 'Could not read this file',
      sheets: [],
      stylesPreserved: false,
    };
  }
}

/* ------------------------------------------------------------------ *
 * Reading a sheet into the normalized shape
 * ------------------------------------------------------------------ */

const A1 = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/;

function colToNumber(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function parseMergeRange(ref: string): NormMerge | null {
  const m = A1.exec(ref.toUpperCase());
  if (!m) return null;
  const top = Number(m[2]);
  const left = colToNumber(m[1]);
  return {
    top,
    left,
    bottom: m[4] ? Number(m[4]) : top,
    right: m[3] ? colToNumber(m[3]) : left,
  };
}

function isEmptyValue(v: CellValue): boolean {
  return v === null || v === undefined || v === '';
}

/**
 * `ws.rowCount`/`ws.columnCount` follow the sheet's stored dimension, which many
 * real-world files inflate to the sheet maximum (1,048,576 rows) by styling whole
 * rows or columns. Trusting them would report absurd sizes and make a merge try to
 * write a million empty rows, so measure the actual extent of the data instead:
 * `eachRow`/`eachCell` with `includeEmpty: false` only visit populated entries.
 */
function contentBounds(ws: StyledWorksheet): { lastRow: number; lastCol: number } {
  let lastRow = 0;
  let lastCol = 0;

  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    let hasValue = false;
    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      if (isEmptyValue(cell.value)) return;
      hasValue = true;
      if (colNumber > lastCol) lastCol = colNumber;
    });
    if (hasValue && rowNumber > lastRow) lastRow = rowNumber;
  });

  return { lastRow, lastCol };
}

function readStyledSheet(ws: StyledWorksheet): NormSheet {
  const rows: NormRow[] = [];
  const { lastRow, lastCol } = contentBounds(ws);

  for (let r = 1; r <= lastRow; r += 1) {
    const row = ws.getRow(r);
    const cells: (NormCell | null)[] = [];
    let blank = true;

    for (let c = 1; c <= lastCol; c += 1) {
      const cell = row.getCell(c);
      const value = cell.value;
      const style = cell.style;
      const hasStyle = style && Object.keys(style).length > 0;
      if (isEmptyValue(value) && !hasStyle) {
        cells.push(null);
        continue;
      }
      if (!isEmptyValue(value)) blank = false;
      cells.push({ value, style: hasStyle ? { ...style } : undefined });
    }

    rows.push({ cells, height: row.height, blank });
  }

  const widths: (number | undefined)[] = [];
  for (let c = 1; c <= lastCol; c += 1) widths.push(ws.getColumn(c).width);

  const merges: NormMerge[] = [];
  const raw = (ws.model as { merges?: string[] }).merges ?? [];
  for (const ref of raw) {
    const parsed = parseMergeRange(ref);
    if (parsed) merges.push(parsed);
  }

  return { rows, widths, merges, styled: true };
}

async function readPlainSheet(wb: PlainWorkbook, sheetName: string): Promise<NormSheet> {
  const XLSX = await loadSheetJs();
  const ws = wb.Sheets[sheetName];
  if (!ws) return { rows: [], widths: [], merges: [], styled: false };

  const aoa = XLSX.utils.sheet_to_json<CellValue[]>(ws, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: true,
  });

  const rows: NormRow[] = aoa.map((row) => ({
    cells: row.map((value) => (isEmptyValue(value) ? null : { value })),
    blank: row.every(isEmptyValue),
  }));

  const merges: NormMerge[] = (ws['!merges'] ?? []).map((m) => ({
    top: m.s.r + 1,
    left: m.s.c + 1,
    bottom: m.e.r + 1,
    right: m.e.c + 1,
  }));

  // SheetJS stores widths in characters (wch) — the same unit ExcelJS uses.
  const widths = (ws['!cols'] ?? []).map((c) => c?.wch);

  return { rows, widths, merges, styled: false };
}

async function readSheet(fileId: string, sheetName: string): Promise<NormSheet | null> {
  const parsed = workbooks.get(fileId);
  if (!parsed) return null;
  if (parsed.kind === 'styled') {
    const ws = parsed.wb.getWorksheet(sheetName);
    return ws ? readStyledSheet(ws) : null;
  }
  return readPlainSheet(parsed.wb, sheetName);
}

/* ------------------------------------------------------------------ *
 * Writing helpers
 * ------------------------------------------------------------------ */

/**
 * Formula cells arrive as `{ formula, result }`. When rows are stacked into a
 * consolidated sheet every reference shifts, so the formula would compute
 * against the wrong cells — write the cached result instead. Option B keeps
 * sheets intact, so formulas stay live there.
 */
function resolveValue(value: CellValue, keepFormulas: boolean): CellValue {
  if (value && typeof value === 'object') {
    const v = value as { formula?: string; sharedFormula?: string; result?: unknown };
    if (v.formula !== undefined || v.sharedFormula !== undefined) {
      return keepFormulas ? value : (v.result ?? null);
    }
  }
  return value;
}

function writeRow(
  target: StyledWorksheet,
  rowIndex: number,
  row: NormRow,
  keepFormulas: boolean,
): void {
  const out = target.getRow(rowIndex);
  row.cells.forEach((cell, i) => {
    if (!cell) return;
    const t = out.getCell(i + 1);
    const value = resolveValue(cell.value, keepFormulas);
    if (!isEmptyValue(value)) t.value = value as never;
    if (cell.style) t.style = cell.style as Style;
  });
  if (row.height !== undefined) out.height = row.height;
  out.commit();
}

function applyWidths(target: StyledWorksheet, widths: (number | undefined)[], onlyIfUnset: boolean) {
  widths.forEach((w, i) => {
    if (w === undefined) return;
    const col = target.getColumn(i + 1);
    if (onlyIfUnset && col.width !== undefined) return;
    col.width = w;
  });
}

function applyMerges(target: StyledWorksheet, merges: NormMerge[], rowOffset: number, minRow: number) {
  for (const m of merges) {
    // Drop merges that lived entirely in rows we didn't copy (e.g. a skipped header).
    if (m.top < minRow) continue;
    try {
      target.mergeCells(m.top + rowOffset, m.left, m.bottom + rowOffset, m.right);
    } catch {
      // Overlapping merge — the cells are already joined, nothing to do.
    }
  }
}

const yieldToUi = () => new Promise((resolve) => setTimeout(resolve, 0));

interface MergeArgs {
  selection: SelectedSheet[];
  settings: MergeSettings;
  onProgress?: (done: number, total: number) => void;
}

/* ------------------------------------------------------------------ *
 * Option A — one consolidated sheet, formatting carried across
 * ------------------------------------------------------------------ */

async function mergeAppend(out: StyledWorkbook, { selection, settings, onProgress }: MergeArgs) {
  const { preserveHeaders, headerRows, addSourceFile, addSourceSheet, skipEmptyRows } = settings;
  const sheet = out.addWorksheet('Consolidated');

  interface Block {
    file: string;
    sheet: string;
    body: NormRow[];
    header: NormRow[];
    merges: NormMerge[];
    widths: (number | undefined)[];
    firstBodyRow: number;
  }

  const blocks: Block[] = [];
  for (let i = 0; i < selection.length; i += 1) {
    const { fileId, fileName, sheetName } = selection[i];
    const src = await readSheet(fileId, sheetName);
    onProgress?.(i + 1, selection.length);
    await yieldToUi();
    if (!src) continue;

    const skip = preserveHeaders ? headerRows : 0;
    const header = src.rows.slice(0, skip);
    let body = src.rows.slice(skip);
    if (skipEmptyRows) body = body.filter((r) => !r.blank);

    blocks.push({
      file: fileName,
      sheet: sheetName,
      header,
      body,
      merges: src.merges,
      widths: src.widths,
      firstBodyRow: skip + 1,
    });
  }

  if (blocks.length === 0) return { sheetCount: 0, rowCount: 0 };

  // Widest sheet decides where the source columns go, so they line up even when
  // the sheets have different column counts.
  const width = blocks.reduce(
    (max, b) => Math.max(max, ...b.header.map((r) => r.cells.length), ...b.body.map((r) => r.cells.length)),
    0,
  );

  let cursor = 1;
  const first = blocks[0];

  // Header block: taken from the first sheet only, styling included.
  const headerBlock = preserveHeaders ? first.header : [];
  let headerStyle: Partial<Style> | undefined;
  for (const row of headerBlock) {
    writeRow(sheet, cursor, row, false);
    headerStyle ??= row.cells.find((c) => c?.style)?.style;
    cursor += 1;
  }

  if (headerBlock.length > 0 && (addSourceFile || addSourceSheet)) {
    const labelRow = sheet.getRow(headerBlock.length);
    let col = width;
    if (addSourceFile) {
      col += 1;
      const c = labelRow.getCell(col);
      c.value = 'Source File';
      if (headerStyle) c.style = headerStyle as Style;
    }
    if (addSourceSheet) {
      col += 1;
      const c = labelRow.getCell(col);
      c.value = 'Source Sheet';
      if (headerStyle) c.style = headerStyle as Style;
    }
    labelRow.commit();
  }

  applyWidths(sheet, first.widths, false);
  if (preserveHeaders && first.header.length > 0) {
    applyMerges(sheet, first.merges, 0, 1);
  }

  let rowCount = cursor - 1;

  // Size the appended columns to their contents, otherwise they inherit Excel's
  // default width and clip the file names.
  const fit = (label: string, values: string[]) =>
    Math.min(46, Math.max(label.length, ...values.map((v) => v.length)) + 2);
  let srcCol = width;
  if (addSourceFile) {
    sheet.getColumn((srcCol += 1)).width = fit('Source File', blocks.map((b) => b.file));
  }
  if (addSourceSheet) {
    sheet.getColumn((srcCol += 1)).width = fit('Source Sheet', blocks.map((b) => b.sheet));
  }

  for (const block of blocks) {
    const offset = cursor - block.firstBodyRow;
    for (const row of block.body) {
      writeRow(sheet, cursor, row, false);
      if (addSourceFile || addSourceSheet) {
        const out = sheet.getRow(cursor);
        let col = width;
        if (addSourceFile) out.getCell((col += 1)).value = block.file;
        if (addSourceSheet) out.getCell((col += 1)).value = block.sheet;
        out.commit();
      }
      cursor += 1;
      rowCount += 1;
    }
    // Body merges shift down by however far this block was placed.
    applyMerges(sheet, block.merges, offset, block.firstBodyRow);
    applyWidths(sheet, block.widths, true);
  }

  return { sheetCount: 1, rowCount };
}

/* ------------------------------------------------------------------ *
 * Option B — one tab per sheet, full fidelity
 * ------------------------------------------------------------------ */

const ILLEGAL_SHEET_CHARS = /[:\\/?*[\]]/g;
const MAX_SHEET_NAME = 31;

const cleanName = (s: string) => s.replace(ILLEGAL_SHEET_CHARS, '-').trim();

/**
 * Excel tab names: max 31 chars, no `: \ / ? * [ ]`, unique per workbook.
 * When a file-name prefix doesn't fit, the prefix is what gets clipped — the
 * sheet name and the disambiguating suffix always survive.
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

const stripExtension = (fileName: string) => fileName.replace(/\.(xlsx|xlsm|xlsb|xls|csv)$/i, '');

async function mergeMultiSheet(out: StyledWorkbook, { selection, settings, onProgress }: MergeArgs) {
  const taken = new Set<string>();
  let rowCount = 0;

  for (let i = 0; i < selection.length; i += 1) {
    const { fileId, fileName, sheetName } = selection[i];
    const src = await readSheet(fileId, sheetName);
    onProgress?.(i + 1, selection.length);
    await yieldToUi();
    if (!src) continue;

    const name = buildSheetName(sheetName, stripExtension(fileName), settings.prefixSheetNames, taken);
    const sheet = out.addWorksheet(name);

    src.rows.forEach((row, i) => writeRow(sheet, i + 1, row, true));
    applyWidths(sheet, src.widths, false);
    applyMerges(sheet, src.merges, 0, 1);
    rowCount += src.rows.length;
  }

  return { sheetCount: out.worksheets.length, rowCount };
}

/* ------------------------------------------------------------------ */

export async function mergeSheets(args: MergeArgs): Promise<MergeResult> {
  if (args.selection.length === 0) throw new Error('Select at least one sheet to merge.');

  const ExcelJS = await loadExcelJs();
  const out = new ExcelJS.Workbook();
  out.creator = 'Excel Merger';
  out.created = new Date();

  const { sheetCount, rowCount } =
    args.settings.mode === 'append'
      ? await mergeAppend(out, args)
      : await mergeMultiSheet(out, args);

  if (out.worksheets.length === 0) throw new Error('Nothing to write — the selected sheets are empty.');

  const buffer = await out.xlsx.writeBuffer();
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
