# Excel Merger

**Live: https://fanzart-dev.github.io/excel-merger/**

Upload multiple Excel workbooks, pick the sheets you want from each, and download them
combined into a single `.xlsx`.

Everything runs client-side — files are parsed and merged in the browser and never
touch a server. Nothing is uploaded, so the hosted version is safe to use with internal
spreadsheets.

## Deployment

Pushing to `main` triggers [`.github/workflows/deploy.yml`](.github/workflows/deploy.yml),
which builds the app and publishes `dist/` to GitHub Pages. No other step is needed.

Because it is served from a subpath, `vite.config.ts` sets `base: '/excel-merger/'` for
builds only — renaming the repo means updating that value.

## Running it

```bash
npm install
npm run dev
```

Then open http://localhost:5174.

```bash
npm run build     # type-check + production bundle into dist/
npm run preview   # serve the built bundle
```

`dist/` is a static folder — host it anywhere (Netlify, S3, nginx, GitHub Pages).

## How it works

1. **Add files** — drag and drop, or browse. `.xlsx`, `.xls`, `.xlsm`, `.xlsb` and `.csv`
   are accepted. Each file is parsed immediately and can be removed individually.
2. **Pick sheets** — every file expands into a checkbox list of its worksheets, with
   row × column counts. Nothing is selected by default. Each file has its own
   select-all / deselect-all, plus a tri-state master checkbox.
3. **Search across files** — typing in the search box selects every sheet whose name
   contains the term, across all uploaded files, case-insensitively; matches are
   highlighted and non-matching sheets are cleared. Editing or clearing the term resets
   the selection, and files added while a term is active honour it. Individual
   checkboxes stay editable afterwards — manual changes survive until the term is
   edited again.
4. **Choose a merge mode** — see below.
5. **Generate & Download** — progress is reported per sheet; the file downloads directly.

### Merge modes

**Single consolidated sheet** stacks the rows of every selected sheet into one
worksheet, in the order the files were added, reproducing how the originals looked:
fonts (bold, size, colour), fills, borders, alignment, number formats, row heights,
column widths and merged ranges all carry across. Merged ranges are shifted to their
new row positions.

- *Preserve headers* — takes the header from the first selected sheet and drops it from
  all subsequent ones. Set *header rows per sheet* above 1 for multi-row headers; the
  block is flattened into a single header line, with lower rows taking precedence.
- *Source File* / *Source Sheet* columns — appended to the right of the data, so you can
  trace every row back to where it came from.
- *Skip blank rows* — drops fully empty rows.

Rows are padded to the width of the widest sheet before the source columns are added, so
sheets with different column counts still line up rather than shifting the source columns
around. The source columns are sized to fit their contents.

A consolidated sheet can only have one width per column, so column widths come from the
first selected sheet; later sheets fill in any columns the first one didn't define. Row
heights are per-row and are all preserved exactly.

**Multi-sheet workbook** copies each selected sheet into the output as its own tab, with
full formatting, row heights, column widths and merged ranges — each tab keeps its own
look.

- *Prefix tab names with the file name* — helps when several files use the same sheet
  names.
- Excel caps tab names at 31 characters and forbids `: \ / ? * [ ]`. Illegal characters
  are replaced, duplicates get a `(2)`, `(3)` suffix, and when a name is too long it is
  the *file prefix* that gets clipped — the sheet name and the numeric suffix always
  survive, so tabs stay distinguishable.

## Formatting fidelity

| Source format | Values | Formatting (fonts, fills, borders, heights, widths, merges) |
| --- | --- | --- |
| `.xlsx`, `.xlsm` | yes | yes |
| `.xls`, `.xlsb`, `.csv` | yes | no — these contribute values only |

Files in the second group are labelled **values only** in the file list. All output is
written as `.xlsx` regardless of what went in.

Not carried across: charts, images, pivot tables, conditional formatting and data
validation. Those are anchored to a specific sheet layout and don't survive being
restacked.

## Stack

React 19 + TypeScript + Vite, hand-written CSS with automatic light/dark theming. No UI
framework, no backend.

Two spreadsheet engines, deliberately:

- **[ExcelJS](https://github.com/exceljs/exceljs)** reads *and writes* cell styles, so it
  handles `.xlsx`/`.xlsm` and does all the writing.
- **[SheetJS](https://sheetjs.com/)** is the only one that reads legacy `.xls`/`.xlsb`,
  but its Community Edition emits a single hardcoded font and **cannot write styles at
  all** — style support is a paid Pro feature. It is therefore used purely to pull values
  out of formats ExcelJS can't open.

Both are loaded on demand (`await import(...)`), keeping the initial bundle at ~210 kB;
the engines are fetched when you add a file, and SheetJS only for legacy formats.

SheetJS is installed from the vendor's own CDN tarball rather than npm — the npm-published
`xlsx@0.18.5` is stale and carries unpatched prototype-pollution and ReDoS advisories.
Keep it that way when upgrading:

```bash
npm install https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz
```

`npm audit` reports a moderate advisory against `uuid`, pulled in transitively by ExcelJS.
It concerns a missing bounds check in uuid v3/v5/v6 when a caller supplies a `buf`
argument; ExcelJS only ever calls `uuid.v4()` with no arguments, so the affected code path
is unreachable here.

## Notes

- Parsed workbooks are held in memory (`src/lib/excel.ts`), outside React state, and
  released when a file is removed. Very large workbooks are limited by available RAM.
- **Formulas:** in *multi-sheet* mode sheets keep their position, so formulas are copied
  live. In *consolidated* mode every row moves, which would leave formulas pointing at the
  wrong cells — so the cached result is written instead of the formula.
