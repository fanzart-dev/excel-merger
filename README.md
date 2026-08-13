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
   row × column counts. Empty sheets are detected and left unselected. Each file has
   its own select-all / deselect-all, plus a tri-state master checkbox.
3. **Choose a merge mode** — see below.
4. **Generate & Download** — progress is reported per sheet; the file downloads directly.

### Merge modes

**Single consolidated sheet** stacks the rows of every selected sheet into one
worksheet, in the order the files were added.

- *Preserve headers* — takes the header from the first selected sheet and drops it from
  all subsequent ones. Set *header rows per sheet* above 1 for multi-row headers; the
  block is flattened into a single header line, with lower rows taking precedence.
- *Source File* / *Source Sheet* columns — appended to the right of the data, so you can
  trace every row back to where it came from.
- *Skip blank rows* — drops fully empty rows.

Rows are padded to the width of the widest sheet before the source columns are added, so
sheets with different column counts still line up rather than shifting the source columns
around.

**Multi-sheet workbook** copies each selected sheet into the output as its own tab,
keeping the original cell formatting, column widths and merged ranges.

- *Prefix tab names with the file name* — helps when several files use the same sheet
  names.
- Excel caps tab names at 31 characters and forbids `: \ / ? * [ ]`. Illegal characters
  are replaced, duplicates get a `(2)`, `(3)` suffix, and when a name is too long it is
  the *file prefix* that gets clipped — the sheet name and the numeric suffix always
  survive, so tabs stay distinguishable.

## Stack

React 19 + TypeScript + Vite, [SheetJS](https://sheetjs.com/) for reading and writing
workbooks, hand-written CSS with automatic light/dark theming. No UI framework, no
backend.

SheetJS is installed from the vendor's own CDN tarball rather than npm — the npm-published
`xlsx@0.18.5` is stale and carries unpatched prototype-pollution and ReDoS advisories.
Keep it that way when upgrading:

```bash
npm install https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz
```

## Notes

- Parsed workbooks are held in memory (`src/lib/excel.ts`), outside React state, and
  released when a file is removed. Very large workbooks are limited by available RAM.
- In *single consolidated sheet* mode the output carries values, not formatting —
  formulas are written as their computed values. *Multi-sheet* mode preserves formatting.
