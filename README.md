# XLSX Version Diff

A fast, **100% offline** desktop app for comparing two Excel workbooks — cell by cell and formula by formula. Built for finance and ops analysts, accountants, and PMOs who can't (or won't) upload sensitive spreadsheets to a web service.

## What it does

- **Offline by design** — files are parsed and diffed in memory in the renderer. No upload, no telemetry, no network calls.
- **Formats** — `.xlsx`, `.xlsm`, `.xls`, `.ods`, `.csv`.
- **Cell-level value diffs** with a side-by-side, colour-coded table and summary counts.
- **Formula-level inline diffs** — formulas are compared as written and changed tokens are highlighted inline (powered by [`fast-diff`](https://www.npmjs.com/package/fast-diff)).
- **Key-column row matching** — compare sheets by row identity (`Item`, `SKU`, `ID`, …) instead of fixed cell coordinates. Inserting or reordering a row no longer flags every row below it; added/removed rows and moved rows (`v1 row 3 → v2 row 5`) are called out. Formulas whose relative references merely shifted with the row are treated as a move, not an edit.
- **Added / removed sheets and cells** detected across the whole workbook.
- **Exports** — one-click CSV or standalone HTML report (key/row identity included when key matching is on).

## Tech stack

| Layer | Choice |
|---|---|
| Shell | Tauri v2 (Rust) |
| UI | React 18 + TypeScript 5 + Vite 5 |
| Spreadsheet parsing | SheetJS **0.20.3** (installed from `https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`, not npm) |
| Formula token diff | `fast-diff` |
| Packaging | `jszip` (reserved for future XML/comment inspection) |

All diff logic lives in `src/lib/diffWorkbook.ts`; the Rust side is a thin webview host.

## Run locally

```bash
npm install
npm run tauri dev      # desktop window (needs the Rust toolchain)
npm run dev            # browser-only preview at http://localhost:1420
```

## Build

```bash
npm run build          # tsc --noEmit + vite build  ->  dist/
npm run tauri build    # native installers           ->  src-tauri/target/release/bundle/
```

On macOS the `.dmg` lands in `src-tauri/target/release/bundle/dmg/`.

## Tests

```bash
node --experimental-strip-types tests/diff.test.mjs
```

Covers value/formula diffs, token-diff reconstruction, added/removed sheets and cells, summary counts, filters, and key-column matching (inserted row at the top not shifting unrelated rows, added row, removed row, value + formula change on a moved row, column-letter vs header resolution, CSV/HTML key info).

## Project layout

```
src/
  App.tsx              UI: drop zones, summary, sheets, filters, table, exports
  lib/diffWorkbook.ts  Pure TS diff engine (cell + key-column modes)
  lib/export.ts        CSV and standalone HTML report
  styles.css
src-tauri/             Tauri v2 host (Rust)
tests/diff.test.mjs    Engine assertions
```

## License

MIT — see [LICENSE](LICENSE).
