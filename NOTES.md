# Implementation Notes

## Decisions
- **ExcelJS version**: Pinned `exceljs` to `4.4.0` in `package.json`.
- **Fixture generation**: `scripts/make-fixtures.ts` generates a synthetic 4x4 PNG logo using Node `zlib` and builds `fixtures/template.xlsx` and `fixtures/messy.xlsx`. Run with `npm run fixtures`.
- **Step 1 risk check**: ExcelJS 4.4.0 round-trip preserved logo image, fills, fonts, column widths, merges (`A6:D6`), and number formats (`dd.mm.yyyy`, `#,##0.00`).
- **Formula cell tracking**: `readMessy` records `FORMULA_CELL` and `FORMULA_NO_RESULT` warnings in `Table.warnings`. `applyRules` reads these warnings to skip rule execution on formula cells without extending the `Row` type.
- **Footer detection & formula fill-down**: `writeOutput` detects footer rows only via Turkish-aware totals keywords (`hasTotalKeyword`), vertical data-range formulas, or non-empty rows after a blank row below sample data. Unmapped columns with same-row formulas in the template's first data row are filled down with adjusted row numbers.
- **Split safety**: `applyRules` never overwrites a non-empty target mapped from another source column, leaves remaining targets untouched when fewer parts exist, records the target's real previous value in `Change.before`, and falls back to placing unsplit values into the first target if empty (or preserving non-empty targets and including the original text in the warning).
- **Worker execution**: Both the 5-sample regex preview (`src/ui/regexWorker.ts`) and full `applyRules` execution (`src/ui/applyRulesWorker.ts`) run in Web Workers with debouncing and timeout termination (2 seconds when a regex rule is active, 10 seconds otherwise). No user regex runs on the main thread.
- **Lazy ExcelJS loading**: `src/ui/App.tsx` dynamically imports `exceljs` when a file is selected and dynamically imports `src/core/writeOutput.ts` on download, keeping the main UI chunk at 247.01 kB and splitting ExcelJS into a 926.50 kB chunk. `src/core/` retains its static imports.
- **CSP & Security Headers**: `vercel.json` sets `Content-Security-Policy` (`connect-src 'self'`, `script-src 'self'`, `style-src 'self'`, `worker-src 'self' blob:`, etc.), `X-Content-Type-Options: nosniff`, `Referrer-Policy: no-referrer`, and `Permissions-Policy`. Verified by `tests/csp.test.ts` and inspecting `dist/index.html` (no inline scripts/styles).
- **Template rule suggestions**: `src/core/suggestRules.ts` inspects the template's first data row (`tr-TR` case detection, date `Date`/`numFmt` detection with `order: null`, and `trim` for text columns; never suggests `regex` or `split`). Suggestions start OFF in the UI and never overwrite rules the user already configured.
- **Try with samples**: `scripts/copy-samples.ts` copies `fixtures/*.xlsx` into `public/samples/` at build time (`public/samples/` is gitignored) so "Örnekle dene" fetches same-origin `.xlsx` files without violating CSP.
- **Favicon**: Added `public/favicon.svg` and linked it in `index.html`.
- **Persistence**: Only rule configurations are saved in `localStorage` (`excel_duzeltici_rules_v1`). File contents and workbook buffers are never persisted or transmitted.

## Known Limits
- Only `.xlsx` files up to 20 MB are supported (`.xls`, `.csv` are out of scope).
- Formula cells use cached values only; formulas are not evaluated.
- Footer formula adjustment in `writeOutput` updates simple `A{first}:B{last}` range references; complex multi-sheet or non-contiguous formulas in footer rows are left as-is.
- If an image is anchored in or below the template's footer/totals row and the new data exceeds the sample row space, `writeOutput` throws a Turkish error instead of producing a truncated file.

## Unverified
- **HTTP response headers in production**: `vercel.json` response headers (`Content-Security-Policy`, `X-Content-Type-Options`, `Referrer-Policy`, `Permissions-Policy`) cannot be observed locally and were not tested against a deployed Vercel instance.
- **Real browser UI testing**: The React UI (`src/ui/App.tsx`), dynamic ExcelJS import in a browser, Web Worker execution (`applyRulesWorker.ts`, `regexWorker.ts`), `localStorage` persistence, and file download flow were NOT tested in a real browser. Verification covers TypeScript typechecking, Vitest unit/integration/e2e/CSP tests in Node, and Vite production bundling (`npm run check`).
