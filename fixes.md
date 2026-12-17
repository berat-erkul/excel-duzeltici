# Review fixes (round 1)

A review ran these scenarios against the code. Bugs 1-4 were reproduced; bug 5 and 6 were found by reading the code. The ground rules in `plan.md` still apply. For each bug, first write a test that FAILS on the current code, then fix the root cause. Do not weaken existing tests.

## 1. Sample rows with a formula are mistaken for the footer (`writeOutput.ts`, `isFooterRow`)
Template: header `Ürün, Adet, Fiyat, Tutar`; sample rows `Örnek1, 2, 5, =B2*C2` and `Örnek2, 1, 5, =B3*C3`.
Actual: both sample rows stay in the output below the real data, with formulas pointing at the wrong rows.
Expected: sample rows are removed. A formula or merge alone does not make a footer. Treat a row as footer only if it has a totals keyword (Turkish-aware, case-insensitive), or a formula over a vertical range covering data rows above it, or it follows a blank row after the sample data. The first data row is a footer only if it has a totals keyword or such a range formula.
Also: if a template column holds a same-row formula in the sample row (like `=B2*C2`) and no source column is mapped to it, fill that formula down with adjusted row numbers. If a source column is mapped to it, write the source value.

## 2. Split loses text when a row is not split (`applyRules.ts`)
Source `Kişi Bilgisi` = `Ali Veli Can`, not mapped, split by space into `Ad, Soyad` (two targets).
Actual: the row's `Ad` and `Soyad` are empty and the text is gone. The same happens to numeric and formula cells in the split column, with no warning at all.
Expected: whenever a row cannot be split, put the original value whole into the first target if that cell is empty, and warn. If it is not empty, keep the existing value and include the original text in the warning message.

## 3. Split silently overwrites a mapped column (`applyRules.ts`)
Source `Kişi` = `Ali Veli`, `Soyad` = `Yılmaz`; split `Kişi` into `Ad, Soyad`.
Actual: `Yılmaz` is replaced by `Veli`; for `Ayşe` / `Demir`, `Demir` is replaced by an empty cell. The report does not show the lost value.
Expected: never overwrite a non-empty target that came from a different source column. Leave that row unsplit, apply the fallback from bug 2, and warn. With fewer parts than targets, leave the remaining targets untouched. In `Change`, `before` must be the target cell's real previous value.

## 4. The messy file's own totals row becomes data (`readMessy.ts`)
Messy rows `a 10`, `b 20`, `Toplam 30`; template footer `=SUM(...)`.
Actual: `Toplam 30` is written as data, so the footer total is doubled.
Expected: do not delete it automatically. Emit a `POSSIBLE_TOTAL_ROW` warning, and let the user exclude flagged rows with a checkbox in the UI, checked by default. List excluded rows in the report. Share the totals keyword check with bug 1.

## 5. A bad regex can still freeze the page (`App.tsx`)
The worker only covers the 5-sample preview. `appliedResult` also runs the same regex over all rows on the main thread on every keystroke. The pattern is saved in localStorage, so the page can freeze again after a reload.
Expected: run the whole `applyRules` call in a Web Worker, with a short debounce, terminating it on timeout (2 s for the regex case; allow longer when no regex rule is active). On timeout show a Turkish error and disable download until it is fixed. No user regex may run on the main thread.

## 6. Rows are dropped when the footer cannot move (`writeOutput.ts`)
If an image sits in the footer, extra rows are cut off and only the report sheet mentions it.
Expected: never produce a truncated file. Throw a clear Turkish error so no file is downloaded.

## Finish
- Run `npm run check`.
- Update `NOTES.md`: remove limits that no longer apply and list what you did not verify. Say explicitly whether you tested the UI in a real browser.
- Add a `.gitignore` with `node_modules/` and `dist/`.
