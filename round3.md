# Round 3: ship round 2, then rules suggested from the template

You work alone; nobody will answer questions. The ground rules in `plan.md` still apply, except that you DO run the git steps below. Never force-push, never rewrite history, never touch other repos. Commit messages: plain English, a short subject (what changed) and a body (why). Do not add `Co-Authored-By` or any AI attribution line.

If a step fails and you cannot fix its root cause, stop and report. Do not continue past a failed step.

## Step A: ship round 2 to production
1. On branch `improve-1`, run `npm run check`. It must pass.
2. Local CSP smoke test, because the preview site needs a login you do not have. Add `preview.headers` to `vite.config.ts` with the same CSP value as `vercel.json`, read from `vercel.json` so the two cannot drift. Then run `npm run build` and `npx vite preview --port 4173 --strictPort` in the background, and check with `curl -sI http://localhost:4173/` that the CSP header is present. Stop the preview server afterwards. If you cannot run a real browser here, say so; do not claim the UI was tested in a browser.
3. Commit this change on `improve-1` and push.
4. `git switch main && git merge --ff-only improve-1 && git push`. If `--ff-only` fails, stop and report.
5. Wait about 90 seconds, then check `curl -sI https://excel-duzeltici.vercel.app/` until it shows `content-security-policy` (try for at most 5 minutes). Report the result.

## Step B: rules suggested from the template
Create branch `improve-2` from the updated `main`.

### B1. Suggest rules from the template's first data row
Add a pure function `suggestRules(workbook, profile) -> Suggestion[]` in `src/core/suggestRules.ts`, where `Suggestion = { rule: Rule; reason: string }` and `reason` is Turkish.
- Case: for each text column of the first data row, decide whether the sample is all upper case, Title Case or all lower case, using `tr-TR` rules. Suggest a `case` rule with that mode. Do not suggest one when the sample has no letters, has a single letter, or the mode is unclear.
- Date: if the cell is a real date or its number format (`numFmt`) is a date format, suggest a `date` rule for that column with `order: null`. Ambiguous values must still be warned about, never guessed.
- Trim: suggest one `trim` rule covering all text columns.
- Never suggest `regex` or `split`.

UI: after the template loads, show suggestions in the rules section with the label "Şablondan önerildi" and their reason. They start OFF. One click enables a suggestion, filling the existing rule controls; it does not replace a rule the user already set. An "Önerileri uygula" button enables them all.

Tests: one per decision above, including Turkish letters (`İSTANBUL` is upper, `İstanbul` is Title, `ıspanak` is lower), a numeric column (no case rule), and a date column via `numFmt`. Also an end-to-end test: the fixture template plus the messy file, with all suggestions enabled, produces the expected case and trimming in the output.

### B2. "Örnekle dene" button
On the start screen, add a button "Örnekle dene" that loads the two fixture files, so a visitor can try the app without their own files. Copy them at build time into `public/samples/` with a small script run by `npm run build`, or reference them through Vite's asset handling; do not keep two hand-copied versions. Use the same loading and error states as a manual upload. The CSP must still pass: files come from the same origin.

### B3. Finish
- `npm run check` passes.
- Update `README.md` and `NOTES.md`.
- Commit on `improve-2` and push the branch. Do NOT merge `improve-2` into `main`; it will be reviewed first.

## Final report
List: each step, the commands that proved it, the test names, the live CSP result, the branch and commit hashes, and anything unverified.
