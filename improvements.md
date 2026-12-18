# Improvements (round 2)

The app is live on Vercel. This round hardens it; no new features. The ground rules in `plan.md` still apply. Work on the current git branch and do not commit.

## 1. Prove "no data leaves the browser" with a Content Security Policy
Add a `headers` section to `vercel.json` for all paths:
- `Content-Security-Policy`: `default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' data: blob:; font-src 'self'; connect-src 'self'; worker-src 'self' blob:; object-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'`
- `X-Content-Type-Options: nosniff`, `Referrer-Policy: no-referrer`, `Permissions-Policy: camera=(), microphone=(), geolocation=()`

`connect-src 'self'` means the browser itself blocks any request to another server. Check the built app needs nothing the policy blocks: no inline scripts or styles, workers loaded from the same origin, download done through a `blob:` URL. If something is blocked, change the code; do not loosen the policy. Add a test that reads `vercel.json` and asserts `connect-src 'self'` is present, so the policy cannot be removed by accident.

## 2. Load ExcelJS only when it is needed
The main bundle is about 1.2 MB because ExcelJS is imported at startup. Load it with a dynamic `import()` the first time a file is chosen, so the first screen loads fast. Show the existing loading state while it loads. `src/core` keeps its static imports; only the UI entry changes. After the build, the main chunk must be under 300 kB, with ExcelJS in a separate chunk. Report both sizes.

## 3. Favicon
Add a simple SVG favicon in `public/favicon.svg` (a green spreadsheet grid with a check mark) and link it from `index.html`. This fixes the 404 for `/favicon.ico` in the console.

## 4. README
Rewrite `README.md` in Turkish, short:
- What it does, with the live link https://excel-duzeltici.vercel.app at the top.
- How privacy works: files are processed in the browser, and the CSP blocks requests to other servers.
- Stack: React, TypeScript, Vite, ExcelJS, Vitest, Vercel.
- How to run and test locally.
- Known limits, matching current behavior. A footer image that blocks moving rows now stops the export with an error; it no longer only warns.

## Finish
Run `npm run check`. Update `NOTES.md`. List what you changed and what you could not verify. You cannot see response headers locally, so say so.
