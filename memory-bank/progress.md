# Progress

## Completed
- 2026-12-20: Synced local `main` fast-forward to `b768933`
- 2026-12-20: Fixed the `Pro` field-list filter that hid next-year date columns (operator complaint about January 2027). The rule, set by the user, is now: current calendar month, the two months before it and all future dates. Verified on the real workbook `Weekly_supply-ALE.xlsx` (December 2026 shows `1 Oct 26` .. `11 Feb 27`, merge yields January 2027 rows)
- 2026-12-20: `README.md` live URL changed to `novocureport.vercel.app`; `AGENTS.md` records the decision to keep `memory-bank/` (no memgraph migration)
- 2026-12-20: Checked the digit-only date ambiguity on the real workbook: not present (0/428 headers, 0 lookup mismatches)
- 2026-12-20: Pushed `ace2491` to `main`; Vercel redeployed production. `novocureport.vercel.app` serves `main.9b3d50e4.js`, the same content hash as the locally verified build, and it contains the new filter
- 2026-12-20: Corrected the live URL to `novocureport.vercel.app` in README and memory (the "novocurereport" spelling returns 404)
- 2026-08-21: Added factual About navigation, current document metadata, and README hygiene without changing workbook logic.
- 2026-03-12: Added a UI-only `Pro` header filter so only current-year date columns are shown to the operator
- 2026-02-23: Local repo synced to latest remote (`f75ae12`) via fast-forward pull
- 2026-02-23: Verified current code includes:
  - deterministic date formatting helpers
  - `cell.w`-based header display fallback logic
  - expanded `getValueByDateKey` matching
  - "No matching data found" merge feedback alert
- 2026-02-23: Reviewed historical date-format commit chain (2024-11 through 2026-02)
- 2026-02-23: Initialized memory bank structure and AGENTS instructions
- 2026-02-23: Added runtime diagnostics for mapping and merge pipeline in `src/App.tsx`
- 2026-02-23: Identified SO balance key mismatch due to SheetJS-preserved header spaces (`יתרה לאספקה`) causing all rows to be filtered out
- 2026-02-23: Implemented whitespace-tolerant resolution for fixed hardcoded merge keys (without changing hardcoded workflow)
- 2026-03-12: Reworked `Qty-by-date` matching from ad hoc string variants to canonical date fingerprints
- 2026-03-12: Replaced `new Date(string)` sort usage for mapped/merged date labels with canonical sort values
- 2026-03-12: Verified local `npm run build` succeeds after the date-normalization changes
- 2026-03-12: Added sheet header metadata so mapped date labels come from actual Excel header cells, not only displayed header strings
- 2026-03-12: Confirmed that the production issue was real and the fix was validated against the correct workbook; only an intermediate side-effect check used an outdated test file

## In Progress
- ~~Prepare the validated fix for commit/push and deployment~~ (2026-12-20 correction: done on 2026-03-12, `e2753c6` and `e655fb0` are on `origin/main`)
- ~~2026-12-20 `Pro` future-year fix: committed and pushed to `main` (the user: always push without asking); production redeploy check pending~~ (done the same day: `ace2491` is live)

## Pending
- Confirm that the `Pro` field panel now hides pre-2026 date columns in the deployed UI (2026-12-20: the filter is active in production per the operator screenshot; superseded by the cutoff rule)
- Confirm the deployed Replit/site is running the fresh build (2026-12-20: production is now `novocureport.vercel.app`)
- After deploy: confirm that `novocureport.vercel.app` lists `1 Oct 26` .. `11 Feb 27` in the `Pro` panel (in December 2026). 2026-12-20: the live bundle was verified; confirmation from an operator in the UI is still pending
- Decide whether to add regression tests for date header matching variants and for the `Pro` filter around the year boundary
- Potentially refactor `src/App.tsx` helper functions into testable utilities

## Risks
- Recurring date regressions due to mixed formatting systems (Excel formatting vs JS formatting)
- Single-file architecture (`src/App.tsx`) increases accidental coupling during fixes
- Replit publish commits may obscure which code change actually fixed behavior
- Date logic tied to the calendar year breaks at year boundaries (2026-12-20 incident)
- Latent: digit-only date headers (for example `2/4/2026`) would make the `getValueByDateKey` fallback confuse D/M and M/D columns when a cell is empty. Not present in the current workbook

## Notes
- Local `npm run build` was run successfully in this session
- `node_modules` exists locally, so local build/run should be possible if needed
- 2026-12-20: `npm run build` OK (24 pre-existing ESLint warnings); `CI=true npm test` 1/1 passed
