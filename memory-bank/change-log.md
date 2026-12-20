# Change Log (Memory Bank)

## 2026-08-21 (published-app hygiene)
- Added a native `#about` entry shell and static About view; the workbook app is mounted only for the tool view.
- Renamed package metadata to `report_app`, updated the document title, and replaced README rhetoric with the implemented workflow and verified live URL.

## 2026-02-23 (local session)
- Ran `git pull --ff-only` and synced local `main` from `df777e3` to `f75ae12`.
- Pulled commits included:
  - `d06f551` Improve date handling and add merge feedback to the reporting tool
  - `b327e33` Improve date matching and handling for uploaded files
  - `2b29402` Published your App
  - `a825460` Published your App
  - `f75ae12` Published your App
- Verified current code in `src/App.tsx` now:
  - uses deterministic date formatting (`formatDateDeterministic`, `excelSerialToDate`)
  - prefers `cell.w` via `getCellDisplayValue` for header labels
  - expands `getValueByDateKey` matching variants
  - alerts when merge produces zero matching rows
- Added runtime diagnostics in `src/App.tsx` for:
  - `[sheetSelection]` (header row index, parsed rows, first row keys)
  - `[mapping]` (field mapping assignments and state snapshots)
  - `[merge] start` and `[merge] diagnostics` (counters and sample failures)
- User-provided console logs showed:
  - `Merge` handler executes successfully (button click issue was symptom masking empty result)
  - SO `balance` samples are `undefined` in diagnostics
  - right sheet keys include spaced variant of balance header (`" יתרה לאספקה           "`)
- Applied minimal fix in `src/App.tsx`:
  - keep hardcoded logical field names
  - resolve actual SheetJS row keys by whitespace-normalized header matching (`resolveHeaderKey`)
  - use resolved keys for `ALE PN`, `מקט`, `יתרה לאספקה`, `תאריך מובטח` during merge

## Historical Date-Related Commit Notes

### 2025-08-19 `df777e3` Adjusted error of reading date-month from cells
- Replaced direct normalized key lookup with `getValueByDateKey(row, qtyField)`.
- Expanded `normalizeDate` and added alternative matching for `Sep/Sept` and day leading zero.
- Limitation: still a partial fix because UI header labels and SheetJS row keys could be generated differently.

### 2024-12-03 `f4741e8` Improved dates visible and format
- Focused on exported Excel formatting for `Delivery-Requested` / `Delivery-Expected`.
- Converted string fields to `Date` objects and applied ExcelJS `numFmt`.
- Also adjusted date mapping normalization in drop handling.

### 2024-12-03 `0269481` Improved dates visible and format
- Largely rolled back/simplified parts of `f4741e8` export-date conversion.
- Reverted explicit ExcelJS date column formatting and `new Date(...)` conversion for exported rows.
- Kept improvements around mapped date normalization in field drop logic.

### 2024-11-17 `792634f` Dates formatted
- Introduced `toLocaleDateString('en-GB', ...)` formatting for `Delivery-Requested` converted from Excel serial.
- This improved display but introduced dependency on browser locale/ICU behavior for generated date strings.

### 2024-11-17 `346c079` Working version with not date format in 1 column
- Temporarily removed `formatDate` usage for `Delivery-Requested` in merged rows (raw value passed through).
- Indicates active instability around date formatting during early merge implementation.

### 2024-11-17 `d909512` Splitted dates, without balance
- Major merge logic restructuring introducing per-date row splitting behavior.
- Early stage of date-column merge behavior before later formatting/matching stabilizations.

## 2026-02-23 (memory infrastructure)
- Added project-level `AGENTS.md` with rules for maintaining memory bank.
- Initialized `memory-bank/` with 7 markdown files (Cline-style + change log).

## 2026-03-12 (date normalization hardening)
- Reviewed recurrence where merge worked overall but exactly one newly added date column failed to attach data.
- Determined the remaining weakness was the `Qty-by-date` matcher in `src/App.tsx`: it still relied on a finite set of textual rewrites (`Sep/Sept`, zero-padding, simple punctuation variants).
- Added canonical date helpers in `src/App.tsx`:
  - `buildDateFingerprints`
  - `getPreferredDateLabel`
  - `getDateSortValue`
- Updated `normalizeDate` to produce a canonical preferred label via parsed date identity.
- Updated `getValueByDateKey` to compare canonical fingerprints for the dragged label and actual row keys, rather than only checking a manually generated string candidate list.
- Updated mapped/merged date sorting to use canonical date sort values instead of `new Date(string)`.
- Verified on 2026-03-12 that `npm run build` succeeds locally after the change.
- Follow-up observation during the same session: restoring a missing March date surfaced a second weakness where April dates could still disappear if Excel changed header display to ambiguous numeric month/day strings.
- Added sheet header metadata and cell-based normalization so `Qty-by-date` mapping now prefers canonical date derived from the actual header cell (`cell.v` / serial date) instead of only parsing the visible header text.
- Updated merge field-key resolution to consult sheet metadata for mapped source fields before falling back to string splitting.
- Clarification recorded later the same day: the production alarm was not false. The confusion came from validating side effects against an outdated workbook while the actual production failure had been genuine.

## 2026-03-12 (Pro UI cleanup)
- Added a UI-only filter for the `Pro` sheet field list so only current-year date columns are displayed to the operator.
- Historical date columns from previous years remain in parsed data but are hidden from drag-and-drop selection to reduce mapping mistakes.
- Verified local `npm run build` succeeds after the header-visibility change.

## 2026-12-20 (git pull)
- Ran `git fetch` and `git pull --ff-only`: local `main` moved from `e655fb0` to `b768933`.
- Pulled commits: `8f9cde2` Published your App, `f363d25` README refresh, `422b2a8` About page + README + memory-bank notes, `b768933` App.test.tsx baseline (heading test). None of them touched `src/App.tsx`.

## 2026-12-20 (Pro future-year columns fix)
- Root cause of the operator complaint (January-February 2027 columns missing from the `Pro` field list): `shouldDisplayHeaderForSheet` from `e655fb0` kept only `year === currentYear`. That previous fix was partial because it was validated in March, when the sheet had no next-year columns. The defect appeared once 2027 columns were added in Q4. It would also have hidden all of December on 1 January.
- Change in `src/App.tsx` (rule set by the user): a `Pro` date header is shown if its date >= the 1st day of (current month - 2), i.e. the current month, the two months before it and all future dates (`PRO_HEADER_VISIBLE_PAST_MONTHS = 2`, `getProHeaderCutoff`). A first variant earlier the same day (`min(1 Jan, today - 90 days)`) was replaced before commit. Removed the now-unused `getDateYear`. The merge and matching logic is untouched.
- Verified on the real workbook `Weekly_supply-ALE.xlsx` (Pro/SO): on 2026-12-20 `1 Oct 26` .. `11 Feb 27` are shown (2027 6/6, previously 0/6), and the merge produces January 2027 rows (49 rows vs 43). Simulated dates: 2026-11-30 shows from `3 Sep 26`, 2026-12-01 from `1 Oct 26`, 2027-01-04 from `5 Nov 26`. `npm run build` OK; `CI=true npm test` 1/1 passed.
- `README.md`: live URL changed from `alereport.replit.app` to `novocureport.vercel.app` (production per the user). `AGENTS.md`: recorded the decision to keep `memory-bank/` (no memgraph migration).
- Not changed: digit-only header ambiguity in the `getValueByDateKey` fallback. Checked absent from the real workbook (0/428 headers, 0 lookup mismatches).

## 2026-12-20 (push and deploy)
- Pushed `ace2491` "Show recent and future Pro date columns" to `origin/main`. The user's standing rule: always commit and push without asking (recorded in `AGENTS.md`).
- The Vercel GitHub integration redeployed production: `novocureport.vercel.app` now serves `main.9b3d50e4.js`, the same content hash as the locally verified `npm run build`, and the bundle contains the new cutoff logic.
- Corrected the live URL: the working host is `novocureport.vercel.app`. `novocurereport.vercel.app` (written into README and memory earlier the same day) returns 404 `DEPLOYMENT_NOT_FOUND`, and `alereport.replit.app` returns 404.
