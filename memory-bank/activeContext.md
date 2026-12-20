# Active Context

## Date
2026-03-12

## Current Session Goals
- Review recurrence of date-related merge mismatch
- Improve universality of date normalization for `Qty-by-date`
- Reduce reliance on exact string shape of date labels during matching and sorting

## What Was Done In This Session
- Added a UI-only filter for `Pro` sheet headers so operators see only current-year date columns plus non-date fields
- Reviewed the existing `Qty-by-date` normalization path in `src/App.tsx`
- Identified that previous matching was still based on handcrafted string variants and exact display-label shape
- Replaced narrow date normalization with canonical date fingerprints for both dragged labels and actual row keys
- Expanded matching to tolerate punctuation, multiple separators, Unicode spaces/NBSP, month token variants, 2-digit vs 4-digit years, and numeric Excel-serial-like date strings
- Replaced ambiguous `new Date(string)` sorting for mapped/merged dates with canonical date sort values
- Verified by local production build on 2026-03-12: build succeeds
- Observed a follow-up issue after the first hardening pass: March 26 reappeared, but April dates could still be mislabeled/missed
- Identified the deeper cause: `Qty-by-date` mapping still derived its canonical display date from the dragged header string, which can be ambiguous if Excel switches default header rendering (for example numeric month/day display)
- Added sheet header metadata so canonical mapped dates now come from the actual Excel header cell, using `cell.v`/serial date when available instead of guessing only from `cell.w`
- Updated mapped source-field resolution to prefer exact sheet metadata for dragged fields during merge
- Verified the current fix on the correct production-relevant workbook after a temporary detour through an outdated test file

## Key Findings (Date Issue)
- Old date columns from previous years in the `Pro` field list materially increase operator error risk during drag-and-drop mapping.
- Previous fixes solved exact known variants but still depended on a finite list of string rewrites.
- A single newly added date can still fail when its header formatting differs in punctuation, spacing, separator style, or year representation from previous dates.
- The robust approach is to canonicalize both sides of the comparison and match by canonical date identity, not by precomputed textual variants alone.
- Even canonical string matching is not enough for ambiguous numeric date headers like `4/2/2026`; the mapped date label must be derived from the underlying Excel cell value, not only from the displayed string.
- The production issue itself was real; the mistaken part was only a later verification pass that used an outdated workbook and briefly distorted the interpretation of side effects.

## Current Code Anchors
- `src/App.tsx` `shouldDisplayHeaderForSheet` (UI filtering of visible sheet headers)
- `src/App.tsx` `getValueByDateKey` (robust date-key matching)
- `src/App.tsx` `getCellDisplayValue` (prefers `cell.w`)
- `src/App.tsx` `getSheetHeaders` / `filterAndFormatHeaders` (header display generation)
- `src/App.tsx` `mergeTables` no-match alert path
- `src/App.tsx` `buildDateFingerprints` (canonical date fingerprints for label/key matching)
- `src/App.tsx` `getDateSortValue` (stable date ordering without locale-dependent string parsing)
- `src/App.tsx` `getNormalizedDateFromHeaderCell` / `getSheetHeaderDetails` (canonical header-date metadata from actual Excel cells)

## Open Questions
- Does the problematic workbook use one of the newly covered variants (comma, slash, dot, NBSP, 4-digit year, numeric-like date label)?
- Should old debug logs remain in deployed code, or be reduced after confirming the fix on Replit?
- After switching mapped date normalization to header-cell metadata, can debug logs now be reduced or removed?

## Next Recommended Actions
1. Verify in the UI that `Pro` now shows only 2026 date columns
2. Commit and push the validated fix
3. Redeploy the fresh production build to Replit/site

## 2026-08-21 Published-App Hygiene
- Added a hash-routed About view; it mounts instead of the workbook tool while active.

## 2026-12-20 Session: Pro next-year date columns hidden
- Complaint (operator, production app at `novocureport.vercel.app`): the `Pro` field list ends at `PL: 31 Dec 26`; the January-February 2027 columns cannot be dragged into "Qty by date".
- Root cause (verified on the real workbook `Weekly_supply-ALE.xlsx`): `shouldDisplayHeaderForSheet` keeps only `year === currentYear`. It was meant to hide previous years but also hides future years. It passed in March because the sheet had no next-year columns yet.
- Rule set by the user: show the current calendar month, the two months before it and all future dates, and hide everything older (December: Oct, Nov, Dec + future; January: Nov, Dec, Jan + future). A first variant earlier the same day (`min(1 Jan, today - 90 days)`) was replaced before commit.
- Correction to the 2026-03-12 "Next Recommended Actions": items 2-3 were done. Commits `e2753c6` and `e655fb0` are on `origin/main`, and the deployed app shows the year filter in effect.

### Done (2026-12-20, committed and pushed to `main`; the user wants every change pushed without asking)
- `src/App.tsx`: replaced `getDateYear` + `year === currentYear` with the cutoff "1st day of (current month - 2)" (`PRO_HEADER_VISIBLE_PAST_MONTHS = 2`, `getProHeaderCutoff`, `shouldDisplayHeaderForSheet`).
- Verified on the real workbook with a headless harness that runs the App.tsx functions verbatim (sheet selection, header filter, drop, merge):
  - today 2026-12-20: `1 Oct 26` .. `11 Feb 27` shown (2026 14/53, 2027 6/6). Before the fix 2027 was 0/6.
  - merge with 3 Dec 26 .. 11 Feb 27 mapped: 49 rows, including `14 Jan 27` (4) and `28 Jan 27` (2). Before the fix the operator could map only up to 31 Dec 26: 43 rows.
  - simulated 2026-11-30: from `3 Sep 26`; 2026-12-01: from `1 Oct 26`; 2027-01-04: from `5 Nov 26` (October hidden).
- `npm run build` succeeds (24 pre-existing ESLint warnings, none in the changed code). `CI=true npm test` passes.
- `README.md`: live URL changed to `novocureport.vercel.app`. `AGENTS.md`: keep `memory-bank/`, no memgraph migration (user decision: the project will be retired soon).

### Findings
- The digit-only date ambiguity in the `getValueByDateKey` fallback (`2/4/2026` vs `4/2/2026` match each other because both D/M and M/D readings are fingerprinted) does not affect the current workbook: 0 of 428 `Pro` date headers are digit-only, and 156,648 row x date-column lookups equal the cell values. It is a latent risk only if header formatting changes to digits. Earlier session text calling this "observed in production" overstated the memory: the 2026-03-12 notes give it as a likely cause, not an observation.
- `PR: 11 Feb 27` is hidden in Excel but will appear in the app list, because the app never reads Excel column visibility.

### Next Recommended Actions
1. ~~Confirm that `novocureport.vercel.app` redeploys from the push~~. Done 2026-12-20: `ace2491` is live (`main.9b3d50e4.js`, the same hash as the verified local build).
2. Ask an operator to confirm that the `Pro` panel shows `1 Oct 26` .. `11 Feb 27` (in December 2026), including `PR: 11 Feb 27`, which is hidden in Excel.
3. Use `novocureport.vercel.app` (no "re"); `novocurereport.vercel.app` is a 404.
