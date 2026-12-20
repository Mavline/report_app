# Tech Context

## Stack
- React 18 + TypeScript
- Create React App (via `react-app-rewired`)
- SheetJS (`xlsx`) for reading workbook/sheets
- ExcelJS for export generation
- Radix UI + Tailwind utility usage

## Key Files
- `src/App.tsx` (main business logic, date parsing/matching, merge, export)
- `src/components/ui/*` (UI primitives)
- `package.json` (scripts/dependencies)
- `.replit` / `replit.md` (Replit deployment/runtime metadata)

## Commands
- `npm start`
- `npm run build`
- `npm test`

## Repository / Branch
- Remote: `origin https://github.com/Mavline/report_app.git`
- Main branch: `main`

## Current Local State (after sync on 2026-02-23)
- Pulled `origin/main` fast-forward from `df777e3` to `f75ae12`
- Recent commits include date fixes and Replit publish commits
- 2026-12-20: synced fast-forward to `b768933`

## Deployment (observed 2026-12-20)
- Current production: `https://novocureport.vercel.app` (Vercel project `novocureport`; HTTP 200 checked on 2026-12-20). `README.md` was updated to it on 2026-12-20; before that it listed `alereport.replit.app`, which now returns 404.
- Spelling trap: `novocurereport.vercel.app` (with "re") returns 404 `DEPLOYMENT_NOT_FOUND`. On 2026-12-20 it was first written into README and memory by mistake and corrected the same day.
- Deploys: the Vercel GitHub integration builds pushes to `main`. Commit `ace2491` got a `Vercel` commit status on 2026-12-20; older commits have none, so the integration is recent. The repo has no `vercel.json` (Vercel defaults for Create React App).

## Real Workbook Facts (`Weekly_supply-ALE.xlsx`, file dated 2026-12-15)
- Sheets: `2026`, `Pro`, `T-NVC`, `Shipment`, `SO`, `pivot_SO&FG+WIP`, `YR`. The merge uses `Pro` (left) and `SO` (right).
- `Pro`: header row is Excel row 7, 455 header fields, 428 weekly date columns (2018 to 11 Feb 2027), 366 data rows.
- Date headers are numeric Excel dates; SheetJS renders them as `d Mmm yy` (for example `7 Jan 27`). None are digit-only like `2/4/2026`.

## Important Libraries / Behaviors
- SheetJS `sheet_to_json` header behavior can depend on cell formatted text (`cell.w`)
- Excel serial date conversion must avoid local timezone side effects
- ExcelJS export date formatting can be brittle if string dates are converted to `Date` inconsistently

