# Growth OS (Google Apps Script)

This project is a Google Apps Script (GAS) bound script managed locally with `clasp`.

## Run workflow (VS Code)

You cannot run GAS code directly like a Node.js app because it depends on GAS globals (`SpreadsheetApp`, `HtmlService`, etc.).

Use this workflow instead:

1. Install dependencies
```bash
npm install
```
2. Login to Google (first time)
```bash
npm run gas:login
```
3. Push local code to Apps Script
```bash
npm run gas:push
```
4. Open the Apps Script project
```bash
npm run gas:open
```
5. Open the linked Google Sheet and reload it, then use menu `🎬 Growth OS`

## VS Code Tasks

Open Command Palette -> `Tasks: Run Task`, then choose:
- `GAS: Push`
- `GAS: Pull`
- `GAS: Status`
- `GAS: Open Script`
- `GAS: Logs (Watch)`

## Code Structure (After Refactor)

The project is still a single GAS app, but the code is now split into domain files for maintainability:

- `code.js`: core app constants, menu wiring, shared helpers, validation
- `setup_domain.js`: setup/reset + sheet schema initialization
- `sheet_theme.js`: sheet UI theme/styling + auto-heal row formatting
- `weekly_domain.js`: weekly review aggregation + sidebar weekly API response sanitization
- `dashboard_domain.js`: dashboard sheet builder + dashboard card/table rendering helpers
- `kpi_sidebar_api.js`: KPI sidebar stats + KPI autofill APIs
- `kpi_studio_domain.js`: KPI_Daily Studio UI upgrade/layout builder
- `user_guide_domain.js`: User Guide sheet builder
- `operating_manual_build.js`: Operating Manual sheet builder / UI rendering
- `operating_manual_sync.js`: Operating Manual sync, rollover, meta state, and logging
- `p2_runtime.js`: performance/runtime helpers (header-aware table read, `onEdit` guards)
- `perf_observability.js`: optional runtime profiling/logging for heavy menu/API flows (`Perf_Log` when enabled)

Notes:
- GAS loads all `.js` files into the same global scope, so function names must stay unique.
- When adding new features, prefer placing them in the relevant domain file instead of growing `code.js`.
- Enable profiling logs by setting `Settings -> perf_log_enabled = yes` (creates/uses sheet `Perf_Log` lazily).

## First run in Google Sheets

- Run `Setup / Reset` from the custom menu, or run `setupReset()` in Apps Script editor.
- Then use `Build Dashboard Sheet` (or open `Dashboard` tab if it already exists).

## Sprint A UAT (5-minute check)

1. Reload Google Sheet and open menu `🎬 Growth OS`
2. Confirm menu is grouped into:
   - `Daily / Weekly`
   - `Admin / Setup`
   - `Reference`
3. Open `Open Sidebar (Daily)` and verify the first tab is `Home`
4. In `Home` tab, test quick actions:
   - `Open Dashboard`
   - `Weekly Review`
   - `Build Dashboard`
   - `Open Settings`
5. Confirm `Weekly Review` quick action shows toast feedback (success or error)
6. Confirm admin actions are clearly labeled (e.g. `Admin`, `One-time`)

## Sprint B UAT (Settings Form)

1. Open Sidebar -> `Settings` tab
2. Confirm fields are prefilled from sheet `Settings`:
   - `Timezone`
   - `Podcast target / week`
   - `Empathy target / week`
   - `Default platforms`
3. Change targets and click `Save Settings`
4. Confirm success toast appears and sheet `Settings` values are updated
5. Enter invalid value (e.g. empty timezone) and confirm error toast appears
6. Click `Reload` and confirm form reloads current values from sheet

## Sprint C UAT (UX Polish)

1. Open Sidebar and confirm tabs show usage badges (`Daily`, `Weekly`, `Admin`)
2. Confirm wording is consistent:
   - `Build / Update Weekly Review`
   - `Build Dashboard Sheet`
3. In `Settings` tab, confirm admin area is visually separated and `Setup / Reset (Admin)` is clearly labeled
4. In `Home` tab, verify quick action labels match menu wording closely
5. Test on narrow sidebar width (or smaller zoom) and confirm layout still works (badges may hide on very narrow width)

## UX-16 UAT (Home Status)

1. Open Sidebar -> `Home`
2. Confirm status block shows:
   - `KPI hôm nay` (`Done` or `Pending`)
   - `Weekly Review tuần này` (`Done` or `Pending`)
3. Log KPI for today from `Daily KPI` tab -> confirm `KPI hôm nay` changes to `Done` without reloading sidebar
4. Run `Build / Update Weekly Review` (from `Home` or `Weekly Review` tab) -> confirm weekly status changes to `Done`

## Round 2 - Sprint A UAT (Basic / Advanced Mode)

1. Open Sidebar and confirm mode bar shows `Basic` (default)
2. In `Video Log` tab (Basic mode), confirm only core fields are visible (advanced metrics hidden)
3. In `Daily KPI` tab (Basic mode), confirm quick-log fields are visible first and advanced metrics are hidden
4. Switch to `Advanced` mode and confirm hidden fields appear in both `Video Log` and `Daily KPI`
5. Switch back to `Basic` mode and confirm entered values are preserved (not reset)
6. Test save in both modes:
   - `Add Video`
   - `Log KPI`
   and confirm both actions still work

## Round 2 - Sprint B UAT (Home Progress + CTA)

1. Open Sidebar -> `Home`
2. Click `Refresh` in `Today Status` and confirm status/progress/checklist reloads
3. Confirm `This Week Progress` shows:
   - Posts vs target
   - Podcast vs target
   - Empathy vs target
4. Confirm `Main Workflow Checklist` shows 3 items:
   - Log video hôm nay
   - Log KPI hôm nay
   - Build Weekly Review tuần này
5. Confirm `Next Action` CTA changes based on status:
   - no video today -> `Go to Video Log`
   - video yes, KPI no -> `Go to Daily KPI`
   - weekly not built -> `Build Weekly Review`
6. Add one video today / log KPI / build weekly and confirm Home updates without reloading sidebar

## Round 2 - Sprint C UAT (Copy / Toast / Micro-help)

1. Open Sidebar and check `Home` tab shows `Main Sheets You’ll Use` hint (Main vs Advanced/Optional)
2. In `Video Log` (Advanced mode), confirm micro-help text explains `Avg watch` and `Retention 1–3s`
3. In `Daily KPI` (Advanced mode), confirm micro-help explains Autofill behavior from `Videos`
4. In `Weekly Review`, confirm guidance text clearly distinguishes auto-updated metrics vs manual text fields
5. Trigger actions (`Add Video`, `Log KPI`, `Build Weekly Review`, `Open Sheet`) and confirm toast style/format is consistent (`success/error/info`)
6. Run `Upgrade KPI_Daily (Studio UI)` and confirm sheet shows stronger warnings for INPUT ZONE vs DATABASE ZONE

## Round 2 - Sprint D UAT (Tabs Priority + Dashboard Freshness)

1. Open Sidebar and confirm core tabs (`Home`, `Video Log`, `Daily KPI`, `Weekly Review`) look visually more prominent than support tabs (`Quick Add`, `Settings`)
2. In `Home`, confirm `Dashboard Freshness` section appears
3. Before building dashboard (or after a different-week build), confirm freshness shows `Pending`/stale messaging
4. Click `Build Dashboard Sheet` from Home and confirm:
   - success toast appears
   - Home refreshes automatically
   - `Dashboard Freshness` changes to current-week/done state
5. Confirm `Next Action` CTA prioritizes dashboard rebuild when Weekly Review is done but dashboard is stale
