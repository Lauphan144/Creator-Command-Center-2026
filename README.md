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

## WebApp-MVP Sprint A UAT (Shell + Headless Admin APIs)

1. `clasp push`
2. Deploy Apps Script as Web App (test deployment is fine)
3. Open Web App URL and confirm `Growth OS Web App (MVP Shell)` loads
4. Click `Reload Bootstrap` and confirm spreadsheet/app metadata appears
5. Test links:
   - `Open Spreadsheet`
   - `Open Dashboard Sheet`
6. Test headless admin buttons (one by one) and confirm success toast JSON:
   - `Build Dashboard Sheet`
   - `Apply Theme`
   - `Upgrade KPI_Daily Studio`
   - `Build User Guide`
   - `Build Operating Manual`
   - `Sync Operating Manual`
7. Test `Setup / Reset (Safe Backup)` with confirm dialog and verify backup behavior still works
8. Confirm Google Sheet + Sidebar flow still works (backward compatibility)

## WebApp-MVP Sprint B UAT (Core Flows in Web App)

1. Open Web App URL and confirm tabs exist:
   - `Home`, `Quick Add`, `Video Log`, `Daily KPI`, `Weekly Review`, `Settings`, `Admin Tools`
2. `Home` tab:
   - status/progress/checklist/CTA loads
   - `Open Dashboard Sheet` / `Open Settings Sheet` open correct sheet URLs
   - `Build / Update Weekly Review` and `Build Dashboard Sheet` work from Home
3. `Quick Add`:
   - add 1 idea successfully
4. `Video Log`:
   - add 1 video successfully
   - Home status refreshes (`Video hôm nay`)
5. `Daily KPI`:
   - autofill by date works
   - `Log KPI` works
   - KPI stats panel loads
   - Home status refreshes (`KPI hôm nay`)
6. `Weekly Review`:
   - `Build / Update Weekly Review` works
   - `Open Weekly_Review Sheet` opens correct sheet URL
7. `Settings`:
   - load current settings
   - save basic settings works
8. `Admin Tools`:
   - headless buttons still work inside the same Web App
9. Backward compatibility:
   - Google Sheets + Sidebar vẫn hoạt động bình thường sau khi thêm Web App

## WebApp-MVP Sprint C UAT (UI Polish + Admin Gating)

1. Open Web App on desktop and mobile-width viewport
2. Confirm tabs remain usable on narrow width (scroll horizontally if needed)
3. Confirm `Admin Tools` tab appears in locked style by default
4. Try opening `Admin Tools` while locked:
   - app redirects/keeps user out of admin panel
   - shows guidance toast to unlock in `Settings`
5. In `Settings`, use `Unlock Admin Tools`
   - confirm admin status text updates
   - admin tab unlocks visually
6. Open `Admin Tools` and run one headless action successfully
7. Click `Lock Admin Tools` (from Settings or Admin panel)
   - confirm admin actions are blocked again
8. Reload Web App and confirm lock/unlock state persists on same browser (UI localStorage)

## WebApp-MVP Sprint D UAT (Policy-Aware Admin Gating)

1. Add (or verify) key in sheet `Settings`:
   - `admin_allowed_emails`
   - value = comma-separated email list (optional)
2. Case A - no policy (`admin_allowed_emails` empty):
   - Web App should keep manual unlock behavior from Sprint C
3. Case B - policy configured and current user email is allowed:
   - Web App bootstrap shows `Admin policy: allowed`
   - Admin Tools appears unlocked by policy (no manual unlock required)
4. Case C - policy configured and current user email is NOT allowed:
   - Web App bootstrap shows `Admin policy: denied`
   - Admin Tools stays locked and admin actions are blocked even if clicking unlock
5. Case D - policy configured but email unavailable in deployment mode:
   - Web App shows `unknown_user`
   - manual unlock may remain available (UI-only fallback), but admin APIs are expected to fail closed at backend
6. Mobile check:
   - tabs can still be used via horizontal scroll on narrow width
   - top bar remains visible (sticky) while scrolling

## WebApp-MVP Sprint E UAT (Backend Admin Auth + Mobile Action Bars)

1. Configure `admin_allowed_emails` in `Settings` with an email that is NOT the current Web App user
2. Open Web App and verify:
   - `Admin policy: denied` in bootstrap summary
   - Admin tab remains blocked
   - Admin actions cannot run (backend rejects)
3. Remove policy (or set empty `admin_allowed_emails`) and verify:
   - Manual unlock works again
   - Admin actions run normally
4. (Optional) If deployment mode hides active user email:
   - `unknown_user` mode appears
   - UI may unlock, but admin action should fail with backend auth error
5. Mobile/narrow viewport:
   - Form action rows in `Quick Add`, `Video Log`, `Daily KPI`, `Weekly Review`, `Settings` stay visible as sticky action bars while scrolling

## WebApp-MVP Sprint F UAT (Shared UI Helpers Extraction)

1. `clasp push` and reload both:
   - Google Sheets sidebar (`Open Sidebar`)
   - Web App URL
2. Sidebar smoke test:
   - `Add Video`, `Log KPI`, `Build / Update Weekly Review`, `Save Settings`
   - confirm toast/busy states still work normally
3. Web App smoke test:
   - `Home` quick actions
   - `Add Video`, `Log KPI`, `Build / Update Weekly Review`
   - one `Admin Tool` action (if unlocked/allowed)
   - confirm toast/busy states still work normally
4. Regression check:
   - no `ReferenceError` in UI interactions related to `safeText`, `toast*`, `startBusy/endBusy`
5. Optional maintainability check:
   - verify helper functions now live in shared file `UiSharedClientHelpers.html`

## Big UI Update v1 - Decisions Locked (BA/Owner)

1. UI language: `VN-first`
2. Density: `Comfortable`
3. Dashboard v1 scope: `Cards + Tables` (no charts yet)
4. Videos/KPI v1 scope: `Read-only list pages` (edit later)
5. Admin visibility (v1): `Show locked/gated state` (do not hide completely)
6. Bootstrap source (v1): `CDN`
7. Web App role in product: `Primary UI`; Google Sheet remains backend + fallback
8. Visual concept: `Option A - Studio Ops` (Bootstrap 5 + custom dark premium theme)

## Sprint UI-v1-A UAT (Foundation + Bootstrap Shell + Modularization)

1. `clasp push` and redeploy/reload Web App
2. Confirm Web App loads with new `Studio Ops` shell:
   - left navigation rail on desktop
   - sticky top bar
   - mobile horizontal tab strip
3. Confirm tab switching still works for all panels:
   - `Home`, `Quick Add`, `Video Log`, `Daily KPI`, `Weekly Review`, `Settings`, `Admin Tools`
4. Confirm `Admin Tools` lock state updates correctly on both:
   - desktop nav tab
   - mobile nav tab
5. Smoke test core actions (no regression):
   - `Add Video`
   - `Log KPI`
   - `Build / Update Weekly Review`
   - `Save Settings`
6. Confirm Web App still shows bootstrap metadata and can open sheet links
7. Optional code review check:
   - `WebApp.html` now includes `webapp_ui_bootstrap.html` and `webapp_shell_header.html`

## Sprint UI-v1-B UAT (Web Dashboard Summary Page - Read Only)

1. `clasp push` and reload/redeploy Web App
2. Open tab `Dashboard` in Web App
3. Confirm page shows:
   - summary cards (`Posts`, `Views`, `Revenue`, `Deep Work`, `Breaches`, `Target Progress`)
   - `Top Videos This Week` table
   - `Weekly Trend (KPI_Daily)` table
4. Click `Refresh Summary`
   - confirm loading/busy state on button
   - confirm success toast
5. Compare a few numbers with:
   - `Dashboard` sheet (if already built)
   - or `Videos` / `KPI_Daily` source rows for the current week
6. Click `Build Dashboard Sheet`
   - confirm action succeeds (if admin allowed/unlocked)
   - confirm dashboard web summary refreshes afterward
7. Regression check:
   - Home tab still works
   - Video/KPI/Weekly/Settings flows still run

## Sprint UI-v1-C UAT (Videos Page - Read Only + Filter + Paging)

1. `clasp push` and reload/redeploy Web App
2. Open tab `Videos`
3. Confirm page shows:
   - filter toolbar (`date`, `channel`, `platform`, `search`, `sort`, `page size`)
   - stats/meta chips
   - videos table
   - pagination controls (`Prev/Next`)
4. Click `Refresh`
   - confirm button busy state and success toast
5. Filter tests:
   - `Channel = Podcast`
   - `Platform = TikTok`
   - date range (last 7 days default)
   - search by a keyword in title
   - confirm table + row count update
6. Sort tests:
   - sort by `Views desc/asc`
   - sort by `Date`
7. Pagination tests:
   - set page size = 10 (if enough rows)
   - use `Prev/Next`
   - confirm page info updates correctly
8. Quick action tests:
   - `Open Videos Sheet`
   - `Go to Video Log`
9. Regression check:
   - `Video Log` add still works
   - `Dashboard` tab still loads summary

## Sprint UI-v1-D UAT (Daily KPI History - Read Only + Insights)

1. `clasp push` and reload/redeploy Web App
2. Open tab `Daily KPI`
3. Confirm tab now includes:
   - existing KPI form + stats/presets (top)
   - new `KPI History (Read-only)` section (below)
4. In KPI History section, confirm:
   - filter toolbar (`date`, `breach only`, `sort`, `page size`)
   - summary chips (logs, deep work, breaches, views, revenue, avg retention)
   - history table
   - pagination controls
5. Click `Refresh`:
   - button busy state works
   - success toast appears
6. Filter tests:
   - `Breach Only = Yes`
   - date range (default last 14 days)
   - sort by `Deep Work` / `Views`
7. Pagination tests (if enough rows):
   - page size 10
   - `Prev/Next`
8. Log a new KPI using form above:
   - confirm normal KPI save flow still works
   - KPI History refreshes (new row appears in current filter/date range)
9. Regression check:
   - `KPI Stats` + `Autofill from Videos` still work
   - Home status still updates after `Log KPI`

## Sprint UI-v1-E UAT (Weekly Summary + Hash Routing + Polish)

1. `clasp push` and reload/redeploy Web App
2. Open tab `Weekly Review`
3. Confirm page now shows `Weekly Summary (Current Week)` panel with:
   - meta chips (week key/date range/built status)
   - summary cards
   - text previews (`Wins`, `Problems`, `Next Actions`)
4. Click `Refresh` in Weekly Summary panel:
   - button busy state works
   - success toast appears
5. Test `Build / Update Weekly Review`:
   - action succeeds as before
   - Weekly Summary refreshes afterward
6. Edit text fields (`wins/problems/next_actions`) directly in sheet `Weekly_Review`, then come back and click `Refresh`:
   - preview text updates in Web App
7. Hash routing tests:
   - open URL with `#dashboard`, `#videos`, `#review`
   - correct tab/panel opens on load
   - clicking tabs updates URL hash
8. Regression checks:
   - `Home`, `Dashboard`, `Videos`, `Daily KPI`, `Settings`, `Admin Tools` still work

## v1 Polish Pass UAT (Toast Namespace + State Helpers + VN-first Copy)

1. `clasp push`, reload:
   - Web App
   - Sidebar (Google Sheet)
2. Toast regression:
   - Trigger success/error/info toast in both Web App and Sidebar
   - Confirm toast always visible (no Bootstrap `.toast` collision)
3. Dashboard page:
   - Click `Làm mới Summary`
   - confirm success toast appears
   - if API error occurs (or temporary break), top videos / trend table shows error state row
4. Videos page:
   - Click `Làm mới`
   - confirm busy text and success toast VN-first
   - confirm filter/paging still works
5. Daily KPI tab:
   - KPI History `Làm mới` works
   - success/error toast hiển thị đúng
6. Home CTA copy:
   - `Mở Video Log` / `Mở Daily KPI` appears when status pending
7. Sidebar regression:
   - `Add Video`, `Log KPI`, `Build / Update Weekly Review` still show toast normally

## Quick Add + Recent Ideas List UAT

1. `clasp push` and reload/redeploy Web App
2. Open tab `Quick Add`
3. Confirm new section `Recent Ideas` appears below form:
   - filter toolbar (`Channel`, `Status`, `Search`, `Page Size`)
   - ideas table
   - pagination
4. Add a new idea using `Quick Add` form
   - success toast appears
   - `Recent Ideas` auto-refreshes and shows new row (usually page 1)
5. Test filters:
   - `Channel`
   - `Status`
   - `Search` by topic/hook/tag
6. Test `Làm mới`, `Prev/Next`, `Mở Ideas Sheet`
7. Regression check:
   - Existing `Quick Add` behavior still works

## Ideas Inline Status Update UAT

1. `clasp push` and reload/redeploy Web App
2. Open tab `Ideas`
3. In the ideas table, change `Status` directly from dropdown (e.g. `backlog` -> `scripted`)
4. Confirm:
   - dropdown is temporarily disabled while saving
   - success toast appears
   - dropdown remains at new status after save
5. Open sheet `Ideas` and verify the same row (`idea_id`) has updated `status`
6. Try changing to another status (`posted` / `dropped`) to confirm repeat updates work
7. Regression check:
   - `Thêm Idea mới` modal still adds item and list auto-refreshes
   - Ideas filters/paging still work

## Content Module - Sprint C1 (Backend) UAT

### Script Properties (required)
1. Open Apps Script -> `Project Settings` -> `Script properties`
2. Add key:
   - `YOUTUBE_API_KEY` = `<your_youtube_data_api_v3_key>`

### Backend checks
1. `clasp push`
2. Run `🎬 Growth OS -> Setup / Reset (Admin, Safe Backup)` (or `apiSetupResetSafe`) and confirm sheet `Content` is created
3. In Apps Script editor, test `apiYoutubeVideoPreview("https://www.youtube.com/watch?v=<videoId>")`
   - returns title/channel/published_at/views/thumbnail_url
4. Test `apiAddContentFromYoutube({ youtube_url: "https://youtu.be/<videoId>" })`
   - returns `{ mode: "created" }`
   - row appended into `Content`
5. Run same add API again with same video URL
   - returns `{ mode: "duplicate" }`
   - no duplicate row created
6. Test `apiListContentPage({ page: 1, pageSize: 10 })`
   - returns paged items from sheet `Content`
7. Error cases:
   - invalid URL => clear validation error
   - missing `YOUTUBE_API_KEY` => clear config error

## Content Module - Sprint C2 (Web UI) UAT

1. `clasp push`, reload/redeploy Web App
2. Open tab `Content`
3. Confirm UI appears:
   - list-first table
   - filters (`Status`, `Search`, `Page Size`)
   - buttons `Thêm Video`, `Làm mới`, `Mở Content Sheet`
4. Click `Thêm Video`
   - modal opens
5. Paste a valid YouTube URL and click `Fetch Info`
   - preview appears (`title`, `channel`, `published`, `views`, `video id`)
   - success toast shows in modal
6. Click `Save to Content`
   - modal closes
   - content list auto-refreshes
   - success toast shows on Content page
7. Open `Content` sheet
   - verify new row and fetched metadata saved correctly
8. Paste same YouTube URL again and save
   - app reports duplicate (no extra row created)
9. Regression check:
   - `Ideas`, `Videos`, `Daily KPI`, `Dashboard` tabs still load normally

## Content Module - Sprint C3 (Polish) UAT

1. `clasp push`, reload/redeploy Web App
2. Open tab `Content`
3. Confirm table now shows:
   - thumbnail mini preview column
   - inline `Status` dropdown per row
4. Change `Status` directly in Content list (e.g. `new` -> `reviewed`)
   - dropdown disables while saving
   - success toast appears
   - row status remains updated
5. Verify in sheet `Content`:
   - same `content_id` row has updated `status`
6. Duplicate UX:
   - paste same YouTube link again in modal and save
   - app shows duplicate info
   - Content tab auto-filters by `youtube_video_id`
7. Regression check:
   - Fetch preview / Save to Content still works

## Content Module - Bulk Add URLs UAT

1. `clasp push`, reload/redeploy Web App
2. Open `Content` -> `Thêm Video`
3. In `Bulk Add`, paste 2-5 YouTube links (mỗi dòng 1 link)
4. Click `Save Many Links`
5. Confirm:
   - button shows busy state
   - summary toast shows `Created / Duplicate / Failed`
   - Content list refreshes automatically
6. Test mixed batch:
   - 1 link mới
   - 1 link duplicate
   - 1 link invalid
   Confirm summary counts are correct and modal stays open when there are failures
7. Regression:
   - `Fetch Info` + `Save to Content` (single link) still works

## Content Module - Bulk Preview / Auto-dedup / Error Export UAT

1. `clasp push`, reload/redeploy Web App
2. Open `Content` -> `Thêm Video`
3. In `Bulk Add`, paste multiple links including:
   - duplicate same video (different URL formats if possible)
   - one invalid link
4. Click `Auto-dedup Links`
   - duplicated links are removed from textarea
   - toast shows number of removed links
5. Click `Preview Many Links`
   - preview table appears
   - rows show `ready`, `dup(content)` / `dup(batch)`, or `error`
   - error export box appears if any invalid links exist
6. Click `Copy Errors`
   - lỗi batch được copy (paste thử vào text editor để verify)
7. Click `Save Many Links`
   - batch summary toast shows `Created / Duplicate / Failed`
   - Content list refreshes
8. Regression:
   - Single-link `Fetch Info` and `Save to Content` still works

## Content Module - Sort UAT

1. Open tab `Content`
2. Test `Sort By = Upload Date` + `Direction = Desc`, click `Apply`
   - newest uploaded videos appear first (by `Published`)
3. Test `Sort By = Views` + `Direction = Desc`, click `Apply`
   - highest views appear first
4. Test `Sort By = Views` + `Direction = Asc`
   - lowest views appear first
5. Test `Sort By = Title`
   - rows sort alphabetically by title
6. Confirm `Reset` returns sort to default:
   - `Created` + `Desc`

## Task Module - Sprint T1 (Backend) UAT

1. `clasp push`
2. Run `🎬 Growth OS -> Setup / Reset (Admin, Safe Backup)` to rebuild `Tasks` sheet with new schema
3. Verify `Tasks` headers include:
   - `task_date`, `task_type`, `status`
   - `idea_id/idea_label`
   - `source_content_id/source_content_label`
4. Test `apiAddTask({...})` in Apps Script editor:
   - create one `video_content` task (`status=pending`)
   - create one `video_edit` task (`status=in_process`)
5. Test `apiListTasksModule({})`
   - returns `today` + `others` blocks
   - `today.hidden_done_count` exists
6. Test `apiUpdateTask({...task_id...})`
   - update status to `done` and confirm row changes
7. Test `apiDeleteTask(task_id)`
   - row is removed (hard delete)
8. Test lookups:
   - `apiTaskLookupIdeas("")`
   - `apiTaskLookupContent("")`
   - `apiTaskChannels()`

## Task Module - Sprint T2 (Web UI) UAT

1. `clasp push`, reload/redeploy Web App
2. Open tab `Tasks`
   - confirm 2 blocks appear:
   - `Task hôm nay`
   - `Task khác (quá khứ / tương lai)`
3. Click `Thêm Task` and create a `video_content` task
   - `task_date` = today
   - default status = `pending`
   - optional lookup `Ideas` works (search/load/select)
4. Create a `video_edit` task
   - test lookup `Content` works (search/load/select)
   - `source_link` / `tags` fields visible only in `video_edit`
5. Confirm tasks today appear in `Task hôm nay` block
6. Inline status:
   - change status to `in_process` / `done`
   - confirm save succeeds and list refreshes
7. `Today: show done`
   - when hidden, done tasks are not shown in Today block
   - when enabled, done tasks appear
8. Edit task:
   - click `Edit`
   - modal opens with existing data
   - save update and confirm list refreshes
9. Delete task:
   - click `Delete`
   - confirm hard delete dialog
   - row removed from list
10. Others block:
   - test paging / sort / filter (`task_type`, `status`, `search`)

## Task Module - Sprint T3 (Polish) UAT

1. `clasp push`, reload/redeploy Web App
2. Open tab `Tasks`
3. `Task hôm nay` block:
   - hiển thị dạng card (dễ quét hơn table)
   - mỗi card có quick actions: `Done`, `Tomorrow`, `Edit`, `Delete`
4. Quick action `Done`:
   - click `Done`
   - task chuyển trạng thái `done`
   - nếu `Today: show done = Hide done`, task sẽ biến mất khỏi block hôm nay sau refresh
5. Quick action `Tomorrow`:
   - click `Tomorrow`
   - `task_date` được dời sang ngày mai
   - task biến mất khỏi block hôm nay và xuất hiện trong `Task khác`
6. `Task khác` header sort:
   - click `Date`, `Task`, `Status` để sort
   - click lại cùng cột để đảo `Asc/Desc`
   - header active hiển thị icon mũi tên đúng chiều
7. Lookup `Ideas` / `Content` trong modal:
   - mở `Thêm Task`
   - gõ vào ô search `Ideas` hoặc `Source content`
   - danh sách tự load sau khoảng 300ms (không cần bấm `Load` mỗi lần)
8. Regression:
   - `Load Ideas` / `Load Content` bằng nút vẫn hoạt động
   - save/edit/delete task vẫn hoạt động bình thường
