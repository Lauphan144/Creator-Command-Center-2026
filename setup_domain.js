/** Setup domain (P2 phase 3 split) */

function setupReset() {
  // Legacy entrypoint / script-editor convenience: keep old behavior (no backup).
  return setupResetCore_({ backupBeforeReset: false, showAlert: true });
}

function uiSetupResetSafe() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert(
    "Setup / Reset (Safe)",
    "This will rebuild managed sheets and re-apply headers/UI.\nA backup copy of existing managed sheets will be created first.\n\nContinue?",
    ui.ButtonSet.YES_NO
  );
  if (res !== ui.Button.YES) return { ok: false, cancelled: true };

  const result = setupResetCore_({ backupBeforeReset: true, showAlert: false });
  ui.alert(
    `Setup complete ✅\nBackups created: ${result.backup_count || 0}\n\n` +
    (result.backup_count ? "Backup tabs prefix: BAK_" : "No existing managed sheets to back up.")
  );
  return result;
}

function apiSetupResetSafe() {
  enforceAdminApiAccess_();
  return setupResetCore_({ backupBeforeReset: true, showAlert: false });
}

function setupResetCore_(opts) {
  const options = opts || {};
  const ss = SpreadsheetApp.getActive();
  const required = Object.values(APP.SHEETS);
  let backups = [];

  if (options.backupBeforeReset) {
    backups = backupManagedSheets_();
  }

  // Create sheets if missing
  required.forEach((name) => {
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });

  // Apply headers + formatting
  setupSettings_();
  setupGuide_();
  setupOperatingLog_();
  setupOperatingManual_();
  setupIdeas_();
  setupVideos_();
  setupKpiDaily_();
  setupWeekly_();
  setupDeals_();
  setupTasks_();

  const result = {
    ok: true,
    backup_count: backups.length,
    backups,
  };

  if (options.showAlert) {
    SpreadsheetApp.getUi().alert(
      `Setup complete ✅\nSheets + headers created.` +
      (backups.length ? `\nBackup tabs created: ${backups.length}` : "")
    );
  }
  return result;
}

function backupManagedSheets_() {
  const ss = SpreadsheetApp.getActive();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
  const created = [];

  Object.values(APP.SHEETS).forEach((name) => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    if (!sheetHasContent_(sh)) return;

    const copy = sh.copyTo(ss);
    const backupName = safeBackupSheetName_(`BAK_${stamp}_${name}`);
    copy.setName(backupName);
    try { copy.setTabColor("#94A3B8"); } catch (e) {}
    created.push(backupName);
  });

  return created;
}

function sheetHasContent_(sh) {
  try {
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    if (lastRow < 1 || lastCol < 1) return false;
    const values = sh.getRange(1, 1, Math.min(lastRow, 5), Math.min(lastCol, 5)).getDisplayValues();
    return values.some((row) => row.some((cell) => String(cell || "").trim() !== ""));
  } catch (e) {
    return true; // Fail-safe: if unsure, keep backup.
  }
}

function safeBackupSheetName_(baseName) {
  const ss = SpreadsheetApp.getActive();
  const MAX = 95; // leave room for suffix if needed
  const trimmed = String(baseName).slice(0, MAX);
  let name = trimmed;
  let i = 1;
  while (ss.getSheetByName(name)) {
    const suffix = `_${i++}`;
    name = `${trimmed.slice(0, MAX - suffix.length)}${suffix}`;
  }
  return name;
}

function setupSettings_() {
  const sh = getSheet_(APP.SHEETS.SETTINGS);
  sh.clear();

  const rows = [
    ["key", "value", "note"],
    ["timezone", Session.getScriptTimeZone(), "Used for dates & weekly grouping"],
    ["owner_name", "", "Optional"],
    ["podcast_target_per_week", 14, "Shorts/TikTok"],
    ["empathy_target_per_week", 6, "Empathy Lab output"],
    ["default_platforms", "TikTok,YouTubeShorts,Reels", "Comma-separated"],
    ["perf_log_enabled", "no", "Set yes to log runtime metrics into Perf_Log sheet"],
    ["admin_allowed_emails", "", "Optional: comma-separated emails for Web App admin UI gating"],
  ];

  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  styleHeader_(sh, 1, 3);
  sh.autoResizeColumns(1, 3);
}

function setupIdeas_() {
  const sh = getSheet_(APP.SHEETS.IDEAS);
  sh.clear();

  const headers = [
    "idea_id",
    "created_at",
    "channel",          // Podcast / EmpathyLab / Other
    "topic",
    "hook",
    "notes",
    "status",           // backlog / scripted / produced / posted / dropped
    "priority",         // 1-5
    "source_link",
    "tags",
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);

  // Data validation
  setDropdown_(sh, "C2:C", ["Podcast", "EmpathyLab", "Other"]);
  setDropdown_(sh, "G2:G", ["backlog", "scripted", "produced", "posted", "dropped"]);
  setNumberValidation_(sh, "H2:H", 1, 5);
}

function setupVideos_() {
  const sh = getSheet_(APP.SHEETS.VIDEOS);
  sh.clear();

  const headers = [
    "video_id",
    "date_posted",
    "channel",            // Podcast / EmpathyLab / Other
    "platform",           // TikTok / YouTubeShorts / Reels / YouTube
    "title",
    "hook_style",         // question / shock / claim / story
    "duration_sec",
    "link",
    "views",
    "avg_watch_sec",
    "retention_1_3",      // percent e.g. 65
    "rpm_or_reward_usd",  // YouTube RPM or TikTok reward estimate
    "revenue_usd",
    "notes",
    "week_key",           // auto
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);

  setDropdown_(sh, "C2:C", ["Podcast", "EmpathyLab", "Other"]);
  setDropdown_(sh, "D2:D", ["TikTok", "YouTubeShorts", "Reels", "YouTube"]);
  setDropdown_(sh, "F2:F", ["question", "shock", "claim", "story", "other"]);

  sh.autoResizeColumns(1, headers.length);
}

function setupKpiDaily_() {
  const sh = getSheet_(APP.SHEETS.KPI_DAILY);
  sh.clear();

  const headers = [
    "date",
    "videos_posted",
    "deep_work_hours",
    "podcast_posts",
    "empathy_posts",
    "total_views",
    "median_views",
    "avg_watch_sec",
    "retention_1_3",
    "revenue_usd",
    "dopamine_breach", // yes/no
    "notes",
    "week_key",        // auto
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);

  setDropdown_(sh, "11:11", ["no", "yes"]); // column K
  sh.autoResizeColumns(1, headers.length);
}

function setupWeekly_() {
  const sh = getSheet_(APP.SHEETS.WEEKLY);
  sh.clear();

  const headers = [
    "week_key",             // ISO week: YYYY-W## (Mon-Sun)
    "week_start",
    "week_end",
    "videos_posted_total",
    "podcast_posts",
    "empathy_posts",
    "total_views",
    "median_views",
    "avg_watch_sec",
    "avg_retention_1_3",
    "revenue_usd",
    "wins",
    "problems",
    "next_actions",
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
}

function setupDeals_() {
  const sh = getSheet_(APP.SHEETS.DEALS);
  sh.clear();

  const headers = [
    "deal_id",
    "created_at",
    "brand",
    "channel",
    "platform",
    "deal_type",          // sponsor / affiliate / product
    "status",             // lead / negotiating / signed / delivered / paid / lost
    "amount_usd",
    "due_date",
    "contact",
    "notes",
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);

  setDropdown_(sh, "D2:D", ["Podcast", "EmpathyLab", "Other"]);
  setDropdown_(sh, "E2:E", ["TikTok", "YouTube", "YouTubeShorts", "Reels", "Other"]);
  setDropdown_(sh, "F2:F", ["sponsor", "affiliate", "product", "other"]);
  setDropdown_(sh, "G2:G", ["lead", "negotiating", "signed", "delivered", "paid", "lost"]);

  sh.autoResizeColumns(1, headers.length);
}

function setupTasks_() {
  const sh = getSheet_(APP.SHEETS.TASKS);
  sh.clear();

  const headers = [
    "task_id",
    "created_at",
    "type",           // production / admin / learning / health
    "title",
    "due_date",
    "priority",       // 1-5
    "status",         // todo / doing / done / blocked
    "owner",
    "notes",
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);

  setDropdown_(sh, "C2:C", ["production", "admin", "learning", "health", "other"]);
  setNumberValidation_(sh, "F2:F", 1, 5);
  setDropdown_(sh, "G2:G", ["todo", "doing", "done", "blocked"]);

  sh.autoResizeColumns(1, headers.length);
}

function setupOperatingLog_() {
  const sh = getSheet_(APP.SHEETS.OPERATING_LOG);
  sh.clear();

  const headers = [
    "logged_at",
    "cycle_type",        // daily / weekly / monthly
    "cycle_key",         // yyyy-mm-dd / YYYY-W## / yyyy-mm
    "event_type",        // rollover / manual_sync
    "done_count",
    "total_count",
    "pending_count",
    "completion_pct",
    "checked_items",
    "unchecked_items",
    "panel_version",
    "note",
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
}
