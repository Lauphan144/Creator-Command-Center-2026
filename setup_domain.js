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

function apiListBackupTabs() {
  const ss = SpreadsheetApp.getActive();
  const items = ss.getSheets()
    .map((sh) => {
      const meta = parseBackupSheetMeta_(sh.getName());
      if (!meta) return null;
      return {
        backup_name: sh.getName(),
        backup_url: `${ss.getUrl()}#gid=${sh.getSheetId()}`,
        gid: sh.getSheetId(),
        target_sheet: meta.target_sheet || "",
        stamp: meta.stamp || "",
        created_label: formatBackupStampLabel_(meta.stamp || ""),
        has_suffix: !!meta.has_suffix,
      };
    })
    .filter(Boolean)
    .sort((a, b) => String(b.stamp || "").localeCompare(String(a.stamp || "")) || String(a.backup_name || "").localeCompare(String(b.backup_name || "")));

  return { ok: true, items, total: items.length };
}

function apiDeleteBackupTab(backupName) {
  enforceAdminApiAccess_();
  const name = String(backupName || "").trim();
  const meta = parseBackupSheetMeta_(name);
  if (!meta) throw new Error("Invalid backup tab name.");
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`Backup tab not found: ${name}`);
  ss.deleteSheet(sh);
  return { ok: true, backup_name: name, deleted: true };
}

function apiRestoreBackupTab(backupName) {
  enforceAdminApiAccess_();
  const name = String(backupName || "").trim();
  const meta = parseBackupSheetMeta_(name);
  if (!meta || !meta.target_sheet) throw new Error("Cannot infer target sheet from backup name.");

  const ss = SpreadsheetApp.getActive();
  const backupSh = ss.getSheetByName(name);
  if (!backupSh) throw new Error(`Backup tab not found: ${name}`);

  const targetName = meta.target_sheet;
  const currentTarget = ss.getSheetByName(targetName);
  let preRestoreBackupName = "";

  if (currentTarget && sheetHasContent_(currentTarget)) {
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
    const tmpBackupCopy = currentTarget.copyTo(ss);
    preRestoreBackupName = safeBackupSheetName_(`BAK_${stamp}_${targetName}_pre_restore`);
    tmpBackupCopy.setName(preRestoreBackupName);
    try { tmpBackupCopy.setTabColor("#F59E0B"); } catch (e) {}
  }

  const restoredCopy = backupSh.copyTo(ss);
  const tempName = safeBackupSheetName_(`RESTORE_TMP_${targetName}`);
  restoredCopy.setName(tempName);

  if (currentTarget) {
    ss.deleteSheet(currentTarget);
  }
  restoredCopy.setName(targetName);
  try { restoredCopy.setTabColor(null); } catch (e) {}

  return {
    ok: true,
    backup_name: name,
    restored_to: targetName,
    pre_restore_backup: preRestoreBackupName || "",
  };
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
  setupContent_();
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

function parseBackupSheetMeta_(sheetName) {
  const name = String(sheetName || "").trim();
  if (!/^BAK_/i.test(name)) return null;
  const m = name.match(/^BAK_(\d{8}_\d{6})_(.+)$/i);
  if (!m) return { backup_name: name, stamp: "", target_sheet: "", has_suffix: false };
  const stamp = m[1];
  const rest = String(m[2] || "");
  const managedNames = Object.values(APP.SHEETS || {}).slice().sort((a, b) => String(b).length - String(a).length);
  for (let i = 0; i < managedNames.length; i++) {
    const target = String(managedNames[i] || "");
    if (!target) continue;
    if (rest === target) return { backup_name: name, stamp, target_sheet: target, has_suffix: false };
    if (rest.indexOf(target + "_") === 0 && /_\d+$/.test(rest.slice(target.length))) {
      return { backup_name: name, stamp, target_sheet: target, has_suffix: true };
    }
    if (rest.indexOf(target + "_pre_restore") === 0) {
      return { backup_name: name, stamp, target_sheet: target, has_suffix: true };
    }
  }
  return { backup_name: name, stamp, target_sheet: "", has_suffix: /_\d+$/.test(rest) };
}

function formatBackupStampLabel_(stamp) {
  const s = String(stamp || "");
  const m = s.match(/^(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})(\d{2})$/);
  if (!m) return s;
  return `${m[1]}-${m[2]}-${m[3]} ${m[4]}:${m[5]}:${m[6]}`;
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

function setupContent_() {
  const sh = getSheet_(APP.SHEETS.CONTENT);
  sh.clear();

  const headers = [
    "content_id",
    "created_at",
    "youtube_url",
    "youtube_video_id",
    "title",
    "channel",
    "platform",
    "published_at",
    "views",
    "status",         // new / reviewed / selected / rejected
    "thumbnail_url",
    "notes",
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);

  setDropdown_(sh, "G2:G", ["YouTube"]);
  setDropdown_(sh, "J2:J", ["new", "reviewed", "selected", "rejected"]);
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
  // Important: old Tasks schemas may leave stale data validations on columns
  // (e.g. old F:F dropdown), which then block writing the new unified schema.
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();

  const headers = [
    "task_id",
    "created_at",
    "updated_at",
    "task_date",      // required - used for Today block
    "task_type",      // video_content / video_edit
    "title",
    "description",
    "status",         // pending / in_process / done
    "channel",
    "hashtags",
    "transcript",
    "idea_id",
    "idea_label",
    "source_content_id",
    "source_content_label",
    "source_link",
    "video_link",
    "tags",
    "notes",
  ];

  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, 1, headers.length);
  sh.setFrozenRows(1);

  setDropdown_(sh, "E2:E", ["video_content", "video_edit"]);
  setDropdown_(sh, "H2:H", ["pending", "in_process", "done"]);
  setDropdown_(sh, "I2:I", ["Podcast", "EmpathyLab", "Other"]);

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
