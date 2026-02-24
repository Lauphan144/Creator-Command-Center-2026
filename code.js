/** Growth OS 2026 - Google Sheets Apps Script
 *  Author: ChatGPT
 *  Features:
 *   - Professional sidebar UI
 *   - Auto setup sheets + headers
 *   - Quick add: Ideas, Videos, KPI daily
 *   - Weekly review aggregation
 *   - Deals + Tasks basic structure
 */

const APP = {
  NAME: "🎬 Growth OS",
  VERSION: "v1.0",
  SHEETS: {
    SETTINGS: "Settings",
    GUIDE: "User_Guide",
    OPERATING_MANUAL: "Operating_Manual",
    OPERATING_LOG: "Operating_Log",
    IDEAS: "Ideas",
    VIDEOS: "Videos",
    KPI_DAILY: "KPI_Daily",
    WEEKLY: "Weekly_Review",
    DEALS: "Deals",
    TASKS: "Tasks",
  },
};

function onOpen() {
  try { ensurePerfWrappersInstalled_(); } catch (e) {}
  const ui = SpreadsheetApp.getUi();
  const dailyWeeklyMenu = ui.createMenu("Daily / Weekly")
    .addItem("Open Sidebar (Daily)", "uiOpenSidebar")
    .addItem("Run Weekly Review (Weekly)", "weeklyBuildThisWeek")
    .addItem("Build Dashboard Sheet (Weekly)", "uiBuildDashboard");

  const adminSetupMenu = ui.createMenu("Admin / Setup")
    .addItem("Setup / Reset (Admin, Safe Backup)", "uiSetupResetSafe")
    .addItem("Upgrade KPI_Daily (One-time)", "uiUpgradeKpiDailyStudio")
    .addItem("Apply UI Theme (Admin)", "uiApplyThemePro");

  const referenceMenu = ui.createMenu("Reference")
    .addItem("Build User Guide (Admin)", "uiBuildUserGuide")
    .addItem("Build Operating Manual (Admin)", "uiBuildOperatingManual")
    .addItem("Sync Operating Manual (Admin)", "uiSyncOperatingManual");

  ui.createMenu(APP.NAME)
    .addSubMenu(dailyWeeklyMenu)
    .addSubMenu(adminSetupMenu)
    .addSubMenu(referenceMenu)
    .addSeparator()
    .addItem("About", "uiAbout")
    .addToUi();

  // Silent auto-sync on open (no alerts). Safe no-op if Operating_Manual not built yet.
  try { syncOperatingManual_(false); } catch (e) {}
}

function onEdit(e) {
  try {
    if (!shouldAutoHealOnEdit_(e)) return;
    const sh = e.range.getSheet();
    const row = e.range.getRow();
    autoHealFormattingRow_(sh, row);
  } catch (err) {
    // Simple trigger: fail silently to avoid interrupting user edits.
  }
}

function uiOpenSidebar() {
  const html = renderHtmlTemplate_("Sidebar", `${APP.NAME} ${APP.VERSION}`);
  SpreadsheetApp.getUi().showSidebar(html);
}

function uiAbout() {
  SpreadsheetApp.getUi().alert(
    `${APP.NAME} ${APP.VERSION}\n\n- Sidebar UI\n- Ideas / Videos / KPI daily\n- Weekly Review aggregation\n\nTip: Use Daily / Weekly menu for normal use. Admin / Setup is for one-time setup/maintenance.`
  );
}

function renderHtmlTemplate_(fileName, title) {
  const tpl = HtmlService.createTemplateFromFile(fileName);
  const html = tpl.evaluate();
  if (title) html.setTitle(title);
  return html;
}

function includeHtml_(fileName) {
  return HtmlService.createHtmlOutputFromFile(fileName).getContent();
}


function apiGetSettings() {
  const sh = getSheet_(APP.SHEETS.SETTINGS);
  const values = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < values.length; i++) {
    const key = values[i][0];
    const value = values[i][1];
    if (key) map[key] = value;
  }
  return map;
}

function apiUpdateBasicSettings(payload) {
  const p = validateBasicSettingsPayload_(payload || {});
  const sh = getSheet_(APP.SHEETS.SETTINGS);
  const data = sh.getDataRange().getValues();
  const rowByKey = {};
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || "").trim();
    if (key) rowByKey[key] = i + 1;
  }

  const updates = [
    ["timezone", p.timezone, "Used for dates & weekly grouping"],
    ["podcast_target_per_week", p.podcast_target_per_week, "Shorts/TikTok"],
    ["empathy_target_per_week", p.empathy_target_per_week, "Empathy Lab output"],
    ["default_platforms", p.default_platforms, "Comma-separated"],
  ];

  updates.forEach(([key, value, note]) => {
    const rowIndex = rowByKey[key];
    if (rowIndex) {
      sh.getRange(rowIndex, 2).setValue(value);
      if (!String(sh.getRange(rowIndex, 3).getDisplayValue() || "").trim() && note) {
        sh.getRange(rowIndex, 3).setValue(note);
      }
      return;
    }
    sh.appendRow([key, value, note || ""]);
    autoHealFormattingRow_(sh, sh.getLastRow());
  });

  return {
    ok: true,
    settings: apiGetSettings(),
  };
}

function apiHomeStatus() {
  const today = new Date();
  const todayKey = fmt_(today);
  const thisWeekKey = isoWeekKey_(today);
  const targets = getWeeklyTargets_();
  const dashMeta = getDashboardFreshnessMeta_();

  let videoLoggedToday = false;
  let videoCountToday = 0;
  let kpiLoggedToday = false;
  let weeklyBuilt = false;
  let weeklyProgress = {
    videos_posted_total: 0,
    podcast_posts: 0,
    empathy_posts: 0,
    total_target_pct: null,
  };

  try {
    const todayVideos = readTableRows_(APP.SHEETS.VIDEOS, {
      requiredHeaders: ["date_posted"],
      selectHeaders: ["date_posted"],
      whereFn: (row) => {
        if (!row || !row.date_posted) return false;
        try { return fmt_(row.date_posted) === todayKey; } catch (e) { return false; }
      },
    });
    videoCountToday = todayVideos.length;
    videoLoggedToday = videoCountToday > 0;
  } catch (e) {
    videoCountToday = 0;
    videoLoggedToday = false;
  }

  try {
    const kpiRows = readTableRows_(APP.SHEETS.KPI_DAILY, {
      requiredHeaders: ["date"],
      selectHeaders: ["date"],
      whereFn: (row) => {
        if (!row || !row.date) return false;
        try { return fmt_(row.date) === todayKey; } catch (e) { return false; }
      },
    });
    kpiLoggedToday = kpiRows.length > 0;
  } catch (e) {
    kpiLoggedToday = false;
  }

  try {
    const wkRows = readTableRows_(APP.SHEETS.WEEKLY, {
      requiredHeaders: ["week_key"],
      selectHeaders: ["week_key"],
      whereEquals: { week_key: thisWeekKey },
    });
    weeklyBuilt = wkRows.length > 0;
  } catch (e) {
    weeklyBuilt = false;
  }

  try {
    const weekVids = readTableRows_(APP.SHEETS.VIDEOS, {
      requiredHeaders: ["week_key", "channel"],
      selectHeaders: ["week_key", "channel"],
      whereEquals: { week_key: thisWeekKey },
    });
    const videos_posted_total = weekVids.length;
    const podcast_posts = weekVids.filter((v) => String(v.channel || "") === "Podcast").length;
    const empathy_posts = weekVids.filter((v) => String(v.channel || "") === "EmpathyLab").length;
    const totalTarget = Number(targets.total_target_per_week || 0);
    weeklyProgress = {
      videos_posted_total,
      podcast_posts,
      empathy_posts,
      total_target_pct: totalTarget > 0 ? Math.round((videos_posted_total / totalTarget) * 100) : null,
    };
  } catch (e) {
    // keep defaults
  }

  return {
    ok: true,
    today_date: todayKey,
    this_week_key: thisWeekKey,
    today_video_logged: videoLoggedToday,
    today_video_count: videoCountToday,
    today_kpi_logged: kpiLoggedToday,
    weekly_review_built: weeklyBuilt,
    weekly_targets: {
      podcast_target_per_week: Number(targets.podcast_target_per_week || 0),
      empathy_target_per_week: Number(targets.empathy_target_per_week || 0),
      total_target_per_week: Number(targets.total_target_per_week || 0),
    },
    weekly_progress: weeklyProgress,
    dashboard_freshness: {
      built_at_iso: dashMeta.built_at_iso || "",
      built_at_display: dashMeta.built_at_display || "",
      built_week_key: dashMeta.week_key || "",
      status: classifyDashboardFreshness_(dashMeta, thisWeekKey),
    },
  };
}

function apiAddIdea(payload) {
  const p = validateIdeaPayload_(payload || {});
  const sh = getSheet_(APP.SHEETS.IDEAS);
  const id = makeId_("IDEA");
  const now = new Date();
  const row = [
    id,
    now,
    p.channel,
    p.topic,
    p.hook,
    p.notes,
    "backlog",
    p.priority,
    p.source_link,
    p.tags,
  ];
  sh.appendRow(row);
  autoHealFormattingRow_(sh, sh.getLastRow());
  return { ok: true, id };
}

function apiAddVideo(payload) {
  const p = validateVideoPayload_(payload || {});
  const sh = getSheet_(APP.SHEETS.VIDEOS);
  const id = makeId_("VID");
  const datePosted = p.date_posted;
  const weekKey = isoWeekKey_(datePosted);

  const row = [
    id,
    datePosted,
    p.channel,
    p.platform,
    p.title,
    p.hook_style,
    p.duration_sec,
    p.link,
    p.views,
    p.avg_watch_sec,
    p.retention_1_3,
    p.rpm_or_reward_usd,
    p.revenue_usd,
    p.notes,
    weekKey,
  ];

  sh.appendRow(row);
  autoHealFormattingRow_(sh, sh.getLastRow());
  return { ok: true, id, week_key: weekKey };
}

function apiAddKpiDaily(payload) {
  const p = validateKpiPayload_(payload || {});
  const sh = getSheet_(APP.SHEETS.KPI_DAILY);

  const studioMode = isKpiStudioLayout_(sh);
  const dbHeaderRow = studioMode ? KPI_UI.DB_HEADER_ROW : 1;
  const dbStartRow = studioMode ? KPI_UI.DB_START_ROW : 2;

  const d = p.date;
  const weekKey = isoWeekKey_(d);
  const dateKey = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");

  const row = [
    d,
    p.videos_posted,
    p.deep_work_hours,
    p.podcast_posts,
    p.empathy_posts,
    p.total_views,
    p.median_views,
    p.avg_watch_sec,
    p.retention_1_3,
    p.revenue_usd,
    p.dopamine_breach,
    p.notes,
    weekKey,
  ];

  const match = findKpiRowByDateKey_(sh, dbStartRow, dateKey);
  const targetRow = match.rowIndex || Math.max(Math.max(sh.getLastRow(), dbHeaderRow) + 1, dbStartRow);

  sh.getRange(targetRow, 1, 1, row.length).setValues([row]);
  autoHealFormattingRow_(sh, targetRow);

  return {
    ok: true,
    week_key: weekKey,
    mode: match.rowIndex ? "updated" : "created",
    row_index: targetRow,
    duplicate_count: match.duplicateCount || 0,
  };
}

function findKpiRowByDateKey_(sh, startRow, targetKey) {
  const lastRow = sh.getLastRow();
  if (lastRow < startRow) return { rowIndex: null, duplicateCount: 0 };

  const tz = Session.getScriptTimeZone();
  const values = sh.getRange(startRow, 1, lastRow - startRow + 1, 1).getValues();
  let firstMatch = null;
  let duplicateCount = 0;

  for (let i = 0; i < values.length; i++) {
    const cell = values[i][0];
    if (!cell) continue;
    const dt = new Date(cell);
    if (isNaN(dt.getTime())) continue;
    const key = Utilities.formatDate(dt, tz, "yyyy-MM-dd");
    if (key !== targetKey) continue;
    duplicateCount++;
    if (!firstMatch) firstMatch = startRow + i;
  }

  return {
    rowIndex: firstMatch,
    duplicateCount: Math.max(0, duplicateCount - 1),
  };
}

/** ============ HELPERS ============ */

function getSheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error(`Missing sheet: ${name}. Run Setup first.`);
  return sh;
}

function styleHeader_(sh, row, colCount) {
  sh.getRange(row, 1, 1, colCount)
    .setFontWeight("bold")
    .setBackground("#111827")
    .setFontColor("#ffffff");
}

function setDropdown_(sh, a1Range, values) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
  sh.getRange(a1Range).setDataValidation(rule);
}

function setNumberValidation_(sh, a1Range, min, max) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(min, max)
    .setAllowInvalid(false)
    .build();
  sh.getRange(a1Range).setDataValidation(rule);
}

function getWeeklyTargets_() {
  const settings = apiGetSettings();
  const podcast = toNumberSafe_(settings.podcast_target_per_week, 14);
  const empathy = toNumberSafe_(settings.empathy_target_per_week, 6);
  return {
    podcast_target_per_week: Math.max(0, Math.round(podcast)),
    empathy_target_per_week: Math.max(0, Math.round(empathy)),
    total_target_per_week: Math.max(0, Math.round(podcast) + Math.round(empathy)),
  };
}

function validateBasicSettingsPayload_(payload) {
  const timezone = requireText_(payload.timezone, "Timezone", 100);
  const podcast_target_per_week = parseNumber_(payload.podcast_target_per_week, "Podcast target/week", {
    min: 0, max: 10000, integer: true, defaultValue: 0
  });
  const empathy_target_per_week = parseNumber_(payload.empathy_target_per_week, "Empathy target/week", {
    min: 0, max: 10000, integer: true, defaultValue: 0
  });
  const default_platforms = cleanString_(payload.default_platforms, 500);
  if (default_platforms.length > 500) {
    throw new Error("Default platforms is too long.");
  }
  return {
    timezone,
    podcast_target_per_week,
    empathy_target_per_week,
    default_platforms,
  };
}

function validateIdeaPayload_(payload) {
  const channel = normalizeEnum_(payload.channel, ["Podcast", "EmpathyLab", "Other"], "Idea channel", "Other");
  const topic = cleanString_(payload.topic, 500);
  const hook = cleanString_(payload.hook, 500);
  const notes = cleanString_(payload.notes, 5000);
  const tags = cleanString_(payload.tags, 500);
  const source_link = normalizeOptionalUrl_(payload.source_link, "Idea source link");
  const priority = parseNumber_(payload.priority, "Idea priority", { min: 1, max: 5, integer: true, defaultValue: 3 });

  if (!topic && !hook) throw new Error("Idea requires at least Topic or Hook.");

  return { channel, topic, hook, notes, priority, source_link, tags };
}

function validateVideoPayload_(payload) {
  return {
    date_posted: parseDateInput_(payload.date_posted, "Date Posted", true),
    channel: normalizeEnum_(payload.channel, ["Podcast", "EmpathyLab", "Other"], "Video channel", "Other"),
    platform: normalizeEnum_(payload.platform, ["TikTok", "YouTubeShorts", "Reels", "YouTube"], "Platform", "TikTok"),
    title: requireText_(payload.title, "Title", 300),
    hook_style: normalizeEnum_(payload.hook_style, ["question", "shock", "claim", "story", "other"], "Hook style", "other"),
    duration_sec: parseNumber_(payload.duration_sec, "Duration (sec)", { min: 0, max: 86400, integer: true, defaultValue: 0 }),
    link: normalizeOptionalUrl_(payload.link, "Video link"),
    views: parseNumber_(payload.views, "Views", { min: 0, max: 1e12, integer: true, defaultValue: 0 }),
    avg_watch_sec: parseNumber_(payload.avg_watch_sec, "Avg Watch (sec)", { min: 0, max: 86400, defaultValue: 0 }),
    retention_1_3: parseNumber_(payload.retention_1_3, "Retention 1-3s (%)", { min: 0, max: 100, defaultValue: 0 }),
    rpm_or_reward_usd: parseNumber_(payload.rpm_or_reward_usd, "RPM/Reward (USD)", { min: 0, max: 1e9, defaultValue: 0 }),
    revenue_usd: parseNumber_(payload.revenue_usd, "Revenue (USD)", { min: 0, max: 1e9, defaultValue: 0 }),
    notes: cleanString_(payload.notes, 5000),
  };
}

function validateKpiPayload_(payload) {
  return {
    date: parseDateInput_(payload.date, "KPI date", true),
    videos_posted: parseNumber_(payload.videos_posted, "Videos posted", { min: 0, max: 1000, integer: true, defaultValue: 0 }),
    deep_work_hours: parseNumber_(payload.deep_work_hours, "Deep work (hours)", { min: 0, max: 24, defaultValue: 0 }),
    podcast_posts: parseNumber_(payload.podcast_posts, "Podcast posts", { min: 0, max: 1000, integer: true, defaultValue: 0 }),
    empathy_posts: parseNumber_(payload.empathy_posts, "Empathy posts", { min: 0, max: 1000, integer: true, defaultValue: 0 }),
    total_views: parseNumber_(payload.total_views, "Total views", { min: 0, max: 1e12, integer: true, defaultValue: 0 }),
    median_views: parseNumber_(payload.median_views, "Median views", { min: 0, max: 1e12, integer: true, defaultValue: 0 }),
    avg_watch_sec: parseNumber_(payload.avg_watch_sec, "Avg watch (sec)", { min: 0, max: 86400, defaultValue: 0 }),
    retention_1_3: parseNumber_(payload.retention_1_3, "Retention 1-3s (%)", { min: 0, max: 100, defaultValue: 0 }),
    revenue_usd: parseNumber_(payload.revenue_usd, "Revenue (USD)", { min: 0, max: 1e9, defaultValue: 0 }),
    dopamine_breach: normalizeEnum_(String(payload.dopamine_breach || "no").toLowerCase(), ["no", "yes"], "Dopamine breach", "no"),
    notes: cleanString_(payload.notes, 5000),
  };
}

function parseDateInput_(value, label, required) {
  const raw = String(value || "").trim();
  if (!raw) {
    if (required) throw new Error(`${label} is required.`);
    return new Date();
  }
  const d = new Date(raw);
  if (isNaN(d.getTime())) throw new Error(`${label} is invalid.`);
  return d;
}

function parseNumber_(value, label, opts) {
  const o = opts || {};
  const raw = value === undefined || value === null ? "" : String(value).trim();
  if (raw === "") {
    if (o.defaultValue !== undefined) return Number(o.defaultValue);
    throw new Error(`${label} is required.`);
  }
  const n = Number(raw);
  if (!isFinite(n)) throw new Error(`${label} must be a number.`);
  if (o.integer && !Number.isInteger(n)) throw new Error(`${label} must be an integer.`);
  if (o.min !== undefined && n < o.min) throw new Error(`${label} must be >= ${o.min}.`);
  if (o.max !== undefined && n > o.max) throw new Error(`${label} must be <= ${o.max}.`);
  return n;
}

function normalizeEnum_(value, allowed, label, fallback) {
  const raw = String(value || "").trim();
  const out = raw || (fallback !== undefined ? String(fallback) : "");
  if (!allowed.includes(out)) {
    throw new Error(`${label} is invalid. Allowed: ${allowed.join(", ")}`);
  }
  return out;
}

function normalizeOptionalUrl_(value, label) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (!/^https?:\/\//i.test(raw)) throw new Error(`${label} must start with http:// or https://`);
  if (raw.length > 2000) throw new Error(`${label} is too long.`);
  return raw;
}

function cleanString_(value, maxLen) {
  const s = String(value || "").trim();
  return maxLen ? s.slice(0, maxLen) : s;
}

function requireText_(value, label, maxLen) {
  const s = cleanString_(value, maxLen);
  if (!s) throw new Error(`${label} is required.`);
  return s;
}

function toNumberSafe_(value, fallback) {
  const n = Number(value);
  return isFinite(n) ? n : Number(fallback || 0);
}

function makeId_(prefix) {
  const rand = Math.random().toString(36).slice(2, 8).toUpperCase();
  const t = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");
  return `${prefix}-${t}-${rand}`;
}

function isoWeekKey_(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  const year = d.getUTCFullYear();
  return `${year}-W${String(weekNo).padStart(2, "0")}`;
}

function isoWeekRangeFromKey_(weekKey) {
  // weekKey format: YYYY-W##
  const [y, w] = weekKey.split("-W");
  const year = Number(y);
  const week = Number(w);

  // ISO week: Monday start
  const simple = new Date(Date.UTC(year, 0, 1 + (week - 1) * 7));
  const dow = simple.getUTCDay();
  let ISOweekStart = simple;
  if (dow <= 4) ISOweekStart.setUTCDate(simple.getUTCDate() - (dow === 0 ? 6 : dow - 1));
  else ISOweekStart.setUTCDate(simple.getUTCDate() + (8 - dow));

  const start = new Date(ISOweekStart);
  const end = new Date(ISOweekStart);
  end.setUTCDate(start.getUTCDate() + 6);

  return { start, end };
}

function readSheetObjects_(sheetName) {
  const sh = getSheet_(sheetName);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.join("").trim() === "") continue;
    out.push(rowToObj_(headers, row));
  }
  return out;
}

function rowToObj_(headers, row) {
  const obj = {};
  headers.forEach((h, i) => obj[h] = row[i]);
  return obj;
}

function objToRow_(headers, obj) {
  return headers.map(h => (obj[h] !== undefined ? obj[h] : ""));
}

function findRowByValue_(sh, colIndex, value) {
  const last = sh.getLastRow();
  if (last < 2) return { rowIndex: null };
  const range = sh.getRange(2, colIndex, last - 1, 1).getValues();
  for (let i = 0; i < range.length; i++) {
    if (String(range[i][0]) === String(value)) return { rowIndex: i + 2 };
  }
  return { rowIndex: null };
}

function sum_(arr) {
  return arr.reduce((a, b) => a + (Number(b) || 0), 0);
}
function mean_(arr) {
  const nums = arr.map(n => Number(n)).filter(n => !isNaN(n));
  if (!nums.length) return 0;
  return sum_(nums) / nums.length;
}
function median_(arr) {
  const nums = arr.map(n => Number(n)).filter(n => !isNaN(n)).sort((a, b) => a - b);
  if (!nums.length) return 0;
  const mid = Math.floor(nums.length / 2);
  return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
}

function uiActivateSheet(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  if (!sh) throw new Error(`Sheet not found: ${sheetName}`);
  ss.setActiveSheet(sh);
  return { ok: true };
}


function fmt_(d){
  return Utilities.formatDate(new Date(d), Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function setDashboardFreshnessMeta_(meta) {
  try {
    const props = PropertiesService.getDocumentProperties();
    const payload = {
      built_at_iso: String((meta && meta.built_at_iso) || new Date().toISOString()),
      built_at_display: String((meta && meta.built_at_display) || ""),
      week_key: String((meta && meta.week_key) || ""),
    };
    props.setProperty("growth_os.dashboard_freshness", JSON.stringify(payload));
  } catch (e) {}
}

function getDashboardFreshnessMeta_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty("growth_os.dashboard_freshness");
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object") return {};
    return parsed;
  } catch (e) {
    return {};
  }
}

function classifyDashboardFreshness_(dashMeta, currentWeekKey) {
  const meta = dashMeta || {};
  if (!meta.built_at_iso) return "never_built";
  if (!meta.week_key) return "unknown";
  if (String(meta.week_key) !== String(currentWeekKey || "")) return "stale_week";
  return "current_week";
}

const KPI_UI = {
  SHEET: "KPI_Daily",
  INPUT_TOP: 2,
  INPUT_HEIGHT: 8,        // rows 2..9
  DB_HEADER_ROW: 12,      // row 12 headers
  DB_START_ROW: 13        // row 13 data
};


/** ============ USER GUIDE SHEET ============ */
