/** Web data APIs (read-first pages for Web App UI v1) */

function apiListVideosPage(query) {
  const q = normalizeVideoPageQuery_(query || {});
  const rows = readTableRows_(APP.SHEETS.VIDEOS, {
    requiredHeaders: ["video_id", "date_posted"],
    selectHeaders: [
      "video_id",
      "date_posted",
      "channel",
      "platform",
      "title",
      "views",
      "avg_watch_sec",
      "retention_1_3",
      "revenue_usd",
      "week_key",
      "link",
    ],
  });

  const filtered = rows.filter((r) => {
    const dateKey = safeFmtDateKey_(r.date_posted);
    if (q.dateFrom && (!dateKey || dateKey < q.dateFrom)) return false;
    if (q.dateTo && (!dateKey || dateKey > q.dateTo)) return false;
    if (q.platform && String(r.platform || "") !== q.platform) return false;
    if (q.channel && String(r.channel || "") !== q.channel) return false;
    if (q.search) {
      const hay = `${String(r.title || "")} ${String(r.video_id || "")}`.toLowerCase();
      if (!hay.includes(q.search)) return false;
    }
    return true;
  });

  const sorted = filtered.slice().sort((a, b) => compareVideos_(a, b, q.sortBy, q.sortDir));
  const total = sorted.length;
  const totalPages = Math.max(1, Math.ceil(total / q.pageSize));
  const page = Math.min(Math.max(1, q.page), totalPages);
  const start = (page - 1) * q.pageSize;
  const pageItems = sorted.slice(start, start + q.pageSize);

  const items = pageItems.map((r) => ({
    video_id: String(r.video_id || ""),
    date_posted: safeFmtDateKey_(r.date_posted),
    channel: String(r.channel || ""),
    platform: String(r.platform || ""),
    title: String(r.title || ""),
    views: Number(r.views || 0),
    avg_watch_sec: Number(r.avg_watch_sec || 0),
    retention_1_3: Number(r.retention_1_3 || 0),
    revenue_usd: Number(r.revenue_usd || 0),
    week_key: String(r.week_key || ""),
    link: String(r.link || ""),
  }));

  return {
    ok: true,
    page,
    pageSize: q.pageSize,
    total,
    totalPages,
    items,
    filtersEcho: {
      dateFrom: q.dateFrom,
      dateTo: q.dateTo,
      platform: q.platform,
      channel: q.channel,
      search: q.searchRaw,
      sortBy: q.sortBy,
      sortDir: q.sortDir,
    },
    stats: {
      filtered_posts: total,
      filtered_views: sum_(filtered.map((r) => Number(r.views || 0))),
      filtered_revenue_usd: Number(sum_(filtered.map((r) => Number(r.revenue_usd || 0))).toFixed(2)),
    },
  };
}

function normalizeVideoPageQuery_(query) {
  const q = query || {};
  const page = clampInt_(q.page, 1, 1, 999999);
  const pageSize = clampInt_(q.pageSize, 20, 5, 100);
  const sortByAllowed = new Set(["date_posted", "views", "revenue_usd", "retention_1_3", "avg_watch_sec", "title"]);
  const sortBy = sortByAllowed.has(String(q.sortBy || "")) ? String(q.sortBy) : "date_posted";
  const sortDirRaw = String(q.sortDir || "desc").toLowerCase();
  const sortDir = (sortDirRaw === "asc") ? "asc" : "desc";
  const platform = normalizeOptString_(q.platform);
  const channel = normalizeOptString_(q.channel);
  const searchRaw = String(q.search || "").trim();
  const search = searchRaw.toLowerCase();
  const dateFrom = normalizeDateFilter_(q.dateFrom);
  const dateTo = normalizeDateFilter_(q.dateTo);

  return { page, pageSize, sortBy, sortDir, platform, channel, search, searchRaw, dateFrom, dateTo };
}

function compareVideos_(a, b, sortBy, sortDir) {
  const dir = sortDir === "asc" ? 1 : -1;
  let av;
  let bv;

  if (sortBy === "date_posted") {
    av = safeFmtDateKey_(a.date_posted) || "";
    bv = safeFmtDateKey_(b.date_posted) || "";
  } else if (sortBy === "title") {
    av = String(a.title || "").toLowerCase();
    bv = String(b.title || "").toLowerCase();
  } else {
    av = Number(a[sortBy] || 0);
    bv = Number(b[sortBy] || 0);
  }

  if (av < bv) return -1 * dir;
  if (av > bv) return 1 * dir;

  // Stable-ish tiebreaker: latest date first, then id.
  const ad = safeFmtDateKey_(a.date_posted) || "";
  const bd = safeFmtDateKey_(b.date_posted) || "";
  if (ad < bd) return 1;
  if (ad > bd) return -1;
  return String(a.video_id || "").localeCompare(String(b.video_id || ""));
}

function safeFmtDateKey_(v) {
  if (!v) return "";
  try { return fmt_(v); } catch (e) {}
  try {
    const d = new Date(v);
    if (!isNaN(d.getTime())) return fmt_(d);
  } catch (e2) {}
  return "";
}

function normalizeDateFilter_(v) {
  const s = String(v || "").trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : "";
}

function normalizeOptString_(v) {
  const s = String(v || "").trim();
  if (!s || s.toLowerCase() === "all") return "";
  return s;
}

function clampInt_(value, fallback, min, max) {
  const n = Number(value);
  const i = Number.isFinite(n) ? Math.floor(n) : fallback;
  return Math.max(min, Math.min(max, i));
}

function apiListKpiDailyPage(query) {
  const q = normalizeKpiPageQuery_(query || {});
  const rows = readTableRows_(APP.SHEETS.KPI_DAILY, {
    requiredHeaders: ["date"],
    selectHeaders: [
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
      "dopamine_breach",
      "notes",
      "week_key",
    ],
  });

  const filtered = rows.filter((r) => {
    const dateKey = safeFmtDateKey_(r.date);
    if (q.dateFrom && (!dateKey || dateKey < q.dateFrom)) return false;
    if (q.dateTo && (!dateKey || dateKey > q.dateTo)) return false;
    const breach = String(r.dopamine_breach || "no").toLowerCase();
    if (q.breachOnly && breach !== "yes") return false;
    return true;
  });

  const sorted = filtered.slice().sort((a, b) => compareKpiRows_(a, b, q.sortBy, q.sortDir));
  const total = sorted.length;
  const totalPages = Math.max(1, Math.ceil(total / q.pageSize));
  const page = Math.min(Math.max(1, q.page), totalPages);
  const start = (page - 1) * q.pageSize;
  const pageItems = sorted.slice(start, start + q.pageSize);

  const items = pageItems.map((r) => ({
    date: safeFmtDateKey_(r.date),
    videos_posted: Number(r.videos_posted || 0),
    deep_work_hours: Number(r.deep_work_hours || 0),
    podcast_posts: Number(r.podcast_posts || 0),
    empathy_posts: Number(r.empathy_posts || 0),
    total_views: Number(r.total_views || 0),
    median_views: Number(r.median_views || 0),
    avg_watch_sec: Number(r.avg_watch_sec || 0),
    retention_1_3: Number(r.retention_1_3 || 0),
    revenue_usd: Number(r.revenue_usd || 0),
    dopamine_breach: String(r.dopamine_breach || "no").toLowerCase() === "yes" ? "yes" : "no",
    notes: String(r.notes || ""),
    week_key: String(r.week_key || ""),
  }));

  const retentionValues = filtered
    .map((r) => Number(r.retention_1_3 || 0))
    .filter((v) => Number.isFinite(v) && v > 0);
  const avgRetention = retentionValues.length
    ? Number((sum_(retentionValues) / retentionValues.length).toFixed(1))
    : 0;

  return {
    ok: true,
    page,
    pageSize: q.pageSize,
    total,
    totalPages,
    items,
    filtersEcho: {
      dateFrom: q.dateFrom,
      dateTo: q.dateTo,
      breachOnly: q.breachOnly,
      sortBy: q.sortBy,
      sortDir: q.sortDir,
    },
    summary: {
      logs: total,
      deep_work_hours: Number(sum_(filtered.map((r) => Number(r.deep_work_hours || 0))).toFixed(1)),
      breaches: filtered.filter((r) => String(r.dopamine_breach || "").toLowerCase() === "yes").length,
      videos_posted: sum_(filtered.map((r) => Number(r.videos_posted || 0))),
      total_views: sum_(filtered.map((r) => Number(r.total_views || 0))),
      revenue_usd: Number(sum_(filtered.map((r) => Number(r.revenue_usd || 0))).toFixed(2)),
      avg_retention_1_3: avgRetention,
    },
  };
}

function normalizeKpiPageQuery_(query) {
  const q = query || {};
  const page = clampInt_(q.page, 1, 1, 999999);
  const pageSize = clampInt_(q.pageSize, 20, 5, 100);
  const sortByAllowed = new Set(["date", "deep_work_hours", "videos_posted", "total_views", "revenue_usd", "retention_1_3"]);
  const sortBy = sortByAllowed.has(String(q.sortBy || "")) ? String(q.sortBy) : "date";
  const sortDir = String(q.sortDir || "desc").toLowerCase() === "asc" ? "asc" : "desc";
  const breachOnly = String(q.breachOnly || "").toLowerCase() === "yes";
  const dateFrom = normalizeDateFilter_(q.dateFrom);
  const dateTo = normalizeDateFilter_(q.dateTo);
  return { page, pageSize, sortBy, sortDir, breachOnly, dateFrom, dateTo };
}

function compareKpiRows_(a, b, sortBy, sortDir) {
  const dir = sortDir === "asc" ? 1 : -1;
  let av;
  let bv;
  if (sortBy === "date") {
    av = safeFmtDateKey_(a.date) || "";
    bv = safeFmtDateKey_(b.date) || "";
  } else {
    av = Number(a[sortBy] || 0);
    bv = Number(b[sortBy] || 0);
  }
  if (av < bv) return -1 * dir;
  if (av > bv) return 1 * dir;
  const ad = safeFmtDateKey_(a.date) || "";
  const bd = safeFmtDateKey_(b.date) || "";
  if (ad < bd) return 1;
  if (ad > bd) return -1;
  return 0;
}
