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

function apiListIdeasPage(query) {
  const q = normalizeIdeasPageQuery_(query || {});
  const rows = readTableRows_(APP.SHEETS.IDEAS, {
    requiredHeaders: ["idea_id", "created_at"],
    selectHeaders: [
      "idea_id",
      "created_at",
      "channel",
      "topic",
      "hook",
      "notes",
      "status",
      "priority",
      "source_link",
      "tags",
    ],
  });

  const filtered = rows.filter((r) => {
    if (q.channel && String(r.channel || "") !== q.channel) return false;
    if (q.status && String(r.status || "") !== q.status) return false;
    if (q.search) {
      const hay = [
        String(r.idea_id || ""),
        String(r.topic || ""),
        String(r.hook || ""),
        String(r.tags || ""),
      ].join(" ").toLowerCase();
      if (!hay.includes(q.search)) return false;
    }
    return true;
  });

  const sorted = filtered.slice().sort((a, b) => compareIdeas_(a, b, q.sortBy, q.sortDir));
  const total = sorted.length;
  const totalPages = Math.max(1, Math.ceil(total / q.pageSize));
  const page = Math.min(Math.max(1, q.page), totalPages);
  const start = (page - 1) * q.pageSize;
  const pageItems = sorted.slice(start, start + q.pageSize);

  const items = pageItems.map((r) => ({
    idea_id: String(r.idea_id || ""),
    created_at: safeFmtDateTime_(r.created_at),
    channel: String(r.channel || ""),
    topic: String(r.topic || ""),
    hook: String(r.hook || ""),
    notes: String(r.notes || ""),
    status: String(r.status || ""),
    priority: Number(r.priority || 0),
    source_link: String(r.source_link || ""),
    tags: String(r.tags || ""),
  }));

  return {
    ok: true,
    page,
    pageSize: q.pageSize,
    total,
    totalPages,
    items,
    filtersEcho: {
      channel: q.channel,
      status: q.status,
      search: q.searchRaw,
      sortBy: q.sortBy,
      sortDir: q.sortDir,
    },
  };
}

function normalizeIdeasPageQuery_(query) {
  const q = query || {};
  const page = clampInt_(q.page, 1, 1, 999999);
  const pageSize = clampInt_(q.pageSize, 10, 5, 100);
  const sortByAllowed = new Set(["created_at", "priority", "topic"]);
  const sortBy = sortByAllowed.has(String(q.sortBy || "")) ? String(q.sortBy) : "created_at";
  const sortDir = String(q.sortDir || "desc").toLowerCase() === "asc" ? "asc" : "desc";
  const channel = normalizeOptString_(q.channel);
  const status = normalizeOptString_(q.status);
  const searchRaw = String(q.search || "").trim();
  const search = searchRaw.toLowerCase();
  return { page, pageSize, sortBy, sortDir, channel, status, searchRaw, search };
}

function compareIdeas_(a, b, sortBy, sortDir) {
  const dir = sortDir === "asc" ? 1 : -1;
  let av;
  let bv;
  if (sortBy === "created_at") {
    av = safeTimeSortKey_(a.created_at);
    bv = safeTimeSortKey_(b.created_at);
  } else if (sortBy === "topic") {
    av = String(a.topic || "").toLowerCase();
    bv = String(b.topic || "").toLowerCase();
  } else {
    av = Number(a.priority || 0);
    bv = Number(b.priority || 0);
  }
  if (av < bv) return -1 * dir;
  if (av > bv) return 1 * dir;
  return String(a.idea_id || "").localeCompare(String(b.idea_id || ""));
}

function apiListContentPage(query) {
  const q = normalizeContentPageQuery_(query || {});
  const rows = readTableRows_(APP.SHEETS.CONTENT, {
    requiredHeaders: ["content_id", "youtube_video_id", "created_at"],
    selectHeaders: [
      "content_id",
      "created_at",
      "youtube_url",
      "youtube_video_id",
      "title",
      "channel",
      "platform",
      "published_at",
      "views",
      "status",
      "thumbnail_url",
      "notes",
    ],
  });

  const filtered = rows.filter((r) => {
    if (q.status && String(r.status || "") !== q.status) return false;
    if (q.search) {
      const hay = [
        String(r.content_id || ""),
        String(r.youtube_video_id || ""),
        String(r.title || ""),
        String(r.channel || ""),
      ].join(" ").toLowerCase();
      if (!hay.includes(q.search)) return false;
    }
    return true;
  });

  const sorted = filtered.slice().sort((a, b) => compareContentRows_(a, b, q.sortBy, q.sortDir));
  const total = sorted.length;
  const totalPages = Math.max(1, Math.ceil(total / q.pageSize));
  const page = Math.min(Math.max(1, q.page), totalPages);
  const start = (page - 1) * q.pageSize;
  const pageItems = sorted.slice(start, start + q.pageSize);

  const items = pageItems.map((r) => ({
    content_id: String(r.content_id || ""),
    created_at: safeFmtDateTime_(r.created_at),
    youtube_url: String(r.youtube_url || ""),
    youtube_video_id: String(r.youtube_video_id || ""),
    title: String(r.title || ""),
    channel: String(r.channel || ""),
    platform: String(r.platform || ""),
    published_at: safeFmtDateKey_(r.published_at),
    views: Number(r.views || 0),
    status: String(r.status || ""),
    thumbnail_url: String(r.thumbnail_url || ""),
    notes: String(r.notes || ""),
  }));

  return {
    ok: true,
    page,
    pageSize: q.pageSize,
    total,
    totalPages,
    items,
    filtersEcho: {
      status: q.status,
      search: q.searchRaw,
      sortBy: q.sortBy,
      sortDir: q.sortDir,
    },
  };
}

function normalizeContentPageQuery_(query) {
  const q = query || {};
  const page = clampInt_(q.page, 1, 1, 999999);
  const pageSize = clampInt_(q.pageSize, 10, 5, 100);
  const sortByAllowed = new Set(["created_at", "published_at", "views", "title"]);
  const sortBy = sortByAllowed.has(String(q.sortBy || "")) ? String(q.sortBy) : "created_at";
  const sortDir = String(q.sortDir || "desc").toLowerCase() === "asc" ? "asc" : "desc";
  const status = normalizeOptString_(q.status);
  const searchRaw = String(q.search || "").trim();
  const search = searchRaw.toLowerCase();
  return { page, pageSize, sortBy, sortDir, status, searchRaw, search };
}

function compareContentRows_(a, b, sortBy, sortDir) {
  const dir = sortDir === "asc" ? 1 : -1;
  let av;
  let bv;
  if (sortBy === "created_at") {
    av = safeTimeSortKey_(a.created_at);
    bv = safeTimeSortKey_(b.created_at);
  } else if (sortBy === "published_at") {
    av = safeFmtDateKey_(a.published_at) || "";
    bv = safeFmtDateKey_(b.published_at) || "";
  } else if (sortBy === "views") {
    av = Number(a.views || 0);
    bv = Number(b.views || 0);
  } else {
    av = String(a.title || "").toLowerCase();
    bv = String(b.title || "").toLowerCase();
  }

  if (av < bv) return -1 * dir;
  if (av > bv) return 1 * dir;
  return String(a.content_id || "").localeCompare(String(b.content_id || ""));
}

function apiListTasksModule(query) {
  const q = normalizeTaskModuleQuery_(query || {});
  const rows = readTableRows_(APP.SHEETS.TASKS, {
    requiredHeaders: ["task_id", "task_date", "task_type", "status", "title"],
    selectHeaders: [
      "task_id",
      "created_at",
      "updated_at",
      "task_date",
      "task_type",
      "title",
      "description",
      "status",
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
    ],
  });

  const todayKey = q.todayDate || safeFmtDateKey_(new Date());

  const filtered = rows.filter((r) => {
    const status = String(r.status || "").toLowerCase();
    const taskType = String(r.task_type || "");
    if (q.status && status !== q.status) return false;
    if (q.taskType && taskType !== q.taskType) return false;
    if (q.search) {
      const hay = [
        String(r.task_id || ""),
        String(r.title || ""),
        String(r.description || ""),
        String(r.idea_label || ""),
        String(r.source_content_label || ""),
      ].join(" ").toLowerCase();
      if (!hay.includes(q.search)) return false;
    }
    return true;
  });

  const todayRaw = [];
  const othersRaw = [];
  filtered.forEach((r) => {
    const d = safeFmtDateKey_(r.task_date);
    if (d === todayKey) todayRaw.push(r);
    else othersRaw.push(r);
  });

  const todayOpen = todayRaw.filter((r) => String(r.status || "").toLowerCase() !== "done");
  const todayDone = todayRaw.filter((r) => String(r.status || "").toLowerCase() === "done");
  const todayVisible = q.showTodayDone ? todayOpen.concat(todayDone) : todayOpen;
  todayVisible.sort(compareTaskRowsForToday_);

  const othersSorted = othersRaw.slice().sort((a, b) => compareTaskRowsGeneric_(a, b, q.sortBy, q.sortDir));
  const totalOthers = othersSorted.length;
  const totalPages = Math.max(1, Math.ceil(totalOthers / q.pageSize));
  const page = Math.min(Math.max(1, q.page), totalPages);
  const start = (page - 1) * q.pageSize;
  const otherPageItems = othersSorted.slice(start, start + q.pageSize);

  return {
    ok: true,
    today_date: todayKey,
    filtersEcho: {
      search: q.searchRaw,
      status: q.status,
      task_type: q.taskType,
      show_today_done: q.showTodayDone,
      sortBy: q.sortBy,
      sortDir: q.sortDir,
    },
    today: {
      total_open: todayOpen.length,
      total_done: todayDone.length,
      hidden_done_count: q.showTodayDone ? 0 : todayDone.length,
      show_done: q.showTodayDone,
      items: todayVisible.map(taskRowToWebTask_),
    },
    others: {
      page,
      pageSize: q.pageSize,
      total: totalOthers,
      totalPages,
      items: otherPageItems.map(taskRowToWebTask_),
    },
  };
}

function normalizeTaskModuleQuery_(query) {
  const q = query || {};
  const page = clampInt_(q.page, 1, 1, 999999);
  const pageSize = clampInt_(q.pageSize, 20, 5, 100);
  const status = normalizeOptString_(q.status).toLowerCase();
  const taskType = normalizeOptString_(q.task_type);
  const searchRaw = String(q.search || "").trim();
  const search = searchRaw.toLowerCase();
  const todayDate = normalizeDateFilter_(q.today_date) || "";
  const showTodayDone = String(q.show_today_done || "").toLowerCase() === "true" || q.show_today_done === true;
  const sortByAllowed = new Set(["task_date", "updated_at", "created_at", "status", "title"]);
  const sortBy = sortByAllowed.has(String(q.sortBy || "")) ? String(q.sortBy) : "task_date";
  const sortDir = String(q.sortDir || "asc").toLowerCase() === "desc" ? "desc" : "asc";
  return { page, pageSize, status, taskType, searchRaw, search, todayDate, showTodayDone, sortBy, sortDir };
}

function taskRowToWebTask_(r) {
  return {
    task_id: String(r.task_id || ""),
    created_at: safeFmtDateTime_(r.created_at),
    updated_at: safeFmtDateTime_(r.updated_at),
    task_date: safeFmtDateKey_(r.task_date),
    task_type: String(r.task_type || ""),
    title: String(r.title || ""),
    description: String(r.description || ""),
    status: String(r.status || "").toLowerCase(),
    channel: String(r.channel || ""),
    hashtags: String(r.hashtags || ""),
    transcript: String(r.transcript || ""),
    idea_id: String(r.idea_id || ""),
    idea_label: String(r.idea_label || ""),
    source_content_id: String(r.source_content_id || ""),
    source_content_label: String(r.source_content_label || ""),
    source_link: String(r.source_link || ""),
    video_link: String(r.video_link || ""),
    tags: String(r.tags || ""),
    notes: String(r.notes || ""),
  };
}

function compareTaskRowsForToday_(a, b) {
  const statusRank = { in_process: 0, pending: 1, done: 2 };
  const ar = statusRank[String(a.status || "").toLowerCase()] ?? 9;
  const br = statusRank[String(b.status || "").toLowerCase()] ?? 9;
  if (ar !== br) return ar - br;
  const au = safeTimeSortKey_(a.updated_at);
  const bu = safeTimeSortKey_(b.updated_at);
  if (au > bu) return -1;
  if (au < bu) return 1;
  return String(a.title || "").localeCompare(String(b.title || ""));
}

function compareTaskRowsGeneric_(a, b, sortBy, sortDir) {
  const dir = sortDir === "desc" ? -1 : 1;
  let av;
  let bv;
  if (sortBy === "task_date") {
    av = safeFmtDateKey_(a.task_date) || "";
    bv = safeFmtDateKey_(b.task_date) || "";
  } else if (sortBy === "updated_at" || sortBy === "created_at") {
    av = safeTimeSortKey_(a[sortBy]);
    bv = safeTimeSortKey_(b[sortBy]);
  } else if (sortBy === "status") {
    const rank = { pending: 0, in_process: 1, done: 2 };
    av = rank[String(a.status || "").toLowerCase()] ?? 9;
    bv = rank[String(b.status || "").toLowerCase()] ?? 9;
  } else {
    av = String(a.title || "").toLowerCase();
    bv = String(b.title || "").toLowerCase();
  }
  if (av < bv) return -1 * dir;
  if (av > bv) return 1 * dir;
  const ad = safeFmtDateKey_(a.task_date) || "";
  const bd = safeFmtDateKey_(b.task_date) || "";
  if (ad < bd) return -1;
  if (ad > bd) return 1;
  return String(a.task_id || "").localeCompare(String(b.task_id || ""));
}

function safeFmtDateTime_(v) {
  if (!v) return "";
  try {
    const d = new Date(v);
    if (!isNaN(d.getTime())) {
      return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    }
  } catch (e) {}
  return String(v || "");
}

function safeTimeSortKey_(v) {
  if (!v) return 0;
  try {
    const d = new Date(v);
    if (!isNaN(d.getTime())) return d.getTime();
  } catch (e) {}
  return 0;
}
