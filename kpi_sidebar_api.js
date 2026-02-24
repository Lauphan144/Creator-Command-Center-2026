/** KPI sidebar APIs (P2 phase 2 split) */

function apiKpiAutofillByDate(dateStr) {
  // dateStr format: "YYYY-MM-DD"
  if (!dateStr) throw new Error("Missing date");
  const tz = Session.getScriptTimeZone();

  const target = new Date(dateStr + "T00:00:00");
  const targetKey = Utilities.formatDate(target, tz, "yyyy-MM-dd");

  const vids = readTableRows_(APP.SHEETS.VIDEOS, {
    requiredHeaders: ["date_posted"],
    selectHeaders: ["date_posted", "views", "avg_watch_sec", "retention_1_3", "revenue_usd"],
  });

  // Videos sheet uses 'date_posted' column (as Date). Compare by yyyy-MM-dd.
  const sameDay = vids.filter(v => {
    if (!v.date_posted) return false;
    const d = new Date(v.date_posted);
    const key = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    return key === targetKey;
  });

  const viewsArr = sameDay.map(v => Number(v.views || 0)).filter(n => !isNaN(n));
  const watchArr = sameDay.map(v => Number(v.avg_watch_sec || 0)).filter(n => !isNaN(n));
  const retArr   = sameDay.map(v => Number(v.retention_1_3 || 0)).filter(n => !isNaN(n));
  const revArr   = sameDay.map(v => Number(v.revenue_usd || 0)).filter(n => !isNaN(n));

  return {
    ok: true,
    date: targetKey,
    video_count: sameDay.length,
    total_views: sum_(viewsArr),
    median_views: median_(viewsArr),
    avg_watch_sec: mean_(watchArr),
    retention_1_3: mean_(retArr),
    revenue_usd: sum_(revArr),
  };
}

function apiKpiSidebarStats() {
  const tz = Session.getScriptTimeZone();
  const todayKey = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const weekKey = isoWeekKey_(new Date());

  const kpis = readTableRows_(APP.SHEETS.KPI_DAILY, {
    requiredHeaders: ["date", "week_key"],
    selectHeaders: ["date", "week_key", "deep_work_hours", "dopamine_breach"],
  })
    .filter(r => r.date); // ensure date exists

  // Sort by date asc
  kpis.sort((a,b) => new Date(a.date) - new Date(b.date));

  // Build sets for quick lookup
  const loggedDays = new Set(
    kpis.map(r => Utilities.formatDate(new Date(r.date), tz, "yyyy-MM-dd"))
  );

  const noBreachDays = new Set(
    kpis
      .filter(r => String(r.dopamine_breach || "").toLowerCase() === "no")
      .map(r => Utilities.formatDate(new Date(r.date), tz, "yyyy-MM-dd"))
  );

  // Log streak ending today (consecutive days with any log)
  const log_streak = consecutiveStreak_(loggedDays, todayKey);

  // No-breach streak ending today (consecutive days with no breach)
  const nobreach_streak = consecutiveStreak_(noBreachDays, todayKey);

  // This week stats
  const thisWeekRows = kpis.filter(r => String(r.week_key) === String(weekKey));
  const week_deep = sum_(thisWeekRows.map(r => Number(r.deep_work_hours || 0)));
  const week_breaches = thisWeekRows.filter(r => String(r.dopamine_breach || "").toLowerCase() === "yes").length;
  const week_logs = thisWeekRows.length;

  return {
    ok: true,
    today: todayKey,
    week_key: weekKey,
    log_streak,
    nobreach_streak,
    week_deep_hours: week_deep,
    week_breaches,
    week_logs
  };
}

/** Consecutive day streak ending at endKey (yyyy-MM-dd), looking backward. */
function consecutiveStreak_(daySet, endKey) {
  const tz = Session.getScriptTimeZone();
  let streak = 0;
  let d = new Date(endKey + "T00:00:00");
  while (true) {
    const key = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    if (!daySet.has(key)) break;
    streak++;
    d.setDate(d.getDate() - 1);
  }
  return streak;
}

