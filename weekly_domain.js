/** Weekly review domain (P2 phase 2 split) */

function apiRunWeeklyReview(weekKey) {
  const result = weeklyBuild_(weekKey || isoWeekKey_(new Date()));
  return sanitizeWeeklyResultForClient_(result);
}

function apiWeeklyCurrentSummary(weekKey) {
  const key = String(weekKey || "").trim() || isoWeekKey_(new Date());
  return sanitizeWeeklyResultForClient_(computeWeeklySummarySnapshot_(key));
}

function weeklyBuildThisWeek() {
  weeklyBuild_(isoWeekKey_(new Date()));
  SpreadsheetApp.getUi().alert("Weekly review updated ✅");
}

function weeklyBuild_(weekKey) {
  const ss = SpreadsheetApp.getActive();
  const weeklySh = ss.getSheetByName(APP.SHEETS.WEEKLY);
  const snapshot = computeWeeklySummarySnapshot_(weekKey);

  // Upsert weekly row
  const headers = weeklySh.getRange(1, 1, 1, weeklySh.getLastColumn()).getValues()[0];
  const existing = findRowByValue_(weeklySh, 1, weekKey);
  const rowObj = Object.assign({}, snapshot.summary);

  if (existing.rowIndex) {
    // Keep user's text columns if they already wrote them
    const currentRow = weeklySh.getRange(existing.rowIndex, 1, 1, headers.length).getValues()[0];
    const current = rowToObj_(headers, currentRow);
    rowObj.wins = current.wins || "";
    rowObj.problems = current.problems || "";
    rowObj.next_actions = current.next_actions || "";

    weeklySh.getRange(existing.rowIndex, 1, 1, headers.length).setValues([objToRow_(headers, rowObj)]);
  } else {
    weeklySh.appendRow(objToRow_(headers, rowObj));
  }

  weeklySh.autoResizeColumns(1, headers.length);

  return {
    ok: true,
    week_key: weekKey,
    built: true,
    summary: rowObj,
    targets: snapshot.targets,
    progress: snapshot.progress,
  };
}

function computeWeeklySummarySnapshot_(weekKey) {
  const ss = SpreadsheetApp.getActive();
  const weeklySh = ss.getSheetByName(APP.SHEETS.WEEKLY);
  const targets = getWeeklyTargets_();
  const weekRange = isoWeekRangeFromKey_(weekKey);
  const weekStart = weekRange.start;
  const weekEnd = weekRange.end;

  const weekVids = readTableRows_(APP.SHEETS.VIDEOS, {
    requiredHeaders: ["week_key"],
    selectHeaders: ["week_key", "channel", "views", "avg_watch_sec", "retention_1_3", "revenue_usd"],
    whereEquals: { week_key: weekKey },
  });

  const videos_posted_total = weekVids.length;
  const podcast_posts = weekVids.filter(v => v.channel === "Podcast").length;
  const empathy_posts = weekVids.filter(v => v.channel === "EmpathyLab").length;
  const viewsArr = weekVids.map(v => Number(v.views || 0)).filter(n => !isNaN(n));
  const total_views = sum_(viewsArr);
  const median_views = median_(viewsArr);
  const avg_watch_sec = mean_(weekVids.map(v => Number(v.avg_watch_sec || 0)));
  const avg_retention_1_3 = mean_(weekVids.map(v => Number(v.retention_1_3 || 0)));
  const revenue_usd = sum_(weekVids.map(v => Number(v.revenue_usd || 0)));

  let wins = "";
  let problems = "";
  let next_actions = "";
  let built = false;
  if (weeklySh) {
    const existing = findRowByValue_(weeklySh, 1, weekKey);
    if (existing.rowIndex) {
      built = true;
      const headers = weeklySh.getRange(1, 1, 1, weeklySh.getLastColumn()).getValues()[0];
      const currentRow = weeklySh.getRange(existing.rowIndex, 1, 1, headers.length).getValues()[0];
      const current = rowToObj_(headers, currentRow);
      wins = String(current.wins || "");
      problems = String(current.problems || "");
      next_actions = String(current.next_actions || "");
    }
  }

  const total_posts_target = Number(targets.total_target_per_week || 0);
  const targetProgressPct = total_posts_target > 0
    ? Math.round((videos_posted_total / total_posts_target) * 100)
    : null;

  return {
    ok: true,
    built,
    week_key: weekKey,
    summary: {
      week_key: weekKey,
      week_start: weekStart,
      week_end: weekEnd,
      videos_posted_total,
      podcast_posts,
      empathy_posts,
      total_views,
      median_views,
      avg_watch_sec,
      avg_retention_1_3,
      revenue_usd,
      wins,
      problems,
      next_actions,
    },
    targets: {
      podcast_target_per_week: targets.podcast_target_per_week,
      empathy_target_per_week: targets.empathy_target_per_week,
      total_target_per_week: total_posts_target,
    },
    progress: {
      podcast_posts,
      empathy_posts,
      videos_posted_total,
      podcast_gap: Number(targets.podcast_target_per_week || 0) - podcast_posts,
      empathy_gap: Number(targets.empathy_target_per_week || 0) - empathy_posts,
      total_gap: total_posts_target - videos_posted_total,
      total_target_pct: targetProgressPct,
    },
  };
}

function sanitizeWeeklyResultForClient_(result) {
  if (!result || typeof result !== "object") {
    return { ok: false, week_key: "", error: "invalid_result" };
  }

  const out = {
    ok: !!result.ok,
    week_key: String(result.week_key || ""),
    built: !!result.built,
  };

  if (result.summary && typeof result.summary === "object") {
    out.summary = {
      week_key: String(result.summary.week_key || ""),
      week_start: result.summary.week_start ? fmt_(result.summary.week_start) : "",
      week_end: result.summary.week_end ? fmt_(result.summary.week_end) : "",
      videos_posted_total: Number(result.summary.videos_posted_total || 0),
      podcast_posts: Number(result.summary.podcast_posts || 0),
      empathy_posts: Number(result.summary.empathy_posts || 0),
      total_views: Number(result.summary.total_views || 0),
      median_views: Number(result.summary.median_views || 0),
      avg_watch_sec: Number(result.summary.avg_watch_sec || 0),
      avg_retention_1_3: Number(result.summary.avg_retention_1_3 || 0),
      revenue_usd: Number(result.summary.revenue_usd || 0),
      wins: String(result.summary.wins || ""),
      problems: String(result.summary.problems || ""),
      next_actions: String(result.summary.next_actions || ""),
    };
  }

  if (result.targets && typeof result.targets === "object") {
    out.targets = {
      podcast_target_per_week: Number(result.targets.podcast_target_per_week || 0),
      empathy_target_per_week: Number(result.targets.empathy_target_per_week || 0),
      total_target_per_week: Number(result.targets.total_target_per_week || 0),
    };
  }

  if (result.progress && typeof result.progress === "object") {
    out.progress = {
      podcast_posts: Number(result.progress.podcast_posts || 0),
      empathy_posts: Number(result.progress.empathy_posts || 0),
      videos_posted_total: Number(result.progress.videos_posted_total || 0),
      podcast_gap: Number(result.progress.podcast_gap || 0),
      empathy_gap: Number(result.progress.empathy_gap || 0),
      total_gap: Number(result.progress.total_gap || 0),
      total_target_pct: result.progress.total_target_pct === null ? null : Number(result.progress.total_target_pct || 0),
    };
  }

  return out;
}
