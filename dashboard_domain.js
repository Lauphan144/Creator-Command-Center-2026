/** Dashboard domain (P2 phase 2 split) */

function uiBuildDashboard() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName("Dashboard");
  if (!sh) sh = ss.insertSheet("Dashboard");
  sh.clear();
  sh.setHiddenGridlines(true);

  // ----- Canvas sizing -----
  sh.setColumnWidths(1, 1, 24); // left padding col A
  sh.setColumnWidths(2, 1, 300); // B
  sh.setColumnWidths(3, 1, 14);  // C gutter
  sh.setColumnWidths(4, 1, 300); // D
  sh.setColumnWidths(5, 1, 14);  // E gutter
  sh.setColumnWidths(6, 1, 300); // F
  sh.setColumnWidths(7, 1, 14);  // G gutter
  sh.setColumnWidths(8, 1, 300); // H

  // Extra columns for tables
  sh.setColumnWidths(9, 1, 14);  // I gutter
  sh.setColumnWidths(10, 1, 340); // J
  sh.setColumnWidths(11, 1, 120); // K
  sh.setColumnWidths(12, 1, 130); // L
  sh.setColumnWidths(13, 1, 110); // M
  sh.setColumnWidths(14, 1, 140); // N

  // Base background area
  sh.getRange("A1:N200")
    .setBackground("#0B1220")
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // ----- Title block -----
  sh.getRange("B2:H2")
    .merge()
    .setValue("Growth OS Dashboard")
    .setFontSize(18)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB");

  sh.getRange("B3:H3")
    .merge()
    .setValue("Studio view — this week snapshot (edit data in Videos / KPI_Daily)")
    .setFontColor("#94A3B8");

  // Divider line
  sh.getRange("B4:H4")
    .merge()
    .setBackground("#0B1220")
    .setBorder(false, false, true, false, false, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // ----- Data compute (this week) -----
  const weekKey = isoWeekKey_(new Date());
  const weekRange = isoWeekRangeFromKey_(weekKey);
  const targets = getWeeklyTargets_();

  const vids = readTableRows_(APP.SHEETS.VIDEOS, {
    requiredHeaders: ["week_key"],
    selectHeaders: ["week_key", "channel", "title", "platform", "views", "retention_1_3", "revenue_usd"],
    whereEquals: { week_key: weekKey },
  });
  const kpis = readTableRows_(APP.SHEETS.KPI_DAILY, {
    requiredHeaders: ["date", "week_key"],
    selectHeaders: ["date", "week_key", "deep_work_hours", "dopamine_breach", "videos_posted", "total_views", "revenue_usd"],
    whereEquals: { week_key: weekKey },
  });

  const posts = vids.length;
  const podcastPosts = vids.filter(v => String(v.channel) === "Podcast").length;
  const empathyPosts = vids.filter(v => String(v.channel) === "EmpathyLab").length;
  const views = sum_(vids.map(v => Number(v.views || 0)));
  const revenue = sum_(vids.map(v => Number(v.revenue_usd || 0)));
  const deep = sum_(kpis.map(k => Number(k.deep_work_hours || 0)));
  const breaches = kpis.filter(k => String(k.dopamine_breach || "").toLowerCase() === "yes").length;
  const totalTarget = Number(targets.total_target_per_week || 0);
  const targetPct = totalTarget > 0 ? Math.round((posts / totalTarget) * 100) : null;

  // Cards
  drawCardV2_(sh, "B6:D9", "Week", weekKey, `${fmt_(weekRange.start)} → ${fmt_(weekRange.end)}`);
  drawCardV2_(sh, "F6:H9", "Posts (week)", String(posts), totalTarget > 0 ? `Target ${totalTarget}/wk • ${targetPct}%` : "Videos logged in Videos");
  drawCardV2_(sh, "B11:D14", "Views (week)", views.toLocaleString(), "Sum of views (Videos)");
  drawCardV2_(sh, "F11:H14", "Revenue (week)", `$${revenue.toFixed(2)}`, "Sum of revenue_usd");
  drawCardV2_(sh, "B16:D19", "Deep Work (hrs)", deep.toFixed(1), `Podcast ${podcastPosts}/${targets.podcast_target_per_week} • Empathy ${empathyPosts}/${targets.empathy_target_per_week}`);
  drawCardV2_(sh, "F16:H19", "Dopamine breaches", String(breaches), "Count of KPI_Daily = yes");

  // ----- Top videos table -----
  sh.getRange("B21:H21")
    .merge()
    .setValue("Top Videos (This Week)")
    .setFontSize(12)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB");

  // Table headers (J..N)
  const head = [["Title", "Channel", "Platform", "Views", "Retention 1–3s"]];
  sh.getRange("J22:N22")
    .setValues(head)
    .setBackground("#0F172A")
    .setFontColor("#E5E7EB")
    .setFontWeight("bold")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  const top = vids
    .slice()
    .sort((a,b)=>Number(b.views||0)-Number(a.views||0))
    .slice(0, 10)
    .map(v => [
      v.title || "",
      v.channel || "",
      v.platform || "",
      Number(v.views || 0),
      Number(v.retention_1_3 || 0),
    ]);

  // Clear table area
  sh.getRange("J23:N60").clearContent().setBackground("#0B1220");

  if (top.length) {
    sh.getRange(23, 10, top.length, 5).setValues(top);
    sh.getRange(23, 13, top.length, 1).setNumberFormat("#,##0");
    sh.getRange(23, 14, top.length, 1).setNumberFormat("0");
  }

  // Zebra + borders for table area
  applyZebraToRange_(sh, 23, 10, 38, 5, "#0B1220", "#0E1A33"); // rows 23..60
  sh.getRange("J22:N60").setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // ----- Weekly trend mini-table (Mon–Sun from KPI_Daily) -----
  sh.getRange("B23:H23")
    .merge()
    .setValue("Weekly Trend (KPI_Daily)")
    .setFontSize(12)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB");

  sh.getRange("B24:H24")
    .merge()
    .setFontColor("#94A3B8")
    .setValue("Log KPI mỗi ngày → dashboard tự phản chiếu. Mục tiêu: không cần hoàn hảo, chỉ cần đều.");

  const trendHeader = [["Date", "Videos", "DeepWork(hrs)", "Views", "Revenue($)", "Breach"]];
  sh.getRange("B26:G26")
    .setValues(trendHeader)
    .setBackground("#0F172A")
    .setFontColor("#E5E7EB")
    .setFontWeight("bold")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // Improve readability on standard laptop widths (avoid clipped headers in B:G)
  sh.setColumnWidth(2, 130); // B Date
  sh.setColumnWidth(3, 90);  // C Videos
  sh.setColumnWidth(4, 150); // D DeepWork(hrs)
  sh.setColumnWidth(5, 120); // E Views
  sh.setColumnWidth(6, 140); // F Revenue($)
  sh.setColumnWidth(7, 90);  // G Breach

  // Map KPI rows within week into daily line items (Mon..Sun)
  const kpiByDate = {};
  kpis.forEach(k => {
    const d = new Date(k.date);
    const key = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
    kpiByDate[key] = k;
  });

  const days = [];
  for (let i=0;i<7;i++){
    const d = new Date(weekRange.start);
    d.setDate(d.getDate() + i);
    days.push(d);
  }

  const trendRows = days.map(d => {
    const key = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
    const k = kpiByDate[key] || {};
    return [
      key,
      Number(k.videos_posted || 0),
      Number(k.deep_work_hours || 0),
      Number(k.total_views || 0),
      Number(k.revenue_usd || 0),
      (String(k.dopamine_breach || "no").toLowerCase() === "yes") ? "YES" : "NO"
    ];
  });

  sh.getRange(27, 2, trendRows.length, 6).setValues(trendRows);
  sh.getRange(27, 5, trendRows.length, 1).setNumberFormat("#,##0");
  sh.getRange(27, 6, trendRows.length, 1).setNumberFormat("$0.00");
  sh.getRange(27, 4, trendRows.length, 1).setNumberFormat("0.0");

  applyZebraToRange_(sh, 27, 2, 7, 6, "#0B1220", "#0E1A33");
  sh.getRange("B26:G33").setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // Breach highlighting
  const breachRange = sh.getRange("G27:G33");
  const rules = sh.getConditionalFormatRules().filter(r => true);

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("YES")
      .setBackground("#EF4444")
      .setFontColor("#0B1220")
      .setRanges([breachRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("NO")
      .setBackground("#22C55E")
      .setFontColor("#0B1220")
      .setRanges([breachRange])
      .build()
  );
  sh.setConditionalFormatRules(rules);

  // Final touch: small “chip” feel for Channel/Platform columns in Top table
  sh.getRange("K23:L60").setFontColor("#E5E7EB");

  setDashboardFreshnessMeta_({
    built_at_iso: new Date().toISOString(),
    built_at_display: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
    week_key: weekKey,
  });

  SpreadsheetApp.getUi().alert("Dashboard v2 built ✅");
}

function drawCard_(sh, a1, {title,value,sub}) {
  const r = sh.getRange(a1);
  r.setBackground("#0F172A").setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);
  const [row, col] = [r.getRow(), r.getColumn()];
  sh.getRange(row, col).setValue(title).setFontColor("#94A3B8").setFontWeight("bold");
  sh.getRange(row+1, col).setValue(value).setFontSize(20).setFontWeight("bold");
  sh.getRange(row+2, col).setValue(sub).setFontColor("#94A3B8");
}

function drawCardV2_(sh, a1, title, value, sub) {
  const r = sh.getRange(a1);
  const numRows = r.getNumRows();
  const numCols = r.getNumColumns();
  r.breakApart();
  r.setBackground("#0F172A")
   .setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);

  const startRow = r.getRow();
  const startCol = r.getColumn();
  const width = numCols;

  // Row-level merges so title/value/sub all remain visible.
  if (numRows >= 1) sh.getRange(startRow, startCol, 1, width).merge();
  if (numRows >= 2) sh.getRange(startRow + 1, startCol, 1, width).merge();
  if (numRows >= 3) sh.getRange(startRow + 2, startCol, 1, width).merge();

  // Title
  sh.getRange(startRow, startCol).setValue(title)
    .setFontColor("#94A3B8")
    .setFontWeight("bold")
    .setHorizontalAlignment("LEFT")
    .setVerticalAlignment("MIDDLE");

  // Value
  sh.getRange(startRow + 1, startCol).setValue(value)
    .setFontSize(22)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB")
    .setHorizontalAlignment("LEFT")
    .setVerticalAlignment("MIDDLE");

  // Sub
  sh.getRange(startRow + 2, startCol).setValue(sub)
    .setFontColor("#94A3B8")
    .setHorizontalAlignment("LEFT")
    .setVerticalAlignment("TOP")
    .setWrap(true);
}

function applyZebraToRange_(sh, startRow, startCol, numRows, numCols, colorA, colorB) {
  const bg = [];
  for (let r = 0; r < numRows; r++) {
    const c = (r % 2 === 0) ? colorA : colorB;
    bg.push(new Array(numCols).fill(c));
  }
  sh.getRange(startRow, startCol, numRows, numCols).setBackgrounds(bg);
}
