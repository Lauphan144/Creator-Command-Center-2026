/** KPI Studio UI domain (P2 phase 4 split) */

function uiUpgradeKpiDailyStudio(showAlert) {
  const shouldAlert = showAlert !== false;
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(KPI_UI.SHEET);
  if (!sh) throw new Error("Missing sheet KPI_Daily. Run Setup first.");

  // 1) Backup existing data (try to detect old table)
  const existing = backupExistingKpiRows_(sh);

  // 2) Rebuild studio layout
  buildKpiDailyStudioLayout_(sh);

  // 3) Restore old data into DB zone
  if (existing.rows.length) {
    sh.getRange(KPI_UI.DB_START_ROW, 1, existing.rows.length, existing.headers.length)
      .setValues(existing.rows);
  }

  if (shouldAlert) {
    SpreadsheetApp.getUi().alert("KPI_Daily Studio UI applied ✅\nOld KPI logs migrated into DB zone.");
  }
  return { ok: true, migrated_rows: existing.rows.length || 0 };
}

function apiUpgradeKpiDailyStudio() {
  enforceAdminApiAccess_();
  return uiUpgradeKpiDailyStudio(false);
}

/** --- Backup existing KPI rows from old layout (best-effort) --- */
function backupExistingKpiRows_(sh) {
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { headers: [], rows: [] };

  // Try find header row that contains "date" and "videos_posted"
  let headerRowIndex = -1;
  for (let r = 0; r < Math.min(30, data.length); r++) {
    const row = data[r].map(x => String(x).trim().toLowerCase());
    if (row.includes("date") && row.includes("videos_posted")) {
      headerRowIndex = r;
      break;
    }
  }
  if (headerRowIndex === -1) return { headers: [], rows: [] };

  const headers = data[headerRowIndex];
  const rows = [];
  for (let r = headerRowIndex + 1; r < data.length; r++) {
    const line = data[r];
    if (line.join("").trim() === "") continue;
    rows.push(line.slice(0, headers.length));
  }
  return { headers, rows };
}

/** --- Build the new "Dark Studio" KPI sheet layout --- */
function buildKpiDailyStudioLayout_(sh) {
  sh.clear();
  sh.setHiddenGridlines(true);
  // Reset frozen columns from old layouts before merging wide card ranges (A:D, E:H, I:M).
  // Otherwise Google Sheets throws: cannot merge frozen and unfrozen columns.
  try { sh.setFrozenColumns(0); } catch (e) {}
  try { sh.setFrozenRows(0); } catch (e) {}

  // Column widths tuned for KPI_Daily
  const widths = [120, 140, 160, 140, 140, 140, 140, 150, 150, 140, 160, 420, 110];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  // Base canvas style
  sh.getRange("A1:M200")
    .setBackground("#0B1220")
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // ---- Title / mini dashboard header ----
  sh.getRange("A1:M1").merge()
    .setValue("Daily KPI Console")
    .setFontSize(16)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB")
    .setBackground("#0B1220");

  sh.getRange("A2:M2").merge()
    .setValue("Log fast. Review weekly. Keep it lightweight.")
    .setFontColor("#94A3B8")
    .setBackground("#0B1220");

  // Divider line
  sh.getRange("A3:M3").merge()
    .setBorder(false, false, true, false, false, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // ---- KPI mini cards (This week + streak) ----
  // Cards areas: A4:D6, E4:H6, I4:M6
  // Use pure Sheets formulas (avoid calling Apps Script helper from cell formulas).
  const sep = sheetFormulaArgSep_();
  const currentWeekExpr = `TEXT(TODAY()${sep}"yyyy")&"-W"&TEXT(ISOWEEKNUM(TODAY())${sep}"00")`;
  drawMiniCard_(sh, "A4:D6", "This week: Posts", `=IFERROR(COUNTIF(Videos!O:O${sep}${currentWeekExpr})${sep}0)`);
  drawMiniCard_(sh, "E4:H6", "This week: Deep Work (hrs)", `=IFERROR(SUMIF($M:$M${sep}${currentWeekExpr}${sep}$C:$C)${sep}0)`);
  drawMiniCard_(sh, "I4:M6", "This week: Breaches", `=IFERROR(COUNTIFS($M:$M${sep}${currentWeekExpr}${sep}$K:$K${sep}"yes")${sep}0)`);

  // ---- INPUT ZONE (rows 7..10 basically) ----
  // We'll place a form-like block from A7:M10
  sh.getRange("A7:M7").merge()
    .setValue("INPUT ZONE — Log Today (chỉ nhập ở dòng A9:M9)")
    .setFontWeight("bold")
    .setFontColor("#E5E7EB")
    .setBackground("#0F172A")
    .setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);

  // Labels row
  const labels = [
    ["Date", "Videos posted", "Deep work (hrs)", "Podcast posts", "Empathy posts", "Total views", "Median views", "Avg watch (sec)", "Retention 1–3s (%)", "Revenue (USD)", "Dopamine breach?", "Notes", "week_key (auto)"]
  ];
  sh.getRange("A8:M8")
    .setValues(labels)
    .setFontColor("#94A3B8")
    .setBackground("#0B1220")
    .setFontWeight("bold");

  // Input row (A9:L9); week_key computed in M9
  sh.getRange("A9:L9")
    .setBackground("#0E1A33")
    .setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);

  // Defaults
  sh.getRange("A9").setFormula("=TODAY()");
  sh.getRange("B9:J9").setValue(0);
  sh.getRange("K9").setValue("no");
  sh.getRange("L9").setValue("");

  // Auto week_key
  sh.getRange("M9").setFormula('=TEXT(A9,"yyyy")&"-W"&TEXT(ISOWEEKNUM(A9),"00")');
  sh.getRange("M9").setFontColor("#94A3B8");

  // Guidance row below input (A10:M10)
  sh.getRange("A10:M10").merge()
    .setValue("Nhập dữ liệu hôm nay ở dòng A9:L9 -> hệ thống/sidebar sẽ ghi vào DATABASE ZONE bên dưới. Không sửa tay vùng DB nếu không cần.")
    .setFontColor("#94A3B8")
    .setFontStyle("italic")
    .setBackground("#0B1220")
    .setWrap(true)
    .setBorder(false, false, true, false, false, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // Make it feel like a form
  sh.getRange("A9").setNumberFormat("yyyy-mm-dd");
  sh.getRange("F9:G9").setNumberFormat("#,##0");
  sh.getRange("H9").setNumberFormat("0.0");
  sh.getRange("I9").setNumberFormat("0");
  sh.getRange("J9").setNumberFormat("$0.00");

  // Data validation ONLY on input cell K9 (dopamine breach)
  const ruleYesNo = SpreadsheetApp.newDataValidation()
    .requireValueInList(["no", "yes"], true)
    .setAllowInvalid(false)
    .build();
  sh.getRange("K9").setDataValidation(ruleYesNo);

  // Notes wrap
  sh.getRange("L9").setWrap(true);

  // ---- DATABASE ZONE header (row 12) ----
  sh.getRange("A11:M11").merge()
    .setValue("DATABASE ZONE — Do not edit manually (append-only / vùng dữ liệu hệ thống)")
    .setFontWeight("bold")
    .setFontColor("#E5E7EB")
    .setBackground("#0F172A")
    .setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);

  const dbHeaders = [
    "date","videos_posted","deep_work_hours","podcast_posts","empathy_posts",
    "total_views","median_views","avg_watch_sec","retention_1_3","revenue_usd",
    "dopamine_breach","notes","week_key"
  ];
  sh.getRange(KPI_UI.DB_HEADER_ROW, 1, 1, dbHeaders.length)
    .setValues([dbHeaders])
    .setFontWeight("bold")
    .setBackground("#0F172A")
    .setFontColor("#E5E7EB");
  sh.setFrozenRows(KPI_UI.DB_HEADER_ROW);

  // Formatting for DB columns only (avoid affecting top mini-cards in the same columns)
  sh.getRange(`A${KPI_UI.DB_START_ROW}:A2000`).setNumberFormat("yyyy-mm-dd");
  sh.getRange(`F${KPI_UI.DB_START_ROW}:G2000`).setNumberFormat("#,##0");
  sh.getRange(`H${KPI_UI.DB_START_ROW}:H2000`).setNumberFormat("0.0");
  sh.getRange(`I${KPI_UI.DB_START_ROW}:I2000`).setNumberFormat("0");
  sh.getRange(`J${KPI_UI.DB_START_ROW}:J2000`).setNumberFormat("$0.00");

  // Data validation only for DB breach column K (from row 13 down, limited range)
  sh.getRange(`K${KPI_UI.DB_START_ROW}:K2000`).setDataValidation(ruleYesNo);

  // Zebra for DB zone (rows 13..2000 in used columns)
  applyZebraToRange_(sh, KPI_UI.DB_START_ROW, 1, 2000 - KPI_UI.DB_START_ROW + 1, dbHeaders.length, "#0B1220", "#0E1A33");

  // Conditional formatting (breach + deep work + videos)
  applyKpiConditionalFormatting_(sh);

  // Borders for DB visible area
  sh.getRange(`A${KPI_UI.DB_HEADER_ROW}:M2000`).setBorder(
    true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID
  );

  // Filter on DB header row
  try {
    const header = sh.getRange(KPI_UI.DB_HEADER_ROW, 1, 1, dbHeaders.length);
    header.createFilter();
  } catch (e) {}
}

/** --- Mini card style for KPI sheet --- */
function drawMiniCard_(sh, a1, title, valueFormulaOrValue) {
  const r = sh.getRange(a1);
  const numRows = r.getNumRows();
  const numCols = r.getNumColumns();
  r.breakApart();
  r.setBackground("#0F172A")
   .setBorder(true,true,true,true,true,true,"#1F2A44",SpreadsheetApp.BorderStyle.SOLID);

  const row = r.getRow();
  const col = r.getColumn();
  if (numRows >= 1) sh.getRange(row, col, 1, numCols).merge();
  if (numRows >= 2) sh.getRange(row + 1, col, 1, numCols).merge();

  sh.getRange(row, col).setValue(title)
    .setFontColor("#94A3B8")
    .setFontWeight("bold")
    .setHorizontalAlignment("LEFT");

  const cell = sh.getRange(row+1, col);
  if (String(valueFormulaOrValue).startsWith("=")) cell.setFormula(valueFormulaOrValue);
  else cell.setValue(valueFormulaOrValue);

  cell.setFontSize(20).setFontWeight("bold").setFontColor("#F9FAFB").setHorizontalAlignment("LEFT");
}

/** --- KPI conditional formatting rules --- */
function applyKpiConditionalFormatting_(sh) {
  const rules = [];

  // Dopamine breach column K (DB zone only)
  const breachRange = sh.getRange(`K${KPI_UI.DB_START_ROW}:K2000`);
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("yes")
      .setBackground("#EF4444")
      .setFontColor("#0B1220")
      .setRanges([breachRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("no")
      .setBackground("#22C55E")
      .setFontColor("#0B1220")
      .setRanges([breachRange])
      .build()
  );

  // Deep work column C
  const deepRange = sh.getRange(`C${KPI_UI.DB_START_ROW}:C2000`);
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(2)
      .setBackground("#F59E0B")
      .setFontColor("#0B1220")
      .setRanges([deepRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(4)
      .setBackground("#22C55E")
      .setFontColor("#0B1220")
      .setRanges([deepRange])
      .build()
  );

  // Videos posted column B
  const vidRange = sh.getRange(`B${KPI_UI.DB_START_ROW}:B2000`);
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(0)
      .setBackground("#334155")
      .setFontColor("#E5E7EB")
      .setRanges([vidRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(1, 2)
      .setBackground("#60A5FA")
      .setFontColor("#0B1220")
      .setRanges([vidRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(3)
      .setBackground("#A78BFA")
      .setFontColor("#0B1220")
      .setRanges([vidRange])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function sheetFormulaArgSep_() {
  // Google Sheets formula separators are locale-sensitive.
  // Most non-English locales (including vi_VN) use ';' instead of ','.
  const locale = String(SpreadsheetApp.getActive().getSpreadsheetLocale() || "").toLowerCase();
  if (/^en[_-]/.test(locale)) return ",";
  return ";";
}
