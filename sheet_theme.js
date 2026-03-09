/** Sheet theme / styling domain (P2 phase 3 split) */

function uiApplyThemePro(showAlert) {
  const shouldAlert = showAlert !== false;
  const ss = SpreadsheetApp.getActive();

  // Apply per-sheet styling
  styleSheetPro_(APP.SHEETS.IDEAS);
  styleSheetPro_(APP.SHEETS.CONTENT);
  styleSheetPro_(APP.SHEETS.VIDEOS);
  styleSheetPro_(APP.SHEETS.KPI_DAILY);
  styleSheetPro_(APP.SHEETS.WEEKLY);
  styleSheetPro_(APP.SHEETS.DEALS);
  styleSheetPro_(APP.SHEETS.TASKS);
  styleSheetPro_(APP.SHEETS.SETTINGS);
  styleSheetPro_(APP.SHEETS.OPERATING_LOG);
  styleGuideSheetPro_();

  // Sheet-specific UI enhancements
  enhanceIdeasUI_();
  enhanceContentUI_();
  enhanceVideosUI_();
  enhanceKpiUI_();
  enhanceWeeklyUI_();
  enhanceDealsUI_();
  enhanceTasksUI_();
  enhanceOperatingLogUI_();

  if (shouldAlert) SpreadsheetApp.getUi().alert("UI Theme applied ✅\nSheets now look more professional.");
  return { ok: true };
}

function apiApplyThemePro() {
  enforceAdminApiAccess_();
  return uiApplyThemePro(false);
}

function styleSheetPro_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return;

  const lastRow = Math.max(sh.getLastRow(), 1);
  const lastCol = Math.max(sh.getLastColumn(), 1);

  // Base typography
  sh.getRange(1, 1, lastRow, lastCol)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // Hide gridlines for app feel
  sh.setHiddenGridlines(true);

  // Header styling
  const header = sh.getRange(1, 1, 1, lastCol);
  header
    .setFontWeight("bold")
    .setBackground("#0F172A")
    .setFontColor("#E5E7EB");

  sh.setFrozenRows(1);

  // Filter
  try {
    const f = sh.getFilter();
    if (!f) header.createFilter();
  } catch (e) {}

  // Zebra background (manual, stable)
  applyZebraBackground_(sh, lastRow, lastCol);

  // Wrap for data only
  if (lastRow > 1) {
    sh.getRange(2, 1, lastRow - 1, lastCol).setWrap(true);
  }

  // Subtle borders
  sh.getRange(1, 1, lastRow, lastCol).setBorder(
    true, true, true, true, true, true,
    "#1F2A44", SpreadsheetApp.BorderStyle.SOLID
  );
}

/**
 * Manual zebra rows: header fixed, data rows alternate.
 * This avoids RowBanding API incompatibilities.
 */
function applyZebraBackground_(sh, lastRow, lastCol) {
  // Whole used range background
  sh.getRange(1, 1, lastRow, lastCol).setBackground("#0B1220");

  if (lastRow < 2) return;

  const darkA = "#0B1220";
  const darkB = "#0E1A33";

  // Build background matrix for data rows only (row 2..lastRow)
  const numDataRows = lastRow - 1;
  const backgrounds = new Array(numDataRows);

  for (let r = 0; r < numDataRows; r++) {
    const color = (r % 2 === 0) ? darkA : darkB; // row2 = A
    const rowArr = new Array(lastCol).fill(color);
    backgrounds[r] = rowArr;
  }

  sh.getRange(2, 1, numDataRows, lastCol).setBackgrounds(backgrounds);
}

function enhanceIdeasUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.IDEAS);
  if (!sh) return;

  sh.setTabColor("#2563EB");
  sh.setConditionalFormatRules([]);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);

  // Column widths (studio database layout)
  setWidths_(sh, [
    [1, 190], // idea_id
    [2, 160], // created
    [3, 132], // channel
    [4, 360], // topic
    [5, 360], // hook
    [6, 420], // notes
    [7, 126], // status
    [8, 96],  // priority
    [9, 300], // source
    [10, 240] // tags
  ]);

  styleIdeasHeaderPro_(sh);
  tintIdeasColumnBands_(sh);

  // Better density + alignment for quick triage
  sh.setRowHeight(1, 30);
  const maxRows = sh.getMaxRows();
  if (maxRows > 1) sh.setRowHeights(2, Math.min(maxRows - 1, 400), 26);
  if (maxRows > 1) {
    sh.getRange(2, 1, maxRows - 1, 10)
      .setFontColor("#E5E7EB")
      .setVerticalAlignment("MIDDLE");
  }

  sh.getRange("A:A").setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange("B:B").setHorizontalAlignment("CENTER");
  sh.getRange("C:C").setHorizontalAlignment("CENTER");
  sh.getRange("D:F").setHorizontalAlignment("LEFT");
  sh.getRange("G:G").setHorizontalAlignment("CENTER");
  sh.getRange("H:H").setHorizontalAlignment("CENTER");
  sh.getRange("I:I").setHorizontalAlignment("LEFT");
  sh.getRange("J:J").setHorizontalAlignment("LEFT");
  sh.getRange("B:B").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange("D:F").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("I:I").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.getRange("J:J").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  // Link + tags visual tuning
  sh.getRange("I:I").setFontColor("#93C5FD");
  sh.getRange("J:J").setFontColor("#C4B5FD");

  // Channel chip colors
  applyTextChips_(sh, 3, {
    Podcast: "#2563EB",
    EmpathyLab: "#14B8A6",
    Other: "#64748B"
  });

  // Status conditional colors
  applyStatusColors_(sh, 7, ["backlog","scripted","produced","posted","dropped"]);
  applyPriorityHeat_(sh, 8);

  // Extra visual cues for pipeline management
  applyIdeasRowHints_(sh);
}

function enhanceContentUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.CONTENT);
  if (!sh) return;

  sh.setTabColor("#0EA5E9");
  sh.setConditionalFormatRules([]);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);

  setWidths_(sh, [
    [1, 190], // content_id
    [2, 160], // created_at
    [3, 320], // youtube_url
    [4, 170], // youtube_video_id
    [5, 360], // title
    [6, 180], // channel
    [7, 100], // platform
    [8, 120], // published_at
    [9, 110], // views
    [10, 120], // status
    [11, 300], // thumbnail_url
    [12, 320], // notes
  ]);
}

function enhanceVideosUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.VIDEOS);
  if (!sh) return;

  sh.setTabColor("#06B6D4");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 190], // video_id
    [2, 118], // date
    [3, 132], // channel
    [4, 140], // platform
    [5, 380], // title
    [6, 130], // hook_style
    [7, 108], // duration
    [8, 300], // link
    [9, 120], // views
    [10, 126], // avg watch
    [11, 138], // retention
    [12, 158], // rpm/reward
    [13, 126], // revenue
    [14, 360], // notes
    [15, 118], // week_key
  ]);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);

  // Stronger header styling + group accents (metadata / content / performance / monetization)
  styleVideosHeaderPro_(sh);

  // Better row density for "database but premium" feel
  sh.setRowHeight(1, 30);
  const maxRows = sh.getMaxRows();
  if (maxRows > 1) sh.setRowHeights(2, Math.min(maxRows - 1, 400), 26);
  if (maxRows > 1) {
    sh.getRange(2, 1, maxRows - 1, 15)
      .setFontColor("#E5E7EB")
      .setVerticalAlignment("MIDDLE");
  }

  // Alignment & wrapping tuned by column semantics
  sh.getRange("A:A").setHorizontalAlignment("LEFT");
  sh.getRange("B:B").setHorizontalAlignment("CENTER");
  sh.getRange("C:D").setHorizontalAlignment("CENTER");
  sh.getRange("F:G").setHorizontalAlignment("CENTER");
  sh.getRange("I:M").setHorizontalAlignment("RIGHT");
  sh.getRange("O:O").setHorizontalAlignment("CENTER");
  sh.getRange("E:E").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("N:N").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("H:H").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  // Number formats
  sh.getRange("A:A").setNumberFormat("@");
  sh.getRange("I:I").setNumberFormat("#,##0");
  sh.getRange("J:J").setNumberFormat("0.0");
  sh.getRange("K:K").setNumberFormat("0\"%\"");
  sh.getRange("L:L").setNumberFormat("$0.00");
  sh.getRange("M:M").setNumberFormat("$0.00");
  sh.getRange("B:B").setNumberFormat("yyyy-mm-dd");
  sh.getRange("G:G").setNumberFormat("0\"s\"");

  // Link column: visually distinguish as URL field
  sh.getRange("H:H").setFontColor("#93C5FD");

  // Section tinting across rows (keeps dark style but makes scan faster)
  tintVideosColumnBands_(sh);

  // Existing retention traffic-light
  applyRetentionScale_(sh, 11); // column K index=11

  // Additional metrics heatmaps / chip-like category colors
  applyTextChips_(sh, 3, {
    Podcast: "#2563EB",
    EmpathyLab: "#14B8A6",
    Other: "#64748B"
  });
  applyTextChips_(sh, 4, {
    TikTok: "#111827",
    YouTubeShorts: "#DC2626",
    Reels: "#EC4899",
    YouTube: "#FF0000"
  });
  applyTextChips_(sh, 6, {
    question: "#0EA5E9",
    shock: "#EF4444",
    claim: "#F59E0B",
    story: "#22C55E",
    other: "#64748B"
  });
  applyNumberThresholdChips_(sh, 9, [
    { op: "gte", value: 100000, bg: "#22C55E", fg: "#03120A" },
    { op: "between", min: 10000, max: 99999, bg: "#0EA5E9", fg: "#06131A" },
    { op: "between", min: 1000, max: 9999, bg: "#F59E0B", fg: "#1A1104" },
    { op: "lt", value: 1000, bg: "#334155", fg: "#E5E7EB" },
  ]);
  applyNumberThresholdChips_(sh, 13, [
    { op: "gte", value: 100, bg: "#22C55E", fg: "#03120A" },
    { op: "between", min: 20, max: 99.999, bg: "#14B8A6", fg: "#041515" },
    { op: "between", min: 1, max: 19.999, bg: "#2563EB", fg: "#EAF2FF" },
    { op: "eq", value: 0, bg: "#1F2937", fg: "#CBD5E1" },
  ]);

  // Make current week rows easier to scan
  highlightCurrentWeekKey_(sh, 15);
}

function styleVideosHeaderPro_(sh) {
  const header = sh.getRange("A1:O1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // Base dark and group accents
  sh.getRange("A1:D1").setBackground("#0F172A"); // metadata
  sh.getRange("E1:H1").setBackground("#172554"); // content
  sh.getRange("I1:K1").setBackground("#0F3A2E"); // performance
  sh.getRange("L1:M1").setBackground("#3A1B4A"); // monetization
  sh.getRange("N1:O1").setBackground("#312E81"); // notes/system

  // Section separators
  sh.getRange("E1:E1").setBorder(true, true, true, false, false, false, "#38BDF8", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("I1:I1").setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("L1:L1").setBorder(true, true, true, false, false, false, "#C084FC", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("N1:N1").setBorder(true, true, true, false, false, false, "#818CF8", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Header notes for onboarding without changing schema text
  const notes = {
    A1: "System ID (auto-generated by sidebar/API)",
    B1: "Posting date (used for weekly grouping and daily KPI autofill)",
    C1: "Content stream / brand",
    D1: "Distribution platform",
    E1: "Video title / headline",
    F1: "Hook pattern (question/shock/claim/story)",
    G1: "Duration in seconds",
    H1: "Optional public link",
    I1: "Views",
    J1: "Average watch time (sec)",
    K1: "Retention 1-3s (%)",
    L1: "RPM or platform reward estimate (USD)",
    M1: "Revenue (USD)",
    N1: "Notes / observations",
    O1: "ISO week key (auto)",
  };
  Object.keys(notes).forEach(a1 => sh.getRange(a1).setNote(notes[a1]));
}

function styleIdeasHeaderPro_(sh) {
  const header = sh.getRange("A1:J1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  // Group accents: meta / concept / pipeline / references
  sh.getRange("A1:C1").setBackground("#0F172A");
  sh.getRange("D1:F1").setBackground("#172554");
  sh.getRange("G1:H1").setBackground("#3A1B4A");
  sh.getRange("I1:J1").setBackground("#0F3A2E");

  sh.getRange("D1:D1").setBorder(true, true, true, false, false, false, "#38BDF8", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("G1:G1").setBorder(true, true, true, false, false, false, "#C084FC", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("I1:I1").setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  const notes = {
    A1: "System ID (auto-generated by sidebar/API)",
    B1: "Created timestamp",
    C1: "Idea source stream",
    D1: "Main topic / concept",
    E1: "Opening hook draft",
    F1: "Supporting context / notes",
    G1: "Pipeline stage",
    H1: "Priority 1-5",
    I1: "Optional reference/source URL",
    J1: "Tags for filtering and batching",
  };
  Object.keys(notes).forEach(a1 => sh.getRange(a1).setNote(notes[a1]));
}

function styleKpiHeaderPro_(sh, headerRow) {
  const header = sh.getRange(headerRow, 1, 1, 13);
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(headerRow, 1, 1, 5).setBackground("#0F172A");  // date + effort
  sh.getRange(headerRow, 6, 1, 4).setBackground("#0F3A2E");  // metrics
  sh.getRange(headerRow, 10, 1, 2).setBackground("#3A1B4A"); // revenue + breach
  sh.getRange(headerRow, 12, 1, 2).setBackground("#172554"); // notes + week key

  sh.getRange(headerRow, 6, 1, 1).setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange(headerRow, 10, 1, 1).setBorder(true, true, true, false, false, false, "#C084FC", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange(headerRow, 12, 1, 1).setBorder(true, true, true, false, false, false, "#60A5FA", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function styleWeeklyHeaderPro_(sh) {
  const header = sh.getRange("A1:N1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("A1:C1").setBackground("#0F172A"); // week meta
  sh.getRange("D1:K1").setBackground("#0F3A2E"); // rollups
  sh.getRange("L1:N1").setBackground("#172554"); // review text

  sh.getRange("D1:D1").setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("L1:L1").setBorder(true, true, true, false, false, false, "#60A5FA", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function styleDealsHeaderPro_(sh) {
  const header = sh.getRange("A1:K1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("A1:C1").setBackground("#0F172A"); // meta + brand
  sh.getRange("D1:G1").setBackground("#172554"); // channel/platform/type/status
  sh.getRange("H1:I1").setBackground("#0F3A2E"); // money/date
  sh.getRange("J1:K1").setBackground("#3A1B4A"); // contact/notes

  sh.getRange("D1:D1").setBorder(true, true, true, false, false, false, "#60A5FA", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("H1:H1").setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("J1:J1").setBorder(true, true, true, false, false, false, "#C084FC", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function styleTasksHeaderPro_(sh) {
  const header = sh.getRange("A1:I1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setVerticalAlignment("MIDDLE")
    .setHorizontalAlignment("CENTER")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("A1:C1").setBackground("#0F172A"); // meta + type
  sh.getRange("D1:F1").setBackground("#172554"); // execution details
  sh.getRange("G1:I1").setBackground("#0F3A2E"); // status/owner/notes

  sh.getRange("D1:D1").setBorder(true, true, true, false, false, false, "#60A5FA", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange("G1:G1").setBorder(true, true, true, false, false, false, "#34D399", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function tintIdeasColumnBands_(sh) {
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (lastRow < 2) return;

  sh.getRange(2, 1, lastRow - 1, 3).setBackground("#0B1220");  // meta
  sh.getRange(2, 4, lastRow - 1, 3).setBackground("#0C1528");  // concept
  sh.getRange(2, 7, lastRow - 1, 2).setBackground("#171125");  // pipeline
  sh.getRange(2, 9, lastRow - 1, 2).setBackground("#0A1A17");  // refs/tags
}

function applyIdeasRowHints_(sh) {
  const rules = sh.getConditionalFormatRules().filter(r => true);

  // Highlight topic/hook when high priority
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$H2=5')
      .setBackground("#3F1D1D")
      .setFontColor("#FDE68A")
      .setRanges([sh.getRange("D2:E")])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$H2=4')
      .setBackground("#422006")
      .setFontColor("#FDE68A")
      .setRanges([sh.getRange("D2:E")])
      .build()
  );

  // De-emphasize dropped ideas
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=LOWER($G2)="dropped"')
      .setFontColor("#94A3B8")
      .setBackground("#1F2937")
      .setRanges([sh.getRange("D2:J")])
      .build()
  );

  // Highlight posted ideas as completed/validated
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=LOWER($G2)="posted"')
      .setBackground("#052E22")
      .setFontColor("#BBF7D0")
      .setRanges([sh.getRange("D2:J")])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function tintVideosColumnBands_(sh) {
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (lastRow < 2) return;

  // Apply subtle column-group tints on top of zebra rows for scanability.
  sh.getRange(2, 1, lastRow - 1, 4).setBackground("#0B1220");  // metadata
  sh.getRange(2, 5, lastRow - 1, 4).setBackground("#0C1528");  // content
  sh.getRange(2, 9, lastRow - 1, 3).setBackground("#0A1A17");  // performance
  sh.getRange(2, 12, lastRow - 1, 2).setBackground("#171125"); // monetization
  sh.getRange(2, 14, lastRow - 1, 2).setBackground("#10162A"); // notes/system
}

function tintKpiColumnBands_(sh, startRow) {
  const lastRow = Math.max(sh.getMaxRows(), startRow);
  if (lastRow < startRow) return;
  const rows = lastRow - startRow + 1;

  sh.getRange(startRow, 1, rows, 5).setBackground("#0B1220");  // date + effort
  sh.getRange(startRow, 6, rows, 4).setBackground("#0A1A17");  // metrics
  sh.getRange(startRow, 10, rows, 2).setBackground("#171125"); // revenue + breach
  sh.getRange(startRow, 12, rows, 2).setBackground("#10162A"); // notes + week_key
}

function tintWeeklyColumnBands_(sh) {
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (lastRow < 2) return;
  sh.getRange(2, 1, lastRow - 1, 3).setBackground("#0B1220");  // week meta
  sh.getRange(2, 4, lastRow - 1, 8).setBackground("#0A1A17");  // rollup metrics
  sh.getRange(2, 12, lastRow - 1, 3).setBackground("#10162A"); // review text
}

function tintDealsColumnBands_(sh) {
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (lastRow < 2) return;
  sh.getRange(2, 1, lastRow - 1, 3).setBackground("#0B1220");
  sh.getRange(2, 4, lastRow - 1, 4).setBackground("#0C1528");
  sh.getRange(2, 8, lastRow - 1, 2).setBackground("#0A1A17");
  sh.getRange(2, 10, lastRow - 1, 2).setBackground("#171125");
}

function tintTasksColumnBands_(sh) {
  const lastRow = Math.max(sh.getMaxRows(), 2);
  if (lastRow < 2) return;
  sh.getRange(2, 1, lastRow - 1, 5).setBackground("#0B1220");
  sh.getRange(2, 6, lastRow - 1, 3).setBackground("#0C1528");
  sh.getRange(2, 9, lastRow - 1, 4).setBackground("#0A1A17");
  sh.getRange(2, 13, lastRow - 1, 4).setBackground("#10162A");
  sh.getRange(2, 17, lastRow - 1, 3).setBackground("#171125");
}

function applyWeeklyReviewHints_(sh) {
  const rules = sh.getConditionalFormatRules().filter(r => true);

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",$A2="' + isoWeekKey_(new Date()) + '")')
      .setBackground("#1D4ED8")
      .setFontColor("#EFF6FF")
      .setRanges([sh.getRange("A2:C")])
      .build()
  );

  // Visual cue when review text is missing
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",LEN(TRIM($L2))=0,LEN(TRIM($M2))=0,LEN(TRIM($N2))=0)')
      .setBackground("#312E81")
      .setFontColor("#EDE9FE")
      .setRanges([sh.getRange("L2:N")])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function applyDealsDueDateHints_(sh) {
  const rules = sh.getConditionalFormatRules().filter(r => true);

  // Overdue deals not yet paid/lost
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($I2<>"",$I2<TODAY(),LOWER($G2)<>"paid",LOWER($G2)<>"lost")')
      .setBackground("#7F1D1D")
      .setFontColor("#FECACA")
      .setRanges([sh.getRange("I2:I"), sh.getRange("C2:C")])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function applyTasksDueDateHints_(sh) {
  const rules = sh.getConditionalFormatRules().filter(r => true);

  // Overdue and not done
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($D2<>"",$D2<TODAY(),LOWER($H2)<>"done")')
      .setBackground("#7F1D1D")
      .setFontColor("#FECACA")
      .setRanges([sh.getRange("D2:D"), sh.getRange("F2:F")])
      .build()
  );

  // Due today
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($D2<>"",$D2=TODAY(),LOWER($H2)<>"done")')
      .setBackground("#78350F")
      .setFontColor("#FDE68A")
      .setRanges([sh.getRange("D2:D")])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function applyTextChips_(sh, colIndex, map) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  Object.keys(map).forEach(label => {
    rules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(label)
        .setBackground(map[label])
        .setFontColor("#F8FAFC")
        .setRanges([range])
        .build()
    );
  });

  sh.setConditionalFormatRules(rules);
}

function applyNumberThresholdChips_(sh, colIndex, defs) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  defs.forEach(d => {
    let builder = SpreadsheetApp.newConditionalFormatRule();
    if (d.op === "gte") builder = builder.whenNumberGreaterThanOrEqualTo(d.value);
    else if (d.op === "lt") builder = builder.whenNumberLessThan(d.value);
    else if (d.op === "eq") builder = builder.whenNumberEqualTo(d.value);
    else if (d.op === "between") builder = builder.whenNumberBetween(d.min, d.max);
    else return;

    rules.push(
      builder
        .setBackground(d.bg)
        .setFontColor(d.fg || "#F8FAFC")
        .setRanges([range])
        .build()
    );
  });

  sh.setConditionalFormatRules(rules);
}

function highlightCurrentWeekKey_(sh, colIndex) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);
  const currentWeek = isoWeekKey_(new Date());

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(currentWeek)
      .setBackground("#1D4ED8")
      .setFontColor("#EFF6FF")
      .setRanges([range])
      .build()
  );

  sh.setConditionalFormatRules(rules);
}

function autoHealFormattingRow_(sh, rowIndex) {
  if (!sh || rowIndex < 2) return;
  const name = sh.getName();

  if (name === APP.SHEETS.IDEAS) {
    autoHealIdeasRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.CONTENT) {
    autoHealContentRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.VIDEOS) {
    autoHealVideosRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.KPI_DAILY) {
    autoHealKpiDailyRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.DEALS) {
    autoHealDealsRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.TASKS) {
    autoHealTasksRow_(sh, rowIndex);
    return;
  }

  if (name === APP.SHEETS.OPERATING_LOG) {
    autoHealOperatingLogRow_(sh, rowIndex);
    return;
  }
}

function autoHealIdeasRow_(sh, row) {
  // Base row style
  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 10)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // Grouped backgrounds matching Ideas dark studio theme
  sh.getRange(row, 1, 1, 3).setBackground("#0B1220");
  sh.getRange(row, 4, 1, 3).setBackground("#0C1528");
  sh.getRange(row, 7, 1, 2).setBackground("#171125");
  sh.getRange(row, 9, 1, 2).setBackground("#0A1A17");

  // Alignments / formats / wraps
  sh.getRange(row, 1, 1, 1).setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange(row, 2, 1, 1).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange(row, 3, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 4, 1, 3).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 7, 1, 2).setHorizontalAlignment("CENTER");
  sh.getRange(row, 8, 1, 1).setNumberFormat("0");
  sh.getRange(row, 9, 1, 1).setHorizontalAlignment("LEFT").setFontColor("#93C5FD").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.getRange(row, 10, 1, 1).setHorizontalAlignment("LEFT").setFontColor("#C4B5FD").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function autoHealContentRow_(sh, row) {
  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 12)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  sh.getRange(row, 1, 1, 4).setBackground("#0B1220");
  sh.getRange(row, 5, 1, 2).setBackground("#0C1528");
  sh.getRange(row, 7, 1, 3).setBackground("#0A1A17");
  sh.getRange(row, 10, 1, 3).setBackground("#171125");

  sh.getRange(row, 1, 1, 1).setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange(row, 2, 1, 1).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange(row, 3, 1, 1).setHorizontalAlignment("LEFT").setFontColor("#93C5FD").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.getRange(row, 4, 1, 1).setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange(row, 5, 1, 2).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 7, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 8, 1, 1).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
  sh.getRange(row, 9, 1, 1).setHorizontalAlignment("RIGHT").setNumberFormat("#,##0");
  sh.getRange(row, 10, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 11, 1, 1).setHorizontalAlignment("LEFT").setFontColor("#93C5FD").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.getRange(row, 12, 1, 1).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function autoHealVideosRow_(sh, row) {
  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 15)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // Grouped backgrounds matching Videos dark studio theme
  sh.getRange(row, 1, 1, 4).setBackground("#0B1220");
  sh.getRange(row, 5, 1, 4).setBackground("#0C1528");
  sh.getRange(row, 9, 1, 3).setBackground("#0A1A17");
  sh.getRange(row, 12, 1, 2).setBackground("#171125");
  sh.getRange(row, 14, 1, 2).setBackground("#10162A");

  // Alignments / wraps
  sh.getRange(row, 1, 1, 1).setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange(row, 2, 1, 1).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
  sh.getRange(row, 3, 1, 2).setHorizontalAlignment("CENTER");
  sh.getRange(row, 5, 1, 1).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 6, 1, 2).setHorizontalAlignment("CENTER");
  sh.getRange(row, 7, 1, 1).setNumberFormat("0\"s\"");
  sh.getRange(row, 8, 1, 1).setHorizontalAlignment("LEFT").setFontColor("#93C5FD").setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.getRange(row, 9, 1, 5).setHorizontalAlignment("RIGHT");
  sh.getRange(row, 9, 1, 1).setNumberFormat("#,##0");
  sh.getRange(row, 10, 1, 1).setNumberFormat("0.0");
  sh.getRange(row, 11, 1, 1).setNumberFormat("0\"%\"");
  sh.getRange(row, 12, 1, 2).setNumberFormat("$0.00");
  sh.getRange(row, 14, 1, 1).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 15, 1, 1).setHorizontalAlignment("CENTER");
}

function autoHealKpiDailyRow_(sh, row) {
  const studioMode = isKpiStudioLayout_(sh);
  const dbStartRow = studioMode ? KPI_UI.DB_START_ROW : 2;
  const dbHeaderRow = studioMode ? KPI_UI.DB_HEADER_ROW : 1;
  if (row <= dbHeaderRow || row < dbStartRow) return; // avoid input/header areas

  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 13)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  // Zebra row background (DB zone)
  const base = (row % 2 === 0) ? "#0E1A33" : "#0B1220";
  sh.getRange(row, 1, 1, 13).setBackground(base);

  // Group tints for scanability while keeping dark style
  sh.getRange(row, 1, 1, 5).setBackground(base);
  sh.getRange(row, 6, 1, 4).setBackground(base === "#0B1220" ? "#0A1A17" : "#0B221F");
  sh.getRange(row, 10, 1, 2).setBackground(base === "#0B1220" ? "#171125" : "#211533");
  sh.getRange(row, 12, 1, 2).setBackground(base === "#0B1220" ? "#10162A" : "#15203D");

  sh.getRange(row, 1, 1, 1).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
  sh.getRange(row, 2, 1, 4).setHorizontalAlignment("CENTER").setNumberFormat("0");
  sh.getRange(row, 6, 1, 2).setHorizontalAlignment("RIGHT").setNumberFormat("#,##0");
  sh.getRange(row, 8, 1, 1).setHorizontalAlignment("RIGHT").setNumberFormat("0.0");
  sh.getRange(row, 9, 1, 1).setHorizontalAlignment("RIGHT").setNumberFormat("0");
  sh.getRange(row, 10, 1, 1).setHorizontalAlignment("RIGHT").setNumberFormat("$0.00");
  sh.getRange(row, 11, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 12, 1, 1).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 13, 1, 1).setHorizontalAlignment("CENTER");
}

function autoHealDealsRow_(sh, row) {
  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 11)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  const base = (row % 2 === 0) ? "#0E1A33" : "#0B1220";
  sh.getRange(row, 1, 1, 11).setBackground(base);
  sh.getRange(row, 1, 1, 3).setBackground(base);
  sh.getRange(row, 4, 1, 4).setBackground(base === "#0B1220" ? "#171125" : "#211533");
  sh.getRange(row, 8, 1, 2).setBackground(base === "#0B1220" ? "#0A1A17" : "#0B221F");
  sh.getRange(row, 10, 1, 2).setBackground(base === "#0B1220" ? "#10162A" : "#15203D");

  sh.getRange(row, 1, 1, 1).setNumberFormat("@").setHorizontalAlignment("LEFT");
  sh.getRange(row, 2, 1, 1).setNumberFormat("yyyy-mm-dd hh:mm").setHorizontalAlignment("CENTER");
  sh.getRange(row, 4, 1, 4).setHorizontalAlignment("CENTER");
  sh.getRange(row, 8, 1, 1).setNumberFormat("$0.00").setHorizontalAlignment("RIGHT");
  sh.getRange(row, 9, 1, 1).setNumberFormat("yyyy-mm-dd").setHorizontalAlignment("CENTER");
  sh.getRange(row, 10, 1, 2).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function autoHealTasksRow_(sh, row) {
  sh.setRowHeight(row, 26);
  sh.getRange(row, 1, 1, 19)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  const base = (row % 2 === 0) ? "#0E1A33" : "#0B1220";
  sh.getRange(row, 1, 1, 19).setBackground(base);
  sh.getRange(row, 1, 1, 5).setBackground(base);
  sh.getRange(row, 6, 1, 3).setBackground(base === "#0B1220" ? "#171125" : "#211533");
  sh.getRange(row, 9, 1, 4).setBackground(base === "#0B1220" ? "#0A1A17" : "#0B221F");
  sh.getRange(row, 13, 1, 4).setBackground(base === "#0B1220" ? "#10162A" : "#15203D");
  sh.getRange(row, 17, 1, 3).setBackground(base === "#0B1220" ? "#171125" : "#211533");

  sh.getRange(row, 1, 1, 1).setNumberFormat("@").setHorizontalAlignment("LEFT");
  sh.getRange(row, 2, 1, 1).setNumberFormat("yyyy-mm-dd hh:mm").setHorizontalAlignment("CENTER");
  sh.getRange(row, 3, 1, 1).setNumberFormat("yyyy-mm-dd hh:mm").setHorizontalAlignment("CENTER");
  sh.getRange(row, 4, 1, 1).setNumberFormat("yyyy-mm-dd").setHorizontalAlignment("CENTER");
  sh.getRange(row, 5, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 6, 1, 2).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 8, 1, 2).setHorizontalAlignment("CENTER");
  sh.getRange(row, 10, 1, 10).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function isKpiStudioLayout_(sh) {
  try {
    return String(sh.getRange(KPI_UI.DB_HEADER_ROW, 1).getValue() || "").toLowerCase() === "date";
  } catch (e) {
    return false;
  }
}

function enhanceKpiUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.KPI_DAILY);
  if (!sh) return;
  const studio = isKpiStudioLayout_(sh);

  sh.setTabColor("#F59E0B");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 120], [2, 120], [3, 150], [4, 130], [5, 130],
    [6, 130], [7, 130], [8, 130], [9, 150], [10, 120],
    [11, 140], [12, 320], [13, 110]
  ]);

  if (studio) {
    // Keep studio console sections, enhance DB zone only
    styleKpiHeaderPro_(sh, KPI_UI.DB_HEADER_ROW);
    tintKpiColumnBands_(sh, KPI_UI.DB_START_ROW);

    const maxRows = sh.getMaxRows();
    if (maxRows >= KPI_UI.DB_START_ROW) {
      sh.setRowHeights(KPI_UI.DB_START_ROW, Math.min(maxRows - KPI_UI.DB_START_ROW + 1, 400), 26);
      sh.getRange(KPI_UI.DB_START_ROW, 1, maxRows - KPI_UI.DB_START_ROW + 1, 13)
        .setFontColor("#E5E7EB")
        .setVerticalAlignment("MIDDLE");
    }

    // DB formats and alignments
    sh.getRange(`A${KPI_UI.DB_START_ROW}:A`).setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
    sh.getRange(`B${KPI_UI.DB_START_ROW}:E`).setHorizontalAlignment("CENTER").setNumberFormat("0");
    sh.getRange(`F${KPI_UI.DB_START_ROW}:G`).setHorizontalAlignment("RIGHT").setNumberFormat("#,##0");
    sh.getRange(`H${KPI_UI.DB_START_ROW}:H`).setHorizontalAlignment("RIGHT").setNumberFormat("0.0");
    sh.getRange(`I${KPI_UI.DB_START_ROW}:I`).setHorizontalAlignment("RIGHT").setNumberFormat("0");
    sh.getRange(`J${KPI_UI.DB_START_ROW}:J`).setHorizontalAlignment("RIGHT").setNumberFormat("$0.00");
    sh.getRange(`K${KPI_UI.DB_START_ROW}:K`).setHorizontalAlignment("CENTER");
    sh.getRange(`L${KPI_UI.DB_START_ROW}:L`).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sh.getRange(`M${KPI_UI.DB_START_ROW}:M`).setHorizontalAlignment("CENTER");

    // Re-apply KPI DB zone rules (studio-safe ranges)
    applyKpiConditionalFormatting_(sh);
  } else {
    sh.setFrozenRows(1);
    sh.setFrozenColumns(3);
    styleKpiHeaderPro_(sh, 1);
    tintKpiColumnBands_(sh, 2);

    const maxRows = sh.getMaxRows();
    if (maxRows > 1) {
      sh.setRowHeights(2, Math.min(maxRows - 1, 400), 26);
      sh.getRange(2, 1, maxRows - 1, 13)
        .setFontColor("#E5E7EB")
        .setVerticalAlignment("MIDDLE");
    }

    sh.getRange("A:A").setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
    sh.getRange("B:E").setHorizontalAlignment("CENTER").setNumberFormat("0");
    sh.getRange("F:G").setHorizontalAlignment("RIGHT").setNumberFormat("#,##0");
    sh.getRange("H:H").setHorizontalAlignment("RIGHT").setNumberFormat("0.0");
    sh.getRange("I:I").setHorizontalAlignment("RIGHT").setNumberFormat("0");
    sh.getRange("J:J").setHorizontalAlignment("RIGHT").setNumberFormat("$0.00");
    sh.getRange("K:K").setHorizontalAlignment("CENTER");
    sh.getRange("L:L").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sh.getRange("M:M").setHorizontalAlignment("CENTER");

    // Dopamine breach highlight (standard layout only)
    applyYesNoAlert_(sh, 11);
    applyNumberThresholdChips_(sh, 3, [
      { op: "gte", value: 6, bg: "#22C55E", fg: "#03120A" },
      { op: "between", min: 4, max: 5.999, bg: "#0EA5E9", fg: "#06131A" },
      { op: "between", min: 2, max: 3.999, bg: "#F59E0B", fg: "#1A1104" },
      { op: "lt", value: 2, bg: "#334155", fg: "#E5E7EB" }
    ]);
    highlightCurrentWeekKey_(sh, 13);
  }
}

function enhanceWeeklyUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.WEEKLY);
  if (!sh) return;

  sh.setTabColor("#8B5CF6");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 118], [2, 128], [3, 128], [4, 150], [5, 132], [6, 132],
    [7, 140], [8, 140], [9, 140], [10, 170], [11, 130],
    [12, 360], [13, 360], [14, 360]
  ]);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  styleWeeklyHeaderPro_(sh);
  tintWeeklyColumnBands_(sh);

  const maxRows = sh.getMaxRows();
  if (maxRows > 1) {
    sh.setRowHeights(2, Math.min(maxRows - 1, 400), 28);
    sh.getRange(2, 1, maxRows - 1, 14)
      .setFontColor("#E5E7EB")
      .setVerticalAlignment("TOP");
  }

  sh.getRange("A:A").setHorizontalAlignment("CENTER");
  sh.getRange("B:C").setHorizontalAlignment("CENTER");
  sh.getRange("D:K").setHorizontalAlignment("RIGHT");
  sh.getRange("L:N").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  sh.getRange("B:C").setNumberFormat("yyyy-mm-dd");
  sh.getRange("D:F").setNumberFormat("0");
  sh.getRange("G:H").setNumberFormat("#,##0");
  sh.getRange("I:I").setNumberFormat("0.0");
  sh.getRange("J:J").setNumberFormat("0");
  sh.getRange("K:K").setNumberFormat("$0.00");

  highlightCurrentWeekKey_(sh, 1);
  applyNumberThresholdChips_(sh, 11, [
    { op: "gte", value: 100, bg: "#22C55E", fg: "#03120A" },
    { op: "between", min: 20, max: 99.999, bg: "#14B8A6", fg: "#041515" },
    { op: "between", min: 1, max: 19.999, bg: "#2563EB", fg: "#EAF2FF" },
    { op: "eq", value: 0, bg: "#1F2937", fg: "#CBD5E1" }
  ]);
  applyWeeklyReviewHints_(sh);
}

function enhanceDealsUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.DEALS);
  if (!sh) return;

  sh.setTabColor("#14B8A6");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 180], [2, 160], [3, 260], [4, 130], [5, 140],
    [6, 130], [7, 150], [8, 130], [9, 130], [10, 240], [11, 360]
  ]);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  styleDealsHeaderPro_(sh);
  tintDealsColumnBands_(sh);

  const maxRows = sh.getMaxRows();
  if (maxRows > 1) {
    sh.setRowHeights(2, Math.min(maxRows - 1, 400), 26);
    sh.getRange(2, 1, maxRows - 1, 11)
      .setFontColor("#E5E7EB")
      .setVerticalAlignment("MIDDLE");
  }

  sh.getRange("A:A").setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange("B:B").setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange("C:C").setHorizontalAlignment("LEFT");
  sh.getRange("D:G").setHorizontalAlignment("CENTER");
  sh.getRange("H:H").setHorizontalAlignment("RIGHT");
  sh.getRange("I:I").setHorizontalAlignment("CENTER");
  sh.getRange("J:K").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  sh.getRange("H:H").setNumberFormat("$0.00");
  sh.getRange("I:I").setNumberFormat("yyyy-mm-dd");

  applyTextChips_(sh, 4, {
    Podcast: "#2563EB",
    EmpathyLab: "#14B8A6",
    Other: "#64748B"
  });
  applyTextChips_(sh, 5, {
    TikTok: "#111827",
    YouTube: "#FF0000",
    YouTubeShorts: "#DC2626",
    Reels: "#EC4899",
    Other: "#64748B"
  });
  applyTextChips_(sh, 6, {
    sponsor: "#0EA5E9",
    affiliate: "#22C55E",
    product: "#F59E0B",
    other: "#64748B"
  });
  applyStatusColors_(sh, 7, ["lead","negotiating","signed","delivered","paid","lost"]);
  applyNumberThresholdChips_(sh, 8, [
    { op: "gte", value: 1000, bg: "#22C55E", fg: "#03120A" },
    { op: "between", min: 300, max: 999.999, bg: "#14B8A6", fg: "#041515" },
    { op: "between", min: 1, max: 299.999, bg: "#2563EB", fg: "#EAF2FF" },
    { op: "eq", value: 0, bg: "#1F2937", fg: "#CBD5E1" }
  ]);
  applyDealsDueDateHints_(sh);
}

function enhanceTasksUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.TASKS);
  if (!sh) return;

  sh.setTabColor("#22C55E");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 180], [2, 160], [3, 160], [4, 120], [5, 130],
    [6, 300], [7, 340], [8, 120], [9, 150], [10, 180],
    [11, 320], [12, 180], [13, 280], [14, 180], [15, 300],
    [16, 260], [17, 260], [18, 220], [19, 360]
  ]);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(5);
  styleTasksHeaderPro_(sh);
  tintTasksColumnBands_(sh);

  const maxRows = sh.getMaxRows();
  if (maxRows > 1) {
    sh.setRowHeights(2, Math.min(maxRows - 1, 400), 26);
    sh.getRange(2, 1, maxRows - 1, 19)
      .setFontColor("#E5E7EB")
      .setVerticalAlignment("MIDDLE");
  }

  sh.getRange("A:A").setHorizontalAlignment("LEFT").setNumberFormat("@");
  sh.getRange("B:B").setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange("C:C").setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd hh:mm");
  sh.getRange("D:D").setHorizontalAlignment("CENTER").setNumberFormat("yyyy-mm-dd");
  sh.getRange("E:E").setHorizontalAlignment("CENTER");
  sh.getRange("F:G").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("H:I").setHorizontalAlignment("CENTER");
  sh.getRange("J:Q").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("R:R").setHorizontalAlignment("LEFT");
  sh.getRange("S:S").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  applyTextChips_(sh, 5, {
    video_content: "#2563EB",
    video_edit: "#F59E0B",
  });
  applyStatusColors_(sh, 8, ["pending","in_process","done"]);
  applyTasksDueDateHints_(sh);
}

function enhanceOperatingLogUI_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.OPERATING_LOG);
  if (!sh) return;

  sh.setTabColor("#64748B");
  sh.setConditionalFormatRules([]);

  setWidths_(sh, [
    [1, 170], [2, 110], [3, 120], [4, 120],
    [5, 100], [6, 100], [7, 110], [8, 120],
    [9, 320], [10, 420], [11, 110], [12, 260]
  ]);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);

  const header = sh.getRange("A1:L1");
  header
    .setFontWeight("bold")
    .setFontSize(9)
    .setFontColor("#F8FAFC")
    .setHorizontalAlignment("CENTER")
    .setVerticalAlignment("MIDDLE")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("A1:D1").setBackground("#0F172A");
  sh.getRange("E1:H1").setBackground("#0F3A2E");
  sh.getRange("I1:J1").setBackground("#172554");
  sh.getRange("K1:L1").setBackground("#3A1B4A");

  const maxRows = sh.getMaxRows();
  if (maxRows > 1) {
    sh.setRowHeights(2, Math.min(maxRows - 1, 500), 24);
    sh.getRange(2, 1, maxRows - 1, 12).setFontColor("#E5E7EB").setVerticalAlignment("MIDDLE");
    sh.getRange(2, 1, maxRows - 1, 4).setBackground("#0B1220");
    sh.getRange(2, 5, maxRows - 1, 4).setBackground("#0A1A17");
    sh.getRange(2, 9, maxRows - 1, 2).setBackground("#10162A");
    sh.getRange(2, 11, maxRows - 1, 2).setBackground("#171125");
  }

  sh.getRange("A:A").setNumberFormat("yyyy-mm-dd hh:mm:ss").setHorizontalAlignment("CENTER");
  sh.getRange("B:D").setHorizontalAlignment("CENTER");
  sh.getRange("E:H").setHorizontalAlignment("RIGHT");
  sh.getRange("H:H").setNumberFormat("0\"%\"");
  sh.getRange("I:J").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange("K:K").setHorizontalAlignment("CENTER");
  sh.getRange("L:L").setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  applyTextChips_(sh, 2, { daily: "#2563EB", weekly: "#8B5CF6", monthly: "#F59E0B" });
  applyTextChips_(sh, 4, { rollover: "#14B8A6", manual_sync: "#64748B", init_sync: "#334155" });
}

/** ---------- Conditional formatting helpers ---------- */

function applyStatusColors_(sh, statusColIndex, statuses) {
  // Clear existing rules and re-add (safe-ish for new file)
  const rules = sh.getConditionalFormatRules().filter(r => true);

  const colLetter = colToLetter_(statusColIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  const colorMap = {
    backlog: "#334155",
    scripted: "#2563EB",
    produced: "#7C3AED",
    posted: "#22C55E",
    dropped: "#EF4444",
    lead: "#334155",
    negotiating: "#2563EB",
    signed: "#7C3AED",
    delivered: "#F59E0B",
    paid: "#22C55E",
    lost: "#EF4444",
    todo: "#334155",
    doing: "#2563EB",
    done: "#22C55E",
    blocked: "#EF4444",
  };

  statuses.forEach(s => {
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(s)
      .setBackground(colorMap[s] || "#334155")
      .setFontColor("#E5E7EB")
      .setRanges([range])
      .build();
    rules.push(rule);
  });

  sh.setConditionalFormatRules(rules);
}

function applyPriorityHeat_(sh, colIndex) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  // 5 = hottest, 1 = coolest
  const colors = {
    1: "#0EA5E9",
    2: "#22C55E",
    3: "#F59E0B",
    4: "#F97316",
    5: "#EF4444",
  };

  Object.keys(colors).forEach(k => {
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(Number(k))
      .setBackground(colors[k])
      .setFontColor("#0B1220")
      .setRanges([range])
      .build();
    rules.push(rule);
  });

  sh.setConditionalFormatRules(rules);
}

function applyRetentionScale_(sh, colIndex) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  // retention low -> warning, high -> good
  const low = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(40)
    .setBackground("#EF4444")
    .setFontColor("#0B1220")
    .setRanges([range])
    .build();

  const mid = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(40, 60)
    .setBackground("#F59E0B")
    .setFontColor("#0B1220")
    .setRanges([range])
    .build();

  const high = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(60)
    .setBackground("#22C55E")
    .setFontColor("#0B1220")
    .setRanges([range])
    .build();

  rules.push(low, mid, high);
  sh.setConditionalFormatRules(rules);
}

function applyYesNoAlert_(sh, colIndex) {
  const rules = sh.getConditionalFormatRules().filter(r => true);
  const colLetter = colToLetter_(colIndex);
  const range = sh.getRange(`${colLetter}2:${colLetter}`);

  const yes = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("yes")
    .setBackground("#EF4444")
    .setFontColor("#0B1220")
    .setRanges([range])
    .build();

  const no = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("no")
    .setBackground("#22C55E")
    .setFontColor("#0B1220")
    .setRanges([range])
    .build();

  rules.push(yes, no);
  sh.setConditionalFormatRules(rules);
}

function setWidths_(sh, pairs) {
  pairs.forEach(([col, w]) => sh.setColumnWidth(col, w));
}

function colToLetter_(col) {
  let temp = "";
  let letter = "";
  while (col > 0) {
    temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}
