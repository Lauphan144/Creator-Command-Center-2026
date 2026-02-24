/** Operating Manual build/UI domain (P3 split) */

function setupOperatingManual_() {
  buildOperatingManualSheet_(false, false);
}

function uiBuildOperatingManual() {
  buildOperatingManualSheet_(true, true);
}

function uiSyncOperatingManual() {
  syncOperatingManual_(true, true);
}

function apiBuildOperatingManual() {
  enforceAdminApiAccess_();
  buildOperatingManualSheet_(false, false);
  return { ok: true };
}

function apiSyncOperatingManual() {
  enforceAdminApiAccess_();
  syncOperatingManual_(false, true);
  return { ok: true };
}

function buildOperatingManualSheet_(activateAfterBuild, showAlert) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(APP.SHEETS.OPERATING_MANUAL);
  if (!sh) sh = ss.insertSheet(APP.SHEETS.OPERATING_MANUAL);
  const preservedState = backupOperatingManualState_(sh);

  sh.clear();
  sh.clearConditionalFormatRules();
  sh.setHiddenGridlines(true);
  sh.setTabColor("#22C55E");

  // Canvas columns: A/S padding, three 5-col panels separated by gutters
  const widths = {
    1: 28,  2: 48,  3: 260, 4: 120, 5: 140, 6: 220,
    7: 18,  8: 48,  9: 260, 10: 120, 11: 140, 12: 220,
    13: 18, 14: 48, 15: 260, 16: 120, 17: 140, 18: 220,
    19: 28
  };
  Object.keys(widths).forEach((c) => sh.setColumnWidth(Number(c), widths[c]));

  sh.getRange("A1:S220")
    .setBackground("#0B1220")
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE")
    .setWrap(true);

  // Hero
  sh.getRange("B2:R4")
    .merge()
    .setValue("Operating Manual v1.0")
    .setBackground("#0F172A")
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setFontSize(20)
    .setHorizontalAlignment("LEFT")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("B5:M5")
    .merge()
    .setValue("Daily / Weekly / Monthly execution control board — tick checklist to track operational discipline.")
    .setFontColor("#94A3B8");
  sh.getRange("N5:R5")
    .merge()
    .setValue(`Built: ${fmt_(new Date())}`)
    .setHorizontalAlignment("RIGHT")
    .setFontColor("#86EFAC")
    .setFontWeight("bold");

  // Summary cards (linked to panel ranges)
  opsSummaryCard_(sh, "B7:F10", "Daily Completion", '=IFERROR(ROUND(COUNTIF(B18:B23,TRUE)/COUNTA(C18:C23)*100,0),0)&"%"', '="Done "&COUNTIF(B18:B23,TRUE)&"/"&COUNTA(C18:C23)', "#2563EB");
  opsSummaryCard_(sh, "H7:L10", "Weekly Completion", '=IFERROR(ROUND(COUNTIF(H18:H23,TRUE)/COUNTA(I18:I23)*100,0),0)&"%"', '="Done "&COUNTIF(H18:H23,TRUE)&"/"&COUNTA(I18:I23)', "#8B5CF6");
  opsSummaryCard_(sh, "N7:R10", "Monthly Completion", '=IFERROR(ROUND(COUNTIF(N18:N23,TRUE)/COUNTA(O18:O23)*100,0),0)&"%"', '="Done "&COUNTIF(N18:N23,TRUE)&"/"&COUNTA(O18:O23)', "#F59E0B");

  // Total pending + focus list
  sh.getRange("B12:F14")
    .setBackground("#0F172A")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("B12:F12")
    .merge()
    .setValue("Total Pending")
    .setBackground("#111827")
    .setFontWeight("bold")
    .setFontColor("#F9FAFB");
  sh.getRange("B13:C14")
    .merge()
    .setFormula(opsFormula_('=COUNTIFS(B18:B23,FALSE)+COUNTIFS(H18:H23,FALSE)+COUNTIFS(N18:N23,FALSE)'))
    .setFontSize(22)
    .setFontWeight("bold")
    .setHorizontalAlignment("CENTER")
    .setFontColor("#FDE68A");
  sh.getRange("D13:F14")
    .merge()
    .setValue("Mục tiêu: tick checklist để điều hành flow đều đặn, không cần hoàn hảo.")
    .setFontColor("#94A3B8");

  sh.getRange("H12:R14")
    .setBackground("#0F172A")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("H12:R12")
    .merge()
    .setValue("Focus Today (unchecked Daily items)")
    .setBackground("#111827")
    .setFontWeight("bold")
    .setFontColor("#F9FAFB");
  sh.getRange("H13:R14")
    .merge()
    .setVerticalAlignment("TOP")
    .setFormula(opsFormula_('=IFERROR(TEXTJOIN(CHAR(10),TRUE,FILTER(C18:C23,B18:B23=FALSE,C18:C23<>"")),"All daily checklist completed ✅")'));

  // Panels
  const dailyPanel = {
    startCol: 2,
    title: "Daily Checklist",
    subtitle: "3–5 phút / ngày • ưu tiên consistency",
    accent: "#2563EB",
    items: [
      ["Log video (nếu có)", "Daily", "Video trước KPI", ""],
      ["Log KPI (preset + note 1 câu)", "Daily", "30–60s", ""],
      ["Review top priorities hôm nay", "Daily", "3 tasks max", ""],
      ["Check dopamine breach status", "Daily", "yes/no honest", ""],
      ["Ghi 1 learning / observation", "Daily", "1 câu", ""],
      ["Update idea backlog nếu nảy ý tưởng", "Daily", "Quick Add", ""],
    ],
    rows: { title: 16, header: 17, dataStart: 18 }
  };
  const weeklyPanel = {
    startCol: 8,
    title: "Weekly Checklist",
    subtitle: "20 phút / tuần • review và quyết định",
    accent: "#8B5CF6",
    items: [
      ["Build / Update Weekly Review", "Weekly", "Sidebar tab", ""],
      ["Viết wins / problems / next_actions", "Weekly", "3–7 bullets", ""],
      ["Build Dashboard", "Weekly", "Refresh metrics", ""],
      ["Review top videos trong tuần", "Weekly", "Pattern scan", ""],
      ["Prioritize Ideas/Tasks cho tuần sau", "Weekly", "Top priorities", ""],
      ["Check KPI streak & breach trend", "Weekly", "Discipline audit", ""],
    ],
    rows: { title: 16, header: 17, dataStart: 18 }
  };
  const monthlyPanel = {
    startCol: 14,
    title: "Monthly Checkpoint",
    subtitle: "60–90 phút / tháng • strategic cleanup",
    accent: "#F59E0B",
    items: [
      ["Review performance by channel", "Monthly", "Podcast vs EmpathyLab", ""],
      ["Review revenue / deals summary", "Monthly", "Cashflow lens", ""],
      ["Audit workflow bottlenecks", "Monthly", "System > willpower", ""],
      ["Refresh goals in Settings", "Monthly", "Targets & focus", ""],
      ["Archive / cleanup backlog", "Monthly", "Reduce noise", ""],
      ["Define next month experiments", "Monthly", "3 experiments", ""],
    ],
    rows: { title: 16, header: 17, dataStart: 18 }
  };

  buildOpsChecklistPanel_(sh, dailyPanel);
  buildOpsChecklistPanel_(sh, weeklyPanel);
  buildOpsChecklistPanel_(sh, monthlyPanel);
  restoreOperatingManualState_(sh, preservedState);
  ensureOperatingManualMeta_(sh, preservedState && preservedState.meta);

  // Operating notes / usage rules
  sh.getRange("B15:R15")
    .merge()
    .setBackground("#0F172A")
    .setFontColor("#93C5FD")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID)
    .setFontWeight("bold");
  renderOperatingManualStatusStrip_(sh);

  sh.getRange("B33:R33")
    .merge()
    .setValue("How to use")
    .setBackground("#111827")
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("B34:R38")
    .merge()
    .setValue(
      "1) Tick checklist trong chu kỳ tương ứng (Daily/Weekly/Monthly).\n" +
      "2) Dùng cột Notes để ghi ngắn các blocker/decision.\n" +
      "3) Phase 2: dùng menu Sync Operating Manual để rollover cycle + lưu history log vào Operating_Log.\n" +
      "4) Build Operating Manual sẽ rebuild UI nhưng giữ checklist state/notes (Phase 2A preserve state).\n" +
      "5) Nếu muốn reset cycle thủ công: đổi ngày/tuần/tháng và chạy Sync."
    )
    .setBackground("#0F172A")
    .setFontColor("#CBD5E1")
    .setVerticalAlignment("TOP")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(34, 5, 24);

  applyOperatingManualRules_(sh);
  try { syncOperatingManual_(false, false); } catch (e) {}

  if (activateAfterBuild) ss.setActiveSheet(sh);
  if (showAlert) SpreadsheetApp.getUi().alert("Operating Manual v1.0 built ✅");
  return sh;
}

function opsSummaryCard_(sh, a1, title, valueFormula, subFormula, accent) {
  const r = sh.getRange(a1);
  r.setBackground("#0F172A")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  const row = r.getRow();
  const col = r.getColumn();
  const width = r.getNumColumns();
  const leftWidth = Math.min(3, Math.max(2, width - 1));
  const rightWidth = width - leftWidth;

  sh.getRange(row, col, 1, width)
    .merge()
    .setValue(title)
    .setBackground(accent)
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setHorizontalAlignment("LEFT");

  sh.getRange(row + 1, col, 2, leftWidth)
    .merge()
    .setFormula(opsFormula_(valueFormula))
    .setFontSize(22)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB")
    .setHorizontalAlignment("CENTER");

  const rightRange = sh.getRange(row + 1, col + leftWidth, 2, rightWidth);
  if (rightWidth > 1) rightRange.merge();
  rightRange
    .setFormula(opsFormula_(subFormula))
    .setFontColor("#CBD5E1")
    .setVerticalAlignment("MIDDLE");
}

function buildOpsChecklistPanel_(sh, cfg) {
  const c = cfg.startCol;
  const tRow = cfg.rows.title;
  const hRow = cfg.rows.header;
  const dRow = cfg.rows.dataStart;
  const numRows = cfg.items.length;
  const endRow = dRow + numRows - 1;
  const panelRange = sh.getRange(tRow, c, 13, 5);

  panelRange
    .setBackground("#0F172A")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(tRow, c, 1, 5)
    .merge()
    .setValue(cfg.title)
    .setBackground(cfg.accent)
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setFontSize(11)
    .setHorizontalAlignment("LEFT");

  sh.getRange(tRow + 1, c, 1, 5)
    .merge()
    .setValue(cfg.subtitle)
    .setBackground("#0F172A")
    .setFontColor("#93C5FD")
    .setBorder(false, true, true, true, false, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  const headers = [["Done", "Task", "When", "Target", "Notes"]];
  sh.getRange(hRow, c, 1, 5)
    .setValues(headers)
    .setBackground("#111827")
    .setFontColor("#E5E7EB")
    .setFontWeight("bold")
    .setHorizontalAlignment("CENTER");

  // Data rows values
  const values = cfg.items.map(item => [false, item[0], item[1], item[2], item[3] || ""]);
  sh.getRange(dRow, c, numRows, 5).setValues(values);

  // Checkboxes in first column
  sh.getRange(dRow, c, numRows, 1).insertCheckboxes();

  // Styling by columns
  sh.getRange(dRow, c, numRows, 1).setHorizontalAlignment("CENTER").setBackground("#0B1220");
  sh.getRange(dRow, c + 1, numRows, 1).setBackground("#0C1528").setHorizontalAlignment("LEFT");
  sh.getRange(dRow, c + 2, numRows, 1).setBackground("#10162A").setHorizontalAlignment("CENTER");
  sh.getRange(dRow, c + 3, numRows, 1).setBackground("#0A1A17").setHorizontalAlignment("LEFT");
  sh.getRange(dRow, c + 4, numRows, 1).setBackground("#171125").setHorizontalAlignment("LEFT");
  sh.getRange(dRow, c, numRows, 5).setFontColor("#E5E7EB").setVerticalAlignment("MIDDLE");

  // Zebra on checklist rows (soft overlay by alternating border accent)
  for (let r = dRow; r <= endRow; r++) {
    sh.setRowHeight(r, 26);
    if ((r - dRow) % 2 === 1) {
      sh.getRange(r, c + 1, 1, 1).setBackground("#10203B");
      sh.getRange(r, c + 4, 1, 1).setBackground("#22173B");
    }
  }

  // Footer block with progress formulas and mini bar
  const footerTop = endRow + 2;
  sh.getRange(footerTop, c, 1, 5)
    .merge()
    .setValue("Progress")
    .setBackground("#111827")
    .setFontColor("#F9FAFB")
    .setFontWeight("bold");

  const checkboxCol = colToLetter_(c);
  const taskCol = colToLetter_(c + 1);
  const doneRange = `${checkboxCol}${dRow}:${checkboxCol}${endRow}`;
  const taskRange = `${taskCol}${dRow}:${taskCol}${endRow}`;

  sh.getRange(footerTop + 1, c, 2, 2)
    .merge()
    .setFormula(opsFormula_(`=IFERROR(ROUND(COUNTIF(${doneRange},TRUE)/COUNTA(${taskRange})*100,0),0)&"%"`))
    .setFontSize(18)
    .setFontWeight("bold")
    .setHorizontalAlignment("CENTER")
    .setBackground("#0F172A")
    .setFontColor("#F9FAFB");

  sh.getRange(footerTop + 1, c + 2, 2, 3)
    .merge()
    .setFormula(opsFormula_(`="Done " & COUNTIF(${doneRange},TRUE) & "/" & COUNTA(${taskRange}) & " • Pending " & MAX(COUNTA(${taskRange})-COUNTIF(${doneRange},TRUE),0)`))
    .setBackground("#0F172A")
    .setFontColor("#CBD5E1");

  const barRow = footerTop + 3;
  const pctExpr = `IFERROR(ROUND(COUNTIF(${doneRange},TRUE)/COUNTA(${taskRange})*20,0),0)`;
  sh.getRange(barRow, c, 1, 5)
    .merge()
    .setFormula(opsFormula_(`=REPT("█",${pctExpr})&REPT("░",20-${pctExpr})`))
    .setBackground("#0F172A");

  sh.setRowHeight(tRow, 30);
  sh.setRowHeight(tRow + 1, 24);
  sh.setRowHeight(hRow, 24);
  sh.setRowHeight(footerTop, 24);
  sh.setRowHeights(footerTop + 1, 2, 24);
  sh.setRowHeight(barRow, 18);
}

function applyOperatingManualRules_(sh) {
  const rules = [];

  // Completed item highlighting + strike-through illusion (color shift) per panel
  [
    { done: "B", taskStart: "C", taskEnd: "F", rows: "18:23", bg: "#052E22", fg: "#BBF7D0" },
    { done: "H", taskStart: "I", taskEnd: "L", rows: "18:23", bg: "#2E1065", fg: "#E9D5FF" },
    { done: "N", taskStart: "O", taskEnd: "R", rows: "18:23", bg: "#3F1D0A", fg: "#FDE68A" }
  ].forEach((p) => {
    for (let r = 18; r <= 23; r++) {
      rules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied(`=$${p.done}${r}=TRUE`)
          .setRanges([sh.getRange(`${p.taskStart}${r}:${p.taskEnd}${r}`)])
          .setBackground(p.bg)
          .setFontColor(p.fg)
          .build()
      );
    }
  });

  sh.setConditionalFormatRules(rules);
}

function backupOperatingManualState_(sh) {
  // Phase 2A+: preserve checklist values + meta values across rebuilds.
  // If sheet is new or malformed, return null-safe payload.
  try {
    const panels = {
      daily: sh.getRange("B18:F23").getValues(),
      weekly: sh.getRange("H18:L23").getValues(),
      monthly: sh.getRange("N18:R23").getValues(),
    };
    let meta = null;
    try { meta = sh.getRange("B40:C47").getValues(); } catch (e) {}
    return { panels, meta };
  } catch (e) {
    return { panels: null, meta: null };
  }
}

function restoreOperatingManualState_(sh, state) {
  if (!state || !state.panels) return;

  restoreOpsPanelValues_(sh, "B18:F23", state.panels.daily);
  restoreOpsPanelValues_(sh, "H18:L23", state.panels.weekly);
  restoreOpsPanelValues_(sh, "N18:R23", state.panels.monthly);
}

function restoreOpsPanelValues_(sh, a1, values) {
  if (!values || !values.length) return;
  const range = sh.getRange(a1);
  const rows = range.getNumRows();
  const cols = range.getNumColumns();

  const safe = [];
  for (let r = 0; r < rows; r++) {
    const src = values[r] || [];
    const row = [];
    for (let c = 0; c < cols; c++) {
      let v = src[c];
      if (c === 0) v = (v === true); // checkbox column must stay boolean
      if (v === undefined || v === null) v = (c === 0 ? false : "");
      row.push(v);
    }
    safe.push(row);
  }

  range.setValues(safe);
}
