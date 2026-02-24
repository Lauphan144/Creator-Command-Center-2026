/** Operating Manual sync/meta/log domain (P3 split) */

function syncOperatingManual_(showAlert, logNoopSnapshot) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(APP.SHEETS.OPERATING_MANUAL);
  if (!sh) {
    if (showAlert) SpreadsheetApp.getUi().alert("Missing Operating_Manual sheet. Run Build Operating Manual first.");
    return { ok: false, reason: "missing_sheet" };
  }

  ensureOperatingManualMeta_(sh);

  const now = new Date();
  const current = currentOperatingCycleKeys_(now);
  const meta = readOperatingManualMeta_(sh);
  const panelCfg = operatingManualPanelConfigs_();
  const logRows = [];
  const changed = [];

  ["daily", "weekly", "monthly"].forEach((cycle) => {
    const cfg = panelCfg[cycle];
    const prevKey = normalizeOperatingCycleKey_(cycle, meta[`${cycle}_cycle_key`]);
    const nextKey = String(current[`${cycle}_cycle_key`]);

    if (!prevKey) {
      // First sync after build: initialize and snapshot baseline (optional one-time log)
      writeOperatingManualMetaValue_(sh, `${cycle}_cycle_key`, nextKey);
      const snap = readOperatingManualPanelSnapshot_(sh, cfg);
      logRows.push(operatingLogRow_(now, cycle, nextKey, "init_sync", snap, "Initial sync baseline"));
      changed.push(`${cycle}:init`);
      return;
    }

    if (prevKey !== nextKey) {
      // Snapshot the completed state of the previous cycle BEFORE reset
      const snapPrev = readOperatingManualPanelSnapshot_(sh, cfg);
      logRows.push(operatingLogRow_(now, cycle, prevKey, "rollover", snapPrev, `Rollover to ${nextKey}`));

      resetOperatingManualPanelCycle_(sh, cfg);
      writeOperatingManualMetaValue_(sh, `${cycle}_cycle_key`, nextKey);
      changed.push(`${cycle}:${prevKey}→${nextKey}`);
      return;
    }
  });

  if (!changed.length && logNoopSnapshot) {
    ["daily", "weekly", "monthly"].forEach((cycle) => {
      const cfg = panelCfg[cycle];
      const key = current[`${cycle}_cycle_key`];
      const snap = readOperatingManualPanelSnapshot_(sh, cfg);
      logRows.push(operatingLogRow_(now, cycle, key, "manual_sync", snap, "Manual snapshot"));
    });
    changed.push("manual_snapshot");
  }

  if (logRows.length) appendOperatingLogRows_(logRows);

  writeOperatingManualMetaValue_(sh, "last_sync_at", now);
  writeOperatingManualMetaValue_(sh, "last_sync_summary", changed.length ? changed.join(" | ") : "no_change");
  renderOperatingManualStatusStrip_(sh);

  const result = {
    ok: true,
    changes: changed,
    log_rows: logRows.length,
    current
  };

  if (showAlert) {
    const msg = changed.length
      ? `Operating Manual synced ✅\n${changed.join("\n")}\nLog rows: ${logRows.length}`
      : "Operating Manual synced ✅\nNo cycle rollover detected.";
    SpreadsheetApp.getUi().alert(msg);
  }
  return result;
}

function operatingManualPanelConfigs_() {
  return {
    daily:   { startCol: 2,  startRow: 18, numRows: 6, numCols: 5, name: "Daily" },
    weekly:  { startCol: 8,  startRow: 18, numRows: 6, numCols: 5, name: "Weekly" },
    monthly: { startCol: 14, startRow: 18, numRows: 6, numCols: 5, name: "Monthly" },
  };
}

function currentOperatingCycleKeys_(now) {
  const d = now || new Date();
  const tz = Session.getScriptTimeZone();
  return {
    daily_cycle_key: Utilities.formatDate(d, tz, "yyyy-MM-dd"),
    weekly_cycle_key: isoWeekKey_(d),
    monthly_cycle_key: Utilities.formatDate(d, tz, "yyyy-MM"),
  };
}

function ensureOperatingManualMeta_(sh, preservedMetaGrid) {
  // Hidden system rows for cycle rollover state
  sh.getRange("B40:C47")
    .setBackground("#0B1220")
    .setFontColor("#0B1220")
    .setFontSize(8)
    .setNumberFormat("@");

  const current = currentOperatingCycleKeys_(new Date());
  const baseRows = [
    ["meta_key", "value"],
    ["daily_cycle_key", current.daily_cycle_key],
    ["weekly_cycle_key", current.weekly_cycle_key],
    ["monthly_cycle_key", current.monthly_cycle_key],
    ["last_sync_at", ""],
    ["panel_version", "v1.0-phase2"],
    ["last_sync_summary", "init"],
    ["auto_sync_on_open", "yes"],
  ];
  sh.getRange("B40:C47").setValues(baseRows);

  if (preservedMetaGrid && preservedMetaGrid.length === 8) {
    // Restore only known keys to survive rebuilds; ignore malformed rows.
    const byKey = {};
    preservedMetaGrid.forEach((r) => { if (r && r[0]) byKey[String(r[0])] = r[1]; });
    ["daily_cycle_key","weekly_cycle_key","monthly_cycle_key","last_sync_at","panel_version","last_sync_summary","auto_sync_on_open"]
      .forEach((k, idx) => {
        if (byKey[k] !== undefined && byKey[k] !== null && byKey[k] !== "") {
          sh.getRange(41 + idx, 3).setValue(String(byKey[k]));
        }
      });
  }

  // Keep system rows hidden from users.
  sh.hideRows(40, 8);
}

function readOperatingManualMeta_(sh) {
  const rows = sh.getRange("B40:C47").getValues();
  const out = {};
  rows.forEach((r) => {
    const k = String(r[0] || "");
    if (k) out[k] = r[1];
  });
  return out;
}

function writeOperatingManualMetaValue_(sh, key, value) {
  const rows = sh.getRange("B40:B47").getValues().map(r => String(r[0] || ""));
  const idx = rows.indexOf(String(key));
  if (idx === -1) return false;
  const cell = sh.getRange(40 + idx, 3);
  if (/_cycle_key$/.test(String(key)) || key === "panel_version" || key === "last_sync_summary" || key === "auto_sync_on_open") {
    cell.setNumberFormat("@").setValue(String(value));
  } else {
    cell.setValue(value);
  }
  return true;
}

function renderOperatingManualStatusStrip_(sh) {
  const meta = readOperatingManualMeta_(sh);
  const current = currentOperatingCycleKeys_(new Date());
  const lastSync = meta.last_sync_at
    ? Utilities.formatDate(new Date(meta.last_sync_at), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
    : "never";

  const text =
    `Cycle Status • Daily: ${current.daily_cycle_key} (stored: ${normalizeOperatingCycleKey_("daily", meta.daily_cycle_key) || "-"})` +
    ` • Weekly: ${current.weekly_cycle_key} (stored: ${normalizeOperatingCycleKey_("weekly", meta.weekly_cycle_key) || "-"})` +
    ` • Monthly: ${current.monthly_cycle_key} (stored: ${normalizeOperatingCycleKey_("monthly", meta.monthly_cycle_key) || "-"})` +
    ` • Last sync: ${lastSync}`;

  sh.getRange("B15").setValue(text);
}

function readOperatingManualPanelSnapshot_(sh, cfg) {
  const values = sh.getRange(cfg.startRow, cfg.startCol, cfg.numRows, cfg.numCols).getValues();
  const rows = values.filter(r => String(r[1] || "").trim() !== "");
  const total = rows.length;
  const done = rows.filter(r => r[0] === true).length;
  const pending = Math.max(total - done, 0);
  const completion = total ? Math.round((done / total) * 100) : 0;
  const checkedItems = rows.filter(r => r[0] === true).map(r => String(r[1] || "")).join(" | ");
  const uncheckedItems = rows.filter(r => r[0] !== true).map(r => String(r[1] || "")).join(" | ");
  return {
    total_count: total,
    done_count: done,
    pending_count: pending,
    completion_pct: completion,
    checked_items: checkedItems,
    unchecked_items: uncheckedItems,
  };
}

function resetOperatingManualPanelCycle_(sh, cfg) {
  // Reset only checkbox and notes columns; preserve task definitions and targets.
  sh.getRange(cfg.startRow, cfg.startCol, cfg.numRows, 1).setValue(false);
  sh.getRange(cfg.startRow, cfg.startCol + 4, cfg.numRows, 1).clearContent();
}

function operatingLogRow_(ts, cycleType, cycleKey, eventType, snap, note) {
  return [
    ts,
    cycleType,
    cycleKey,
    eventType,
    Number(snap.done_count || 0),
    Number(snap.total_count || 0),
    Number(snap.pending_count || 0),
    Number(snap.completion_pct || 0),
    snap.checked_items || "",
    snap.unchecked_items || "",
    "v1.0-phase2",
    note || "",
  ];
}

function appendOperatingLogRows_(rows) {
  if (!rows || !rows.length) return;
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(APP.SHEETS.OPERATING_LOG);
  if (!sh) {
    sh = ss.insertSheet(APP.SHEETS.OPERATING_LOG);
    setupOperatingLog_();
    sh = ss.getSheetByName(APP.SHEETS.OPERATING_LOG);
  }
  // Ensure schema exists even if user deleted headers
  const header = String(sh.getRange(1, 1).getValue() || "");
  if (header !== "logged_at") setupOperatingLog_();

  const startRow = Math.max(sh.getLastRow() + 1, 2);
  sh.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  // Auto-heal log rows for dark theme readability
  for (let i = 0; i < rows.length; i++) {
    autoHealOperatingLogRow_(sh, startRow + i);
  }
}

function autoHealOperatingLogRow_(sh, row) {
  sh.setRowHeight(row, 24);
  sh.getRange(row, 1, 1, 12)
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("MIDDLE");

  const base = (row % 2 === 0) ? "#0E1A33" : "#0B1220";
  sh.getRange(row, 1, 1, 12).setBackground(base);
  sh.getRange(row, 1, 1, 4).setBackground(base);
  sh.getRange(row, 5, 1, 4).setBackground(base === "#0B1220" ? "#0A1A17" : "#0B221F");
  sh.getRange(row, 9, 1, 2).setBackground(base === "#0B1220" ? "#10162A" : "#15203D");
  sh.getRange(row, 11, 1, 2).setBackground(base === "#0B1220" ? "#171125" : "#211533");

  sh.getRange(row, 1, 1, 1).setNumberFormat("yyyy-mm-dd hh:mm:ss").setHorizontalAlignment("CENTER");
  sh.getRange(row, 2, 1, 3).setHorizontalAlignment("CENTER");
  sh.getRange(row, 5, 1, 4).setHorizontalAlignment("RIGHT");
  sh.getRange(row, 8, 1, 1).setNumberFormat("0\"%\"");
  sh.getRange(row, 9, 1, 2).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sh.getRange(row, 11, 1, 1).setHorizontalAlignment("CENTER");
  sh.getRange(row, 12, 1, 1).setHorizontalAlignment("LEFT").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function opsFormula_(formula) {
  // Locale-aware formula args: vi_VN and many non-English locales use ';' instead of ','.
  const locale = String(SpreadsheetApp.getActive().getSpreadsheetLocale() || "").toLowerCase();
  if (!locale || locale.startsWith("en")) return String(formula);
  return String(formula).replace(/,/g, ";");
}

function normalizeOperatingCycleKey_(cycleType, value) {
  if (value === null || value === undefined || value === "") return "";
  const tz = Session.getScriptTimeZone();

  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value)) {
    if (cycleType === "daily") return Utilities.formatDate(value, tz, "yyyy-MM-dd");
    if (cycleType === "monthly") return Utilities.formatDate(value, tz, "yyyy-MM");
    return String(value);
  }

  const raw = String(value);
  if (cycleType === "weekly") return raw;

  // Recover from values accidentally stored/displayed as full Date strings.
  const parsed = new Date(raw);
  if (!isNaN(parsed)) {
    if (cycleType === "daily") return Utilities.formatDate(parsed, tz, "yyyy-MM-dd");
    if (cycleType === "monthly") return Utilities.formatDate(parsed, tz, "yyyy-MM");
  }

  return raw;
}
