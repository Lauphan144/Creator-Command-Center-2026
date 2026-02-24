/** P3 observability: lightweight runtime profiling for heavy flows */

var PERF_OBS_ = {
  installed: false,
  installing: false,
  configCheckedAt: 0,
  configEnabled: false,
};

var PERF_LOG_SHEET_NAME_ = "Perf_Log";
var PERF_LOG_HEADERS_ = [
  "ts",
  "function_name",
  "duration_ms",
  "status",
  "error_message",
  "active_sheet",
  "trigger",
];

function ensurePerfWrappersInstalled_() {
  if (PERF_OBS_.installed || PERF_OBS_.installing) return;
  PERF_OBS_.installing = true;
  try {
    [
      "uiBuildDashboard",
      "weeklyBuild_",
      "apiKpiAutofillByDate",
      "apiKpiSidebarStats",
      "uiUpgradeKpiDailyStudio",
      "buildOperatingManualSheet_",
      "syncOperatingManual_",
      "uiApplyThemePro",
      "setupResetCore_",
    ].forEach(wrapPerfTarget_);
    PERF_OBS_.installed = true;
  } finally {
    PERF_OBS_.installing = false;
  }
}

function wrapPerfTarget_(fnName) {
  var root = getPerfGlobal_();
  var fn = root && root[fnName];
  if (typeof fn !== "function") return;
  if (fn.__perfWrapped__) return;

  var wrapped = function () {
    var startedAt = new Date();
    var status = "ok";
    var errMsg = "";
    try {
      return fn.apply(this, arguments);
    } catch (err) {
      status = "error";
      errMsg = perfErrorMessage_(err);
      throw err;
    } finally {
      try {
        recordPerfMetric_(fnName, startedAt, new Date(), status, errMsg);
      } catch (logErr) {
        // Never break product flows because of profiling.
      }
    }
  };

  wrapped.__perfWrapped__ = true;
  wrapped.__perfOriginal__ = fn;
  root[fnName] = wrapped;
}

function recordPerfMetric_(fnName, startedAt, endedAt, status, errMsg) {
  if (!isPerfLoggingEnabled_()) return;
  var durationMs = Math.max(0, endedAt.getTime() - startedAt.getTime());
  var ss = SpreadsheetApp.getActive();
  var activeSheet = "";
  try {
    var sh = ss.getActiveSheet();
    activeSheet = sh ? sh.getName() : "";
  } catch (e) {}

  var row = [
    new Date(),
    fnName,
    durationMs,
    status,
    errMsg || "",
    activeSheet,
    inferPerfTrigger_(),
  ];

  appendPerfLogRow_(row);
}

function isPerfLoggingEnabled_() {
  var now = Date.now();
  if (now - PERF_OBS_.configCheckedAt < 15000) return !!PERF_OBS_.configEnabled;

  PERF_OBS_.configCheckedAt = now;
  PERF_OBS_.configEnabled = false;
  try {
    var settings = apiGetSettings();
    PERF_OBS_.configEnabled = String(settings.perf_log_enabled || "no").toLowerCase() === "yes";
  } catch (e) {
    PERF_OBS_.configEnabled = false;
  }
  return !!PERF_OBS_.configEnabled;
}

function appendPerfLogRow_(row) {
  var sh = ensurePerfLogSheet_();
  sh.appendRow(row);
  var r = sh.getLastRow();
  try {
    sh.getRange(r, 1).setNumberFormat("yyyy-mm-dd hh:mm:ss");
    sh.getRange(r, 3).setNumberFormat("0");
  } catch (e) {}
}

function ensurePerfLogSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(PERF_LOG_SHEET_NAME_);
  if (!sh) {
    sh = ss.insertSheet(PERF_LOG_SHEET_NAME_);
  }

  var hasHeader = sh.getLastRow() >= 1 && sh.getLastColumn() >= PERF_LOG_HEADERS_.length;
  var currentHeader = hasHeader ? sh.getRange(1, 1, 1, PERF_LOG_HEADERS_.length).getValues()[0] : [];
  var headerMismatch = !hasHeader || PERF_LOG_HEADERS_.some(function (h, i) {
    return String(currentHeader[i] || "") !== h;
  });

  if (headerMismatch) {
    sh.getRange(1, 1, 1, PERF_LOG_HEADERS_.length).setValues([PERF_LOG_HEADERS_]);
    try { styleHeader_(sh, 1, PERF_LOG_HEADERS_.length); } catch (e) {}
    try { sh.setFrozenRows(1); } catch (e) {}
    try { sh.autoResizeColumns(1, PERF_LOG_HEADERS_.length); } catch (e) {}
  }
  return sh;
}

function inferPerfTrigger_() {
  // Best-effort only: useful for debugging whether a call came from menu/sidebar.
  try {
    var activeSheet = SpreadsheetApp.getActive().getActiveSheet();
    var name = activeSheet ? activeSheet.getName() : "";
    return name ? ("sheet:" + name) : "unknown";
  } catch (e) {
    return "unknown";
  }
}

function perfErrorMessage_(err) {
  if (!err) return "";
  if (err && err.message) return String(err.message);
  return String(err);
}

function getPerfGlobal_() {
  try {
    if (typeof globalThis !== "undefined") return globalThis;
  } catch (e) {}
  try {
    return this;
  } catch (e) {}
  return {};
}

// Install wrappers on every execution context (menu/sidebar/API calls all run separately in GAS).
try { ensurePerfWrappersInstalled_(); } catch (e) {}
