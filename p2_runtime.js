/** P2 runtime/performance helpers (phase 1)
 *  - Header-aware table reads (supports KPI_Daily studio layout)
 *  - onEdit auto-heal guard to reduce formatting overhead on bulk edits
 */

const P2_RUNTIME = {
  HEADER_SCAN_ROWS: 30,
  ON_EDIT_MAX_CELLS: 50,
};

function shouldAutoHealOnEdit_(e) {
  if (!e || !e.range) return false;
  const r = e.range;
  const sh = r.getSheet();
  const name = sh.getName();

  // Only managed sheets with row-level auto-heal handlers.
  const allowed = new Set([
    APP.SHEETS.IDEAS,
    APP.SHEETS.CONTENT,
    APP.SHEETS.VIDEOS,
    APP.SHEETS.KPI_DAILY,
    APP.SHEETS.DEALS,
    APP.SHEETS.TASKS,
    APP.SHEETS.OPERATING_LOG,
  ]);
  if (!allowed.has(name)) return false;

  // Skip headers and bulk pastes/large edits.
  if (r.getNumRows() < 1 || r.getNumColumns() < 1) return false;
  if (r.getNumRows() !== 1) return false;
  if ((r.getNumRows() * r.getNumColumns()) > P2_RUNTIME.ON_EDIT_MAX_CELLS) return false;

  const row = r.getRow();
  if (row < 2) return false;

  // KPI studio sheet has console rows above DB zone. Skip those.
  if (name === APP.SHEETS.KPI_DAILY && isKpiStudioLayout_(sh) && row < KPI_UI.DB_START_ROW) {
    return false;
  }

  return true;
}

function readTableRows_(sheetName, opts) {
  const sh = getSheet_(sheetName);
  const o = opts || {};
  const selectedHeaders = (o.selectHeaders || []).slice();
  const requiredHeaders = Array.from(new Set([].concat(o.requiredHeaders || [], selectedHeaders)));
  const table = findTableHeader_(sh, requiredHeaders);
  if (!table) return [];

  const lastRow = sh.getLastRow();
  if (lastRow <= table.headerRow) return [];
  const numRows = lastRow - table.headerRow;
  const rows = sh.getRange(table.headerRow + 1, 1, numRows, table.lastCol).getValues();

  const out = [];
  const eq = o.whereEquals || null;
  const whereFn = typeof o.whereFn === "function" ? o.whereFn : null;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (isBlankRow_(row)) continue;

    if (eq) {
      let matched = true;
      for (const key in eq) {
        const idx = table.indexByHeader[key];
        if (idx === undefined) throw new Error(`Missing where column: ${key} in ${sheetName}`);
        if (String(row[idx]) !== String(eq[key])) {
          matched = false;
          break;
        }
      }
      if (!matched) continue;
    }

    const obj = {};
    const cols = selectedHeaders.length ? selectedHeaders : table.headers;
    for (let c = 0; c < cols.length; c++) {
      const h = cols[c];
      const idx = table.indexByHeader[h];
      obj[h] = idx === undefined ? "" : row[idx];
    }

    if (whereFn && !whereFn(obj, row, table)) continue;
    out.push(obj);
  }

  return out;
}

function findTableHeader_(sh, requiredHeaders) {
  const lastCol = sh.getLastColumn();
  const lastRow = sh.getLastRow();
  if (lastCol < 1 || lastRow < 1) return null;

  const scanRows = Math.min(lastRow, P2_RUNTIME.HEADER_SCAN_ROWS);
  const grid = sh.getRange(1, 1, scanRows, lastCol).getValues();
  const req = (requiredHeaders || []).map((h) => String(h || "").trim()).filter(Boolean);

  for (let r = 0; r < grid.length; r++) {
    const headers = grid[r].map((h) => String(h || "").trim());
    const indexByHeader = {};
    headers.forEach((h, i) => {
      if (h && indexByHeader[h] === undefined) indexByHeader[h] = i;
    });
    const hasAll = req.every((h) => indexByHeader[h] !== undefined);
    if (!hasAll) continue;
    return {
      headerRow: r + 1,
      headers,
      indexByHeader,
      lastCol,
    };
  }
  return null;
}

function isBlankRow_(row) {
  for (let i = 0; i < row.length; i++) {
    if (String(row[i] || "").trim() !== "") return false;
  }
  return true;
}
