/** Web App MVP entrypoint + bootstrap APIs */

function doGet(e) {
  return renderHtmlTemplate_("WebApp", `${APP.NAME} Web App`);
}

function apiGetWebAppBootstrap() {
  const ss = SpreadsheetApp.getActive();
  const settings = safeApiCall_(apiGetSettings, {});
  const adminPolicy = getWebAppAdminPolicy_(settings);
  const sheets = ss.getSheets().map((sh) => ({
    name: sh.getName(),
    gid: sh.getSheetId(),
    url: `${ss.getUrl()}#gid=${sh.getSheetId()}`,
  }));

  return {
    ok: true,
    app: {
      name: APP.NAME,
      version: APP.VERSION,
    },
    spreadsheet: {
      id: ss.getId(),
      name: ss.getName(),
      url: ss.getUrl(),
    },
    settings: {
      timezone: settings.timezone || Session.getScriptTimeZone(),
    },
    admin_policy: adminPolicy,
    sheets,
    generated_at: new Date().toISOString(),
  };
}

function apiGetSheetLinks() {
  const ss = SpreadsheetApp.getActive();
  const links = {};
  ss.getSheets().forEach((sh) => {
    links[sh.getName()] = `${ss.getUrl()}#gid=${sh.getSheetId()}`;
  });
  return {
    ok: true,
    spreadsheet_url: ss.getUrl(),
    sheets: links,
  };
}

function enforceAdminApiAccess_() {
  const settings = safeApiCall_(apiGetSettings, {});
  const policy = getWebAppAdminPolicy_(settings);

  // No policy configured => keep backward-compatible behavior (allow).
  if (!policy.configured || policy.mode === "no_policy") {
    return { ok: true, mode: "no_policy" };
  }

  // Explicitly deny if user is not on allowlist.
  if (policy.mode === "denied") {
    throw new Error("Admin API access denied by policy (admin_allowed_emails).");
  }

  // If email is unavailable but policy exists, fail closed for admin APIs.
  if (policy.mode === "unknown_user") {
    throw new Error("Admin API access denied: active user email unavailable under current deployment mode.");
  }

  if (policy.mode === "allowed") {
    return { ok: true, mode: "allowed", email: policy.active_user_email || "" };
  }

  throw new Error("Admin API access denied.");
}

function safeApiCall_(fn, fallback) {
  try {
    return fn() || fallback;
  } catch (e) {
    return fallback;
  }
}

function getWebAppAdminPolicy_(settingsMap) {
  const settings = settingsMap || {};
  const raw = String(settings.admin_allowed_emails || "").trim();
  const allowlist = parseEmailAllowlist_(raw);
  const activeUserEmail = getSafeUserEmail_(Session.getActiveUser && Session.getActiveUser());
  const effectiveUserEmail = getSafeUserEmail_(Session.getEffectiveUser && Session.getEffectiveUser());

  let mode = "no_policy";
  let isAllowed = null;
  let message = "No admin email policy configured. UI admin lock can be unlocked manually.";

  if (allowlist.length > 0) {
    if (activeUserEmail) {
      isAllowed = allowlist.includes(activeUserEmail.toLowerCase());
      mode = isAllowed ? "allowed" : "denied";
      message = isAllowed
        ? `Active user ${activeUserEmail} is allowed for admin UI.`
        : `Active user ${activeUserEmail} is not in admin_allowed_emails.`;
    } else {
      mode = "unknown_user";
      message = "Admin policy configured, but active user email is unavailable in this deployment mode.";
    }
  }

  return {
    configured: allowlist.length > 0,
    mode, // no_policy | allowed | denied | unknown_user
    allowlist_count: allowlist.length,
    active_user_email: activeUserEmail,
    effective_user_email: effectiveUserEmail,
    active_user_is_allowed: isAllowed,
    message,
  };
}

function parseEmailAllowlist_(raw) {
  return String(raw || "")
    .split(",")
    .map((s) => String(s || "").trim().toLowerCase())
    .filter(Boolean)
    .filter((v, i, arr) => arr.indexOf(v) === i);
}

function getSafeUserEmail_(userObj) {
  try {
    if (!userObj || typeof userObj.getEmail !== "function") return "";
    return String(userObj.getEmail() || "").trim();
  } catch (e) {
    return "";
  }
}
