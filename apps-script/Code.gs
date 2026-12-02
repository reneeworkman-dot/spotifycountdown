/**
 * Publishes COMBINED TRACKER into the GitHub Pages repo once a day.
 * The sheet stays the source of truth. The site never uses a public share link.
 *
 * Bound to spreadsheet 1EPC0_zZqxSOaLFU2AYdLIFswK5CtH7h_APms0nGVZfw.
 * Extensions → Apps Script, paste this file over Code.gs, and paste appsscript.json
 * over the manifest (Project Settings → Show "appsscript.json" manifest file).
 *
 * One-time setup:
 * 1. GitHub → Settings → Developer settings → Fine-grained tokens → Generate.
 *    Resource owner: reneeworkman-dot. Only repository: spotifycountdown.
 *    Permissions: Contents, Read and write. Nothing else.
 * 2. Apps Script → Project Settings → Script properties → Add
 *    GITHUB_TOKEN = that token. Do not paste the token into the code.
 * 3. Choose install, Run, and Allow. That is the authorization click.
 *    install publishes once, then every day around 9:00am America/Los_Angeles.
 */
var SPREADSHEET_ID = "1EPC0_zZqxSOaLFU2AYdLIFswK5CtH7h_APms0nGVZfw";
var SHEET_NAME = "COMBINED TRACKER";
var REPO = "reneeworkman-dot/spotifycountdown";
var BRANCH = "main";
var FILE_PATH = "data/combined-tracker.json";
var DATE_HEADERS = {
  "Countdown Start": true,
  "Countdown End": true,
  "Release Date": true,
  "Grid Match Date": true
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("S4A export")
    .addItem("Publish COMBINED TRACKER", "exportCombinedTracker")
    .addItem("Install daily 9am publish", "install")
    .addToUi();
}

function install() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "exportCombinedTracker") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("exportCombinedTracker")
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .inTimezone("America/Los_Angeles")
    .create();
  exportCombinedTracker();
}

function exportCombinedTracker() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
    if (!token) {
      throw new Error(
        "Set script property GITHUB_TOKEN to a fine-grained PAT with Contents read and write on " + REPO + " only, then run install again."
      );
    }
    var payload = buildPayload();
    var current = githubGet(token);
    if (current && current.table && JSON.stringify(current.table) === JSON.stringify(payload.table)) {
      console.log("COMBINED TRACKER unchanged; no commit.");
      return;
    }
    githubPut(token, payload, current && current.sha);
  } finally {
    lock.releaseLock();
  }
}

function buildPayload() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("Tab " + SHEET_NAME + " was not in the spreadsheet.");
  var values = sheet.getDataRange().getValues();
  if (!values.length) throw new Error(SHEET_NAME + " is empty.");
  var headers = values[0].map(function (cell) {
    return String(cell == null ? "" : cell).trim();
  });
  var tz = ss.getSpreadsheetTimeZone() || "America/Los_Angeles";
  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var source = values[r];
    var any = false;
    var cells = [];
    for (var c = 0; c < headers.length; c++) {
      var value = c < source.length ? source[c] : "";
      if (value !== "" && value != null) any = true;
      cells.push(cellJson(value, headers[c], tz));
    }
    if (any) rows.push({ c: cells });
  }
  return {
    sheet: SHEET_NAME,
    spreadsheetId: SPREADSHEET_ID,
    exportedAt: isoNow("America/Los_Angeles"),
    table: {
      cols: headers.map(function (label) { return { label: label }; }),
      rows: rows
    }
  };
}

function isoNow(tz) {
  var now = new Date();
  var stamp = Utilities.formatDate(now, tz, "yyyy-MM-dd'T'HH:mm:ss");
  var zone = String(Utilities.formatDate(now, tz, "Z"));
  var match = zone.match(/([+-]\d{2})(\d{2})/);
  if (!match) return stamp;
  return stamp + match[1] + ":" + match[2];
}

function cellJson(value, header, tz) {
  if (value === "" || value == null) return null;
  if (DATE_HEADERS[header]) {
    if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
      return { v: Utilities.formatDate(value, tz, "yyyy-MM-dd") };
    }
    return { v: String(value) };
  }
  if (typeof value === "number" && isFinite(value)) return { v: value };
  if (typeof value === "boolean") return { v: value };
  return { v: String(value) };
}

function githubGet(token) {
  var response = UrlFetchApp.fetch(contentsUrl() + "?ref=" + encodeURIComponent(BRANCH), {
    method: "get",
    headers: githubHeaders(token),
    muteHttpExceptions: true
  });
  var code = response.getResponseCode();
  if (code === 404) return null;
  if (code !== 200) throw new Error("GitHub read failed (" + code + "). " + safeBody(response));
  var body = JSON.parse(response.getContentText());
  var text = Utilities.newBlob(Utilities.base64Decode(body.content)).getDataAsString();
  var parsed = JSON.parse(text);
  parsed.sha = body.sha;
  return parsed;
}

function githubPut(token, payload, sha) {
  var text = JSON.stringify(payload);
  var body = {
    message: "Update COMBINED TRACKER export",
    content: Utilities.base64Encode(text, Utilities.Charset.UTF_8).replace(/[\r\n]/g, ""),
    branch: BRANCH
  };
  if (sha) body.sha = sha;
  var response = UrlFetchApp.fetch(contentsUrl(), {
    method: "put",
    contentType: "application/json",
    headers: githubHeaders(token),
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  var code = response.getResponseCode();
  if (code === 200 || code === 201) {
    console.log("Published COMBINED TRACKER (" + payload.table.rows.length + " rows).");
    return;
  }
  var message = safeBody(response);
  if (/has not changed|identical/i.test(message)) {
    console.log("COMBINED TRACKER unchanged; no commit.");
    return;
  }
  throw new Error("GitHub write failed (" + code + "). " + message);
}

function contentsUrl() {
  return "https://api.github.com/repos/" + REPO + "/contents/" + FILE_PATH.split("/").map(encodeURIComponent).join("/");
}

function githubHeaders(token) {
  return {
    Authorization: "Bearer " + token,
    Accept: "application/vnd.github+json",
    "X-GitHub-Api-Version": "2022-11-28",
    "User-Agent": "s4a-countdown-export"
  };
}

function safeBody(response) {
  return response.getContentText().slice(0, 500).replace(/ghp_[A-Za-z0-9]+/g, "[token]");
}
