/**
 * Sierra Vista Charter High School: CAASPP review results
 *
 * Paste this whole file into Extensions > Apps Script on a new Google Sheet,
 * then deploy it as a web app (see README.md). Results go into a tab called "Results".
 *
 * The teacher password lives here, on Google's servers, so students can't
 * find it by viewing the website's source code.
 */
const TEACHER_PASSWORD = "SierraVista2027";

const SHEET_NAME = "Results";
const TEACHERS = ["Gilbert", "Parke", "Marie", "Ruiz", "Haro", "Terrel", "Luiz", "Wilding"];
const HEADERS = ["Completed", "Teacher", "Week", "First name", "Last name", "Q1", "Q2", "Q3", "Q4", "Q5", "Score (out of 5)"];
const LABELS = { first: "Correct (1st try)", second: "Correct (2nd try)", missed: "Missed" };
const CODES = { "Correct (1st try)": "first", "Correct (2nd try)": "second", "Missed": "missed" };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === "check") {
    const row = findRow_(sheet_(), p.week, p.teacher, p.first, p.last);
    return json_(row ? { done: true, completedAt: iso_(row[0]) } : { done: false });
  }
  if (p.action === "results") {
    if (p.pw !== TEACHER_PASSWORD) return json_({ error: "bad_password" });
    const values = sheet_().getDataRange().getValues().slice(1);
    const rows = values.filter(r => r[3]).map(r => ({
      completedAt: iso_(r[0]),
      teacher: String(r[1]),
      week: Number(r[2]),
      first: String(r[3]).replace(/^'/, ""),
      last: String(r[4]).replace(/^'/, ""),
      results: r.slice(5, 10).map(x => CODES[x] || "missed")
    }));
    return json_({ rows: rows });
  }
  return json_({ error: "unknown_action" });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    const week = Number(b.week);
    const results = Array.isArray(b.results) ? b.results : [];
    const first = clean_(b.first), last = clean_(b.last);
    if (!(week >= 1 && week <= 12) || TEACHERS.indexOf(b.teacher) < 0 || !first || !last || results.length !== 5) {
      return json_({ ok: false, error: "bad_request" });
    }
    const sh = sheet_();
    if (findRow_(sh, week, b.teacher, first, last)) return json_({ ok: false, error: "already_done" });
    const score = results.filter(x => x === "first" || x === "second").length;
    sh.appendRow([new Date(), b.teacher, week, safe_(first), safe_(last)]
      .concat(results.map(x => LABELS[x] || "Missed"))
      .concat([score]));
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: "server_error" });
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return sh;
}

function findRow_(sh, week, teacher, first, last) {
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (Number(v[i][2]) === Number(week) && norm_(v[i][1]) === norm_(teacher) &&
        norm_(v[i][3]) === norm_(first) && norm_(v[i][4]) === norm_(last)) return v[i];
  }
  return null;
}

function clean_(s) { return String(s || "").trim().replace(/\s+/g, " ").slice(0, 60); }
function norm_(s) { return clean_(s).replace(/^'/, "").toLowerCase(); }
// Stops a name like "=SUM(...)" from being treated as a spreadsheet formula.
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function iso_(d) { return d instanceof Date ? d.toISOString() : String(d); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
