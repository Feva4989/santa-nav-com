const SPREADSHEET_ID = "16JC3NxtZQ-9JFLYR5rkT-SP3en5ekE4-ZLXWJxh_o_E";
const SHEET_NAME = "Results";
const SECRET_KEY = "SANTA-RESULTS-2026";

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (data.key !== SECRET_KEY) return json_({ ok: false, error: "Unauthorised" });

    if (data.action === "grinch") {
      const message = String(data.message || "").trim().slice(0, 300);
      const clientId = String(data.clientId || "").slice(0, 100);
      if (!message || !clientId) return json_({ ok: false, error: "Message and request ID required" });
      const allowed = ["freeze", "time", "scramble", "none"];
      const requested = String(data.sabotage || "none");
      const sabotage = allowed.indexOf(requested) >= 0 ? requested : "none";
      const event = { id: Date.now(), message: message, clientId: clientId, sabotage: sabotage };
      PropertiesService.getScriptProperties().setProperty("GRINCH_EVENT", JSON.stringify(event));
      return json_({ ok: true, event: event });
    }

    const team = String(data.team || "").trim().slice(0, 32);
    const points = Number(data.points);
    const completed = Number(data.completed);
    const elapsed = Number(data.elapsed);
    const submissionId = String(data.submissionId || "").slice(0, 100);
    if (!team || !submissionId || completed !== 4 || !Number.isFinite(points) ||
        points < 0 || points > 500 || !Number.isFinite(elapsed) || elapsed < 0) {
      return json_({ ok: false, error: "Invalid result" });
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Team", "Points", "Systems completed", "Elapsed seconds", "Finished (ISO)", "Submission ID"]);
    } else if (String(sh.getRange(1, 6).getValue()) !== "Submission ID") {
      sh.getRange(1, 6).setValue("Submission ID");
    }

    const values = sh.getDataRange().getValues();
    const key = team.toLowerCase();
    const row = values.findIndex((r, i) => i > 0 && String(r[0]).trim().toLowerCase() === key);
    const record = [team, points, completed, elapsed, data.finished || new Date().toISOString(), submissionId];
    if (row > 0) sh.getRange(row + 1, 1, 1, record.length).setValues([record]);
    else sh.appendRow(record);
    return json_({ ok: true, submissionId: submissionId });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== SECRET_KEY) return output_({ error: "Unauthorised" }, p.callback);

  if (p.mode === "grinch") {
    const raw = PropertiesService.getScriptProperties().getProperty("GRINCH_EVENT");
    const event = raw ? JSON.parse(raw) : null;
    const since = Number(p.since) || 0;
    return output_({ event: event && event.id > since ? event : null }, p.callback);
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_NAME);
  const results = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => results.push({
      team: String(r[0]), points: Number(r[1]), completed: Number(r[2]),
      elapsed: Number(r[3]), finished: String(r[4]), submissionId: String(r[5] || "")
    }));
  }
  results.sort((a, b) => b.points - a.points || a.elapsed - b.elapsed);
  return output_({ results: results }, p.callback);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function output_(obj, cb) {
  const body = JSON.stringify(obj);
  if (cb && /^[A-Za-z0-9_]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + "(" + body + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}