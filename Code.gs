const SPREADSHEET_ID = "16JC3NxtZQ-9JFLYR5rkT-SP3en5ekE4-ZLXWJxh_o_E";
const SHEET_NAME = "Results";
const SECRET_KEY = "SANTA-RESULTS-2026";

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (data.key !== SECRET_KEY) return json_({ ok: false, error: "Unauthorised" });

    // Staff control room: broadcast a Grinch interruption to team terminals.
    if (data.action === "grinch") {
      const message = String(data.message || "").trim().slice(0, 300);
      if (!message) return json_({ ok: false, error: "Message required" });
      const event = { id: Date.now(), message: message };
      PropertiesService.getScriptProperties().setProperty("GRINCH_EVENT", JSON.stringify(event));
      return json_({ ok: true, event: event });
    }

    const team = String(data.team || "").trim().slice(0, 32);
    const points = Math.max(0, Math.min(500, Number(data.points) || 0));
    const completed = Math.max(0, Math.min(4, Number(data.completed) || 0));
    const elapsed = Math.max(0, Number(data.elapsed) || 0);
    if (!team || completed !== 4) return json_({ ok: false, error: "Invalid result" });

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) sh.appendRow(["Team", "Points", "Systems completed", "Elapsed seconds", "Finished (ISO)"]);

    const values = sh.getDataRange().getValues();
    const key = team.toLowerCase();
    const row = values.findIndex((r, i) => i > 0 && String(r[0]).trim().toLowerCase() === key);
    const record = [team, points, completed, elapsed, data.finished || new Date().toISOString()];
    if (row > 0) sh.getRange(row + 1, 1, 1, record.length).setValues([record]);
    else sh.appendRow(record);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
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
    sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => results.push({
      team: String(r[0]), points: Number(r[1]), completed: Number(r[2]),
      elapsed: Number(r[3]), finished: String(r[4])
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