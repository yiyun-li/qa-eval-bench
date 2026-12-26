/**
 * Google Apps Script Web App for receiving blinded QA evaluation submissions.
 *
 * Setup (2 minutes):
 * 1. Open https://sheets.new and create a new Google Sheet.
 * 2. Menu: Extensions -> Apps Script -> delete default code -> paste this entire file -> Save.
 * 3. Click "Deploy" -> "New deployment" -> Type: "Web app":
 *      - Execute as: Me
 *      - Who has access: Anyone
 *    Click Deploy -> Authorize -> Copy the Web App URL (ends with `/exec`).
 * 4. Send that `/exec` URL back so it can be wired into `index.html` (or pass via `?submit_url=...`).
 */

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!raw) {
      return _jsonOut({ ok: false, error: "empty body" });
    }
    var payload = JSON.parse(raw);
    if (!payload || typeof payload.ratings !== "object") {
      return _jsonOut({ ok: false, error: "missing ratings object" });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var nowIso = new Date().toISOString();

    // Tab 1: One row per submission (complete JSON backup for deterministic local scoring)
    var subSheet = ss.getSheetByName("Submissions");
    if (!subSheet) {
      subSheet = ss.insertSheet("Submissions");
      subSheet.appendRow([
        "received_utc",
        "exported_utc",
        "rater_id",
        "batch_scope",
        "content_display_mode",
        "n_rated",
        "dataset_sha256",
        "ratings_json"
      ]);
      subSheet.setFrozenRows(1);
    }
    subSheet.appendRow([
      nowIso,
      String(payload.exported_utc || ""),
      String(payload.rater_id || "anonymous"),
      String(payload.batch_scope || "all"),
      String(payload.content_display_mode || ""),
      Number(payload.n_rated || Object.keys(payload.ratings).length),
      String(payload.dataset_sha256 || ""),
      JSON.stringify(payload)
    ]);

    // Tab 2: Per-item flat rows (easy live monitoring & direct CSV export)
    var itemSheet = ss.getSheetByName("PerItem");
    if (!itemSheet) {
      itemSheet = ss.insertSheet("PerItem");
      itemSheet.appendRow([
        "received_utc",
        "rater_id",
        "dataset_sha256",
        "blind_id",
        "score_A",
        "score_B",
        "winner",
        "elapsed_ms",
        "note"
      ]);
      itemSheet.setFrozenRows(1);
    }
    var raterId = String(payload.rater_id || "anonymous");
    var dsSha = String(payload.dataset_sha256 || "");
    var ids = Object.keys(payload.ratings).sort();
    var batchRows = [];
    for (var i = 0; i < ids.length; i++) {
      var bid = ids[i];
      var r = payload.ratings[bid];
      if (!r) continue;
      batchRows.push([
        nowIso,
        raterId,
        dsSha,
        bid,
        r.score_A,
        r.score_B,
        String(r.winner || ""),
        Number(r.elapsed_ms || 0),
        String(r.note || "")
      ]);
    }
    if (batchRows.length > 0) {
      var startRow = itemSheet.getLastRow() + 1;
      itemSheet.getRange(startRow, 1, batchRows.length, batchRows[0].length).setValues(batchRows);
    }

    return _jsonOut({ ok: true, received_utc: nowIso, n_rated: batchRows.length });
  } catch (err) {
    return _jsonOut({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function doGet() {
  return _jsonOut({ ok: true, service: "qa-eval-bench-collector" });
}

function _jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
