/**
 * Google Apps Script backend for Player Tier List
 *
 * SETUP (takes ~1 minute):
 * 1. Open Google Sheets -> create a new blank spreadsheet.
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any code in Code.gs and paste this entire file.
 * 4. Click Deploy -> New deployment -> Select type: Web app.
 * 5. Set "Execute as": Me
 * 6. Set "Who has access": Anyone
 * 7. Click Deploy, authorize, and copy the Web App URL.
 * 8. Paste that URL into GOOGLE_SCRIPT_URL inside tier-list.html (or index.html).
 */

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    // Admin delete action: removes the row matching voterId
    if (data.action === "delete" && data.voterId) {
      var targetId = String(data.voterId).trim();
      var allRows = sheet.getDataRange().getValues();
      for (var d = 1; d < allRows.length; d++) {
        if (String(allRows[d][1]) === targetId) {
          sheet.deleteRow(d + 1);
          return ContentService
            .createTextOutput(JSON.stringify({ ok: true, deleted: targetId }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: "not_found" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Admin category action: move a submission between "main" and "other"
    if (data.action === "set_category" && data.voterId) {
      var catTargetId = String(data.voterId).trim();
      var newCategory = data.category === "other" ? "other" : "main";
      var catRows = sheet.getDataRange().getValues();
      for (var c = 1; c < catRows.length; c++) {
        if (String(catRows[c][1]) === catTargetId) {
          var existingPayload = {};
          try {
            existingPayload = JSON.parse(catRows[c][3] || "{}");
          } catch (pe) {
            existingPayload = {};
          }
          existingPayload.category = newCategory;
          sheet.getRange(c + 1, 4).setValue(JSON.stringify(existingPayload));
          return ContentService
            .createTextOutput(JSON.stringify({ ok: true, voterId: catTargetId, category: newCategory }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: "not_found" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["timestamp", "voterId", "voterName", "payload"]);
    }

    var voterId = String(data.voterId || "").trim();
    var voterName = String(data.voterName || "Anonymous").trim().slice(0, 32);
    var payload = JSON.stringify({
      tiers: data.tiers || [],
      lists: data.lists || {}
    });

    // Enforce one-time submission per voterId on the server side too
    if (voterId) {
      var rows = sheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][1]) === voterId) {
          return ContentService
            .createTextOutput(JSON.stringify({ ok: false, error: "already_submitted" }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
    }

    sheet.appendRow([new Date().toISOString(), voterId, voterName, payload]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var rows = sheet.getDataRange().getValues();
    var submissions = [];

    for (var i = 1; i < rows.length; i++) {
      var raw = rows[i][3];
      if (!raw) continue;
      try {
        var parsed = JSON.parse(raw);
        submissions.push({
          timestamp: rows[i][0],
          voterId: rows[i][1],
          voterName: rows[i][2] || "Anonymous",
          category: parsed.category === "other" ? "other" : "main",
          tiers: parsed.tiers || [],
          lists: parsed.lists || {}
        });
      } catch (e) {
        // skip malformed rows
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, count: submissions.length, submissions: submissions }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
