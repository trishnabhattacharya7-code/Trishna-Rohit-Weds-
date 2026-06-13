/**
 * Trishna & Rohit — Wedding RSVP + Wishes collector
 * Paste into the Apps Script editor attached to your Google Sheet.
 * Saves RSVPs to a "RSVPs" tab and wishes to a "Wishes" tab, and
 * feeds the wishes wall on the website. (Steps in SETUP-GUIDE.txt)
 *
 * NOTE: if you set this up earlier, delete the old "RSVPs" tab once so it
 * regenerates with the new columns (the "guest names" column was removed).
 */

var RSVP_HEADERS = [
  "Timestamp", "Name", "Phone", "Email",
  "Sangeet", "Sangeet #",
  "Vratham/Nichyadartham", "Vratham #",
  "Reception", "Reception #",
  "Muhurtham", "Muhurtham #",
  "Largest party size", "Note"
];
var WISH_HEADERS = ["Timestamp", "Name", "Wish"];

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);

    if (data.type === "wish") {
      var ws = getSheet_("Wishes", WISH_HEADERS);
      ws.appendRow([new Date(), String(data.name || ""), String(data.message || "")]);

    } else { // RSVP
      var rs = getSheet_("RSVPs", RSVP_HEADERS);
      var maxParty = Math.max(
        Number(data.sangeet_count)   || 0,
        Number(data.vratham_count)   || 0,
        Number(data.reception_count) || 0,
        Number(data.muhurtham_count) || 0
      );
      rs.appendRow([
        new Date(),
        String(data.name  || ""),
        String(data.phone || ""),
        String(data.email || ""),
        data.sangeet   || "", Number(data.sangeet_count)   || 0,
        data.vratham   || "", Number(data.vratham_count)   || 0,
        data.reception || "", Number(data.reception_count) || 0,
        data.muhurtham || "", Number(data.muhurtham_count) || 0,
        maxParty,
        String(data.note || "")
      ]);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  var cb     = e && e.parameter && e.parameter.callback;
  var action = e && e.parameter && e.parameter.action;
  var payload = { wishes: [] };

  if (action === "wishes") {
    var ws = getSheet_("Wishes", WISH_HEADERS);
    var rows = ws.getDataRange().getValues();
    var out = [];
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][2]) out.push({ name: rows[i][1], message: rows[i][2] });
    }
    out.reverse();
    payload.wishes = out.slice(0, 200);
  }

  var json = JSON.stringify(payload);
  if (cb) {
    return ContentService.createTextOutput(cb + "(" + json + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}
