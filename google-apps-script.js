/**
 * Cool Empire — Free Permanent Spreadsheet Backend (Google Apps Script)
 * ---------------------------------------------------------------------
 * How to set up in ~1 minute (100% free, zero database, works with Vercel):
 *
 * 1. Open your Google Sheet (or open your Google Form -> Responses -> Link to Sheets).
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any code in Code.gs and paste this entire file.
 * 4. (Optional) Set SHARED_SECRET below to match GOOGLE_SHEET_SECRET in Vercel.
 * 5. Click Deploy -> New deployment -> Select type: Web app.
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. Click Deploy, authorize once, and copy the Web App URL (ends in /exec).
 * 7. In Vercel -> Project Settings -> Environment Variables:
 *      - Name:  GOOGLE_SHEET_WEBHOOK_URL
 *      - Value: <paste the /exec URL>
 * 8. Redeploy on Vercel. Your Ctrl+A Admin Panel and Excel download are now live permanently!
 */

var SHEET_NAME = 'Service Requests';
var SHARED_SECRET = ''; // Optional: must match GOOGLE_SHEET_SECRET in Vercel

var HEADERS = [
  'ID',
  'Submitted At (IST)',
  'Name',
  'Phone',
  'Email',
  'Subject',
  'Message',
  'Status',
  'Google Form Sync'
];

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    var headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0F172A');
    headerRange.setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function authorized(secret) {
  if (!SHARED_SECRET) return true;
  return String(secret || '') === SHARED_SECRET;
}

function nextId(sheet) {
  var lastRow = sheet.getLastRow();
  var maxNum = 0;
  if (lastRow >= 2) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var m = String(ids[i][0] || '').match(/(\d+)/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  var numStr = String(maxNum + 1);
  while (numStr.length < 4) numStr = '0' + numStr;
  return 'CE-' + numStr;
}

function doGet(e) {
  try {
    var secret = e && e.parameter ? e.parameter.secret : '';
    if (!authorized(secret)) {
      return jsonOut({ ok: false, error: 'Unauthorized' });
    }
    var sheet = getOrCreateSheet();
    var lastRow = sheet.getLastRow();
    var rows = [];
    if (lastRow >= 2) {
      var values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getDisplayValues();
      for (var i = 0; i < values.length; i++) {
        var r = values[i];
        if (!r[0] && !r[2] && !r[4]) continue;
        rows.push({
          id: String(r[0] || ''),
          submittedAt: String(r[1] || ''),
          name: String(r[2] || ''),
          phone: String(r[3] || ''),
          email: String(r[4] || ''),
          subject: String(r[5] || ''),
          message: String(r[6] || ''),
          status: String(r[7] || 'New'),
          googleSync: String(r[8] || 'Synced')
        });
      }
    }
    return jsonOut({ ok: true, rows: rows });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!authorized(body.secret)) {
      return jsonOut({ ok: false, error: 'Unauthorized' });
    }

    var sheet = getOrCreateSheet();
    var action = body.action || 'add';

    if (action === 'add') {
      var item = body.row || {};
      var id = nextId(sheet);
      var newRow = {
        id: id,
        submittedAt: String(item.submittedAt || ''),
        name: String(item.name || ''),
        phone: String(item.phone || ''),
        email: String(item.email || ''),
        subject: String(item.subject || 'General AC Inquiry'),
        message: String(item.message || ''),
        status: String(item.status || 'New'),
        googleSync: String(item.googleSync || 'Synced')
      };
      sheet.appendRow([
        newRow.id,
        newRow.submittedAt,
        newRow.name,
        newRow.phone,
        newRow.email,
        newRow.subject,
        newRow.message,
        newRow.status,
        newRow.googleSync
      ]);
      return jsonOut({ ok: true, row: newRow });
    }

    if (action === 'updateStatus') {
      var targetId = String(body.id || '').trim();
      var newStatus = String(body.status || '').trim();
      var lastRow = sheet.getLastRow();
      for (var r = 2; r <= lastRow; r++) {
        if (String(sheet.getRange(r, 1).getValue()).trim() === targetId) {
          sheet.getRange(r, 8).setValue(newStatus);
          return jsonOut({ ok: true, id: targetId, status: newStatus });
        }
      }
      return jsonOut({ ok: false, error: 'Record not found.' });
    }

    if (action === 'delete') {
      var delId = String(body.id || '').trim();
      var total = sheet.getLastRow();
      for (var d = 2; d <= total; d++) {
        if (String(sheet.getRange(d, 1).getValue()).trim() === delId) {
          sheet.deleteRow(d);
          return jsonOut({ ok: true, deletedId: delId });
        }
      }
      return jsonOut({ ok: false, error: 'Record not found.' });
    }

    return jsonOut({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
