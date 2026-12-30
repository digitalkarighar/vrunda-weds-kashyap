/**
 * ============================================================================
 * Vrunda & Kashyap Wedding Invitation — Google Apps Script Backend (Code.gs)
 * ============================================================================
 *
 * SIMPLE SETUP STEPS (5 minutes):
 * 1. Create a new Google Sheet in Google Drive (e.g. "Vrunda-Kashyap Wedding").
 * 2. Open Extensions -> Apps Script.
 * 3. Delete any default code in Code.gs and paste this ENTIRE file.
 * 4. Click Save (Ctrl+S), then select `setupSheets` from the function dropdown
 *    at the top and click Run once (authorize when prompted).
 *    -> This creates two tabs automatically: `RSVP` and `Blessings`.
 * 5. Click Deploy -> New deployment -> Select type: Web app.
 *    - Description: Wedding Invitation API
 *    - Execute as: Me
 *    - Who has access: Anyone
 *    Click Deploy and copy the generated Web App URL (ends with `/exec`).
 * 6. Open `index.html`, find `SCRIPT_URL: ''` near the bottom <script>,
 *    and paste your copied URL inside the quotes.
 *
 * APPROVING BLESSINGS:
 * - Open the `Blessings` tab in your Google Sheet.
 * - Tick the checkbox (or type TRUE) in the `approved` column (column D)
 *   for any blessing you want visible to all guests.
 * - RSVP rows in the `RSVP` tab are NEVER returned by the public endpoint.
 * ============================================================================
 */

var MAX_NAME_LEN = 80;
var MAX_MESSAGE_LEN = 200;
var MAX_TOKEN_LEN = 64;
var MAX_COUNT = 30;
var TOKEN_TTL_SECONDS = 300; // Prevent duplicate taps for 5 minutes

/**
 * Run once manually from the Apps Script editor to initialize both tabs.
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var rsvpSheet = ss.getSheetByName('RSVP');
  if (!rsvpSheet) {
    rsvpSheet = ss.insertSheet('RSVP');
  }
  if (rsvpSheet.getLastRow() === 0) {
    rsvpSheet.appendRow([
      'timestamp',
      'name',
      'mehndi',
      'sangeet',
      'wedding',
      'people_count',
      'token'
    ]);
    rsvpSheet.setFrozenRows(1);
  }

  var blessSheet = ss.getSheetByName('Blessings');
  if (!blessSheet) {
    blessSheet = ss.insertSheet('Blessings');
  }
  if (blessSheet.getLastRow() === 0) {
    blessSheet.appendRow([
      'timestamp',
      'name',
      'message',
      'approved',
      'token'
    ]);
    blessSheet.setFrozenRows(1);
    // Checkboxes are added per row automatically when each blessing arrives
    // (avoiding pre-filling D2:D500, which pushes appendRow() down to row 501).
  }
}

/**
 * Prevent spreadsheet formula injection by prefixing dangerous leading chars.
 */
function safeCell(value) {
  var str = String(value == null ? '' : value).trim();
  if (!str) return '';
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * Helper to return JSON response cleanly.
 */
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Validate allowed RSVP attendance token.
 */
function sanitizeAttendance(val) {
  var s = String(val || '').toLowerCase().trim();
  if (s === 'yes' || s === 'no') return s;
  return '';
}

/**
 * PUBLIC GET ENDPOINT
 * Returns ONLY approved blessing names and messages (newest first).
 * NEVER reads or returns RSVP data.
 */
function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'blessings';
    if (action !== 'blessings') {
      return jsonResponse({ ok: false, error: 'Unsupported action' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Blessings');
    if (!sheet || sheet.getLastRow() < 2) {
      return jsonResponse({ ok: true, blessings: [] });
    }

    var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
    var approved = [];

    for (var i = values.length - 1; i >= 0; i--) { // newest first
      var row = values[i];
      var isApproved = row[3] === true || String(row[3]).toUpperCase().trim() === 'TRUE';
      if (!isApproved) continue;

      var name = String(row[1] || '').replace(/^'/, '').trim();
      var message = String(row[2] || '').replace(/^'/, '').trim();
      if (!name || !message) continue;

      approved.push({
        name: name.slice(0, MAX_NAME_LEN),
        message: message.slice(0, MAX_MESSAGE_LEN)
      });
    }

    return jsonResponse({ ok: true, blessings: approved });
  } catch (err) {
    return jsonResponse({ ok: false, error: 'Server error' });
  }
}

/**
 * POST ENDPOINT
 * Accepts JSON (as text/plain to avoid CORS preflight) for `rsvp` or `blessing`.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return jsonResponse({ ok: false, error: 'Busy, please retry' });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: 'Empty payload' });
    }

    var data = JSON.parse(e.postData.contents);
    var type = String(data.type || '').trim();
    var token = String(data.token || '').trim().slice(0, MAX_TOKEN_LEN);

    // Block repeat taps using Script Cache
    var cache = CacheService.getScriptCache();
    if (token) {
      var cacheKey = 'sub_' + token;
      if (cache.get(cacheKey)) {
        return jsonResponse({ ok: true, duplicate: true });
      }
      cache.put(cacheKey, '1', TOKEN_TTL_SECONDS);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    if (type === 'rsvp') {
      var name = String(data.name || '').trim();
      if (!name || name.length > MAX_NAME_LEN) {
        return jsonResponse({ ok: false, error: 'Invalid name length' });
      }

      var count = parseInt(data.count, 10);
      if (isNaN(count) || count < 0) count = 0;
      if (count > MAX_COUNT) count = MAX_COUNT;

      var mehndi = sanitizeAttendance(data.mehndi);
      var sangeet = sanitizeAttendance(data.sangeet);
      var wedding = sanitizeAttendance(data.wedding);

      var rsvpSheet = ss.getSheetByName('RSVP');
      if (!rsvpSheet) {
        setupSheets();
        rsvpSheet = ss.getSheetByName('RSVP');
      }

      rsvpSheet.appendRow([
        now,
        safeCell(name),
        safeCell(mehndi),
        safeCell(sangeet),
        safeCell(wedding),
        count,
        safeCell(token)
      ]);

      return jsonResponse({ ok: true });
    }

    if (type === 'blessing') {
      var bName = String(data.name || '').trim();
      var bMessage = String(data.message || '').trim();

      if (!bName || bName.length > MAX_NAME_LEN) {
        return jsonResponse({ ok: false, error: 'Invalid name length' });
      }
      if (!bMessage || bMessage.length > MAX_MESSAGE_LEN) {
        return jsonResponse({ ok: false, error: 'Message exceeds 200 characters' });
      }

      var blessSheet = ss.getSheetByName('Blessings');
      if (!blessSheet) {
        setupSheets();
        blessSheet = ss.getSheetByName('Blessings');
      }

      // Find the first truly empty row based on column A (timestamp),
      // so existing blank checkboxes in D2:D500 never push new rows to row 501+.
      var colA = blessSheet.getRange(1, 1, Math.max(1, blessSheet.getMaxRows()), 1).getValues();
      var nextRow = 2;
      for (var r = 1; r < colA.length; r++) {
        if (colA[r][0] === '' || colA[r][0] == null) {
          nextRow = r + 1;
          break;
        }
        nextRow = r + 2;
      }

      blessSheet.getRange(nextRow, 1, 1, 5).setValues([[
        now,
        safeCell(bName),
        safeCell(bMessage),
        false, // Must be manually ticked/approved by family
        safeCell(token)
      ]]);
      blessSheet.getRange(nextRow, 4).insertCheckboxes();

      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: 'Unknown submission type' });
  } catch (err) {
    return jsonResponse({ ok: false, error: 'Invalid request' });
  } finally {
    lock.releaseLock();
  }
}
