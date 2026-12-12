/**
 * RSVP collector for the engagement invite.
 * Lives in the Apps Script project of the "Manisha & Mallinath engagement RSVPs" Google Sheet.
 * Deploy it as a web app (execute as the sheet owner, open to anyone) and put the web app URL
 * into RSVP_ENDPOINT in index.html.
 */
const SHEET_NAME = 'RSVPs';

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p['bot-field']) return reply_({ ok: true });            // honeypot filled: quietly ignore

  const name = safe_(String(p.name || '').trim().slice(0, 80));
  const phone = String(p.phone || '').replace(/[^\d+]/g, '').slice(0, 20);
  if (name.length < 2 || phone.replace(/\D/g, '').length < 8) return reply_({ ok: false, error: 'missing' });

  const yes = p.attendance !== 'declines';
  const guests = yes ? Math.min(10, Math.max(1, parseInt(p.guests, 10) || 1)) : 0;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    // next empty row in the Name column (the summary cells in G:H don't count)
    const names = sh.getRange('B:B').getValues();
    let row = names.length;
    while (row > 1 && names[row - 1][0] === '') row--;
    row += 1;
    sh.getRange(row, 3).setNumberFormat('@');
    sh.getRange(row, 1, 1, 5).setValues([[new Date(), name, phone, yes ? 'Yes' : 'No', guests]]);
  } finally {
    lock.releaseLock();
  }
  return reply_({ ok: true });
}

function doGet() { return reply_({ ok: true, service: 'rsvp' }); }

// keep a typed name from being read as a formula
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
