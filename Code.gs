/**
 * Wedding RSVP -> Google Sheet
 * 18 December 2026 · PSC Convention Hall, Mirpur-14
 *
 * HOW TO CONNECT (one time, about 3 minutes):
 *  1. Open the sheet "Wedding RSVP - Shah Poran & Tanvin" in Google Drive.
 *  2. Menu: Extensions -> Apps Script. Delete what is there and paste this whole file. Save.
 *  3. Click Deploy -> New deployment -> gear icon -> Web app.
 *       Execute as:      Me
 *       Who has access:  Anyone
 *     Click Deploy, then Authorize access (choose your Google account -> Advanced -> Go to project -> Allow).
 *  4. Copy the "Web app URL" (it ends in /exec).
 *  5. In index.html, find  rsvpEndpoint: ''  and paste the URL between the quotes.
 *
 * Test: open the /exec URL in a browser. You should see {"ok":true,"message":"RSVP endpoint is live"}.
 * If you edit this script later, use Deploy -> Manage deployments -> Edit -> Version: New version,
 * so the same URL keeps working.
 *
 * Replies are written by column heading (row 1 of the RSVP tab), so you can delete,
 * add or reorder columns. Headings it fills: Timestamp, Name, Phone, Attending,
 * Guests, Duas & wishes, Invited as. Any other column is left blank.
 */

const SHEET_ID = '1j8aoLwpHGj8LQVRjvsY1HnTQXdEr9Pr7pRmlBExTewg';
const TAB_NAME = 'RSVP';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const p = (e && e.parameter) || {};

    // Hidden "website" field is a bot trap: real guests never fill it.
    if (p.website) return json_({ ok: true });

    const name = clean_(p.name, 80);
    const phone = String(p.phone || '').replace(/[^\d+]/g, '').slice(0, 16);
    if (!name || !phone) return json_({ ok: false, error: 'Name and phone are required' });

    const attending = p.attending === 'No' ? 'No' : 'Yes';
    let guests = parseInt(p.guests, 10);
    if (!(guests >= 1)) guests = 1;
    if (guests > 4) guests = 4;   // the form allows at most 4
    if (attending === 'No') guests = 0;

    const values = {
      'timestamp': new Date(),
      'name': name,
      'phone': "'" + phone,            // apostrophe keeps the leading 0
      'attending': attending,
      'guests': guests,
      'duas & wishes': clean_(p.wishes, 1000),
      'invited as': clean_(p.invited, 80)
    };

    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB_NAME);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = headers.map(h => {
      const key = String(h).trim().toLowerCase();
      return key in values ? values[key] : '';
    });
    sheet.appendRow(row);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, message: 'RSVP endpoint is live' });
}

// Trim, cap length, and stop text that starts with = + - @ from running as a formula.
function clean_(value, max) {
  const v = String(value || '').trim().slice(0, max);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
