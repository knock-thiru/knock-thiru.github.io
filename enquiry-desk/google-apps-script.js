/**
 * Saves each enquiry to a Google Sheet and emails the customer a reply.
 * Setup: open the Sheet > Extensions > Apps Script, paste this file, then
 * Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 * Paste the web app URL into ENDPOINT in index.html.
 * The URL is public, so for a busy site add a CAPTCHA before going live.
 */
const SHEET_NAME = 'Enquiries';

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const p = (e && e.parameter) || {};
    const name = clean(p.name, 80), email = clean(p.email, 120), need = clean(p.need, 60), message = clean(p.message, 1000);
    if (!name || !message || !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) return json({ ok: false, error: 'Please check the form.' });

    const book = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = book.getSheetByName(SHEET_NAME);
    if (!sheet) { sheet = book.insertSheet(SHEET_NAME); sheet.appendRow(['Time', 'Name', 'Email', 'Need', 'Details']); }
    sheet.appendRow([new Date(), safe(name), safe(email), safe(need), safe(message)]);

    // The reply does not repeat the visitor's message, so the form cannot be used to send spam.
    MailApp.sendEmail(email, 'We received your enquiry', 'Hello,\n\nThank you for your enquiry. We have your details and will reply today.\n\nMarigold Cakes');
    return json({ ok: true });
  } catch (err) {
    console.error(err);
    return json({ ok: false, error: 'Something went wrong.' });
  } finally {
    lock.releaseLock();
  }
}
function clean(v, max) { return String(v || '').trim().slice(0, max); }
// Stops text such as "=IMPORTXML(...)" from running as a formula in the Sheet.
function safe(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
