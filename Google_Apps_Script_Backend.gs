/**
 * Point Blank SSC mentorship registration backend.
 * Create a Google Sheet, paste this code into Extensions > Apps Script,
 * deploy as a Web app (execute as you; access: Anyone), then paste the /exec
 * URL into the form action in index.html.
 */
const SHEET_NAME = 'Mentorship Registrations';
function doPost(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    if (p.website) return output_('Thanks. Your response was received.');
    const required = ['name','email','phone','exam','level','schedule','challenge','plan','consent'];
    for (const key of required) if (!String(p[key] || '').trim()) return output_('Please complete all required fields and try again.');
    const email = String(p.email).trim();
    if (!/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(email)) return output_('Please enter a valid email address.');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(['Timestamp','Name','Email','WhatsApp','Target Exam','Preparation Stage','Current Situation','Preparation Difficulties','Preferred Plan','Consent']);
      sheet.setFrozenRows(1);
    }
    sheet.appendRow([new Date(), clean_(p.name), email, clean_(p.phone), clean_(p.exam), clean_(p.level), clean_(p.schedule), clean_(p.challenge), clean_(p.plan), 'Yes']);
    return output_('Your application has been submitted successfully.');
  } catch (err) {
    return output_('We could not submit your application. Please try again later.');
  }
}
function clean_(value) { return String(value || '').trim().slice(0, 2000); }
function output_(message) {
  const safe = message.replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  return HtmlService.createHtmlOutput('<!doctype html><html><body style="font:14px Arial;padding:16px;color:#172033">' + safe + '</body></html>');
}
