// Receives assessment results from the daily-practice app,
// emails them to the account owner and logs them to a Google Sheet.
const TOKEN = 'daily-practice';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.token !== TOKEN) return out({ ok: false });
    const rows = (d.pairs || []).map(r => [String(r[0]), String(r[1])]);
    const subject = String(d.subject || 'תוצאות מבדק');
    const html = '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px;line-height:1.6">' +
      rows.map(r => '<p><b>' + esc(r[0]) + ':</b> ' + esc(r[1]) + '</p>').join('') + '</div>';
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      subject: subject,
      htmlBody: html,
      body: rows.map(r => r[0] + ': ' + r[1]).join('\n')
    });
    sheet().appendRow([new Date(), subject].concat(rows.map(r => r[0] + ': ' + r[1])));
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function sheet() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  const ss = SpreadsheetApp.create('תוצאות מבדקים – אימון יומי');
  p.setProperty('SHEET_ID', ss.getId());
  const sh = ss.getSheets()[0];
  sh.appendRow(['תאריך', 'נושא', 'פרטים']);
  sh.setRightToLeft(true);
  return sh;
}

// Run this once from the editor to grant permissions and send a test email.
function setup() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'אימון יומי – בדיקת חיבור', 'הסקריפט מחובר ועובד.');
  sheet();
}

function esc(s) {
  return s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
