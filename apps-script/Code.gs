/**
 * Google Apps Script — תבנית נקייה לחיבור טופס פניות ל-Google Sheets + Gmail
 *
 * איך משתמשים:
 * 1. פותחים Google Sheet פרטי חדש → Extensions → Apps Script.
 * 2. מדביקים את הקוד הזה ומעדכנים את BUSINESS_NAME ו-SITE_URL למטה.
 * 3. Deploy → New deployment → Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. מעתיקים את כתובת ה-/exec ומעדכנים את GOOGLE_SCRIPT_URL בתוך index.html.
 *    (זכרו: משתפים עם לקוחות רק את קישור GitHub Pages, לא את קישור ה-/exec ולא את הגיליון!)
 */

const LEADS_SHEET_NAME = 'פניות להצעת מחיר';
const TIMEZONE = 'Asia/Jerusalem';
const BUSINESS_NAME = 'שם העסק שלך';
const SITE_URL = 'https://YOUR-USERNAME.github.io/YOUR-REPO/';

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = parseRequestData(e);
    return handleLeadPost(ss, data);
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function doGet() {
  return jsonResponse({
    status: 'ok',
    service: BUSINESS_NAME + ' Leads API'
  });
}

function handleLeadPost(ss, data) {
  const sheet = getOrCreateSheet(ss, LEADS_SHEET_NAME, [
    'תאריך ושעה',
    'שם מלא',
    'טלפון',
    'אימייל',
    'סוג שירות',
    'הודעה',
    'סטטוס'
  ]);

  const name = sanitizeCell(data.name || '');
  const phone = sanitizeCell(data.phone || '');
  const email = sanitizeCell(data.email || '');
  const service = sanitizeCell(data.service || 'לא נבחר');
  const message = sanitizeCell(data.message || '');

  if (!name || !phone) {
    return jsonResponse({ status: 'error', message: 'חסרים שדות חובה (שם מלא או טלפון).' });
  }

  const timestamp = Utilities.formatDate(new Date(), TIMEZONE, 'dd/MM/yyyy HH:mm:ss');

  sheet.appendRow([
    timestamp,
    name,
    asPlainText(phone),
    email,
    service,
    message,
    'פנייה חדשה'
  ]);

  const leadPayload = {
    timestamp: timestamp,
    name: name,
    phone: phone,
    email: email,
    service: service,
    message: message,
    sheetUrl: ss.getUrl()
  };

  try {
    sendOwnerEmailNotification(leadPayload);
  } catch (mailErr) {
    console.error('Owner email failed:', mailErr);
  }

  try {
    sendClientThankYouEmail(leadPayload);
  } catch (clientMailErr) {
    console.error('Client email failed:', clientMailErr);
  }

  return jsonResponse({ status: 'success', message: 'הפנייה נשמרה בהצלחה' });
}

function sendOwnerEmailNotification(lead) {
  const ownerEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  if (!ownerEmail) return;

  const subject = 'פנייה חדשה מהאתר (' + BUSINESS_NAME + ') — ' + lead.name;
  const htmlBody =
    '<div dir="rtl" style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;padding:20px;background:#121216;color:#f4f4f5;border-radius:14px;">' +
    '<h2 style="color:#fbbf24;margin-top:0;">התקבלה פנייה חדשה באתר</h2>' +
    '<p><strong>שם מלא:</strong> ' + escapeHtml(lead.name) + '</p>' +
    '<p><strong>טלפון:</strong> ' + escapeHtml(lead.phone) + '</p>' +
    '<p><strong>אימייל:</strong> ' + escapeHtml(lead.email || 'לא הוזן') + '</p>' +
    '<p><strong>שירות מבוקש:</strong> ' + escapeHtml(lead.service) + '</p>' +
    '<p><strong>הודעה:</strong> ' + escapeHtml(lead.message || '—') + '</p>' +
    '<p style="color:#a1a1aa;font-size:12px;">זמן שליחה: ' + escapeHtml(lead.timestamp) + '</p>' +
    '<p><a href="' + lead.sheetUrl + '" style="color:#fbbf24;">פתיחת גיליון הפניות</a></p>' +
    '</div>';

  MailApp.sendEmail({
    to: ownerEmail,
    subject: subject,
    htmlBody: htmlBody
  });
}

function sendClientThankYouEmail(lead) {
  if (!lead.email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(lead.email)) return;

  const subject = 'קיבלנו את הפנייה שלך — ' + BUSINESS_NAME;
  const htmlBody =
    '<div dir="rtl" style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;padding:20px;background:#121216;color:#f4f4f5;border-radius:14px;">' +
    '<h2 style="color:#fbbf24;margin-top:0;">תודה שפנית אלינו, ' + escapeHtml(lead.name) + '!</h2>' +
    '<p>קיבלנו את הפנייה שלך בנושא <strong>' + escapeHtml(lead.service) + '</strong> ונחזור אליך בהקדם.</p>' +
    '<p style="color:#a1a1aa;font-size:12px;margin-top:24px;">נשלח אוטומטית מאתר ' + escapeHtml(BUSINESS_NAME) + ' (<a href="' + SITE_URL + '" style="color:#fbbf24;">לאתר</a>)</p>' +
    '</div>';

  MailApp.sendEmail({
    to: lead.email,
    subject: subject,
    htmlBody: htmlBody
  });
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function parseRequestData(e) {
  if (e && e.parameter && Object.keys(e.parameter).length > 0) {
    return e.parameter;
  }
  if (e && e.postData && e.postData.contents) {
    try {
      return JSON.parse(e.postData.contents);
    } catch (_) {
      return {};
    }
  }
  return {};
}

function sanitizeCell(value) {
  const str = String(value || '').trim();
  if (/^[=+\-@]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function asPlainText(value) {
  const str = String(value || '').trim();
  return str ? "'" + str : '';
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
