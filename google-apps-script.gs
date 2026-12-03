/**
 * Google Apps Script for Sourav Chandrakant Kore Portfolio Contact Form
 *
 * Setup (takes ~60 seconds, 100% free, no visitor sign-in required):
 * 1. Go to https://script.google.com and click "New project".
 * 2. Paste this entire file into Code.gs and save.
 * 3. Click "Deploy" -> "New deployment" -> Type: "Web app".
 *    - Execute as: Me (souravkore@gmail.com)
 *    - Who has access: Anyone
 * 4. Authorize when prompted, copy the Web App URL (ends with /exec),
 *    and paste it into GOOGLE_SHEET_WEBHOOK_URL inside index.html.
 */

const SHEET_NAME = 'Portfolio Contact Inquiries';
const TAB_NAME = 'Contact Responses';
const NOTIFY_EMAIL = 'souravkore@gmail.com';

function getOrCreateSheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('PORTFOLIO_SHEET_ID');
  let ss = null;

  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    const files = DriveApp.getFilesByName(SHEET_NAME);
    if (files.hasNext()) {
      ss = SpreadsheetApp.open(files.next());
    } else {
      ss = SpreadsheetApp.create(SHEET_NAME);
    }
    props.setProperty('PORTFOLIO_SHEET_ID', ss.getId());
  }

  const sheet = ss.getSheetByName(TAB_NAME) || ss.getSheets()[0];
  if (sheet.getName() !== TAB_NAME && sheet.getLastRow() === 0) {
    sheet.setName(TAB_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Date', 'Time', 'Name', 'Email', 'Message']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return { ss: ss, sheet: sheet };
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const name = String(data.name || '').trim();
    const email = String(data.email || '').trim();
    const message = String(data.message || '').trim();

    if (!name || !email || !message) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'error', message: 'Name, Email, and Message are mandatory.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
    const dateStr = String(data.date || Utilities.formatDate(now, tz, 'yyyy-MM-dd'));
    const timeStr = String(data.time || Utilities.formatDate(now, tz, 'hh:mm:ss a'));

    const target = getOrCreateSheet_();
    target.sheet.appendRow([dateStr, timeStr, name, email, message]);

    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      replyTo: email,
      subject: 'New data added in Google Sheet: ' + name,
      body:
        'New contact data was added to your Google Sheet ("' + SHEET_NAME + '").\n\n' +
        'Date: ' + dateStr + '\n' +
        'Time: ' + timeStr + '\n' +
        'Name: ' + name + '\n' +
        'Email: ' + email + '\n\n' +
        'Message:\n' + message + '\n\n' +
        'Open Google Sheet:\n' + target.ss.getUrl(),
    });

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', sheetUrl: target.ss.getUrl() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
