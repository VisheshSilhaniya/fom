/**
 * Brainly Client Quotation Form -> Google Sheets
 *
 * IMPORTANT:
 * Open this script from the target Google Sheet:
 * Google Sheet -> Extensions -> Apps Script.
 * After replacing this code, Save and deploy a NEW VERSION of the Web App.
 */

const SHEET_NAME = 'Client Responses';
const HEADERS = [
  'Submitted At', 'Quote ID', 'Client Name', 'School / Business',
  'Mobile', 'Email', 'Website Package (₹)', 'Other One-time (₹)',
  'Domain / Hosting (₹)', 'One-time Discount (₹)', 'One-time Total (₹)',
  'Monthly Services', 'Other Monthly (₹)', 'Meta Ads Budget (₹)',
  'Google Ads Budget (₹)', 'Monthly Services Total (₹)',
  'Monthly Ad Budget Total (₹)', 'Monthly Total (₹)',
  'First Month Payable (₹)', 'Notes'
];

function doGet() {
  return ContentService.createTextOutput('Brainly Google Sheets endpoint is running.')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const raw = e && e.postData ? e.postData.contents : '';
    console.log('Raw request body: ' + raw);
    if (!raw) throw new Error('Request body is empty.');

    const data = JSON.parse(raw);
    console.log('Received keys: ' + Object.keys(data).join(', '));

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('No active spreadsheet. Open Apps Script from the target Google Sheet using Extensions > Apps Script.');
    }

    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      sheet.setFrozenRows(1);
    }

    const services = Array.isArray(data.monthlyServices) ? data.monthlyServices : [];
    const serviceSummary = services.map(s =>
      `${safeCell(s.name)} — ₹${toNumber(s.price)}`
    ).join(' | ');

    const row = [
      new Date(), safeCell(data.id), safeCell(data.client),
      safeCell(data.business), safeCell(data.phone), safeCell(data.email),
      toNumber(data.website), toNumber(data.oneExtra), toNumber(data.domain),
      toNumber(data.discount), toNumber(data.oneTotal), serviceSummary,
      toNumber(data.monthlyExtra), toNumber(data.metaSpend),
      toNumber(data.googleSpend), toNumber(data.monthlyBase),
      toNumber(data.ad), toNumber(data.monthTotal), toNumber(data.first),
      safeCell(data.notes)
    ];

    console.log('Text values received: ' + JSON.stringify({
      client: data.client, business: data.business, phone: data.phone,
      email: data.email, notes: data.notes
    }));

    sheet.appendRow(row);
    SpreadsheetApp.flush();

    return ContentService.createTextOutput(JSON.stringify({ok:true, message:'Submission saved.'}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error('Brainly doPost error: ' + (err && err.stack ? err.stack : err));
    return ContentService.createTextOutput(JSON.stringify({ok:false, error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function toNumber(value) {
  const n = Number(value);
  return Number.isFinite(n) ? n : 0;
}

function safeCell(value) {
  const text = String(value == null ? '' : value).trim();
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}
