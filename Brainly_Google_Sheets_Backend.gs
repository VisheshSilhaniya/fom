/**
 * Brainly Client Quotation Form -> Google Sheets
 *
 * SETUP:
 * 1. Create a new Google Sheet.
 * 2. Open Extensions -> Apps Script.
 * 3. Replace the editor contents with this entire file.
 * 4. Save, then Deploy -> New deployment -> Web app.
 * 5. Execute as: Me. Who has access: Anyone.
 * 6. Deploy, authorize, and copy the Web App URL ending in /exec.
 * 7. Paste that URL into GOOGLE_SCRIPT_URL in Brainly_Client_Quotation_Form.html.
 * 8. Host the HTML file online (or send it as an HTML attachment) and share it with clients.
 *
 * The spreadsheet remains private in your Google account. Do not share the Sheet with clients.
 */

const SHEET_NAME = 'Client Responses';

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        'Submitted At', 'Quote ID', 'Client Name', 'School / Business',
        'Mobile', 'Email', 'Website Package (₹)', 'Other One-time (₹)',
        'Domain / Hosting (₹)', 'One-time Discount (₹)', 'One-time Total (₹)',
        'Monthly Services', 'Other Monthly (₹)', 'Meta Ads Budget (₹)',
        'Google Ads Budget (₹)', 'Monthly Services Total (₹)',
        'Monthly Ad Budget Total (₹)', 'Monthly Total (₹)',
        'First Month Payable (₹)', 'Notes'
      ]);
      sheet.setFrozenRows(1);
    }

    const services = Array.isArray(data.monthlyServices) ? data.monthlyServices : [];
    const serviceSummary = services.map(s =>
      `${String(s.name || '')} — ₹${Number(s.price || 0)}`
    ).join(' | ');

    sheet.appendRow([
      new Date(),
      data.id || '',
      safeCell(data.client),
      safeCell(data.business),
      safeCell(data.phone),
      safeCell(data.email),
      Number(data.website || 0),
      Number(data.oneExtra || 0),
      Number(data.domain || 0),
      Number(data.discount || 0),
      Number(data.oneTotal || 0),
      serviceSummary,
      Number(data.monthlyExtra || 0),
      Number(data.metaSpend || 0),
      Number(data.googleSpend || 0),
      Number(data.monthlyBase || 0),
      Number(data.ad || 0),
      Number(data.monthTotal || 0),
      Number(data.first || 0),
      safeCell(data.notes)
    ]);

    return ContentService.createTextOutput(JSON.stringify({ok:true}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function safeCell(value) {
  const text = String(value == null ? '' : value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}
