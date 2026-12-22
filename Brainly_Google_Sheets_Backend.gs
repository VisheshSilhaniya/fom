/**
 * Brainly - Google Sheets Backend for Client Quotation Form
 *
 * Setup Instructions:
 * 1. Create a new Google Sheet (or use existing)
 * 2. Open Extensions → Apps Script
 * 3. Paste this entire code into Code.gs
 * 4. Save (Ctrl+S)
 * 5. Click Deploy → New deployment → Web app
 * 6. Execute as: Me | Who has access: Anyone
 * 7. Copy the Web App URL and paste into index.html (GOOGLE_SCRIPT_URL)
 */

// ===== CONFIGURATION =====
// TODO: Replace with your actual Google Sheet ID after creating the sheet

const SHEET_ID = 'YOUR_GOOGLE_SHEET_ID_HERE';
const SHEET_NAME = 'Submissions';

function doPost(e) {
  try {
    // Parse incoming data (supports both JSON and form data)
    let data;
    const contentType = e.postData?.type || '';

    if (contentType.includes('application/json')) {
      data = JSON.parse(e.postData.contents);
    } else if (contentType.includes('text/plain')) {
      // Handle text/plain with JSON body (what the form sends)
      data = JSON.parse(e.postData.contents);
    } else {
      // Fallback: try to parse as JSON
      data = JSON.parse(e.postData.contents);
    }

    // Validate required fields
    if (!data.client || !data.client.trim()) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Customer name is required'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Get or create the sheet
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      setupHeaders(sheet);
    }

    // Prepare row data
    const row = prepareRowData(data);

    // Append to sheet
    sheet.appendRow(row);

    // Return success
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Submission saved successfully',
      row: sheet.getLastRow()
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    console.error('Error in doPost:', error);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  // Optional: Handle GET requests for testing
  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    message: 'Brainly Quotation Backend is running',
    timestamp: new Date().toISOString()
  })).setMimeType(ContentService.MimeType.JSON);
}

function setupHeaders(sheet) {
  const headers = [
    'Timestamp',
    'Quote ID',
    'Customer Name',
    'Business Name',
    'Phone',
    'Email',
    'Website Development (₹)',
    'Other One-time Charges (₹)',
    'Domain & Hosting (₹)',
    'Discount (₹)',
    'One-time Total (₹)',
    'Monthly Services',
    'Other Monthly Charges (₹)',
    'Monthly Brainly Services (₹)',
    'Meta Ads Budget (₹)',
    'Google Ads Budget (₹)',
    'Monthly Ad Budget (₹)',
    'Monthly Total (₹)',
    'First Month Payable (₹)',
    'Notes',
    'Submitted At',
    'Source'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);

  // Set column widths for readability
  sheet.setColumnWidth(1, 180);  // Timestamp
  sheet.setColumnWidth(2, 100);  // Quote ID
  sheet.setColumnWidth(3, 180);  // Customer
  sheet.setColumnWidth(4, 180);  // Business
  sheet.setColumnWidth(5, 130);  // Phone
  sheet.setColumnWidth(6, 200);  // Email
  sheet.setColumnWidth(12, 300); // Monthly Services (JSON)
  sheet.setColumnWidth(20, 200); // Notes
}

function prepareRowData(data) {
  // Format monthly services as readable string
  const monthlyServicesStr = (data.monthlyServices || [])
    .map(s => `${s.name}: ₹${s.price.toLocaleString('en-IN')}`)
    .join('; ');

  return [
    data.date || new Date().toLocaleString('en-IN'),  // Timestamp
    data.id || '',                                     // Quote ID
    data.client || '',                                 // Customer Name
    data.business || '',                               // Business Name
    data.phone || '',                                  // Phone
    data.email || '',                                  // Email
    data.website || 0,                                 // Website Development
    data.oneExtra || 0,                                // Other One-time
    data.domain || 0,                                  // Domain & Hosting
    data.discount || 0,                                // Discount
    data.oneTotal || 0,                                // One-time Total
    monthlyServicesStr,                                // Monthly Services (formatted)
    data.monthlyExtra || 0,                            // Other Monthly
    data.monthlyBase || 0,                             // Monthly Brainly Services
    data.metaSpend || 0,                               // Meta Ads Budget
    data.googleSpend || 0,                             // Google Ads Budget
    data.ad || 0,                                      // Monthly Ad Budget
    data.monthTotal || 0,                              // Monthly Total
    data.first || 0,                                   // First Month Payable
    data.notes || '',                                  // Notes
    data.submittedAt || new Date().toISOString(),      // Submitted At
    data.source || 'Brainly client quotation form'     // Source
  ];
}

// ===== HELPER FUNCTIONS FOR TESTING =====

function testSubmission() {
  const testData = {
    id: Date.now(),
    date: new Date().toLocaleString('en-IN'),
    client: 'Test Client',
    business: 'Test Business',
    phone: '9876543210',
    email: 'test@example.com',
    website: 24999,
    oneExtra: 0,
    domain: 1500,
    discount: 1000,
    oneTotal: 25499,
    monthlyServices: [
      { name: 'Reels Editing', price: 5999, kind: 'Monthly' },
      { name: 'Social Media Management', price: 3000, kind: 'Monthly' }
    ],
    monthlyExtra: 0,
    monthlyBase: 8999,
    metaSpend: 5000,
    googleSpend: 3000,
    ad: 8000,
    monthTotal: 16999,
    first: 42498,
    notes: 'Test submission from Apps Script',
    submittedAt: new Date().toISOString(),
    source: 'Brainly client quotation form'
  };

  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    setupHeaders(sheet);
  }
  sheet.appendRow(prepareRowData(testData));
  Logger.log('Test submission added!');
}

function clearSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet) {
    sheet.clearContents();
    setupHeaders(sheet);
    Logger.log('Sheet cleared and headers reset');
  }
}

function viewSubmissions() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet) {
    const data = sheet.getDataRange().getValues();
    Logger.log('Total rows: ' + data.length);
    data.forEach((row, i) => Logger.log(`Row ${i}: ${row.join(' | ')}`));
  }
}