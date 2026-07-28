/**
 * Apps Script backend for the General English Test app.
 *
 * SETUP:
 * 1. Create a new Google Sheet (e.g. "English Test Results").
 * 2. In the sheet, go to Extensions > Apps Script.
 * 3. Delete any starter code and paste this whole file in.
 * 4. Click "Deploy" > "New deployment".
 *    - Type: "Web app"
 *    - Execute as: "Me"
 *    - Who has access: "Anyone"
 * 5. Click Deploy, authorize the permissions it asks for, and copy the
 *    Web App URL it gives you.
 * 6. Paste that URL into SCRIPT_URL near the top of index.html.
 *
 * If you edit this file LATER, you must redeploy (Deploy > Manage deployments >
 * pencil icon > Version: New version > Deploy) for the changes to go live.
 *
 * Every submission appends one row: Timestamp | Name | Employee ID | Score | Total | Percent
 */

const SHEET_NAME = 'Results';

/**
 * Handles the duplicate-employee-ID check the front end calls before starting
 * the test. Uses JSONP (a ?callback= param) instead of plain JSON so the
 * browser can read the response without hitting CORS restrictions.
 *   GET ...?callback=someFn&empId=EMP0421
 */
function doGet(e) {
  const callback = e.parameter.callback;
  const empId = (e.parameter.empId || '').toString().trim().toLowerCase();

  let exists = false;
  if (empId) {
    const sheet = getResultsSheet();
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowEmpId = (data[i][2] || '').toString().trim().toLowerCase();
      if (rowEmpId === empId) { exists = true; break; }
    }
  }

  const result = JSON.stringify({ exists: exists });

  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + result + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(result)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Saves a completed test result as a new row.
 */
function doPost(e) {
  const sheet = getResultsSheet();
  const data = JSON.parse(e.postData.contents);

  sheet.appendRow([
    data.timestamp || new Date().toISOString(),
    data.name || '',
    data.empId || '',
    data.score,
    data.total,
    data.percent + '%'
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getResultsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Timestamp', 'Name', 'Employee ID', 'Score', 'Total', 'Percent']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}
