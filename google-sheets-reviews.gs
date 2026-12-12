/**
 * NFMS Photography - Google Sheets review storage
 *
 * Setup:
 * 1. Create a Google Sheet named "NFMS Photography Reviews".
 * 2. Open Extensions > Apps Script.
 * 3. Replace the editor contents with this file and save.
 * 4. Deploy > New deployment > Web app.
 * 5. Execute as: Me. Who has access: Anyone.
 * 6. Deploy, authorize, and copy the Web app URL.
 * 7. Send the URL so it can be added to index.html.
 *
 * New reviews are saved as PENDING. Change Status to APPROVED in the sheet
 * to make a review appear publicly on the website.
 */
const REVIEW_HEADERS = ['Submitted At', 'Name', 'Rating', 'Review', 'Status', 'Display Permission'];

function getReviewSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName('Reviews');
  if (!sheet) sheet = spreadsheet.insertSheet('Reviews');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(REVIEW_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doGet(e) {
  const sheet = getReviewSheet_();
  const rows = sheet.getDataRange().getValues();
  const reviews = rows.slice(1)
    .filter(row => String(row[4]).toUpperCase() === 'APPROVED' && String(row[5]).toLowerCase() === 'yes')
    .reverse()
    .map(row => ({
      name: String(row[1]).slice(0, 60),
      rating: Math.max(1, Math.min(5, Number(row[2]) || 5)),
      review: String(row[3]).slice(0, 1200)
    }));
  const payload = JSON.stringify({ reviews: reviews });
  const callback = e && e.parameter && e.parameter.callback;
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + payload + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(payload)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const params = e && e.parameter ? e.parameter : {};
  const name = String(params.name || '').trim().slice(0, 60);
  const rating = Number(params.rating);
  const review = String(params.review || '').trim().slice(0, 1200);
  const permission = String(params.permission || '').toLowerCase() === 'yes';
  if (!name || !review || !Number.isInteger(rating) || rating < 1 || rating > 5 || !permission) {
    return ContentService.createTextOutput('Please complete all required fields and grant display permission.');
  }
  getReviewSheet_().appendRow([new Date(), name, rating, review, 'PENDING', 'yes']);
  return ContentService.createTextOutput('Thank you. Your review has been submitted for approval.');
}
