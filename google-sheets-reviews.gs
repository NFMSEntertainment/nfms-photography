/**
 * NFMS Photography - Google Sheets reviews and booking tracker
 * Uses the explicitly configured NFMS spreadsheet.
 * Reviews remain pending until approved; bookings start as NEW REQUEST.
 */

const SPREADSHEET_ID = '18aKCShT7EZRdBxSVEheQgfiibCKvy4xtUBQnzxwdyxM';
const OWNER_EMAIL = 'nfms.entertainment@gmail.com';

const REVIEW_HEADERS = ['Submitted At', 'Name', 'Rating', 'Review', 'Status', 'Display Permission'];
const BOOKING_HEADERS = [
  'Submitted At', 'Booking ID', 'Customer Name', 'Email', 'Phone',
  'Shoot Type', 'Package', 'Preferred Date', 'Session Location',
  'Preferred Location / City', 'Session Details', 'Package Total',
  'Deposit Due (50%)', 'Remaining Balance', 'Booking Status',
  'Deposit Status', 'Square Payment Link', 'Last Updated',
  'Internal Notes', 'Owner Notification'
];
const BOOKING_STATUSES = [
  'NEW REQUEST', 'UNDER REVIEW', 'APPROVED - AWAITING DEPOSIT',
  'DEPOSIT RECEIVED', 'CONFIRMED', 'COMPLETED', 'DECLINED'
];
const DEPOSIT_STATUSES = ['NOT SENT', 'PAYMENT LINK SENT', 'PAID'];

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getReviewSheet_() {
  const spreadsheet = getSpreadsheet_();
  let sheet = spreadsheet.getSheetByName('Reviews');
  if (!sheet) sheet = spreadsheet.insertSheet('Reviews');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(REVIEW_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getBookingsSheet_() {
  const spreadsheet = getSpreadsheet_();
  let sheet = spreadsheet.getSheetByName('Bookings');
  if (!sheet) sheet = spreadsheet.insertSheet('Bookings');

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, BOOKING_HEADERS.length).setValues([BOOKING_HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, BOOKING_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#c9a45c')
      .setFontColor('#090909')
      .setWrap(true);
    sheet.setFrozenColumns(2);
    sheet.setColumnWidths(1, BOOKING_HEADERS.length, 155);
    sheet.setColumnWidth(3, 190);
    sheet.setColumnWidth(4, 220);
    sheet.setColumnWidth(11, 280);
    sheet.setColumnWidth(17, 280);
    sheet.setColumnWidth(19, 260);
  }

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(BOOKING_STATUSES, true)
    .setAllowInvalid(false)
    .build();
  const depositRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(DEPOSIT_STATUSES, true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, 15, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(statusRule);
  sheet.getRange(2, 16, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(depositRule);

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, sheet.getMaxRows(), BOOKING_HEADERS.length).createFilter();
  }
  return sheet;
}

function doGet(e) {
  const sheet = getReviewSheet_();
  const rows = sheet.getDataRange().getValues();
  const reviews = rows.slice(1)
    .filter(row => String(row[4]).toUpperCase() === 'APPROVED' &&
                   String(row[5]).toLowerCase() === 'yes')
    .reverse()
    .map(row => ({
      name: String(row[1]).slice(0, 60),
      rating: Math.max(1, Math.min(5, Number(row[2]) || 5)),
      review: String(row[3]).slice(0, 1200)
    }));

  const payload = JSON.stringify({ reviews: reviews });
  const callback = e && e.parameter && e.parameter.callback;
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$.]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + payload + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(payload)
    .setMimeType(ContentService.MimeType.JSON);
}

function cleanCell_(value, maxLength) {
  let text = String(value || '').trim().slice(0, maxLength);
  if (/^[=+@-]/.test(text)) text = "'" + text;
  return text;
}

function saveBooking_(params) {
  const name = cleanCell_(params.Name || params.name, 80);
  const email = cleanCell_(params.Email || params.email, 160);
  const phone = cleanCell_(params.Phone || params.phone, 50);
  const shootType = cleanCell_(params['Shoot Type'] || params.shootType, 80);
  const packageName = cleanCell_(params['Selected Package'] || params.package, 100);
  const preferredDate = cleanCell_(params['Preferred Date'] || params.preferredDate, 30);
  const sessionLocation = cleanCell_(params['Session Location'] || params.sessionLocation, 120);
  const preferredLocation = cleanCell_(params['Preferred Location or City'] || params.preferredLocation, 160);
  const details = cleanCell_(params['Session Details'] || params.details, 2000);

  if (!name || !email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) ||
      !shootType || !packageName || !sessionLocation) {
    throw new Error('Please complete the required booking fields.');
  }

  const prices = {
    'Quick Shoot - $50': 50,
    'Basic Session - $75': 75,
    'Standard Session - $100': 100,
    'Premium Session - $150': 150,
    'Full Session - $200': 200
  };

  let total = Object.prototype.hasOwnProperty.call(prices, packageName) ? prices[packageName] : '';
  if (total !== '' && sessionLocation.toLowerCase().indexOf("photographer's location") !== -1) {
    total = Math.round(total * 0.8 * 100) / 100;
  }

  const deposit = total === '' ? '' : Math.round(total * 0.5 * 100) / 100;
  const balance = total === '' ? '' : Math.round((total - deposit) * 100) / 100;
  const bookingId = 'NFMS-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const now = new Date();
  const sheet = getBookingsSheet_();
  const lock = LockService.getScriptLock();

  lock.waitLock(10000);
  let rowNumber;
  try {
    sheet.appendRow([
      now, bookingId, name, email, phone, shootType, packageName,
      preferredDate, sessionLocation, preferredLocation, details,
      total, deposit, balance, 'NEW REQUEST', 'NOT SENT', '',
      now, '', 'PENDING'
    ]);
    rowNumber = sheet.getLastRow();
    if (total !== '') sheet.getRange(rowNumber, 12, 1, 3).setNumberFormat('$#,##0.00');
    sheet.getRange(rowNumber, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange(rowNumber, 18).setNumberFormat('yyyy-mm-dd hh:mm');
  } finally {
    lock.releaseLock();
  }

  let notificationStatus = 'SENT';
  const amountText = total === ''
    ? 'Custom event quote required'
    : 'Package total: $' + total.toFixed(2) +
      '\n50% deposit: $' + deposit.toFixed(2) +
      '\nRemaining balance: $' + balance.toFixed(2);

  const body = [
    'A new NFMS Photography booking request was submitted.',
    '',
    'Booking ID: ' + bookingId,
    'Customer: ' + name,
    'Email: ' + email,
    'Phone: ' + (phone || 'Not provided'),
    'Shoot type: ' + shootType,
    'Package: ' + packageName,
    'Preferred date: ' + (preferredDate || 'Not provided'),
    'Session location: ' + sessionLocation,
    'Preferred location/city: ' + (preferredLocation || 'Not provided'),
    '',
    amountText,
    '',
    'Session details:',
    details || 'None provided',
    '',
    'Initial status: NEW REQUEST',
    'Review availability before sending a Square payment link.'
  ].join('\n');

  try {
    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: 'New NFMS Booking Request - ' + bookingId,
      body: body
    });
  } catch (error) {
    notificationStatus = 'NOT SENT - authorize email notifications';
  }

  sheet.getRange(rowNumber, 20).setValue(notificationStatus);
  return bookingId;
}

function bookingResponse_(success, message) {
  const payload = JSON.stringify({
    type: 'nfms-booking-result',
    success: Boolean(success),
    message: String(message || '')
  });
  const page = '<!doctype html><html><head><meta charset="utf-8"></head><body><script>' +
    'window.parent.postMessage(' + payload + ', "*");' +
    '<\/script></body></html>';
  return HtmlService.createHtmlOutput(page);
}

function doPost(e) {
  const params = e && e.parameter ? e.parameter : {};

  if (String(params.formType || '').toLowerCase() === 'booking') {
    try {
      const bookingId = saveBooking_(params);
      return bookingResponse_(true, 'Booking request received. Reference: ' + bookingId);
    } catch (error) {
      return bookingResponse_(false, error && error.message ? error.message : 'Unknown booking error.');
    }
  }

  // Existing customer review submission remains supported.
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

function setupNFMSBookingTracker() {
  getBookingsSheet_();
  MailApp.getRemainingDailyQuota();
  return 'NFMS booking tracker is ready.';
}
