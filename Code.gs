const CONFIG = {
  STOCK_SHEET: 'STOCK LIST',
  HISTORY_SHEET: 'STOCK HISTORY',
  FIRST_PRODUCT_ROW: 5,
  QR_ID_COLUMN: 10, // J
  STOCK_QTY_COLUMN: 4 // D
};

function doGet(e) {
  const page = HtmlService.createTemplateFromFile('Index');
  page.appUrl = ScriptApp.getService().getUrl() || '';
  page.initialQr = (e && e.parameter && e.parameter.qr) ? String(e.parameter.qr) : '';

  return page.evaluate()
    .setTitle('MK Automobiles - QR Stock Scanner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Run once from Apps Script before deploying. Adds a permanent QR ID to column J.
function setupQrIds() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.STOCK_SHEET);
  if (!sh) throw new Error('Could not find sheet: ' + CONFIG.STOCK_SHEET);

  sh.getRange(4, CONFIG.QR_ID_COLUMN).setValue('QR ID');
  const lastRow = sh.getLastRow();
  if (lastRow < CONFIG.FIRST_PRODUCT_ROW) return 'No product rows found.';

  const count = lastRow - CONFIG.FIRST_PRODUCT_ROW + 1;
  const rows = sh.getRange(CONFIG.FIRST_PRODUCT_ROW, 1, count, CONFIG.QR_ID_COLUMN).getValues();
  const output = rows.map(row => {
    const company = String(row[0] || '').trim();
    const bike = String(row[1] || '').trim();
    const item = String(row[2] || '').trim();
    const existingId = String(row[CONFIG.QR_ID_COLUMN - 1] || '').trim();
    if (!company || !bike || !item) return [existingId];
    return [existingId || ('MK-' + Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase())];
  });
  sh.getRange(CONFIG.FIRST_PRODUCT_ROW, CONFIG.QR_ID_COLUMN, output.length, 1).setValues(output);
  return 'QR IDs created or preserved for complete product rows. Existing stock and history were not changed.';
}

function getProducts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.STOCK_SHEET);
  if (!sh) throw new Error('Could not find sheet: ' + CONFIG.STOCK_SHEET);
  const lastRow = sh.getLastRow();
  if (lastRow < CONFIG.FIRST_PRODUCT_ROW) return [];
  const values = sh.getRange(CONFIG.FIRST_PRODUCT_ROW, 1, lastRow - CONFIG.FIRST_PRODUCT_ROW + 1, CONFIG.QR_ID_COLUMN).getValues();
  return values.map((r, i) => ({
    row: CONFIG.FIRST_PRODUCT_ROW + i,
    company: String(r[0] || '').trim(),
    bike: String(r[1] || '').trim(),
    item: String(r[2] || '').trim(),
    stock: r[3] === '' || r[3] === null ? 0 : Number(r[3]),
    qrId: String(r[CONFIG.QR_ID_COLUMN - 1] || '').trim()
  })).filter(p => p.company && p.bike && p.item && p.qrId);
}

function findProductByQr(qrId) {
  const wanted = String(qrId || '').trim();
  if (!wanted) throw new Error('No QR value was received.');
  const product = getProducts().find(p => p.qrId === wanted);
  if (!product) throw new Error('This QR code is not registered in this stock sheet.');
  return product;
}

function applyStockMovement(qrId, movement, quantity) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    const type = String(movement || '').toUpperCase();
    const qty = Number(quantity);
    if (!['IN', 'OUT'].includes(type)) throw new Error('Choose Stock IN or Stock OUT.');
    if (!Number.isFinite(qty) || qty <= 0 || !Number.isInteger(qty)) throw new Error('Enter a whole number quantity greater than zero.');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const stock = ss.getSheetByName(CONFIG.STOCK_SHEET);
    const history = ss.getSheetByName(CONFIG.HISTORY_SHEET);
    if (!stock || !history) throw new Error('Required STOCK LIST or STOCK HISTORY sheet is missing.');

    const lastRow = stock.getLastRow();
    if (lastRow < CONFIG.FIRST_PRODUCT_ROW) throw new Error('No products found.');
    const ids = stock.getRange(CONFIG.FIRST_PRODUCT_ROW, CONFIG.QR_ID_COLUMN, lastRow - CONFIG.FIRST_PRODUCT_ROW + 1, 1).getDisplayValues();
    const index = ids.findIndex(r => String(r[0]).trim() === String(qrId).trim());
    if (index < 0) throw new Error('QR ID not found. Please print a QR label from the QR Labels tab.');

    const row = CONFIG.FIRST_PRODUCT_ROW + index;
    const details = stock.getRange(row, 1, 1, 4).getValues()[0];
    const company = String(details[0] || '').trim();
    const bike = String(details[1] || '').trim();
    const item = String(details[2] || '').trim();
    if (!company || !bike || !item) throw new Error('Product details are incomplete in STOCK LIST.');

    const oldValue = details[3];
    const previous = oldValue === '' || oldValue === null ? 0 : Number(oldValue);
    if (!Number.isFinite(previous) || previous < 0) throw new Error('Current stock quantity in column D is not a valid number.');
    const next = type === 'IN' ? previous + qty : previous - qty;
    if (next < 0) throw new Error('Insufficient stock. Available quantity is ' + previous + '.');

    // Update only Stock Qty in column D. Existing status/order formulas remain in place.
    stock.getRange(row, CONFIG.STOCK_QTY_COLUMN).setValue(next);

    const now = new Date();
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
    const dateText = Utilities.formatDate(now, tz, 'dd-MM-yyyy');
    const timeText = Utilities.formatDate(now, tz, 'HH:mm:ss');
    const change = type === 'IN' ? qty : -qty;
    const movementText = type === 'IN' ? 'STOCK ADDED' : 'STOCK REDUCED';
    history.appendRow([dateText, timeText, company, bike, item, previous, next, change, movementText]);

    return { success: true, company, bike, item, previous, next, change, movement: movementText, date: dateText, time: timeText };
  } finally {
    lock.releaseLock();
  }
}
