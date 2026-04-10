// ════════════════════════════════════════════════════════════════
//  Invoice Tracker — Google Sheets Uploader
//
//  One master spreadsheet with 3 tabs:
//    • Delivery Notes
//    • GRN
//    • Invoices
//
//  Each scan APPENDS rows to the correct tab.
//
//  SETUP (one-time):
//    1. script.google.com → New project → paste this code → Save
//    2. Deploy → New deployment → Web app
//       Execute as: Me  |  Who has access: Anyone
//    3. Copy the Web App URL → paste into the Invoice Tracker app
// ════════════════════════════════════════════════════════════════

// Sheet name comes from the request (date string like "2026-04-09")
// Falls back to today's date if not provided

const TABS = {
  delivery_note:   'Delivery Notes',
  tax_invoice:     'GRN',
  payment_invoice: 'Invoices'
};

const HEADERS = {
  delivery_note: [
    'Supplier', 'Store', 'Delivery Date', 'Invoice No.',
    'Pallet No.', 'SKU', 'Description', 'Sell-By Date',
    'Qty Delivered', 'Unit/Mass', 'Shelf Life Days', 'Notes'
  ],
  tax_invoice: [
    'Supplier', 'Store', 'Invoice No.', 'Invoice Date',
    'Order No.', 'Stock Code', 'Description', 'Pack Qty',
    'Unit Price', 'Sales Amt', 'VAT Amt', 'Amt Incl.', 'VAT %', 'Disc %'
  ],
  payment_invoice: [
    'Supplier', 'Supplier VAT', 'Customer', 'Invoice No.',
    'Invoice Date', 'Product Code', 'Description', 'Qty',
    'Unit Price', 'Disc %', 'Total Excl.', 'VAT', 'Total Incl.'
  ]
};

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const { doc_type, meta, items, sheet_date } = payload;

    if (!TABS[doc_type]) throw new Error('Unknown doc_type: ' + doc_type);

    // Use provided date or default to today
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const sheetName = (sheet_date || today).trim();

    const ss    = getOrCreateSpreadsheet(sheetName);
    const sheet = getOrCreateTab(ss, doc_type);
    // Flatten each item into one row
    const rows = (items || []).map(item => buildRow(doc_type, meta, item));
    if (rows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    }

    return json({ ok: true, url: ss.getUrl(), tab: TABS[doc_type], rows: rows.length, sheetName });
  } catch (err) {
    return json({ ok: false, error: err.message });
  }
}

// ── Row builders ───────────────────────────────────────────────────────────
function buildRow(docType, meta, item) {
  if (docType === 'delivery_note') return [
    meta.supplier       || '',
    meta.store          || '',
    meta.delivery_date  || '',
    meta.invoice_number || '',
    meta.pallet_number  || '',
    item.sku            || '',
    item.description    || '',
    item.sell_by_date   || '',
    item.qty_delivered  || 0,
    item.units_mass     || '',
    item.shelf_life_days|| 0,
    item.shelf_life_note|| ''
  ];

  if (docType === 'tax_invoice') return [
    meta.supplier       || '',
    meta.store          || '',
    meta.invoice_number || '',
    meta.invoice_date   || '',
    meta.order_number   || '',
    item.stock_code     || '',
    item.description    || '',
    item.pack_qty       || 0,
    item.unit_price     || 0,
    item.sales_amount   || 0,
    item.vat_amount     || 0,
    item.amount_incl    || 0,
    item.vat_rate       || 0,
    item.discount_pct   || 0
  ];

  if (docType === 'payment_invoice') return [
    meta.supplier       || '',
    meta.supplier_vat   || '',
    meta.customer       || '',
    meta.invoice_number || '',
    meta.invoice_date   || '',
    item.product_code   || '',
    item.description    || '',
    item.quantity       || 0,
    item.unit_price     || 0,
    item.discount_pct   || 0,
    item.total_excl     || 0,
    item.vat            || 0,
    item.total_incl     || 0
  ];

  return [];
}

// ── Spreadsheet helpers ────────────────────────────────────────────────────
function getOrCreateSpreadsheet(folderName) {
  // Get or create the folder with the user's name
  const folder = getOrCreateFolder(folderName);

  // Look for existing spreadsheet inside that folder
  const files = folder.getFilesByName(folderName);
  if (files.hasNext()) {
    return SpreadsheetApp.open(files.next());
  }

  // Create new spreadsheet, move it into the folder
  const ss = SpreadsheetApp.create(folderName);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);

  // Remove default blank sheet, create the 3 tabs
  const blank = ss.getSheets()[0];
  ['delivery_note', 'tax_invoice', 'payment_invoice'].forEach(type => {
    const s = ss.insertSheet(TABS[type]);
    styleHeaderRow(s, type);
  });
  ss.deleteSheet(blank);
  return ss;
}

function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

function getOrCreateTab(ss, docType) {
  const tabName = TABS[docType];
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
    styleHeaderRow(sheet, docType);
  }
  return sheet;
}

function styleHeaderRow(sheet, docType) {
  const headers = HEADERS[docType];
  if (!headers) return;
  const range = sheet.getRange(1, 1, 1, headers.length);
  range.setValues([headers]);
  range.setFontWeight('bold')
       .setBackground('#1A3A6B')
       .setFontColor('#FFFFFF')
       .setFontSize(10);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Health check
function doGet() {
  return json({ ok: true, message: 'Invoice Tracker uploader is running.' });
}
