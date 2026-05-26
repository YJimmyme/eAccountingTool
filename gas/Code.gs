/**
 * 記帳本 - Google Apps Script 後端
 *
 * 【部署步驟】
 * 1. 開啟 Google Sheets，建立新試算表
 * 2. 點選「擴充功能」→「Apps Script」
 * 3. 將此檔案全部內容貼入編輯器，取代原有程式碼
 * 4. 點選「部署」→「新增部署作業」
 *    - 類型選「網頁應用程式」
 *    - 執行身分：「我」
 *    - 存取權：「所有人」
 * 5. 複製部署後產生的網址
 * 6. 貼入記帳本網頁的「設定」頁面
 *
 * 試算表欄位（程式會自動建立）：
 * ID | Date | Type | Category | Amount | Description | CreatedAt
 */

const SHEET_NAME = 'Transactions';

// ─── Sheet helper ──────────────────────────────────────────────────────────────
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    const headers = ['ID', 'Date', 'Type', 'Category', 'Amount', 'Description', 'CreatedAt'];
    sheet.appendRow(headers);
    const hRange = sheet.getRange(1, 1, 1, headers.length);
    hRange.setFontWeight('bold');
    hRange.setBackground('#f1f5f9');
    sheet.setFrozenRows(1);
    // Column widths
    sheet.setColumnWidth(1, 220); // ID
    sheet.setColumnWidth(2, 110); // Date
    sheet.setColumnWidth(3, 80);  // Type
    sheet.setColumnWidth(4, 100); // Category
    sheet.setColumnWidth(5, 100); // Amount
    sheet.setColumnWidth(6, 200); // Description
    sheet.setColumnWidth(7, 180); // CreatedAt
  }
  return sheet;
}

// ─── Router ────────────────────────────────────────────────────────────────────
function doGet(e) {
  let result;
  try {
    const action = e.parameter.action;
    if      (action === 'getAll') result = getAllRecords();
    else if (action === 'add')    result = addRecord(e.parameter);
    else if (action === 'delete') result = deleteRecord(e.parameter.id);
    else result = { success: false, error: 'Unknown action: ' + action };
  } catch (err) {
    result = { success: false, error: err.message };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─── Handlers ─────────────────────────────────────────────────────────────────
function getAllRecords() {
  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success: true, data: [] };

  const headers = data[0];
  const rows = data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });

  return { success: true, data: rows };
}

function addRecord(p) {
  if (!p.date || !p.type || !p.category || !p.amount) {
    return { success: false, error: 'Missing required fields' };
  }
  const sheet = getSheet();
  const id    = Utilities.getUuid();
  const now   = new Date().toISOString();

  sheet.appendRow([
    id,
    p.date,
    p.type,
    p.category,
    parseFloat(p.amount),
    p.description || '',
    now
  ]);

  SpreadsheetApp.flush();
  return { success: true, id: id };
}

function deleteRecord(id) {
  if (!id) return { success: false, error: 'Missing id' };

  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }

  return { success: false, error: 'Record not found' };
}

// ─── Manual test (can run from editor to verify sheet) ────────────────────────
function testSetup() {
  const sheet = getSheet();
  Logger.log('Sheet ready: ' + sheet.getName());
  Logger.log('Rows: ' + sheet.getLastRow());
}
