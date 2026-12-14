/**
 * 旅行規劃網頁的後端 (Google Apps Script)
 *
 * 安裝方式見 README.md：
 * 1. 在試算表「擴充功能 → Apps Script」貼上這整個檔案。
 * 2. 執行一次 setup：建立缺少的工作表，並產生存取金鑰（在執行紀錄裡）。
 * 3. 「部署 → 新增部署作業 → 網頁應用程式」，執行身分「我」，存取權「所有人」。
 * 4. 網頁的「設定」填部署網址和存取金鑰。
 *
 * 存取金鑰存在「專案設定 → 指令碼屬性」的 TOKEN，不寫在程式碼裡，
 * 所以這個檔案可以公開放到 GitHub。
 */

// 網頁讀寫的工作表和欄位（第一欄必須是 ID）。要和 index.html 的 SCHEMA 一致。
const HEADERS = {
  '總覽': ['ID', '項目', '內容'],
  '每日': ['ID', '日期', '標題', '上午', '下午', '晚上', '住宿', '交通方式', '要先訂的票', '預算(円)', '備註'],
  '行程': ['ID', '日期', '時間', '類別', '項目', '地點', '交通', '費用(円)', '預訂狀態', '備註', '連結'],
  '交通': ['ID', '日期', '區間', '交通工具', '所需時間', '票價(円)', '預約', '資料來源'],
  '住宿': ['ID', '入住日', '晚數', '地點', '住宿名稱', '費用(TWD)', '預訂狀態', '確認編號', '入住退房時間', '離車站', '備註'],
  '祭典': ['ID', '活動', '地點', '日期與時間', '對本行程', '資料來源'],
  '預算': ['ID', '項目', '日本付(円)', '台灣付(TWD)', '說明'],
  '清單': ['ID', '時機', '事項', '完成', '備註'],
  '待查': ['ID', '項目', '哪一天', '去哪查', '結果'],
};
const TABLES = Object.keys(HEADERS);

// 這些欄位設成純文字，避免試算表把 2027-01-10 或 18:50 自動轉成日期時間
const TEXT_COLUMNS = ['ID', '日期', '時間', '入住日'];

/**
 * 在 Apps Script 編輯器選這個函式按「執行」：
 * 建立缺少的工作表（已存在的不會動），並在沒有金鑰時產生一組。
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  TABLES.forEach(name => {
    if (ss.getSheetByName(name)) return;
    const sheet = ss.insertSheet(name);
    const headers = HEADERS[name];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    headers.forEach((h, i) => {
      if (TEXT_COLUMNS.indexOf(h) >= 0) sheet.getRange(1, i + 1, sheet.getMaxRows(), 1).setNumberFormat('@');
    });
    if (name === '清單') sheet.getRange(2, headers.indexOf('完成') + 1, sheet.getMaxRows() - 1, 1).insertCheckboxes();
  });

  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
    props.setProperty('TOKEN', token);
  }
  Logger.log('存取金鑰（網頁「設定」要填這個）：' + token);
}

function doGet(e) {
  return respond_(() => {
    checkToken_(e.parameter.token);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = {};
    TABLES.forEach(name => { data[name] = readTable_(getSheet_(ss, name)); });
    return { ok: true, data: data, sheetUrl: ss.getUrl() };
  });
}

function doPost(e) {
  return respond_(() => {
    const body = JSON.parse(e.postData.contents);
    checkToken_(body.token);
    if (TABLES.indexOf(body.table) < 0) throw new Error('未知的資料表：' + body.table);

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = getSheet_(SpreadsheetApp.getActiveSpreadsheet(), body.table);
      if (body.action === 'save') return { ok: true, row: saveRow_(sheet, body.row || {}) };
      if (body.action === 'delete') { deleteRow_(sheet, body.id); return { ok: true }; }
      throw new Error('未知的動作：' + body.action);
    } finally {
      lock.releaseLock();
    }
  });
}

/* ---------- helpers ---------- */

function respond_(fn) {
  let out;
  try { out = fn(); } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function checkToken_(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!expected) throw new Error('後端還沒設定存取金鑰：請在 Apps Script 執行一次 setup');
  if (token !== expected) throw new Error('存取金鑰不正確');
}

function getSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('找不到工作表：' + name);
  return sheet;
}

function headers_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
}

function readTable_(sheet) {
  if (lastDataRow_(sheet) < 2) return [];
  const tz = Session.getScriptTimeZone();
  const values = sheet.getDataRange().getValues();
  const headers = values.shift().map(String);
  return values
    .filter(r => String(r[0]).trim() !== '')
    .map(r => {
      const o = {};
      headers.forEach((h, i) => {
        let v = r[i];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, h.indexOf('時間') >= 0 ? 'HH:mm' : 'yyyy-MM-dd');
        o[h] = v;
      });
      return o;
    });
}

// 最後一筆有 ID 的列。不能用 getLastRow()：勾選框欄位的空白列也有值 (FALSE)，會被算進去。
function lastDataRow_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return 1;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]).trim() !== '') return i + 2;
  }
  return 1;
}

function findRowIndex_(sheet, id) {
  const last = lastDataRow_(sheet);
  if (last < 2 || !id) return -1;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function clean_(v) {
  if (v === null || v === undefined) return '';
  // 防止文字被當成公式執行
  if (typeof v === 'string' && /^[=+@]/.test(v)) return "'" + v;
  return v;
}

function saveRow_(sheet, row) {
  const headers = headers_(sheet);
  if (!row.ID) row.ID = Utilities.getUuid().slice(0, 8);
  const values = [headers.map(h => clean_(row[h]))];

  let index = findRowIndex_(sheet, row.ID);
  if (index < 0) {
    index = lastDataRow_(sheet) + 1;
    if (index > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
  }
  sheet.getRange(index, 1, 1, headers.length).setValues(values);

  const saved = {};
  headers.forEach(h => { saved[h] = row[h] === undefined ? '' : row[h]; });
  return saved;
}

function deleteRow_(sheet, id) {
  const index = findRowIndex_(sheet, id);
  if (index < 0) throw new Error('找不到這筆資料，可能已被刪除');
  sheet.deleteRow(index);
}
