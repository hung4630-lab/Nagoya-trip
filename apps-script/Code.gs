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
  '交通': ['ID', '日期', '區間', '交通工具', '所需時間', '票價(円)', '預約', '資料來源', '金額(円)', '台灣付(TWD)'],
  '票券': ['ID', '日期', '票券名稱', '類型', '數量', '單價(円)', '台灣付(TWD)', '預訂狀態', '確認編號', '連結', '備註'],
  '餐飲': ['ID', '日期', '餐別', '店名', '地點', '推薦餐點', '費用(円)', '預訂狀態', '連結', '備註'],
  '住宿': ['ID', '入住日', '晚數', '地點', '住宿名稱', '費用(TWD)', '預訂狀態', '確認編號', '入住退房時間', '離車站', '備註'],
  '祭典': ['ID', '活動', '地點', '日期與時間', '對本行程', '資料來源'],
  '預算': ['ID', '項目', '日本付(円)', '台灣付(TWD)', '說明', '日期'],
  '清單': ['ID', '時機', '事項', '完成', '備註'],
  '待查': ['ID', '項目', '哪一天', '去哪查', '結果'],
  '心情': ['ID', '日期', '時間', '文字', '照片ID'],
};
const TABLES = Object.keys(HEADERS);
const VERSION = 3;  // 網頁會檢查這個數字，太舊時提醒更新部署

// 這些欄位設成純文字，避免試算表把 2027-01-10 或 18:50 自動轉成日期時間
const TEXT_COLUMNS = ['ID', '日期', '時間', '入住日'];

/**
 * 在 Apps Script 編輯器選這個函式按「執行」：
 * 建立缺少的工作表；已存在的工作表只在最右邊補上缺少的欄位，原有資料不動。
 * 沒有金鑰時產生一組。可以重複執行。
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  TABLES.forEach(name => {
    const wanted = HEADERS[name];
    let sheet = ss.getSheetByName(name);
    let added = wanted;  // 這次新加的欄位：只對它們設定純文字格式，不動既有資料
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, wanted.length).setValues([wanted]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      if (name === '清單') sheet.getRange(2, wanted.indexOf('完成') + 1, sheet.getMaxRows() - 1, 1).insertCheckboxes();
    } else {
      const have = sheet.getLastColumn() ? headers_(sheet) : [];
      const missing = added = wanted.filter(h => have.indexOf(h) < 0);
      if (missing.length) {
        const start = have.length + 1;
        if (start + missing.length - 1 > sheet.getMaxColumns()) {
          sheet.insertColumnsAfter(sheet.getMaxColumns(), start + missing.length - 1 - sheet.getMaxColumns());
        }
        sheet.getRange(1, start, 1, missing.length).setValues([missing]).setFontWeight('bold');
        Logger.log(name + ' 補上欄位：' + missing.join('、'));
      }
    }
    const headers = headers_(sheet);
    added.filter(h => TEXT_COLUMNS.indexOf(h) >= 0).forEach(h => {
      sheet.getRange(1, headers.indexOf(h) + 1, sheet.getMaxRows(), 1).setNumberFormat('@');
    });
  });

  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
    props.setProperty('TOKEN', token);
  }
  Logger.log('存取金鑰（網頁「設定」要填這個）：' + token);
  Logger.log('照片資料夾：' + photoFolder_().getUrl());
}

function doGet(e) {
  return respond_(() => {
    checkToken_(e.parameter.token);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = {};
    const missing = [];
    TABLES.forEach(name => {
      const sheet = ss.getSheetByName(name);
      if (sheet) data[name] = readTable_(sheet);
      else { data[name] = []; missing.push(name); }
    });
    return { ok: true, version: VERSION, missing: missing, data: data, sheetUrl: ss.getUrl() };
  });
}

function doPost(e) {
  return respond_(() => {
    const body = JSON.parse(e.postData.contents);
    checkToken_(body.token);
    if (body.action === 'upload') return { ok: true, id: uploadPhoto_(body) };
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
  if (!sheet) throw new Error('找不到工作表：' + name + '。請在 Apps Script 重新執行 setup');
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
  const absent = HEADERS[sheet.getName()].filter(h => headers.indexOf(h) < 0 && row[h] !== undefined && row[h] !== '');
  if (absent.length) throw new Error('試算表「' + sheet.getName() + '」缺少欄位：' + absent.join('、') + '。請在 Apps Script 重新執行 setup');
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
  // 心情小語的照片一起移到雲端硬碟的垃圾桶（30 天內可以救回）
  const headers = headers_(sheet), col = headers.indexOf('照片ID');
  if (col >= 0) {
    const photoId = String(sheet.getRange(index, col + 1).getValue());
    if (photoId && photoId.indexOf('data:') !== 0) {
      try { DriveApp.getFileById(photoId).setTrashed(true); } catch (err) { /* 檔案已不在 */ }
    }
  }
  sheet.deleteRow(index);
}

/* ---------- 照片（心情小語） ---------- */

// 照片存在雲端硬碟「旅行規劃網頁照片」資料夾；資料夾 ID 記在指令碼屬性 PHOTO_FOLDER
function photoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PHOTO_FOLDER');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) { /* 被刪掉了，重建 */ }
  }
  const folder = DriveApp.createFolder('旅行規劃網頁照片');
  props.setProperty('PHOTO_FOLDER', folder.getId());
  return folder;
}

// 網頁傳來 base64 的 JPEG：存成檔案，設成「知道連結的人可以檢視」，網頁才能顯示
function uploadPhoto_(body) {
  if (!body.data) throw new Error('沒有收到照片');
  const bytes = Utilities.base64Decode(body.data);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('照片太大');
  const blob = Utilities.newBlob(bytes, body.mime || 'image/jpeg', body.name || ('photo-' + Date.now() + '.jpg'));
  const file = photoFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}
