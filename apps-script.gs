/** @OnlyCurrentDoc */

/**
 * 香港媽媽市集記帳 — Google Apps Script 雲端同步
 *
 * 綁定喺 Google Sheet「香港媽媽市集記帳_2026-12-19_20」
 * (File ID: 1IMJryctjyeDxjF7vTBNXBdYPxLEJ36z1wWmPODeH_u8)
 *
 * 部署：喺張 Sheet 揀「擴充功能 > Apps Script」，貼上呢個檔案內容，
 * 然後「部署 > 新增部署 > 網頁應用程式」，
 * 執行身分：我；誰可以存取：任何人。
 * 部署後將 /exec 網址交返，就可以寫入網頁嘅同步設定。
 *
 * 資料格式（第一個工作表，第 1 列係表頭）：
 * 交易ID | 日期 | 時間 | 裝置 | 品項ID | 品項 | 單價 | 數量 | 小計 | 該單總額 | 狀態
 */

var HEADERS = ['交易ID', '日期', '時間', '裝置', '品項ID', '品項', '單價', '數量', '小計', '該單總額', '狀態'];
var COL_TX_ID = 0;
var COL_STATUS = 10;

function getSheet_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  // 交易ID、日期、時間固定用純文字，避免 Sheets 自動轉做日期／數字
  var maxRows = sheet.getMaxRows();
  sheet.getRange(1, 1, maxRows, 1).setNumberFormat('@');
  sheet.getRange(1, 2, maxRows, 3).setNumberFormat('@');
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function cellToDateStr_(v) {
  if (v instanceof Date) {
    var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return String(v == null ? '' : v).trim();
}

function cellToTimeStr_(v) {
  if (v instanceof Date) {
    var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    return Utilities.formatDate(v, tz, 'HH:mm:ss');
  }
  if (typeof v === 'number') {
    // 時間被存成一日嘅小數
    var secs = Math.round(v * 86400);
    return pad2_(Math.floor(secs / 3600)) + ':' + pad2_(Math.floor((secs % 3600) / 60)) + ':' + pad2_(secs % 60);
  }
  return String(v == null ? '' : v).trim();
}

function toNumber_(v) {
  var n = Number(v);
  return isNaN(n) ? 0 : n;
}

/** 讀取所有未刪除嘅資料，按交易ID 聚合 */
function readRecords_() {
  var sheet = getSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  var map = {};
  var order = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var txId = String(row[COL_TX_ID] == null ? '' : row[COL_TX_ID]).trim();
    if (!txId) continue;
    var status = String(row[COL_STATUS] == null ? '' : row[COL_STATUS]).trim().toLowerCase();
    if (status === 'deleted') continue;

    if (!map[txId]) {
      map[txId] = {
        id: txId,
        date: cellToDateStr_(row[1]),
        time: cellToTimeStr_(row[2]),
        device: String(row[3] == null ? '' : row[3]),
        total: toNumber_(row[9]),
        items: []
      };
      order.push(txId);
    }
    map[txId].items.push({
      id: String(row[4] == null ? '' : row[4]),
      name: String(row[5] == null ? '' : row[5]),
      price: toNumber_(row[6]),
      qty: toNumber_(row[7]),
      subtotal: toNumber_(row[8])
    });
  }

  return order.map(function (id) { return map[id]; });
}

function doGet(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return jsonOut_({ ok: true, records: readRecords_() });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function doPost(e) {
  var payload;
  try {
    // 前端用 text/plain 送出，避免瀏覽器 CORS preflight
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOut_({ ok: false, error: 'invalid JSON' });
  }

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var sheet = getSheet_();
    var action = payload && payload.action;

    if (action === 'add') {
      var tx = payload.tx;
      if (!tx || !tx.id) return jsonOut_({ ok: false, error: 'missing tx' });
      var txId = String(tx.id);

      // idempotent：交易ID 已存在（包括已刪除）就唔重複寫
      var existing = {};
      var lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (var i = 0; i < ids.length; i++) {
          existing[String(ids[i][0]).trim()] = true;
        }
      }

      if (!existing[txId]) {
        var items = Array.isArray(tx.items) ? tx.items : [];
        var rows = [];
        for (var j = 0; j < items.length; j++) {
          var it = items[j] || {};
          rows.push([
            txId,
            String(tx.date || ''),
            String(tx.time || ''),
            String(tx.device || ''),
            String(it.id || ''),
            String(it.name || ''),
            toNumber_(it.price),
            toNumber_(it.qty),
            toNumber_(it.subtotal),
            toNumber_(tx.total),
            'active'
          ]);
        }
        if (rows.length > 0) {
          var startRow = sheet.getLastRow() + 1;
          sheet.getRange(startRow, 1, rows.length, 1).setNumberFormat('@');
          sheet.getRange(startRow, 2, rows.length, 3).setNumberFormat('@');
          sheet.getRange(startRow, 1, rows.length, HEADERS.length).setValues(rows);
        }
      }
      return jsonOut_({ ok: true, skipped: !!existing[txId] });
    }

    if (action === 'delete') {
      var targetId = String(payload.txId || '');
      if (!targetId) return jsonOut_({ ok: false, error: 'missing txId' });
      var marked = 0;
      var lr = sheet.getLastRow();
      if (lr >= 2) {
        var range = sheet.getRange(2, 1, lr - 1, HEADERS.length);
        var vals = range.getValues();
        for (var k = 0; k < vals.length; k++) {
          if (String(vals[k][COL_TX_ID]).trim() === targetId) {
            vals[k][COL_STATUS] = 'deleted';
            marked++;
          }
        }
        if (marked > 0) {
          range.setValues(vals);
        }
      }
      if (marked === 0) {
        // 刪除比新增先到（例如新增嗰部機當時斷線）：留一行墓碑，
        // 之後補傳嘅新增會因為交易ID 已存在而跳過，唔會令已刪除嘅單復活
        var tRow = sheet.getLastRow() + 1;
        sheet.getRange(tRow, 1, 1, 1).setNumberFormat('@');
        sheet.getRange(tRow, 1, 1, HEADERS.length).setValues([[targetId, '', '', '', '', '', '', '', '', '', 'deleted']]);
      }
      return jsonOut_({ ok: true, marked: marked });
    }

    return jsonOut_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
