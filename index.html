/**
 * 2027 名古屋・北陸 5 日旅遊手帳 — Google 試算表雙向同步後端 (Google Apps Script)
 *
 * 綁定試算表：2027 名古屋北陸旅遊記帳表
 * Spreadsheet ID: 1GkEC29f2woDV9CtBIJY1pDJoDm8RXbsFVn5Nt6ra8Fg
 *
 * 部署步驟：
 * 1. 開啟試算表 → 上方選單「擴充功能」→「Apps Script」
 * 2. 將編輯器預設程式碼全部刪除，貼上本檔全部內容並按儲存（Ctrl+S / Cmd+S）
 * 3. 右上角「部署」→「新增部署」→ 選取類型「網頁應用程式」
 *    - 執行身分：我（您的 Google 帳號）
 *    - 誰可以存取：所有人
 * 4. 點選「部署」並完成授權，複製產生的「網頁應用程式網址」（https://script.google.com/macros/s/.../exec）
 * 5. 將網址貼回旅遊手帳網頁（或提供給開發者寫入預設網址），所有旅伴即可即時共用同一份帳本！
 */

var SPREADSHEET_ID = '1GkEC29f2woDV9CtBIJY1pDJoDm8RXbsFVn5Nt6ra8Fg';
var SHEET_MAIN = '總花費';
var SHEET_PROXY = '代購';
var HEADERS = [
  'ID', '日期', '分類', '項目', '付款人', '幣別',
  '費用(NTD)', '手續費(NTD)', '費用(JPY)', '手續費(JPY)',
  '匯率', '結帳方式', '備註', '記錄時間'
];

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDateCell_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  // Normalize 2027/1/25 or 2027/01/25 -> 2027-01-25
  var m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  }
  return s;
}

function sanitizeText_(val) {
  var s = val === null || val === undefined ? '' : String(val).trim();
  if (/^[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function toNum_(val) {
  var n = Number(val);
  return isNaN(n) ? 0 : n;
}

function rowToRecord_(row, sheetName, rowIndex, tz) {
  var rawId = row[0] !== undefined && row[0] !== '' ? String(row[0]).trim() : '';
  var note = String(row[3] || '').trim();
  var jpy = toNum_(row[8]);
  var ntd = toNum_(row[6]);
  if (!rawId && !note && jpy === 0 && ntd === 0) {
    return null;
  }

  var category = String(row[2] || (sheetName === SHEET_PROXY ? '代購項目' : '總花費')).trim();
  var currency = String(row[5] || (jpy > 0 ? 'JPY' : 'TWD')).trim();
  var rateVal = row[10];
  var rate = (rateVal === '' || rateVal === null || rateVal === undefined || rateVal === '-') ? '-' : (isNaN(Number(rateVal)) ? String(rateVal) : Number(rateVal));

  var createdAt = '';
  if (row[13]) {
    if (Object.prototype.toString.call(row[13]) === '[object Date]' && !isNaN(row[13].getTime())) {
      createdAt = Utilities.formatDate(row[13], tz, 'yyyy-MM-dd HH:mm:ss');
    } else {
      createdAt = String(row[13]);
    }
  }

  return {
    id: rawId || ('sheet-' + sheetName + '-' + rowIndex),
    date: formatDateCell_(row[1], tz),
    category: category,
    note: note || '旅遊消費',
    payer: String(row[4] || '').trim(),
    currency: currency === 'TWD' ? 'TWD' : 'JPY',
    ntd: ntd,
    feeNtd: toNum_(row[7]),
    jpy: jpy,
    feeJpy: toNum_(row[9]),
    rate: rate,
    payment: String(row[11] || 'Cash').trim(),
    remark: String(row[12] || '').trim(),
    createdAt: createdAt
  };
}

function recordToRow_(data, tz) {
  var id = String(data.id || (Date.now() + '-' + Math.floor(Math.random() * 10000)));
  var category = data.category === '代購項目' ? '代購項目' : '總花費';
  var currency = data.currency === 'TWD' ? 'TWD' : 'JPY';
  var nowStr = data.createdAt ? String(data.createdAt) : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  var rateVal = (data.rate === '-' || data.rate === '' || data.rate === null || data.rate === undefined) ? '-' : Number(data.rate);
  if (rateVal !== '-' && isNaN(rateVal)) rateVal = '-';

  return [
    id,
    formatDateCell_(data.date, tz),
    category,
    sanitizeText_(data.note || '旅遊消費'),
    sanitizeText_(data.payer || ''),
    currency,
    toNum_(data.ntd),
    toNum_(data.feeNtd),
    toNum_(data.jpy),
    toNum_(data.feeJpy),
    rateVal,
    sanitizeText_(data.payment || 'Cash'),
    sanitizeText_(data.remark || ''),
    nowStr
  ];
}

function readAllRecords_(ss) {
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';
  var records = [];

  [SHEET_MAIN, SHEET_PROXY].forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) return;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return;

    var values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    for (var i = 0; i < values.length; i++) {
      var rec = rowToRecord_(values[i], name, i + 2, tz);
      if (rec) records.push(rec);
    }
  });

  records.sort(function (a, b) {
    if (a.date !== b.date) return a.date.localeCompare(b.date);
    return String(a.id).localeCompare(String(b.id));
  });

  return records;
}

function existingIdSet_(ss) {
  var set = {};
  [SHEET_MAIN, SHEET_PROXY].forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) return;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return;
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var id = String(ids[i][0] || '').trim();
      if (id) set[id] = true;
    }
  });
  return set;
}

function deleteById_(ss, targetId) {
  var needle = String(targetId || '').trim();
  if (!needle) return false;
  var deleted = false;

  [SHEET_MAIN, SHEET_PROXY].forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) return;
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return;
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0] || '').trim() === needle) {
        sheet.deleteRow(i + 2);
        deleted = true;
      }
    }
  });

  return deleted;
}

/**
 * GET: 讀取所有記帳資料
 * 支援：?action=ping（測試連線）或無參數（回傳全部記錄）
 */
function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'list';
    if (action === 'ping') {
      return jsonOutput_({ ok: true, message: 'Google Sheet Sync Ready', sheetId: SPREADSHEET_ID });
    }
    var ss = getSpreadsheet_();
    var records = readAllRecords_(ss);
    return jsonOutput_({
      ok: true,
      updatedAt: new Date().toISOString(),
      records: records
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

/**
 * POST: 新增、刪除或批次匯入記帳資料
 * payload.action: 'add' (預設) | 'delete' | 'batchAdd'
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var action = payload.action || 'add';
    var ss = getSpreadsheet_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Taipei';

    if (action === 'delete') {
      var deleted = deleteById_(ss, payload.id);
      return jsonOutput_({ ok: true, action: 'delete', id: String(payload.id || ''), deleted: deleted });
    }

    if (action === 'batchAdd') {
      var items = Array.isArray(payload.records) ? payload.records : [];
      var existing = existingIdSet_(ss);
      var mainRows = [];
      var proxyRows = [];
      var skipped = 0;

      for (var i = 0; i < items.length; i++) {
        var item = items[i];
        var itemId = String(item.id || '').trim();
        if (itemId && existing[itemId]) {
          skipped++;
          continue;
        }
        var row = recordToRow_(item, tz);
        if (row[2] === '代購項目') proxyRows.push(row);
        else mainRows.push(row);
        existing[row[0]] = true;
      }

      if (mainRows.length > 0) {
        var ms = getOrCreateSheet_(ss, SHEET_MAIN);
        ms.getRange(ms.getLastRow() + 1, 1, mainRows.length, HEADERS.length).setValues(mainRows);
      }
      if (proxyRows.length > 0) {
        var ps = getOrCreateSheet_(ss, SHEET_PROXY);
        ps.getRange(ps.getLastRow() + 1, 1, proxyRows.length, HEADERS.length).setValues(proxyRows);
      }

      return jsonOutput_({
        ok: true,
        action: 'batchAdd',
        added: mainRows.length + proxyRows.length,
        skipped: skipped
      });
    }

    // 預設 action === 'add'（支援直接傳入單筆 record 或 { action: 'add', record: {...} }）
    var rec = payload.record || payload;
    var rowData = recordToRow_(rec, tz);
    var recId = rowData[0];
    var idsNow = existingIdSet_(ss);

    if (idsNow[recId]) {
      return jsonOutput_({ ok: true, action: 'add', duplicate: true, id: recId });
    }

    var targetSheetName = rowData[2] === '代購項目' ? SHEET_PROXY : SHEET_MAIN;
    var targetSheet = getOrCreateSheet_(ss, targetSheetName);
    targetSheet.appendRow(rowData);

    return jsonOutput_({ ok: true, action: 'add', duplicate: false, id: recId });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
