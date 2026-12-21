/**
 * Hungsui Assistant 的資料後端（Google Apps Script 網頁應用程式）
 *
 * 設定方式：
 * 1. 到 https://script.google.com 新增專案，把這整個檔案貼進 Code.gs。
 * 2. 把下面的 PASSWORD 改成你自己的密碼（app 第一次打開時要輸入同一組）。
 * 3. 右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *    執行身分：我；誰可以存取：所有人 → 部署，依指示授權。
 * 4. 把拿到的網址（https://script.google.com/macros/s/.../exec）給 Claude。
 */

var PASSWORD = '請改成你自己的密碼';

// 只允許碰這三份試算表；Expenditures 只能讀
var ALLOWED = {
  '17vCb3GsRwnDSfpBCBrAR1Kupgju3eAzYoWoxUU9JEsA': '週期追蹤',
  '1r5Vrt2QBWzq6QYmvahsUuQSQhgwqZm7qtasXaelwjAI': '貓奴日常',
  '1MImIzdLEfCuof5MbAYWc7rMCuHABK11ffbgC6FJg7pc': 'Expenditures'
};
var READ_ONLY = { '1MImIzdLEfCuof5MbAYWc7rMCuHABK11ffbgC6FJg7pc': true };

function doGet() {
  return json_({ ok: true, app: 'Hungsui Assistant' });
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!PASSWORD || req.key !== PASSWORD) {
      return json_({ ok: false, error: 'auth' });
    }
    if (req.tool === 'ping') return json_({ ok: true, payload: {} });
    var args = req.args || {};
    if (!ALLOWED[args.spreadsheetId]) return json_({ ok: false, error: 'sheet' });
    if (READ_ONLY[args.spreadsheetId] && req.tool !== 'get_values') return json_({ ok: false, error: 'read-only' });
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      return json_({ ok: true, payload: run_(req.tool, args) });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function run_(tool, args) {
  var ss = SpreadsheetApp.openById(args.spreadsheetId);
  if (tool === 'get_values') {
    var rg = String(args.range || '');
    var values;
    if (rg.indexOf('!') < 0) {
      var sh = ss.getSheetByName(rg.replace(/^'|'$/g, '').replace(/''/g, "'"));
      if (!sh) throw new Error('找不到分頁 ' + rg);
      values = sh.getDataRange().getDisplayValues();
    } else {
      values = ss.getRange(rg).getDisplayValues();
    }
    while (values.length && values[values.length - 1].every(function (c) { return c === ''; })) values.pop();
    return { values: values };
  }
  if (tool === 'update_values') {
    var rows = args.values || [];
    if (!rows.length) return {};
    var w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    rows = rows.map(function (r) { r = r.slice(); while (r.length < w) r.push(''); return r; });
    var start = ss.getRange(args.range);
    start.offset(0, 0, rows.length, w).setValues(rows);
    return {};
  }
  if (tool === 'batch_clear_values') {
    (args.ranges || []).forEach(function (r) { ss.getRange(r).clearContent(); });
    return {};
  }
  if (tool === 'update_spreadsheet') {
    (args.requests || []).forEach(function (q) {
      if (q.addSheet) {
        var p = q.addSheet.properties || {};
        if (!ss.getSheetByName(p.title)) {
          var sh = ss.insertSheet(p.title);
          if (p.gridProperties && p.gridProperties.frozenRowCount) sh.setFrozenRows(p.gridProperties.frozenRowCount);
        }
      }
    });
    return {};
  }
  throw new Error('unknown tool: ' + tool);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
