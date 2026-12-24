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

// 只允許碰這三份試算表；Expenditures 只能讀取、修改非公式的格子、新增一行
var ALLOWED = {
  '17vCb3GsRwnDSfpBCBrAR1Kupgju3eAzYoWoxUU9JEsA': '週期追蹤',
  '1r5Vrt2QBWzq6QYmvahsUuQSQhgwqZm7qtasXaelwjAI': '貓奴日常',
  '1MImIzdLEfCuof5MbAYWc7rMCuHABK11ffbgC6FJg7pc': 'Expenditures'
};
var LIMITED = { '1MImIzdLEfCuof5MbAYWc7rMCuHABK11ffbgC6FJg7pc': true };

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
    if (LIMITED[args.spreadsheetId] && req.tool !== 'get_values' && req.tool !== 'update_values' && req.tool !== 'insert_row') return json_({ ok: false, error: 'read-only' });
    // 讀取不用排隊，可以同時進行；只有寫入才上鎖
    if (req.tool === 'get_values') return json_({ ok: true, payload: run_(req.tool, args) });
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
    var range;
    if (rg.indexOf('!') < 0) {
      var sh = ss.getSheetByName(rg.replace(/^'|'$/g, '').replace(/''/g, "'"));
      if (!sh) throw new Error('找不到分頁 ' + rg);
      range = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), Math.max(sh.getLastColumn(), 1));
    } else {
      range = ss.getRange(rg);
    }
    var values = range.getDisplayValues();
    while (values.length && values[values.length - 1].every(function (c) { return c === ''; })) values.pop();
    var out = { values: values };
    if (args.withFormulas) out.formulas = range.getFormulas().slice(0, values.length);
    return out;
  }
  if (tool === 'update_values') {
    var rows = args.values || [];
    if (!rows.length) return {};
    var w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    rows = rows.map(function (r) { r = r.slice(); while (r.length < w) r.push(''); return r; });
    var target = ss.getRange(args.range).offset(0, 0, rows.length, w);
    if (LIMITED[args.spreadsheetId] && target.getFormulas().some(function (r) { return r.some(function (f) { return f; }); })) {
      throw new Error('這格是公式，不能從 app 修改');
    }
    target.setValues(rows);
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
  if (tool === 'insert_row') {
    // 在 args.row（從 1 起算）前面插入一整列，複製上一列的格式和這張表的公式，並讓合計公式涵蓋新的一列
    var sh2 = ss.getSheetByName(args.sheet);
    if (!sh2) throw new Error('找不到分頁 ' + args.sheet);
    var row = Math.floor(args.row), c0 = Math.floor(args.c0), c1 = Math.floor(args.c1);
    if (!(row >= 2 && c0 >= 1 && c1 >= c0)) throw new Error('位置不正確');
    sh2.insertRowBefore(row);
    var lastCol = sh2.getMaxColumns();
    sh2.getRange(row - 1, 1, 1, lastCol).copyTo(sh2.getRange(row, 1, 1, lastCol), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    var w2 = c1 - c0 + 1;
    var src = sh2.getRange(row - 1, c0, 1, w2).getFormulasR1C1()[0];
    var dst = sh2.getRange(row, c0, 1, w2);
    var cur = dst.getFormulasR1C1()[0];
    var changed = false;
    for (var i = 0; i < w2; i++) { if (src[i]) { cur[i] = src[i]; changed = true; } }
    if (changed) {
      for (var j = 0; j < w2; j++) {
        if (cur[j]) dst.getCell(1, j + 1).setFormulaR1C1(cur[j]);
      }
    }
    if (args.totalRow) {
      var tr = Math.floor(args.totalRow) + 1; // 插入後合計列往下移一列
      var tRange = sh2.getRange(tr, c0, 1, w2);
      var tf = tRange.getFormulas()[0];
      for (var k = 0; k < w2; k++) {
        if (!tf[k]) continue;
        var nf = tf[k].replace(/(\$?[A-Z]+\$?)(\d+):(\$?[A-Z]+\$?)(\d+)/g, function (m, a, r1, b, r2) {
          return (+r2 === row - 1) ? a + r1 + ':' + b + row : m;
        });
        if (nf !== tf[k]) tRange.getCell(1, k + 1).setFormula(nf);
      }
    }
    return {};
  }
  throw new Error('unknown tool: ' + tool);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
