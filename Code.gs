// 膜料管理同步後端 — 綁定共用試算表「膜料管理共用試算表」
// 部署為網頁應用程式：執行身分「我」，存取權「所有人」
// GET  -> 讀取「庫存總表」第 8 列開始的品項，JSON {items:[...]}
// POST -> 寫入整份品項清單到「庫存總表」第 8 列開始（只寫 A-H、J、L、M 欄，I、K 欄的公式保留）
var SHEET_NAME = '庫存總表';
var START_ROW = 8;
var MAX_ROWS = 50;

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
}

function doGet(e) {
  var sheet = getSheet();
  var vals = sheet.getRange(START_ROW, 1, MAX_ROWS, 13).getValues();
  var items = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    var name = r[1];
    if (!name) continue;
    items.push({
      sku: String(r[0] || ''), name: String(name), category: String(r[2] || ''),
      thicknessUm: Number(r[3]) || 0, widthMm: Number(r[4]) || 0,
      rollLengthM: Number(r[5]) || 0, unit: String(r[6] || '卷'),
      quantity: Number(r[7]) || 0, lowStockThreshold: Number(r[9]) || 0,
      note: String(r[11] || ''), updated: String(r[12] || '')
    });
  }
  return jsonOut({ ok: true, items: items });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var items = body.items || [];
    var sheet = getSheet();
    var today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    // 寫 A-H、J、L、M，I、K 公式欄不動
    var left = [], mid = [], right = [];
    for (var i = 0; i < MAX_ROWS; i++) {
      var it = items[i];
      if (it) {
        left.push([it.sku || '', it.name || '', it.category || '', it.thicknessUm || '', it.widthMm || '', it.rollLengthM || '', it.unit || '卷', it.quantity || 0]);
        mid.push([it.lowStockThreshold || '']);
        right.push([it.note || '', it.updated || today]);
      } else {
        left.push(['', '', '', '', '', '', '', '']);
        mid.push(['']);
        right.push(['', '']);
      }
    }
    sheet.getRange(START_ROW, 1, MAX_ROWS, 8).setValues(left);
    sheet.getRange(START_ROW, 10, MAX_ROWS, 1).setValues(mid);
    sheet.getRange(START_ROW, 12, MAX_ROWS, 2).setValues(right);
    // 出入庫紀錄：body.movements 有新異動就補一筆
    if (body.movements && body.movements.length) {
      var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('出入庫紀錄');
      var rows = body.movements.map(function (m) {
        return [m.date || today, m.sku || '', m.name || '', m.type || '', m.delta || '', m.after || '', m.by || '', m.note || ''];
      });
      log.getRange(log.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
    }
    return jsonOut({ ok: true, saved: items.length });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
