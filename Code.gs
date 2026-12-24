/* 購購🍎SJ周邊代購：收單與查詢（Google Apps Script）
   使用方式見教學。第一次請先執行 setup()。 */
var SHEET = '訂單';
var ST = ['待收預收', '已收預收', '已採購', '已到貨', '已出貨', '已結案'];
var SHIPS = ['面交', '7-11交貨便', '7-11賣貨便', '宅配'];
var FEE = [0, 1, 0, 1];      // 1 = 預收為商品全額＋運費
var OFF = [100, 0, 100, 0];  // 非全額者：預收＝商品金額－OFF
var PAYS = ['匯款', 'LINE Pay Money'];
var END = Date.UTC(2027, 0, 2, 11, 0, 0); // 116/01/02 19:00（台灣時間）
var PRODUCTS = [];
['K4', 'fromm', 'MAKESTAR', 'SOUNDWAVE'].forEach(function (n) {
  PRODUCTS.push({ n: 'D&E正規二輯｜' + n + '通路', end: END, sp: [['Moon Ver.', 850], ['Sun Ver.', 800], ['兩版', 1450]] });
});
var SPECS = [];
PRODUCTS.forEach(function (p, i) { p.sp.forEach(function (s) { SPECS.push({ i: i, n: s[0], p: s[1] }); }); });
var SQ = "'" + SHEET + "'!";
var QCOL = 13; // 第 13 欄（M）起為 12 個規格的數量

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function money(goods, s, fee) {
  var dep = FEE[s] ? goods + fee : Math.max(0, goods - OFF[s]);
  return { dep: dep, bal: goods + fee - dep };
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  var head = ['訂單編號', '時間', 'Line ID', '出貨方式', '付款方式', '商品金額', '運費(請填)', '預收', '尾款', '狀態', '備註', '品項明細'];
  SPECS.forEach(function (s) { head.push(PRODUCTS[s.i].n.replace('D&E正規二輯｜', '') + ' ' + s.n); });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8d9cc');
  sh.setFrozenRows(1);
  sh.getRange('C:C').setNumberFormat('@');
  sh.getRange('J2:J2000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ST, true).build());
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 150); sh.setColumnWidth(12, 320);
  var t = ss.getSheetByName('統計') || ss.insertSheet('統計');
  t.clear();
  t.getRange(1, 1, 1, 2).setValues([['品項', '採購數量']]).setFontWeight('bold').setBackground('#e8d9cc');
  var rows = SPECS.map(function (s, k) {
    var col = columnLetter(QCOL + k);
    return [PRODUCTS[s.i].n + '　' + s.n, '=SUM(' + SQ + col + '2:' + col + ')'];
  });
  t.getRange(2, 1, rows.length, 2).setValues(rows);
  var r = rows.length + 2;
  t.getRange(r, 1, 1, 2).setValues([['整團合計', '=SUM(B2:B' + (r - 1) + ')']]).setFontWeight('bold');
  t.getRange(r + 2, 1, 3, 2).setValues([
    ['訂單數', '=COUNTA(' + SQ + 'A2:A)'],
    ['已收預收', '=SUMIFS(' + SQ + 'H2:H,' + SQ + 'J2:J,"<>待收預收",' + SQ + 'A2:A,"<>")'],
    ['待收尾款', '=SUMIFS(' + SQ + 'I2:I,' + SQ + 'J2:J,"<>已結案",' + SQ + 'A2:A,"<>")']
  ]);
  t.setColumnWidth(1, 330);
}
function columnLetter(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse(e.postData.contents);
    if (d.a !== 'order') return out({ ok: false, e: '無法辨識的請求' });
    var q = d.q, s = +d.s, p = +d.p, line = String(d.l || '').replace(/\s/g, '').slice(0, 40);
    if (!Array.isArray(q) || q.length !== SPECS.length) return out({ ok: false, e: '訂單資料有誤' });
    if (!(s >= 0 && s < SHIPS.length) || !(p >= 0 && p < PAYS.length)) return out({ ok: false, e: '請選擇出貨與付款方式' });
    if (!line) return out({ ok: false, e: '請填寫 Line ID' });
    var now = Date.now(), goods = 0, total = 0, items = [];
    for (var k = 0; k < q.length; k++) {
      var n = Math.floor(+q[k]);
      if (!(n >= 0 && n <= 35)) return out({ ok: false, e: '數量有誤' });
      q[k] = n;
      if (n > 0) {
        if (now >= PRODUCTS[SPECS[k].i].end) return out({ ok: false, e: '「' + PRODUCTS[SPECS[k].i].n + '」已結單' });
        goods += n * SPECS[k].p; total += n;
        items.push(PRODUCTS[SPECS[k].i].n + '（' + SPECS[k].n + '）×' + n);
      }
    }
    if (!total) return out({ ok: false, e: '請先選擇商品' });
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
    var id = 'GG-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
    var t = Utilities.formatDate(new Date(now), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
    var row = [id, t, line, SHIPS[s], PAYS[p], goods, 0, '', '', ST[0], '', items.join('、')].concat(q);
    sh.appendRow(row);
    var r = sh.getLastRow();
    sh.getRange(r, 8).setFormula('=IF(OR(D' + r + '="7-11交貨便",D' + r + '="宅配"),F' + r + '+G' + r + ',MAX(0,F' + r + '-100))');
    sh.getRange(r, 9).setFormula('=F' + r + '+G' + r + '-H' + r);
    var m = money(goods, s, 0);
    return out({ ok: true, id: id, g: goods, dep: m.dep, bal: m.bal });
  } catch (err) {
    return out({ ok: false, e: '系統忙碌，請稍後再試' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  var a = e && e.parameter && e.parameter.a;
  if (a !== 'q') return out({ ok: true });
  var id = String(e.parameter.id || '').trim().toUpperCase();
  if (!/^GG-[0-9A-F]{10}$/.test(id)) return out({ ok: false, e: '訂單編號格式不正確' });
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  var last = sh.getLastRow();
  if (last < 2) return out({ ok: false, e: '查無此訂單' });
  var rows = sh.getRange(2, 1, last - 1, QCOL + SPECS.length - 1).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      var r = rows[i], s = SHIPS.indexOf(r[3]), p = PAYS.indexOf(r[4]);
      var q = r.slice(QCOL - 1, QCOL - 1 + SPECS.length).map(function (x) { return +x || 0; });
      var goods = 0;
      q.forEach(function (n, k) { goods += n * SPECS[k].p; });
      var fee = +r[6] || 0, m = money(goods, s, fee), line = String(r[2]);
      return out({ ok: true, o: { id: id, t: String(r[1]), q: q, s: s, p: p, l: line.slice(0, 2) + '***', g: goods, fee: fee, dep: m.dep, bal: m.bal, st: String(r[9]) } });
    }
  }
  return out({ ok: false, e: '查無此訂單' });
}
