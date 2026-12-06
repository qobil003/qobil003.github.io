// ===== Informatika testlari reytingi — Google Apps Script =====
// Google Sheets: Kengaytmalar → Apps Script → shu kodni qo'ying.

var SHEET_NAME = 'Natijalar';
var HEAD = ['Vaqt', 'Sinf', 'O‘quvchi', 'Mavzu', 'Ball', 'Jami', 'Foiz', 'Baho'];

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) { sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function key_(s) {
  return String(s).toLowerCase()
    .replace(/[‘’`ʻʼ´]/g, "'")
    .replace(/[\s,.;:]+/g, ' ')
    .trim();
}

// Har bir sinf bo'yicha reyting: o'quvchi har mavzudan ENG YAXSHI natijasini oladi,
// jami ball = barcha mavzulardagi eng yaxshi ballar yig'indisi.
function ratings_() {
  var sh = sheet_();
  var n = sh.getLastRow() - 1;
  var out = {};
  if (n < 1) return out;
  var rows = sh.getRange(2, 1, n, 8).getValues();
  var by = {};
  rows.forEach(function (r) {
    var sinf = r[1], k = key_(r[2]);
    if (!sinf || !k) return;
    by[sinf] = by[sinf] || {};
    var s = by[sinf][k] || (by[sinf][k] = { key: k, ism: '', topics: {}, last: 0 });
    s.ism = r[2];
    var t = new Date(r[0]).getTime();
    if (t > s.last) s.last = t;
    var prev = s.topics[r[3]] || 0;
    if (Number(r[4]) > prev) s.topics[r[3]] = Number(r[4]);
  });
  Object.keys(by).forEach(function (sinf) {
    var list = Object.keys(by[sinf]).map(function (k) {
      var s = by[sinf][k], total = 0;
      Object.keys(s.topics).forEach(function (m) { total += s.topics[m]; });
      return { key: k, ism: s.ism, total: total, last: s.last, topics: Object.keys(s.topics).length };
    });
    list.sort(function (a, b) { return b.total - a.total || a.last - b.last; });
    list.forEach(function (it, i) {
      it.rank = (i > 0 && list[i - 1].total === it.total) ? list[i - 1].rank : i + 1;
    });
    out[sinf] = list;
  });
  return out;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Test yakunlanganda natijani qabul qiladi
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var sinf = Number(d.sinf);
    var ism = String(d.ism || '').trim().slice(0, 80);
    var mavzu = String(d.mavzu || '').slice(0, 150);
    var ball = Number(d.ball), jami = Number(d.jami);
    if (!(sinf >= 1 && sinf <= 11) || !ism || !(jami > 0) || !(ball >= 0 && ball <= jami)) {
      return json_({ ok: false, error: 'Noto‘g‘ri ma’lumot' });
    }
    var foiz = Math.round(ball / jami * 100);
    sheet_().appendRow([new Date(), sinf, ism, mavzu, ball, jami, foiz, String(d.baho || '')]);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('top');

    var all = ratings_();
    updateRatingSheet_(all);
    var list = all[sinf] || [];
    var k = key_(ism), me = null;
    list.forEach(function (it) { if (it.key === k) me = it; });

    notify_('📝 YANGI TEST NATIJASI!\n\n👤 ' + ism + '\n🏫 ' + sinf + '-sinf\n📚 ' + mavzu +
            '\n📊 ' + ball + ' / ' + jami + ' (' + foiz + '%)\n🏅 ' + d.baho +
            (me ? '\n🏆 Sinf reytingi: ' + me.rank + '-o‘rin (' + me.total + ' ball)' : ''));

    return json_({
      ok: true,
      rank: me ? me.rank : null,
      count: list.length,
      total: me ? me.total : ball,
      top: list.slice(0, 3).map(function (it) { return { ism: it.ism, total: it.total, rank: it.rank }; })
    });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// "Reyting" varag'i: har bir sinf bo'yicha o'quvchilar 1-o'rindan boshlab tartiblanadi
function updateRatingSheet_(all) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Reyting') || ss.insertSheet('Reyting');
  var rows = [['Sinf', 'O‘rin', 'O‘quvchi', 'Jami ball', 'Mavzular soni', 'Oxirgi natija']];
  Object.keys(all).map(Number).sort(function (a, b) { return a - b; }).forEach(function (s) {
    all[s].forEach(function (it) {
      rows.push([s + '-sinf', it.rank, it.ism, it.total, it.topics, new Date(it.last)]);
    });
  });
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (rows.length > 1) sh.getRange(2, 6, rows.length - 1, 1).setNumberFormat('dd.MM.yyyy HH:mm');
}

// Qo'lda yangilash kerak bo'lsa (masalan, jadvalga o'zgartirish kiritsangiz): shu funksiyani ishga tushiring
function reytingniYangilash() {
  updateRatingSheet_(ratings_());
  CacheService.getScriptCache().remove('top');
}

// Asosiy sahifa uchun: har bir sinfning TOP-3 ro'yxati
function doGet() {
  var cache = CacheService.getScriptCache();
  var c = cache.get('top');
  if (c) return ContentService.createTextOutput(c).setMimeType(ContentService.MimeType.JSON);
  var all = ratings_(), out = {};
  Object.keys(all).forEach(function (s) {
    out[s] = all[s].slice(0, 3).map(function (it) { return { ism: it.ism, total: it.total, rank: it.rank }; });
  });
  var txt = JSON.stringify(out);
  cache.put('top', txt, 30);
  return ContentService.createTextOutput(txt).setMimeType(ContentService.MimeType.JSON);
}

// Ixtiyoriy: Telegramga xabar. Token KODDA emas, "Script properties"da saqlanadi.
function notify_(text) {
  var p = PropertiesService.getScriptProperties();
  var t = p.getProperty('BOT_TOKEN'), c = p.getProperty('CHAT_ID');
  if (!t || !c) return;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/sendMessage',
      { method: 'post', payload: { chat_id: c, text: text }, muteHttpExceptions: true });
  } catch (e) {}
}
