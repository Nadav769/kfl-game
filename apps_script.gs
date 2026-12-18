/**
 * בועות לוח הכפל – סנכרון חשבונות דרך Google Sheet
 * מדביקים את כל הקובץ ב-Extensions > Apps Script של הגיליון, ושומרים.
 * Deploy > New deployment > Web app: Execute as = Me, Who has access = Anyone.
 *
 * הגיליון "recs" נוצר לבד. עמודות: seq | t | k | v | j (ו-j ממשיך לעמודות הבאות אם הוא ארוך)
 * t: s = מורה, u = תלמיד, c = כיתה, g = משחק
 */
var SHEET = 'recs';
var PAGE = 500;          // רשומות בכל משיכה
var CHUNK = 45000;       // תא בגיליון מחזיק עד 50,000 תווים
var TYPES = { s: 1, u: 1, c: 1, g: 1 };

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, 5).setValues([['seq', 't', 'k', 'v', 'j']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function rows_(sh) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var w = Math.max(5, sh.getLastColumn());
  return sh.getRange(2, 1, n, w).getValues();
}

function json_(row) {
  var s = '';
  for (var i = 4; i < row.length; i++) s += String(row[i] || '');
  return s;
}

function writeRow_(sh, r, seq, rec, js) {
  var parts = [];
  for (var i = 0; i < js.length; i += CHUNK) parts.push(js.slice(i, i + CHUNK));
  if (!parts.length) parts = [''];
  var w = Math.max(sh.getLastColumn(), 4 + parts.length);
  var line = [seq, rec.t, rec.k, rec.v].concat(parts);
  while (line.length < w) line.push('');
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  sh.getRange(r, 1, 1, w).setValues([line]);
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad json' }); }
  if (!body || body.a !== 'push' || !Array.isArray(body.recs)) return out_({ ok: false, err: 'bad request' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(), props = PropertiesService.getScriptProperties();
    var seq = +props.getProperty('seq') || 0;
    var data = rows_(sh), idx = {};
    for (var i = 0; i < data.length; i++) idx[data[i][1] + '|' + data[i][2]] = { r: i + 2, v: +data[i][3] || 0 };
    var saved = 0;
    body.recs.slice(0, 200).forEach(function (rec) {
      if (!rec || !TYPES[rec.t] || typeof rec.k !== 'string' || !rec.k || rec.k.length > 200) return;
      if (!rec.j || typeof rec.j !== 'object') return;
      rec.v = +rec.v || 0;
      var key = rec.t + '|' + rec.k, cur = idx[key], js = JSON.stringify(rec.j);
      if (cur) {
        if (rec.t === 'g' || cur.v >= rec.v) return;   // משחקים לא נדרסים; שומרים את הגרסה החדשה יותר
        seq++; writeRow_(sh, cur.r, seq, rec, js); cur.v = rec.v;
      } else {
        seq++; var r = sh.getLastRow() + 1; writeRow_(sh, r, seq, rec, js); idx[key] = { r: r, v: rec.v };
      }
      saved++;
    });
    props.setProperty('seq', String(seq));
    return out_({ ok: true, saved: saved, seq: seq });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.a !== 'pull') return out_({ ok: true, info: 'kfl sync' });
  var since = +p.since || 0, data = rows_(sheet_()), list = [];
  for (var i = 0; i < data.length; i++) if (+data[i][0] > since) list.push(data[i]);
  list.sort(function (a, b) { return a[0] - b[0]; });
  var page = list.slice(0, PAGE), recs = [], top = since;
  page.forEach(function (row) {
    var j; try { j = JSON.parse(json_(row)); } catch (err) { return; }
    recs.push({ t: row[1], k: String(row[2]), v: +row[3] || 0, j: j });
    if (+row[0] > top) top = +row[0];
  });
  return out_({ recs: recs, seq: top, more: list.length > PAGE });
}
