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
// טביעת SHA-256 של קוד ההתקנה של המנהל. הקוד עצמו לא כתוב כאן.
var ADMIN_SETUP_HASH = '340706b2680308ed12eea414e21fe4fc33d6e55778cda5b70e302097385cf910';

function hex_(bytes) {
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function sha_(t) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
}
// אותה נוסחה כמו hashStr במשחק
function pwHash_(alg, salt, pw) {
  var s = 'kfl2|' + salt + '|' + String(pw).trim().normalize('NFC');
  if (alg !== 'd') return sha_(s);
  var h = 5381, h2 = 52711;
  for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); h = ((h << 5) + h + c) | 0; h2 = ((h2 << 5) ^ (h2 >>> 2) ^ c) | 0; }
  return 'd' + (h >>> 0).toString(16) + (h2 >>> 0).toString(16);
}
function setupOk_(code) {
  var n = String(code || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  return !!n && sha_('kflsetup|' + n) === ADMIN_SETUP_HASH;
}
// כל רשומות הצוות (מורים ומנהלים) מהגיליון, עם הסיסמה המוצפנת
function staff_(data) {
  var m = {};
  for (var i = 0; i < data.length; i++) if (data[i][1] === 's') {
    try { m[String(data[i][2])] = JSON.parse(json_(data[i])); } catch (err) {}
  }
  return m;
}
// בדיקת שם וסיסמה. מגביל ניסיונות כדי למנוע ניחוש.
function auth_(staff, a) {
  if (!a || typeof a.n !== 'string' || typeof a.p !== 'string') return null;
  var cache = CacheService.getScriptCache(), ck = 'try|' + a.n, tries = +cache.get(ck) || 0;
  if (tries >= 15) return null;
  var st = staff[a.n];
  if (st && st.hash && st.salt && pwHash_(st.alg || 's', st.salt, a.p) === st.hash) return { k: a.n, st: st };
  cache.put(ck, String(tries + 1), 600);
  return null;
}
function isAdmin_(au) { return !!(au && au.st.role === 'admin' && au.st.status === 'approved'); }
// מה שנשלח החוצה: בלי סיסמה מוצפנת, ובלי אימייל למי שאינו מנהל
function clean_(t, j, admin) {
  if (t !== 's') return j;
  var o = {};
  for (var key in j) if (key !== 'hash' && (admin || key !== 'email')) o[key] = j[key];
  return o;
}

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
  if (body && body.a === 'pull') return pull_(body.since, body.auth);
  if (body && body.a === 'login') {
    var au0 = auth_(staff_(rows_(sheet_())), { n: body.n, p: body.p });
    return out_({ ok: !!au0 });
  }
  if (!body || body.a !== 'push' || !Array.isArray(body.recs)) return out_({ ok: false, err: 'bad request' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(), props = PropertiesService.getScriptProperties();
    var seq = +props.getProperty('seq') || 0;
    var data = rows_(sh), idx = {};
    for (var i = 0; i < data.length; i++) idx[data[i][1] + '|' + data[i][2]] = { r: i + 2, v: +data[i][3] || 0 };
    var saved = 0, rej = [], staff = staff_(data), au = auth_(staff, body.auth), admin = isAdmin_(au);
    body.recs.slice(0, 200).forEach(function (rec) {
      if (!rec || !TYPES[rec.t] || typeof rec.k !== 'string' || !rec.k || rec.k.length > 200) return;
      if (!rec.j || typeof rec.j !== 'object') return;
      rec.v = +rec.v || 0;
      var key = rec.t + '|' + rec.k, cur = idx[key];
      if (rec.t === 's') {
        var old = staff[rec.k], j = rec.j;
        if (!old) {
          // חשבון צוות חדש: מורה ממתין לאישור, או מנהל עם קוד ההתקנה, או מורה שהמנהל יצר
          if (typeof j.name !== 'string' || !j.hash || !j.salt) { rej.push(key); return; }
          if (j.role === 'admin') { if (!setupOk_(body.setup)) { rej.push(key); return; } j.status = 'approved'; }
          else if (j.role === 'teacher') { if (!admin) j.status = 'pending'; }
          else { rej.push(key); return; }
        } else {
          // עדכון: רק המנהל או בעל החשבון. התפקיד והסיסמה לא משתנים מבחוץ, והסטטוס משתנה רק אצל המנהל.
          if (!au || (!admin && au.k !== rec.k)) { rej.push(key); return; }
          j.role = old.role; j.salt = old.salt; j.hash = old.hash; j.alg = old.alg;
          if (!admin) j.status = old.status;
          if (j.email === undefined && old.email !== undefined) j.email = old.email;
        }
        staff[rec.k] = j;
      }
      var js = JSON.stringify(rec.j);
      if (cur) {
        if (rec.t === 'g' || cur.v >= rec.v) return;   // משחקים לא נדרסים; שומרים את הגרסה החדשה יותר
        seq++; writeRow_(sh, cur.r, seq, rec, js); cur.v = rec.v;
      } else {
        seq++; var r = sh.getLastRow() + 1; writeRow_(sh, r, seq, rec, js); idx[key] = { r: r, v: rec.v };
      }
      saved++;
    });
    props.setProperty('seq', String(seq));
    return out_({ ok: true, saved: saved, seq: seq, rej: rej });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.a !== 'pull') return out_({ ok: true, info: 'kfl sync' });
  return pull_(p.since, null);
}

function pull_(sinceIn, authIn) {
  var since = +sinceIn || 0, data = rows_(sheet_()), list = [];
  var admin = isAdmin_(auth_(staff_(data), authIn));
  for (var i = 0; i < data.length; i++) if (+data[i][0] > since) list.push(data[i]);
  list.sort(function (a, b) { return a[0] - b[0]; });
  var page = list.slice(0, PAGE), recs = [], top = since;
  page.forEach(function (row) {
    var j; try { j = JSON.parse(json_(row)); } catch (err) { return; }
    recs.push({ t: row[1], k: String(row[2]), v: +row[3] || 0, j: clean_(row[1], j, admin) });
    if (+row[0] > top) top = +row[0];
  });
  return out_({ recs: recs, seq: top, more: list.length > PAGE });
}
