/**
 * עוגיית הכפל – שרת קטן ב-Google Apps Script (גרסה 2)
 * חשבון: ugiyat.hakefel@gmail.com · © 2026 גל קליין · Kleinzmer
 *
 * מה הוא עושה:
 *  1. verify_start  – שולח קוד אימות בן 6 ספרות למייל של הורה או מורה.
 *  2. verify_check  – בודק את הקוד ומחזיר "אסימון" לכתובת הזאת. המשחק שומר אותו, וכך מאמתים כל כתובת פעם אחת בלבד.
 *  3. result        – מקבל תוצאות מבחן (רק עם אישור הורה), שומר שורה בגיליון ושולח מייל רק לכתובות מאומתות.
 *
 * הגנות:
 *  - מייל יוצא רק לכתובת שאומתה בקוד, כך שאי אפשר להשתמש במשחק כדי לשלוח מיילים לזרים.
 *  - נוסח קבוע; כל השדות מנוקים ומקוצרים; ערכים שנראים כמו נוסחה נשמרים כטקסט.
 *  - מגבלות יומיות: עד 3 קודים ועד 5 מיילי תוצאות לכל כתובת, ועד 90 מיילים בסך הכול (מתחת למכסת ג׳ימייל).
 */

const SHEET_ID = '1YfcMhe4X-mibMPJ6OJWOxgxZJleKxRSegqDxDfDFONQ'; // הגיליון 'עוגיית הכפל - תוצאות'
const SHEET_NAME = 'תוצאות';
const LIMITS = { total: 90, codesPerAddress: 3, resultsPerAddress: 5 };
const HEADERS = ['תאריך', 'שם', 'כיתה', 'בית ספר', 'עיר', 'מורה', 'לוחות במבחן', 'נכונות', 'מתוך', 'אחוז',
  'עוגיות', 'פירוט לפי לוחות', 'תרגילים לחזור עליהם', 'מייל הורה', 'מייל מורה', 'נשלח אל'];

/** להריץ פעם אחת מתוך העורך: יוצר את הלשונית, מפתח סודי, ומבקש הרשאות. */
function setup() {
  secret_();
  const sh = getSheet_();
  sh.setRightToLeft(true);
  Logger.log('מוכן. מכסת מיילים שנותרה היום: ' + MailApp.getRemainingDailyQuota());
}

function doGet() { return json_({ ok: true, app: 'kefel', v: 2 }); }

function doPost(e) {
  let lock;
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d || d.app !== 'kefel') return json_({ ok: false, err: 'bad request' });
    lock = LockService.getScriptLock();
    lock.waitLock(10000);
    if (d.action === 'verify_start') return json_(verifyStart_(d));
    if (d.action === 'verify_check') return json_(verifyCheck_(d));
    if (d.action === 'result') return json_(result_(d));
    return json_({ ok: false, err: 'bad action' });
  } catch (err) {
    return json_({ ok: false, err: 'server', detail: String(err).slice(0, 200) });
  } finally {
    if (lock) try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- אימות מייל ---------- */
function verifyStart_(d) {
  const email = email_(d.email);
  if (!email) return { ok: false, err: 'bad email' };
  if (!count_('code', email, LIMITS.codesPerAddress)) return { ok: false, err: 'limit' };
  if (MailApp.getRemainingDailyQuota() < 1) return { ok: false, err: 'quota' };
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('v:' + email, code + '|0', 15 * 60);
  MailApp.sendEmail({
    to: email,
    subject: 'קוד האימות שלך – עוגיית הכפל',
    body: 'שלום,\n\nקוד האימות שלך במשחק עוגיית הכפל הוא: ' + code + '\n\nהקוד תקף ל-15 דקות. אם לא ביקשת קוד, אפשר פשוט להתעלם מהמייל הזה.\n\n--\nעוגיית הכפל · ugiyathakefel.com',
    name: 'עוגיית הכפל'
  });
  return { ok: true };
}

function verifyCheck_(d) {
  const email = email_(d.email), code = String(d.code || '').replace(/\D/g, '');
  if (!email || code.length !== 6) return { ok: false, err: 'bad code' };
  const cache = CacheService.getScriptCache(), key = 'v:' + email, saved = cache.get(key);
  if (!saved) return { ok: false, err: 'expired' };
  const parts = saved.split('|'), tries = +parts[1] || 0;
  if (tries >= 5) return { ok: false, err: 'tries' };
  if (parts[0] !== code) { cache.put(key, parts[0] + '|' + (tries + 1), 15 * 60); return { ok: false, err: 'wrong' }; }
  cache.remove(key);
  return { ok: true, token: token_(email) };
}

/* ---------- תוצאות מבחן ---------- */
function result_(d) {
  if (d.consent !== true) return { ok: false, err: 'no consent' };
  const r = {
    name: line_(d.name, 24), g: d.g === 'm' ? 'm' : 'f',
    cls: line_(d.cls, 30), school: line_(d.school, 50), city: line_(d.city, 30), teacher: line_(d.teacher, 40),
    tables: line_(d.tables, 40), ok: clamp_(d.ok, 0, 30), n: clamp_(d.n, 1, 30), cookies: clamp_(d.cookies, 0, 100),
    breakdown: block_(d.breakdown, 400), mistakes: block_(d.mistakes, 900)
  };
  if (!r.name) return { ok: false, err: 'missing name' };
  const pe = email_(d.pe), te = email_(d.te);
  const peOk = pe && d.pet === token_(pe), teOk = te && d.tet === token_(te);
  if (pe && !peOk) return { ok: false, err: 'bad token' };
  const pct = Math.round(r.ok / r.n * 100);
  const to = [peOk && pe, teOk && te].filter(Boolean).filter((v, i, a) => a.indexOf(v) === i)
    .filter(a => count_('res', a, LIMITS.resultsPerAddress));
  let sentTo = '';
  if (to.length && MailApp.getRemainingDailyQuota() >= to.length) {
    MailApp.sendEmail({
      to: to.join(','),
      subject: 'עוגיית הכפל: תוצאות מבחן של ' + r.name + (r.cls ? ' · כיתה ' + r.cls : ''),
      body: mailBody_(r, pct),
      name: 'עוגיית הכפל'
    });
    sentTo = to.join(', ');
  }
  getSheet_().appendRow([new Date(), r.name, r.cls, r.school, r.city, r.teacher, r.tables, r.ok, r.n, pct / 100,
    r.cookies, r.breakdown, r.mistakes, peOk ? pe : '', teOk ? te : '', sentTo].map(safe_));
  return { ok: true, sent: !!sentTo };
}

function mailBody_(r, pct) {
  const L = ['שלום,', '', r.name + ' ' + (r.g === 'm' ? 'סיים' : 'סיימה') + ' את המבחן "עוגיות בצרורות" במשחק עוגיית הכפל.'];
  const place = [r.cls && 'כיתה ' + r.cls, r.school, r.city].filter(String).join(' · ');
  if (place) L.push(place + (r.teacher ? ' · המורה: ' + r.teacher : ''));
  L.push('לוחות במבחן: ' + r.tables, 'תשובות נכונות: ' + r.ok + ' מתוך ' + r.n + ' (' + pct + '%)', 'עוגיות שנאספו: ' + r.cookies);
  if (r.breakdown) L.push('', 'פירוט לפי לוחות:', r.breakdown);
  if (r.mistakes) L.push('', 'תרגילים לחזור עליהם:', r.mistakes);
  L.push('', '--', 'המייל נשלח ממשחק עוגיית הכפל (ugiyathakefel.com) אחרי שההורה אישר את השליחה.',
    'להפסקת המיילים או למחיקת המידע: ugiyat.hakefel@gmail.com');
  return L.join('\n');
}

/* ---------- עזר ---------- */
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('secret');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('secret', s); }
  return s;
}
function token_(email) {
  const sig = Utilities.computeHmacSha256Signature(email.toLowerCase(), secret_());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '');
}
/** מונה יומי לפי סוג וכתובת; מחזיר false כשעברו את המגבלה. */
function count_(kind, addr, perAddress) {
  const p = PropertiesService.getScriptProperties();
  const day = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyyMMdd');
  if (p.getProperty('day') !== day) {
    p.getKeys().filter(k => k.indexOf('c:') === 0).forEach(k => p.deleteProperty(k));
    p.setProperty('day', day);
  }
  const tk = 'c:total', ak = 'c:' + kind + ':' + addr.toLowerCase();
  const total = +(p.getProperty(tk) || 0), mine = +(p.getProperty(ak) || 0);
  if (total >= LIMITS.total || mine >= perAddress) return false;
  p.setProperty(tk, String(total + 1));
  p.setProperty(ak, String(mine + 1));
  return true;
}
function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#ffd1df');
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('J:J').setNumberFormat('0%');
  }
  return sh;
}
function line_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, n); }
function block_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0009\u000b-\u001f<>]/g, ' ').trim().slice(0, n); }
function clamp_(v, lo, hi) { const x = Math.round(Number(v) || 0); return Math.max(lo, Math.min(hi, x)); }
function email_(v) { const s = line_(v, 80).toLowerCase(); return /^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']{2,}$/.test(s) ? s : ''; }
function safe_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
