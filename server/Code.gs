/**
 * עוגיית הכפל – שרת קטן ב-Google Apps Script (גרסה 2)
 * חשבון: ugiyat.hakefel@gmail.com · © 2026 גל קליין · Kleinzmer
 *
 * מה הוא עושה:
 *  1. verify_start  – שולח קוד אימות בן 6 ספרות למייל של הורה או מורה.
 *  2. verify_check  – בודק את הקוד ומחזיר "אסימון" לכתובת הזאת. המשחק שומר אותו, וכך מאמתים כל כתובת פעם אחת בלבד.
 *  3. result        – מקבל תוצאות מבחן (רק עם אישור הורה), שומר שורה בגיליון ושולח מייל רק לכתובות מאומתות.
 *  4. heroes log    – (גרסה 3) מעקב אנונימי אחרי שימוש בגיבורי הכפל: מזהה מכשיר אקראי, בלי שמות ובלי מיילים.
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

function doGet() { return json_({ ok: true, app: 'kefel', v: 3 }); }

function doPost(e) {
  let lock;
  try {
    const d = JSON.parse(e.postData.contents);
    if (d && d.app === 'heroes' && d.action === 'log') return json_(heroesLog_(d));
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

/* ---------- גיבורי הכפל: מעקב שימוש אנונימי ---------- */
const HEROES_HEADERS = ['תאריך', 'מכשיר (מזהה אקראי)', 'אירוע', 'תחנה', 'שאלות', 'הצלחות', 'אחוז הצלחה', 'כוכבים', 'רמזים',
  'נושאים לחזרה', 'דקות אימון', 'משימות באימון', 'הרגשה', 'משתמש חוזר'];
const HEROES_EV = { start: 'התחלת אימון', mission: 'משימה', session: 'סיום אימון', feel: 'הרגשה' };
const HEROES_ST = { '1': 'תחנה 1: מספרים', '2': 'תחנה 2: חשבון', '3': 'תחנה 3: זוויות', '4': 'תחנה 4: פירוק', 'mix': 'מבחן גיבורים' };
const HEROES_FEEL = ['הכול ברור וקל', 'רוב השאלות, צריך עוד קצת', 'אשמח לעזרה נוספת'];

/** להריץ פעם אחת מתוך העורך: יוצר את הגיליון "גיבורי הכפל - מעקב משתמשים" בחשבון של המשחק. */
function setupHeroes() {
  const p = PropertiesService.getScriptProperties();
  let id = p.getProperty('heroesSheet');
  if (!id) {
    const ss = SpreadsheetApp.create('גיבורי הכפל - מעקב משתמשים');
    id = ss.getId();
    p.setProperty('heroesSheet', id);
  }
  const ss = SpreadsheetApp.openById(id);
  ss.setSpreadsheetLocale('iw_IL');
  ss.setSpreadsheetTimeZone('Asia/Jerusalem');
  const ev = heroesSheet_();
  let sum = ss.getSheetByName('סיכום');
  if (!sum) sum = ss.insertSheet('סיכום', 0);
  sum.clear();
  sum.setRightToLeft(true);
  const E = "'אירועים'!";
  const rows = [
    ['גיבורי הכפל: סיכום שימוש (מתעדכן לבד)', ''],
    ['מכשירים שונים ששיחקו', '=COUNTUNIQUE(' + E + 'B2:B)'],
    ['מכשירים שונים ב־7 הימים האחרונים', '=IFERROR(COUNTUNIQUE(FILTER(' + E + 'B2:B,' + E + 'A2:A>=TODAY()-6)),0)'],
    ['אימונים שהתחילו', '=COUNTIF(' + E + 'C2:C,"התחלת אימון")'],
    ['אימונים היום', '=COUNTIFS(' + E + 'C2:C,"התחלת אימון",' + E + 'A2:A,">="&TODAY())'],
    ['משימות שהושלמו', '=COUNTIF(' + E + 'C2:C,"משימה")'],
    ['אחוז הצלחה ממוצע במשימות', '=IFERROR(AVERAGEIF(' + E + 'C2:C,"משימה",' + E + 'G2:G),"")'],
    ['', ''],
    ['תחנה', 'משימות', 'אחוז הצלחה ממוצע'],
  ];
  Object.keys(HEROES_ST).forEach(k => {
    const n = HEROES_ST[k];
    rows.push([n, '=COUNTIFS(' + E + 'C2:C,"משימה",' + E + 'D2:D,"' + n + '")',
      '=IFERROR(AVERAGEIFS(' + E + 'G2:G,' + E + 'C2:C,"משימה",' + E + 'D2:D,"' + n + '"),"")']);
  });
  rows.push(['', ''], ['הרגשה בסוף אימון', 'פעמים']);
  HEROES_FEEL.forEach(f => rows.push([f, '=COUNTIFS(' + E + 'C2:C,"הרגשה",' + E + 'M2:M,"' + f + '")']));
  rows.forEach((r, i) => sum.getRange(i + 1, 1, 1, r.length).setValues([r]));
  sum.getRange('A1').setFontWeight('bold').setFontSize(14);
  sum.getRange('A9:C9').setFontWeight('bold').setBackground('#ffcf3f');
  sum.getRange('A' + (rows.length - HEROES_FEEL.length) + ':B' + (rows.length - HEROES_FEEL.length)).setFontWeight('bold').setBackground('#ffcf3f');
  sum.getRange('B7').setNumberFormat('0%');
  sum.getRange('C10:C14').setNumberFormat('0%');
  sum.setColumnWidth(1, 280); sum.setColumnWidth(2, 120); sum.setColumnWidth(3, 160);
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (def && ss.getSheets().length > 2) ss.deleteSheet(def);
  Logger.log('הגיליון מוכן: ' + ss.getUrl());
  return ss.getUrl();
}
function heroesSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('heroesSheet');
  if (!id) throw new Error('setupHeroes not run');
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName('אירועים');
  if (!sh) sh = ss.insertSheet('אירועים');
  if (sh.getLastRow() === 0) {
    sh.setRightToLeft(true);
    sh.appendRow(HEROES_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEROES_HEADERS.length).setFontWeight('bold').setBackground('#cfe0ff');
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('G:G').setNumberFormat('0%');
  }
  return sh;
}
function heroesLog_(d) {
  const ev = HEROES_EV[d.ev];
  const did = String(d.did || '').replace(/[^a-z0-9]/gi, '').slice(0, 12);
  if (!ev || !did) return { ok: false, err: 'bad event' };
  const c = CacheService.getScriptCache(), k = 'h:' + did, n = +(c.get(k) || 0);
  if (n >= 150) return { ok: false, err: 'limit' };
  c.put(k, String(n + 1), 6 * 60 * 60);
  const nq = clamp_(d.n, 0, 30), ok = clamp_(d.ok, 0, 30);
  const row = [new Date(), did, ev,
    d.ev === 'mission' ? (HEROES_ST[String(d.st)] || '') : '',
    d.ev === 'mission' ? nq : '', d.ev === 'mission' ? ok : '', d.ev === 'mission' && nq ? ok / nq : '',
    (d.ev === 'mission' || d.ev === 'session') ? clamp_(d.stars, 0, 500) : '',
    d.ev === 'mission' ? clamp_(d.hints, 0, 100) : '',
    d.ev === 'mission' ? line_(d.weak, 200) : '',
    (d.ev === 'start' || d.ev === 'session') ? clamp_(d.min, 0, 60) : '',
    d.ev === 'session' ? clamp_(d.missions, 0, 50) : '',
    d.ev === 'feel' ? (HEROES_FEEL[clamp_(d.f, 0, 2)] || '') : '',
    d.ev === 'start' ? (d.ret ? 'כן' : 'לא') : ''];
  heroesSheet_().appendRow(row.map(safe_));
  return { ok: true };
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
