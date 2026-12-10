/**
 * מערכת מיילים PRIME — שרת שליחה (Google Apps Script)
 * פרויקט תחת primerct2026@gmail.com
 *
 * התקנה: להריץ פעם אחת את הפונקציה setup()
 * היא יוצרת את תיקיית הקבצים, מתקינה את טריגר התזמון, ומדפיסה את הקישור לתיקייה.
 */

const CODE_VERSION = 'v33-t3-no-protein';
/* מפתח כתיבה לקובץ הנחקרים. ריק כאן בכוונה: הערך האמיתי מוזרק רק לעותק שרץ ב-Apps Script
   (scripts/prime-roster-sync.py), ולא נשמר במאגר הקוד. ריק = אי אפשר לכתוב. */
var ROSTER_PUT_KEY = '';
const SECRET = 'lgGnSJZnAsfIs4W822y0k7F6';
const SENDER_NAME = 'מחקר PRIME';
const FOLDER_NAME = 'PRIME Mailer Files';

const ALLOWED_EMAILS = ['amirsportdiet@gmail.com', 'primerct2026@gmail.com', 'shiranendi@gmail.com'];   // שירן נוספה 28.11.2026
const FIREBASE_API_KEY = 'AIzaSyCZR4jxDQ8hcmfslbgx06dlRQNIoTf3Wss';

// ===================== התקנה =====================
function setup() {
  const folder = filesFolder_();
  installTrigger_();
  const url = 'https://drive.google.com/drive/folders/' + folder.getId();
  Logger.log('✅ הכל מוכן!');
  Logger.log('תיקיית הקבצים: ' + url);
  Logger.log('יש להעלות לתיקייה את 7 קובצי ה-PDF.');
  Logger.log('קבצים שכבר בתיקייה: ' + (listFiles_().join(', ') || '(ריקה)'));
  Logger.log('יומן שליחות: https://docs.google.com/spreadsheets/d/' + logSheet_().getParent().getId());
  return url;
}

/** בדיקה: מציג אילו קבצים נמצאים בתיקייה */
function listFiles_() {
  const it = filesFolder_().getFiles();
  const out = [];
  while (it.hasNext()) out.push(it.next().getName());
  return out;
}
function whatFilesDoIHave() { Logger.log(listFiles_().join('\n') || '(התיקייה ריקה)'); }

/** מאתר את תיקיית הקבצים, ויוצר אותה אם אינה קיימת */
function filesFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FILES_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* נמחקה — ניצור מחדש */ }
  }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FILES_FOLDER_ID', folder.getId());
  return folder;
}

// ===================== אבטחה =====================
/**
 * מאמת את אסימון הזהות מול Google ומחזיר את המייל, או null.
 * זו שכבת האבטחה האמיתית — המפתח הסודי גלוי בקוד העמוד ולכן אינו מספיק לבדו.
 */
function verifiedEmail_(idToken) {
  if (!idToken) return { err: 'האסימון לא הגיע לשרת' };
  var res;
  try {
    res = UrlFetchApp.fetch(
      'https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + FIREBASE_API_KEY,
      { method: 'post', contentType: 'application/json',
        payload: JSON.stringify({ idToken: idToken }), muteHttpExceptions: true });
  } catch (e) {
    return { err: 'הקריאה לגוגל נכשלה (ייתכן שחסרה הרשאה): ' + e };
  }
  const code = res.getResponseCode();
  const txt = res.getContentText();
  if (code !== 200) {
    return { err: 'גוגל החזירה ' + code + ' — ' + txt.slice(0, 180) + ' | אורך אסימון: ' + idToken.length };
  }
  const users = (JSON.parse(txt) || {}).users || [];
  if (!users.length || !users[0].email) return { err: 'לא נמצא מייל בתשובה של גוגל' };
  return { email: String(users[0].email).toLowerCase() };
}

// ===================== נקודת הכניסה מהעמוד =====================
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.secret !== SECRET) return json({ ok: false, error: 'unauthorized' });

    /* דופק חיצוני: מריץ את בדיקת המתוזמנים עכשיו, ומתקין מחדש את הטריגר אם נעלם.
       כך התזמון עובד גם כשהטריגר של גוגל מת בשקט (הסיבה שהמיילים "לא יצאו בפועל").
       מוגן בסוד בלבד — שולח רק מה שכבר תוזמן ואושר, לא מקבל תוכן חדש. */
    /* v24 (11.10.2026, אמיר: "כשאתה לוקח את הקובץ המעודכן ביותר, זה יעדכן בכל המקומות").
       העדכון השבועי מהמחשב שומר כאן קובץ מצומצם (שם, טלפון, מייל, קבוצה, מין, יציאה מהמחקר -
       בלי מדידות), והעמודים מושכים אותו אחרי התחברות. כתיבה - רק עם מפתח נפרד. */
    if (data.mode === 'rosterPut') {
      if (!ROSTER_PUT_KEY || data.key !== ROSTER_PUT_KEY) return json({ ok: false, error: 'unauthorized' });
      return json(rosterPut_(String(data.csv || ''), String(data.name || '')));
    }
    if (data.mode === 'tick') {
      var fixed = false;
      try {
        var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'checkScheduled'; });
        if (!has) { installTrigger_(); fixed = true; }
      } catch (e) { /* ריצה בהקשר בלי הרשאת טריגרים — הדופק עצמו עדיין שולח */ }
      var r = checkScheduled();
      return json({ ok: true, version: CODE_VERSION, triggerReinstalled: fixed,
        pending: r.pending, sent: r.sent, errors: r.errors });
    }

    // בדיקת גרסה + אבחון יומן (ללא פרטי נחקרים)
    if (data.mode === 'ping') {
      // מצב הטריגרים ותור ההמתנה — כדי שאפשר יהיה לראות מבחוץ שהתזמון חי
      var trig = [];
      try {
        trig = ScriptApp.getProjectTriggers().map(function (t) {
          return t.getHandlerFunction() + ' (' + t.getEventType() + ')';
        });
      } catch (e) { trig = ['unreadable: ' + e]; }
      var qStat = { pending: 0, overdue: 0 };
      try {
        var qRows = queueSheet_().getDataRange().getValues();
        var nowT = new Date();
        for (var qi = 1; qi < qRows.length; qi++) {
          if (String(qRows[qi][2]) !== 'pending') continue;
          qStat.pending++;
          if (new Date(normSendAt_(qRows[qi][1])) <= nowT) qStat.overdue++;
        }
      } catch (e) { qStat.error = String(e); }
      var cal = {};
      try {
        var c = primeCalendar_();
        if (c) {
          cal = { name: c.getName(),
                  events: c.getEvents(new Date(), new Date(Date.now() + 400 * 24 * 3600 * 1000)).length };
        } else {
          cal = { name: null, available: CalendarApp.getAllCalendars().map(function (x) { return x.getName(); }) };
        }
      } catch (e) { cal = { error: String(e) }; }
      // בדיקת הפונקציה עצמה — ספירות בלבד, ללא פרטי נחקרים
      var probe = {};
      try {
        var p = lookupCalendar_(data.probe || '');
        probe = { ok: p.ok, items: (p.items || []).length, total: p.total, name: p.calendarName, err: p.error };
      } catch (e2) { probe = { thrown: String(e2) }; }
      return json({ ok: true, version: CODE_VERSION, calendar: cal, probe: probe,
        triggers: trig, queue: qStat });
    }

    const v = verifiedEmail_(data.idToken);
    if (!v.email) return json({ ok: false, error: 'זיהוי נכשל — ' + v.err });
    if (ALLOWED_EMAILS.indexOf(v.email) < 0) {
      return json({ ok: false, error: 'החשבון ' + v.email + ' אינו מורשה' });
    }
    data.sentBy = v.email;

    // --- קובץ הנחקרים העדכני (רק למשתמשים מורשים) ---
    if (data.mode === 'rosterGet')  return json(rosterGet_());

    // --- חיפוש ביומן PRIME ---
    if (data.mode === 'calendar')   return json(lookupCalendar_(data.name));
    // --- מייל הנחקר/ת לפי שם פרטי + תאריכי הביקורים (מחולל הדוח; הייצוא מ-REDCap בלי מיילים מ-28.11) ---
    if (data.mode === 'visitEmail') return json(visitEmail_(data.fname, data.dates));

    // --- ניהול מיילים ממתינים ---
    if (data.mode === 'history')    return json({ ok: true, items: historyFor_(data.email) });
    if (data.mode === 'list')       return json({ ok: true, items: listPending_() });
    if (data.mode === 'sentlog')    return json({ ok: true, items: sentLog_(data.limit) });
    if (data.mode === 'cancel')     return json(cancelPending_(data.row));
    if (data.mode === 'reschedule') return json(reschedulePending_(data.row, data.sendAt));

    // --- קריאת מיילי פניות נחקרים מהתיבה ---
    if (data.mode === 'inbox')      return json(fetchAlertMails_(data.days, data.since));

    // --- שליחת דו״ח תוצאות אישי, עם PDF שנבנה בדפדפן ---
    // לפני בדיקת הכפילויות: לדו״ח אין שלב וקבוצה, והוא עשוי להישלח יותר מפעם אחת
    if (data.mode === 'report')     return json(sendReport_(data));

    // --- בדיקת כפילות: אותו נחקר + אותו שלב + אותו סוג שליחה ---
    if (!data.force) {
      const dup = findDuplicate_(data);
      if (dup) {
        return json({ ok: false, duplicate: true,
          when: dup.when, by: dup.by, mode: dup.mode });
      }
    }

    if (data.mode === 'now') {
      sendMail_(data);
      logSend_(data, 'נשלח');
      return json({ ok: true, sent: true });
    }
    if (data.mode === 'schedule') {
      queueScheduled_(data);
      logSend_(data, 'תוזמן');
      return json({ ok: true, scheduled: true, sendAt: data.sendAt });
    }
    return json({ ok: false, error: 'mode לא מוכר: ' + data.mode });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

// ===================== שליחה =====================
/* קובץ הנחקרים המצומצם נשמר כקובץ אחד ב-Drive של חשבון המחקר (לא בתיקיית הקבצים המצורפים,
   כדי שלא יופיע ברשימת הצרופות). המזהה שלו נשמר במאפייני הסקריפט. */
function rosterPut_(csv, name) {
  if (csv.length < 50 || csv.indexOf('record_id') < 0) return { ok: false, error: 'not a roster csv' };
  var props = PropertiesService.getScriptProperties();
  var file = null;
  try { var id = props.getProperty('ROSTER_FILE_ID'); if (id) { file = DriveApp.getFileById(id); if (file.isTrashed()) file = null; } } catch (e) { file = null; }
  if (file) file.setContent(csv);
  else { file = DriveApp.createFile('PRIME_roster_latest.csv', csv, 'text/csv'); props.setProperty('ROSTER_FILE_ID', file.getId()); }
  var at = new Date().toISOString();
  props.setProperty('ROSTER_META', JSON.stringify({ name: name, at: at, chars: csv.length }));
  return { ok: true, at: at, chars: csv.length };
}

function rosterGet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ROSTER_FILE_ID');
  if (!id) return { ok: false, error: 'עדיין לא נשמר קובץ נחקרים' };
  var meta = {}; try { meta = JSON.parse(props.getProperty('ROSTER_META') || '{}'); } catch (e) {}
  var csv = DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8');
  return { ok: true, csv: csv, name: meta.name || '', at: meta.at || '' };
}

/* אמיר 10.12.2026: המיילים לנחקרים יוצאים מהתיבה שלו באסותא (rubina@assuta.co.il) ולא מתיבת המחקר.
   כל מייל נמסר לתור בענן, ו-Outlook במחשב של אמיר שולח אותם אחד אחד, עם קובצי ה-PDF.
   מחשב כבוי = המייל מחכה ויוצא כשהמחשב נדלק. אין נפילה חזרה לשליחה מכאן - שגיאה נזרקת ונרשמת. */
const OUTLOOK_QUEUE_URL = 'https://us-central1-wellnessprojectar.cloudfunctions.net/waTest?action=primeOutlookQueue';
function sendMail_(data) {
  data.to.forEach(function (to) {
    var r = UrlFetchApp.fetch(OUTLOOK_QUEUE_URL, { method: 'post', contentType: 'application/json',
      headers: { 'x-mailer-secret': SECRET }, muteHttpExceptions: true,
      payload: JSON.stringify({ to: [to], subject: data.subject, body: data.body,
        attachments: data.attachments || [], source: 'mailer' }) });
    var res = {}; try { res = JSON.parse(r.getContentText()); } catch (e) {}
    if (r.getResponseCode() !== 200 || !res.ok) {
      throw new Error('התור של Outlook לא קיבל את המייל ל-' + to + ': ' + (res.error || r.getResponseCode()));
    }
  });
}

/** עוטף את הטקסט ב-HTML עם כיווניות RTL ויישור לימין */
function rtlHtml_(text) {
  var esc = String(text || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return '<div dir="rtl" style="direction:rtl;text-align:right;unicode-bidi:embed;' +
         'font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.75;' +
         'color:#1a1a1a;white-space:pre-wrap;">' + esc + '</div>';
}

/**
 * שולח דו״ח תוצאות אישי לנחקר/ת. ה-PDF נבנה בדפדפן ומגיע כאן כ-base64,
 * כדי שמה שנשלח יהיה בדיוק מה שהחוקר ראה על המסך.
 */
function sendReport_(data) {
  var to = (data.to || []).filter(function (x) { return x; });
  if (!to.length) return { ok: false, error: 'לא צוינה כתובת מייל' };
  if (!/^[^\s@]+@[^\s@]+\.[a-zA-Z]{2,}$/.test(to[0])) {
    return { ok: false, error: 'כתובת המייל אינה תקינה' };
  }
  if (!data.pdfBase64) return { ok: false, error: 'לא התקבל קובץ הדו״ח' };

  var bytes = Utilities.base64Decode(data.pdfBase64);
  var name  = data.pdfName || 'PRIME.pdf';
  if (bytes.length > 20 * 1024 * 1024) return { ok: false, error: 'קובץ הדו״ח גדול מדי' };
  /* אמיר 10.12.2026: גם דוח סוף המחקר יוצא מהתיבה שלו באסותא דרך התור של Outlook.
     ה-PDF נשמר בענן רק עד שהמחשב שלו שולח אותו, ונמחק מיד אחרי השליחה. */
  var r = UrlFetchApp.fetch(OUTLOOK_QUEUE_URL, { method: 'post', contentType: 'application/json',
    headers: { 'x-mailer-secret': SECRET }, muteHttpExceptions: true,
    payload: JSON.stringify({ to: [to[0]], subject: data.subject, body: data.body, attachments: [],
      pdfBase64: data.pdfBase64, pdfName: name, source: 'report' }) });
  var res = {}; try { res = JSON.parse(r.getContentText()); } catch (e) {}
  if (r.getResponseCode() !== 200 || !res.ok) {
    return { ok: false, error: 'התור של Outlook לא קיבל את הדו״ח: ' + (res.error || r.getResponseCode()) };
  }

  logSend_({ to: to, name: '(דו״ח תוצאות)', phase: 'דו״ח', group: '', site: '',
             sendAt: '', sentBy: data.sentBy, subject: data.subject }, 'דו״ח נשלח');
  return { ok: true, sent: true, to: to[0], kb: Math.round(bytes.length / 1024) };
}

// ===================== קריאת מיילי פניות =====================
/* מיילי ההתראה מגיעים תמיד מאותו שולח. הם נשלחים במקור לתיבה האישית,
   ומועברים לכאן בכלל אוטומטי, כי הסקריפט הזה רץ תחת primerct2026.
   ההרשאה לקריאה כבר קיימת (https://mail.google.com/) ולכן אין צורך באישור נוסף. */
const ALERT_SENDER = 'send.vpcontact.com';
// תווית שהמסנן ב-primerct2026 מדביק למיילים שהועברו מהתיבה האישית.
// החיפוש מקבל גם תווית וגם שולח, כדי שיעבוד עם המסנן ובלעדיו.
const ALERT_LABEL = 'prime-alerts';

/**
 * מחזיר את מיילי ההתראה מהתקופה האחרונה.
 * הפרסור עצמו נעשה בדפדפן, כדי שנוסח חדש יטופל בלי לפרוס מחדש.
 * since — חותמת ISO, מחזיר רק מה שחדש ממנה.
 */
function fetchAlertMails_(days, since) {
  var d = Math.max(1, Math.min(365, days || 30));
  var q = '(label:' + ALERT_LABEL + ' OR from:' + ALERT_SENDER + ') newer_than:' + d + 'd';
  var threads = GmailApp.search(q, 0, 200);
  var cut = since ? new Date(since).getTime() : 0;
  var items = [];
  for (var i = 0; i < threads.length; i++) {
    var msgs = threads[i].getMessages();
    for (var j = 0; j < msgs.length; j++) {
      var m = msgs[j];
      if (cut && m.getDate().getTime() <= cut) continue;
      items.push({
        id: m.getId(),
        at: m.getDate().toISOString(),
        subject: m.getSubject(),
        body: m.getPlainBody().slice(0, 3000)
      });
    }
  }
  items.sort(function (a, b) { return a.at < b.at ? 1 : -1; });
  return { ok: true, query: q, threads: threads.length, count: items.length, items: items };
}

/** בדיקה ידנית: כמה מיילי התראה יש בתיבה */
function alertsSelfTest() {
  var r = fetchAlertMails_(120, null);
  Logger.log('שאילתה: ' + r.query);
  Logger.log('נמצאו ' + r.count + ' מיילים ב-' + r.threads + ' שרשורים');
  return r.count;
}

/** מאתר בתיקייה את הקבצים לפי שמם */
function attachmentsFor_(names) {
  if (!names || !names.length) return [];
  const folder = filesFolder_();
  const out = [];
  for (var i = 0; i < names.length; i++) {
    const it = folder.getFilesByName(names[i]);
    if (it.hasNext()) out.push(it.next().getBlob());
    else throw new Error('לא נמצא קובץ בתיקייה: ' + names[i]);
  }
  return out;
}

// ===================== יומן שליחות + כפילויות =====================
const LOG_HEADERS = ['מתי', 'אל', 'שם', 'שלב', 'קבוצה', 'מוקד', 'סוג', 'מועד מתוזמן', 'נשלח ע״י', 'נושא'];

function logSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LOG_SHEET_ID');
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('PRIME Mailer — יומן שליחות');
    props.setProperty('LOG_SHEET_ID', ss.getId());
    ss.getSheets()[0].appendRow(LOG_HEADERS);
    ss.getSheets()[0].setFrozenRows(1);
  }
  return ss.getSheets()[0];
}

/** מפתח ייחודי לשליחה: נמען + שלב + סוג */
function sendKey_(d) {
  return String((d.to || []).join(',')).toLowerCase() + '|' + d.phase + '|' + d.mode;
}

/** מחזיר את הרשומה הקודמת אם כבר בוצעה שליחה זהה, אחרת null */
function findDuplicate_(d) {
  const sh = logSheet_();
  const rows = sh.getDataRange().getValues();
  const key = sendKey_(d);
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const rowKey = String(r[1]).toLowerCase() + '|' + r[3] + '|' + (r[6] === 'תוזמן' ? 'schedule' : 'now');
    if (rowKey === key) {
      return { when: Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'),
               by: r[8], mode: r[6] };
    }
  }
  return null;
}

function logSend_(d, kind) {
  logSheet_().appendRow([new Date(), (d.to || []).join(','), d.name || '', d.phase || '',
    d.group || '—', d.site || '', kind, d.sendAt || '', d.sentBy || '', d.subject || '']);
}

/** פתיחת היומן — הרץ ידנית כדי לקבל את הקישור */
function openLog() { Logger.log('https://docs.google.com/spreadsheets/d/' + logSheet_().getParent().getId()); }

/**
 * יומן שליחות לעמוד — אמיר: "שיהיה לוג פשוט שמראה שהמייל שתוזמן יצא".
 * ממזג את יומן השליחות (מיידי + מתוזמן) עם שורות התור שכבר טופלו
 * (sent / skipped / error), החדש ביותר ראשון.
 */
function sentLog_(limit) {
  var max = Math.max(5, Math.min(100, limit || 30));
  var out = [];
  var rows = logSheet_().getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    out.push({
      when: rows[i][0] instanceof Date
        ? Utilities.formatDate(rows[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(rows[i][0]),
      ts: rows[i][0] instanceof Date ? rows[i][0].getTime() : 0,
      to: String(rows[i][1] || ''), name: String(rows[i][2] || ''), phase: String(rows[i][3] || ''),
      kind: String(rows[i][6] || ''), sendAt: normSendAt_(rows[i][7]), by: String(rows[i][8] || '')
    });
  }
  // שורות תור שטופלו — מהן רואים גם דילוגים ותקלות של המתוזמנים
  var qRows = queueSheet_().getDataRange().getValues();
  for (var k = 1; k < qRows.length; k++) {
    var st = String(qRows[k][2] || '');
    if (st === 'pending') continue;
    var d = {};
    try { d = JSON.parse(qRows[k][3]) || {}; } catch (e) {}
    var kind = st.indexOf('sent') === 0 ? 'נשלח (מתוזמן)'
      : st.indexOf('skipped') === 0 ? 'דולג — יום המחקר עבר'
      : st.indexOf('error') === 0 ? 'שגיאה' : st;
    var tsM = st.match(/\d{4}-\d{2}-\d{2}T[\d:.]+Z/);
    var ts = tsM ? new Date(tsM[0]).getTime() : 0;
    out.push({
      when: ts ? Utilities.formatDate(new Date(ts), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : st,
      ts: ts, to: (d.to || []).join(','), name: d.name || '', phase: d.phase || '',
      kind: kind, sendAt: normSendAt_(qRows[k][1]), by: 'מערכת (תזמון)', queue: true
    });
  }
  // 'תוזמן' מהיומן הישן כפול מול שורת התור — היומן מציג את שתיהן, זה בסדר: אחת "נכנס לתור" ואחת "יצא"
  out.sort(function (a, b) { return b.ts - a.ts; });
  return out.slice(0, max);
}

/** היסטוריית השליחות של נחקר לפי כתובת מייל */
function historyFor_(email) {
  const e = String(email || '').toLowerCase().trim();
  if (!e) return [];
  const sh = logSheet_();
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][1]).toLowerCase().indexOf(e) < 0) continue;
    out.push({
      when: rows[i][0] instanceof Date
        ? Utilities.formatDate(rows[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')
        : String(rows[i][0]),
      name: rows[i][2], phase: rows[i][3], group: rows[i][4],
      site: rows[i][5], kind: rows[i][6], sendAt: normSendAt_(rows[i][7])
    });
  }
  return out.reverse();   // החדש ביותר ראשון
}

// ===================== יומן PRIME =====================
const CALENDAR_NAME = 'PRIME';

function primeCalendar_() {
  const byName = CalendarApp.getCalendarsByName(CALENDAR_NAME);
  if (byName.length) return byName[0];
  // גיבוי: יומן שהשם שלו מכיל PRIME
  const all = CalendarApp.getAllCalendars();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getName().toUpperCase().indexOf('PRIME') >= 0) return all[i];
  }
  return null;
}

/** מזהה שלב מתוך טקסט האירוע: T0 / T3 / T6 */
function phaseFromText_(t) {
  const s = String(t || '').toUpperCase();
  if (/T0/.test(s)) return 'start';
  if (/T3/.test(s)) return 'middle';
  if (/T6/.test(s)) return 'end';
  return '';
}

/* v28 (28.11.2026): חלק מהזימונים של Calendly נשמרים בתיאור כ-HTML ("Invitee: גליה וייס שינפלד<br>Invitee Email:
   <a href=...>"). בלי ניקוי, השם נקרא משובש והמייל לא נמצא בכלל - כך נכשלו גליה וייס וחנה הכרמי.
   כל קריאה של התיאור עוברת קודם דרך הניקוי הזה. */
function plainDesc_(desc) {
  return String(desc || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div)>/gi, '\n')
    .replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');
}

/** שם הנחקר: מתוך "Invitee:" בתיאור, או מהכותרת שלפני ":" */
function nameFromEvent_(title, desc) {
  const m = plainDesc_(desc).match(/Invitee\s*:\s*([^\r\n]+)/i);
  const inv = m ? m[1].trim() : '';
  /* v30 (6.12.2026, אמיר): בקלנדלי נרשם לפעמים "קוד 31" במקום שם, וההודעות יצאו "היי קוד".
     שם שיש בו ספרה או שהוא "קוד ..." אינו שם: לוקחים את השם מהכותרת. */
  const looksLikeCode = (x) => /\d/.test(x) || /^קוד(\s|$)/.test(x);
  if (inv && !looksLikeCode(inv)) return inv;
  const t = String(title || '');
  const i = t.indexOf(':');
  const fromTitle = (i > 0 ? t.slice(0, i) : t).replace(/[-–|]?\s*מחקר\s*PRIME\s*$/i, '').trim();
  if (fromTitle && !looksLikeCode(fromTitle)) return fromTitle;
  return inv || fromTitle;
}

/** מייל הנחקר: מתוך "Invitee Email:" בתיאור */
function emailFromEvent_(desc) {
  const m = plainDesc_(desc).match(/Invitee\s*Email\s*:\s*([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})/i);
  return m ? m[1] : '';
}

/** קבוצת המחקר של הנחקר/ת.
    ביומן יש סוג פגישה אחד, "מחקר PRIME", ובטופס ההזמנה שלו יש שאלת חובה
    בשם "קבוצת מחקר" שהצוות עונה עליה בזמן קביעת הפגישה. קלנדלי כותב את
    התשובה בתיאור האירוע, ומכאן היא נקראת. "טרם שובץ" (T0) מחזיר ריק בכוונה. */
function groupFromEvent_(desc) {
  const m = plainDesc_(desc).match(/קבוצת\s*מחקר\s*[:\uFF1A]\s*([^\r\n]+)/);
  const ans = m ? m[1].trim() : '';
  if (ans.indexOf('התערבות') >= 0) return 'intervention';
  if (ans.indexOf('ביקורת') >= 0)  return 'control';
  return '';
}

/** מזהה מוקד מתוך טקסט: אסותא / איכילוב */
function siteFromText_(t) {
  const s = String(t || '');
  if (s.indexOf('איכילוב') >= 0 || /ichilov|sourasky|tasmc/i.test(s)) return 'ichilov';
  if (s.indexOf('אסותא') >= 0 || /assuta/i.test(s)) return 'assuta';
  return '';
}

/** מחפש ביומן PRIME את האירוע הקרוב שמתאים לשם */
function lookupCalendar_(name) {
  const cal = primeCalendar_();
  if (!cal) {
    const names = CalendarApp.getAllCalendars().map(function (c) { return c.getName(); });
    return { ok: false, error: 'לא נמצא יומן בשם ' + CALENDAR_NAME + '. יומנים זמינים: ' + names.join(' · ') };
  }
  const now = new Date();
  const end = new Date(now.getTime() + 400 * 24 * 3600 * 1000);
  const q = String(name || '').trim();
  const words = q.split(/\s+/).filter(function (w) { return w.length >= 2; });
  const evs = cal.getEvents(now, end);
  const out = [];
  const all = [];   // כל האירועים — לגיבוי אם אין התאמה
  for (var i = 0; i < evs.length; i++) {
    const ev = evs[i];
    const title = ev.getTitle() || '';
    const desc = ev.getDescription() || '';
    const loc = ev.getLocation() || '';
    const person = nameFromEvent_(title, desc);
    const hay = (person + ' ' + title + ' ' + desc);
    // התאמה אם אחת ממילות החיפוש מופיעה
    const hit = !q || words.some(function (w) { return hay.indexOf(w) >= 0; });
    if (all.length < 15) all.push({ title: title, name: person, loc: loc });
    if (!hit) continue;
    if (out.length >= 60) continue;
    var email = emailFromEvent_(desc);
    if (!email) {
      try {
        email = ev.getGuestList().map(function (g) { return g.getEmail(); })
          .filter(function (g) { return ALLOWED_EMAILS.indexOf(String(g).toLowerCase()) < 0; })[0] || '';
      } catch (e) {}
    }
    out.push({
      title: title,
      name: person,
      start: Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm"),
      location: loc,
      email: email,
      phase: phaseFromText_(loc + ' ' + title + ' ' + desc),
      site: siteFromText_(loc + ' ' + title + ' ' + desc),
      group: groupFromEvent_(desc)
    });
  }
  return {
    ok: true, items: out,
    calendarName: cal.getName(),
    total: evs.length,
    sample: out.length ? [] : all.slice(0, 8)   // אם אין התאמה — מציגים מה כן קיים
  };
}

/* 28.11.2026: הייצוא מ-REDCap כולל מעכשיו רק שם פרטי, קוד נחקר וקוד סקרינר. מחולל הדוח
   מוצא את המייל בזימון של הביקור ביומן PRIME: אירוע באחד מתאריכי הביקורים של הנחקר/ת,
   שהשם בזימון ("Invitee") מתחיל באותו שם פרטי. מחזיר את כל ההתאמות; הדף משתמש בכתובת
   רק אם יש כתובת אחת בדיוק, ומציג למי היא שייכת לפני השליחה. */
function visitEmail_(fname, dates) {
  const cal = primeCalendar_();
  if (!cal) return { ok: false, error: 'לא נמצא יומן בשם ' + CALENDAR_NAME };
  const norm = function (s) { return String(s || '').replace(/[֑-ׇ'"`׳״\-]/g, '').replace(/\s+/g, ' ').trim(); };
  const first = norm(fname).split(' ')[0];
  if (!first || first.length < 2) return { ok: false, error: 'חסר שם פרטי' };
  /* בזימונים השם מופיע לפעמים "משפחה פרטי" (מרגולין מאיה), ובכתיב מלא או חסר (אשרת / אושרת),
     ולכן מספיק שאחת המילים בשם תתאים, בהשוואה בלי ו' ו-י'. התאריך הוא שמצמצם את ההתאמה. */
  const loose = function (w) { return w.replace(/[וי]/g, ''); };
  const nameHits = function (person) {
    return norm(person).split(' ').some(function (w) { return w === first || (w.length > 2 && loose(w) === loose(first)); });
  };
  const tz = Session.getScriptTimeZone();
  const days = (Array.isArray(dates) ? dates : [dates])
    .map(function (d) { return String(d || '').slice(0, 10); })
    .filter(function (d, i, a) { return /^\d{4}-\d{2}-\d{2}$/.test(d) && a.indexOf(d) === i; })
    .slice(0, 6);
  if (!days.length) return { ok: false, error: 'חסר תאריך ביקור' };
  const items = [];
  days.forEach(function (d) {
    const from = Utilities.parseDate(d + ' 00:00', tz, 'yyyy-MM-dd HH:mm');
    const to = new Date(from.getTime() + 24 * 3600 * 1000);
    cal.getEvents(from, to).forEach(function (ev) {
      const desc = ev.getDescription() || '';
      const person = nameFromEvent_(ev.getTitle(), desc);
      if (!nameHits(person)) return;
      var email = emailFromEvent_(desc);
      if (!email) {
        try {
          email = ev.getGuestList().map(function (g) { return g.getEmail(); })
            .filter(function (g) { return ALLOWED_EMAILS.indexOf(String(g).toLowerCase()) < 0; })[0] || '';
        } catch (e) {}
      }
      if (!email) return;
      items.push({ name: person, email: email.toLowerCase(),
        start: Utilities.formatDate(ev.getStartTime(), tz, "yyyy-MM-dd'T'HH:mm") });
    });
  });
  return { ok: true, items: items };
}

/** הרץ ידנית — מציג את מבנה 10 האירועים הקרובים ביומן PRIME */
function scanCalendar() {
  const cal = primeCalendar_();
  if (!cal) {
    Logger.log('❌ לא נמצא יומן בשם PRIME. היומנים הזמינים:');
    CalendarApp.getAllCalendars().forEach(function (c) { Logger.log('   • ' + c.getName()); });
    return;
  }
  Logger.log('📅 יומן: ' + cal.getName());
  const now = new Date();
  const evs = cal.getEvents(now, new Date(now.getTime() + 400 * 24 * 3600 * 1000));
  Logger.log('נמצאו ' + evs.length + ' אירועים עתידיים. 10 הראשונים:');
  for (var i = 0; i < Math.min(10, evs.length); i++) {
    const ev = evs[i];
    var guests = [];
    try { guests = ev.getGuestList().map(function (g) { return g.getEmail(); }); } catch (e) {}
    Logger.log('──────────────');
    Logger.log('כותרת : ' + ev.getTitle());
    Logger.log('מתי   : ' + Utilities.formatDate(ev.getStartTime(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'));
    Logger.log('מיקום : ' + (ev.getLocation() || '(ריק)'));
    Logger.log('אורחים: ' + (guests.join(', ') || '(אין)'));
    Logger.log('תיאור : ' + (ev.getDescription() || '(ריק)').slice(0, 120));
  }
}

// ===================== תזמון =====================
function queueScheduled_(data) {
  queueSheet_().appendRow([new Date(), data.sendAt, 'pending', JSON.stringify(data)]);
}

/** מנרמל את מועד השליחה למחרוזת YYYY-MM-DDTHH:mm */
function normSendAt_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm");
  }
  return String(v || '');
}

/** רשימת המיילים הממתינים לשליחה */
function listPending_() {
  const sh = queueSheet_();
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][2]) !== 'pending') continue;
    var d = {};
    try { d = JSON.parse(rows[i][3]) || {}; } catch (e) {}
    out.push({
      row: i + 1,
      sendAt: normSendAt_(rows[i][1]),
      to: (d.to || []).join(','),
      name: d.name || '',
      phase: d.phase || '',
      group: d.group || '',
      site: d.site || '',
      gender: d.gender || 'f',
      researchAt: d.researchAt || '',
      subject: d.subject || ''
    });
  }
  out.sort(function (a, b) { return a.sendAt < b.sendAt ? -1 : 1; });
  return out;
}

/** ביטול מייל ממתין */
function cancelPending_(row) {
  const sh = queueSheet_();
  if (!row || row < 2 || row > sh.getLastRow()) return { ok: false, error: 'שורה לא תקינה' };
  if (String(sh.getRange(row, 3).getValue()) !== 'pending') return { ok: false, error: 'המייל כבר נשלח או בוטל' };
  sh.getRange(row, 3).setValue('בוטל ' + new Date().toISOString());
  return { ok: true, cancelled: true };
}

// ===================== מענה אוטומטי לפניות (25.10.2026) =====================
/* אמיר: "כל מייל שמקבלים מהאוטומציה, שישלחו לו מייל בהתאם אוטומטית... החל מהיום".
   כל רבע שעה: מייל התראה חדש מהשאלון השבועי (לא מילא / לא לקח תרופה / מבקש שיחה)
   -> שואלים את הענן מה לעשות (שבת וחג = מחכים; יצא מהמחקר / כבר טופל = מדלגים; הענן גם
   מעדכן את שירן ואת אמיר) -> שולחים לנחקר מייל לפי המין שלו ב-REDCap -> מדווחים לענן,
   והפנייה מופיעה בעמוד הפניות כמטופלת. בלי מין או בלי מייל ב-REDCap לא שולחים (לא מנחשים),
   ואמיר מקבל התראה. כל התראה מטופלת פעם אחת בלבד (ALERT_AUTO_DONE). */
const ALERT_AUTO_URL = 'https://us-central1-wellnessprojectar.cloudfunctions.net/waTest?action=primeAlertAuto';
const ALERT_AUTO_START = new Date('2026-10-25T00:00:00+03:00');

function alertAutoPost_(payload) {
  try {
    var r = UrlFetchApp.fetch(ALERT_AUTO_URL, { method: 'post', contentType: 'application/json',
      headers: { 'x-mailer-secret': SECRET }, payload: JSON.stringify(payload), muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    return JSON.parse(r.getContentText());
  } catch (e) { return null; }
}

/** הנחקרים מקובץ REDCap ששמור אצלנו: טלפון, שם פרטי, מין, מייל, יצא מהמחקר */
function alertRoster_() {
  var g = rosterGet_();
  if (!g.ok) return [];
  var rows = Utilities.parseCsv(g.csv);
  var H = {}; rows[0].forEach(function (h, i) { H[String(h).trim()] = i; });
  var by = {};
  for (var i = 1; i < rows.length; i++) {
    var id = String(rows[i][H.record_id] || '').trim(); if (!id) continue;
    (by[id] = by[id] || []).push(rows[i]);
  }
  var pick = function (rs, col) {
    if (H[col] == null) return '';
    for (var k = 0; k < rs.length; k++) { var v = String(rs[k][H[col]] || '').trim(); if (v) return v; }
    return '';
  };
  var out = [];
  for (var key in by) {
    var rs = by[key];
    if (!pick(rs, 'arm_allocation')) continue;
    var sx = pick(rs, 'cand_sex');
    out.push({ phone: String(pick(rs, 'screen_phone')).replace(/\D/g, '').replace(/^972/, '').replace(/^0+/, ''),
      name: pick(rs, 'cand_fname'), sex: sx === '1' ? 'm' : sx === '2' ? 'f' : '',
      email: pick(rs, 'cand_email'),
      withdrawn: H.withdraw_study != null && rs.some(function (r) { return String(r[H.withdraw_study] || '').trim() === '1'; }) });
  }
  return out;
}

function alertPerson_(roster, phone) {
  var p = String(phone || '').replace(/\D/g, '').replace(/^972/, '').replace(/^0+/, '');
  if (p.length < 8) return null;
  for (var i = 0; i < roster.length; i++) {
    var r = roster[i].phone;
    if (r && r.length >= 8 && (r === p || r.indexOf(p) === 0 || p.indexOf(r) === 0)) return roster[i];
  }
  return null;
}

/** הנוסחים שאמיר אישר (25.10), לפי המין */
function alertMailText_(kind, p) {
  var f = p.sex === 'f';
  var g = function (m, w) { return f ? w : m; };
  if (kind === 'noMed') return { subject: 'מחקר PRIME - לגבי התרופה השבוע', body:
    'היי ' + p.name + ',\nראינו בשאלון שהשבוע לא לקחת את התרופה.\nהכול בסדר? נשמח ' + g('שתספר', 'שתספרי') +
    ' לנו מה קרה. אפשר להשיב למייל הזה, ואם ' + g('תרצה', 'תרצי') + ', נתאם שיחה.' };
  if (kind === 'zoomDaily') return { subject: 'מחקר PRIME - השאלון היומי', body:
    'היי ' + p.name + ',\nאנחנו בימים של השאלון היומי במחקר, ולא קיבלנו ממך מענה לשאלון של אתמול.\n' +
    'נשמח מאוד אם ' + g('תוכל', 'תוכלי') + ' למלא אותו היום. זה לוקח רק כמה דקות, והמידע הזה חשוב מאוד למחקר.\nתודה רבה!' };
  if (kind === 'callback') return { subject: 'מחקר PRIME - נחזור אליך', body:
    'היי ' + p.name + ',\nראינו שביקשת שאיש צוות מהמחקר ' + g('יחזור אליך', 'יחזור אלייך') + '.\nנשמח לעזור! אפשר להשיב למייל הזה עם מה ש' +
    g('תרצה', 'תרצי') + ' לשאול, או לכתוב לנו מתי נוח לך שנתקשר.' };
  return { subject: 'מחקר PRIME - השאלון השבועי', body:
    'היי ' + p.name + ' ' + g('היקר', 'היקרה') + ',\nכחלק מהמחקר אנחנו שולחים לך אחת לשבוע הודעה למעקב אחרי ההתמדה שלך.\n' +
    'נשמח מאוד אם ' + g('תוכל', 'תוכלי') + ' לענות להודעה שקיבלת השבוע.\nהמענה שלך מסייע לנו מאוד בהצלחת המחקר, ואנחנו מודים לך על כך.\nתודה ויום מצוין!' };
}

function alertKind_(subject) {
  var s = String(subject || '');
  if (/זום\s*אין/.test(s)) return 'zoomDaily';            // השאלון היומי בימי הזום אין (26.10)
  if (/לקחת\s*את\s*התרופה/.test(s)) return 'noMed';
  if (/נציג|יצור\s*איתך\s*קשר|ליצור\s*קשר/.test(s)) return 'callback';
  if (/אין\s*מענה|לא\s*התקבל\s*מענה|שאלון\s*השבועי/.test(s)) return 'noAnswer';
  return '';
}

function autoAlertMails_() {
  var props = PropertiesService.getScriptProperties();
  var done = []; try { done = JSON.parse(props.getProperty('ALERT_AUTO_DONE') || '[]'); } catch (e) {}
  var markDone = function (id) { done.push(id); if (done.length > 500) done = done.slice(-500); props.setProperty('ALERT_AUTO_DONE', JSON.stringify(done)); };
  var threads = GmailApp.search('(label:' + ALERT_LABEL + ' OR from:' + ALERT_SENDER + ') newer_than:3d', 0, 60);
  var roster = null, handled = 0;
  for (var t = 0; t < threads.length && handled < 25; t++) {
    var msgs = threads[t].getMessages();
    for (var j = 0; j < msgs.length; j++) {
      var m = msgs[j], id = m.getId();
      if (m.getDate() < ALERT_AUTO_START || done.indexOf(id) >= 0) continue;
      var subject = m.getSubject() || '';
      var kind = alertKind_(subject);
      var phone = (subject.match(/0?5\d[\s-]?\d{3}[\s-]?\d{4}/) || [''])[0];
      // בהתראות הזום אין החדשות הטלפון רק בגוף המייל ("נייד: 05...")
      if (!phone && kind === 'zoomDaily') phone = ((m.getPlainBody() || '').match(/נייד\s*:\s*(0?5\d{8})/) || ['', ''])[1];
      if (!kind || !phone) { markDone(id); continue; }                 // not a questionnaire alert
      var r = alertAutoPost_({ stage: 'check', gmailId: id, subject: subject, phone: phone, at: m.getDate().toISOString() });
      if (!r || r.action === 'wait') continue;                          // cloud down / Shabbat: next tick
      if (r.action !== 'send') { markDone(id); continue; }
      handled++;
      roster = roster || alertRoster_();
      var p = alertPerson_(roster, phone);
      var reason = !p ? 'unknown' : p.withdrawn ? 'withdrawn' : !p.email ? 'no_email' : !p.sex ? 'no_sex' : '';
      if (reason) { alertAutoPost_({ stage: 'ack', gmailId: id, sent: false, reason: reason }); markDone(id); continue; }
      var mail = alertMailText_(kind, p);
      markDone(id);                                                      // before sending: never twice
      try {
        sendMail_({ to: [p.email], subject: mail.subject, body: mail.body, attachments: [] });
        try { logSend_({ to: [p.email], name: p.name, phase: '', group: '', site: '', sendAt: '',
          sentBy: 'מערכת (מענה לפנייה)', subject: mail.subject }, 'נשלח (מענה אוטומטי לפנייה)'); } catch (e2) {}
        try { m.markRead(); } catch (e3) {}                            // answered -> read (Amir, 25.10)
        alertAutoPost_({ stage: 'ack', gmailId: id, sent: true });
      } catch (err) {
        alertAutoPost_({ stage: 'ack', gmailId: id, sent: false, reason: 'send_failed' });
      }
    }
  }
}

/** שינוי מועד של מייל ממתין */
function reschedulePending_(row, sendAt) {
  const sh = queueSheet_();
  if (!row || row < 2 || row > sh.getLastRow()) return { ok: false, error: 'שורה לא תקינה' };
  if (String(sh.getRange(row, 3).getValue()) !== 'pending') return { ok: false, error: 'המייל כבר נשלח או בוטל' };
  if (!sendAt) return { ok: false, error: 'חסר מועד חדש' };
  sh.getRange(row, 2).setValue(sendAt);
  var d = {};
  try { d = JSON.parse(sh.getRange(row, 4).getValue()) || {}; } catch (e) {}
  d.sendAt = sendAt;
  sh.getRange(row, 4).setValue(JSON.stringify(d));
  return { ok: true, sendAt: sendAt };
}

/* v23 (11.10.2026): טלי כהנא וגיל בן צבי קיבלו את אותה תזכורת פעמיים בהפרש של שתי שניות (7.10) -
   הטריגר של גוגל והדופק מהענן רצו באותו רגע, ושניהם שלחו. מעכשיו רק ריצה אחת בכל רגע:
   ריצה שנייה שמגיעה באמצע פשוט יוצאת, והבאה (עוד רבע שעה) ממשיכה כרגיל. */
function checkScheduled() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { busy: true };
  try { return checkScheduledLocked_(); } finally { lock.releaseLock(); }
}

/* v28 (28.11.2026), אמיר: "שיתעדכן לפי הזימונים העדכניים, וכל הזמן אוטומטית אם הזזנו ביומן".
   עד עכשיו מייל ידני נבדק מול היומן רק ברגע השליחה, ולכן בתור נשארו מועדים ישנים (אירית שרון,
   דוד בכר). עכשיו כל ריצה, כל רבע שעה, בודקת כל מייל ידני ממתין מול היומן:
   - הפגישה הוזזה (גם שעה) -> המייל מבוטל מיד, והתזכורת האוטומטית יוצאת שבוע לפני המועד החדש,
     עם התאריך הנכון בגוף המייל;
   - הפגישה כבר לא ביומן -> מסומן כשגיאה (ומגיעה התראה), כמו קודם, אבל מיד ולא ביום השליחה.
   בנוסף, שורות שגיאה ישנות של אירועי צוות (הילה לא נמצאת, אמיר מגיע לאסותא) מסומנות כמבוטלות:
   אירוע ביומן בלי "מחקר"/PRIME בכותרת אינו נחקר. */
function syncPendingWithCalendar_(sh, rows, now) {
  var cal = primeCalendar_(); if (!cal) return;
  var evs;
  try { evs = cal.getEvents(new Date(now.getTime() - 60 * 24 * 3600 * 1000), new Date(now.getTime() + 130 * 24 * 3600 * 1000)); }
  catch (e) { return; }
  var norm = function (x) { return String(x || '').replace(/["'׳״-]/g, ' ').replace(/\s+/g, ' ').trim(); };
  var people = evs.map(function (ev) {
    return { w: norm(nameFromEvent_(ev.getTitle() || '', ev.getDescription() || '')).split(' ').filter(String),
             start: ev.getStartTime(), future: ev.getStartTime() > now };
  });
  var byId = {};
  evs.forEach(function (ev) { byId[ev.getId()] = ev; });
  var tz = Session.getScriptTimeZone();
  for (var i = 1; i < rows.length; i++) {
    var st = String(rows[i][2] || '');
    var d = null; try { d = JSON.parse(rows[i][3]); } catch (e) {}
    if (!d) continue;
    // שורת שגיאה ישנה של אירוע צוות
    if (st.indexOf('error: אין כתובת מייל באירוע היומן') === 0 && d.autoKey) {
      var evId = String(d.autoKey).slice(5, String(d.autoKey).lastIndexOf('_'));
      var sev = byId[evId];
      var title = sev ? (sev.getTitle() || '') : String(d.name || '');
      if (!/מחקר|prime/i.test(title)) {
        sh.getRange(i + 1, 3).setValue('בוטל ' + now.toISOString() + ' (אירוע צוות ביומן, לא נחקר)');
        rows[i][2] = 'בוטל';
      }
      continue;
    }
    if (st !== 'pending' || !d.name || !d.researchAt || d.auto) continue;
    var research = new Date(d.researchAt);
    if (isNaN(research) || research < now) continue;                       // עבר-זמנו מטופל בלולאת השליחה
    if (research.getTime() - now.getTime() > 110 * 24 * 3600 * 1000) continue;   // רחוק מדי לבדיקה אמינה
    var q = norm(String(d.name).split(/Invitee|<|@|\|/)[0]).split(' ').filter(String);
    if (!q.length) continue;
    var hits = people.filter(function (p) {
      if (!p.future) return false;
      var pair = q.length <= p.w.length ? [q, p.w] : [p.w, q];
      var L = function (x) { return x.length > 2 ? x.replace(/[וי]/g, '') : x; };   // אשרת / אושרת
      var other = pair[1].map(L);
      return pair[0].length && pair[0].every(function (x) { return other.indexOf(L(x)) >= 0; });
    });
    if (!hits.length) {
      sh.getRange(i + 1, 3).setValue('error: הפגישה של ' + q.join(' ') + ' לא נמצאת ביומן (נמחקה?) — לא נשלח');
      rows[i][2] = 'error';
      continue;
    }
    if (hits.some(function (p) { return Math.abs(p.start.getTime() - research.getTime()) <= 30 * 60 * 1000; })) continue;
    var nxt = hits.map(function (p) { return p.start; }).sort(function (a, b) { return a - b; })[0];
    sh.getRange(i + 1, 3).setValue('בוטל אוטומטית ' + now.toISOString() + ' (הפגישה הוזזה ל-' +
      Utilities.formatDate(nxt, tz, 'dd.MM.yyyy HH:mm') + ' - תזכורת מעודכנת תצא אוטומטית שבוע לפני)');
    rows[i][2] = 'בוטל';
  }
}

function checkScheduledLocked_() {
  const sh = queueSheet_();
  const rows = sh.getDataRange().getValues();
  const now = new Date();
  try { syncPendingWithCalendar_(sh, rows, now); } catch (e) { Logger.log('calendar sync: ' + e); }
  const out = { pending: 0, sent: 0, errors: 0, skippedStale: 0 };
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][2]) !== 'pending') continue;
    const due = new Date(normSendAt_(rows[i][1]));
    if (due > now) { out.pending++; continue; }
    var d = null;
    try { d = JSON.parse(rows[i][3]); } catch (e) {}
    /* אמיר (20.8.2026): מייל שנתקע ויום המחקר שלו כבר עבר — לא שולחים. תזכורת
       לפגישה שהייתה היא גרועה משתיקה. נחשב עבר-זמנו אם מועד המחקר מאחורינו,
       או (כשאין מועד מחקר בנתונים) אם מועד השליחה חלף לפני יותר מ-6 ימים —
       התזכורת נשלחת שבוע לפני, כך שאחרי 6 ימים הפגישה כבר מאחורינו ממילא. */
    var research = d && d.researchAt ? new Date(d.researchAt) : null;
    var stale = (research && !isNaN(research) && research < now)
      || (!(research && !isNaN(research)) && (now - due) > 6 * 24 * 3600 * 1000);
    if (stale) {
      sh.getRange(i + 1, 3).setValue('skipped ' + new Date().toISOString() + ' (יום המחקר עבר)');
      out.skippedStale++;
      continue;
    }
    /* הפגישה הוזזה מאז התזמון הידני? לא שולחים תאריך שגוי — מבטלים, והאוטומט
       שולח את המעודכן (הוא סורק את היומן כל רבע שעה) */
    /* v20 (29.9.2026, אמיר: "אם עושים שינויים למישהו, זה תמיד יתעדכן... גם אם מוחקים אותו
       - שהתזמון יימחק"). תזמון ידני נבדק מול היומן ממש לפני שהוא יוצא:
       - כל הזזה (גם שעה באותו יום) - מבוטל, והאוטומט שולח מייל עם המועד הנכון;
       - הפגישה כבר לא ביומן (נמחקה/בוטלה) - לא נשלח, ומסומן כשגיאה כדי שתגיע התראה;
       - שם משובש (למשל "חנה הכרמיInvitee Email: <a href=...") מנוקה לפני ההשוואה. */
    if (d && d.name && d.researchAt && !d.auto) {
      var cleanName = String(d.name).split(/Invitee|<|@|\|/)[0].trim();
      var cur = eventStartForName_(cleanName);
      if (!cur) {
        sh.getRange(i + 1, 3).setValue('error: הפגישה של ' + cleanName + ' לא נמצאת ביומן (נמחקה?) — לא נשלח');
        out.errors++;
        continue;
      }
      if (Math.abs(cur.getTime() - new Date(d.researchAt).getTime()) > 30 * 60 * 1000) {
        sh.getRange(i + 1, 3).setValue('בוטל אוטומטית ' + new Date().toISOString() + ' (הפגישה הוזזה - תישלח תזכורת מעודכנת)');
        continue;
      }
    }
    /* שורות היסטוריות של עודד חיימוב נכשלו 17 פעמים ב-TypeError כי המטען נשמר בלי
       'to' — מעכשיו שורה פגומה מסומנת בבירור במקום להתפוצץ שוב ושוב. */
    if (!d || !Array.isArray(d.to) || !d.to.length) {
      sh.getRange(i + 1, 3).setValue('error: המטען חסר נמען (to) — לתזמן מחדש מהעמוד');
      out.errors++;
      continue;
    }
    try {
      sendMail_(d || JSON.parse(rows[i][3]));
      sh.getRange(i + 1, 3).setValue('sent ' + new Date().toISOString());
      // נרשם גם ביומן השליחות — כדי שיהיה מקום אחד שרואים בו שהמייל באמת יצא
      try { logSend_(Object.assign({}, d, { sentBy: 'מערכת (תזמון)' }), 'נשלח (מתוזמן)'); } catch (e2) {}
      out.sent++;
    } catch (err) {
      sh.getRange(i + 1, 3).setValue('error: ' + err);
      out.errors++;
    }
  }
  try { autoReminders_(); } catch (e) { /* אוטומט התזכורות לא מפיל את שליחת התור */ }
  try { autoAlertMails_(); } catch (e) { Logger.log('alert mails: ' + e); }
  reportQueue_(sh.getDataRange().getValues());
  return out;
}

/** מועד האירוע העתידי הקרוב של נחקר/ת ביומן PRIME (לפי שם), או null. */
function eventStartForName_(name) {
  try {
    var cal = primeCalendar_(); if (!cal) return null;
    var now = new Date();
    var evs = cal.getEvents(now, new Date(now.getTime() + 120 * 24 * 3600 * 1000));
    var norm = function (x) { return String(x || '').replace(/["'׳״׳״-]/g, ' ').replace(/\s+/g, ' ').trim(); };
    var q = norm(name).split(' ').filter(String);
    if (!q.length) return null;
    for (var i = 0; i < evs.length; i++) {
      var person = norm(nameFromEvent_(evs[i].getTitle() || '', evs[i].getDescription() || ''));
      var w = person.split(' ').filter(String);
      var pair = q.length <= w.length ? [q, w] : [w, q];
      if (pair[0].length && pair[0].every(function (x) { return pair[1].indexOf(x) >= 0; })) return evs[i].getStartTime();
    }
  } catch (e) {}
  return null;
}

/* ===== תזכורת אוטומטית — אמיר (20.8.2026): "שישלח אוטומטית בלי אישור; מי
   שבתוך השבוע הקרוב מקבל גם אם זה כבר לא בדיוק שבוע לפני; ההודעה זהה למייל
   המקורי — כל ההסברים והקבצים, לא נוסח הוואטסאפ".
   כל ריצת טריגר: אירועי יומן PRIME ב-8 הימים הקרובים. נחקר שיום המחקר שלו
   בעוד ≤7 ימים ואין לו תזכורת בתור — מקבל את מייל ההכנה המלא (תבנית לפי
   שלב+קבוצה+מוקד, אותם קבצים מצורפים). מפתח הדדופ כולל את מועד האירוע —
   אם הפגישה זזה ביומן, נשלחת תזכורת מעודכנת אוטומטית. */
var WD_HE = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
var SITES_INFO = {
  assuta: { location: 'אסותא רמת החייל, רחוב הברזל 20, בניין אשפוז, קומה 1, חדר 140',
    parking: '** ביום המחקר נסדיר עבורך חניה - יש לוודא שחנית בחניון בית החולים, ברחוב הברזל 20, רמת החייל.' },
  ichilov: { location: 'המרכז הרפואי תל אביב ע״ש סוראסקי (איכילוב), דרך וייצמן 6, מגדל האשפוז ע״ש אריסון, קומה 13 - המכון האנדוקריני',
    parking: '** ביום המחקר נסדיר עבורך חניה - יש לוודא שחנית בחניון בית החולים, דרך וייצמן 6, תל אביב.' }
};
var FILES_BY_KEY = {
  'assuta:start': ['T0 - אסותא.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf', 'הסכמה מדעת אסותא.pdf'],
  'assuta:middle:control': ['T3 - ביקורת אסותא.pdf'],
  'assuta:middle:intervention': ['T3 - התערבות אסותא.pdf'],
  'assuta:end:control': ['T6 - ביקורת אסותא.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf'],
  'assuta:end:intervention': ['T6 - התערבות אסותא.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf'],
  'ichilov:start': ['T0 - איכילוב.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf', 'הסכמה מדעת איכילוב.pdf'],
  'ichilov:middle:control': ['T3 - ביקורת איכילוב.pdf'],
  'ichilov:middle:intervention': ['T3 - התערבות איכילוב.pdf'],
  'ichilov:end:control': ['T6 - ביקורת איכילוב.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf'],
  'ichilov:end:intervention': ['T6 - התערבות איכילוב.pdf', 'איסוף שתן 24 שעות - הנחיות ליום מחקר.pdf']
};
function p2_(n) { return ('0' + n).slice(-2); }
function ddmm_(d) { return p2_(d.getDate()) + '/' + p2_(d.getMonth() + 1); }
function ddmmyyyy_(d) { return ddmm_(d) + '/' + d.getFullYear(); }
function addDays_(d, n) { var x = new Date(d); x.setDate(x.getDate() + n); return x; }
function diaryDays_(research) {
  var out = []; var d = addDays_(research, -2);
  while (out.length < 3) { var wd = d.getDay(); if (wd >= 0 && wd <= 4) out.push(new Date(d)); d = addDays_(d, -1); }
  return out.reverse();
}
function genderApply_(text, g) {
  return String(text || '').replace(/\[([^\[\]|]*)\|([^\[\]|]*)\]/g, function (m, a, b) { return g === 'm' ? a : b; });
}

/* אותן תבניות בדיוק כמו בעמוד המיילר (prime-mailer.html) — שינוי נוסח משנים בשניהם */
function fullReminder_(name, phase, group, site, gender, research) {
  var first = String(name || '').trim().split(/\s+/)[0] || '';
  var fast = new Date(research.getTime() - 12 * 3600 * 1000);
  var urine = addDays_(research, -2), urineNext = addDays_(research, -1);
  var diary = diaryDays_(research);
  var si = SITES_INFO[site] || SITES_INFO.assuta;
  var map = {
    'שם': first, 'תאריך_מחקר': ddmmyyyy_(research), 'יום_מחקר': WD_HE[research.getDay()],
    'שעת_מחקר': p2_(research.getHours()) + ':' + p2_(research.getMinutes()),
    'יום_צום': WD_HE[fast.getDay()], 'תאריך_צום': ddmmyyyy_(fast),
    'שעת_צום': p2_(fast.getHours()) + ':' + p2_(fast.getMinutes()),
    'איסוף_שתן': ddmm_(urine) + ' (יום ' + WD_HE[urine.getDay()] + ' עד ' + WD_HE[urineNext.getDay()] + ' בבוקר)',
    'יומן_אכילה': diary.map(function (x) { return ddmm_(x) + ' (יום ' + WD_HE[x.getDay()] + ')'; }).join(' + '),
    'תאריך_קצר': research.getDate() + '.' + (research.getMonth() + 1),
    'מיקום': si.location, 'חניה': si.parking, 'מוקד': site === 'ichilov' ? 'איכילוב' : 'אסותא',
    'מספר_יום': phase === 'start' ? '1' : phase === 'middle' ? '2' : '3',
    'משך': phase === 'middle' ? 'כ-3' : '3-4'
  };
  var SIGNATURE = '\n--\nתודה רבה על השתתפותך ותרומתך למחקר,\nצוות מחקר PRIME';
  var RULES_COMMON = 'מצורף דף הנחיות מפורט להכנה ליום המחקר.\n' +
    'יום המחקר מתקיים ב- {{מיקום}}.\n' +
    'משך כל הבדיקות צפוי להיות {{משך}} שעות, ולכן מומלץ להביא עמך ארוחה קלה ושתייה לאחר סיום הבדיקות הדורשות צום.\n' +
    'לקראת יום המחקר, נבקש להקפיד על ההנחיות הבאות:\n\n' +
    '1. להגיע בצום של 12 שעות. בבוקר יום המחקר ניתן לשתות מים בלבד (צום {{יום_צום}} מ-{{שעת_צום}}).\n' +
    '2. לשמור על תזונה שגרתית ככל הניתן ביממה שלפני יום המחקר.\n' +
    '3. להימנע מפעילות גופנית במשך 24 שעות לפני ההגעה.\n' +
    '4. להימנע מצריכת אלכוהול במשך 24 שעות לפני ההגעה.\n' +
    '5. להימנע מצריכת קפאין במשך 12 שעות לפני ההגעה.\n' +
    '6. להימנע ממריחת קרמים או שמנים על הידיים והרגליים ביום המחקר.\n' +
    '7. להגיע בביגוד נוח ונעליים סגורות, עדיפות לנעלי ספורט.\n' +
    '8. להביא משקפי קריאה, אם יש צורך.\n' +
    '9. להביא רשימת תרופות ותוספי תזונה עדכנית, או צילום שלהם.\n' +
    '10. להביא יומן אכילה של 3 ימים, בהתאם להנחיות המצורפות.';
  /* אמיר 5.11: הנחיות היומן החדשות; השורה על יום איסוף השתן רק ב-T6 */
  var DIARY_RULES = 'לקראת יום המחקר, נבקש לתעד את כל מה שאכלת ושתית במשך 3 ימים, בהתאם להנחיות הבאות:\n' +
    '✔️ יש לתעד את האכילה כרגיל, ללא שינוי בהרגלי האכילה, ורצוי לרשום מיד לאחר האכילה.\n' +
    '✔️ בכל רישום יש לציין: שעת האכילה, סוג המזון/המשקה, כמות שנצרכה, אופן ההכנה ומקום האכילה.\n' +
    '✔️ חשוב לכלול כל מה שנאכל ונשתה, גם נשנושים קטנים, טעימות, קפה ומשקאות.\n' +
    '✔️ במנות מורכבות מומלץ לצלם לפני ואחרי האכילה, או לפרט את רכיבי המנה והכמות שנאכלה.\n' +
    '✔️ ניתן לנהל את היומן בטלפון או בכתב, לפי הנוחות שלך.\n' +
    '❌ אין לתעד בימי שישי או שבת, או ביום שלפני ההגעה למחקר (בשל הצום).';
  var DIARY_RULES_URINE = 'לקראת יום המחקר, נבקש לתעד את כל מה שאכלת ושתית במשך 3 ימים, בהתאם להנחיות הבאות:\n' +
    '✔️ יש לתעד את האכילה כרגיל, ללא שינוי בהרגלי האכילה, ורצוי לרשום מיד לאחר האכילה.\n' +
    '✔️ בכל רישום יש לציין: שעת האכילה, סוג המזון/המשקה, כמות שנצרכה, אופן ההכנה ומקום האכילה.\n' +
    '✔️ חשוב לכלול כל מה שנאכל ונשתה, גם נשנושים קטנים, טעימות, קפה ומשקאות.\n' +
    '✔️ במנות מורכבות מומלץ לצלם לפני ואחרי האכילה, או לפרט את רכיבי המנה והכמות שנאכלה.\n' +
    '✔️ ניתן לנהל את היומן בטלפון או בכתב, לפי הנוחות שלך.\n' +
    '❗אחד משלושת הימים חייב להיות יום איסוף השתן.\n' +
    '❌ אין לתעד בימי שישי או שבת, או ביום שלפני ההגעה למחקר (בשל הצום).';
  var VISIT_HEAD = '{{שם}} [היקר|היקרה],\nלקראת הגעתך ליום מחקר {{מספר_יום}} במסגרת מחקר PRIME,\nהנך [מוזמן|מוזמנת] ליום המחקר בתאריך:\nיום {{יום_מחקר}}, {{תאריך_מחקר}}\nבשעה {{שעת_מחקר}}\n\n';
  var MIDDLE_TAIL = '\nלגבי יומן האכילה:\n' + DIARY_RULES +
    '\n\n* [מוזמן|מוזמנת] לשלוח למייל 3 ימי חול, בשבוע שלפני ההגעה ל{{מוקד}}:\n{{יומן_אכילה}}\n\n{{חניה}}' + SIGNATURE;
  var FULL_VISIT_TAIL = '11. להביא מיכל/י חלבון ריק.\n' +
    '12. בדיקות דם עדכניות (משלושת החודשים האחרונים).\n' +
    '13. לקרוא היטב הנחיות לאיסוף שתן (איסוף 24 שעות) ולהגיע עם המיכל!\n' +
    'את האיסוף יש לבצע בדיוק לפי ההנחיות המצורפות.\n' +
    '[שים|שימי] לב: בערכה מצורף ברקוד/QR לסרטון הדרכה קצר.\n\n' +
    'הנחיות ליומן האכילה:\n' + DIARY_RULES_URINE +
    '\n\n* תאריכי יומן אכילה: {{יומן_אכילה}}\n* תאריך איסוף שתן (24 שעות): {{איסוף_שתן}}\n\n' +
    '* [שים|שימי] לב - ביום {{יום_צום}} ({{תאריך_צום}}), [אתה מתחיל|את מתחילה] צום בשעות הערב (לפחות 12 שעות), כלומר החל מהשעה {{שעת_צום}} - ניתן לשתות מים בלבד.\n' +
    '** נשמח בבקשה לשלוח אלינו - בדיקות דם (משלושת החודשים האחרונים).\n' +
    'נתראה ביום {{יום_מחקר}} {{תאריך_מחקר}} בשעה {{שעת_מחקר}}\n' +
    '*נא לקרוא טוב את כל ההנחיות המצורפות :)\n{{חניה}}' + SIGNATURE;
  var START_BODY = 'היי {{שם}},\n\n' +
    'שמחים מאוד שהצטרפת אלינו למחקר PRIME - תודה רבה על שיתוף הפעולה.\n' +
    'כחלק מההכנה ליום המחקר הראשון, חשוב לנו [שתקרא|שתקראי] בעיון את דף ההנחיות המצורף [ותפעל|ותפעלי] לפיו.\n' +
    'בדף [תמצא|תמצאי] הנחיות לגבי:\n\n' +
    '1) הנחיות הגעה ליום המחקר\nתאריך: {{תאריך_מחקר}} יום {{יום_מחקר}}\nבשעה: {{שעת_מחקר}}\nמיקום: {{מיקום}}\n*מומלץ להגיע 10-15 דקות לפני.\n**ניתן לחנות בבניין - יש הסדר חנייה.\n\n' +
    '2) טופס הסכמה מדעת - לקריאה מראש (חתימה תתבצע ביום המחקר)\n\n' +
    '3) הנחיות לאיסוף שתן (איסוף 24 שעות)\nאת האיסוף יש לבצע בדיוק לפי ההנחיות המצורפות.\n[שים|שימי] לב: בערכה מצורף ברקוד/QR לסרטון הדרכה קצר.\n\n' +
    '4) הנחיות ליומן אכילה\nההנחיות ליומן אכילה מופיעות בתוך דף ההנחיות הכללי המצורף.\n\n' +
    '* תאריכי יומן אכילה: {{יומן_אכילה}}\n* תאריך איסוף שתן (24 שעות): {{איסוף_שתן}}\n\n' +
    '* [שים|שימי] לב - ביום {{יום_צום}} ({{תאריך_צום}}), [אתה אמור|את אמורה] להתחיל צום בשעות הערב (לפחות 12 שעות), כלומר החל מהשעה {{שעת_צום}} - ניתן לשתות מים בלבד.\n' +
    '** אשמח בבקשה לשלוח אליי - בדיקות דם (3 חודשים האחרונים) + אישור פעילות גופנית (לבקש מרופא/ת המשפחה) + צילומים של תרופות/ויטמינים [שנוטל|שנוטלת] (כל אלו מופיעים בדף ההנחיות).\n\n' +
    'נתראה ביום {{יום_מחקר}} {{תאריך_מחקר}} בשעה {{שעת_מחקר}} (להגיע בבקשה עם תעודת זהות/רישיון)\n' +
    '*נא לקרוא טוב טוב את כל ההנחיות המצורפות :)';
  var body, subject;
  if (phase === 'start') { subject = 'הכנה ליום מחקר 1 - מחקר PRIME'; body = START_BODY; }
  else {
    subject = 'הכנה ליום מחקר {{מספר_יום}} - מחקר PRIME';
    if (phase === 'middle') body = VISIT_HEAD + RULES_COMMON + '\n' /* שירי 10.12.2026: ב-T3 כבר לא מבקשים מיכל חלבון ריק; ב-T6 עדיין כן עד אישור האתיקה */ + MIDDLE_TAIL;
    else body = VISIT_HEAD + RULES_COMMON + '\n' + FULL_VISIT_TAIL;
  }
  var sub = function (t) { return genderApply_(String(t).replace(/\{\{\s*([^}]+?)\s*\}\}/g, function (m, k) { return (k in map) ? map[k] : m; }), gender); };
  var fkey = site + ':' + (phase === 'start' ? 'start' : phase + ':' + group);
  return { subject: sub(subject), body: sub(body), attachments: FILES_BY_KEY[fkey] || [] };
}

/* מין מ-REDCap (cand_sex: 1=זכר, 2=נקבה; ייצוא 17.8.2026) — לניסוח נכון של המייל.
   אותה התאמה גמישה כמו הקבוצות. מתעדכן עם כל ייצוא חדש. */
var SEX_FALLBACK = {
  'אביב ברשף': 'm',
  'אביבה פנחסוב': 'f',
  'אביבה רובין': 'f',
  'אברהם איגל': 'm',
  'אורה שורץ': 'f',
  'אורי קטרי': 'm',
  'אורן גונן': 'm',
  'אילנה נתוביץ': 'f',
  'אירית שרון': 'f',
  'איתי שגיא': 'm',
  'אלה נגרו יוסף': 'f',
  'אלי מלכה': 'm',
  'אלי שוורצר': 'm',
  'אלישבע גרינשטיין': 'f',
  'אלמוג קובריגרו': 'm',
  'אמנון אגסי': 'm',
  'אפרת אגסי פלדמן': 'f',
  'אריאלה קלפנר': 'f',
  'אשרת הרבסט': 'f',
  'אתי כובש': 'f',
  'ברטה ניסימוב': 'f',
  'בתיה רחום': 'f',
  "ג'ני פקגוז": 'f',
  'גיל בן צבי': 'm',
  'גילה מעתוק': 'f',
  'גלית רז': 'f',
  'גלית ריכטר': 'f',
  'דביר שרעבי': 'm',
  'דוד בכר': 'm',
  'דן בוקאי': 'm',
  'דניאלה נוסבאום': 'f',
  'ורדית עופר': 'f',
  'זלמן שטרנליכט': 'f',
  'חדווה מלמד פגדאו': 'f',
  'חיים זאב שהם': 'm',
  'חנה הכרמי': 'f',
  'טטיאנה ברדר': 'f',
  'טטיאנה חבין': 'f',
  'טלי כהנא': 'f',
  'יהודית מזרחי': 'f',
  'יוסף בוקסבוים': 'm',
  'יוספה בלקין': 'f',
  'יעל ברגשטיין': 'f',
  'יעל דורון': 'f',
  'יפית כרפסי': 'f',
  'יצחק אדלר': 'm',
  'יצחק רוגק': 'm',
  'ישראלה רבינא יפעת': 'f',
  'כרמלה גוטל': 'f',
  'לי- רון עופר': 'f',
  'ליטל ניר': 'f',
  'מאיה מרגולין': 'f',
  'מאיה סלומונס': 'f',
  'מיכל לב ארי': 'f',
  'מיכל פרידמן רם': 'f',
  'מירי רפאלי': 'f',
  'נחמה שפירא': 'f',
  'סוניה ביטרמן גפנר': 'f',
  'סימון בר ציון': 'f',
  'סמדר דוד': 'f',
  'ספי פלג': 'f',
  'עדנה ברזוזה': 'f',
  'עודד חיימוב': 'm',
  'עמית גיא': 'f',
  'עמליה דגן': 'f',
  'ענת בצרי': 'f',
  'ערן מונרוב': 'm',
  'פליקס שופמן': 'm',
  'פנינה שטראוס': 'f',
  'קרן קשת גופמן': 'f',
  'רביב שוורץ': 'm',
  'רואי ליטרט': 'm',
  'רונית אלגרבלי': 'f',
  'רונית מרסה': 'f',
  'רותי שליו': 'f',
  'רחל בן יצחק': 'f',
  'רם שטיינר': 'm',
  'שחר ברטל': 'm',
  'שירלי אלף': 'f',
  'שלום קמיל': 'm',
  'שרון בונקר': 'm',
  'תחיה אבידן': 'f',
  'תמי מלכה': 'f'
};
function sexFromRoster_(name) {
  var norm = function (x) { return String(x || '').replace(/["'׳״׳״-]/g, ' ').replace(/\s+/g, ' ').trim(); };
  var q = norm(name).split(' ').filter(String);
  if (!q.length) return '';
  var simLast = function (a, b) {
    if (a === b || a.indexOf(b) >= 0 || b.indexOf(a) >= 0) return true;
    var pre = 0; while (pre < Math.min(a.length, b.length) && a[pre] === b[pre]) pre++;
    var suf = 0; while (suf < Math.min(a.length, b.length) - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
    return pre >= 2 && suf >= 4;
  };
  for (var key in SEX_FALLBACK) {
    var w = norm(key).split(' ').filter(String);
    if (w[0] !== q[0]) continue;
    if (q.length === 1 || w.length === 1) continue;
    var contained = q.slice(1).every(function (x) { return w.indexOf(x) >= 0; });
    if (contained || simLast(q[q.length - 1], w[w.length - 1])) return SEX_FALLBACK[key];
  }
  return '';
}

/* קבוצות מחקר מ-REDCap (ייצוא 17.8.2026, עודכן מהייצוא של 29.9.2026) — גיבוי כשהתשובה חסרה באירוע היומן.
   🔴 30.9: עד עכשיו הטבלה הייתה שבורה - מרכאות מעורבבות הפכו כל שורה למפתח אחד ארוך, ורק
   הנחקר הראשון בכל שורה נמצא. מיכל לב ארי (אמצע שורה) לא נמצאה, והמייל שלה לא יצא.
   1=ביקורת, 2=התערבות. שמות היומן לעיתים בכתיב שונה (גרשטיין/גרינשטיין) —
   ההתאמה: שם פרטי זהה + שם משפחה זהה/מוכל/דומה. מתעדכן עם כל ייצוא חדש. */
var GROUP_FALLBACK = {
  "אביב ברשף": "intervention",
  "אורן גונן": "control",
  "איילה ושדי אלדר": "control",
  "אירית שרון": "control",
  "איתי שגיא": "intervention",
  "אלה נגרו יוסף": "intervention",
  "אלי שוורצר": "control",
  "אלישבע גרינשטיין": "control",
  "אלמוג קובריגרו": "intervention",
  "אמנון אגסי": "intervention",
  "אשרת הרבסט": "control",
  "אתי כובש": "control",
  "ברטה ניסימוב": "control",
  "גיל בן צבי": "intervention",
  "גלית ריכטר": "control",
  "דביר שרעבי": "control",
  "דוד בכר": "intervention",
  "דן בוקאי": "control",
  "ורדית עופר": "intervention",
  "חיים זאב שהם": "control",
  "חנה הכרמי": "control",
  "טטיאנה חבין": "control",
  "טלי כהנא": "control",
  "יהודית מזרחי": "intervention",
  "יעל ברגשטיין": "control",
  "יפית כרפסי": "control",
  "ירון יהודה גנד": "control",
  "כרמלה גוטל": "control",
  "ליטל ניר": "intervention",
  "מאיה מרגולין": "intervention",
  "מגי גל": "intervention",
  "מיכל לב ארי": "intervention",
  "מיכל פרידמן רם": "intervention",
  "מירי רפאלי": "intervention",
  "נחמה שפירא": "intervention",
  "סוניה ביטרמן גפנר": "intervention",
  "סימון בר ציון": "intervention",
  "סמדר דוד": "control",
  "עדנה ברזוזה": "intervention",
  "עודד חיימוב": "control",
  "עמית גיא": "control",
  "עמליה דגן": "intervention",
  "פליקס שופמן": "intervention",
  "רביב שוורץ": "intervention",
  "רואי ליטרט": "intervention",
  "רחל בן יצחק": "control",
  "רינת שלום": "control",
  "שחר ברטל": "control",
  "שירלי אלף": "intervention"
};
function groupFromRoster_(name) {
  var norm = function (x) { return String(x || '').replace(/["'׳״\-]/g, ' ').replace(/\s+/g, ' ').trim(); };
  var q = norm(name).split(' ').filter(String);
  if (!q.length) return '';
  var simLast = function (a, b) {
    if (a === b || a.indexOf(b) >= 0 || b.indexOf(a) >= 0) return true;
    var pre = 0; while (pre < Math.min(a.length, b.length) && a[pre] === b[pre]) pre++;
    var suf = 0; while (suf < Math.min(a.length, b.length) - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
    return pre >= 2 && suf >= 4;
  };
  for (var key in GROUP_FALLBACK) {
    var w = norm(key).split(' ').filter(String);
    if (w[0] !== q[0]) continue;
    if (q.length === 1 || w.length === 1) continue;
    var ql = q[q.length - 1], wl = w[w.length - 1];
    // כל מילות היומן מוכלות ברשומה, או שם משפחה דומה
    var contained = q.slice(1).every(function (x) { return w.indexOf(x) >= 0; });
    if (contained || simLast(ql, wl)) return GROUP_FALLBACK[key];
  }
  return '';
}

/** מין מהתיאור של האירוע (אם הטופס שואל), ברירת מחדל נקבה — כמו בעמוד. */
function genderFromEvent_(desc) {
  var m = String(desc || '').match(/(?:מין|מגדר)\s*[:：]\s*([^\r\n]+)/);
  var ans = m ? m[1] : '';
  if (ans.indexOf('זכר') >= 0 || /male/i.test(ans)) return 'm';
  return 'f';
}

/* מפתח: שם כפי שהוא ביומן (בלי גרשיים/מקפים), ערך: עד מתי לא לשלוח תזכורת אוטומטית. */
var AUTO_HOLD = {
  'מיכל לב ארי': '2026-10-01T09:00'
};

function autoReminders_() {
  const cal = primeCalendar_(); if (!cal) return;
  const now = new Date();
  const evs = cal.getEvents(now, new Date(now.getTime() + 8 * 24 * 3600 * 1000));
  if (!evs.length) return;
  const sh = queueSheet_();
  const rows = sh.getDataRange().getValues();
  const normN = function (s) { return String(s || '').replace(/["'׳״\-]/g, ' ').replace(/\s+/g, ' ').trim(); };
  const have = {};
  const manualCover = [];   // {key, researchMs} — תזמון ידני מכסה רק אם מועדו תואם ליומן
  const errKeys = {};
  for (var i = 1; i < rows.length; i++) {
    var d = {}; try { d = JSON.parse(rows[i][3]) || {}; } catch (e) {}
    var st = String(rows[i][2] || '');
    /* רק שליחה מוצלחת חוסמת לתמיד; שורת שגיאה רק מונעת כפילות של אותה שגיאה,
       וברגע שהבעיה נפתרת (קבוצה הושלמה, מייל נוסף) — המייל יוצא בריצה הבאה */
    if (d.autoKey) { if (st.indexOf('sent') === 0) have[d.autoKey] = true; else if (st.indexOf('error') === 0) errKeys[d.autoKey] = true; }
    if ((st === 'pending' || st.indexOf('sent') === 0) && d.name && !d.auto && !d.autoKey) {
      var rMs = d.researchAt ? new Date(d.researchAt).getTime() : 0;
      var sMs = 0; try { sMs = new Date(normSendAt_(rows[i][1])).getTime() || 0; } catch (e) {}
      manualCover.push({ key: 'np_' + normN(d.name) + '|' + (d.phase || ''), researchMs: rMs, sendMs: sMs });
    }
  }
  for (var j = 0; j < evs.length; j++) {
    var ev = evs[j];
    var start = ev.getStartTime();
    if (start <= now) continue;
    var sendAt = new Date(start.getTime() - 7 * 24 * 3600 * 1000);
    /* אירוע שהוזז אחרי שכבר יצאה לו תזכורת: לא מחכים לחלון החדש — שולחים מיד
       תיקון עם התאריך הנכון, אחרת הנחקר נשאר עם תאריך שגוי ביד */
    var evPrefix = 'auto_' + ev.getId() + '_';
    var sentOtherDate = false;
    for (var hk in have) { if (hk.indexOf(evPrefix) === 0) { sentOtherDate = true; break; } }
    if (sendAt > now && !sentOtherDate) continue;
    var desc = ev.getDescription() || '', title = ev.getTitle() || '', loc = ev.getLocation() || '';
    var name = nameFromEvent_(title, desc);
    if (!name || name.length < 2) continue;
    /* השהיה ידנית לנחקר/ת מסוים/ת (אמיר, 30.9): "יש סיכוי שהיא תזיז את הפגישה, תדחה למחר".
       עד המועד שכאן לא נשלחת לה תזכורת אוטומטית; אחרי המועד - הכול כרגיל, לפי היומן באותו רגע.
       אם הפגישה הוזזה או נמחקה בינתיים, התזכורת יוצאת למועד החדש או לא יוצאת בכלל. */
    var holdUntil = AUTO_HOLD[normN(name)];
    if (holdUntil && now < new Date(holdUntil)) continue;
    var phase = phaseFromText_(loc + ' ' + title + ' ' + desc);
    /* המפתח כולל את מועד האירוע: הפגישה זזה ביומן ⇒ מפתח חדש ⇒ תזכורת מעודכנת */
    var key = 'auto_' + ev.getId() + '_' + Utilities.formatDate(start, Session.getScriptTimeZone(), 'yyyyMMddHHmm');
    if (have[key]) continue;
    /* תזמון ידני קיים מכסה רק כשהמועד שנשמר בו קרוב (עד 36 שעות) למועד ביומן —
       אם הפגישה הוזזה, נשלחת תזכורת מעודכנת */
    var covKey = 'np_' + normN(name) + '|' + phase;
    /* v23 (11.10.2026): עמית גיא לא קיבל תזכורת ל-16.10 ולא נרשמה שום שגיאה. שורה ידנית בלי מועד
       מחקר כיסתה "לתמיד" - גם מייל ידני מלפני חודשים חסם את התזכורת של היום. עכשיו שורה כזו מכסה
       רק אם היא תוזמנה בשלושת השבועות שלפני יום המחקר הזה. */
    /* v26 (24.11.2026): ליטל ניר, איתי שגיא וגלית ריכטר לא קיבלו תזכורת ולא נרשמה שגיאה. מייל ידני
       שנשלח בזמן הקביעה באוגוסט (עם מועד המחקר של נובמבר) כיסה את התזכורת של שבוע לפני. עכשיו
       גם שורה עם מועד מחקר מכסה רק אם מועד השליחה שלה בשבועיים שלפני יום המחקר. */
    var covered = manualCover.some(function (c) {
      if (c.key !== covKey) return false;
      if (c.researchMs) return Math.abs(c.researchMs - start.getTime()) < 36 * 3600 * 1000
        && c.sendMs > 0 && c.sendMs <= start.getTime() && (start.getTime() - c.sendMs) < 14 * 24 * 3600 * 1000;
      return c.sendMs > 0 && c.sendMs <= start.getTime() && (start.getTime() - c.sendMs) < 21 * 24 * 3600 * 1000;
    });
    if (covered) continue;
    var email = emailFromEvent_(desc);
    if (!email) {
      try {
        email = ev.getGuestList().map(function (g) { return g.getEmail(); })
          .filter(function (g) { return ALLOWED_EMAILS.indexOf(String(g).toLowerCase()) < 0; })[0] || '';
      } catch (e) {}
    }
    /* v26b (25.11.2026): "אמיר מגיע לאסותא" ו"הילה לא נמצאת" הם אירועי צוות ביומן PRIME, לא יום מחקר -
       ובלי מייל הם הפכו לשגיאת "אין כתובת מייל" ולהתראה בטלגרם. אירוע בלי מייל של נחקר ובלי "מחקר"/PRIME
       בכותרת = אירוע צוות, ומדלגים עליו בשקט. */
    if (!email && !/מחקר|prime/i.test(title)) continue;
    var site = siteFromText_(loc + ' ' + title + ' ' + desc);
    var group = groupFromEvent_(desc) || groupFromRoster_(name);
    var payload = { to: email ? [email] : [], name: name, phase: phase, site: site, group: group,
      sendAt: normSendAt_(sendAt),
      researchAt: Utilities.formatDate(start, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm"),
      autoKey: key, auto: true };
    var problem = !email ? 'אין כתובת מייל באירוע היומן'
      : !phase ? 'לא זוהה שלב (T0/T3/T6) באירוע'
      : (phase !== 'start' && !group) ? 'אין קבוצת מחקר באירוע היומן'
      : '';
    if (problem) {
      if (!errKeys[key]) {
        payload.subject = 'תזכורת ' + name;
        sh.appendRow([new Date(), payload.sendAt, 'error: ' + problem + ' — לשלוח ידנית מהעמוד', JSON.stringify(payload)]);
      }
      continue;
    }
    var mail = fullReminder_(name, phase, group, site, sexFromRoster_(name) || genderFromEvent_(desc), start);
    payload.subject = mail.subject;
    payload.body = mail.body;
    payload.attachments = mail.attachments;
    try {
      sendMail_(payload);
      sh.appendRow([new Date(), payload.sendAt, 'sent ' + new Date().toISOString() + ' (auto)',
        JSON.stringify({ autoKey: key, name: name, phase: phase, site: site, group: group, to: payload.to, researchAt: payload.researchAt, sendAt: payload.sendAt, subject: payload.subject })]);
      try { logSend_(Object.assign({}, payload, { sentBy: 'מערכת (אוטומטי)' }), 'נשלח (תזכורת אוטומטית)'); } catch (e2) {}
    } catch (err) {
      sh.appendRow([new Date(), payload.sendAt, 'error: ' + err, JSON.stringify({ autoKey: key, name: name, phase: phase, to: payload.to })]);
    }
    have[key] = true;
  }
  /* טסט מלא על אמיר (בקשתו 20.8): כאילו יום המחקר שלו חמישי 27.8 07:30, T0 —
     שני מיילים במקביל: המיידי והתזכורת של שבוע לפני (זהים בתוכן, זו הנקודה),
     שניהם עם כל הקבצים. חד-פעמי. */
  try {
    var props = PropertiesService.getScriptProperties();
    if (!props.getProperty('TEST_MAIL_V20')) {
      props.setProperty('TEST_MAIL_V20', String(Date.now()));
      var tStart = new Date(2026, 7, 27, 7, 30, 0);
      var tm = fullReminder_('אמיר', 'start', '', 'assuta', 'm', tStart);
      GmailApp.sendEmail('amirsportdiet@gmail.com', '[בדיקה 1/2 - המייל המיידי] ' + tm.subject, tm.body, {
        name: SENDER_NAME, htmlBody: rtlHtml_(tm.body), attachments: attachmentsFor_(tm.attachments) });
      GmailApp.sendEmail('amirsportdiet@gmail.com', '[בדיקה 2/2 - התזכורת שנשלחת שבוע לפני] ' + tm.subject, tm.body, {
        name: SENDER_NAME, htmlBody: rtlHtml_(tm.body), attachments: attachmentsFor_(tm.attachments) });
    }
  } catch (eT) { /* בדיקה בלבד */ }}

/* תמונת-מצב מצומצמת של התור אל הדשבורד (שם, מועד, סטטוס — בלי כתובות ותוכן),
   כדי שהבוט יוכל לענות "מה ממתין ומה יצא". מאומת בסוד של המיילר עצמו. */
const DASH_SNAP_URL = 'https://us-central1-wellnessprojectar.cloudfunctions.net/waTest?action=primeQueueSnap';
function reportQueue_(rows) {
  try {
    const items = [];
    /* 6.11.2026: רק 60 השורות האחרונות דווחו, ולכן תזכורת שתוזמנה ידנית לפני חודשים (שורה ישנה)
       נראתה בענן כ"חסרה" - אזעקת שווא על ורדית עופר, פליקס שופמן ושירלי אלף. עכשיו מדווחת כל
       שורה שמועד השליחה שלה מ-14 הימים האחרונים והלאה, ובנוסף 20 השורות האחרונות (עד 80). */
    const fromMs = Date.now() - 14 * 24 * 3600 * 1000;
    const pick = [];
    for (var i = 1; i < rows.length; i++) {
      var sMs = 0; try { sMs = new Date(normSendAt_(rows[i][1])).getTime() || 0; } catch (e) {}
      if (sMs >= fromMs || i >= rows.length - 20) pick.push(i);
    }
    for (var k = Math.max(0, pick.length - 80); k < pick.length; k++) {
      var r = pick[k];
      var d = {};
      try { d = JSON.parse(rows[r][3]) || {}; } catch (e) {}
      items.push({ row: r + 1, name: d.name || '', phase: d.phase || '',
        sendAt: normSendAt_(rows[r][1]), status: String(rows[r][2] || '').slice(0, 60) });
    }
    UrlFetchApp.fetch(DASH_SNAP_URL, { method: 'post', contentType: 'application/json',
      headers: { 'x-mailer-secret': SECRET },
      payload: JSON.stringify({ version: CODE_VERSION, items: items }), muteHttpExceptions: true });
  } catch (e) { /* דיווח בלבד — כישלון שלו לא נוגע בשליחות */ }
}

function queueSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('QUEUE_SHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('PRIME Mailer Queue');
    props.setProperty('QUEUE_SHEET_ID', ss.getId());
    ss.getSheets()[0].appendRow(['created', 'sendAt', 'status', 'payload']);
  }
  return ss.getSheets()[0];
}

function installTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkScheduled') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkScheduled').timeBased().everyMinutes(15).create();
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
