/**
 * סנכרון שיחות מהטלפון ל-CRM נהגי בדרכו
 *
 * IFTTT מוסיף שורה לגיליון "crm-calls" בכל פעם ששיחה יוצאת מסתיימת:
 *   עמודה A = מתי התחילה השיחה, B = המספר, C = משך השיחה
 * הסקריפט רץ כל דקה, וממיר כל שורה חדשה לקובץ call-<זמן>-<טלפון>.txt
 * בתיקייה "CRM שיחות" בדרייב. ה-CRM קולט את הקבצים האלה לבד.
 *
 * שיחה של פחות מ-MIN_SECONDS שניות נרשמת "לא ענה".
 */
var SHEET_NAME = 'crm-calls';
var FOLDER_NAME = 'CRM שיחות';
var MIN_SECONDS = 15;

/** מריצים פעם אחת: מתקין הפעלה אוטומטית כל דקה */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processCalls') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processCalls').timeBased().everyMinutes(1).create();
  processCalls();
}

function processCalls() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var folder = getFolder_();
    var files = DriveApp.getFilesByName(SHEET_NAME);
    while (files.hasNext()) {
      var file = files.next();
      if (file.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
      var key = 'done_' + file.getId();
      var done = Number(props.getProperty(key) || 0);
      var sheet = SpreadsheetApp.open(file).getSheets()[0];
      var last = sheet.getLastRow();
      if (last <= done) continue;
      var rows = sheet.getRange(done + 1, 1, last - done, 3).getDisplayValues();
      rows.forEach(function (r) { writeCall_(folder, r[0], r[1], r[2]); });
      props.setProperty(key, String(last));
    }
  } finally {
    lock.releaseLock();
  }
}

function writeCall_(folder, when, number, length) {
  var phone = normPhone_(number);
  if (!phone) return; // לא נייד ישראלי - מדלגים
  var at = parseWhen_(when);
  var secs = parseSeconds_(length);
  var answered = secs >= MIN_SECONDS;
  var rec = {
    id: 'ph-' + at + '-' + phone,
    src: 'phone',
    phone: phone,
    at: at,
    outcome: answered ? 'answered' : 'no_answer',
    seconds: secs,
    summary: 'חיוג מהטלפון · ' + secs + ' שניות' + (answered ? '' : ' (פחות מ-' + MIN_SECONDS + ' שניות, נרשם "לא ענה")')
  };
  var name = 'call-' + at + '-' + phone + '.txt';
  if (folder.getFilesByName(name).hasNext()) return;
  var bytes = Utilities.newBlob(JSON.stringify(rec)).getBytes();
  var hex = bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
  folder.createFile(name, 'BEDARKO-CALL-V2\n' + hex + '\nEND', MimeType.PLAIN_TEXT);
}

function normPhone_(raw) {
  var p = String(raw || '').replace(/\D/g, '');
  if (/^9725\d{8}$/.test(p)) p = '0' + p.slice(3);
  if (/^5\d{8}$/.test(p)) p = '0' + p;
  return /^05\d{8}$/.test(p) ? p : null;
}

function parseSeconds_(v) {
  var s = String(v || '').trim();
  if (/^\d+$/.test(s)) return Number(s);
  if (/^\d+(:\d+){1,2}$/.test(s)) return s.split(':').reduce(function (a, x) { return a * 60 + Number(x); }, 0);
  var m = s.match(/(\d+)\s*(?:h|hour)/i), sec = 0;
  if (m) sec += 3600 * m[1];
  m = s.match(/(\d+)\s*(?:m|min)/i); if (m) sec += 60 * m[1];
  m = s.match(/(\d+)\s*(?:s|sec)/i); if (m) sec += Number(m[1]);
  return sec;
}

function parseWhen_(v) {
  var s = String(v || '').replace(' at ', ' ').replace(/(\d)(AM|PM)$/i, '$1 $2');
  var t = Date.parse(s);
  return isNaN(t) ? Date.now() : t;
}

function getFolder_() {
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
