// שמירת תוצאות ההדרכה למדפסת בגיליון.
// מדביקים ב: Extensions > Apps Script, ואז Deploy > New deployment > Web app
const TAB = 'תוצאות';
const HEAD = ['תאריך', 'שם', 'ציון', 'מתוך', 'קטעים עם טעות', 'מזהה'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB, 0);
    sh.setRightToLeft(true);
    sh.appendRow(HEAD);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#0b4f7c').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.hideColumns(6);
  }
  return sh;
}

// טקסט רגיל בלבד, כדי שאף אחד לא יכניס נוסחה דרך שדה השם
function text_(v, max) {
  const s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const d = JSON.parse(e.postData.contents);
    const name = text_(d.name, 60), id = text_(d.id, 40);
    const score = Number(d.score), total = Number(d.total);
    if (!name || !id || !(total > 0 && total <= 50) || !(score >= 0 && score <= total)) return reply_({ ok: false });
    const sh = sheet_(), last = sh.getLastRow();
    if (last > 1 && sh.getRange(2, 6, last - 1, 1).createTextFinder(id).matchEntireCell(true).findNext()) return reply_({ ok: true });
    const missed = Array.isArray(d.missed) ? text_(d.missed.slice(0, 50).join(', '), 300) : '';
    sh.appendRow([new Date(), name, score, total, missed, id]);
    return reply_({ ok: true });
  } catch (err) {
    return reply_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// פתיחת הכתובת בדפדפן מראה רק שהחיבור עובד, בלי שמות
function doGet() {
  return ContentService.createTextOutput('OK');
}
