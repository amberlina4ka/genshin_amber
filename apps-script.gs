// Вставьте этот код в Google Таблицу: Расширения → Apps Script. Затем «Развернуть» → «Новое развёртывание» →
// тип «Веб-приложение», доступ: «Все». Скопируйте полученную ссылку (заканчивается на /exec).
const SHEET = 'https://script.google.com/macros/s/AKfycbw2hS88ZEr4IYGxMzstTb1hV4OtS7-xzP-JxEc3z9VRAZPDG-Dhaw1CNmspIa9CN4Vo/exec';
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(['Герой', 'Готов', 'Заметка', 'Обновлено']); }
  return s;
}
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1), out = {};
  rows.forEach((r) => { if (r[0]) out[r[0]] = { done: r[1] === true || String(r[1]).toLowerCase() === 'true' || r[1] === 'да', note: String(r[2] || '') }; });
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const s = sheet_(), vals = s.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < vals.length; i++) if (vals[i][0] === d.name) { row = i + 1; break; }
    if (row < 0) row = s.getLastRow() + 1;
    s.getRange(row, 1, 1, 4).setValues([[d.name, !!d.done, d.note || '', new Date()]]);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput('ok');
}
