const NAME = 'হিসাব';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('হিসাব খাতা')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(NAME);
  if (!s) {
    s = ss.insertSheet(NAME);
    s.appendRow(['ID', 'তারিখ', 'ধরন', 'টাকা', 'খাত', 'নোট']);
    s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('@');
    s.getRange('E:F').setNumberFormat('@');
  }
  return s;
}

function getData() {
  const s = sheet_();
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const list = [];
  s.getDataRange().getValues().slice(1).forEach((r, i) => {
    let [id, date, type, amt, cat, note] = r;
    if (date instanceof Date) date = Utilities.formatDate(date, tz, 'yyyy-MM-dd');
    if (!date || !(Number(amt) > 0)) return;
    if (!id) { id = Date.now() + i; s.getRange(i + 2, 1).setValue(id); }
    list.push({ id: Number(id), date: String(date), type: type === 'আয়' ? 'in' : 'out',
      amt: Number(amt), cat: String(cat), note: String(note) });
  });
  const budget = Number(PropertiesService.getDocumentProperties().getProperty('budget')) || 0;
  return { list, budget };
}

function locked_(fn) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { fn(); SpreadsheetApp.flush(); return getData(); }
  finally { lock.releaseLock(); }
}

function write_(entries) {
  if (!entries.length) return;
  const s = sheet_();
  const rows = entries.map(e => [e.id, e.date, e.type === 'in' ? 'আয়' : 'খরচ', e.amt, e.cat, e.note || '']);
  const start = s.getLastRow() + 1;
  s.getRange(start, 2, rows.length, 1).setNumberFormat('@');
  s.getRange(start, 5, rows.length, 2).setNumberFormat('@');
  s.getRange(start, 1, rows.length, 6).setValues(rows);
}

function addEntry(e) { return locked_(() => write_([e])); }

function deleteEntry(id) {
  return locked_(() => {
    const s = sheet_();
    const i = s.getDataRange().getValues().findIndex((r, n) => n > 0 && Number(r[0]) === id);
    if (i > 0) s.deleteRow(i + 1);
  });
}

function setBudget(b) {
  return locked_(() => PropertiesService.getDocumentProperties().setProperty('budget', String(b)));
}

function importData(x) {
  return locked_(() => {
    const have = new Set(getData().list.map(e => e.id));
    write_(x.list.filter(e => !have.has(e.id)));
    if (x.budget) PropertiesService.getDocumentProperties().setProperty('budget', String(x.budget));
  });
}
