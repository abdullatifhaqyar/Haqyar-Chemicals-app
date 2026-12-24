// Paste this into Extensions > Apps Script of your Google Sheet.
// 1) Change the password below. 2) Deploy > New deployment > Web app.
const APP_KEY = 'CHANGE-ME';

// Only input columns are listed. Formula columns are never written.
const TABS = {
  sale:     { sheet: 'فروشات',       cols: 'B C D E G H I L M N O T U V W X', used: 'G I', guard: 'A' },
  purchase: { sheet: 'خریداری',       cols: 'B C D E G H I J K L M R S T U V', used: 'G I', guard: 'A' },
  expense:  { sheet: 'مصارف',        cols: 'A B C D F G H I K L M',           used: 'F G H I', guard: 'E' },
  transfer: { sheet: 'د پیسو لیږد',  cols: 'A B C D E F G H I',               used: 'D F H', guard: null }
};

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (APP_KEY === 'CHANGE-ME') return out({ ok: false, error: 'Set APP_KEY in Code.gs first' });
    if (req.key !== APP_KEY) return out({ ok: false, error: 'Wrong password' });
    if (req.action === 'lists') return out({ ok: true, lists: getLists() });
    if (req.action === 'add') return out(addEntry(req.entry));
    return out({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out({ ok: false, error: String(err.message || err) });
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function colNum(letter) { return letter.charCodeAt(0) - 64; }

function getLists() {
  const ss = SpreadsheetApp.getActive();
  const look = ss.getSheetByName('Lookups');
  const read = a1 => [...new Set(look.getRange(a1).getDisplayValues()
    .map(r => r[0].trim()).filter(String))];
  const rate = ss.getSheetByName('د ډالر نرخ').getRange('F2').getValue();
  return {
    items: read('B3:B1000'), saleNames: read('G3:G1000'),
    buyNames: read('J3:J1000'), categories: read('D3:D1000'), rate: rate
  };
}

function addEntry(entry) {
  const tab = TABS[entry && entry.type];
  if (!tab || !entry.id) return { ok: false, error: 'Bad entry' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    let log = ss.getSheetByName('AppLog');
    if (!log) { log = ss.insertSheet('AppLog'); log.hideSheet(); }

    // The same entry sent twice (bad internet) is saved only once.
    if (log.getRange('A:A').createTextFinder(entry.id).matchEntireCell(true).findNext()) {
      return { ok: true, duplicate: true };
    }

    const sh = ss.getSheetByName(tab.sheet);
    const max = sh.getMaxRows();
    const data = sh.getRange(1, 1, max, 26 > sh.getMaxColumns() ? sh.getMaxColumns() : 26).getValues();
    let last = 3;
    tab.used.split(' ').forEach(c => {
      for (let r = max; r > last; r--) {
        if (data[r - 1][colNum(c) - 1] !== '') { last = r; break; }
      }
    });
    const row = last + 1;
    if (row > max || (tab.guard && !sh.getRange(tab.guard + row).getFormula())) {
      return { ok: false, error: 'No prepared empty row left in this tab. Copy the formulas down.' };
    }

    tab.cols.split(' ').forEach(c => {
      let v = entry.data[c];
      if (v === undefined || v === null || v === '') return;
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) v = "'" + v;
      sh.getRange(c + row).setValue(v);
    });
    log.appendRow([entry.id, new Date(), tab.sheet, row]);
    SpreadsheetApp.flush();
    return { ok: true, row: row };
  } finally {
    lock.releaseLock();
  }
}
