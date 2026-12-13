// Kim Family Christmas Brunch: shared sign-up sheet backend.
// 1. Paste this into Extensions > Apps Script in a new Google Sheet.
// 2. Run setup() once (approve the permissions prompt).
// 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
// 4. Copy the web app URL into API_URL in index.html.

const SHEET = 'Menu';
const NOTIFY_EMAIL = ''; // optional: your email, to get a note whenever someone claims or adds a dish
const FAMILIES = ['Jeff & Anne', 'Jimi & Lesia', 'Keli & Tyler', 'Brandon & Allison', 'Bennett & Annie'];
const CATS = ['Eggs & mains', 'Meats', 'Sweet & baked', 'Fruit & sides', 'Drinks', 'Table & extras'];
const HEAD = ['id', 'name', 'category', 'note', 'family', 'custom', 'addedBy', 'updated'];
const SEED = [
  ['Quiche', 'Eggs & mains', 'Spinach & bacon or veggie'],
  ['Breakfast casserole', 'Eggs & mains', 'Sausage, egg & cheese'],
  ['Overnight French toast bake', 'Eggs & mains', ''],
  ['Biscuits & sausage gravy', 'Eggs & mains', ''],
  ['Bacon', 'Meats', ''],
  ['Sausage links', 'Meats', ''],
  ['Glazed ham', 'Meats', 'Brown sugar or honey'],
  ['Cinnamon rolls', 'Sweet & baked', ''],
  ['Coffee cake', 'Sweet & baked', ''],
  ['Muffins', 'Sweet & baked', 'Cranberry orange or blueberry'],
  ['Monkey bread', 'Sweet & baked', ''],
  ['Christmas cookies', 'Sweet & baked', ''],
  ['Fruit salad', 'Fruit & sides', ''],
  ['Hash brown casserole', 'Fruit & sides', ''],
  ['Roasted breakfast potatoes', 'Fruit & sides', ''],
  ['Yogurt parfait bar', 'Fruit & sides', 'Yogurt, granola, berries'],
  ['Coffee', 'Drinks', 'Plus creamer'],
  ['Orange juice', 'Drinks', ''],
  ['Hot cocoa bar', 'Drinks', 'Marshmallows & peppermint'],
  ['Mimosa fixings', 'Drinks', 'Bubbly + juice'],
  ['Plates, cups & napkins', 'Table & extras', ''],
  ['Ice', 'Table & extras', '']
];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  sh.clear();
  const now = new Date();
  const rows = [HEAD].concat(SEED.map((r, i) => ['s' + (i + 1), r[0], r[1], r[2], '', false, '', now]));
  sh.getRange(1, 1, rows.length, HEAD.length).setValues(rows);
  sh.setFrozenRows(1);
}

function sheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET); }

function read_() {
  const v = sheet_().getDataRange().getValues();
  return v.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), name: String(r[1]), category: String(r[2]), note: String(r[3]),
    family: String(r[4]), custom: r[5] === true || r[5] === 'TRUE', addedBy: String(r[6])
  }));
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, items: read_() }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse(e.postData.contents || '{}');
    if (FAMILIES.indexOf(p.family) < 0) return out_({ ok: false, error: 'family', items: read_() });
    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
    const row = ids.indexOf(String(p.id)) + 1; // sheet row number, 0 if not found
    const now = new Date();
    let msg = '';

    if (p.action === 'claim') {
      if (!row) return out_({ ok: false, error: 'missing', items: read_() });
      const cur = String(sh.getRange(row, 5).getValue());
      if (cur && cur !== p.family) return out_({ ok: false, error: 'taken', items: read_() });
      sh.getRange(row, 5).setValue(p.family);
      sh.getRange(row, 8).setValue(now);
      msg = p.family + ' is bringing ' + sh.getRange(row, 2).getValue();
    } else if (p.action === 'release') {
      if (row && String(sh.getRange(row, 5).getValue()) === p.family) {
        sh.getRange(row, 5).setValue('');
        sh.getRange(row, 8).setValue(now);
        msg = p.family + ' released ' + sh.getRange(row, 2).getValue();
      }
    } else if (p.action === 'add') {
      const name = String(p.name || '').trim().slice(0, 60);
      if (!name) return out_({ ok: false, error: 'name', items: read_() });
      const cat = CATS.indexOf(p.category) >= 0 ? p.category : 'Table & extras';
      sh.appendRow(['c' + now.getTime(), name, cat, String(p.note || '').slice(0, 80), p.family, true, p.family, now]);
      msg = p.family + ' added ' + name;
    } else if (p.action === 'remove') {
      if (row && sh.getRange(row, 6).getValue() === true && String(sh.getRange(row, 7).getValue()) === p.family) {
        msg = p.family + ' removed ' + sh.getRange(row, 2).getValue();
        sh.deleteRow(row);
      }
    }

    if (msg && NOTIFY_EMAIL) MailApp.sendEmail(NOTIFY_EMAIL, 'Christmas brunch: ' + msg, msg + '.');
    return out_({ ok: true, items: read_() });
  } finally {
    lock.releaseLock();
  }
}
