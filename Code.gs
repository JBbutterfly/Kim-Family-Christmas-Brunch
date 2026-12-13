// Kim Family Christmas Brunch: shared sign-up sheet backend.
// Edit the menu right in the Menu tab: add a row with a dish name and pick a category.
// The diet column holds GF / EF / DF (gluten-, egg-, dairy-free) for the version a family is bringing.
// Leave the id column blank on new rows; the script fills it in.
const SHEET = 'Menu';
const NOTIFY_EMAIL = ''; // optional: your email, to get a note whenever someone claims or adds a dish
const FAMILIES = ['Jeff & Anne', 'Jimi & Lesia', 'Keli & Tyler', 'Brandon & Allison', 'Bennett & Annie'];
const CATS = ['Savory', 'Sweets', 'Drinks'];
const DIETS = ['GF', 'EF', 'DF']; // gluten-free, egg-free, dairy-free
const HEAD = ['id', 'name', 'category', 'note', 'family', 'custom', 'addedBy', 'updated', 'diet'];
const SEED = [
  ['Quiche', 'Savory'], ['Breakfast casserole', 'Savory'], ['Biscuits & gravy', 'Savory'],
  ['Ham', 'Savory'], ['Sausage', 'Savory'], ['Bacon', 'Savory'],
  ['Cinnamon rolls', 'Sweets'], ['Coffee cake', 'Sweets'], ['Muffins', 'Sweets'],
  ['Christmas cookies', 'Sweets'], ['Fruit salad', 'Sweets'], ['Chocolate chip cookies', 'Sweets'], ['Gingerbread cookies', 'Sweets'],
  ['Coffee', 'Drinks'], ['Orange juice', 'Drinks'], ['Mimosa', 'Drinks'], ['Hot chocolate', 'Drinks']
];

// Run any time to re-apply dropdowns and formatting. Keeps all data.
function tidy() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = sheetOrCreate_();
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#9e1b2a').setFontColor('#ffffff');
  const n = sh.getMaxRows() - 1;
  sh.getRange(2, 3, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CATS, true).setAllowInvalid(true).build());
  sh.getRange(2, 5, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FAMILIES, true).setAllowInvalid(false).build());
  if (sh.getLastRow() > 1) sh.getRange(2, 6, sh.getLastRow() - 1, 1).insertCheckboxes();
  sh.getRange(2, 8, n, 1).setNumberFormat('m/d h:mm am/pm');
  sh.setColumnWidth(9, 110);
  sh.getRange(1, 1, sh.getMaxRows(), 1).setFontColor('#999999');
  sh.setColumnWidth(2, 220); sh.setColumnWidth(3, 130); sh.setColumnWidth(4, 220); sh.setColumnWidth(5, 150);
  fillIds_(sh);
}

function sheetOrCreate_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}

// Give any hand-added row (name but no id) an id so the page can use it.
function fillIds_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const r = sh.getRange(2, 1, last - 1, 2).getValues();
  let changed = false;
  r.forEach((row, i) => {
    if (!String(row[0]).trim() && String(row[1]).trim()) { row[0] = 'm' + Date.now() + i; changed = true; }
  });
  if (changed) sh.getRange(2, 1, r.length, 1).setValues(r.map(x => [x[0]]));
}

function normCat_(c) {
  const s = String(c || '').trim().toLowerCase();
  const hit = CATS.find(x => x.toLowerCase() === s);
  return hit || (s ? String(c).trim() : 'Savory');
}

// Accepts an array or text like "GF, DF"; keeps only GF / EF / DF in a fixed order.
function normDiet_(d) {
  const t = (Array.isArray(d) ? d.join(',') : String(d || '')).toUpperCase();
  return DIETS.filter(x => t.indexOf(x) >= 0);
}

function normFam_(f) {
  const s = String(f || '').trim().toLowerCase();
  return FAMILIES.find(x => x.toLowerCase() === s) || '';
}

function read_() {
  const sh = sheetOrCreate_();
  fillIds_(sh);
  const v = sh.getDataRange().getValues();
  return v.slice(1).filter(r => String(r[0]).trim() && String(r[1]).trim()).map(r => ({
    id: String(r[0]).trim(), name: String(r[1]).trim(), category: normCat_(r[2]), note: String(r[3]).trim(),
    family: normFam_(r[4]), custom: r[5] === true || String(r[5]).toUpperCase() === 'TRUE', addedBy: normFam_(r[6]),
    diet: normDiet_(r[8])
  }));
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, items: read_(), cats: CATS }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fam = normFam_(p.family);
    if (!fam) return out_({ ok: false, error: 'family', items: read_(), cats: CATS });
    const sh = sheetOrCreate_();
    fillIds_(sh);
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
    const idx = ids.indexOf(String(p.id || '').trim());
    const row = idx >= 0 ? idx + 2 : 0;
    const now = new Date();
    let msg = '';

    if (p.action === 'claim') {
      if (!row) return out_({ ok: false, error: 'missing', items: read_(), cats: CATS });
      const cur = normFam_(sh.getRange(row, 5).getValue());
      if (cur && cur !== fam) return out_({ ok: false, error: 'taken', items: read_(), cats: CATS });
      const diet = normDiet_(p.diet);
      sh.getRange(row, 5).setValue(fam);
      sh.getRange(row, 8).setValue(now);
      sh.getRange(row, 9).setValue(diet.join(', '));
      msg = fam + ' is bringing ' + sh.getRange(row, 2).getValue() + (diet.length ? ' (' + diet.join(', ') + ')' : '');
    } else if (p.action === 'release') {
      if (row && normFam_(sh.getRange(row, 5).getValue()) === fam) {
        sh.getRange(row, 5).setValue('');
        sh.getRange(row, 8).setValue(now);
        sh.getRange(row, 9).setValue('');
        msg = fam + ' released ' + sh.getRange(row, 2).getValue();
      }
    } else if (p.action === 'add') {
      const name = String(p.name || '').trim().slice(0, 60);
      if (!name) return out_({ ok: false, error: 'name', items: read_(), cats: CATS });
      const cat = CATS.indexOf(p.category) >= 0 ? p.category : 'Savory';
      sh.appendRow(['c' + now.getTime(), name, cat, String(p.note || '').trim().slice(0, 80), fam, true, fam, now, normDiet_(p.diet).join(', ')]);
      msg = fam + ' added ' + name;
    } else if (p.action === 'remove') {
      const v = row ? sh.getRange(row, 1, 1, 9).getValues()[0] : null;
      const isCustom = v && (v[5] === true || String(v[5]).toUpperCase() === 'TRUE');
      if (v && isCustom && normFam_(v[6]) === fam) {
        msg = fam + ' removed ' + v[1];
        sh.deleteRow(row);
      }
    }

    if (msg && NOTIFY_EMAIL) MailApp.sendEmail(NOTIFY_EMAIL, 'Christmas brunch: ' + msg, msg + '.');
    return out_({ ok: true, items: read_(), cats: CATS });
  } finally {
    lock.releaseLock();
  }
}

// DANGER: wipes the Menu tab back to the starter menu and clears every claim.
function startOverClearsAllClaims() {
  const sh = sheetOrCreate_();
  sh.clear();
  const now = new Date();
  const rows = [HEAD].concat(SEED.map((r, i) => ['s' + (i + 1), r[0], r[1], '', '', false, '', now, '']));
  sh.getRange(1, 1, rows.length, HEAD.length).setValues(rows);
  tidy();
}
