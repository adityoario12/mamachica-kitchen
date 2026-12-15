/**
 * =====================================================================
 *  OrderForm_Submit.gs  -  MaMaChiCa Kitchen · Student Catering Dashboard
 *
 *  SETUP (once, as the file owner)
 *   1. Extensions > Apps Script > new file OrderForm_Submit.gs > paste this > Save.
 *   2. Select  installFormTrigger  in the function list > Run > approve permissions.
 *   That's all. Do NOT add another onOpen() - this file creates the "Catering"
 *   menu through an installable trigger, so it never clashes with Canvas_Mode.gs.
 *
 *  WHAT IT DOES
 *   - Order Form: tick SUBMIT (C28) and the order is written to Orders and
 *     Master Data. Fields reset afterwards and a result message appears in D28.
 *   - Picking an existing student name (C7) auto-fills the rest of the form.
 *   - Active week / Day pickers on Dashboard, Orders and Ingredients stay in sync.
 *   - Catering menu > "Copy a week of orders to upcoming weeks".
 *   - Anyone with edit access can submit: the handler runs as an installable
 *     trigger with the owner's permissions; one submission at a time.
 *
 *  NOT TESTED YET: written without access to a live Apps Script runtime.
 *  Try it with a dummy student first and delete that student's rows afterwards.
 * =====================================================================
 */

// ---------- sheet map (matches workbook v1) ----------
const OF = { sheet: 'Order Form', name: 'C7', status: 'C8', school: 'C9', cls: 'C10', cutlery: 'C11',
             special: 'C12', deliver: 'C13', address: 'C14', phone: 'C15', note: 'C16', start: 'C17',
             repeat: 'F17', snack: 'D19:H19', lunch: 'D20:H20', payment: 'C21', submit: 'C28', message: 'D28' };
const MD = { sheet: 'Master Data', first: 7, last: 156,
             name: 2, status: 3, school: 4, cls: 5, special: 6, cutlery: 7, deliver: 8, address: 9, phone: 10, note: 11, joined: 18,
             xFirst: 20, xCells: 9 };                       // T..AB: 3 x (extra name, price, days text); AC = total extras (formula)
const OD = { sheet: 'Orders', first: 7, last: 1006,
             week: 1, name: 2, status: 3, note: 7, meals: 8, payment: 24,        // meals = H..Q (10 cells)
             xFirst: 59, xCells: 21,
             cut: 58 };                                 // BF: cutlery for this week only (Yes / No; blank = follow Master Data)                  // BG..CA: 3 x (extra name, price per portion, Mon..Fri ticks); CB..CE are formulas
const WEEKS = { sheet: 'Settings', range: 'C23:C75' };
const PICKERS = { week: [['Dashboard', 'B7'], ['Orders', 'B3'], ['Ingredients', 'B3']],
                  day:  [['Dashboard', 'D7'], ['Orders', 'E3'], ['Ingredients', 'E3']] };

// ---------- installation ----------
function installFormTrigger() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const h = t.getHandlerFunction();
    if (h === 'onCateringEdit' || h === 'cateringMenu') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onCateringEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('cateringMenu').forSpreadsheet(ss).onOpen().create();
  cateringMenu();
  ss.toast('Order Form is ready. Tick SUBMIT to try it.', 'Catering', 6);
}

function cateringMenu() {
  SpreadsheetApp.getUi().createMenu('Catering')
    .addItem('Copy a week of orders to upcoming weeks', 'copyWeekToUpcoming')
    .addToUi();
}

// ---------- the one edit handler (installable trigger) ----------
function onCateringEdit(e) {
  if (!e || !e.range) return;
  wb_cacheClear_();                                  // a person changed the sheet: the web page must not show the cached copy
  const sh = e.range.getSheet(), name = sh.getName(), row = e.range.getRow(), col = e.range.getColumn();
  if (name === OF.sheet) {
    if (a1_(OF.submit) && row === a1_(OF.submit).row && col === a1_(OF.submit).col) {
      if (e.range.getValue() === true) submitOrderForm_();
    } else if (row === a1_(OF.name).row && col === a1_(OF.name).col) {
      autofillFromMaster_(sh);
    }
    return;
  }
  syncPickers_(e, name, row, col);
}

function a1_(a1) {
  const m = /^([A-Z]+)(\d+)$/.exec(a1);
  if (!m) return null;
  let c = 0; for (let i = 0; i < m[1].length; i++) c = c * 26 + (m[1].charCodeAt(i) - 64);
  return { row: parseInt(m[2], 10), col: c };
}

// ---------- Active week / Day pickers kept in sync ----------
function syncPickers_(e, sheetName, row, col) {
  const ss = SpreadsheetApp.getActive();
  ['week', 'day'].forEach(function (kind) {
    const list = PICKERS[kind];
    const hit = list.some(function (p) { const a = a1_(p[1]); return p[0] === sheetName && a.row === row && a.col === col; });
    if (!hit) return;
    const val = e.range.getValue();
    list.forEach(function (p) {
      const a = a1_(p[1]);
      if (p[0] === sheetName && a.row === row && a.col === col) return;
      const s = ss.getSheetByName(p[0]);
      if (s) s.getRange(p[1]).setValue(val);
    });
  });
}

// ---------- SUBMIT ----------
function submitOrderForm_() {
  const ss = SpreadsheetApp.getActive();
  const f = ss.getSheetByName(OF.sheet);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    f.getRange(OF.submit).setValue(false);
    message_(f, '⏳ Another order is being saved. Tick SUBMIT again in a few seconds.', true);
    return;
  }
  try {
    const r = readForm_(f);
    const res = saveOrder_(ss, r);
    if (res.error) { f.getRange(OF.submit).setValue(false); message_(f, '✖ ' + res.error, true); return; }
    resetForm_(f);
    message_(f, '✔ Saved ' + res.name + ': ' + res.n + ' week(s) from ' + ymd_(ss, r.start) + (res.isNew ? ' (new student)' : ''), false);
  } catch (err) {
    f.getRange(OF.submit).setValue(false);
    message_(f, '✖ Not saved: ' + err.message, true);
  } finally {
    lock.releaseLock();
  }
}

/**
 * The one save routine, shared by the Order Form tab and the web page (WebApp.gs).
 * Caller must hold the script lock. Returns { error } or { n, isNew, name }.
 * r = { name, status, school, cls, cutlery, special, deliver, address, phone, note,
 *       start (Date), repeat, payment, snack[5] booleans, lunch[5] booleans,
 *       extras (optional, from xo_norm_: 3 x { name, price, days[5] }; undefined = leave extras as they are) }
 */
function saveOrder_(ss, r) {
  // Settings weeks and the student's Master Data row are looked up once and shared by every step below.
  const all = allWeeks_(ss), md = ss.getSheetByName(MD.sheet), mdRow = findMasterRow_(md, r.name);
  const problem = validate_(ss, r, all, md, mdRow);
  if (problem) return { error: problem };
  const weeks = weeksFor_(ss, r.start, r.repeat, all);
  const isNew = upsertMaster_(ss, r, md, mdRow);
  const n = upsertOrders_(ss, r, weeks);
  SpreadsheetApp.flush();
  wb_cacheClear_();
  return { n: n, isNew: isNew, name: r.name };
}

function readForm_(f) {
  const val = function (a) { return f.getRange(a).getValue(); };
  const txt = function (a) { return String(f.getRange(a).getDisplayValue() || '').trim(); };
  return {
    name: txt(OF.name), status: txt(OF.status), school: txt(OF.school), cls: txt(OF.cls), cutlery: txt(OF.cutlery),
    special: txt(OF.special), deliver: txt(OF.deliver), address: txt(OF.address), phone: txt(OF.phone),
    note: txt(OF.note), start: val(OF.start), repeat: txt(OF.repeat), payment: txt(OF.payment),
    snack: f.getRange(OF.snack).getValues()[0].map(function (v) { return v === true; }),
    lunch: f.getRange(OF.lunch).getValues()[0].map(function (v) { return v === true; })
  };
}

function validate_(ss, r, allWeeks, md, mdRow) {
  if (!r.name) return 'Enter the student name.';
  if (r.status !== 'Joining' && r.status !== 'Not joining') return 'Pick a Status (Joining / Not joining).';
  if (!(r.start instanceof Date)) return 'Pick the start week.';
  if (!r.repeat) return 'Pick how many weeks to repeat.';
  const weeks = allWeeks || allWeeks_(ss);
  const key = ymd_(ss, r.start);
  if (!weeks.some(function (w) { return ymd_(ss, w) === key; })) return 'That start week is not in Settings > weekly setup.';
  md = md || ss.getSheetByName(MD.sheet);
  const row = mdRow === undefined ? findMasterRow_(md, r.name) : mdRow;
  if (!row && (!r.school || !r.cls)) return 'New student: School and Class are required.';
  const hasExtra = (r.extras || []).some(function (e) { return e.name; });
  if (r.status === 'Joining' && !hasExtra && !r.snack.concat(r.lunch).some(Boolean)) return 'Joining student: tick at least one Snack, Lunch or Extra Order day.';
  if (r.deliver === 'Home') {
    const existing = row ? String(md.getRange(row, MD.address).getValue() || '').trim() : '';
    if (!r.address && !existing) return 'Deliver to = Home needs a home address.';
  }
  return '';
}

// ---------- Master Data ----------
function findMasterRow_(md, name) {
  const target = String(name).trim().toLowerCase();
  const vals = md.getRange(MD.first, MD.name, MD.last - MD.first + 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim().toLowerCase() === target) return MD.first + i;
  return 0;
}

function upsertMaster_(ss, r, md, knownRow) {
  md = md || ss.getSheetByName(MD.sheet);
  let row = knownRow === undefined ? findMasterRow_(md, r.name) : knownRow;
  const isNew = !row;
  if (isNew) {
    const vals = md.getRange(MD.first, MD.name, MD.last - MD.first + 1, 1).getValues();
    for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === '') { row = MD.first + i; break; }
    if (!row) throw new Error('Master Data is full (150 students).');
  }
  // One read of B..R and one write of B..K instead of a call per field. Only the input columns B..K are written.
  const cur = md.getRange(row, MD.name, 1, MD.joined - MD.name + 1).getValues()[0];      // B..R
  const at = function (col) { return col - MD.name; };
  if (isNew) cur[at(MD.name)] = r.name;
  else r.name = String(cur[at(MD.name)]).trim();                         // keep the stored spelling
  cur[at(MD.status)] = r.status;                                         // status is always updated
  const setIf = function (col, v) { if (v !== '' && v !== null && v !== undefined) cur[at(col)] = v; };
  setIf(MD.school, r.school); setIf(MD.cls, r.cls); setIf(MD.special, r.special); setIf(MD.cutlery, r.cutlery);
  setIf(MD.deliver, r.deliver || (isNew ? 'School' : ''));
  setIf(MD.address, r.address); setIf(MD.note, r.note);
  if (r.phone) { md.getRange(row, MD.phone).setNumberFormat('@'); cur[at(MD.phone)] = r.phone; }   // text keeps the leading 0
  md.getRange(row, MD.name, 1, MD.note - MD.name + 1).setValues([cur.slice(0, MD.note - MD.name + 1)]);
  if (r.status === 'Joining' && cur[at(MD.joined)] === '') md.getRange(row, MD.joined).setValue(r.start);
  if (r.status === 'Joining' && r.extras) xo_writeStanding_(md, row, r.extras);      // the student's latest extra orders
  return isNew;
}

// ---------- Orders ----------
function allWeeks_(ss) {
  return ss.getSheetByName(WEEKS.sheet).getRange(WEEKS.range).getValues()
    .map(function (v) { return v[0]; }).filter(function (v) { return v instanceof Date; });
}

function weeksFor_(ss, start, repeat, allWeeks) {
  const startKey = ymd_(ss, start);
  const upcoming = (allWeeks || allWeeks_(ss)).filter(function (w) { return ymd_(ss, w) >= startKey; });
  if (repeat === 'All upcoming weeks') return upcoming;
  const n = parseInt(repeat, 10);
  return upcoming.slice(0, isNaN(n) ? 1 : n);
}

function upsertOrders_(ss, r, weeks) {
  const od = ss.getSheetByName(OD.sheet);
  const total = OD.last - OD.first + 1;
  const ab = od.getRange(OD.first, 1, total, 2).getValues();
  const index = {}, empty = [];
  ab.forEach(function (row, i) {
    const nm = String(row[1]).trim().toLowerCase();
    if (nm && row[0] instanceof Date) index[ymd_(ss, row[0]) + '|' + nm] = OD.first + i;
    else if (!nm) empty.push(OD.first + i);
  });
  const joining = r.status === 'Joining';
  const ticks = joining ? r.snack.concat(r.lunch) : new Array(10).fill(false);
  const xo = r.extras ? (joining ? xo_cells_(r.extras) : xo_cells_([])) : null;
  const targets = weeks.map(function (w) {
    const key = ymd_(ss, w) + '|' + r.name.toLowerCase();
    let row = index[key], created = false;
    if (!row) { row = empty.shift(); created = true; }
    if (!row) throw new Error('Orders is full (1,000 rows).');
    return { row: row, w: w, created: created };
  }).sort(function (a, b) { return a.row - b.row; });

  // Write each run of neighbouring rows with a few block writes (A:C, G:Q, X, BG:CA) instead of 3-6 calls per week.
  // Only input columns are written; D:F, R:W and the formula columns are never touched.
  if (!targets.length) return 0;
  const lo = targets[0].row, span = targets[targets.length - 1].row - lo + 1;
  const notes = od.getRange(lo, OD.note, span, 1).getValues();                    // G (kept when no new note)
  const pays = od.getRange(lo, OD.payment, span, 1).getValues();                  // X (kept for existing rows)
  let i = 0;
  while (i < targets.length) {
    let j = i; while (j + 1 < targets.length && targets[j + 1].row === targets[j].row + 1) j++;
    const run = targets.slice(i, j + 1), top = run[0].row, n = run.length;
    od.getRange(top, OD.week, n, 3).setValues(run.map(function (t) { return [t.w, r.name, r.status]; }));
    od.getRange(top, OD.note, n, 11).setValues(run.map(function (t) { return [r.note ? r.note : notes[t.row - lo][0]].concat(ticks); }));
    od.getRange(top, OD.payment, n, 1).setValues(run.map(function (t) {
      return [!joining ? '' : r.payment ? r.payment : t.created ? 'Unpaid' : pays[t.row - lo][0]];
    }));
    if (xo) od.getRange(top, OD.xFirst, n, OD.xCells).setValues(run.map(function () { return xo; }));
    i = j + 1;
  }
  const written = targets.length;
  return written;
}

// ---------- Extra Orders (3 free-text items per order: name, price per portion, Mon-Fri ticks) ----------
/** Page payload -> exactly 3 clean items { name, price ('' or number), days[5] }. Throws a readable message when something is off. */
function xo_norm_(raw) {
  const out = [];
  for (let i = 0; i < 3; i++) {
    const e = (Array.isArray(raw) && raw[i]) || {};
    const name = String(e.name === null || e.name === undefined ? '' : e.name).replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[=+\-@\s]+/, '').slice(0, 40);
    const digits = String(e.price === null || e.price === undefined ? '' : e.price).replace(/[^0-9]/g, '');
    const price = digits === '' ? '' : Number(digits);
    const days = Array.isArray(e.days) && e.days.length === 5 ? e.days.map(function (v) { return v === true; }) : [false, false, false, false, false];
    const label = 'Extra Order ' + (i + 1) + (name ? ' (' + name + ')' : '');
    if (name === '' && price === '' && !days.some(Boolean)) { out.push({ name: '', price: '', days: [false, false, false, false, false] }); continue; }
    if (name === '') throw new Error(label + ': type the item name.');
    if (price === '') throw new Error(label + ': type the price per portion.');
    if (price > 10000000) throw new Error(label + ': the price looks too high.');
    if (!days.some(Boolean)) throw new Error(label + ': tick at least one day.');
    out.push({ name: name, price: price, days: days });
  }
  return out;
}
/** 21 cells for Orders BG..CA. extras may be [] (= all three slots empty). */
function xo_cells_(extras) {
  const cells = [];
  for (let i = 0; i < 3; i++) {
    const e = (extras && extras[i]) || { name: '', price: '', days: [false, false, false, false, false] };
    cells.push(e.name || '', e.name && e.price !== '' ? e.price : '');
    for (let d = 0; d < 5; d++) cells.push(e.name ? e.days[d] === true : false);
  }
  return cells;
}
const XO_DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
/** The student's latest extra orders on Master Data T..AB (name, price, "Mon, Wed" x 3). */
function xo_writeStanding_(md, row, extras) {
  const cells = [];
  for (let i = 0; i < 3; i++) {
    const e = (extras && extras[i]) || { name: '', price: '', days: [] };
    cells.push(e.name || '', e.name && e.price !== '' ? e.price : '',
      e.name ? XO_DAYS.filter(function (n, d) { return e.days[d] === true; }).join(', ') : '');
  }
  md.getRange(row, MD.xFirst, 1, MD.xCells).setValues([cells]);
}

// ---------- form helpers ----------
function resetForm_(f) {
  ['C7', 'C8', 'C9', 'C10', 'C11', 'C12', 'C13', 'C14', 'C15', 'C16', 'C17', 'F17', 'C21'].forEach(function (a) {
    f.getRange(a).clearContent();
  });
  f.getRange('D19:H20').setValue(true);
  f.getRange(OF.submit).setValue(false);
}

function message_(f, text, isError) {
  const c = f.getRange(OF.message);
  c.setValue(text).setFontColor(isError ? '#991B1B' : '#166534');
}

function autofillFromMaster_(f) {
  const name = String(f.getRange(OF.name).getValue() || '').trim();
  if (!name) return;
  const md = SpreadsheetApp.getActive().getSheetByName(MD.sheet);
  const row = findMasterRow_(md, name);
  if (!row) return;
  const v = md.getRange(row, 1, 1, MD.joined).getValues()[0];
  f.getRange(OF.school).setValue(v[MD.school - 1]);
  f.getRange(OF.cls).setValue(v[MD.cls - 1]);
  f.getRange(OF.special).setValue(v[MD.special - 1]);
  f.getRange(OF.cutlery).setValue(v[MD.cutlery - 1]);
  f.getRange(OF.deliver).setValue(v[MD.deliver - 1]);
  f.getRange(OF.address).setValue(v[MD.address - 1]);
  f.getRange(OF.phone).setNumberFormat('@').setValue(String(md.getRange(row, MD.phone).getDisplayValue() || ''));
}

// Date -> 'yyyy-MM-dd' in the sheet's time zone. The time zone is looked up once per run and each date is formatted once:
// the login bundle formats well over a thousand dates, and asking the spreadsheet for its time zone every time was the
// main cause of the slow PIN login (one round trip to the Sheets service per date).
var YMD_ = { tz: null, memo: {} };
function ymd_(ss, d) {
  if (YMD_.tz === null) YMD_.tz = ss.getSpreadsheetTimeZone();
  const k = d.getTime();
  return YMD_.memo[k] || (YMD_.memo[k] = Utilities.formatDate(d, YMD_.tz, 'yyyy-MM-dd'));
}

// ---------- Catering menu: copy a week of orders to upcoming weeks ----------
function copyWeekToUpcoming() {
  const ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Copy orders — source week', 'Monday of the week to copy (yyyy-mm-dd), e.g. 2026-08-31', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const b = ui.prompt('Copy orders — how many upcoming weeks?', 'Number from 1 to 52', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  const srcKey = a.getResponseText().trim(), n = parseInt(b.getResponseText(), 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(srcKey) || isNaN(n) || n < 1 || n > 52) { ui.alert('Enter the date as yyyy-mm-dd and a number from 1 to 52.'); return; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) { ui.alert('Another change is in progress. Try again in a few seconds.'); return; }
  try {
    const targets = allWeeks_(ss).filter(function (w) { return ymd_(ss, w) > srcKey; }).slice(0, n);
    if (!targets.length) { ui.alert('No later weeks found in Settings.'); return; }
    const od = ss.getSheetByName(OD.sheet), total = OD.last - OD.first + 1;
    const data = od.getRange(OD.first, 1, total, 17).getValues();              // A..Q
    const xdata = od.getRange(OD.first, OD.xFirst, total, OD.xCells).getValues();   // extra orders
    const existing = {}, empty = [], source = [];
    data.forEach(function (row, i) {
      const nm = String(row[1]).trim().toLowerCase();
      if (nm && row[0] instanceof Date) {
        const k = ymd_(ss, row[0]);
        existing[k + '|' + nm] = true;
        if (k === srcKey) { row.xo = xdata[i]; source.push(row); }
      } else if (!nm) empty.push(OD.first + i);
    });
    if (!source.length) { ui.alert('No orders found for ' + srcKey + '.'); return; }
    let made = 0;
    targets.forEach(function (w) {
      source.forEach(function (row) {
        const nm = String(row[1]).trim().toLowerCase();
        if (existing[ymd_(ss, w) + '|' + nm]) return;
        const target = empty.shift();
        if (!target) throw new Error('Orders is full (1,000 rows).');
        od.getRange(target, 1, 1, 3).setValues([[w, row[1], row[2]]]);
        od.getRange(target, OD.note).setValue(row[6]);
        od.getRange(target, OD.meals, 1, 10).setValues([row.slice(7, 17)]);
        if (row[2] === 'Joining') od.getRange(target, OD.payment).setValue('Unpaid');
        if (row.xo) od.getRange(target, OD.xFirst, 1, OD.xCells).setValues([row.xo]);
        made++;
      });
    });
    SpreadsheetApp.flush();
    ui.alert('Done: ' + made + ' order rows created for ' + targets.length + ' week(s). New rows start as Unpaid.');
  } catch (err) {
    ui.alert('Not finished: ' + err.message);
  } finally {
    wb_cacheClear_();
    lock.releaseLock();
  }
}
