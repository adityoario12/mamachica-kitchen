/**
 * =====================================================================
 *  WebApp.gs  -  MaMaChiCa Kitchen · the whole dashboard as a web page
 *
 *  Files in the Apps Script project (all in the same project):
 *    OrderForm_Submit.gs  shared save routine + sheet maps (OF / MD / OD)
 *    WebApp.gs            this file: page, PIN, order submit
 *    WebData.gs           wa_bundle: reads every tab for the page
 *    WebEdit.gs           edit calls: Orders, Master Data, Ingredients, Settings
 *    Index.html           the page (one HTML file named exactly  Index)
 *
 *  SETUP (once, as the file owner - the Guide page inside the web app repeats this)
 *   1. Extensions > Apps Script. Add WebApp.gs, WebData.gs, WebEdit.gs and one
 *      HTML file named exactly  Index  (paste Index.html into it). Save.
 *   2. Project Settings (gear) > Script properties > Add script property:
 *          ADMIN_PIN   =   a PIN of 6+ digits that only the admin knows
 *   3. Run  wa_selfTest  once (approve permissions) - it prints a checklist.
 *   4. Deploy > New deployment > type "Web app":
 *          Execute as:        Me
 *          Who has access:    Anyone   (the PIN is what protects the page)
 *      Copy the Web app URL and give it to the admin.
 *   After any later code change: Deploy > Manage deployments > edit (pencil) >
 *   Version "New version" > Deploy. The URL stays the same.
 *
 *  SECURITY MODEL
 *   - The page runs as you, so every call must carry the right ADMIN_PIN.
 *   - 5 wrong PINs lock the page for 15 minutes (for everyone, not per person).
 *   - Nothing is readable or writable without the PIN: no page, student name or
 *     amount is sent before a correct PIN.
 *   - Texts are cleaned before they are written, so a typed "=..." can never
 *     become a formula in your sheet.
 *
 *  NOT TESTED IN A LIVE APPS SCRIPT RUNTIME: logic was tested in a mock;
 *  try it with a dummy student first and delete that student's rows afterwards.
 * =====================================================================
 */

const WA = {
  title: 'MaMaChiCa Kitchen · Dashboard',
  settings: 'Settings',
  schools: { first: 8, last: 11 },           // Settings B8:F11  (name, snack, lunch, snack cost, lunch cost)
  pay: { first: 23, last: 26, col: 12, greeting: 'L29', thanks: 'L32', maxPara: 600 },   // Settings L23:N26 accounts, L29 greeting, L32 thank-you
  weeks: { first: 23, last: 75 },            // Settings B23:J75 (batch, Monday, Friday, due, labour, gasoline, utilities, other, total)
  logo: 'L35',                               // Settings L35: the logo (a small square picture stored as text, set from Settings > General)
  payment: 'M8:M10', repeat: 'W8:W13',       // Settings dropdown lists
  maxFails: 5, lockSeconds: 900,
  maxText: 300
};

// ---------- the page ----------
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'ping') return json_({ result: 'ok' });   // used by the Vercel site's connection check
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(WA.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- public calls used by the page (names must NOT end with "_") ----------

/** Business name + logo for the PIN screen. No PIN needed: it holds nothing private. */
function wa_publicInfo() {
  const st = SpreadsheetApp.getActive().getSheetByName(WA.settings);
  const logo = String(st.getRange(WA.logo).getValue() || '');
  return { biz: String(st.getRange('C15').getValue() || '').trim() || 'MaMaChiCa Kitchen', logo: /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(logo) ? logo : '' };
}

/** Saves one order (and the student's details) - same rules as the Order Form tab. */
/** opts.lite = true (the web page): answer as soon as the order is written, without re-reading the whole sheet;
 *  the page then reloads its data in the background. ms = where the time went, for checking speed. */
function wa_submit(pin, p, opts) {
  const t0 = new Date().getTime(), lite = !!(opts && opts.lite === true);
  return wa_guard_(pin, function (ss) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return { ok: false, error: 'Another order is being saved. Try again in a few seconds.' };
    const t1 = new Date().getTime();
    let out;
    try {
      const r = wa_record_(ss, p || {});
      if (r.error) return { ok: false, error: r.error };
      const res = saveOrder_(ss, r.rec);
      if (res.error) return { ok: false, error: res.error };
      out = { ok: true, name: res.name, weeks: res.n, isNew: res.isNew, start: ymd_(ss, r.rec.start),
              message: 'Saved ' + res.name + ' · ' + res.n + ' week' + (res.n === 1 ? '' : 's') + (res.isNew ? ' · new student' : '') };
    } finally {
      lock.releaseLock();
    }
    const t2 = new Date().getTime();
    if (!lite) out.bundle = wb_fresh_(ss);
    out.ms = { pinAndLock: t1 - t0, save: t2 - t1, reload: lite ? 0 : new Date().getTime() - t2, total: new Date().getTime() - t0 };
    return out;
  });
}

/** Run this once from the editor: prints a checklist of what is ready. */
function wa_selfTest() {
  const ss = SpreadsheetApp.getActive();
  const out = [];
  out.push((PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') ? 'OK   ' : 'FAIL ') + 'Script property ADMIN_PIN is set');
  [OF.sheet, MD.sheet, OD.sheet, WA.settings, 'Ledger', 'Ingredients'].forEach(function (n) {
    out.push((ss.getSheetByName(n) ? 'OK   ' : 'FAIL ') + 'Sheet "' + n + '" found');
  });
  try { HtmlService.createHtmlOutputFromFile('Index'); out.push('OK   HTML file "Index" found'); }
  catch (err) { out.push('FAIL HTML file named exactly "Index" not found'); }
  try {
    const t0 = new Date().getTime(), b = wb_build_(ss);
    out.push('OK   Data read in ' + (new Date().getTime() - t0) + ' ms: ' + b.students.length + ' students, ' + b.orders.length +
             ' order rows, ' + b.ledger.length + ' ledger days, ' + b.settings.weeks.length + ' weeks, ' + b.settings.schools.filter(function (s) { return s.name; }).length + ' schools');
  } catch (err) { out.push('FAIL Could not read the sheet: ' + err.message); }
  Logger.log(out.join('\n'));
  return out.join('\n');
}

// ---------- private helpers ----------
function wa_guard_(pin, fn) {
  try {
    const bad = wa_checkPin_(pin);
    if (bad) return { ok: false, error: bad, auth: true };
    return fn(SpreadsheetApp.getActive());
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  }
}

/** Returns '' when the PIN is right, otherwise a message. Counts wrong tries. */
function wa_checkPin_(pin) {
  const stored = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!stored) return 'The admin PIN is not set yet. Owner: Apps Script > Project Settings > Script properties > add ADMIN_PIN.';
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('wa_fails') || '0', 10);
  if (fails >= WA.maxFails) return 'Too many wrong PINs. The page is locked for about 15 minutes.';
  if (!wa_same_(String(pin || ''), String(stored))) {
    cache.put('wa_fails', String(fails + 1), WA.lockSeconds);
    const left = WA.maxFails - fails - 1;
    return left > 0 ? 'Wrong PIN. ' + left + ' attempt' + (left === 1 ? '' : 's') + ' left.' : 'Too many wrong PINs. The page is locked for about 15 minutes.';
  }
  if (fails) cache.remove('wa_fails');
  return '';
}

function wa_same_(a, b) {                       // compares every character, whatever the result
  let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}

function wa_text_(v) {                          // text: trimmed, no leading = + - @ (never a formula), not too long
  return String(v === null || v === undefined ? '' : v).replace(/[\r\n\t]+/g, ' ').trim()
    .replace(/^[=+\-@\s]+/, '').slice(0, WA.maxText);
}

function wa_para_(v) {                          // paragraph: keeps line breaks, never starts like a formula, not too long
  return String(v === null || v === undefined ? '' : v).replace(/\r/g, '').replace(/[ \t]+/g, ' ').trim()
    .replace(/^[=+\-@\s]+/, '').slice(0, WA.pay.maxPara);
}

function wa_phone_(v) { return String(v || '').replace(/[^0-9+\-() ]/g, '').trim().slice(0, 30); }

/** Page payload -> the record saveOrder_ expects. Returns { rec } or { error }. */
function wa_record_(ss, p) {
  const tz = ss.getSpreadsheetTimeZone();
  const st = ss.getSheetByName(WA.settings);
  const pickOne = function (v, allowed) { v = String(v || '').trim(); return allowed.indexOf(v) >= 0 ? v : ''; };
  const sc = WA.schools;
  const schools = st.getRange(sc.first, 2, sc.last - sc.first + 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(Boolean);
  const listOf = function (a1) { return st.getRange(a1).getValues().map(function (x) { return String(x[0]).trim(); }).filter(Boolean); };
  const bools = function (a) {
    if (!Array.isArray(a) || a.length !== 5) return null;
    return a.map(function (v) { return v === true; });
  };

  const school = wa_text_(p.school);
  if (school && schools.indexOf(school) < 0) return { error: 'Unknown school "' + school + '". Pick one from the list.' };
  const snack = bools(p.snack), lunch = bools(p.lunch);
  if (!snack || !lunch) return { error: 'Meal ticks are missing. Reload the page and try again.' };
  const startStr = String(p.start || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(startStr)) return { error: 'Pick the start week.' };
  let start;
  try { start = Utilities.parseDate(startStr, tz, 'yyyy-MM-dd'); } catch (err) { return { error: 'Pick the start week.' }; }

  const repeats = listOf(WA.repeat);
  const payments = listOf(WA.payment);
  let extras;
  try { extras = xo_norm_(p.extras); } catch (err) { return { error: err.message }; }
  return { rec: {
    name: wa_text_(p.name),
    status: pickOne(p.status, ['Joining', 'Not joining']),
    school: school,
    cls: wa_text_(p.cls),
    cutlery: pickOne(p.cutlery, ['Yes', 'No']),
    special: wa_text_(p.special),
    deliver: pickOne(p.deliver, ['School', 'Home']),
    address: wa_text_(p.address),
    phone: wa_phone_(p.phone),
    note: wa_text_(p.note),
    start: start,
    repeat: pickOne(p.repeat, repeats.length ? repeats : ['1 week']),
    payment: pickOne(p.payment, payments),
    snack: snack, lunch: lunch,
    extras: extras
  } };
}
