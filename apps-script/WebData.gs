/**
 * =====================================================================
 *  WebData.gs  -  reads every tab into one "bundle" for the web page.
 *  The page does the filtering / totals itself; money columns come from the
 *  sheet's own formulas (Orders V..AA, Ledger, Master Data N..S), so the web
 *  page and the spreadsheet can never disagree on a price rule.
 *  Dates are sent as 'yyyy-MM-dd' text (google.script.run cannot return Date).
 * =====================================================================
 */

// Orders columns (1-based): A week, B student, C status, D school, E class, F special, G note,
// H..L snack Mon-Fri, M..Q lunch Mon-Fri, R deliver, S destination, T snack qty, U lunch qty, V order value,
// W order status, X payment status, Y paid, Z unpaid, AA overdue, AC amount paid (tf), AD snack price, AE lunch price,
// AF cutlery add-on, AG due date, BA extra charge, BB credit,
// BG..CA extra orders (3 x name, price per portion, Mon-Fri ticks), CE extra orders total (formula).
// Master Data: T..AB latest extra orders (3 x name, price, days text), AC total extras.
const WD = { recentWeeks: 8, ordersCols: 83, mdCols: 29, ledgerCols: 19, ledgerFirst: 7, ledgerLast: 271, ingFirst: 11, ingLast: 210, ingCols: 13 };

/** Login / refresh. fresh = true (the Refresh button) always reads the sheet; otherwise a copy up to 5 minutes old may be used. */
function wa_bundle(pin, fresh) {
  return wa_guard_(pin, function (ss) {
    const b = (fresh === true ? null : wb_cacheGet_()) || wb_fresh_(ss);
    b.ok = true;
    return b;
  });
}

/** Every order row (the login bundle only carries recent weeks plus anything still unpaid, overdue or in credit). */
function wa_ordersAll(pin) {
  return wa_guard_(pin, function (ss) { return { ok: true, orders: wb_orders_(ss).orders }; });
}

// ---------- 5-minute cache of the bundle (server side, after the PIN check) ----------
// Reading every tab is the slow part of a login. The finished bundle is kept in the script cache for 5 minutes, gzipped
// and split into pieces under CacheService's 100 KB limit. It is thrown away whenever anything changes the sheet:
// every save from the web page, the Order Form tab, the copy-week menu, and any edit a person makes (onCateringEdit).
// Changes that bypass all of those (another script, an import) show up within 5 minutes, or at once with Refresh.
const WB_CACHE = { key: 'wb_bundle_v1', gen: 'wb_bundle_v1_gen', ttl: 300, piece: 90000, maxPieces: 60 };
// "gen" changes on every write. A bundle is cached together with the gen it was read under, and is only used while the
// gen is still the same, so a copy read before (or during) a change is never served after it.

/** Builds the bundle from the sheet and caches it, unless the sheet changed while it was being read. */
function wb_fresh_(ss) {
  const gen = wb_cacheGen_(), b = wb_build_(ss);
  wb_cachePut_(b, gen);
  return b;
}

function wb_cacheGen_() {
  try { return String(CacheService.getScriptCache().get(WB_CACHE.gen) || '0'); } catch (err) { return null; }
}

function wb_cachePut_(b, gen) {
  try {
    if (gen === null) return;
    const c = CacheService.getScriptCache();
    if (String(c.get(WB_CACHE.gen) || '0') !== gen) return;               // changed during the read: don't cache old data
    const z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(b), 'application/json')).getBytes());
    const parts = {}; let n = 0;
    for (let i = 0; i < z.length; i += WB_CACHE.piece) parts[WB_CACHE.key + '_' + (n++)] = z.slice(i, i + WB_CACHE.piece);
    if (n > WB_CACHE.maxPieces) return;
    parts[WB_CACHE.key] = n + '|' + gen;                                  // header: piece count | gen it was read under
    c.putAll(parts, WB_CACHE.ttl);
  } catch (err) { /* the cache is only a speed-up: never fail a login because of it */ }
}

function wb_cacheGet_() {
  try {
    const c = CacheService.getScriptCache();
    const got = c.getAll([WB_CACHE.key, WB_CACHE.gen]), head = String(got[WB_CACHE.key] || '').split('|');
    const n = parseInt(head[0], 10);
    if (!(n > 0) || head[1] !== String(got[WB_CACHE.gen] || '0')) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(WB_CACHE.key + '_' + i);
    const parts = c.getAll(keys);
    let z = '';
    for (let i = 0; i < n; i++) { if (!parts[keys[i]]) return null; z += parts[keys[i]]; }
    const json = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(z), 'application/x-gzip')).getDataAsString();
    return JSON.parse(json);
  } catch (err) { return null; }
}

/** Marks the cached bundle as out of date. Called after anything that writes to the sheet. */
function wb_cacheClear_() {
  try {
    const c = CacheService.getScriptCache();
    c.put(WB_CACHE.gen, new Date().getTime() + '.' + Math.floor(Math.random() * 1e9), 21600);
    c.remove(WB_CACHE.key);
  } catch (err) { }
}

// Monday (yyyy-MM-dd) of the week containing a yyyy-MM-dd date; '' for blanks.
function wb_monday_(ymd) {
  if (!ymd) return '';
  const p = ymd.split('-'), d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  return d.toISOString().slice(0, 10);
}
/** Reads every used Orders row. Returns { orders, names (column B, all 1,000 rows), total }. */
function wb_orders_(ss) {
  const od = ss.getSheetByName(OD.sheet), total = OD.last - OD.first + 1;
  const names = od.getRange(OD.first, 2, total, 1).getValues();
  let lastIdx = -1;
  for (let i = names.length - 1; i >= 0; i--) { if (wb_str_(names[i][0]) !== '') { lastIdx = i; break; } }
  const orders = [];
  if (lastIdx >= 0) {
    od.getRange(OD.first, 1, lastIdx + 1, WD.ordersCols).getValues().forEach(function (r, i) {
      if (wb_str_(r[1]) === '' || !(r[0] instanceof Date)) return;
      const t = function (from) { return r.slice(from, from + 5).map(function (v) { return v === true; }); };
      orders.push({ row: OD.first + i, week: ymd_(ss, r[0]), name: wb_str_(r[1]), status: wb_str_(r[2]), school: wb_str_(r[3]), cls: wb_str_(r[4]),
        special: wb_str_(r[5]), note: wb_str_(r[6]), snack: t(7), lunch: t(12), deliver: wb_str_(r[17]), dest: wb_str_(r[18]),
        snackQty: wb_num_(r[19]), lunchQty: wb_num_(r[20]), value: wb_num_(r[21]), orderStatus: wb_str_(r[22]), payment: wb_str_(r[23]),
        paid: wb_num_(r[24]), unpaid: wb_num_(r[25]), overdue: wb_num_(r[26]), tf: typeof r[28] === 'number' ? r[28] : null,
        cutOverride: wb_str_(r[57]), snackPrice: wb_num_(r[29]), lunchPrice: wb_num_(r[30]), cutlery: wb_num_(r[31]), due: wb_day_(ss, r[32]),
        extra: wb_num_(r[52]), credit: wb_num_(r[53]),
        extras: [0, 1, 2].map(function (k) {
          const b = 58 + 7 * k;
          return { name: wb_str_(r[b]), price: r[b + 1] === '' ? '' : wb_num_(r[b + 1]), days: t(b + 2) };
        }),
        extrasTotal: wb_num_(r[82]) });
    });
  }
  return { orders: orders, names: names, total: total };
}
function wb_addDays_(ymd, n) {
  const p = ymd.split('-'), d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return d.toISOString().slice(0, 10);
}
function wb_num_(v) { return typeof v === 'number' ? v : (v === '' || v === null || v === undefined || isNaN(Number(v)) ? 0 : Number(v)); }
function wb_str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function wb_day_(ss, v) { return v instanceof Date ? ymd_(ss, v) : ''; }

function wb_build_(ss) {
  const tz = ss.getSpreadsheetTimeZone();
  const st = ss.getSheetByName(WA.settings);
  // Settings is read in ONE block (B8:AA75) instead of ~20 single-cell reads; v(a1) and list(a1) pick cells out of it.
  const SB = { r: 8, c: 2 }, grid = st.getRange(SB.r, SB.c, Math.max(WA.weeks.last, 35) - SB.r + 1, 26).getValues();   // B8:AA75
  const rc = function (a1) {
    const m = /^([A-Z]+)(\d+)$/.exec(a1);
    let c = 0; for (let i = 0; i < m[1].length; i++) c = c * 26 + m[1].charCodeAt(i) - 64;
    return { r: +m[2] - SB.r, c: c - SB.c };
  };
  const v = function (a1) { const p = rc(a1); return grid[p.r][p.c]; };
  const list = function (a1) {
    const ab = a1.split(':'), p = rc(ab[0]), q = rc(ab[1]), out = [];
    for (let i = p.r; i <= q.r; i++) { const x = wb_str_(grid[i][p.c]); if (x) out.push(x); }
    return out;
  };
  const rows = function (first, last, col, n) { return grid.slice(first - SB.r, last - SB.r + 1).map(function (r) { return r.slice(col - SB.c, col - SB.c + n); }); };

  // ----- settings -----
  const sc = WA.schools, wk = WA.weeks;
  const schools = rows(sc.first, sc.last, 2, 5).map(function (r, i) {
    return { row: sc.first + i, name: wb_str_(r[0]), snack: wb_num_(r[1]), lunch: wb_num_(r[2]), snackCost: wb_num_(r[3]), lunchCost: wb_num_(r[4]) };
  });
  const weeks = rows(wk.first, wk.last, 2, 9).map(function (r, i) {
    return { row: wk.first + i, batch: r[0], start: wb_day_(ss, r[1]), end: wb_day_(ss, r[2]), due: wb_day_(ss, r[3]),
             labour: r[4] === '' ? '' : wb_num_(r[4]), gas: r[5] === '' ? '' : wb_num_(r[5]), util: r[6] === '' ? '' : wb_num_(r[6]),
             other: r[7] === '' ? '' : wb_num_(r[7]), fixed: wb_num_(r[8]) };
  }).filter(function (w) { return w.start; });
  // account numbers are read as displayed text (a number cell would lose leading zeros)
  const pay = { accounts: st.getRange(WA.pay.first, WA.pay.col, WA.pay.last - WA.pay.first + 1, 3).getDisplayValues().map(function (r, i) {
                  return { row: WA.pay.first + i, bank: wb_str_(r[0]), number: wb_str_(r[1]), name: wb_str_(r[2]) };
                }),
                greeting: wb_str_(v(WA.pay.greeting)), thanks: wb_str_(v(WA.pay.thanks)) };
  const settings = {
    schools: schools, weeks: weeks, pay: pay,
    general: { biz: wb_str_(v('C15')) || 'MaMaChiCa Kitchen', dueDays: wb_num_(v('C16')),
               asOf: wb_day_(ss, v('C17')), asOfLive: String(st.getRange('C17').getFormula() || '').toUpperCase().indexOf('TODAY') >= 0,
               cutFee: wb_num_(v('C18')), cutBasis: wb_str_(v('C19')) || 'Off',
               link: wb_str_(v('M17')),
               logo: (function (x) { x = String(x || ''); return /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(x) ? x : ''; })(v(WA.logo)) },
    lists: { status: list('L8:L12'), payment: list(WA.payment), days: list('N8:N12'), forMeal: list('S8:S12'),
             repeat: list(WA.repeat), basis: list('AA8:AA12') }
  };

  // ----- students (Master Data) -----
  const md = ss.getSheetByName(MD.sheet);
  const students = [];
  md.getRange(MD.first, 1, MD.last - MD.first + 1, WD.mdCols).getValues().forEach(function (r, i) {
    if (wb_str_(r[1]) === '') return;
    const sx = [0, 1, 2].map(function (k) {
      const nm = wb_str_(r[19 + 3 * k]), daysTxt = wb_str_(r[21 + 3 * k]);
      return { name: nm, price: r[20 + 3 * k] === '' ? '' : wb_num_(r[20 + 3 * k]),
               days: ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'].map(function (d) { return daysTxt.indexOf(d) >= 0; }) };
    });
    students.push({ extras: sx, extrasTotal: wb_num_(r[28]), row: MD.first + i, id: wb_str_(r[0]), name: wb_str_(r[1]), status: wb_str_(r[2]), school: wb_str_(r[3]), cls: wb_str_(r[4]),
      special: wb_str_(r[5]), cutlery: wb_str_(r[6]), deliver: wb_str_(r[7]), address: wb_str_(r[8]), phone: wb_str_(r[9]), note: wb_str_(r[10]),
      wa: wb_str_(r[11]), total: wb_num_(r[13]), paid: wb_num_(r[14]), outstanding: wb_num_(r[15]), overdue: wb_num_(r[16]),
      joined: wb_day_(ss, r[17]), credit: wb_num_(r[18]) });
  });

  // ----- orders: recent weeks, plus older rows that still matter (unpaid, overdue, credit) -----
  // Older, fully settled weeks are left out so the login stays the same size all year; the page asks for them
  // (wa_ordersAll) when someone opens the Orders tab or picks an older week.
  const od_ = wb_orders_(ss), today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const ordersFrom = wb_addDays_(wb_monday_(today), -7 * WD.recentWeeks);
  const orders = od_.orders.filter(function (o) { return o.week >= ordersFrom || o.unpaid > 0 || o.overdue > 0 || o.credit > 0; });
  const names = od_.names, total = od_.total;

  // ----- ledger (one row per catering day) -----
  const lg = ss.getSheetByName('Ledger'), ledger = [];
  lg.getRange(WD.ledgerFirst, 1, WD.ledgerLast - WD.ledgerFirst + 1, WD.ledgerCols).getValues().forEach(function (r) {
    if (!(r[0] instanceof Date)) return;
    ledger.push({ date: ymd_(ss, r[0]), week: wb_day_(ss, r[1]), day: wb_num_(r[2]), snacks: wb_num_(r[3]), lunches: wb_num_(r[4]), revenue: wb_num_(r[5]),
      ingredients: wb_num_(r[6]), labour: wb_num_(r[7]), gas: wb_num_(r[8]), util: wb_num_(r[9]), other: wb_num_(r[10]), cogs: wb_num_(r[11]),
      profit: wb_num_(r[12]), snackRev: wb_num_(r[13]), lunchRev: wb_num_(r[14]), cutlery: wb_num_(r[15]), budget: wb_num_(r[16]), extra: wb_num_(r[17]), extraOrders: wb_num_(r[18]) });
  });

  // ----- ingredients -----
  const ig = ss.getSheetByName('Ingredients'), ingredients = [];
  ig.getRange(WD.ingFirst, 1, WD.ingLast - WD.ingFirst + 1, WD.ingCols).getValues().forEach(function (r, i) {
    if (wb_str_(r[3]) === '' && !(r[0] instanceof Date)) return;
    const date = wb_day_(ss, r[0]), price = r[6] === '' ? '' : wb_num_(r[6]), units = r[7] === '' ? '' : wb_num_(r[7]), portions = r[8] === '' ? '' : wb_num_(r[8]);
    // The sheet's own formulas fill week / total / per portion; fall back to computing them if a formula cell is blank.
    const total = r[9] === '' ? (price !== '' && units !== '' ? price * units : 0) : wb_num_(r[9]);
    ingredients.push({ row: WD.ingFirst + i, date: date, day: wb_str_(r[1]), week: wb_day_(ss, r[2]) || wb_monday_(date), name: wb_str_(r[3]), forMeal: wb_str_(r[4]),
      unit: wb_str_(r[5]), price: price, units: units, portions: portions,
      total: total, perPortion: r[10] === '' ? (portions > 0 ? total / portions : 0) : wb_num_(r[10]), bought: r[11] === true, notes: wb_str_(r[12]) });
  });

  // ----- how full the fixed-size tables are (the page warns before one runs out) -----
  const capacity = {
    orders: { used: names.filter(function (x) { return wb_str_(x[0]) !== ''; }).length, max: total },
    students: { used: students.length, max: MD.last - MD.first + 1 },
    ingredients: { used: ingredients.length, max: WD.ingLast - WD.ingFirst + 1 }
  };

  return { tz: tz, today: today, settings: settings, students: students,
           orders: orders, ordersFrom: ordersFrom, ledger: ledger, ingredients: ingredients, capacity: capacity };
}
