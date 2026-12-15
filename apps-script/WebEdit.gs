/**
 * =====================================================================
 *  WebEdit.gs  -  edit calls used by the web page (full editing).
 *  Every call: correct PIN -> script lock -> validate -> write input cells only
 *  (never formula cells) -> return a fresh bundle so the page shows the result.
 *  A row is only changed if it still holds the student/week the page was
 *  showing (expect*), so two people editing at once cannot overwrite the wrong row.
 * =====================================================================
 */

function we_run_(pin, fn) {
  return wa_guard_(pin, function (ss) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return { ok: false, error: 'Another change is being saved. Try again in a few seconds.' };
    try {
      const res = fn(ss);
      if (res && res.error) return { ok: false, error: res.error };
      SpreadsheetApp.flush();
      wb_cacheClear_();
      return { ok: true, message: (res && res.message) || 'Saved', bundle: wb_fresh_(ss) };
    } finally { lock.releaseLock(); }
  });
}

function we_num_(v, what) {                       // '' -> '' ; otherwise a number >= 0
  if (v === '' || v === null || v === undefined) return '';
  const n = Number(v);
  if (isNaN(n) || n < 0 || n > 1e10) throw new Error(what + ' must be a number of 0 or more.');
  return n;
}
function we_date_(ss, v, what) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) throw new Error(what + ': pick a date.');
  return Utilities.parseDate(String(v), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}
function we_pick_(v, allowed, what, blankOk) {
  v = String(v === null || v === undefined ? '' : v).trim();
  if (v === '' && blankOk) return '';
  if (allowed.indexOf(v) < 0) throw new Error(what + ': pick one of ' + allowed.join(' / ') + '.');
  return v;
}
function we_list_(ss, a1) {
  return ss.getSheetByName(WA.settings).getRange(a1).getValues().map(function (x) { return String(x[0]).trim(); }).filter(Boolean);
}
function we_schools_(ss) {
  const sc = WA.schools;
  return ss.getSheetByName(WA.settings).getRange(sc.first, 2, sc.last - sc.first + 1, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(Boolean);
}
/** Throws unless the row still holds what the page was showing. */
function we_expect_(ss, sheet, row, first, last, col, expectText, dateCol, expectDate) {
  if (!(row >= first && row <= last)) throw new Error('That row is outside the table.');
  const sh = ss.getSheetByName(sheet);
  const cur = String(sh.getRange(row, col).getValue() || '').trim().toLowerCase();
  if (cur !== String(expectText || '').trim().toLowerCase()) throw new Error('This row was changed by someone else. Refresh the page and try again.');
  if (dateCol) {
    const d = sh.getRange(row, dateCol).getValue();
    if (!(d instanceof Date) || ymd_(ss, d) !== expectDate) throw new Error('This row was changed by someone else. Refresh the page and try again.');
  }
  return sh;
}

// ---------------- Orders ----------------
function wa_orderSave(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const od = we_expect_(ss, OD.sheet, Number(p.row), OD.first, OD.last, 2, p.expectName, 1, p.expectWeek);
    const status = we_pick_(p.status, ['Joining', 'Not joining'], 'Status');
    const bools = function (a) { if (!Array.isArray(a) || a.length !== 5) throw new Error('Meal ticks are missing. Refresh and try again.'); return a.map(function (v) { return v === true; }); };
    const joining = status === 'Joining';
    const ticks = joining ? bools(p.snack).concat(bools(p.lunch)) : new Array(10).fill(false);
    const xo = p.extras === undefined ? null : xo_norm_(p.extras);      // null = this page version sends no extras: leave them
    const hasExtra = !!(xo && xo.some(function (e) { return e.name; }));
    if (joining && !ticks.some(Boolean) && !hasExtra) throw new Error('Joining student: tick at least one Snack, Lunch or Extra Order day (or set Not joining).');
    const payment = joining ? we_pick_(p.payment, we_list_(ss, WA.payment), 'Payment status', true) : '';
    const tf = joining ? we_num_(p.tf, 'Amount paid') : '';
    const extra = joining ? we_num_(p.extra, 'Extra charge') : '';
    const row = Number(p.row);
    const cutIn = p.cutlery === undefined || p.cutlery === null || p.cutlery === '' ? null : we_pick_(p.cutlery, ['Yes', 'No'], 'Cutlery');
    od.getRange(row, 3).setValue(status);
    if (cutIn !== null) {
      // store a per-week override only when it differs from the student's standing choice on Master Data
      const mdSheet = ss.getSheetByName(MD.sheet), mrow = findMasterRow_(mdSheet, String(p.expectName));
      const standing = mrow ? (String(mdSheet.getRange(mrow, MD.cutlery).getValue()).trim() === 'Yes' ? 'Yes' : 'No') : 'No';
      if (cutIn === standing) od.getRange(row, OD.cut).clearContent(); else od.getRange(row, OD.cut).setValue(cutIn);
    }
    od.getRange(row, 7).setValue(wa_text_(p.note));
    od.getRange(row, OD.meals, 1, 10).setValues([ticks]);
    if (payment) od.getRange(row, OD.payment).setValue(payment); else od.getRange(row, OD.payment).clearContent();
    if (tf !== '') od.getRange(row, 29).setValue(tf); else od.getRange(row, 29).clearContent();
    if (extra !== '') od.getRange(row, 53).setValue(extra); else od.getRange(row, 53).clearContent();
    if (xo) {
      od.getRange(row, OD.xFirst, 1, OD.xCells).setValues([joining ? xo_cells_(xo) : xo_cells_([])]);
      if (joining) we_standing_(ss, String(p.expectName), String(p.expectWeek), xo);
    }
    return { message: 'Saved ' + String(p.expectName) };
  });
}

/** Master Data keeps the student's LATEST extra orders: only update it when this is their newest order week. */
function we_standing_(ss, name, week, xo) {
  const od = ss.getSheetByName(OD.sheet), key = name.trim().toLowerCase();
  const ab = od.getRange(OD.first, 1, OD.last - OD.first + 1, 2).getValues();
  for (let i = 0; i < ab.length; i++) {
    if (String(ab[i][1]).trim().toLowerCase() === key && ab[i][0] instanceof Date && ymd_(ss, ab[i][0]) > week) return;
  }
  const md = ss.getSheetByName(MD.sheet), row = findMasterRow_(md, name);
  if (row) xo_writeStanding_(md, row, xo);
}

function wa_orderDelete(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const od = we_expect_(ss, OD.sheet, Number(p.row), OD.first, OD.last, 2, p.expectName, 1, p.expectWeek), row = Number(p.row);
    od.getRange(row, 1, 1, 3).clearContent();
    od.getRange(row, 7).clearContent();
    od.getRange(row, OD.meals, 1, 10).setValues([new Array(10).fill(false)]);
    od.getRange(row, OD.payment).clearContent();
    od.getRange(row, 29).clearContent();
    od.getRange(row, 53).clearContent();
    od.getRange(row, OD.cut).clearContent();
    od.getRange(row, OD.xFirst, 1, OD.xCells).setValues([xo_cells_([])]);
    return { message: 'Deleted the order of ' + String(p.expectName) + ' for ' + p.expectWeek };
  });
}

// ---------------- Master Data ----------------
function wa_studentSave(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const md = ss.getSheetByName(MD.sheet);
    const name = wa_text_(p.name);
    if (!name) throw new Error('Enter the student name.');
    const status = we_pick_(p.status, ['Joining', 'Not joining'], 'Status');
    const school = wa_text_(p.school), cls = wa_text_(p.cls);
    if (school && we_schools_(ss).indexOf(school) < 0) throw new Error('Unknown school "' + school + '".');
    if (!school || !cls) throw new Error('School and Class are required.');
    const cutlery = we_pick_(p.cutlery, ['Yes', 'No'], 'Cutlery', true);
    const deliver = we_pick_(p.deliver, ['School', 'Home'], 'Deliver to', true) || 'School';
    const address = wa_text_(p.address);
    if (deliver === 'Home' && !address) throw new Error('Deliver to = Home needs a home address.');
    const joined = p.joined ? we_date_(ss, p.joined, 'Joined week') : '';
    // duplicate-name check (case-insensitive), ignoring the row being edited
    const all = md.getRange(MD.first, MD.name, MD.last - MD.first + 1, 1).getValues();
    const key = name.toLowerCase();
    let row = Number(p.row) || 0, free = 0;
    for (let i = 0; i < all.length; i++) {
      const nm = String(all[i][0]).trim().toLowerCase(), r = MD.first + i;
      if (nm === '' && !free) free = r;
      if (nm !== '' && nm === key && r !== row) throw new Error('A student named "' + name + '" already exists.');
    }
    let oldName = '';
    if (row) {
      we_expect_(ss, MD.sheet, row, MD.first, MD.last, 2, p.expectName);
      oldName = String(md.getRange(row, 2).getValue()).trim();
    } else {
      if (!free) throw new Error('Master Data is full (150 students).');
      row = free;
    }
    md.getRange(row, 2).setValue(name);
    md.getRange(row, 3, 1, 9).setValues([[status, school, cls, wa_text_(p.special), cutlery, deliver, address, '', wa_text_(p.note)]]);
    md.getRange(row, 10).setNumberFormat('@').setValue(wa_phone_(p.phone));
    if (joined) md.getRange(row, 18).setValue(joined); else md.getRange(row, 18).clearContent();
    if (oldName && oldName !== name) {                       // rename: keep the student's orders attached
      const od = ss.getSheetByName(OD.sheet), rows = od.getRange(OD.first, 2, OD.last - OD.first + 1, 1).getValues();
      for (let i = 0; i < rows.length; i++) if (String(rows[i][0]).trim().toLowerCase() === oldName.toLowerCase()) od.getRange(OD.first + i, 2).setValue(name);
    }
    return { message: (p.row ? 'Saved ' : 'Added ') + name };
  });
}

function wa_studentDelete(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const md = we_expect_(ss, MD.sheet, Number(p.row), MD.first, MD.last, 2, p.expectName), row = Number(p.row);
    const target = String(p.expectName).trim().toLowerCase();
    const od = ss.getSheetByName(OD.sheet);
    const used = od.getRange(OD.first, 2, OD.last - OD.first + 1, 1).getValues().filter(function (r) { return String(r[0]).trim().toLowerCase() === target; }).length;
    if (used) throw new Error(p.expectName + ' has ' + used + ' order row(s). Delete those first, or set the student to Not joining instead.');
    md.getRange(row, 2, 1, 10).clearContent();
    md.getRange(row, 18).clearContent();
    return { message: 'Deleted ' + p.expectName };
  });
}

// ---------------- Ingredients ----------------
function wa_ingSave(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const ig = ss.getSheetByName('Ingredients');
    const name = wa_text_(p.name);
    if (!name) throw new Error('Enter the ingredient name.');
    const date = we_date_(ss, p.date, 'Catering date');
    const forMeal = we_pick_(p.forMeal, we_list_(ss, 'S8:S12'), 'For meal', true);
    const price = we_num_(p.price, 'Price per unit'), units = we_num_(p.units, 'Units to buy'), portions = we_num_(p.portions, 'Portions covered');
    let row = Number(p.row) || 0;
    if (row) we_expect_(ss, 'Ingredients', row, WD.ingFirst, WD.ingLast, 4, p.expectName);
    else {
      const col = ig.getRange(WD.ingFirst, 1, WD.ingLast - WD.ingFirst + 1, 4).getValues();
      for (let i = 0; i < col.length; i++) if (col[i][0] === '' && String(col[i][3]).trim() === '') { row = WD.ingFirst + i; break; }
      if (!row) throw new Error('The ingredients list is full (200 lines).');
    }
    ig.getRange(row, 1).setValue(date);
    ig.getRange(row, 4, 1, 6).setValues([[name, forMeal, wa_text_(p.unit), price, units, portions]]);
    ig.getRange(row, 12, 1, 2).setValues([[p.bought === true, wa_text_(p.notes)]]);
    return { message: (p.row ? 'Saved ' : 'Added ') + name };
  });
}

function wa_ingDelete(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const ig = we_expect_(ss, 'Ingredients', Number(p.row), WD.ingFirst, WD.ingLast, 4, p.expectName), row = Number(p.row);
    ig.getRange(row, 1).clearContent();
    ig.getRange(row, 4, 1, 6).clearContent();
    ig.getRange(row, 12, 1, 2).setValues([[false, '']]);
    return { message: 'Deleted ' + p.expectName };
  });
}

// ---------------- Settings ----------------
function wa_settingsSave(pin, p) {
  return we_run_(pin, function (ss) {
    p = p || {};
    const st = ss.getSheetByName(WA.settings), sc = WA.schools, wk = WA.weeks;
    const done = [];
    if (p.schools) {
      const current = st.getRange(sc.first, 2, sc.last - sc.first + 1, 1).getValues().map(function (r) { return String(r[0]).trim(); });
      const md = ss.getSheetByName(MD.sheet), names = md.getRange(MD.first, MD.school, MD.last - MD.first + 1, 1);
      const seen = {};
      p.schools.forEach(function (s) {
        const row = Number(s.row);
        if (!(row >= sc.first && row <= sc.last)) throw new Error('A school row is outside the table.');
        const name = wa_text_(s.name), old = current[row - sc.first];
        if (name) {
          if (seen[name.toLowerCase()]) throw new Error('School "' + name + '" is listed twice.');
          seen[name.toLowerCase()] = true;
        }
        if (!name && old) {
          const used = md.getRange(MD.first, MD.school, MD.last - MD.first + 1, 1).getValues().filter(function (r) { return String(r[0]).trim() === old; }).length;
          if (used) throw new Error('"' + old + '" still has ' + used + ' student(s). Move them to another school before removing it.');
        }
        const vals = name ? [we_num_(s.snack, 'Snack price') || 0, we_num_(s.lunch, 'Lunch price') || 0, we_num_(s.snackCost, 'Snack budget cost') || 0, we_num_(s.lunchCost, 'Lunch budget cost') || 0] : ['', '', '', ''];
        if (name && old && name !== old) {                      // rename: students follow the new name
          const all = names.getValues();
          for (let i = 0; i < all.length; i++) if (String(all[i][0]).trim() === old) md.getRange(MD.first + i, MD.school).setValue(name);
        }
        st.getRange(row, 2).setValue(name);
        st.getRange(row, 3, 1, 4).setValues([vals]);
      });
      done.push('prices');
    }
    if (p.general) {
      const g = p.general;
      const biz = wa_text_(g.biz);
      if (!biz) throw new Error('Business name cannot be empty.');
      const due = Number(g.dueDays);
      if (isNaN(due) || due < 0 || due > 60 || Math.floor(due) !== due) throw new Error('Payment due days must be a whole number from 0 to 60.');
      const basis = we_pick_(g.cutBasis, we_list_(ss, 'AA8:AA12'), 'Cutlery basis');
      st.getRange('C15').setValue(biz);
      st.getRange('C16').setValue(due);
      st.getRange('C18').setValue(we_num_(g.cutFee, 'Cutlery add-on') || 0);
      st.getRange('C19').setValue(basis);
      if (g.asOf) st.getRange('C17').setValue(we_date_(ss, g.asOf, 'As-of date')); else st.getRange('C17').setFormula('=TODAY()');
      if (g.link !== undefined) st.getRange('M17').setValue(wa_text_(g.link));
      if (g.logo !== undefined) {                               // '' removes the logo; otherwise a small PNG / JPEG / WebP picture as a data URL
        const lg = String(g.logo || '');
        if (lg && !/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(lg)) throw new Error('The logo must be a PNG, JPEG or WebP picture.');
        if (lg.length > 45000) throw new Error('The logo is too large. Please use a smaller picture.');
        st.getRange(WA.logo).setNumberFormat('@').setValue(lg);
      }
      done.push('general');
    }
    if (p.weeks) {
      p.weeks.forEach(function (w) {
        const row = Number(w.row);
        if (!(row >= wk.first && row <= wk.last)) throw new Error('A week row is outside the table.');
        const v = [we_num_(w.labour, 'Labour'), we_num_(w.gas, 'Gasoline'), we_num_(w.util, 'Utilities'), we_num_(w.other, 'Other')];
        st.getRange(row, 6, 1, 4).setValues([v]);
      });
      done.push('weekly costs');
    }
    if (p.payment) {
      const pm = p.payment, pc = WA.pay;
      (pm.accounts || []).forEach(function (a) {
        const row = Number(a.row);
        if (!(row >= pc.first && row <= pc.last)) throw new Error('A payment account row is outside the table.');
        const bank = wa_text_(a.bank).slice(0, 60), name = wa_text_(a.name).slice(0, 80);
        const number = String(a.number === null || a.number === undefined ? '' : a.number).replace(/[^0-9 \-]/g, '').trim().slice(0, 40);
        if (!bank && !number && !name) { st.getRange(row, pc.col, 1, 3).clearContent(); return; }
        if (!bank) throw new Error('Account ' + (row - pc.first + 1) + ': enter the bank name.');
        if (!number) throw new Error('Account ' + (row - pc.first + 1) + ': enter the account number.');
        if (!name) throw new Error('Account ' + (row - pc.first + 1) + ': enter the account name.');
        st.getRange(row, pc.col + 1).setNumberFormat('@');          // account numbers stay text (no 6.07E+09, no lost leading zero)
        st.getRange(row, pc.col, 1, 3).setValues([[bank, number, name]]);
      });
      if (pm.greeting !== undefined) st.getRange(pc.greeting).setValue(wa_para_(pm.greeting));
      if (pm.thanks !== undefined) st.getRange(pc.thanks).setValue(wa_para_(pm.thanks));
      done.push('payment details');
    }
    if (!done.length) throw new Error('Nothing to save.');
    return { message: 'Saved ' + done.join(', ') };
  });
}
