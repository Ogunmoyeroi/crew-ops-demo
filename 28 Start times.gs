/* ============================== Start times in Settings (owners) ============================== */
/*
 * Owners set each person's regular start time (every day, weekdays, certain days) and one-day changes (a date, for one
 * person or everyone) from Settings > Start times. Rows live in the Start Times tab, same as before, so editing the tab
 * by hand still works. Which one counts is explained at startTimeFor_.
 */
const ST_DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
function stSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), CONFIG.START_TIMES_TAB, START_TIME_HEADERS);
  stFixHeader_(sh);
  return sh;
}
/** Puts the header row back if a start time was written over it (v70–v72 did that when adding to a short tab). */
function stFixHeader_(sh) {
  const head = ['Date (or days, e.g. Every day, Mon-Fri)', 'Start Time', 'Person (blank = everyone)', 'Note'];
  const a1 = String(sh.getRange(1, 1, 1, 1).getDisplayValues()[0][0]).trim();
  if (/^date/i.test(a1)) { if (a1 === 'Date') sh.getRange(1, 1, 1, 1).setValues([[head[0]]]); return false; }
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, 4).setValues([head]); return true; }
  sh.insertRowBefore(1); // row 1 holds a start time: keep it as data under a new header
  sh.getRange(1, 1, 1, 4).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return true;
}
/** Every row with its row number: [{ row, dateKey, days, dows, every, min, time, person, note }]. */
function stRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.START_TIMES_TAB);
  if (sh && sh.getLastRow() >= 1) { try { stFixHeader_(sh); } catch (e) { /* read-only is fine */ } }
  if (!sh || sh.getLastRow() < 2) return [];
  const roster = readRoster_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues().map(function (r, i) {
    const dk = parseDateKey_(r[0]);
    const days = dk ? null : parseStartDays_(r[0]);
    const min = parseClockMin_(r[1]);
    return { row: i + 2, dateKey: dk || '', daysText: String(r[0] || '').trim(), every: !!(days && days.every), dows: days && days.dows ? days.dows : null,
      min: min, time: min == null ? String(r[1] || '') : minLabel_(min), person: String(r[2] || '').trim() ? rosterName_(r[2], roster) : '', note: String(r[3] || '') };
  });
}
function stDaysLabel_(r) {
  if (r.every) return 'Every day';
  const d = (r.dows || []).slice().sort();
  if (d.join() === '1,2,3,4,5') return 'Weekdays';
  if (d.join() === '0,6') return 'Weekends';
  return d.map(function (x) { return ST_DOW[x]; }).join(', ');
}
/** What the Settings screen shows. */
function startTimesForApp_() {
  const today = dateKey_(new Date());
  const rows = stRows_();
  const people = readRoster_().filter(function (p) { return p.active; }).map(function (p) { return p.name; }).sort();
  const regular = {};
  rows.forEach(function (r) {
    if (r.dateKey || !r.person || r.min == null || !(r.every || r.dows)) return;
    (regular[r.person] = regular[r.person] || []).push({ row: r.row, days: stDaysLabel_(r), dows: r.every ? [0, 1, 2, 3, 4, 5, 6] : r.dows, time: r.time, note: r.note });
  });
  const oneDay = rows.filter(function (r) { return r.dateKey && r.dateKey >= today && r.min != null; })
    .sort(function (a, b) { return a.dateKey < b.dateKey ? -1 : a.dateKey > b.dateKey ? 1 : 0; })
    .map(function (r) { return { row: r.row, dateKey: r.dateKey, date: niceDate_(r.dateKey), time: r.time, person: r.person, note: r.note }; });
  return {
    def: minLabel_(parseClockMin_(CONFIG.DEFAULT_START_TIME)) || String(CONFIG.DEFAULT_START_TIME), grace: CONFIG.GRACE_MINUTES,
    people: people.map(function (n) { return { name: n, regular: regular[n] || [] }; }),
    others: Object.keys(regular).filter(function (n) { return people.indexOf(n) === -1; }).map(function (n) { return { name: n, regular: regular[n], inactive: true }; }),
    oneDay: oneDay, homebase: typeof hbConnected_ === 'function' && hbConnected_(),
  };
}
function stAfterChange_(what) {
  try { bumpVersion_('schedule'); } catch (e) { /* fine */ } // calendars and job lists show the new times
  try { markScoresDirty_(); } catch (e) { /* fine */ }
  try { clearMgrCache_(); } catch (e) { /* fine */ }
  try { CacheService.getScriptCache().remove('settings'); } catch (e) { /* fine */ }
  try { mgrLog_('Start time', '', '', CURRENT_USER_ || 'Owner', what); } catch (e) { /* fine */ }
}

/**
 * Adds or changes one start time.
 * p = { row?, kind: 'regular' | 'day', person, dows: [0-6] (regular), date: 'yyyy-mm-dd' (day), time: '08:15' or '8:15 AM', note }
 */
function saveStartTime(tok, p) {
  ownerOnly_(tok);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let r;
  try { r = stApply_(p || {}); } finally { lock.releaseLock(); }
  if (!r.ok) return r;
  stAfterChange_(r.what);
  return { ok: true, start: startTimesForApp_(), message: r.message };
}
/**
 * Several people at once: the same start time (regular days or one date) for everyone picked, in one save.
 * p = { people: [names], kind, dows, date, time, note }. Someone's existing row for the same days/date is changed, not duplicated.
 */
function saveStartTimes(tok, p) {
  ownerOnly_(tok);
  p = p || {};
  const people = (p.people || []).map(function (x) { return String(x || '').trim(); }).filter(String).filter(function (x, i, a) { return a.indexOf(x) === i; }).slice(0, 200);
  if (!people.length) return { ok: false, message: 'Pick at least one person.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const done = [], bad = [];
  let first = null;
  try {
    people.forEach(function (n) {
      const r = stApply_(Object.assign({}, p, { person: n, row: 0 }));
      if (r.ok) { done.push(n); first = first || r; } else bad.push(n + ' (' + r.message + ')');
    });
  } finally { lock.releaseLock(); }
  if (!done.length) return { ok: false, message: bad.join('; ') };
  stAfterChange_(done.join(', ') + ': ' + first.label + ' at ' + first.time);
  return { ok: true, start: startTimesForApp_(), saved: done.length, failed: bad,
    message: done.length + (done.length === 1 ? ' person starts' : ' people start') + ' at ' + first.time + (p.kind === 'day' ? ' on ' + first.label : ' · ' + (/^(Every day|Weekdays|Weekends)$/.test(first.label) ? first.label.toLowerCase() : first.label)) + (bad.length ? '. Not saved: ' + bad.join('; ') : '') };
}
/** Back to the default: removes every regular (days) start time for the people picked. One-day changes stay. */
function clearStartTimes(tok, people) {
  ownerOnly_(tok);
  const want = {};
  (people || []).forEach(function (n) { want[String(n)] = true; });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let n = 0;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.START_TIMES_TAB);
    if (sh) stRows_().filter(function (r) { return want[r.person] && !r.dateKey && (r.every || r.dows); })
      .sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { sh.deleteRow(r.row); n++; });
  } finally { lock.releaseLock(); }
  if (n) stAfterChange_(Object.keys(want).join(', ') + ': back to the default start time');
  return { ok: true, start: startTimesForApp_(), message: n ? Object.keys(want).length + (Object.keys(want).length === 1 ? ' person is' : ' people are') + ' back to the default (' + (minLabel_(parseClockMin_(CONFIG.DEFAULT_START_TIME)) || CONFIG.DEFAULT_START_TIME) + ')' : 'They were already on the default.' };
}
/** Saves one start time row (call inside the script lock). */
function stApply_(p) {
  const min = parseClockMin_(p.time);
  if (min == null || min < 0 || min >= 24 * 60) return { ok: false, message: 'Pick a start time.' };
  const time = minLabel_(min);
  const roster = readRoster_();
  let person = String(p.person || '').trim();
  if (person) {
    person = rosterName_(person, roster);
    if (!roster.some(function (r) { return r.name === person; })) return { ok: false, message: '“' + p.person + '” isn’t on the Roster.' };
  }
  let label;
  if (p.kind === 'day') {
    const dk = parseDateKey_(String(p.date || ''));
    if (!dk) return { ok: false, message: 'Pick a date.' };
    label = Utilities.formatDate(keyToDate_(dk), tz_(), 'M/d/yyyy');
  } else {
    if (!person) return { ok: false, message: 'Pick who this start time is for.' };
    const dows = (p.dows || []).map(Number).filter(function (d) { return d >= 0 && d <= 6; }).filter(function (d, i, a) { return a.indexOf(d) === i; }).sort();
    if (!dows.length) return { ok: false, message: 'Pick at least one day.' };
    label = stDaysLabel_(dows.length === 7 ? { every: true } : { dows: dows });
  }
  const note = String(p.note || '').trim().slice(0, 200) || (p.kind === 'day' ? 'One-day start time' : 'Regular start time') + ' (set in the app ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy') + ')';
  const sh = stSheet_();
  const rows = stRows_();
  let row = Number(p.row) || 0;
  if (row) {
    const cur = rows.find(function (r) { return r.row === row; });
    if (!cur || cur.person !== person) return { ok: false, message: 'The Start Times tab changed. Refresh and try again.' };
  } else {
    // Same person and same days (or same date and person): change that row instead of adding a second one.
    const same = rows.find(function (r) {
      if (r.person !== person) return false;
      if (p.kind === 'day') return r.dateKey === parseDateKey_(String(p.date));
      return !r.dateKey && (r.every || r.dows) && stDaysLabel_(r) === label;
    });
    if (same) row = same.row;
  }
  const had = row ? rows.find(function (r) { return r.row === row; }) : null;
  const keep = had && had.note && !String(p.note || '').trim() ? had.note : note; // editing without a note keeps the old one
  if (!row) row = Math.max(2, sh.getLastRow() + 1); // the next empty row (appending blanks doesn't add a row)
  sh.getRange(row, 1, 1, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, 4).setValues([[label, time, person, keep]]);
  return { ok: true, label: label, time: time, person: person, what: (person || 'Everyone') + ': ' + label + ' at ' + time,
    message: (person || 'Everyone') + ' starts at ' + time + (p.kind === 'day' ? ' on ' + label : ' · ' + (/^(Every day|Weekdays|Weekends)$/.test(label) ? label.toLowerCase() : label)) };
}
/** Start times for the people on a day's trucks: { name: '8:15 AM' }, plus whether it differs from the default. */
function startsFor_(rules, dk, names) {
  const def = parseClockMin_(CONFIG.DEFAULT_START_TIME);
  const out = {};
  names.forEach(function (n) {
    let m = null;
    try { m = startTimeFor_(rules, dk, n); } catch (e) { m = null; }
    if (m != null) out[n] = { t: minLabel_(m), own: m !== def };
  });
  return out;
}
function removeStartTime(tok, row, person) {
  ownerOnly_(tok);
  row = Number(row) || 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let what = '';
  try {
    const cur = stRows_().find(function (r) { return r.row === row; });
    if (!cur || cur.person !== String(person || '')) return { ok: false, message: 'The Start Times tab changed. Refresh and try again.' };
    what = (cur.person || 'Everyone') + ': removed ' + (cur.dateKey ? niceDate_(cur.dateKey) : stDaysLabel_(cur)) + ' at ' + cur.time;
    SpreadsheetApp.getActive().getSheetByName(CONFIG.START_TIMES_TAB).deleteRow(row);
  } finally { lock.releaseLock(); }
  stAfterChange_(what);
  return { ok: true, start: startTimesForApp_(), message: 'Removed' };
}
/**
 * Re-scores this month's clock-ins against the start times now set. Uses the clock-in times already in the
 * Attendance tab (no Homebase call needed), so it works even when Homebase can't be reached.
 */
function recheckClockIns(tok) {
  ownerOnly_(tok);
  const now = new Date();
  const from = dateKey_(new Date(now.getFullYear(), now.getMonth(), 1));
  let synced = '';
  if (typeof hbConnected_ === 'function' && hbConnected_()) {
    try { syncHomebase_(Math.max(CONFIG.HOMEBASE_SYNC_DAYS || 3, now.getDate() - 1)); synced = 'ok'; }
    catch (e) { synced = String(e.message || e); }
  }
  const r = rescoreAttendance_(from);
  try { clearMgrCache_(); markScoresDirty_(); } catch (e) { /* fine */ }
  let sum = null;
  try { sum = synced === 'ok' ? JSON.parse(PropertiesService.getScriptProperties().getProperty('HB_LAST_SUM') || 'null') : null; } catch (e) { sum = null; }
  return { ok: true, changed: r.changed, summary: sum ? { clockIns: sum.clockIns, from: niceDate_(sum.from), to: niceDate_(sum.to), on: sum.counts.on, late: sum.counts.late + sum.counts.grace,
      missed: sum.counts.missed, unmatched: sum.unmatched || [], locations: sum.locations || [], matched: sum.matched || [] } : null,
    message: 'Re-checked ' + r.rows + ' clock-ins since ' + niceDate_(from) + ': ' + r.changed + ' changed.' +
    (synced && synced !== 'ok' ? ' (Couldn’t get new clock-ins from Homebase right now, so the ones already saved were used.)' : '') };
}
/** Recomputes Expected Start, Minutes Late and Status for Attendance rows from a date on. Keeps Excused and notes. */
function rescoreAttendance_(fromKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
  if (!sh || sh.getLastRow() < 2) return { rows: 0, changed: 0 };
  const rules = readStartTimes_();
  const todayKey = dateKey_(new Date());
  const dates = [];
  for (let d = keyToDate_(fromKey); dateKey_(d) <= todayKey; d = addDays_(d, 1)) dates.push(dateKey_(d));
  const expected = expectedPeople_(dates, readRoster_(), rules);
  const n = sh.getLastRow() - 1;
  const raw = sh.getRange(2, 1, n, 8).getValues(), disp = sh.getRange(2, 1, n, 8).getDisplayValues();
  let rows = 0, changed = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    raw.forEach(function (r, i) {
      const dk = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(disp[i][1]);
      const person = String(r[2] || '').trim();
      if (!dk || dk < fromKey || !person) return;
      rows++;
      const startMin = startTimeFor_(rules, dk, person);
      const inMin = parseClockMin_(disp[i][5]);
      let st = attStatus_(inMin, startMin);
      if (dk === todayKey && inMin == null) st = { status: ATT_STATUS.WAITING, late: '' };
      if (!expected[dk + '|' + person]) st = { status: inMin == null ? ATT_STATUS.OFF : ATT_STATUS.EXTRA, late: '' }; // optional day
      const next = [minLabel_(startMin), disp[i][5], st.late === '' ? '' : st.late, st.status];
      const cur = [disp[i][4], disp[i][5], disp[i][6], disp[i][7]];
      if (parseClockMin_(cur[0]) === startMin && String(cur[2]) === String(next[2]) && cur[3] === next[3]) return;
      sh.getRange(i + 2, 5, 1, 4).setValues([next]);
      changed++;
    });
  } finally { lock.releaseLock(); }
  if (changed) {
    try { CacheService.getScriptCache().remove('scoreboard'); bumpVersion_('activity'); } catch (e) { /* fine */ }
  }
  return { rows: rows, changed: changed };
}
