/* ============================== On time (Homebase clock-ins) ============================== */
/*
 * Office pastes or imports the Homebase timesheet export into the "Homebase Import" tab. Processing it
 * fills the "Attendance" tab: one row per person per day they were on a crew (or clocked in), with
 * Status On time / Late (grace) / Late / Missed clock-in. Managers tick Excused to void any lateness.
 * Week (Mon-Sun) rules: one late of 1-5 min = warning; a 2nd late, a late over 5 min, or a missed
 * clock-in loses the week.
 */
const ATT_STATUS = { ON: 'On time', GRACE: 'Late (grace)', LATE: 'Late', MISSED: 'Missed clock-in', WAITING: 'Not in yet', EXTRA: 'Extra day', OFF: 'Not scheduled' };
/** Days that count: someone is expected when they're on a truck that day or have a start time set for that day. */
function attCounts_(st) { return !!st && st !== ATT_STATUS.WAITING && st !== ATT_STATUS.EXTRA && st !== ATT_STATUS.OFF; }
/** A start time set for this person on this day: their own one-day row, or their regular days (Settings > Start times). */
function hasSetTime_(rules, dk, person) {
  const p = String(person || '').toLowerCase(), dow = keyToDate_(dk).getDay();
  return rules.some(function (r) {
    if (!r.person || r.person.toLowerCase() !== p) return false;
    if (r.dateKey) return r.dateKey === dk;
    return r.every || (r.dows && r.dows.indexOf(dow) !== -1);
  });
}
/** Who is expected to clock in each day: { 'dk|name': true } — on a truck crew, or a start time set for them that day. */
function expectedPeople_(dates, roster, rules) {
  const out = {};
  if (!dates.length) return out;
  const sched = readSchedule_(dates[0], dates[dates.length - 1]);
  const active = roster.filter(function (r) { return r.active; });
  dates.forEach(function (dk) {
    const day = sched[dk];
    if (day) day.vehicles.forEach(function (v) {
      if (!v.jobs.some(function (j) { return !isExcluded_(j); })) return;
      parseCrew_(v.crewText, roster).members.forEach(function (m) { out[dk + '|' + m.name] = true; });
    });
    active.forEach(function (r) { if (hasSetTime_(rules, dk, r.name)) out[dk + '|' + r.name] = true; });
  });
  return out;
}

function attendanceSheet_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, CONFIG.ATTENDANCE_TAB, ATTENDANCE_HEADERS);
  ensureHeaders_(sh, ATTENDANCE_HEADERS);
  return sh;
}

const MONTHS_ = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };

/** "10/30/2026", "2026-10-30", "Oct 30, 2026", "Fri, Oct 30" (with or without a time) -> "2026-10-30". */
function parseDateKey_(text) {
  const s = String(text || '');
  let m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]);
  m = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (m) return (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + pad2_(m[1]) + '-' + pad2_(m[2]);
  m = s.match(/([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?(?:\s+(\d{4}))?/);
  if (m && MONTHS_[m[1].toLowerCase()]) {
    const mon = MONTHS_[m[1].toLowerCase()];
    let y = m[3] ? Number(m[3]) : new Date().getFullYear();
    if (!m[3] && mon > new Date().getMonth() + 2) y -= 1;
    return y + '-' + pad2_(mon) + '-' + pad2_(m[2]);
  }
  return '';
}
function pad2_(n) { return String(n).padStart(2, '0'); }

/** "9:02 AM", "09:02", "9:02:30 PM", "2026-10-30 09:02" -> minutes after midnight. */
function parseClockMin_(text) {
  const m = String(text || '').match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap])?\.?m?\.?/i);
  if (!m) return null;
  let h = Number(m[1]);
  const ap = m[3] ? m[3].toLowerCase() : '';
  if (ap === 'p' && h < 12) h += 12;
  if (ap === 'a' && h === 12) h = 0;
  return h * 60 + Number(m[2]);
}
function minLabel_(min) { return min == null ? '' : clock12_(pad2_(Math.floor(min / 60)) + ':' + pad2_(min % 60)); }

function mondayKey_(dk) {
  const d = keyToDate_(dk);
  const back = (d.getDay() + 6) % 7;
  return dateKey_(addDays_(d, -back));
}

/** Reads the pasted Homebase export: finds the header row and the name / date / clock-in columns. */
function readHomebaseImport_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.HOMEBASE_TAB);
  if (!sh || sh.getLastRow() < 2) return { rows: [], error: 'The Homebase Import tab is empty.' };
  return homebaseRows_(sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues());
}
/** Clock-ins from a Homebase timesheet export (the tab, or an uploaded file). */
function homebaseRows_(vals) {
  const find = function (hdr, tests) {
    for (let t = 0; t < tests.length; t++) {
      const i = hdr.findIndex(function (h) { return tests[t].test(h); });
      if (i !== -1) return i;
    }
    return -1;
  };
  for (let hr = 0; hr < Math.min(10, vals.length); hr++) {
    const hdr = vals[hr].map(function (h) { return String(h).trim().toLowerCase(); });
    // A header row holds column names, never dates or amounts (a data row with the state "IN" isn't a header).
    if (hdr.some(function (h) { return /\d{1,2}\/\d{1,2}\/\d{2,4}|^\$?-?[\d,]+(\.\d+)?$|\d{1,2}:\d{2}/.test(h); })) continue;
    const inCol = find(hdr, [/^clock.?in( time)?$/, /clock.?in/, /^time in$/, /punch.?in/, /^in$/, /^actual start/]);
    const nameCol = find(hdr, [/^(employee|employee name|name|team member|full name|staff|worker)$/, /employee/, /^name/]);
    const firstCol = find(hdr, [/^first( name)?$/]);
    const lastCol = find(hdr, [/^last( name)?$/]);
    if (inCol === -1 || (nameCol === -1 && firstCol === -1)) continue;
    const dateCol = find(hdr, [/^date$/, /shift date|work date|^day$/, /date/]);
    const rows = [];
    vals.slice(hr + 1).forEach(function (r) {
      const name = nameCol !== -1 ? String(r[nameCol]).trim() : (String(r[firstCol]).trim() + ' ' + (lastCol !== -1 ? String(r[lastCol]).trim() : '')).trim();
      if (!name || /^total/i.test(name)) return;
      const dk = parseDateKey_(dateCol !== -1 ? r[dateCol] : '') || parseDateKey_(r[inCol]);
      if (!dk) return;
      rows.push({ hbName: name, dateKey: dk, inMin: parseClockMin_(r[inCol]) });
    });
    return { rows: rows, error: rows.length ? '' : 'Found the columns but no rows with a date.', found: true, headerRow: hr };
  }
  return { rows: [], error: 'Could not find a name column and a clock-in column in the first 10 rows of the Homebase Import tab.' };
}

/** Links a Homebase name to a roster name: Homebase Name column, then full name, then first name. */
/** Common nicknames -> the given name Homebase usually has ("Liz" is Elizabeth). */
const NICKNAMES = { libby: 'elizabeth', liz: 'elizabeth', lizzy: 'elizabeth', beth: 'elizabeth', betty: 'elizabeth', eliza: 'elizabeth',
  bob: 'robert', rob: 'robert', bobby: 'robert', robbie: 'robert', bill: 'william', will: 'william', billy: 'william', willy: 'william', liam: 'william',
  jim: 'james', jimmy: 'james', jamie: 'james', mike: 'michael', mikey: 'michael', dave: 'david', chris: 'christopher', matt: 'matthew',
  tony: 'anthony', joe: 'joseph', joey: 'joseph', nick: 'nicholas', dan: 'daniel', danny: 'daniel', tom: 'thomas', tommy: 'thomas',
  jon: 'jonathan', johnny: 'john', jack: 'john', steve: 'steven', sam: 'samuel', ben: 'benjamin', alex: 'alexander', andy: 'andrew',
  drew: 'andrew', josh: 'joshua', zach: 'zachary', jake: 'jacob', kate: 'katherine', katie: 'katherine', kat: 'katherine', kathy: 'katherine',
  jen: 'jennifer', jenny: 'jennifer', sue: 'susan', patty: 'patricia', trish: 'patricia', meg: 'margaret', maggie: 'margaret', peggy: 'margaret',
  becky: 'rebecca', vicky: 'victoria', abby: 'abigail', gabby: 'gabrielle', manny: 'manuel', pepe: 'jose', ed: 'edward', eddie: 'edward',
  greg: 'gregory', larry: 'lawrence', jerry: 'gerald', terry: 'terrence', rick: 'richard', ricky: 'richard', dick: 'richard',
  ron: 'ronald', don: 'donald', ken: 'kenneth', kenny: 'kenneth', tim: 'timothy', pete: 'peter', fred: 'frederick', frank: 'francis',
  charlie: 'charles', chuck: 'charles', hank: 'henry', harry: 'henry', al: 'albert', ray: 'raymond', gene: 'eugene', vince: 'vincent' };
function givenName_(first) { const f = String(first || '').toLowerCase().replace(/[^a-z]/g, ''); return NICKNAMES[f] || f; }

function homebaseMatcher_(roster) {
  const byId = {}, byHb = {}, byName = {}, byFirst = {};
  roster.forEach(function (r) {
    if (r.hbId) byId[r.hbId] = r.name;
    if (r.hbName) byHb[r.hbName.toLowerCase()] = r.name;
    [r.name].concat(r.aliases || []).forEach(function (n) {
      byName[n.toLowerCase()] = r.name;
      const f = n.split(/\s+/)[0].toLowerCase();
      byFirst[f] = byFirst[f] === undefined || byFirst[f] === r.name ? r.name : null; // null = two people share it
    });
  });
  const byGiven = {};
  roster.forEach(function (r) {
    [r.name].concat(r.aliases || []).forEach(function (n) {
      const g = givenName_(n.split(/\s+/)[0]);
      if (g) byGiven[g] = byGiven[g] === undefined || byGiven[g] === r.name ? r.name : null;
    });
  });
  return function (hbName, hbId) {
    if (hbId && byId[String(hbId)]) return byId[String(hbId)];
    const k = String(hbName).trim().toLowerCase().replace(/\s+/g, ' ');
    if (byHb[k]) return byHb[k];
    if (byName[k]) return byName[k];
    const first = k.split(' ')[0];
    return byFirst[first] || byGiven[givenName_(first)] || '';
  };
}

/**
 * Start Times tab. Each row: Date (or days) · Start Time · Person (blank = everyone) · Note.
 *  - A date: that day only ("11/26/2026"), for one person or everyone.
 *  - Days, for one person: "Every day", "Mon-Fri", "Weekdays", "Weekends", "Sat", "Mon, Wed, Fri" — a standing start time
 *    (e.g. someone who rides the bus starts at 8:15 every day).
 * Which one counts, for a person on a day: their own row for that date › everyone's row for that date ›
 * their weekday row › their every-day row › the default start time in Settings.
 */
function startTimeFor_(rules, dk, person) {
  const p = String(person || '').toLowerCase();
  const dow = keyToDate_(dk).getDay();
  let dayAll = null, mineDow = null, mineEvery = null;
  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    const mine = r.person && r.person.toLowerCase() === p;
    if (r.dateKey) {
      if (r.dateKey !== dk) continue;
      if (mine) return r.min;
      if (!r.person) dayAll = r.min;
    } else if (mine) {
      if (r.every) mineEvery = r.min;
      else if (r.dows && r.dows.indexOf(dow) !== -1) mineDow = r.min;
    }
  }
  if (dayAll != null) return dayAll;
  if (mineDow != null) return mineDow;
  if (mineEvery != null) return mineEvery;
  return parseClockMin_(CONFIG.DEFAULT_START_TIME);
}
/** "Every day" / "Mon-Fri" / "Weekdays" / "Sat, Sun" -> { every } or { dows: [0-6] }; null if it isn't days. */
function parseStartDays_(txt) {
  const t = String(txt || '').trim().toLowerCase();
  if (!t || /^(every ?day|daily|always|all( days)?)$/.test(t)) return { every: true };
  if (/^week ?days?$/.test(t)) return { dows: [1, 2, 3, 4, 5] };
  if (/^week ?ends?$/.test(t)) return { dows: [0, 6] };
  const names = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
  const day = function (w) { const i = names.indexOf(String(w).trim().slice(0, 3)); return i; };
  const out = [];
  const parts = t.split(/\s*(?:,|;|&|\band\b|\/)\s*/).filter(String);
  for (let i = 0; i < parts.length; i++) {
    const m = parts[i].match(/^([a-z]+)\.?\s*(?:-|–|to|thru|through)\s*([a-z]+)\.?$/);
    if (m) {
      const a = day(m[1]), b = day(m[2]);
      if (a < 0 || b < 0) return null;
      for (let d = a; ; d = (d + 1) % 7) { out.push(d); if (d === b) break; }
    } else {
      const d = day(parts[i].replace(/s$/, ''));
      if (d < 0) return null;
      out.push(d);
    }
  }
  return out.length ? { dows: out } : null;
}
function readStartTimes_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.START_TIMES_TAB);
  if (sh && sh.getLastRow() >= 1 && typeof stFixHeader_ === 'function') { try { stFixHeader_(sh); } catch (e) { /* fine */ } }
  if (!sh || sh.getLastRow() < 2) return [];
  const roster = readRoster_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues().map(function (r) {
    const person = String(r[2] || '').trim() ? rosterName_(r[2], roster) : '';
    const dk = parseDateKey_(r[0]);
    const days = dk ? null : parseStartDays_(r[0]);
    return { dateKey: dk || '', every: !!(days && days.every), dows: days && days.dows ? days.dows : null, min: parseClockMin_(r[1]), person: person };
  }).filter(function (r) { return r.min != null && (r.dateKey || (r.person && (r.every || r.dows))); }); // days need a person; everyone's daily start is in Settings
}

function attStatus_(inMin, startMin) {
  if (inMin == null) return { status: ATT_STATUS.MISSED, late: '' };
  const late = inMin - startMin;
  if (late <= 0) return { status: ATT_STATUS.ON, late: 0 };
  if (late <= CONFIG.GRACE_MINUTES) return { status: ATT_STATUS.GRACE, late: late };
  return { status: ATT_STATUS.LATE, late: late };
}

/** Builds / updates the Attendance tab from the import. Keeps managers' Excused ticks and notes. */
function processHomebase_(src) {
  const imp = src || readHomebaseImport_();
  const todayKey = dateKey_(new Date());
  if (imp.error) return { ok: false, message: imp.error };
  if (!imp.rows.length && !imp.fromKey) return { ok: false, message: 'No Homebase rows to process.' };
  const roster = readRoster_();
  const match = homebaseMatcher_(roster);
  const rules = readStartTimes_();
  const unmatched = {};
  const clock = {}; // dateKey|person -> earliest minute (or null)
  imp.rows.forEach(function (r) {
    const person = match(r.hbName, r.hbId);
    if (!person) { unmatched[r.hbName || ('Homebase employee #' + r.hbId)] = true; return; }
    const k = r.dateKey + '|' + person;
    if (!(k in clock) || (r.inMin != null && (clock[k] == null || r.inMin < clock[k]))) clock[k] = r.inMin;
    clock[k + '#hb'] = r.hbName;
  });
  // The API gives a date range (days nobody clocked in still count); a pasted export only has its own dates.
  const dateSet = imp.rows.reduce(function (o, r) { o[r.dateKey] = 1; return o; }, {});
  if (imp.fromKey) {
    for (let d = keyToDate_(imp.fromKey); dateKey_(d) <= imp.toKey; d = addDays_(d, 1)) dateSet[dateKey_(d)] = 1;
  }
  const dates = Object.keys(dateSet).filter(function (dk) { return dk <= todayKey; }).sort();
  if (!dates.length) return { ok: false, message: 'No past or current dates in the Homebase data.' };
  // Expected: on a truck that day, or a start time set for them that day (weekends and other days off are optional).
  // Clock-ins on other days are kept as "Extra day" and don't count for or against anyone.
  const expected = expectedPeople_(dates, roster, rules);
  const keys = {};
  Object.keys(expected).forEach(function (k) { keys[k] = true; });
  Object.keys(clock).forEach(function (k) { if (k.indexOf('#') === -1) keys[k] = true; });

  const sh = attendanceSheet_();
  const existing = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, ATTENDANCE_HEADERS.length).getValues().forEach(function (r, i) {
      const dk = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
      existing[dk + '|' + r[2]] = { row: i + 2, excused: r[8] === true, note: r[9], sig: String(r[5]) + '|' + String(r[7]) };
    });
  }
  const now = new Date();
  const appends = [];
  let counts = { on: 0, grace: 0, late: 0, missed: 0, waiting: 0, extra: 0 };
  let changed = 0;
  Object.keys(keys).sort().forEach(function (k) {
    const parts = k.split('|');
    const dk = parts[0], person = parts[1];
    const startMin = startTimeFor_(rules, dk, person);
    const inMin = k in clock ? clock[k] : null;
    let st = attStatus_(inMin, startMin);
    // Today isn't over: no clock-in yet is "Not in yet" (it doesn't count) until tomorrow's sync settles it.
    if (dk === todayKey && inMin == null) st = { status: ATT_STATUS.WAITING, late: '' };
    if (!expected[k]) st = { status: ATT_STATUS.EXTRA, late: '' };
    counts[st.status === ATT_STATUS.ON ? 'on' : st.status === ATT_STATUS.GRACE ? 'grace' : st.status === ATT_STATUS.LATE ? 'late' : st.status === ATT_STATUS.WAITING ? 'waiting' : st.status === ATT_STATUS.EXTRA ? 'extra' : 'missed']++;
    const prev = existing[k];
    if (!prev || prev.sig !== minLabel_(inMin) + '|' + st.status) changed++;
    const row = [keyToDate_(mondayKey_(dk)), keyToDate_(dk), person, clock[k + '#hb'] || '', minLabel_(startMin), minLabel_(inMin),
      st.late === '' ? '' : st.late, st.status, prev ? prev.excused : false, prev ? prev.note : '', now];
    if (prev) sh.getRange(prev.row, 1, 1, row.length).setValues([row]);
    else appends.push(row);
  });
  if (appends.length) {
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, appends.length, ATTENDANCE_HEADERS.length).setValues(appends);
    sh.getRange(start, 9, appends.length, 1).insertCheckboxes();
    sh.getRange(start, 1, appends.length, 2).setNumberFormat('ddd m/d/yyyy');
  }
  if (changed) {
    CacheService.getScriptCache().remove('scoreboard');
    try { bumpVersion_('activity'); } catch (e) { /* phones just refresh a little later */ }
  }
  const names = Object.keys(unmatched);
  try { PropertiesService.getScriptProperties().setProperty('HB_UNMATCHED', JSON.stringify(names.slice(0, 80))); } catch (e) { /* fine */ }
  let locs = [];
  try { locs = JSON.parse(PropertiesService.getScriptProperties().getProperty('HB_LAST_LOCS') || '[]'); } catch (e) { locs = []; }
  try { PropertiesService.getScriptProperties().setProperty('HB_LAST_SUM', JSON.stringify({ clockIns: imp.rows.length, from: dates[0], to: dates[dates.length - 1], counts: counts, unmatched: names.slice(0, 40), locations: locs, matched: matchedPeople_(clock) })); } catch (e) { /* fine */ }
  return {
    ok: true,
    changed: changed,
    message: 'Processed ' + imp.rows.length + ' Homebase clock-ins (' + niceDate_(dates[0]) + ' to ' + niceDate_(dates[dates.length - 1]) + ').\n' +
      counts.on + ' on time, ' + counts.grace + ' late within 5 min, ' + counts.late + ' late, ' + counts.missed + ' missed clock-ins' +
      (counts.waiting ? ', ' + counts.waiting + ' not in yet today' : '') + (counts.extra ? ', ' + counts.extra + ' extra (optional) days' : '') + '.' +
      (names.length ? '\n\nClocked in but not on the Crew Roster (fine for office or warehouse staff; if one is crew, put this exact name in their roster row\'s "Homebase Name" column):\n- ' + names.join('\n- ') : ''),
  };
}

/** Who had at least one clock-in matched in this sync, with how many days (for the Re-check result). */
function matchedPeople_(clock) {
  const n = {};
  Object.keys(clock).forEach(function (k) { if (k.indexOf('#') !== -1) return; const p = k.split('|')[1]; n[p] = (n[p] || 0) + 1; });
  return Object.keys(n).sort().map(function (p) { return p + ' ' + n[p]; });
}

function processHomebaseMenu() {
  const r = processHomebase_();
  SpreadsheetApp.getUi().alert(r.message);
}

/* ============================== Homebase API ============================== */
/*
 * With an API key, clock-ins come straight from Homebase: every morning the last 7 days are re-synced (so
 * edits made in Homebase are picked up) and, between 6 AM and noon, today's clock-ins are pulled every
 * 15 minutes so the scoreboard is live. The pasted-import tab still works as a backup.
 * The key lives in Script Properties (only editors of this script can see it), never in a sheet or the code.
 */
const HB = { KEY: 'HB_API_KEY', LOC: 'HB_LOCATION', LOC_NAME: 'HB_LOCATION_NAME', LAST: 'HB_LAST_SYNC', ERR: 'HB_LAST_ERROR', FAILS: 'HB_FAILS' };

function hbProps_() { return PropertiesService.getScriptProperties(); }
function hbConnected_() { const p = hbProps_(); return !!(p.getProperty(HB.KEY) && p.getProperty(HB.LOC)); }

/** One GET to the Homebase API. Retries on the rate limit (60 requests a minute). */
function hbFetch_(path, params, key) {
  key = key || hbProps_().getProperty(HB.KEY);
  if (!key) throw new Error('Homebase is not connected. Use Job Reports > Homebase > Connect Homebase.');
  const qs = Object.keys(params || {}).filter(function (k) { return params[k] !== '' && params[k] != null; })
    .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).join('&');
  const url = /^https?:/.test(path) ? path : CONFIG.HOMEBASE_API_BASE + path + (qs ? '?' + qs : '');
  for (let attempt = 0; attempt < 4; attempt++) {
    const res = UrlFetchApp.fetch(url, {
      method: 'get',
      muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + key, Accept: 'application/vnd.homebase-v1+json' },
    });
    const code = res.getResponseCode();
    if (code === 429) { Utilities.sleep(5000 * (attempt + 1)); continue; }
    if (code === 401 || code === 403) throw new Error('Homebase rejected the API key (' + code + '). Check the key, or that your plan includes API access.');
    if (code === 404) { const e = new Error('Not found: ' + path); e.status = 404; throw e; }
    if (code >= 300) throw new Error('Homebase error ' + code + ': ' + res.getContentText().slice(0, 200));
    const headers = res.getAllHeaders();
    let link = '';
    Object.keys(headers).forEach(function (h) { if (h.toLowerCase() === 'link') link = String(headers[h]); });
    const text = res.getContentText();
    return { data: text ? JSON.parse(text) : null, link: link };
  }
  throw new Error('Homebase rate limit: try again in a minute.');
}

/** Follows pagination ("Link: <...>; rel=next") and returns every item. */
function hbGetAll_(path, params, key, listKey) {
  const out = [];
  const per = 100;
  let next = null;
  let page = 1;
  let size = 0;          // how many Homebase actually sends per page (it may send fewer than asked for)
  let firstSig = '';
  for (let guard = 0; guard < 80; guard++) {
    let r;
    try { r = next ? hbFetch_(next, null, key) : hbFetch_(path, Object.assign({}, params, { page: page, per_page: per }), key); }
    catch (e) { if (e.status === 404 && (page > 1 || next)) break; throw e; } // Homebase answers Not found past the last page
    const d = r.data;
    const list = Array.isArray(d) ? d : (d && (d[listKey] || d.data || d.items)) || [];
    if (!list.length) break;
    // The same first item as page 1 again means the page number is being ignored: stop instead of looping.
    const sig = JSON.stringify(list[0]).slice(0, 200);
    if (page > 1 && !next && sig === firstSig) break;
    if (page === 1 && !next) firstSig = sig;
    list.forEach(function (x) { out.push(x); });
    const m = r.link.match(/<([^>]+)>\s*;\s*rel="?next"?/);
    if (m) { next = m[1]; continue; }
    if (r.link && !next) break; // a Link header without "next" = last page
    if (next) break;            // followed links and the last one had no "next"
    if (!size) size = list.length;
    if (list.length < size) break; // a short page is the last one
    page++;
  }
  return out;
}

function hbLocations_(key) { return hbGetAll_('/locations', {}, key, 'locations'); }

function hbEmployees_() {
  const seen = {}, out = [];
  hbAllLocations_().forEach(function (l) {
    let list = [];
    try { list = hbGetAll_('/locations/' + l.id + '/employees', { with_archived: false }, null, 'employees'); } catch (e) { if (l.id === hbLocation_()) throw e; }
    list.forEach(function (e) { const k = String(e.id); if (!seen[k]) { seen[k] = 1; out.push(e); } });
  });
  return out;
}
/** Every Homebase location this API key can see ({ id, name }); the saved one first. Crews may clock in under a different location than the office. */
let HB_LOCS_MEMO = null;
function hbAllLocations_() {
  if (HB_LOCS_MEMO) return HB_LOCS_MEMO;
  const main = hbLocation_();
  let list = [];
  try { list = hbLocations_().map(function (l) { return { id: String(l.uuid || l.id), name: String(l.name || '') }; }).filter(function (l) { return l.id && l.id !== 'undefined'; }); } catch (e) { list = []; }
  const mainName = hbProps_().getProperty(HB.LOC_NAME) || '';
  if (!list.some(function (l) { return l.id === main; })) list.unshift({ id: main, name: mainName });
  list.sort(function (a, b) { return (a.id === main ? -1 : 0) - (b.id === main ? -1 : 0); });
  return (HB_LOCS_MEMO = list);
}

/** The saved location, checked: a missing or stale one is replaced by the account's first location (uuid or id). */
function hbLocation_() {
  const props = hbProps_();
  let loc = props.getProperty(HB.LOC) || '';
  if (loc && loc !== 'undefined' && loc !== 'null' && props.getProperty('HB_LOC_OK') === loc) return loc;
  let ok = false;
  if (loc && loc !== 'undefined' && loc !== 'null') { try { hbFetch_('/locations/' + loc, {}); ok = true; } catch (e) { if (e.status !== 404) throw e; } }
  if (!ok) {
    const locs = hbLocations_();
    const name = props.getProperty(HB.LOC_NAME) || '';
    const hit = locs.filter(function (l) { return name && l.name === name; })[0] || locs[0];
    if (!hit) throw new Error('Homebase returned no locations for this API key.');
    loc = String(hit.uuid || hit.id);
    props.setProperty(HB.LOC, loc);
    if (hit.name) props.setProperty(HB.LOC_NAME, String(hit.name));
  }
  props.setProperty('HB_LOC_OK', loc);
  return loc;
}
/**
 * Timecards whose clock-in falls between two dates (inclusive), as rows the attendance code understands.
 * Homebase has answered "Not found" on some accounts, so the known ways of asking are tried in turn and the one
 * that works is remembered.
 */
function hbRows_(fromKey, toKey) {
  const props = hbProps_();
  const waysFor = function (loc, from, end) {
    return [
      { id: 'loc', path: '/locations/' + loc + '/timecards', params: { start_date: from, end_date: end, date_filter: 'clock_in' } },
      { id: 'loc-plain', path: '/locations/' + loc + '/timecards', params: { start_date: from, end_date: end } },
      { id: 'top', path: '/timecards', params: { location_uuid: loc, start_date: from, end_date: end, date_filter: 'clock_in' } },
      { id: 'top-plain', path: '/timecards', params: { start_date: from, end_date: end } },
    ];
  };
  // One day per request: Homebase hands back at most one page (100) per request, so a month asked for at once was cut off.
  const days = [];
  for (let d = keyToDate_(fromKey); dateKey_(d) <= toKey; d = addDays_(d, 1)) days.push(dateKey_(d));
  const cards = [], seenCard = {}, perLoc = [];
  let anyOk = false, lastErr = null, fullDays = 0;
  const tried = [];
  hbAllLocations_().forEach(function (l) {
    let way = props.getProperty('HB_TC_WAY');
    let n = 0, ok = false;
    for (let i = 0; i < days.length; i++) {
      const dk = days[i], end = dateKey_(addDays_(keyToDate_(dk), 1));
      const ways = waysFor(l.id, dk, end);
      ways.sort(function (a, b) { return (a.id === way ? -1 : 0) - (b.id === way ? -1 : 0); });
      let got = null;
      for (let j = 0; j < ways.length && got === null; j++) {
        try {
          got = hbGetAll_(ways[j].path, ways[j].params, null, 'timecards');
          if (ways[j].id !== way) { way = ways[j].id; props.setProperty('HB_TC_WAY', way); }
        } catch (e) {
          if (e.status !== 404) { lastErr = e; break; }
          tried.push(ways[j].path.replace(l.id, '{location}'));
        }
      }
      if (got === null) { if (lastErr || !ok && i === 0) break; continue; }
      ok = true;
      if (got.length >= 100 && got.length % 100 === 0) fullDays++; // a day that filled whole pages: worth knowing
      got.forEach(function (c) {
        if (!c) return;
        const k = c.id != null ? 'id' + c.id : String(c.user_id) + '|' + String(c.clock_in);
        if (seenCard[k]) return;
        seenCard[k] = 1; cards.push(c); n++;
      });
    }
    if (ok) anyOk = true;
    perLoc.push({ name: l.name || l.id, count: ok ? n : null });
  });
  try { props.setProperty('HB_LAST_LOCS', JSON.stringify(perLoc.slice(0, 12))); props.setProperty('HB_FULL_DAYS', String(fullDays)); } catch (e) { /* fine */ }
  if (!anyOk) {
    if (lastErr) throw lastErr;
    throw new Error('Homebase answered Not found for clock-ins (tried ' + tried.join(', ') + '). Use Job Reports > Homebase > Test Homebase connection and send the result.');
  }
  // Timecards may carry only the user's id: look names up so nicknames still match (Liz = Elizabeth), and turn the
  // user id into the employee id the People in Homebase screen links to.
  const names = {}, empOf = {};
  try {
    hbEmployees_().forEach(function (e) {
      const n = (String(e.first_name || '') + ' ' + String(e.last_name || '')).trim();
      names['e' + String(e.id)] = n;
      if (e.user_id != null) { names['u' + String(e.user_id)] = n; empOf[String(e.user_id)] = String(e.id); }
    });
  } catch (e) { /* ids only */ }
  const rows = [];
  cards.forEach(function (c) {
    if (!c || !c.clock_in) return;
    const t = new Date(c.clock_in);
    if (isNaN(t.getTime())) return;
    const dk = dateKey_(t);
    if (dk < fromKey || dk > toKey) return;
    const u = c.user || c.employee || {};
    const uid = c.user_id != null ? String(c.user_id) : (u.id != null ? String(u.id) : '');
    const own = (String(c.first_name || u.first_name || '') + ' ' + String(c.last_name || u.last_name || '')).trim() || String(c.name || u.name || '').trim();
    rows.push({
      hbName: own || names['u' + uid] || names['e' + uid] || '',
      hbId: empOf[uid] || uid,
      dateKey: dk,
      inMin: parseClockMin_(Utilities.formatDate(t, tz_(), 'HH:mm')),
    });
  });
  return rows;
}

/** Pulls the last N days (0 = today only) from the API and updates the Attendance tab. */
function syncHomebase_(daysBack) {
  const props = hbProps_();
  const toKey = dateKey_(new Date());
  const fromKey = dateKey_(addDays_(new Date(), -daysBack));
  try {
    const rows = hbRows_(fromKey, toKey);
    const res = processHomebase_({ rows: rows, error: '', fromKey: fromKey, toKey: toKey });
    props.setProperty(HB.LAST, new Date().toISOString());
    props.deleteProperty(HB.ERR);
    props.setProperty(HB.FAILS, '0');
    return res;
  } catch (e) {
    props.setProperty(HB.ERR, new Date().toISOString() + ' ' + e.message);
    props.setProperty(HB.FAILS, String(Number(props.getProperty(HB.FAILS) || 0) + 1));
    throw e;
  }
}

/** Every 15 minutes (trigger): during the morning window, refresh today's clock-ins. */
function homebaseLiveSync() {
  if (!hbConnected_()) return;
  const hour = Number(Utilities.formatDate(new Date(), tz_(), 'H'));
  if (hour < CONFIG.LIVE_SYNC_FROM_HOUR || hour >= CONFIG.LIVE_SYNC_TO_HOUR) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try { syncHomebase_(0); } catch (e) { console.error('Homebase live sync: ' + e.message); } finally { lock.releaseLock(); }
}

/** Fills the roster's Homebase Name / Homebase ID from Homebase's employee list. Never overwrites a filled-in ID. */
function linkHomebaseEmployees_() {
  const emps = hbEmployees_().map(function (e) {
    return { id: String(e.id), name: (String(e.first_name || '') + ' ' + String(e.last_name || '')).trim(), first: String(e.first_name || '').trim().toLowerCase(),
      pin: e.job && e.job.pin != null ? String(e.job.pin).trim() : '' };
  }).filter(function (e) { return e.name; });
  hbPinsById_ = {};
  emps.forEach(function (e) { if (e.pin) hbPinsById_[e.id] = e.pin; });
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.ROSTER_TAB);
  ensureHeaders_(sh, ROSTER_HEADERS);
  const last = sh.getLastRow();
  if (last < 2) return { linked: 0, missing: [], total: emps.length };
  const vals = sh.getRange(2, 1, last - 1, 6).getValues();
  const firstCount = {};
  emps.forEach(function (e) { firstCount[e.first] = (firstCount[e.first] || 0) + 1; });
  const usedIds = {};
  vals.forEach(function (r) { if (String(r[5]).trim()) usedIds[String(r[5]).trim()] = true; });
  let linked = 0;
  const missing = [];
  vals.forEach(function (r, i) {
    const name = String(r[0]).trim();
    if (!name || String(r[5]).trim()) return;
    const hbName = String(r[4]).trim().toLowerCase();
    const full = name.toLowerCase();
    const first = full.split(/\s+/)[0];
    const hit = emps.find(function (e) { return !usedIds[e.id] && hbName && e.name.toLowerCase() === hbName; }) ||
      emps.find(function (e) { return !usedIds[e.id] && e.name.toLowerCase() === full; }) ||
      (full.indexOf(' ') === -1 && firstCount[first] === 1 ? emps.find(function (e) { return !usedIds[e.id] && e.first === first; }) : null) ||
      (function () { // a nickname: Liz -> Elizabeth, when only one Homebase employee has that given name
        const g = givenName_(first);
        const L = emps.filter(function (e) { return !usedIds[e.id] && givenName_(e.first) === g; });
        return full.indexOf(' ') === -1 && g !== first && L.length === 1 ? L[0] : null;
      })();
    if (!hit) { if (r[2] === true || /^(y|yes|true|x)$/i.test(String(r[2]))) missing.push(name); return; }
    usedIds[hit.id] = true;
    sh.getRange(i + 2, 5, 1, 2).setValues([[hit.name, hit.id]]);
    linked++;
  });
  // Clock-in PINs come straight from Homebase when it shares them (never written to the sheet).
  try { importHomebasePins_(sh); } catch (e) { console.error('Homebase PINs: ' + e); }
  return { linked: linked, missing: missing, total: emps.length };
}

function linkSummary_(r) {
  return 'Linked ' + r.linked + ' crew member(s) to Homebase (' + r.total + ' Homebase employees found).' +
    (r.missing.length ? '\n\nStill not linked (nickname or name differs). Type their name exactly as it is in Homebase in the roster\'s "Homebase Name" column, then run Link again:\n- ' + r.missing.join('\n- ') : '\nEvery active crew member is linked.');
}

/* ---------- Menu actions ---------- */

function connectHomebase() {
  const ui = SpreadsheetApp.getUi();
  const props = hbProps_();
  const ans = ui.prompt('Connect Homebase',
    'Paste the Homebase API key (from a Homebase admin account). It is stored privately in this script\'s settings, not in the sheet.',
    ui.ButtonSet.OK_CANCEL);
  if (ans.getSelectedButton() !== ui.Button.OK) return;
  const key = ans.getResponseText().trim().replace(/^Bearer\s+/i, '');
  if (!key) return;
  let locs;
  try { locs = hbLocations_(key); } catch (e) { ui.alert('Could not connect: ' + e.message); return; }
  if (!locs.length) { ui.alert('The key works, but Homebase returned no locations for it.'); return; }
  let loc = locs[0];
  if (locs.length > 1) {
    const pick = ui.prompt('Which Homebase location?',
      locs.map(function (l, i) { return (i + 1) + '. ' + l.name + (l.city ? ' (' + l.city + ')' : ''); }).join('\n') + '\n\nType the number:',
      ui.ButtonSet.OK_CANCEL);
    if (pick.getSelectedButton() !== ui.Button.OK) return;
    const n = parseInt(pick.getResponseText(), 10);
    if (!(n >= 1 && n <= locs.length)) { ui.alert('That number is not on the list. Run Connect again.'); return; }
    loc = locs[n - 1];
  }
  props.setProperty(HB.KEY, key);
  props.setProperty(HB.LOC, String(loc.uuid || loc.id));
  props.deleteProperty('HB_LOC_OK'); props.deleteProperty('HB_TC_WAY');
  props.setProperty(HB.LOC_NAME, String(loc.name || ''));
  ensureLiveSyncTrigger_();
  let msg = 'Connected to Homebase: ' + (loc.name || loc.uuid) + '.\n\n';
  try { msg += linkSummary_(linkHomebaseEmployees_()) + '\n\n'; } catch (e) { msg += 'Linking employees failed: ' + e.message + '\n\n'; }
  try { msg += syncHomebase_(CONFIG.HOMEBASE_SYNC_DAYS).message; } catch (e) { msg += 'First sync failed: ' + e.message; }
  ui.alert(msg);
}

function ensureLiveSyncTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'homebaseLiveSync'; });
  if (!has) ScriptApp.newTrigger('homebaseLiveSync').timeBased().everyMinutes(15).create();
}

function syncHomebaseMenu() {
  const ui = SpreadsheetApp.getUi();
  if (!hbConnected_()) { ui.alert('Homebase is not connected yet. Use Homebase > Connect Homebase, or paste an export and use "Process pasted import".'); return; }
  try { ui.alert(syncHomebase_(CONFIG.HOMEBASE_SYNC_DAYS).message); } catch (e) { ui.alert('Sync failed: ' + e.message); }
}

function linkHomebaseMenu() {
  const ui = SpreadsheetApp.getUi();
  if (!hbConnected_()) { ui.alert('Connect Homebase first.'); return; }
  try { ui.alert(linkSummary_(linkHomebaseEmployees_())); } catch (e) { ui.alert('Linking failed: ' + e.message); }
}

function homebaseStatusMenu() {
  const p = hbProps_();
  const roster = readRoster_().filter(function (r) { return r.active; });
  const linked = roster.filter(function (r) { return r.hbId; }).length;
  const last = p.getProperty(HB.LAST);
  SpreadsheetApp.getUi().alert(
    'Homebase: ' + (hbConnected_() ? 'connected to ' + (p.getProperty(HB.LOC_NAME) || 'your location') : 'not connected (using the pasted import)') + '\n' +
    'Last sync: ' + (last ? Utilities.formatDate(new Date(last), tz_(), 'EEE M/d h:mm a') : 'never') + '\n' +
    (p.getProperty(HB.ERR) ? 'Last error: ' + p.getProperty(HB.ERR) + '\n' : '') +
    'Crew linked by Homebase ID: ' + linked + ' of ' + roster.length + ' active\n' +
    'Live updates: every 15 min, ' + minLabel_(CONFIG.LIVE_SYNC_FROM_HOUR * 60) + ' to ' + minLabel_(CONFIG.LIVE_SYNC_TO_HOUR * 60) +
    '\nScript time zone: ' + tz_());
}

function disconnectHomebase() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Disconnect Homebase?', 'This removes the saved API key. Attendance already recorded stays.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const p = hbProps_();
  [HB.KEY, HB.LOC, HB.LOC_NAME, HB.ERR].forEach(function (k) { p.deleteProperty(k); });
  ui.alert('Disconnected. The pasted import still works.');
}

/** Yesterday's lates and missed clock-ins for the morning email, so a manager can excuse them right away. */
function attendanceEmailHtml_(dk) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
  const props = hbProps_();
  let html = '';
  if (hbConnected_() && Number(props.getProperty(HB.FAILS) || 0) > 0) {
    html += '<p style="color:#B42318"><b>Homebase sync failed:</b> ' + esc_(props.getProperty(HB.ERR) || '') +
      '<br>Check Job Reports &gt; Homebase &gt; Homebase status.</p>';
  }
  if (!sh || sh.getLastRow() < 2) return html;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().filter(function (r) {
    const k = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
    return k === dk && r[8] !== true && (r[7] === ATT_STATUS.GRACE || r[7] === ATT_STATUS.LATE || r[7] === ATT_STATUS.MISSED);
  });
  if (!rows.length) return html + '<p><b>Clock-ins:</b> everyone on a crew clocked in on time.</p>';
  html += '<p><b>Clock-ins to review</b> (tick Excused in the Attendance tab to void one):</p><ul>' + rows.map(function (r) {
    return '<li>' + esc_(r[2]) + ': ' + esc_(r[7]) + (r[5] ? ', in at ' + esc_(r[5]) + ' (start ' + esc_(r[4]) + ')' : ' (start ' + esc_(r[4]) + ')') + '</li>';
  }).join('') + '</ul>';
  return html;
}

/** Attendance rows from a date on: { 'yyyy-MM-dd|Person': effective status } (Excused counts as on time). */
function readAttendance_(sinceKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function (r) {
    const dk = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
    if (!dk || dk < sinceKey) return;
    out[dk + '|' + r[2]] = r[8] === true ? 'Excused' : String(r[7]);
  });
  return out;
}

/** One person's week: 'clean', 'warning' (one 1-5 min late) or 'failed'. */
function weekResult_(statuses) {
  const grace = statuses.filter(function (s) { return s === ATT_STATUS.GRACE; }).length;
  const bad = statuses.some(function (s) { return s === ATT_STATUS.LATE || s === ATT_STATUS.MISSED; });
  if (bad || grace > 1) return 'failed';
  return grace === 1 ? 'warning' : 'clean';
}

/**
 * Adds the on-time metric: each Mon-Sun week (Monday inside the month) is one "item". Finished weeks count
 * pass/fail; the current week only counts once it has already been lost, so nobody is marked down early.
 */
function addOnTime_(people, startKey, lastKey, todayKey, adjs) {
  const att = readAttendance_(mondayKey_(startKey));
  const byPerson = {};
  Object.keys(att).forEach(function (k) {
    const parts = k.split('|');
    if (!attCounts_(att[k]) && att[k] !== ATT_STATUS.WAITING) return; // extra days and days off don't count
    const fix = personAdj_(adjs || [], parts[0], parts[1], 'onTime');
    if (fix === 'void') return;
    if (fix === 'credit') att[k] = ATT_STATUS.ON;
    if (fix === 'take') att[k] = ATT_STATUS.LATE;
    const wk = mondayKey_(parts[0]);
    const p = byPerson[parts[1]] || (byPerson[parts[1]] = {});
    (p[wk] = p[wk] || []).push(att[k]);
    if (att[k] === ATT_STATUS.LATE || att[k] === ATT_STATUS.MISSED || att[k] === ATT_STATUS.GRACE) {
      (byPerson[parts[1]]['_k' + wk] = byPerson[parts[1]]['_k' + wk] || []).push(parts[0]);
      const dl = byPerson[parts[1]]['_d' + wk] || (byPerson[parts[1]]['_d' + wk] = []);
      dl.push(Utilities.formatDate(keyToDate_(parts[0]), tz_(), 'EEE M/d') + ' ' + (att[k] === ATT_STATUS.MISSED ? 'missed clock-in' : att[k] === ATT_STATUS.GRACE ? 'late (warning)' : 'late'));
    }
  });
  const thisWeek = mondayKey_(todayKey);
  Object.keys(people).forEach(function (name) {
    const p = people[name];
    const weeks = byPerson[name] || {};
    Object.keys(weeks).forEach(function (wk) {
      if (wk.charAt(0) === '_' || wk < startKey || wk > lastKey) return;
      const res = weekResult_(weeks[wk].filter(function (s) { return s !== ATT_STATUS.MISSED; })); // a missed day counts under Attendance
      const sunday = dateKey_(addDays_(keyToDate_(wk), 6));
      const finished = sunday < todayKey;
      if (finished) { p.t.onTime.p++; if (res !== 'failed') p.t.onTime.e++; }
      else if (res === 'failed') p.t.onTime.p++;
      if (res === 'failed' && p.miss) p.miss.push({ d: wk, v: '', k: 'onTime', days: weeks['_k' + wk] || [], w: 'Week of ' + Utilities.formatDate(keyToDate_(wk), tz_(), 'M/d') + ' lost: ' + (weeks['_d' + wk] || []).join(', ') });
    });
    if (weeks[thisWeek]) p.week = { result: weekResult_(weeks[thisWeek]), days: weeks[thisWeek].length };
  });
}

/* Menu: Job Reports > Homebase > Set someone's regular start time */
function setPersonStartMenu() {
  const ui = SpreadsheetApp.getUi();
  const roster = readRoster_().filter(function (p) { return p.active; });
  const ask = function (title, msg) { const r = ui.prompt(title, msg, ui.ButtonSet.OK_CANCEL); return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : null; };
  const who = ask('Regular start time (1 of 3)', 'Who? Type their name as it is on the Roster.\n\n' + roster.map(function (p) { return p.name; }).join(', '));
  if (!who) return;
  const person = rosterName_(who, roster);
  if (!roster.some(function (p) { return p.name === person; })) { ui.alert('“' + who + '” isn’t an active name on the Roster. Nothing was changed.'); return; }
  const time = ask('Regular start time (2 of 3)', 'What time should ' + person + ' clock in? (e.g. 8:15 AM)\nThe default for everyone is ' + CONFIG.DEFAULT_START_TIME + '.');
  if (!time) return;
  if (parseClockMin_(time) == null) { ui.alert('“' + time + '” isn’t a time. Use something like 8:15 AM. Nothing was changed.'); return; }
  const days = ask('Regular start time (3 of 3)', 'Which days? Leave blank for every day, or type e.g. Mon-Fri, Weekdays, Sat, or Mon, Wed, Fri.');
  if (days === null) return;
  const parsed = parseStartDays_(days);
  if (!parsed) { ui.alert('Couldn’t read “' + days + '” as days. Try Every day, Mon-Fri, Weekdays or Sat. Nothing was changed.'); return; }
  const sh = ensureSheet_(SpreadsheetApp.getActive(), CONFIG.START_TIMES_TAB, START_TIME_HEADERS);
  if (String(sh.getRange(1, 1).getValue()).trim() === 'Date') sh.getRange(1, 1).setValue('Date (or days, e.g. Every day, Mon-Fri)');
  const label = parsed.every ? 'Every day' : days;
  sh.appendRow([label, time, person, 'Regular start time (added ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy') + ')']);
  sh.getRange(sh.getLastRow(), 1, 1, 2).setNumberFormat('@').setValues([[label, time]]);
  try { mgrLog_('Regular start time', '', '', person, label + ' at ' + time); } catch (e) { /* fine */ }
  const backDays = Math.max(CONFIG.HOMEBASE_SYNC_DAYS, new Date().getDate() - 1);
  const go = ui.alert('Saved', person + ' is on time at ' + time + ' (' + label.toLowerCase() + '). A one-day change for ' + person + ' or for everyone still wins. To change or stop it, edit or delete the row in the Start Times tab.\n\n' +
    'Re-score ' + person + '’s clock-ins for this month now (since the 1st)? Otherwise the morning sync re-checks the last ' + CONFIG.HOMEBASE_SYNC_DAYS + ' days.', ui.ButtonSet.YES_NO);
  if (go !== ui.Button.YES) return;
  if (typeof hbConnected_ === 'function' && !hbConnected_()) { ui.alert('Homebase isn’t connected, so clock-ins can’t be re-checked from here. Use Process pasted import with a fresh export instead.'); return; }
  try { const r = syncHomebase_(backDays); clearMgrCache_(); ui.alert('Re-scored', (r && r.message ? r.message + '\n\n' : '') + 'The Scores tab and the dashboard now use ' + person + '’s start time for this month.', ui.ButtonSet.OK); }
  catch (e) { ui.alert('Re-check failed: ' + e.message + '\nThe morning sync will try again.'); }
}

/** Job Reports > Homebase > Test Homebase connection: asks Homebase a few things and shows what each answered. */
function testHomebaseMenu() {
  const ui = SpreadsheetApp.getUi();
  const props = hbProps_();
  const key = props.getProperty(HB.KEY);
  if (!key) { ui.alert('Homebase is not connected. Use Connect Homebase first.'); return; }
  const loc = props.getProperty(HB.LOC) || '(none)';
  const today = dateKey_(new Date()), from = dateKey_(addDays_(new Date(), -3)), end = dateKey_(addDays_(new Date(), 1));
  const probe = function (label, path, params) {
    const qs = Object.keys(params || {}).map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
    try {
      const res = UrlFetchApp.fetch(CONFIG.HOMEBASE_API_BASE + path + (qs ? '?' + qs : ''), { method: 'get', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + key, Accept: 'application/vnd.homebase-v1+json' } });
      const t = res.getContentText();
      let n = '';
      try { const d = JSON.parse(t); n = Array.isArray(d) ? ' · ' + d.length + ' items' : d && typeof d === 'object' ? ' · keys: ' + Object.keys(d).slice(0, 6).join(', ') : ''; } catch (e) { n = ' · ' + t.slice(0, 60); }
      return label + ': ' + res.getResponseCode() + n;
    } catch (e) { return label + ': failed (' + e.message + ')'; }
  };
  let locs = '';
  try { locs = hbLocations_(key).map(function (l) { return (l.name || '?') + ' = ' + (l.uuid || l.id); }).join('; '); } catch (e) { locs = 'error ' + e.message; }
  const lines = [
    'Saved location: ' + (props.getProperty(HB.LOC_NAME) || '') + ' = ' + loc,
    'Locations on this key: ' + locs,
    probe('Location', '/locations/' + loc, {}),
    probe('Employees', '/locations/' + loc + '/employees', { per_page: 1 }),
    probe('Timecards (location)', '/locations/' + loc + '/timecards', { start_date: from, end_date: end, date_filter: 'clock_in' }),
    probe('Timecards (location, no filter)', '/locations/' + loc + '/timecards', { start_date: from, end_date: end }),
    probe('Timecards (top level)', '/timecards', { location_uuid: loc, start_date: from, end_date: end }),
    probe('Shifts (location)', '/locations/' + loc + '/shifts', { start_date: from, end_date: end }),
    (function () { try { const r = hbFetch_('/locations/' + loc + '/timecards', { start_date: from, end_date: end, per_page: 1 }); const d = r.data; const c = Array.isArray(d) ? d[0] : d && d.timecards && d.timecards[0]; return 'A timecard has: ' + (c ? Object.keys(c).slice(0, 14).join(', ') : 'none'); } catch (e) { return 'A timecard: ' + e.message; } })(),
    (function () { try { const st = linkStatus_(); return 'Roster linked to Homebase: ' + st; } catch (e) { return ''; } })(),
    'Last sync: ' + (props.getProperty(HB.LAST) || 'never') + (props.getProperty(HB.ERR) ? '\nLast error: ' + props.getProperty(HB.ERR) : ''),
  ];
  console.log(lines.join('\n'));
  ui.alert('Homebase connection test (' + today + ')', lines.join('\n'), ui.ButtonSet.OK);
}

/* ---------- App settings > Connections: who each person is in Homebase ---------- */
function getHbLinks(tok) {
  ownerOnly_(tok);
  const connected = hbConnected_();
  let emps = [];
  if (connected) {
    const cache = CacheService.getScriptCache();
    const hit = cache.get('hbEmps');
    if (hit) emps = JSON.parse(hit);
    else {
      try { emps = hbEmployees_().map(function (e) { return { id: String(e.id), name: (String(e.first_name || '') + ' ' + String(e.last_name || '')).trim() }; }).filter(function (e) { return e.name; }); }
      catch (e) { emps = []; }
      emps.sort(function (a, b) { return a.name.localeCompare(b.name); });
      try { cache.put('hbEmps', JSON.stringify(emps), 600); } catch (e) { /* fine */ }
    }
  }
  let unmatched = [];
  try { unmatched = JSON.parse(PropertiesService.getScriptProperties().getProperty('HB_UNMATCHED') || '[]'); } catch (e) { unmatched = []; }
  const roster = readRoster_().filter(function (r) { return r.active; });
  const usedIds = {}, usedNames = {};
  roster.forEach(function (r) { if (r.hbId) usedIds[r.hbId] = r.name; if (r.hbName) usedNames[r.hbName.toLowerCase()] = r.name; });
  return { connected: connected, unmatched: unmatched,
    people: roster.map(function (r) { const e = emps.find(function (x) { return x.id === r.hbId; }); return { name: r.name, team: r.team, hbName: r.hbName || (e ? e.name : ''), hbId: r.hbId }; })
      .sort(function (a, b) { return (a.hbName ? 1 : 0) - (b.hbName ? 1 : 0) || a.name.localeCompare(b.name); }),
    employees: emps.map(function (e) { return { id: e.id, name: e.name, taken: usedIds[e.id] || '' }; }) };
}
/** Links one roster person to a Homebase employee (by id, or a typed Homebase name) and re-pulls this month's clock-ins. */
function setHbLink(tok, person, empId, empName) {
  ownerOnly_(tok);
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER_TAB);
  if (!sh || sh.getLastRow() < 2) return { ok: false, message: 'The Crew Roster tab is empty.' };
  ensureHeaders_(sh, ROSTER_HEADERS);
  const names = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  let row = 0;
  for (let i = 0; i < names.length; i++) if (String(names[i][0]).trim() === String(person)) { row = i + 2; break; }
  if (!row) return { ok: false, message: person + ' isn’t on the Crew Roster.' };
  empId = String(empId || '').trim(); empName = String(empName || '').trim().slice(0, 80);
  if (empId) {
    const list = getHbLinks(tok).employees;
    const e = list.find(function (x) { return x.id === empId; });
    if (!e) return { ok: false, message: 'That Homebase employee wasn’t found. Refresh and try again.' };
    if (e.taken && e.taken !== person) return { ok: false, message: e.name + ' is already linked to ' + e.taken + '.' };
    empName = e.name;
  }
  sh.getRange(row, 5, 1, 2).setValues([[empName, empId]]);
  try { mgrLog_('Linked to Homebase', '', '', person, empName || '(cleared)'); } catch (e) { /* fine */ }
  let msg = empName ? person + ' is ' + empName + ' in Homebase.' : person + ' is no longer linked.';
  if (empName && hbConnected_()) {
    try {
      const now = new Date();
      syncHomebase_(Math.max(CONFIG.HOMEBASE_SYNC_DAYS || 7, now.getDate() - 1));
      try { rescoreAttendance_(dateKey_(new Date(now.getFullYear(), now.getMonth(), 1))); } catch (e) { /* fine */ }
      msg += ' This month’s clock-ins were pulled again.';
    } catch (e) { msg += ' Clock-ins will update at the next sync (' + String(e.message || e).slice(0, 80) + ').'; }
  }
  try { clearMgrCache_(); markScoresDirty_(); } catch (e) { /* fine */ }
  return { ok: true, message: msg, links: getHbLinks(tok) };
}

function linkStatus_() {
  const roster = readRoster_().filter(function (r) { return r.active; });
  const off = roster.filter(function (r) { return !r.hbId && !r.hbName; }).map(function (r) { return r.name; });
  return (roster.length - off.length) + ' of ' + roster.length + (off.length ? ' (not linked: ' + off.slice(0, 12).join(', ') + ')' : '');
}
