/* ============================== Manager dashboard ============================== */
/*
 * One page for the owner and managers: Goodshuffle sales and payments (from weekly exports pasted into
 * the GS Projects / GS Payments tabs) next to everything the crew app records (jobs, delays, runbacks,
 * damage, time on site, drive time, trucks, on-time and scores). Opened in the app with MANAGER_PIN.
 */
const MGR_PERIODS = { '30': '30 days', '90': '90 days', 'ytd': 'This year', '365': '12 months' };
const MONTH_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function checkManager(pin) {
  if (String(pin || '').indexOf('A.') === 0) { const a = acctFromToken_(pin); if (a && isOffice_(a.role)) { CURRENT_ACCT_ = a; CURRENT_USER_ = a.name; return true; } return false; }
  if (accountsOn_()) return false;
  return (!!CONFIG.MANAGER_PIN && String(pin) === String(CONFIG.MANAGER_PIN)) || isOwnerPin_(pin);
}
function isOwnerPin_(pin) { return !!CONFIG.OWNER_PIN && String(pin) === String(CONFIG.OWNER_PIN); }
function checkManager_(pin) { if (!checkManager(pin)) throw new Error('MANAGER'); }
function clearMgrCache_() {
  const c = CacheService.getScriptCache();
  let extra = [];
  try { extra = JSON.parse(c.get('mgr:picked') || '[]'); } catch (e) { extra = []; }
  c.removeAll(Object.keys(MGR_PERIODS).concat(extra).map(function (k) { return 'mgr:' + k; }).concat(['mgr:picked']));
}

const MGR_PERIOD_RE = /^(y\d{4}|m\d{4}-(0[1-9]|1[0-2]))$/; // a whole year ("y2025") or one month ("m2025-06")
function mgrRange_(period) {
  const today = new Date();
  let toKey = dateKey_(today);
  let from, prevFrom, prevTo, label = MGR_PERIODS[period] || period, vs = '', bucket = (period === '30' || period === '90') ? 'week' : 'month';
  const pick = MGR_PERIOD_RE.exec(String(period || ''));
  if (pick) {
    // A year or a month: the whole span, or up to today while it's still going. Compared with the same span a year earlier.
    const y = Number(String(period).slice(1, 5)), mo = period.charAt(0) === 'm' ? Number(period.slice(6, 8)) - 1 : -1;
    const start = mo < 0 ? new Date(y, 0, 1) : new Date(y, mo, 1), end = mo < 0 ? new Date(y, 11, 31) : new Date(y, mo + 1, 0);
    const to = start <= today && today < end ? today : end;
    const back = function (d) { const x = new Date(d.getFullYear() - 1, d.getMonth(), d.getDate()); return x.getMonth() !== d.getMonth() ? new Date(d.getFullYear() - 1, d.getMonth() + 1, 0) : x; };
    toKey = dateKey_(to);
    const MN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    return { key: period, label: mo < 0 ? String(y) : MN[mo] + ' ' + y, vs: mo < 0 ? String(y - 1) : MN[mo] + ' ' + (y - 1),
      fromKey: dateKey_(start), toKey: toKey, prevFromKey: dateKey_(back(start)), prevToKey: dateKey_(back(to)), bucket: mo < 0 ? 'month' : 'week', partial: to < end };
  }
  if (period === 'ytd') {
    from = new Date(today.getFullYear(), 0, 1);
    prevFrom = new Date(today.getFullYear() - 1, 0, 1);
    prevTo = new Date(today.getFullYear() - 1, today.getMonth(), today.getDate());
  } else {
    const days = Number(period) || 90;
    from = addDays_(today, -(days - 1));
    prevTo = addDays_(from, -1);
    prevFrom = addDays_(prevTo, -(days - 1));
  }
  vs = period === 'ytd' ? 'last year' : 'prior ' + label.toLowerCase();
  return { key: period, label: label, vs: vs, fromKey: dateKey_(from), toKey: toKey,
    prevFromKey: dateKey_(prevFrom), prevToKey: dateKey_(prevTo), bucket: bucket };
}

/** "$1,234.50", "(45.00)", "-45" -> number (or null). */
function money_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  const neg = /^\(.*\)$/.test(s) || /^-/.test(s) || /-\$/.test(s);
  const n = Number(s.replace(/[^\d.]/g, ''));
  if (isNaN(n) || s.replace(/[^\d]/g, '') === '') return null;
  return neg ? -n : n;
}
function cellDateKey_(v) { return v instanceof Date ? dateKey_(v) : parseDateKey_(v); }
function round1_(n) { return Math.round(n * 10) / 10; }
function bump_(o, k, n) { if (!k) k = 'Not given'; o[k] = (o[k] || 0) + (n == null ? 1 : n); }
function topList_(o, n) {
  return Object.keys(o).map(function (k) { return { label: k, value: round1_(o[k]) }; })
    .sort(function (a, b) { return b.value - a.value; }).slice(0, n || 8);
}

/** Finds a header row in a pasted export and the columns that match each set of patterns. */
function readExport_(tabName, wanted) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tabName);
  if (!sh || sh.getLastRow() < 2) return { ok: false, rows: [], message: 'The ' + tabName + ' tab is empty.' };
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  return matchExport_(vals, wanted, tabName);
}
/** Same as readExport_, on rows already in hand (an uploaded file). */
function matchExport_(vals, wanted, tabName) {
  const need = Object.keys(wanted).filter(function (k) { return /^\*/.test(k); });
  let best = null;
  for (let hr = 0; hr < Math.min(25, vals.length); hr++) {
    // Real header cells are short labels; long cells are titles or notes ("Project List - filters: ...").
    const hdr = vals[hr].map(function (h) {
      const t = h instanceof Date ? '' : String(h).trim().toLowerCase();
      return t.length > 0 && t.length <= 40 && !/^[\d$.,()\-\s/:]+$/.test(t) ? t : '';
    });
    if (hdr.filter(String).length < 2) continue;
    const cols = {}, used = {};
    // Exact names first for every column, then looser matches ("Project ID" must not be taken as the project name).
    const depth = Math.max.apply(null, Object.keys(wanted).map(function (k) { return wanted[k].length; }));
    for (let t = 0; t < depth; t++) {
      Object.keys(wanted).forEach(function (k) {
        const tests = wanted[k];
        if (cols[k] !== undefined || t >= tests.length) return;
        const i = hdr.findIndex(function (h, idx) { return h && !used[idx] && tests[t].test(h); });
        if (i !== -1) { cols[k] = i; used[i] = true; }
      });
    }
    if (!need.every(function (k) { return cols[k] !== undefined; })) continue;
    const score = Object.keys(cols).length;
    if (!best || score > best.score) best = { hr: hr, cols: cols, score: score };
  }
  if (!best) return { ok: false, rows: [], message: 'Could not find a header row with the needed columns (' + need.map(function (k) { return k.slice(1); }).join(', ') + ') in the first 25 rows of ' + tabName + '.' };
  const out = {};
  Object.keys(best.cols).forEach(function (k) { out[k.replace(/^\*/, '')] = best.cols[k]; });
  return { ok: true, rows: vals.slice(best.hr + 1), cols: out, header: vals[best.hr], headerRow: best.hr + 1, score: best.score };
}

const GS_PROJECT_COLS = {
  '*total': [/^contract total$/, /contract total/, /^total$/, /grand total/, /^amount$/, /revenue/],
  '*date': [/^event (start|date|start date)$/, /^(event|logistics|start|delivery) (start )?date$/, /event date|start date|logistics start|delivery date/, /^date$/, /date/],
  client: [/^client( name)?$/, /^company$/, /client|customer/],
  lead: [/^sales lead$/, /sales ?lead|salesperson|sales rep|team member|owner/],
  status: [/^status$/, /status/],
  quote: [/^quote total$/, /quote ?total|quoted (total|amount)/],
  name: [/^(project|project name|name|event|event name)$/, /project|event name/],
  contract: [/^(id|project id|contract|contract #|number)$/, /project ?(id|#|number)|contract ?(#|id|number)/],
};
const GS_PAYMENT_COLS = {
  '*amount': [/^(amount|payment amount|net amount|total)$/, /amount/, /^total$/],
  '*date': [/^(date|payment date|paid on|created|created at)$/, /payment date|paid|date/],
  client: [/^client( name)?$/, /client|customer|company/],
  type: [/^(type|activity|activity type|transaction type|kind)$/, /type|activity/],
  method: [/method/],
};

/* A runback log kept in a spreadsheet (DQR "Runback Tracker Log"): one row per extra trip. */
const RUNBACK_TAB = 'Runback Log (uploaded)';
const RUNBACK_COLS = {
  '*date': [/^date$/, /date|day/],
  '*desc': [/^description$/, /descr|what happened|what was|reason|issue|item/],
  who: [/^who$/, /^(who|responsible|caused by|crew|person)/],
  dept: [/^dept\.? ?1$/, /^(dept|department)$/, /dept|department/],
  dept2: [/^dept\.? ?2$/],
  hours: [/^hours?$/, /hour|time/],
  expense: [/^expense/, /expense|cost/],
  contract: [/^contract/, /contract|project id|project #/],
  job: [/^job( name)?$/, /job|project|client|event/],
};
/** Sorts a free-text runback description into the same reasons the crew pick in the job report. */
function runbackKind_(desc) {
  const s = String(desc || '').toLowerCase();
  if (/client (asked|added|want)|customer|asked to|added more|request|more .* (needed|wanted)|on site/.test(s)) return 'Client added items on site';
  if (/broke|torn|tear|dirty|damag|stain|ripped|cant fit|can.t fit|not ready|paint/.test(s)) return 'Broken or not ready';
  if (/change|updated|swap/.test(s)) return 'Order changed last minute';
  if (/wrong|incorrect|mix|instead|misquot|specific|not enough|short|count/.test(s)) return 'Wrong item / quantity';
  if (/missing|forgot|forget|left|didn.?t take|need|without|no /.test(s)) return 'Missing item';
  return 'Other';
}
function readRunbackLog_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RUNBACK_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().map(function (r) {
    return { dateKey: cellDateKey_(r[0]), contract: String(r[1]).replace(/^'/, '').trim(), job: String(r[2]), desc: String(r[3]), who: String(r[4]).trim(),
      dept: String(r[5]).trim(), dept2: String(r[6]).trim(), hours: Number(r[7]) || 0, expense: money_(r[8]) || 0 };
  }).filter(function (o) { return o.dateKey; });
}
/** The uploaded runback log, saved to its own tab (merged by date + contract + description). */
/** Note for an upload: how many rows are kept but not counted because they're before the app started. */
function beforeStartNote_(rows) {
  let start = '';
  try { start = trackStart_(); } catch (e) { start = ''; }
  if (!start) return '';
  const n = rows.filter(function (r) { return String(r[0]) < start; }).length;
  if (!n) return '';
  return ' ' + n + (n === 1 ? ' is' : ' are') + ' from before the app started (' + Utilities.formatDate(keyToDate_(start), tz_(), 'M/d/yyyy') + '), so ' + (n === 1 ? 'it is' : 'they are') + ' saved but not counted on the dashboard.';
}
function uploadRunbacks_(tok, fileName, vals, m) {
  let who = 'Manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  const c = m.cols;
  const g = function (r, k) { return c[k] !== undefined ? String(r[c[k]] == null ? '' : r[c[k]]).trim() : ''; };
  const rows = [];
  let skipped = 0;
  m.rows.forEach(function (r) {
    const dk = cellDateKey_(r[c.date]);
    if (!dk || !g(r, 'desc')) { if (r.some(function (x) { return String(x).trim(); })) skipped++; return; }
    rows.push([dk, g(r, 'contract').replace(/^'/, ''), g(r, 'job'), g(r, 'desc'), g(r, 'who'), g(r, 'dept'), g(r, 'dept2'),
      Number(String(g(r, 'hours')).replace(/[^\d.]/g, '')) || '', money_(g(r, 'expense')) == null ? '' : money_(g(r, 'expense')), 'Upload ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy')]);
  });
  if (!rows.length) return { ok: false, kind: 'runbacks', message: 'Found the runback columns, but no rows with a date and a description.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let added = 0, updated = 0, same = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(RUNBACK_TAB);
    if (!sh) sh = ss.insertSheet(RUNBACK_TAB);
    const head = ['Date', 'Contract #', 'Job', 'Description', 'Who', 'Dept 1', 'Dept 2', 'Hours', 'Expense', 'Source'];
    const old = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues() : [];
    const key = function (r) { return (cellDateKey_(r[0]) || r[0]) + '|' + String(r[1]).replace(/^'/, '').trim() + '|' + String(r[3]).trim().toLowerCase(); };
    const canon = function (r) { return [cellDateKey_(r[0]) || String(r[0]), String(r[1]).replace(/^'/, '').trim(), r[2], r[3], r[4], r[5], r[6], Number(r[7]) || 0, Number(r[8]) || 0].map(function (x) { return String(x == null ? '' : x).trim(); }).join('|'); };
    const order = [], at = {};
    old.forEach(function (r) { const k = key(r); if (at[k] !== undefined) return; at[k] = order.length; order.push(r.map(cellText_)); });
    rows.forEach(function (r) {
      const k = key(r);
      if (at[k] === undefined) { at[k] = order.length; order.push(r); added++; return; }
      const prev = order[at[k]];
      if (canon(prev) === canon(r)) { same++; return; }
      order[at[k]] = r; updated++;
    });
    order.sort(function (a, b) { return String(cellDateKey_(a[0]) || a[0]).localeCompare(String(cellDateKey_(b[0]) || b[0])); });
    sh.clearContents();
    const out = [head].concat(order.map(function (r) { const x = r.slice(); x[0] = parseDateKey_(String(cellDateKey_(x[0]) || x[0])) || x[0]; x[1] = x[1] ? "'" + String(x[1]).replace(/^'/, '') : ''; return x; }));
    sh.getRange(1, 1, out.length, 10).setValues(out);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold');
    sh.setFrozenRows(1);
    PropertiesService.getScriptProperties().setProperty('UPLOAD_runbacks', JSON.stringify({ at: new Date().toISOString(), by: who, file: String(fileName || '').slice(0, 80), rows: rows.length }));
    clearMgrCache_();
  } finally { lock.releaseLock(); }
  const msg = 'Runback log: ' + rows.length + ' runbacks read. ' + added + ' new, ' + updated + ' updated, ' + same + ' already there.' + (skipped ? ' ' + skipped + (skipped === 1 ? ' row' : ' rows') + ' skipped (no date or description).' : '');
  const msgStart = beforeStartNote_(rows);
  try { mgrLog_('Uploaded runback log', '', '', who, String(fileName || '') + ' · ' + msg); } catch (e) { /* fine */ }
  return { ok: true, kind: 'runbacks', added: added, updated: updated, same: same, skipped: skipped, rows: rows.length, message: msg + msgStart };
}

/* The DQR "Delay / Wait Time Billing Log": one row per delay, with minutes, crew size and the billable amount. */
const DELAY_TAB = 'Delay Log (uploaded)';
const DELAY_COLS = {
  '*date': [/^date$/, /date|day/],
  '*mins': [/^wait time/, /wait|minutes|mins|duration|delay time/],
  reason: [/^reason/, /reason|cause|why|what happened/],
  dept: [/^crew ?\/ ?dept/, /^(dept|department|crew)$/, /dept|department/],
  people: [/# ?of people|^people$/, /people|crew size|# crew/],
  billable: [/^billable/, /billable|amount/],
  billed: [/^billed\??$/, /^billed/],
  lead: [/^sales lead$/],
  contract: [/^contract/, /contract|project id/],
  job: [/^job( name)?$/, /job|project|client|event/],
};
/** Sorts a free-text delay reason into the reasons the crew pick in the job report, plus who it was on. */
/* ---------- Department success rate ---------- */
const DEPT_LIST = ['Delivery', 'Warehouse', 'Tent', 'Decor', 'Custom Decor', 'Sales', 'Logistics'];
function deptName_(s) {
  const t = String(s || '').trim().toLowerCase();
  if (!t) return '';
  if (/custom/.test(t)) return 'Custom Decor';
  if (/decor|floral|linen/.test(t)) return 'Decor';
  if (/tent/.test(t)) return 'Tent';
  if (/warehouse|wh\b|load/.test(t)) return 'Warehouse';
  if (/sales|office|quote/.test(t)) return 'Sales';
  if (/logistic|route|dispatch|schedul/.test(t)) return 'Logistics';
  if (/deliver|driver|crew|truck/.test(t)) return 'Delivery';
  return '';
}
/** "Warehouse, Decor" -> ['Warehouse', 'Decor']: a runback can name several departments (Nov 24, 2026 decor meeting). */
function deptNames_(s) {
  const out = [];
  String(s || '').split(/\s*[,;+]\s*|\s+and\s+|\s*&\s*/i).forEach(function (x) { x = x.trim(); if (x && out.indexOf(x) === -1) out.push(x); });
  return out;
}
function eventKind_(delPu) { return /PU/.test(String(delPu || '')) && !/DEL/.test(String(delPu || '')) ? 'PU' : 'DEL'; }
/**
 * Which departments take part in one service event (a contract's delivery, or its pickup, on one day), from the
 * schedule lines on it. Nov 24 meeting rules: Sales every event; Warehouse deliveries only; Delivery when a truck
 * crew handles it; Decor deliveries it prepared or serviced and pickups it handles; Tent / Custom Decor when their
 * equipment is on the job (Custom Decor pickups only when set by hand). Logistics plans every event.
 * Changes made in the weekly participation review (Job Participation tab) win over these.
 */
function deptsForEvent_(kind, lines, roster) {
  let text = '', truck = false, decor = false;
  lines.forEach(function (x) {
    text += ' ' + String(x.j.jobName || '') + ' ' + String(x.j.notesFull || x.j.notes || '');
    if (teamFor_(x.v.vehicle, x.v.crewText, roster) === 'Decor') decor = true; else truck = true;
  });
  text = text.toLowerCase();
  const tent = /\btent|canopy|frame|sidewall|marquee|pole\b/.test(text);
  const decorWords = /decor|drape|draping|linen|floral|centerpiece|backdrop/.test(text);
  const custom = /custom/.test(text) && /decor|sign|backdrop|build/.test(text);
  const out = ['Sales', 'Logistics'];
  if (kind === 'DEL') {
    out.push('Warehouse');
    if (truck) out.push('Delivery');
    if (decor || decorWords) out.push('Decor');
    if (tent) out.push('Tent');
    if (custom) out.push('Custom Decor');
  } else {
    if (truck) out.push('Delivery');
    if (decor) out.push('Decor');
    if (tent) out.push('Tent');
  }
  return out;
}
const PART_TAB = 'Job Participation';
const PART_HEADERS = ['Event', 'Date', 'Contract #', 'Delivery or Pickup', 'Department', 'Included', 'Set By', 'Set At', 'Note', 'Was', 'After Sign-off'];
/** Hand changes from the weekly participation review: { 'dk|contract|DEL': { Decor: true, Warehouse: false } } (latest wins). */
function partOverrides_() {
  const out = {};
  try {
    sheetRows_(PART_TAB, PART_HEADERS).forEach(function (o) {
      const k = String(o['Event']).replace(/^'/, '');
      if (!k) return;
      (out[k] = out[k] || {})[String(o['Department'])] = /^y/i.test(String(o['Included']));
    });
  } catch (e) { /* no tab yet */ }
  return out;
}
function deptScoreStart_() {
  const v = CONFIG.DEPT_SCORE_START;
  const k = v instanceof Date ? dateKey_(v) : String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(k) ? k : '2027-01-01';
}
function delayKind_(reason, dept) {
  const s = String(reason || '').toLowerCase();
  if (/\b(weather|rain|raining|wind|windy|storm|snow|ice|heat|lightning)\b/.test(s)) return { reason: 'Weather', on: 'Weather' };
  if (/client|customer|host|planner|bride|family/.test(s)) return { reason: 'Client not ready', on: 'Client / Venue' };
  if (/venue|dock|access|lock|gate|place|parking|cars|search|stage|set ?up|vendor|elevator|truck parking|trash/.test(s)) return { reason: 'Venue not ready / access', on: 'Client / Venue' };
  if (/previous|ran over|late from|traffic|prior job/.test(s)) return { reason: 'Previous job ran over', on: 'Logistics' };
  if (/gps|linen|wrong|tracking|missing|ask |ask$|warehouse|chandelier|training|load|item|info/.test(s)) return { reason: 'Waiting on Tentwell (item or info)', on: String(dept || '').trim() || 'Not sure' };
  return { reason: 'Other', on: String(dept || '').trim() || 'Not sure' };
}
function readDelayLog_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(DELAY_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues().map(function (r) {
    return { dateKey: cellDateKey_(r[0]), contract: String(r[1]).replace(/^'/, '').replace(/\s+/g, ''), job: String(r[2]), reason: String(r[3]), dept: String(r[4]).trim(),
      people: Number(r[5]) || 0, mins: Number(r[6]) || 0, billable: money_(r[7]) || 0, billed: String(r[8]).trim(), lead: String(r[9]).trim() };
  }).filter(function (o) { return o.dateKey; });
}
/** The uploaded delay log, saved to its own tab (merged by date + contract + reason). */
function uploadDelays_(tok, fileName, vals, m) {
  let who = 'Manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  const c = m.cols;
  const g = function (r, k) { return c[k] !== undefined ? String(r[c[k]] == null ? '' : r[c[k]]).trim() : ''; };
  const num = function (v) { const n = Number(String(v).replace(/[^\d.\-]/g, '')); return v === '' || isNaN(n) ? '' : n; };
  const rows = [], badDates = [];
  let skipped = 0;
  m.rows.forEach(function (r) {
    const raw = g(r, 'date');
    const dk = cellDateKey_(r[c.date]);
    const mins = num(g(r, 'mins'));
    if (!dk && !mins && !g(r, 'reason')) { if (g(r, 'contract') || g(r, 'job')) skipped++; return; }
    const y = dk ? Number(dk.slice(0, 4)) : 0;
    if (!dk || y < 2015 || y > 2100) { badDates.push(raw || '(blank)'); return; }
    if (mins === '' || mins <= 0) { skipped++; return; }
    rows.push([dk, g(r, 'contract').replace(/^'/, '').replace(/\s+/g, ''), g(r, 'job'), g(r, 'reason'), g(r, 'dept'), num(g(r, 'people')), mins,
      money_(g(r, 'billable')) == null ? '' : money_(g(r, 'billable')), g(r, 'billed'), g(r, 'lead'), 'Upload ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy')]);
  });
  if (!rows.length) return { ok: false, kind: 'delays', message: 'Found the delay columns, but no rows with a date and wait time.' + (badDates.length ? ' Dates that look mistyped: ' + badDates.slice(0, 5).join(', ') + '.' : '') };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let added = 0, updated = 0, same = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(DELAY_TAB);
    if (!sh) sh = ss.insertSheet(DELAY_TAB);
    const head = ['Date', 'Contract #', 'Job', 'Reason', 'Crew / Dept', 'People', 'Wait (min)', 'Billable', 'Billed?', 'Sales Lead', 'Source'];
    const old = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues() : [];
    const key = function (r) { return (cellDateKey_(r[0]) || r[0]) + '|' + String(r[1]).replace(/^'/, '').replace(/\s+/g, '') + '|' + String(r[3]).trim().toLowerCase(); };
    const canon = function (r) { return [cellDateKey_(r[0]) || String(r[0]), String(r[1]).replace(/^'/, ''), r[2], r[3], r[4], Number(r[5]) || 0, Number(r[6]) || 0, Number(r[7]) || 0, r[8], r[9]].map(function (x) { return String(x == null ? '' : x).trim(); }).join('|'); };
    const order = [], at = {};
    old.forEach(function (r) { const k = key(r); if (at[k] !== undefined) return; at[k] = order.length; order.push(r.map(cellText_)); });
    rows.forEach(function (r) {
      const k = key(r);
      if (at[k] === undefined) { at[k] = order.length; order.push(r); added++; return; }
      if (canon(order[at[k]]) === canon(r)) { same++; return; }
      order[at[k]] = r; updated++;
    });
    order.sort(function (a, b) { return String(cellDateKey_(a[0]) || a[0]).localeCompare(String(cellDateKey_(b[0]) || b[0])); });
    sh.clearContents();
    const out = [head].concat(order.map(function (r) { const x = r.slice(); x[0] = parseDateKey_(String(cellDateKey_(x[0]) || x[0])) || x[0]; x[1] = x[1] ? "'" + String(x[1]).replace(/^'/, '') : ''; return x; }));
    sh.getRange(1, 1, out.length, 11).setValues(out);
    sh.getRange(1, 1, 1, 11).setFontWeight('bold');
    sh.setFrozenRows(1);
    PropertiesService.getScriptProperties().setProperty('UPLOAD_delays', JSON.stringify({ at: new Date().toISOString(), by: who, file: String(fileName || '').slice(0, 80), rows: rows.length }));
    clearMgrCache_();
  } finally { lock.releaseLock(); }
  const msg = 'Delay log: ' + rows.length + ' delays read. ' + added + ' new, ' + updated + ' updated, ' + same + ' already there.' + (skipped ? ' ' + skipped + (skipped === 1 ? ' row' : ' rows') + ' skipped (no wait time).' : '') +
    (badDates.length ? ' Skipped ' + badDates.length + ' with a date that looks mistyped (' + badDates.slice(0, 3).join(', ') + '); fix it in the sheet and upload again.' : '');
  const msgStart = beforeStartNote_(rows);
  try { mgrLog_('Uploaded delay log', '', '', who, String(fileName || '') + ' · ' + msg); } catch (e) { /* fine */ }
  return { ok: true, kind: 'delays', added: added, updated: updated, same: same, skipped: skipped + badDates.length, badDates: badDates, rows: rows.length, message: msg + msgStart };
}

/** Goodshuffle status: signed work counts as sales; quotes are pipeline; lost / cancelled are left out. No status = signed (older pastes). */
function projectStage_(status) {
  const s = String(status || '').toLowerCase();
  if (/lost|cancel|declin|void|deleted|expired/.test(s)) return 'lost';
  if (/sign|confirm|complete|booked|won|invoice|paid|closed/.test(s)) return 'signed';
  if (/quote|new|action|proposal|draft|inquir|pending|hold|tentative|sent|open|lead/.test(s)) return 'quote';
  return 'signed';
}
function readGsProjects_() {
  const ex = readExport_(CONFIG.GS_PROJECTS_TAB, GS_PROJECT_COLS);
  if (!ex.ok) return ex;
  const c = ex.cols;
  const seen = {};
  const rows = [], quotes = [];
  ex.rows.forEach(function (r) {
    const dk = cellDateKey_(r[c.date]);
    const status = c.status !== undefined ? String(r[c.status]).trim() : '';
    const stage = projectStage_(status);
    let total = money_(r[c.total]);
    // A quote has no Contract Total until it's signed ("–"); its value is the Quote Total.
    if (stage === 'quote' && c.quote !== undefined) { const q = money_(r[c.quote]); if (q != null && !total) total = q; }
    if (stage === 'quote' && total == null) total = 0;
    if (!dk || total == null || Math.abs(total) > 2000000) return; // blank, or a totals/summary row
    if (r.slice(0, 3).some(function (x) { return /^\s*(grand )?totals?\b/i.test(String(x)); })) return;
    if (stage === 'lost') return;
    const id = projectId_(r, c);
    if (id) { if (seen[id]) return; seen[id] = true; }
    (stage === 'quote' ? quotes : rows).push({ dateKey: dk, total: total, status: status,
      client: c.client !== undefined ? String(r[c.client]).trim() : '', lead: c.lead !== undefined ? String(r[c.lead]).trim() : '' });
  });
  return { ok: rows.length > 0 || quotes.length > 0, rows: rows, quotes: quotes, cols: c, header: ex.header, headerRow: ex.headerRow, message: rows.length ? '' : 'Found the columns in GS Projects, but no rows with a date and a total.' };
}

/** The project number: its own column, or the "(#100000083)" Goodshuffle puts after the project name. */
function projectId_(r, c) {
  if (c.contract !== undefined) { const v = String(r[c.contract] == null ? '' : r[c.contract]).trim().replace(/^'/, '').replace(/^#/, ''); if (v) return v; }
  if (c.name !== undefined) { const m = String(r[c.name] || '').match(/#\s*(\d{5,})/); if (m) return m[1]; }
  return '';
}

function readGsPayments_() {
  const ex = readExport_(CONFIG.GS_PAYMENTS_TAB, GS_PAYMENT_COLS);
  if (!ex.ok) return ex;
  const c = ex.cols;
  const rows = [];
  ex.rows.forEach(function (r) {
    const dk = cellDateKey_(r[c.date]);
    let amt = money_(r[c.amount]);
    if (!dk || amt == null) return;
    const type = c.type !== undefined ? String(r[c.type]) : '';
    if (/refund/i.test(type) && amt > 0) amt = -amt;
    rows.push({ dateKey: dk, amount: amt, client: c.client !== undefined ? String(r[c.client]).trim() : '' });
  });
  return { ok: rows.length > 0, rows: rows, cols: c, header: ex.header, headerRow: ex.headerRow, message: rows.length ? '' : 'Found the columns in GS Payments, but no rows with a date and an amount.' };
}

/** 12 monthly totals for one year from rows with dateKey + a value field. */
function byMonth_(rows, year, field, countOnly) {
  const out = MONTH_ABBR.map(function () { return 0; });
  rows.forEach(function (r) {
    if (Number(r.dateKey.slice(0, 4)) !== year) return;
    out[Number(r.dateKey.slice(5, 7)) - 1] += countOnly ? 1 : r[field];
  });
  return out.map(Math.round);
}
function sumIn_(rows, from, to, field) {
  let s = 0, n = 0;
  rows.forEach(function (r) { if (r.dateKey >= from && r.dateKey <= to) { s += field ? r[field] : 0; n++; } });
  return { sum: Math.round(s), count: n };
}
function lastYearSameDay_(key) { return (Number(key.slice(0, 4)) - 1) + key.slice(4); }

function salesBlock_(R, onlyLead) {
  let P = readGsProjects_();
  if (P.ok && onlyLead) {
    // A Sales Lead's own numbers: only their contracts and quotes.
    P = Object.assign({}, P, { rows: P.rows.filter(function (r) { return sameName_(r.lead, onlyLead); }), quotes: (P.quotes || []).filter(function (q) { return sameName_(q.lead, onlyLead); }) });
  }
  const props = PropertiesService.getScriptProperties();
  if (!P.ok) return { available: false, message: P.message, upload: uploadInfo_('projects') };
  const rows = P.rows;
  const year = Number(R.toKey.slice(0, 4));
  const ytdFrom = year + '-01-01';
  const cur = sumIn_(rows, R.fromKey, R.toKey, 'total');
  const prev = sumIn_(rows, R.prevFromKey, R.prevToKey, 'total');
  const ytd = sumIn_(rows, ytdFrom, R.toKey, 'total');
  const lytd = sumIn_(rows, (year - 1) + '-01-01', lastYearSameDay_(R.toKey), 'total');
  const byLead = {}, byClient = {};
  rows.forEach(function (r) {
    if (r.dateKey < R.fromKey || r.dateKey > R.toKey) return;
    if (P.cols.lead !== undefined) bump_(byLead, r.lead || 'No sales lead', r.total);
    if (P.cols.client !== undefined && r.client) bump_(byClient, r.client, r.total);
  });
  const upcoming = sumIn_(rows, dateKey_(addDays_(new Date(), 1)), '9999-12-31', 'total');
  // Pipeline: quotes for events from today on (older quotes that never signed are left out).
  const todayKey = dateKey_(new Date());
  const openQ = (P.quotes || []).filter(function (q) { return q.dateKey >= todayKey; });
  const qLead = {}, qMonth = {};
  openQ.forEach(function (q) {
    if (P.cols.lead !== undefined) bump_(qLead, q.lead || 'No sales lead', q.total);
    const mk = q.dateKey.slice(0, 7); qMonth[mk] = (qMonth[mk] || 0) + q.total;
  });
  const qMonths = [];
  for (let i = 0; i < 12; i++) { const d = new Date(year, Number(R.toKey.slice(5, 7)) - 1 + i, 1); const mk = d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); qMonths.push({ key: mk, label: MONTH_ABBR[d.getMonth()] + (d.getMonth() === 0 || i === 0 ? ' ' + String(d.getFullYear()).slice(2) : ''), quoted: Math.round(qMonth[mk] || 0), booked: Math.round(sumIn_(rows, mk + '-01', mk + '-31', 'total').sum) }); }
  const pipeline = (P.quotes || []).length ? { open: Math.round(openQ.reduce(function (s, q) { return s + q.total; }, 0)), count: openQ.length, all: P.quotes.length,
    byLead: P.cols.lead !== undefined ? topList_(qLead, 8) : null, months: qMonths, noQuoteCol: P.cols.quote === undefined,
    zero: openQ.filter(function (q) { return !q.total; }).length } : null;
  // Every year in the data (for "Compare with" and the all-years chart). "To date" = Jan 1 to today's month/day in that year.
  const md = R.toKey.slice(5), Y = {};
  rows.forEach(function (r) {
    const y = Number(r.dateKey.slice(0, 4));
    if (y < year - 8 || y > year + 2) return;
    const o = Y[y] || (Y[y] = { year: y, rev: MONTH_ABBR.map(function () { return 0; }), cnt: MONTH_ABBR.map(function () { return 0; }), total: 0, count: 0, toDate: 0, toDateCount: 0 });
    const m = Number(r.dateKey.slice(5, 7)) - 1;
    o.rev[m] += r.total; o.cnt[m]++; o.total += r.total; o.count++;
    if (r.dateKey.slice(5) <= md) { o.toDate += r.total; o.toDateCount++; }
  });
  const years = Object.keys(Y).map(Number).sort().map(function (y) {
    const o = Y[y];
    return { year: y, rev: o.rev.map(Math.round), cnt: o.cnt, total: Math.round(o.total), count: o.count, toDate: Math.round(o.toDate), toDateCount: o.toDateCount };
  });
  const latest = rows.reduce(function (m, r) { return r.dateKey > m ? r.dateKey : m; }, '');
  return {
    available: true,
    rows: rows.length,
    latest: latest,
    updated: props.getProperty('GS_UPDATED') || '',
    upload: uploadInfo_('projects'),
    revenue: cur.sum, contracts: cur.count, avg: cur.count ? Math.round(cur.sum / cur.count) : 0,
    prevRevenue: prev.sum, prevContracts: prev.count,
    ytd: ytd.sum, lytd: lytd.sum, ytdContracts: ytd.count, lytdContracts: lytd.count,
    booked: upcoming.sum, bookedCount: upcoming.count,
    year: year, thisYear: byMonth_(rows, year, 'total'), lastYear: byMonth_(rows, year - 1, 'total'),
    countThisYear: byMonth_(rows, year, 'total', true), countLastYear: byMonth_(rows, year - 1, 'total', true),
    years: years, toDay: md, pipeline: pipeline,
    byLead: P.cols.lead !== undefined ? topList_(byLead, 8) : null,
    topClients: P.cols.client !== undefined ? topList_(byClient, 10) : null,
    clients: P.cols.client !== undefined ? clientStats_(rows, R) : null,
  };
}

/**
 * Client rankings for the Top clients card: this period (with the period before, for change) and all time.
 * Names are matched loosely ("ACME Inc" = "acme inc."), and the most-used spelling is shown.
 * Each list keeps the top 40 by revenue plus the top 40 by number of contracts, so the phone can re-sort instantly.
 */
function clientStats_(rows, R) {
  const norm = function (n) { return String(n || '').toLowerCase().replace(/[.,]/g, '').replace(/\s+/g, ' ').trim(); };
  const per = {}, all = {}, spell = {};
  const add = function (o, k, r) { const x = o[k] || (o[k] = { r: 0, n: 0, l: '', p: 0 }); x.r += r.total; x.n++; if (r.dateKey > x.l) x.l = r.dateKey; return x; };
  let perTotal = 0, allTotal = 0;
  rows.forEach(function (r) {
    const k = norm(r.client);
    if (!k) return;
    const sp = spell[k] || (spell[k] = {}); sp[r.client] = (sp[r.client] || 0) + 1;
    add(all, k, r); allTotal += r.total;
    if (r.dateKey >= R.fromKey && r.dateKey <= R.toKey) { add(per, k, r); perTotal += r.total; }
    else if (r.dateKey >= R.prevFromKey && r.dateKey <= R.prevToKey) { const x = per[k] || (per[k] = { r: 0, n: 0, l: '', p: 0 }); x.p += r.total; }
  });
  const name = function (k) { const sp = spell[k]; return Object.keys(sp).sort(function (a, b) { return sp[b] - sp[a]; })[0]; };
  const pick = function (o) {
    const keys = Object.keys(o).filter(function (k) { return o[k].n > 0; });
    const byR = keys.slice().sort(function (a, b) { return o[b].r - o[a].r; }).slice(0, 40);
    const byN = keys.slice().sort(function (a, b) { return o[b].n - o[a].n || o[b].r - o[a].r; }).slice(0, 40);
    const seen = {};
    return byR.concat(byN).filter(function (k) { if (seen[k]) return false; seen[k] = true; return true; })
      .map(function (k) { const x = o[k]; return { c: name(k), r: Math.round(x.r), n: x.n, l: x.l, p: Math.round(x.p) }; });
  };
  return { period: pick(per), all: pick(all), periodTotal: Math.round(perTotal), allTotal: Math.round(allTotal),
    periodCount: Object.keys(per).filter(function (k) { return per[k].n; }).length, allCount: Object.keys(all).length,
    firstYear: rows.reduce(function (m, r) { const y = Number(r.dateKey.slice(0, 4)); return y < m ? y : m; }, 9999) };
}

function paymentsBlock_(R) {
  const P = readGsPayments_();
  if (!P.ok) return { available: false, message: P.message, upload: uploadInfo_('payments') };
  const rows = P.rows;
  const year = Number(R.toKey.slice(0, 4));
  const cur = sumIn_(rows, R.fromKey, R.toKey, 'amount');
  const prev = sumIn_(rows, R.prevFromKey, R.prevToKey, 'amount');
  const ytd = sumIn_(rows, year + '-01-01', R.toKey, 'amount');
  const lytd = sumIn_(rows, (year - 1) + '-01-01', lastYearSameDay_(R.toKey), 'amount');
  const latest = rows.reduce(function (m, r) { return r.dateKey > m ? r.dateKey : m; }, '');
  return { available: true, rows: rows.length, latest: latest, upload: uploadInfo_('payments'), collected: cur.sum, prevCollected: prev.sum, payments: cur.count,
    ytd: ytd.sum, lytd: lytd.sum, year: year, thisYear: byMonth_(rows, year, 'amount'), lastYear: byMonth_(rows, year - 1, 'amount') };
}

/** Every report column for rows from a date on (active reports only). */
function readReportsFull_(sinceKey) {
  const sh = sheet_(CONFIG.REPORTS_TAB);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const H = reportCols_(sh);
  const first = firstRowSince_(sh, H['Visit Key'] + 1, last, sinceKey);
  if (first > last) return [];
  const width = H._width;
  return sh.getRange(first, 1, last - first + 1, width).getValues().map(function (v) {
    const o = {};
    REPORT_HEADERS.forEach(function (h) { const i = H[h]; o[h] = i != null && i < width ? v[i] : ''; });
    o.dateKey = reportDateKey_(o['Job Date'], o['Visit Key']);
    return o;
  }).filter(function (o) { return o.dateKey && !inactive_(o['Status']) && String(o['Status']); });
}

/** Week (Monday) or month bucket for a date key. */
function bucketOf_(dk, bucket) { return bucket === 'week' ? mondayKey_(dk) : dk.slice(0, 7); }
function bucketList_(R) {
  const out = [];
  if (R.bucket === 'week') {
    for (let d = keyToDate_(mondayKey_(R.fromKey)); dateKey_(d) <= R.toKey; d = addDays_(d, 7)) out.push(dateKey_(d));
  } else {
    const f = keyToDate_(R.fromKey);
    for (let d = new Date(f.getFullYear(), f.getMonth(), 1); dateKey_(d) <= R.toKey; d = new Date(d.getFullYear(), d.getMonth() + 1, 1)) out.push(dateKey_(d).slice(0, 7));
  }
  return out;
}
function bucketLabel_(b) {
  if (b.length === 7) return MONTH_ABBR[Number(b.slice(5, 7)) - 1] + (b.slice(5, 7) === '01' ? ' ' + b.slice(2, 4) : '');
  return Number(b.slice(5, 7)) + '/' + Number(b.slice(8, 10));
}

/**
 * The day the app started: Settings "App tracking starts", else the date of the first job report (remembered).
 * Report-based numbers ignore scheduled jobs before it, so months before the app aren't counted as missing reports.
 */
function trackStart_() {
  const set = CONFIG.TRACK_START ? parseDateKey_(String(CONFIG.TRACK_START)) : '';
  if (set) return set;
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('FIRST_REPORT_DAY');
  if (saved) return saved;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.REPORTS_TAB);
  if (!sh || sh.getLastRow() < 2) return '';
  const col = REPORT_HEADERS.indexOf('Visit Key') + 1;
  let first = '';
  sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    const dk = String(r[0]).split('|')[0];
    if (/^\d{4}-\d{2}-\d{2}$/.test(dk) && (!first || dk < first)) first = dk;
  });
  if (first) props.setProperty('FIRST_REPORT_DAY', first);
  return first;
}
/** Years the dashboard can be filtered to: the years in the sales data (or the last 3), through next year. */
function mgrYears_(sales) {
  const now = new Date().getFullYear();
  let first = now - 3;
  ((sales && sales.years) || []).forEach(function (y) { if (y.year >= now - 10 && y.year < first && y.count) first = y.year; });
  const out = [];
  for (let y = now + 1; y >= first; y--) out.push(y);
  return out;
}
function opsBlock_(R) {
  // Read from whichever comes first: this period or the one before it (with no earlier period to compare, prevFromKey is a far-future placeholder).
  const all = readReportsFull_(R.prevFromKey && R.prevFromKey < R.fromKey ? R.prevFromKey : R.fromKey);
  const inR = function (o) { return o.dateKey >= R.fromKey && o.dateKey <= R.toKey; };
  const inP = function (o) { return o.dateKey >= R.prevFromKey && o.dateKey <= R.prevToKey; };
  const cur = all.filter(inR), prev = all.filter(inP);
  const has = function (o, w) { return String(o['Outcome']).indexOf(w) !== -1; };
  const count = function (list, w) { return list.filter(function (o) { return has(o, w); }).length; };

  // Expected jobs from the schedule (up to yesterday, so today's open jobs don't count as missing).
  const yKey = dateKey_(addDays_(new Date(), -1));
  let start = '';
  try { start = trackStart_(); } catch (e) { start = ''; }
  const expFrom = start && start > R.fromKey ? start : R.fromKey;
  let expected = 0, reported = 0;
  // Department success: contracts each department worked on, and the ones with that department's error.
  // Measured per service event: a contract's delivery and its pickup on a day are separate events (Nov 24 meeting).
  const deptJobs = {}, deptErr = {}, anyErr = {}, allEv = {};
  DEPT_LIST.forEach(function (d) { deptJobs[d] = {}; deptErr[d] = {}; });
  const ck = function (dk, contract, kind) { return dk + '|' + String(contract || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, '') + '|' + (kind || 'DEL'); };
  const markErr = function (depts, dk, contract, kind) {
    if (!contract || dk < expFrom || dk < R.fromKey || dk > R.toKey) return;
    let k = ck(dk, contract, kind);
    // The schedule decides whether that contract was a delivery or a pickup that day.
    if (!allEv[k]) { const o = ck(dk, contract, kind === 'PU' ? 'DEL' : 'PU'); if (allEv[o]) k = o; }
    deptNames_(depts).forEach(function (n) {
      const d = deptName_(n);
      if (!d) return; // Client, Not sure, weather: never a department's error
      deptErr[d][k] = true;
      deptJobs[d][k] = true; // an error means the department was on it
      anyErr[k] = true; allEv[k] = true;
    });
  };
  if (expFrom <= yKey) {
    const sched = readSchedule_(expFrom, yKey);
    const got = {};
    cur.forEach(function (o) { got[String(o['Visit Key'])] = true; });
    const roster = readRoster_(), over = partOverrides_();
    Object.keys(sched).forEach(function (dk) {
      if (dk < expFrom || dk > yKey) return;
      const ev = {};
      sched[dk].vehicles.forEach(function (v) {
        v.jobs.forEach(function (j) {
          if (isExcluded_(j)) return;
          expected++; if (got[repKey_(j)]) reported++;
          if (!j.contract) return;
          const k = ck(dk, j.contract, eventKind_(j.delPu));
          (ev[k] = ev[k] || []).push({ v: v, j: j });
        });
      });
      Object.keys(ev).forEach(function (k) {
        allEv[k] = true;
        const set = deptsForEvent_(k.split('|')[2], ev[k], roster);
        const o = over[k] || {};
        DEPT_LIST.forEach(function (d) { if (o[d] === true || (o[d] !== false && set.indexOf(d) !== -1)) deptJobs[d][k] = true; });
      });
    });
  }

  const delayBy = {}, delayCause = {}, rbDept = {}, rbReason = {}, rbItem = {}, dmgCause = {}, dmgType = {};
  let delayMin = 0, prevDelayMin = 0, rbTrip = 0, rbTripN = 0, rbWait = 0, rbWaitN = 0, dmgQty = 0, extras = 0;
  const site = { all: [0, 0], del: [0, 0], pu: [0, 0] };
  const buckets = {};
  bucketList_(R).forEach(function (b) { buckets[b] = { jobs: 0, delays: 0, runbacks: 0, delayMin: 0 }; });
  cur.forEach(function (o) {
    const b = buckets[bucketOf_(o.dateKey, R.bucket)];
    if (String(o['Status']) === 'Completed' && b) b.jobs++;
    if (has(o, 'Delay')) {
      const m = Number(o['Delay Minutes']) || 0;
      delayMin += m;
      bump_(delayBy, String(o['Delay Reason']), 1);
      bump_(delayCause, String(o['Delay Caused By']), 1);
      if (b) { b.delays++; b.delayMin += m; }
    }
    const oc = String(o['Visit Key']).split('|')[1];
    const okind = eventKind_(o['Del/PU'] || (/\.PU$/.test(String(oc)) ? 'PU' : ''));
    if (has(o, 'Runback')) markErr(o['Runback Department'], o.dateKey, oc, okind);
    if (has(o, 'Delay')) markErr(o['Delay Caused By'], o.dateKey, oc, okind);
    if (has(o, 'Damaged') && CREW_DAMAGE_CAUSES.indexOf(String(o['Damage Cause'])) !== -1) markErr('Delivery', o.dateKey, oc, okind);
    if (has(o, 'Runback')) {
      deptNames_(o['Runback Department']).forEach(function (n) { bump_(rbDept, n, 1); });
      bump_(rbReason, rbType_(o['Runback Reason']), 1);
      rbItemTypes_(o['Runback Item Type'], o['Runback Items']).forEach(function (t) { bump_(rbItem, t, 1); });
      if (o['Runback Trip (min)'] !== '') { rbTrip += Number(o['Runback Trip (min)']) || 0; rbTripN++; }
      if (o['Crew Wait for Runback (min)'] !== '') { rbWait += Number(o['Crew Wait for Runback (min)']) || 0; rbWaitN++; }
      if (b) b.runbacks++;
    }
    if (has(o, 'Damaged')) {
      dmgQty += Number(o['Damage Qty']) || 1;
      bump_(dmgCause, String(o['Damage Cause']), Number(o['Damage Qty']) || 1);
      bump_(dmgType, String(o['Damage Type']), Number(o['Damage Qty']) || 1);
    }
    if (/yes/i.test(String(o['Client Asked for Extra']))) extras++;
    const mos = Number(o['Minutes On Site']);
    if (o['Minutes On Site'] !== '' && !isNaN(mos) && mos > 0 && mos < 1000) {
      site.all[0] += mos; site.all[1]++;
      const dp = String(o['Del/PU']);
      if (/DEL/.test(dp)) { site.del[0] += mos; site.del[1]++; }
      if (/PU/.test(dp)) { site.pu[0] += mos; site.pu[1]++; }
    }
  });
  prev.forEach(function (o) { if (has(o, 'Delay')) prevDelayMin += Number(o['Delay Minutes']) || 0; });
  // Delays from the uploaded delay log (skipped when the crew already reported that delay in the app: same date + contract).
  const appDl = {};
  all.forEach(function (o) { if (has(o, 'Delay')) { const p = String(o['Visit Key']).split('|'); appDl[p[0] + '|' + String(p[1] || '').replace(/^'/, '').replace(/\s+/g, '').replace(/\.[A-Z]+$/, '')] = true; } });
  let dlSkip = 0, dlUp = 0, dlUpPrev = 0, dlBill = 0, dlUnbilled = 0, dlPersonMin = 0;
  const dlLead = {};
  let dlLog = [];
  try { dlLog = readDelayLog_(); } catch (e) { dlLog = []; }
  dlLog.forEach(function (x) {
    if (start && x.dateKey < start) { dlSkip++; return; } // before the app started tracking
    if (x.contract && appDl[x.dateKey + '|' + x.contract]) return;
    if (x.dateKey >= R.prevFromKey && x.dateKey <= R.prevToKey) { dlUpPrev++; prevDelayMin += x.mins; return; }
    if (x.dateKey < R.fromKey || x.dateKey > R.toKey) return;
    dlUp++;
    markErr(delayKind_(x.reason, x.dept).on, x.dateKey, x.contract, 'DEL');
    delayMin += x.mins;
    dlPersonMin += x.mins * (x.people || 1);
    const k = delayKind_(x.reason, x.dept);
    bump_(delayBy, k.reason, 1);
    bump_(delayCause, k.on, 1);
    dlBill += x.billable;
    if (x.billable > 0 && !/^y/i.test(x.billed)) dlUnbilled += x.billable;
    if (x.lead && x.billable > 0) bump_(dlLead, x.lead.split(/\s+/)[0], x.billable);
    const b = buckets[bucketOf_(x.dateKey, R.bucket)];
    if (b) { b.delays++; b.delayMin += x.mins; }
  });
  // Runbacks from the uploaded runback log (skipped when the crew already reported that runback in the app: same date + contract).
  const appRb = {};
  all.forEach(function (o) { if (has(o, 'Runback')) { const p = String(o['Visit Key']).split('|'); appRb[p[0] + '|' + String(p[1] || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '')] = true; } });
  let rbSkip = 0, rbUp = 0, rbUpPrev = 0, rbHours = 0, rbCost = 0, rbBtn = 0, rbBtnPrev = 0;
  const rbWho = {}, rbKind = {};
  // Runbacks sent with the "Report a runback" button: counted once per day + contract (a job report's Runback for the same job wins).
  readRunbackReports_().forEach(function (x) {
    if (start && x.dateKey < start) return;
    const k = x.dateKey + '|' + x.contract;
    if (x.contract && appRb[k]) return;
    if (x.contract) appRb[k] = true; // so the uploaded log doesn't count it again
    if (x.dateKey >= R.prevFromKey && x.dateKey <= R.prevToKey) { rbBtnPrev++; return; }
    if (x.dateKey < R.fromKey || x.dateKey > R.toKey) return;
    rbBtn++;
    markErr(x.dept, x.dateKey, x.contract, x.kind);
    deptNames_(x.dept).forEach(function (n) { bump_(rbDept, n, 1); });
    bump_(rbReason, rbType_(x.reason), 1);
    bump_(rbKind, rbType_(x.reason), 1);
    rbItemTypes_(x.itemType, x.items).forEach(function (t) { bump_(rbItem, t, 1); });
    if (x.trip != null && !isNaN(x.trip)) { rbTrip += x.trip; rbTripN++; }
    if (x.wait != null && !isNaN(x.wait)) { rbWait += x.wait; rbWaitN++; }
    const b = buckets[bucketOf_(x.dateKey, R.bucket)];
    if (b) b.runbacks++;
  });
  let rbLog = [];
  try { rbLog = readRunbackLog_(); } catch (e) { rbLog = []; }
  rbLog.forEach(function (x) {
    if (start && x.dateKey < start) { rbSkip++; return; } // before the app started tracking
    if (x.contract && appRb[x.dateKey + '|' + x.contract]) return;
    if (x.dateKey >= R.prevFromKey && x.dateKey <= R.prevToKey) { rbUpPrev++; return; }
    if (x.dateKey < R.fromKey || x.dateKey > R.toKey) return;
    rbUp++;
    markErr([x.dept, x.dept2].join(', '), x.dateKey, x.contract, 'DEL');
    rbHours += x.hours; rbCost += x.expense;
    deptNames_([x.dept, x.dept2].join(', ')).forEach(function (n) { bump_(rbDept, n, 1); });
    bump_(rbReason, runbackKind_(x.desc), 1);
    bump_(rbKind, runbackKind_(x.desc), 1);
    rbItemTypes_('', x.desc).forEach(function (t) { bump_(rbItem, t, 1); });
    String(x.who).split(/\s*[\/,&]\s*|\s+and\s+/i).filter(Boolean).forEach(function (w) { bump_(rbWho, w.replace(/\s+ran$/i, '').replace(/^\w/, function (ch) { return ch.toUpperCase(); }), 1); });
    const b = buckets[bucketOf_(x.dateKey, R.bucket)];
    if (b) b.runbacks++;
  });
  const avg = function (p) { return p[1] ? Math.round(p[0] / p[1]) : null; };
  const labels = Object.keys(buckets);

  // Drive time per stop from the Timeline tab.
  let drive = [0, 0];
  const tsh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TIMELINE_TAB);
  if (tsh && tsh.getLastRow() > 1) {
    tsh.getRange(2, 1, tsh.getLastRow() - 1, 11).getValues().forEach(function (r) {
      const dk = cellDateKey_(r[0]);
      if (!dk || dk < R.fromKey || dk > R.toKey || typeof r[3] !== 'number') return;
      const m = Number(r[9]);
      if (r[9] !== '' && !isNaN(m) && m > 0 && m < 300) { drive[0] += m; drive[1]++; }
    });
  }

  // Success = applicable events without that department's error / applicable events. One error per event counts once.
  const rateOf = function (keys, errs) { const n = keys.length, e = keys.filter(function (k) { return errs[k]; }).length; return { n: n, e: e, rate: n ? Math.round((n - e) / n * 1000) / 10 : null }; };
  const deptSuccess = DEPT_LIST.map(function (d) {
    const keys = Object.keys(deptJobs[d]);
    const all = rateOf(keys, deptErr[d]);
    return { dept: d, contracts: all.n, errors: all.e, rate: all.rate,
      del: rateOf(keys.filter(function (k) { return /\|DEL$/.test(k); }), deptErr[d]), pu: rateOf(keys.filter(function (k) { return /\|PU$/.test(k); }), deptErr[d]) };
  }).filter(function (x) { return x.contracts; });
  const evKeys = Object.keys(allEv);
  const dScoreStart = deptScoreStart_();
  return {
    setTimes: (function () { try { return setTimeStats_(R.fromKey, R.toKey); } catch (e) { console.error('Set times: ' + e); return null; } })(),
    deptSuccess: deptSuccess, deptTarget: Number(CONFIG.DEPT_TARGET || 96), deptScoreStart: dScoreStart, deptTrial: R.fromKey < dScoreStart,
    perfect: rateOf(evKeys, anyErr),
    expected: expected, reported: reported, completion: expected ? Math.round(reported / expected * 100) : null, trackStart: start,
    completed: cur.filter(function (o) { return String(o['Status']) === 'Completed'; }).length,
    prevCompleted: prev.filter(function (o) { return String(o['Status']) === 'Completed'; }).length,
    notDone: cur.filter(function (o) { return String(o['Status']) === 'Not Completed'; }).length,
    notDoneList: cur.filter(function (o) { return String(o['Status']) === 'Not Completed'; }).map(function (o) {
      const p = String(o['Visit Key']).split('|');
      return { key: String(o['Visit Key']), dateKey: p[0], job: String(o['Job Name'] || ''), contract: String(o['Contract #'] || '').replace(/^'/, ''), vehicle: String(o['Vehicle'] || p.slice(2).join('|')),
        reason: String(o['Not Completed Reason'] || ''), by: String(o['Submitted By'] || '') };
    }).sort(function (a, b) { return b.dateKey.localeCompare(a.dateKey); }).slice(0, 60),
    delays: { count: count(cur, 'Delay') + dlUp, prev: count(prev, 'Delay') + dlUpPrev, fromLog: dlUp, beforeStart: dlSkip, hours: round1_(delayMin / 60), prevHours: round1_(prevDelayMin / 60),
      byReason: topList_(delayBy), byCause: topList_(delayCause), billable: Math.round(dlBill), unbilled: Math.round(dlUnbilled), personHours: round1_(dlPersonMin / 60), billByLead: topList_(dlLead) },
    runbacks: { client: rbDept.Client || 0, ace: count(cur, 'Runback') + rbUp + rbBtn - (rbDept.Client || 0), count: count(cur, 'Runback') + rbUp + rbBtn, prev: count(prev, 'Runback') + rbUpPrev + rbBtnPrev, fromLog: rbUp, fromButton: rbBtn, beforeStart: rbSkip, byDept: topList_(rbDept), topDept: topList_(rbDept).filter(function (x) { return !!deptName_(x.label); })[0] || null, byReason: topList_(rbReason), byItem: topList_(rbItem), notReported: (function () { try { return runbackList_(R.fromKey, R.toKey).filter(function (x) { return x.notReported; }).length; } catch (e) { return 0; } })(),
      byWho: topList_(rbWho, 10), hours: round1_(rbHours), cost: Math.round(rbCost),
      avgTrip: rbTripN ? Math.round(rbTrip / rbTripN) : null, avgWait: rbWaitN ? Math.round(rbWait / rbWaitN) : null },
    damage: { count: count(cur, 'Damaged'), prev: count(prev, 'Damaged'), qty: dmgQty, byCause: topList_(dmgCause), byType: topList_(dmgType) },
    extras: extras,
    site: { avg: avg(site.all), del: avg(site.del), pu: avg(site.pu), timed: site.all[1] },
    drive: { avg: drive[1] ? Math.round(drive[0] / drive[1]) : null, stops: drive[1] },
    trend: { labels: labels.map(bucketLabel_), keys: labels,
      jobs: labels.map(function (k) { return buckets[k].jobs; }),
      delays: labels.map(function (k) { return buckets[k].delays; }),
      runbacks: labels.map(function (k) { return buckets[k].runbacks; }) },
  };
}

function trucksBlock_(R) {
  const log = readTruckLog_(R.fromKey);
  const by = {};
  Object.keys(log).forEach(function (k) {
    const o = log[k];
    const dk = k.split('|')[0];
    if (dk < R.fromKey || dk > R.toKey) return;
    const v = by[o['Vehicle']] || (by[o['Vehicle']] = { vehicle: o['Vehicle'], days: 0, miles: 0, hours: 0, hoursN: 0, ended: 0, fuel: 0, bed: 0 });
    v.days++;
    const mi = num_(o['Miles Driven']);
    if (mi != null && mi < 1500) v.miles += mi;
    const hr = parseFloat(String(o['Hours Out']));
    if (!isNaN(hr) && hr > 0 && hr < 24) { v.hours += hr; v.hoursN++; }
    if (o['Time In']) {
      v.ended++;
      if (o['Fuel Photo'] || /didn/i.test(String(o['No Fuel Reason']))) v.fuel++;
      if (o['Truck Bed Photo']) v.bed++;
    }
  });
  const rows = Object.keys(by).map(function (k) {
    const v = by[k];
    return { vehicle: v.vehicle, days: v.days, miles: Math.round(v.miles), avgHours: v.hoursN ? round1_(v.hours / v.hoursN) : null,
      fuelPct: v.ended ? Math.round(v.fuel / v.ended * 100) : null, bedPct: v.ended ? Math.round(v.bed / v.ended * 100) : null };
  }).sort(function (a, b) { return b.miles - a.miles; });
  return { rows: rows, miles: rows.reduce(function (n, r) { return n + r.miles; }, 0), truckDays: rows.reduce(function (n, r) { return n + r.days; }, 0) };
}

function crewBlock_(R) {
  const att = readAttendance_(R.fromKey);
  const per = {};
  const tot = { on: 0, grace: 0, late: 0, missed: 0, excused: 0 };
  Object.keys(att).forEach(function (k) {
    const dk = k.split('|')[0], name = k.split('|')[1];
    if (dk > R.toKey || dk < R.fromKey) return;
    const st = att[k];
    const p = per[name] || (per[name] = { name: name, days: 0, on: 0, late: 0, missed: 0 });
    if (!attCounts_(st)) return; // not in yet, extra (optional) days and days off
    if (st !== ATT_STATUS.MISSED) p.days++; // no clock-in = no arrival time: listed as missed, not counted in the rate
    if (st === ATT_STATUS.ON || st === 'Excused') p.on++;
    if (st === ATT_STATUS.GRACE || st === ATT_STATUS.LATE) p.late++;
    if (st === ATT_STATUS.MISSED) p.missed++;
    tot[st === ATT_STATUS.ON ? 'on' : st === ATT_STATUS.GRACE ? 'grace' : st === ATT_STATUS.LATE ? 'late' : st === ATT_STATUS.MISSED ? 'missed' : 'excused']++;
  });
  const days = tot.on + tot.grace + tot.late + tot.excused; // the rate is out of days with a clock-in (or excused)
  let scores = [];
  try {
    const hit = getBig_('scoreboard');
    const sb = hit ? JSON.parse(hit) : buildScoreboard_();
    scores = sb.people.map(function (p) { return { name: p.name, team: p.team, score: p.score, rank: p.rank, days: p.days, ranked: p.ranked }; });
    scores.month = sb.month;
  } catch (e) { /* scores optional */ }
  return {
    onTime: { rate: days ? Math.round((tot.on + tot.excused) / days * 100) : null, days: days, totals: tot,
      people: Object.keys(per).map(function (k) { const p = per[k]; p.rate = p.days ? Math.round(p.on / p.days * 100) : null; return p; })
        .filter(function (p) { return p.days || p.missed; }).sort(function (a, b) { return (a.rate - b.rate) || (b.days - a.days); }) },
    scores: scores, scoreMonth: scores.month || '',
  };
}

function buildManager_(period) {
  const R = mgrRange_(period);
  const safe = function (fn) { try { return fn(R); } catch (e) { console.error(e); return { error: String(e.message || e) }; } };
  /* Operations (jobs, trucks, crew) start when the app started tracking, so the weeks before it don't show as empty.
     There's no app data before that to compare with, so those sections skip the "vs prior period" comparison. */
  let RO = R;
  try {
    const st = trackStart_();
    if (st && st > R.fromKey) RO = Object.assign({}, R, { fromKey: st > R.toKey ? R.toKey : st, prevFromKey: '9999-99-99', prevToKey: '0000-00-00', noPrev: true });
  } catch (e) { RO = R; }
  const safeO = function (fn) { try { return fn(RO); } catch (e) { console.error(e); return { error: String(e.message || e) }; } };
  const d = {
    uploads: uploadsInfo_(),
    period: { key: R.key, label: R.label, vs: R.vs, from: R.fromKey, to: R.toKey, prevFrom: R.prevFromKey, prevTo: R.prevToKey, bucket: R.bucket, partial: !!R.partial },
    updated: Utilities.formatDate(new Date(), tz_(), 'EEE M/d h:mm a'),
    sales: safe(salesBlock_),
    payments: safe(paymentsBlock_),
    ops: safeO(opsBlock_),
    trucks: safeO(trucksBlock_),
    crew: safeO(crewBlock_),
    calls: safe(callsBlock_),
  };
  d.period.years = mgrYears_(d.sales);
  d.period.opsFrom = RO.fromKey;
  d.period.opsNoPrev = !!RO.noPrev;
  if (RO.noPrev && d.ops && !d.ops.error) {
    d.ops.prevCompleted = null;
    ['delays', 'runbacks', 'damage'].forEach(function (k) { if (d.ops[k]) d.ops[k].prev = null; });
    if (d.ops.delays) d.ops.delays.prevHours = null;
  }
  return d;
}

/** Manager page data (cached 10 minutes per period; a pasted Goodshuffle export clears it). */
function getManagerDashboard(mpin, period, fresh) {
  if (!can_(mpin, 'ops') && !can_(mpin, 'sales')) throw new Error('MANAGER');
  if (!MGR_PERIODS[period] && !MGR_PERIOD_RE.test(String(period || ''))) period = '90';
  const cache = CacheService.getScriptCache();
  if (!MGR_PERIODS[period]) { // remember picked years / months so an upload clears them too
    try { const L = JSON.parse(cache.get('mgr:picked') || '[]'); if (L.indexOf(period) === -1) { L.push(period); cache.put('mgr:picked', JSON.stringify(L.slice(-40)), 21600); } } catch (e) { /* fine */ }
  }
  if (!fresh) {
    const hit = cache.get('mgr:' + period);
    if (hit) return moneyFor_(mpin, JSON.parse(hit));
  }
  const d = buildManager_(period);
  try { cache.put('mgr:' + period, JSON.stringify(d), 600); } catch (e) { /* too big to cache */ }
  return moneyFor_(mpin, d);
}
/** With accounts on, only Owners see sales and payments; Managers get the operations side. */
function moneyFor_(mpin, d) {
  if (String(mpin || '').indexOf('A.') !== 0) {
    // Shared PINs: the owner PIN opens the Business view. Until an owner PIN is set, the manager PIN keeps seeing everything.
    if (isOwnerPin_(mpin) || !CONFIG.OWNER_PIN) return Object.assign({}, d, { owner: true, acct: false });
    return Object.assign({}, d, { sales: { hidden: true }, payments: { hidden: true }, owner: false });
  }
  const a = acctFromToken_(mpin);
  if (a && a.role === 'Sales Lead' && canRole_(a.role, 'sales')) {
    // Sales Leads: their own sales and pipeline only; no payments or company-wide numbers.
    const ck = 'mgr:own:' + d.period.key + ':' + a.id;
    const cache = CacheService.getScriptCache();
    let own = null;
    try { own = JSON.parse(cache.get(ck) || 'null'); } catch (e) { own = null; }
    if (!own) { try { own = salesBlock_(mgrRange_(d.period.key), a.name); } catch (e) { own = { available: false, message: String(e.message || e) }; } try { cache.put(ck, JSON.stringify(own), 600); } catch (e) { /* fine */ } }
    own.mine = a.name; own.byLead = null;
    return Object.assign({}, d, { sales: own, payments: { hidden: true }, owner: true, acct: true, mine: a.name, access: accessFor_(mpin) });
  }
  if (a && (a.role === 'Owner' || canRole_(a.role, 'sales'))) return Object.assign({}, d, { owner: true, acct: true, access: accessFor_(mpin) });
  return Object.assign({}, d, { sales: { hidden: true }, payments: { hidden: true }, owner: false, access: accessFor_(mpin) });
}

function checkGsDataMenu() {
  const fmt = function (n) { return '$' + Math.round(n).toLocaleString('en-US'); };
  const p = readGsProjects_();
  const q = readGsPayments_();
  const colNames = function (ex, map) {
    return Object.keys(map).map(function (k) {
      k = k.replace(/^\*/, '');
      return k + ': ' + (ex.cols && ex.cols[k] !== undefined ? 'column ' + String.fromCharCode(65 + ex.cols[k]) + (ex.header ? ' "' + String(ex.header[ex.cols[k]]).trim() + '"' : '') : 'not found');
    }).join('\n') + (ex.headerRow ? '\n(header row ' + ex.headerRow + ')' : '');
  };
  let msg = 'GS Projects: ' + (p.ok ? p.rows.length + ' projects (lost/cancelled skipped), ' + fmt(p.rows.reduce(function (n, r) { return n + r.total; }, 0)) + ' total.\n' + colNames(p, GS_PROJECT_COLS) : p.message);
  msg += '\n\nGS Payments: ' + (q.ok ? q.rows.length + ' payments, ' + fmt(q.rows.reduce(function (n, r) { return n + r.amount; }, 0)) + ' net.\n' + colNames(q, GS_PAYMENT_COLS) : q.message);
  PropertiesService.getScriptProperties().setProperty('GS_UPDATED', new Date().toISOString());
  clearMgrCache_();
  SpreadsheetApp.getUi().alert(msg);
}

/* ============================== File uploads (Goodshuffle exports) ============================== */
/*
 * The owner uploads the Goodshuffle Projects download or the Client Activity export from the dashboard
 * (CSV or Excel; the phone reads the file and sends the rows). The server works out which one it is, merges it
 * into GS Projects / GS Payments without duplicates (a project's newest row wins; payments already there are
 * kept once), keeps every column, saves the previous tab to a backup, and refreshes the dashboard.
 */
const UPLOAD_KINDS = {
  projects: { tab: function () { return CONFIG.GS_PROJECTS_TAB; }, cols: GS_PROJECT_COLS, label: 'Goodshuffle Projects (sales)', hint: /project/i },
  payments: { tab: function () { return CONFIG.GS_PAYMENTS_TAB; }, cols: GS_PAYMENT_COLS, label: 'Goodshuffle Client Activity (payments)', hint: /activity|payment|financ|transaction/i },
};
function requireMoney_(tok) {
  if (String(tok || '').indexOf('A.') === 0) { const a = requireRole_(tok, 'Lead'); if (!canRole_(a.role, 'sales') || a.role === 'Sales Lead') throw new Error('MANAGER'); return a; }
  checkManager_(tok);
  if (CONFIG.OWNER_PIN && !isOwnerPin_(tok)) throw new Error('Owners only');
  return { name: isOwnerPin_(tok) ? 'Owner' : 'Manager' };
}
/** Which export is this? Each kind's own columns (sales lead, status / payment type, method) break ties. */
function detectUpload_(vals, fileName, kindHint) {
  const tries = Object.keys(UPLOAD_KINDS).map(function (k) { const m = matchExport_(vals, UPLOAD_KINDS[k].cols, 'the file'); return { kind: k, m: m }; })
    .filter(function (t) { return t.m.ok; });
  if (kindHint && UPLOAD_KINDS[kindHint]) { const t = tries.filter(function (x) { return x.kind === kindHint; })[0]; if (t) return t; }
  if (!tries.length) return null;
  tries.forEach(function (t) {
    const c = t.m.cols;
    t.points = t.m.score + (UPLOAD_KINDS[t.kind].hint.test(fileName || '') ? 3 : 0) +
      (t.kind === 'projects' ? (c.lead !== undefined ? 2 : 0) + (c.status !== undefined ? 1 : 0) + (c.contract !== undefined ? 1 : 0)
        : (c.type !== undefined ? 2 : 0) + (c.method !== undefined ? 2 : 0));
  });
  tries.sort(function (a, b) { return b.points - a.points; });
  return tries[0];
}
function uploadRowKey_(kind, r, c) {
  const g = function (k) { return c[k] !== undefined ? String(r[c[k]] == null ? '' : r[c[k]]).trim().toLowerCase() : ''; };
  const dk = cellDateKey_(r[c.date]) || '';
  if (kind === 'projects') { const id = projectId_(r, c); return id ? 'id:' + id : 'p:' + dk + '|' + g('client') + '|' + g('name') + '|' + money_(r[c.total]); }
  return 'y:' + dk + '|' + g('client') + '|' + money_(r[c.amount]) + '|' + g('type') + '|' + g('method');
}
function cellText_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'M/d/yyyy' + (v.getHours() || v.getMinutes() ? ' h:mm a' : '')) : v; }

/** Phone: rows is the file as a grid (first sheet). kindHint is 'projects' / 'payments' when the owner chose. */
function uploadDataFile(tok, fileName, rows, kindHint) {
  requireCan_(tok, 'upload');
  if (!Array.isArray(rows) || rows.length < 2) return { ok: false, message: 'That file looks empty.' };
  if (rows.length > 60000) return { ok: false, message: 'That file is too big (over 60,000 rows). Export a shorter date range.' };
  const width = Math.min(80, rows.reduce(function (n, r) { return Math.max(n, (r || []).length); }, 0));
  const vals = rows.map(function (r) { r = (r || []).slice(0, width); while (r.length < width) r.push(''); return r.map(function (x) { return x == null ? '' : String(x); }); });
  // A Homebase timesheet has a name and a clock-in column; Goodshuffle files have money columns.
  // RingCentral call volume (Company Numbers export or a call log).
  const calls = callsDetect_(vals, fileName);
  if (calls) return uploadCalls_(tok, fileName, calls);
  const hb = homebaseRows_(vals);
  // A runback log: says "runback" in its title or file name, with a date, a description and a department / who / hours / expense.
  const titleTxt = (String(fileName || '') + ' ' + vals.slice(0, 3).map(function (r) { return r.join(' '); }).join(' ')).toLowerCase();
  const rb = matchExport_(vals, RUNBACK_COLS, 'the file');
  if (rb.ok && (kindHint === 'runbacks' || /run ?back/.test(titleTxt)) && (rb.cols.dept !== undefined || rb.cols.who !== undefined || rb.cols.hours !== undefined)) return uploadRunbacks_(tok, fileName, vals, rb);
  const dl = matchExport_(vals, DELAY_COLS, 'the file');
  if (dl.ok && (kindHint === 'delays' || (/delay|wait time/.test(titleTxt) && !/run ?back/.test(titleTxt)))) return uploadDelays_(tok, fileName, vals, dl);
  const det = detectUpload_(vals, fileName, kindHint);
  // Goodshuffle files have their own columns (project ID, sales lead, status / payment type, method); a timesheet doesn't.
  const gsCols = det ? Object.keys(det.m.cols).filter(function (k) { return ['contract', 'lead', 'status', 'type', 'method'].indexOf(k) !== -1; }).length : 0;
  if (hb.found && hb.rows.length && gsCols < 2 && kindHint !== 'projects' && kindHint !== 'payments') return uploadHomebase_(tok, fileName, vals, hb);
  if (hb.found && !det) return uploadHomebase_(tok, fileName, vals, hb);
  if (!det) return { ok: false, message: 'The app couldn’t tell what this file is. It takes a Goodshuffle Projects download (sales), a Goodshuffle Client Activity export (payments), a Homebase timesheet (clock-ins), a runback log, a delay log (with “Runback” or “Delay” in its title or file name), or a RingCentral Company Numbers export (calls). Check the file has its header row (column names) and try again.' };
  let me;
  try { me = requireMoney_(tok); } catch (e) { return { ok: false, kind: det.kind, message: 'This is a Goodshuffle ' + (det.kind === 'projects' ? 'sales' : 'payments') + ' file. Only an owner can upload those.' }; }
  const kind = det.kind, K = UPLOAD_KINDS[kind], tab = K.tab();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let added = 0, updated = 0, same = 0, skipped = 0, total = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(tab);
    if (!sh) sh = ss.insertSheet(tab);
    const old = sh.getLastRow() >= 2 ? sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues() : [];
    const oldEx = old.length ? matchExport_(old, K.cols, tab) : { ok: false };
    // Columns: the new file's, then any older ones it doesn't have (nothing is lost).
    const label = function (h) { return String(h == null ? '' : h).trim(); };
    const header = [], at = {};
    const addCol = function (h) { const k = label(h).toLowerCase(); if (!k || at[k] !== undefined) return; at[k] = header.length; header.push(label(h)); };
    det.m.header.forEach(addCol);
    if (oldEx.ok) oldEx.header.forEach(addCol);
    const place = function (srcHeader, r) {
      const out = header.map(function () { return ''; });
      srcHeader.forEach(function (h, i) { const k = label(h).toLowerCase(); if (k && at[k] !== undefined && r[i] !== '' && r[i] != null) out[at[k]] = cellText_(r[i]); });
      return out;
    };
    const keep = (kind === 'projects')
      ? function (r, c) { // a quote can have a blank Contract Total; it's kept if it has a Quote Total or a quote status
        const money = money_(r[c.total]) != null || (c.quote !== undefined && money_(r[c.quote]) != null) || (c.status !== undefined && projectStage_(r[c.status]) === 'quote');
        return !!cellDateKey_(r[c.date]) && money && !r.slice(0, 3).some(function (x) { return /^\s*(grand )?totals?\b/i.test(String(x)); }); }
      : function (r, c) { return !!cellDateKey_(r[c.date]) && money_(r[c.amount]) != null; };
    const order = [], byKey = {};
    const put = function (key, row, fromNew) {
      if (byKey[key] === undefined) { byKey[key] = order.length; order.push(row); if (fromNew) added++; return; }
      if (!fromNew) return;
      const prev = order[byKey[key]];
      const merged = row.map(function (v, i) { return v === '' ? prev[i] : v; }); // a column the new file leaves blank keeps what was there
      if (JSON.stringify(prev.map(String)) === JSON.stringify(merged.map(String))) same++; else { order[byKey[key]] = merged; updated++; }
    };
    const seenOld = {};
    if (oldEx.ok) oldEx.rows.forEach(function (r) {
      if (!keep(r, oldEx.cols)) return;
      let k = uploadRowKey_(kind, r, oldEx.cols);
      if (kind === 'payments') { seenOld[k] = (seenOld[k] || 0) + 1; k += '#' + seenOld[k]; }
      put(k, place(oldEx.header, r), false);
    });
    const seenNew = {};
    det.m.rows.forEach(function (r) {
      if (!keep(r, det.m.cols)) { if (r.some(function (x) { return String(x).trim(); })) skipped++; return; }
      total++;
      let k = uploadRowKey_(kind, r, det.m.cols);
      if (kind === 'payments') { seenNew[k] = (seenNew[k] || 0) + 1; k += '#' + seenNew[k]; }
      put(k, place(det.m.header, r), true);
    });
    if (!total) return { ok: false, message: 'Found the columns, but no rows with a date and ' + (kind === 'projects' ? 'a total' : 'an amount') + '.' };
    // Backup of the tab as it was, then write the merged list.
    if (old.length) {
      const bname = tab + ' (before last upload)';
      let b = ss.getSheetByName(bname);
      if (!b) { b = ss.insertSheet(bname); try { b.hideSheet(); } catch (e) { /* fine */ } }
      b.clearContents();
      b.getRange(1, 1, old.length, old[0].length).setValues(old);
    }
    sh.clearContents();
    const out = [header].concat(order);
    sh.getRange(1, 1, out.length, header.length).setValues(out);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    const props = PropertiesService.getScriptProperties();
    props.setProperty('GS_UPDATED', new Date().toISOString());
    props.setProperty('UPLOAD_' + kind, JSON.stringify({ at: new Date().toISOString(), by: me.name || '', file: String(fileName || '').slice(0, 80), rows: total }));
    clearMgrCache_();
  } finally { lock.releaseLock(); }
  let qn = 0;
  const stages = {};
  if (kind === 'projects' && det.m.cols.status !== undefined) det.m.rows.forEach(function (r) {
    if (!cellDateKey_(r[det.m.cols.date])) return;
    const st = String(r[det.m.cols.status] || '').trim() || '(no status)', stage = projectStage_(st);
    if (stage === 'quote') qn++;
    const k = st + '|' + stage; stages[k] = (stages[k] || 0) + 1;
  });
  // How each Goodshuffle status was counted, biggest first: e.g. "Contract Signed 1,204 → sales".
  const stageList = Object.keys(stages).sort(function (a, b) { return stages[b] - stages[a]; }).map(function (k) {
    const p = k.split('|'); return { status: p[0], as: p[1], n: stages[k] };
  });
  const msg = K.label + ': ' + total + ' rows read' + (qn ? ' (' + qn + ' quotes, kept apart from sales)' : '') + '. ' + added + ' new, ' + updated + ' updated, ' + same + ' already there.' + (skipped ? ' ' + skipped + ' rows skipped (no date or amount, or a totals row).' : '');
  try { mgrLog_('Uploaded ' + (kind === 'projects' ? 'sales' : 'payments') + ' file', '', '', me.name || '', String(fileName || '') + ' · ' + msg); } catch (e) { /* fine */ }
  return { ok: true, kind: kind, tab: tab, quotes: qn, stages: stageList, added: added, updated: updated, same: same, skipped: skipped, rows: total, message: msg };
}
function uploadsInfo_() { return { projects: uploadInfo_('projects'), payments: uploadInfo_('payments'), homebase: uploadInfo_('homebase'), runbacks: uploadInfo_('runbacks'), delays: uploadInfo_('delays'), calls: uploadInfo_('calls') }; }
function uploadInfo_(kind) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('UPLOAD_' + kind) || 'null'); } catch (e) { return null; }
}

/** Homebase timesheet export: saved to the Homebase Import tab, then clock-ins are scored (on time / late). */
function uploadHomebase_(tok, fileName, vals, hb) {
  if (hb.error) return { ok: false, kind: 'homebase', message: 'This looks like a Homebase timesheet, but: ' + hb.error };
  let who = 'Manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let res;
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(CONFIG.HOMEBASE_TAB);
    if (!sh) sh = ss.insertSheet(CONFIG.HOMEBASE_TAB);
    sh.clearContents();
    sh.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
    res = processHomebase_({ rows: hb.rows, error: '' });
    PropertiesService.getScriptProperties().setProperty('UPLOAD_homebase', JSON.stringify({ at: new Date().toISOString(), by: who, file: String(fileName || '').slice(0, 80), rows: hb.rows.length }));
    clearMgrCache_();
  } finally { lock.releaseLock(); }
  const days = hb.rows.reduce(function (o, r) { o[r.dateKey] = 1; return o; }, {});
  const msg = 'Homebase timesheet: ' + hb.rows.length + ' clock-ins over ' + Object.keys(days).length + ' days. ' + ((res && res.message) || '');
  try { mgrLog_('Uploaded Homebase timesheet', '', '', who, String(fileName || '') + ' · ' + msg); } catch (e) { /* fine */ }
  return { ok: !!(res && res.ok !== false), kind: 'homebase', rows: hb.rows.length, message: msg };
}

/* ============================== Undo / start over (sales and payments) ============================== */
/*
 * Owners only. Every upload already copies the tab to "<tab> (before last upload)".
 *   undo  = swap the tab with that backup (so an undo can itself be undone the same way).
 *   clear = copy the tab to the backup, then empty the tab, ready for clean uploads.
 */
function resetSalesData(tok, which, mode) {
  const me = requireMoney_(tok);
  const K = UPLOAD_KINDS[which];
  if (!K) throw new Error('Pick sales or payments.');
  if (mode !== 'undo' && mode !== 'clear') throw new Error('Pick undo or start over.');
  const label = which === 'projects' ? 'sales (GS Projects)' : 'payments (GS Payments)';
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let msg;
  try {
    const ss = SpreadsheetApp.getActive();
    const tab = K.tab(), bname = tab + ' (before last upload)';
    let sh = ss.getSheetByName(tab);
    if (!sh) sh = ss.insertSheet(tab);
    let b = ss.getSheetByName(bname);
    const grab = function (x) { return x && x.getLastRow() >= 1 && x.getLastColumn() >= 1 ? x.getRange(1, 1, x.getLastRow(), x.getLastColumn()).getValues() : []; };
    const put = function (x, vals) { x.clearContents(); if (vals.length) x.getRange(1, 1, vals.length, vals[0].length).setValues(vals); };
    const cur = grab(sh);
    if (mode === 'undo') {
      const prev = grab(b);
      if (!b || !prev.length) return { ok: false, message: 'There’s no earlier copy of the ' + label + ' to go back to. Use Start over instead.' };
      put(sh, prev);
      put(b, cur);
      msg = 'Undone: the ' + label + ' are back to how they were before the last change (' + Math.max(0, prev.length - 1) + ' rows). Tap undo again to switch back.';
    } else {
      if (!cur.length) return { ok: false, message: 'The ' + label + ' are already empty.' };
      if (!b) { b = ss.insertSheet(bname); try { b.hideSheet(); } catch (e) { /* fine */ } }
      put(b, cur);
      sh.clearContents();
      msg = 'Cleared the ' + label + ' (' + Math.max(0, cur.length - 1) + ' rows). Upload the correct Goodshuffle files to start fresh. Changed your mind? Undo brings them back.';
    }
    const props = PropertiesService.getScriptProperties();
    if (mode === 'clear') props.deleteProperty('UPLOAD_' + which);
    props.setProperty('GS_UPDATED', new Date().toISOString());
    clearMgrCache_();
  } finally { lock.releaseLock(); }
  try { mgrLog_(mode === 'undo' ? 'Undid last ' + (which === 'projects' ? 'sales' : 'payments') + ' upload' : 'Cleared ' + (which === 'projects' ? 'sales' : 'payments') + ' data', '', '', me.name || 'Owner', msg); } catch (e) { /* fine */ }
  return { ok: true, message: msg };
}
