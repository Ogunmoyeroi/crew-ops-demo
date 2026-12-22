/* ============================== On-site times & truck timeline ============================== */
/*
 * Crews tap "Arrived on site" and "Leaving site" on each job card (live server time). The report carries
 * those times, and the Timeline tab lays out each truck's day: left the warehouse -> drive -> on site ->
 * drive -> ... -> back at the warehouse, with drive and on-site minutes for every stop.
 */

/** A time cell from the sheet (text like "10:12 AM", or a time value Sheets converted) -> "10:12" (24-hour). */
function cellTime_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'HH:mm');
  return parse24_(String(v || '').replace(/^'/, ''));
}

/** Live stamps for every job on a date: { visitKey: { field: 'HH:mm' } }. */
function stampsForDate_(dateKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.STAMPS_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const last = sh.getLastRow();
  const first = Math.max(2, last - 3000);
  sh.getRange(first, 1, last - first + 1, 4).getDisplayValues().forEach(function (r) {
    if (String(r[1]).indexOf(dateKey + '|') !== 0) return;
    (out[r[1]] = out[r[1]] || {})[r[2]] = parse24_(r[3]) || r[3];
  });
  return out;
}

/** Arrive / leave per job for a date. A sent report wins (crews may have corrected a time); else live taps. */
function siteTimesForDate_(dateKey, stamps) {
  const out = {};
  const st = stamps || stampsForDate_(dateKey);
  Object.keys(st).forEach(function (k) {
    if (st[k].siteArrive || st[k].siteLeave) out[k] = { arrive: st[k].siteArrive || '', leave: st[k].siteLeave || '', src: st[k].siteEdit ? 'Manager edit' : 'Live' };
  });
  readReports_(dateKey).forEach(function (r) {
    if (r.date !== dateKey || inactive_(r.status) || (!r.arrive && !r.leave)) return;
    const cur = out[r.key] || {};
    out[r.key] = { arrive: r.arrive || cur.arrive || '', leave: r.leave || cur.leave || '', src: r.siteSrc || cur.src || '' };
  });
  return out;
}

/** Writes a live arrive/leave time onto the job's report if one was already sent. */
/*
 * The four on-site columns sit side by side on Job Reports, so they are read and written as one block
 * (one call to the sheet instead of four). Falls back to cell by cell if someone has reordered the columns.
 */
const SITE_COLS = ['Arrived On Site', 'Left Site', 'Minutes On Site', 'Site Time Source'];
function siteBlock_(H) {
  const c = H[SITE_COLS[0]];
  return SITE_COLS.every(function (h, i) { return H[h] === c + i; }) ? c + 1 : 0;
}
function readSiteCells_(sh, H, row) {
  const c = siteBlock_(H);
  if (c) return sh.getRange(row, c, 1, 4).getValues()[0];
  return SITE_COLS.map(function (h) { return sh.getRange(row, H[h] + 1).getValue(); });
}
function writeSiteCells_(sh, H, row, vals) {
  const c = siteBlock_(H);
  if (c) { sh.getRange(row, c, 1, 4).setValues([vals]); return; }
  SITE_COLS.forEach(function (h, i) { sh.getRange(row, H[h] + 1).setValue(vals[i]); });
}
/** Appends several rows in one write (call inside the script lock). */
function appendRows_(sh, rows) {
  if (!rows.length) return;
  const width = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  rows = rows.map(function (r) { return r.concat(new Array(width - r.length).fill('')); });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, width).setValues(rows);
}

function patchReportSite_(key, field, hhmm) {
  const dk = String(key).split('|')[0];
  const H = headerIndex_();
  const sh = sheet_(CONFIG.REPORTS_TAB);
  ensureHeaders_(sh, REPORT_HEADERS);
  const r = readReports_(dk).filter(function (x) { return x.key === key && !inactive_(x.status); }).pop();
  if (!r) return;
  const arrive = field === 'siteArrive' ? hhmm : r.arrive;
  const leave = field === 'siteLeave' ? hhmm : r.leave;
  const cur = readSiteCells_(sh, H, r.row);
  const was = String(cur[3] || '');
  const cell = function (t) { return t ? "'" + clock12_(t) : ''; };
  writeSiteCells_(sh, H, r.row, [
    cell(arrive),
    cell(leave),
    minutesBetween_(arrive, leave),
    !was || was === 'Live' ? 'Live' : 'Mixed',
  ]);
}

function hm_(t) { const m = parseClockMin_(t); return m == null ? null : m; }
function gap_(a, b) { if (a == null || b == null) return null; let d = b - a; if (d < 0) d += 1440; return d; }

/**
 * One truck's day in order. Stops with an arrival are sorted by it; stops not reached yet follow in
 * schedule order. Returns { stops: [...], totals: { drive, onSite, day, stops, done } }.
 */
function truckTimeline_(v, site, logRec, truckStamps) {
  truckStamps = truckStamps || {};
  const outT = parse24_(logRec && logRec['Time Out']) || truckStamps.timeOut || '';
  const inT = parse24_(logRec && logRec['Time In']) || truckStamps.timeIn || '';
  const jobs = v.jobs.map(function (j, i) {
    const s = site[j.key] || {};
    return { kind: 'job', key: j.key, name: j.jobName, contract: j.contract, delPu: j.delPu, address: j.address,
      arrive: s.arrive || '', leave: s.leave || '', src: s.src || '', order: i };
  });
  jobs.sort(function (a, b) {
    if (a.arrive && b.arrive) return hm_(a.arrive) - hm_(b.arrive);
    if (a.arrive) return -1;
    if (b.arrive) return 1;
    return a.order - b.order;
  });
  const stops = [{ kind: 'start', name: 'Left the warehouse', arrive: '', leave: outT }];
  let prev = hm_(outT);
  let drive = 0, onSite = 0, done = 0;
  jobs.forEach(function (j) {
    const a = hm_(j.arrive), l = hm_(j.leave);
    j.drive = gap_(prev, a);
    j.onSite = gap_(a, l);
    if (j.drive != null) drive += j.drive;
    if (j.onSite != null) onSite += j.onSite;
    if (j.arrive && j.leave) done++;
    if (l != null) prev = l; else if (a != null) prev = null; // still on site: next drive unknown
    stops.push(j);
  });
  const end = { kind: 'end', name: 'Back at the warehouse', arrive: inT, leave: '', drive: gap_(prev, hm_(inT)) };
  if (end.drive != null) drive += end.drive;
  stops.push(end);
  return { stops: stops, totals: { drive: drive, onSite: onSite, day: gap_(hm_(outT), hm_(inT)), stops: jobs.length, done: done } };
}

/** Rebuilds the Timeline tab rows for one date (every truck). */
function writeTimeline_(dateKey) {
  const day = readSchedule_(dateKey)[dateKey];
  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, CONFIG.TIMELINE_TAB, TIMELINE_HEADERS);
  ensureHeaders_(sh, TIMELINE_HEADERS);
  // Remove this date's old rows (bottom-up, in runs).
  if (sh.getLastRow() > 1) {
    const col = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = col.length - 1; i >= 0; i--) {
      const k = col[i][0] instanceof Date ? dateKey_(col[i][0]) : parseDateKey_(col[i][0]);
      if (k !== dateKey) continue;
      let j = i;
      while (j > 0) {
        const kk = col[j - 1][0] instanceof Date ? dateKey_(col[j - 1][0]) : parseDateKey_(col[j - 1][0]);
        if (kk !== dateKey) break;
        j--;
      }
      sh.deleteRows(j + 2, i - j + 1);
      i = j;
    }
  }
  if (!day) return 0;
  const site = siteTimesForDate_(dateKey);
  const log = readTruckLog_(dateKey);
  const now = new Date();
  const rows = [];
  day.vehicles.filter(function (v) { return v.jobs.length; }).forEach(function (v) {
    const tl = truckTimeline_(v, site, log[dateKey + '|' + v.vehicle], getStamps_('TRUCK|' + dateKey + '|' + v.vehicle));
    let n = 0;
    tl.stops.forEach(function (s) {
      rows.push([keyToDate_(dateKey), v.vehicle, oneLine_(v.crewText), s.kind === 'job' ? ++n : s.kind === 'start' ? 'Start' : 'End',
        s.name, s.contract ? "'" + s.contract : '', s.delPu || '', s.arrive ? "'" + clock12_(s.arrive) : '', s.leave ? "'" + clock12_(s.leave) : '',
        s.drive == null ? '' : s.drive, s.onSite == null ? '' : s.onSite, oneLine_(s.address || ''), s.src || '', now]);
    });
    rows.push([keyToDate_(dateKey), v.vehicle, oneLine_(v.crewText), 'Total', tl.totals.done + ' of ' + tl.totals.stops + ' stops timed', '', '',
      '', '', tl.totals.drive || '', tl.totals.onSite || '', tl.totals.day == null ? '' : 'Day: ' + tl.totals.day + ' min', '', now]);
  });
  if (rows.length) {
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, TIMELINE_HEADERS.length).setValues(rows);
    sh.getRange(start, 1, rows.length, 1).setNumberFormat('ddd m/d/yyyy');
  }
  return rows.length;
}

function timelinePrompt() {
  const ui = SpreadsheetApp.getUi();
  const ans = ui.prompt('Build truck timeline', 'Date (e.g. 10/30/2026). Leave blank for today.', ui.ButtonSet.OK_CANCEL);
  if (ans.getSelectedButton() !== ui.Button.OK) return;
  const dk = parseDateKey_(ans.getResponseText()) || dateKey_(new Date());
  const n = writeTimeline_(dk);
  ui.alert(n ? 'Timeline tab updated for ' + niceDate_(dk) + ' (' + n + ' rows).' : 'No trucks with jobs on ' + niceDate_(dk) + '.');
}
