/* ============================== Delivery -> pickup handoff ============================== */
/*
 * Like the Goodshuffle sign-off sheet: the delivery team leaves notes (extra equipment left on site,
 * tent quality, broken/missing items, a note for the pickup team) and the pickup crew sees them on the
 * pickup job card and report.
 */
let HANDOFF_MEMO = null;
function hasTent_(job) { return /tent|canopy|frame|pole|sailcloth|marquee/i.test(String(job.items || '')); }

/*
 * The pickup crew's handoff notes come from a small hidden "Handoff Index" tab: one row per delivery report,
 * written the moment the report is sent. Reading it is far cheaper than scanning four months of Job Reports.
 * Manager fixes, truck renames and the nightly run rebuild it from Job Reports, so it never drifts.
 */
const HANDOFF_TAB = 'Handoff Index';
const HANDOFF_DAYS = 120;
const HANDOFF_HEADERS = ['Visit Key', 'Contract #', 'Job Date', 'Vehicle', 'Crew', 'Sent By', 'Tent Quality', 'Extra Equipment Left', 'Note for Pickup Team', 'Damage', 'Notes', 'Photos'];

/** A delivery report's handoff row, or null when the report isn't a completed delivery. */
function handoffRow_(o) {
  if (String(o['Report Type'] || '') === 'Times only') return null; // the truck with the full report covers the handoff
  const isDel = /DEL/.test(String(o['Del/PU'])) || /Drop-off|Setup/.test(String(o['Work Done']));
  if (!isDel || String(o['Status']) !== 'Completed' || !o.dateKey) return null;
  const dmg = /Damaged/.test(String(o['Outcome'])) ? [o['Damage Qty'] ? '(' + o['Damage Qty'] + ')' : '', o['Damage Item'], o['Damage Type'] ? '– ' + o['Damage Type'] : ''].filter(String).join(' ') : '';
  const notes = String(o['Notes'] || '').split('\n').filter(function (l) { return !/^\[.*\]$/.test(l.trim()); }).join(' ').trim();
  return [String(o['Visit Key'] || ''), "'" + String(o['Contract #']).replace(/^'/, ''), "'" + o.dateKey, String(o['Vehicle'] || ''), String(o['Crew (Schedule)'] || ''),
    String(o['Submitted By'] || ''), String(o['Tent Quality'] || ''), String(o['Extra Equipment Left'] || ''), String(o['Note for Pickup Team'] || ''), dmg, notes,
    reportPhotoList_(o).length];
}
function handoffSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(HANDOFF_TAB);
  if (sh) return { sh: sh, fresh: false };
  sh = ss.insertSheet(HANDOFF_TAB);
  sh.getRange(1, 1, 1, HANDOFF_HEADERS.length).setValues([HANDOFF_HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:C').setNumberFormat('@');
  try { sh.hideSheet(); } catch (e) { /* stays visible */ }
  return { sh: sh, fresh: true };
}
function forgetHandoff_() { HANDOFF_MEMO = null; try { CacheService.getScriptCache().remove('handoff2'); } catch (e) { /* fine */ } }

/** Rebuilds the whole index from Job Reports (manager fixes, renames, nightly). */
function rebuildHandoffIndex_() {
  const sh = handoffSheet_().sh;
  const rows = [];
  readReportsFull_(dateKey_(addDays_(new Date(), -HANDOFF_DAYS))).forEach(function (o) { const r = handoffRow_(o); if (r) rows.push(r); });
  sh.getRange(1, 1, 1, HANDOFF_HEADERS.length).setValues([HANDOFF_HEADERS]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(HANDOFF_HEADERS.length, sh.getLastColumn())).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, HANDOFF_HEADERS.length).setValues(rows);
  try { if (sh.getMaxRows() > rows.length + 70) sh.deleteRows(rows.length + 22, sh.getMaxRows() - rows.length - 21); } catch (e) { /* spare rows are harmless */ }
  forgetHandoff_();
  return rows.length;
}

/** Adds, replaces or removes one job visit's row when a crew report is sent. */
function writeHandoff_(key, o) {
  const got = handoffSheet_();
  if (got.fresh) { rebuildHandoffIndex_(); return; }
  const sh = got.sh;
  const row = handoffRow_(o);
  const last = sh.getLastRow();
  let done = false;
  if (last > 1) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) !== key) continue;
      const rg = sh.getRange(i + 2, 1, 1, HANDOFF_HEADERS.length);
      if (row && !done) { rg.setValues([row]); done = true; } else rg.clearContent(); // blank rows are skipped and tidied nightly
    }
  }
  if (row && !done) sh.appendRow(row);
  forgetHandoff_();
}

/** Latest delivery reports per contract (last 120 days), from the index; cached until the next report comes in. */
function handoffMap_() {
  if (HANDOFF_MEMO) return HANDOFF_MEMO;
  const cache = CacheService.getScriptCache();
  const hit = cache.get('handoff2');
  if (hit) { try { return (HANDOFF_MEMO = JSON.parse(hit)); } catch (e) { /* rebuild */ } }
  const got = handoffSheet_();
  // An index from before the Photos column was added: rebuild it once so the pickup crews get the photo counts.
  if (got.fresh || String(got.sh.getRange(1, HANDOFF_HEADERS.length).getValue()) !== HANDOFF_HEADERS[HANDOFF_HEADERS.length - 1]) rebuildHandoffIndex_();
  const sh = got.sh;
  const map = {};
  const since = dateKey_(addDays_(new Date(), -HANDOFF_DAYS));
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, HANDOFF_HEADERS.length).getDisplayValues().forEach(function (r) {
      const date = String(r[2]).replace(/^'/, '');
      if (!date || date < since) return;
      const c = String(r[1]).replace(/^'/, '');
      (map[c] = map[c] || []).push({ vk: r[0], date: date, vehicle: r[3], crew: r[4], by: r[5], tent: r[6], extraLeft: r[7], note: r[8], damage: r[9], notes: r[10], photos: Number(r[11]) || 0 });
    });
  }
  Object.keys(map).forEach(function (c) { map[c].sort(function (a, b) { return a.date < b.date ? 1 : -1; }); map[c] = map[c].slice(0, 6); });
  try { cache.put('handoff2', JSON.stringify(map), 21600); } catch (e) { /* too big to cache */ }
  return (HANDOFF_MEMO = map);
}
/** Every delivery report from the most recent delivery date (truck team and decor can both deliver one job). */
function handoffFor_(job) {
  const list = (handoffMap_()[String(job.contract)] || []).filter(function (x) { return x.date <= job.dateKey; });
  if (!list.length) return null;
  const d = list[0].date;
  return list.filter(function (x) { return x.date === d; }).map(function (h) { return Object.assign({ label: niceDate_(h.date) }, h); });
}

/*
 * The pickup crew can look at the delivery team's photos (setup, damage, anything they took) for reference.
 * Only photos on the delivery report(s) that this pickup's handoff points to are served.
 */
function handoffReports_(pin, pickupKey) {
  checkPin_(pin);
  const job = findJob_(String(pickupKey || ''));
  if (!job) throw new Error('That pickup isn’t on the schedule any more. Refresh.');
  const list = handoffFor_(job) || [];
  const keys = list.map(function (h) { return h.vk; }).filter(String);
  const reps = keys.length ? reportsByKeys_(keys) : {};
  return list.map(function (h) { return { h: h, o: reps[h.vk] || null }; }).filter(function (x) { return x.o; });
}
function getHandoffPhotos(pin, pickupKey) {
  const out = [];
  handoffReports_(pin, pickupKey).forEach(function (x) {
    reportPhotoList_(x.o).slice(0, 16).forEach(function (p, i) {
      let thumb = '';
      try {
        const f = DriveApp.getFileById(p.id);
        let b = null;
        try { b = f.getThumbnail(); } catch (e) { b = null; }
        if (!b || !b.getBytes().length) { const full = f.getBlob(); b = full.getBytes().length < 600000 ? full : null; }
        if (b) thumb = photoData_(b);
      } catch (e) { thumb = ''; }
      out.push({ vk: x.h.vk, i: i, vehicle: x.h.vehicle, date: x.h.label || niceDate_(x.h.date), label: PHOTO_TAG_LABELS[p.tag] || p.tag, thumb: thumb });
    });
  });
  return { ok: true, photos: out };
}
function getHandoffPhoto(pin, pickupKey, vk, i) {
  const x = handoffReports_(pin, pickupKey).filter(function (y) { return y.h.vk === String(vk); })[0];
  const p = x ? reportPhotoList_(x.o)[Number(i)] : null;
  if (!p) return { ok: false, message: 'That photo isn’t on the delivery report any more.' };
  const f = DriveApp.getFileById(p.id);
  const b = f.getBlob();
  if (b.getBytes().length > 9000000) return { ok: false, message: 'That photo is too big to show here.' };
  return { ok: true, data: photoData_(b), label: PHOTO_TAG_LABELS[p.tag] || p.tag };
}

/* ============================== Manager: review reports ============================== */
function reviewItem_(o) {
  const lines = function (v) { return String(v || '').split('\n').filter(String); };
  const out = String(o['Outcome'] || '');
  return {
    key: String(o['Visit Key']), date: o.dateKey, label: niceDate_(o.dateKey), contract: String(o['Contract #']).replace(/^'/, ''),
    job: String(o['Job Name'] || ''), vehicle: String(o['Vehicle'] || ''), team: String(o['Team'] || ''), crew: String(o['Crew (Schedule)'] || ''), crewNames: crewNamesOf_(o['Crew (Schedule)']),
    by: String(o['Submitted By'] || ''), at: o['Submitted At'] instanceof Date ? Utilities.formatDate(o['Submitted At'], tz_(), 'M/d h:mm a') : '',
    status: String(o['Status']), notDone: String(o['Not Completed Reason'] || ''), delPu: String(o['Del/PU'] || ''),
    work: String(o['Work Done'] || ''), crewSize: String(o['Crew Size'] || ''), conditions: String(o['Site Conditions'] || ''), ranLong: String(o['Ran Long'] || ''),
    outcome: out,
    delay: /Delay/.test(out) ? { min: o['Delay Minutes'], reason: String(o['Delay Reason'] || ''), cause: String(o['Delay Caused By'] || '') } : null,
    runback: /Runback/.test(out) ? { dept: String(o['Runback Department'] || ''), reason: String(o['Runback Reason'] || ''), items: String(o['Runback Items'] || ''), trip: o['Runback Trip (min)'] } : null,
    damage: /Damaged/.test(out) ? { item: String(o['Damage Item'] || ''), qty: String(o['Damage Qty'] || ''), type: String(o['Damage Type'] || ''), cause: String(o['Damage Cause'] || '') } : null,
    extra: /yes/i.test(String(o['Client Asked for Extra'])) ? String(o['Extra Details'] || 'Yes') : '',
    site: { arrive: cellTime_(o['Arrived On Site']), leave: cellTime_(o['Left Site']), min: o['Minutes On Site'] },
    tent: String(o['Tent Quality'] || ''), extraLeft: String(o['Extra Equipment Left'] || ''), pickupNote: String(o['Note for Pickup Team'] || ''),
    notes: String(o['Notes'] || '').split('\n').filter(function (l) { return !/^\[.*\]$/.test(l.trim()); }).join('\n').trim(),
    photos: lines(o['Delivery Photos']).length + lines(o['Pickup Photos']).length + lines(o['Photos']).length,
    photoSkip: String(o['Photo Skipped Reason'] || ''), folder: String(o['Job Photo Folder'] || ''),
    approved: String(o['Manager Approved'] || ''),
    timesOnly: String(o['Report Type'] || '') === 'Times only', mainTruck: String(o['Main Report Truck'] || ''),
  };
}

/** Every active report between two dates (newest first), for the Review screen. */
function getReportsReview(mpin, fromKey, toKey) {
  requireCan_(mpin, 'review');
  const today = dateKey_(new Date());
  toKey = parseDateKey_(toKey) || today;
  fromKey = parseDateKey_(fromKey) || toKey;
  if (fromKey > toKey) { const t = fromKey; fromKey = toKey; toKey = t; }
  if (keyToDate_(toKey) - keyToDate_(fromKey) > 92 * 86400000) fromKey = dateKey_(addDays_(keyToDate_(toKey), -92));
  const items = readReportsFull_(fromKey).filter(function (o) { return o.dateKey <= toKey; }).map(reviewItem_)
    .sort(function (a, b) { return a.date === b.date ? (a.vehicle < b.vehicle ? -1 : a.vehicle > b.vehicle ? 1 : 0) : (a.date < b.date ? 1 : -1); });
  try { // walkthrough videos for these jobs
    const vids = {};
    sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) { if (o['Link']) vids[String(o['Visit Key'])] = String(o['Link']); });
    items.forEach(function (x) { if (vids[x.key]) x.video = vids[x.key]; else if (/DEL|PU/.test(x.delPu) && vidOn_() && x.date >= vidStartFor_(x.delPu)) x.noVideo = true; });
  } catch (e) { /* no videos yet */ }
  return { from: fromKey, to: toKey, items: items.slice(0, 600), more: items.length > 600 };
}

/** Manager approval (the "Manager Approval" line on the old sign-off sheet). */
function approveReports(mpin, keys, approve) {
  requireCan_(mpin, 'review');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const want = {};
    (keys || []).forEach(function (k) { want[k] = true; });
    const dates = Object.keys(want).map(function (k) { return k.split('|')[0]; }).sort();
    if (!dates.length) return { ok: false, message: 'Nothing selected.' };
    const sh = sheet_(CONFIG.REPORTS_TAB);
    ensureHeaders_(sh, REPORT_HEADERS);
    const H = headerIndex_();
    const val = approve === false ? '' : 'Approved ' + Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    let n = 0;
    readReports_(dates[0]).forEach(function (r) {
      if (want[r.key] && r.status && !inactive_(r.status)) { sh.getRange(r.row, H['Manager Approved'] + 1).setValue(val); n++; }
    });
    mgrLog_(approve === false ? 'Removed approval' : 'Approved reports', dates[0], '', n + ' report' + (n === 1 ? '' : 's'), dates[0] === dates[dates.length - 1] ? '' : 'Dates ' + dates[0] + ' to ' + dates[dates.length - 1]);
    return { ok: true, message: (approve === false ? 'Approval removed from ' : 'Approved ') + n + ' report' + (n === 1 ? '' : 's') + '.', value: val };
  } finally { lock.releaseLock(); }
}

/* ============================== Manager: fix reports ============================== */
/*
 * If someone fills out the wrong job (or the wrong truck's time sheet), a manager resets it from the
 * Manager view. The report is kept in the sheet with Status "Reset" (so nothing is lost) and the job goes
 * back to "Report due" for the right person. Every reset is written to the Manager Log tab.
 */
const MGR_LOG_HEADERS = ['When', 'Action', 'Date', 'Truck', 'Job / Contract', 'Details'];

/** 'Replaced' (sent again) and 'Reset' (manager reset) reports no longer count. */
function inactive_(status) { return /^(Replaced|Reset)/.test(String(status || '')); }

function mgrLog_(action, dk, vehicle, job, details) {
  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, 'Manager Log', MGR_LOG_HEADERS);
  sh.appendRow([new Date(), action, dk ? keyToDate_(dk) : '', vehicle || '', job || '', details || '']);
}
function afterMgrChange_() {
  const c = CacheService.getScriptCache();
  c.remove('scoreboard');
  try { rebuildHandoffIndex_(); } catch (e) { forgetHandoff_(); }
  clearMgrCache_();
  try { bumpVersion_('activity'); } catch (e) { /* phones refresh a little later */ }
}

/** One day's jobs and time sheets with who sent what, for the Fix reports screen. */
function getManagerDay(mpin, dateKey) {
  const dk = parseDateKey_(dateKey) || dateKey_(new Date());
  let mine = null; // a Lead sees only the trucks they were on
  if (!can_(mpin, 'fixall')) {
    requireCan_(mpin, 'fixown');
    if (dk > dateKey_(new Date()) || dk < dateKey_(addDays_(new Date(), -1))) throw new Error('You can fix reports from today and yesterday only.');
    mine = leadTrucks_(mpin, dk) || [];
  }
  const day = readSchedule_(dk)[dk];
  const latest = {};
  readReports_(dk).forEach(function (r) { if (r.date === dk && !inactive_(r.status) && r.status) latest[r.key] = r; });
  const site = siteTimesForDate_(dk);
  const log = readTruckLog_(dk);
  let LOG60 = null;
  const log60 = function () { return LOG60 || (LOG60 = readTruckLog_(dateKey_(addDays_(keyToDate_(dk), -60)))); };
  const roster = readRoster_();
  const dayReports = readReports_(dk).filter(function (r) { return r.date === dk && r.status && !inactive_(r.status); });
  const adjs = readAdjustments_(dk, dk);
  const lcs = readLoadChecks_(dk);
  const trucks = {};
  if (day) day.vehicles.forEach(function (v) { trucks[v.vehicle] = true; });
  const fleet = readFleet_().list.filter(function (t) { return t.active; });
  if (fleet.length) fleet.forEach(function (t) { trucks[t.name] = true; });
  else Object.keys(readTruckLog_(dateKey_(addDays_(keyToDate_(dk), -60)))).forEach(function (k) { trucks[k.split('|').slice(1).join('|')] = true; });
  return {
    dateKey: dk, label: day ? day.label : niceDate_(dk), found: !!day, lead: !!mine,
    trucks: mine ? [] : Object.keys(trucks).filter(String).sort(),
    vehicles: day ? day.vehicles.filter(function (v) { return v.jobs.length && (!mine || mine.indexOf(v.vehicle) !== -1); }).map(function (v) {
      const t = log[dk + '|' + v.vehicle];
      return {
        vehicle: v.vehicle, crewText: oneLine_(v.crewText),
        crewNames: parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }),
        score: truckScoreInfo_(v, dk, dayReports, log, adjs),
        truck: t ? truckSheetFix_(t) : null,
        lastMiles: lastMileage_(v.vehicle, dk, log60()),
        otherNames: roster.filter(function (p) { return p.active; }).map(function (p) { return p.name; }),
        jobs: v.jobs.map(function (j) {
          const r = latest[repKey_(j)];
          const st = site[j.key];
          return { key: j.key, editKey: repKey_(j), shareVehicle: j.shareVehicle || '', sharedWith: j.sharedWith || null, jobName: j.jobName, contract: j.contract, delPu: j.delPu, movedFrom: j.movedFrom || '',
            report: r ? { status: r.status, by: r.by, at: r.at } : null,
            site: st && (st.arrive || st.leave) ? { arrive: st.arrive, leave: st.leave } : null,
            lc: lcNeeds_(j) ? lcPublic_(lcs[j.key]) : null };
        }),
      };
    }) : [],
  };
}

/* ---------- Manager: edit a sent report ---------- */
const EDIT_COMPARE = ['Submitted By', 'Status', 'Not Completed Reason', 'Work Done', 'Crew Size', 'Site Conditions', 'Ran Long', 'Outcome',
  'Delay Start', 'Delay End', 'Delay Reason', 'Delay Caused By', 'Crew Waiting', 'Client Contact',
  'Runback Found', 'Runback Left Warehouse', 'Runback Arrived', 'Runback Reason', 'Runback Department', 'Runback Items', 'Runback Run By',
  'Runback Caused By', 'Runback Client Note', 'Runback Billable', 'Runback Item Type',
  'Damage Item', 'Damage Qty', 'Damage Type', 'Damage Cause', 'Client Asked for Extra', 'Extra Details', 'Photo Skipped Reason',
  'Arrived On Site', 'Left Site', 'Tent Quality', 'Extra Equipment Left', 'Note for Pickup Team'];
function cmpVal_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'h:mm a');
  return String(v == null ? '' : v).replace(/^'/, '').trim();
}

/** The job plus the sent report's answers, so a manager can correct it in the normal report form. */
function getReportForEdit(mpin, key) {
  requireFixKey_(mpin, key);
  // With accounts on, the shared crew PIN no longer works (that call used to sign the manager out). Use their own sign-in.
  const d = getJobDetail(String(mpin || '').indexOf('A.') === 0 ? mpin : CONFIG.CREW_PIN, key);
  if (d.missing) return { missing: true };
  const dk = String(key).split('|')[0];
  const o = readReportsFull_(dk).filter(function (x) { return String(x['Visit Key']) === key; }).pop();
  if (!o) return { noReport: true };
  const list = function (h) { return String(o[h] || '').split(',').map(function (x) { return x.trim(); }).filter(String); };
  const str = function (h) { return cmpVal_(o[h]); };
  const tm = function (h) { return cellTime_(o[h]); };
  d.prefill = {
    status: str('Status'), notCompletedReason: str('Not Completed Reason'), submittedBy: str('Submitted By'),
    workDone: list('Work Done'), crewSize: str('Crew Size'), conditions: list('Site Conditions'), ranLong: str('Ran Long'),
    outcome: list('Outcome'),
    delay: { start: tm('Delay Start'), end: tm('Delay End'), reason: str('Delay Reason'), causedBy: str('Delay Caused By'), crewWaiting: str('Crew Waiting'), contact: str('Client Contact') },
    runback: { found: tm('Runback Found'), left: tm('Runback Left Warehouse'), arrived: tm('Runback Arrived'), reason: str('Runback Reason'), dept: str('Runback Department'), items: str('Runback Items'), runBy: str('Runback Run By'),
      cause: str('Runback Caused By'), clientNote: str('Runback Client Note'), bill: str('Runback Billable'), itemType: str('Runback Item Type') },
    damage: { item: str('Damage Item'), qty: str('Damage Qty'), type: str('Damage Type'), cause: str('Damage Cause') },
    extra: { asked: str('Client Asked for Extra'), details: str('Extra Details') },
    notes: String(o['Notes'] || '').split('\n').filter(function (l) { return !/^\[.*\]$/.test(l.trim()); }).join('\n'),
    photoSkip: str('Photo Skipped Reason'),
    site: { arrive: tm('Arrived On Site'), leave: tm('Left Site') },
    tentQuality: list('Tent Quality'), extraLeft: str('Extra Equipment Left'), pickupNote: str('Note for Pickup Team'),
    photos: { delivery: String(o['Delivery Photos'] || '').split('\n').filter(String).length, pickup: String(o['Pickup Photos'] || '').split('\n').filter(String).length,
      other: String(o['Photos'] || '').split('\n').filter(String).length },
    sentAt: o['Submitted At'] instanceof Date ? Utilities.formatDate(o['Submitted At'], tz_(), 'EEE M/d h:mm a') : '',
  };
  return d;
}

/* ---------- Manager: switch a job to another truck ---------- */
/*
 * Last-minute truck swaps: the job (and its report, photos, on-site times) moves to the other truck in the
 * app without resetting anything. The schedule sheet itself isn't touched. Stored as a small list of
 * overrides that is applied whenever the schedule is read.
 */
/*
 * Switches live in a small hidden "Truck Switches" tab (Visit Key · Moved To · Changed), not in Script Properties,
 * which cap each value at 9 KB (about 100 switches). Cached for 6 hours; every change rewrites the tab and the cache.
 */
const SWITCH_TAB = 'Truck Switches';
const SWITCH_HEADERS = ['Visit Key (date | contract | scheduled truck)', 'Moved To', 'Changed'];
let SWITCH_MEMO = null;
function switchSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SWITCH_TAB);
  if (!sh) {
    sh = ss.insertSheet(SWITCH_TAB);
    sh.getRange(1, 1, 1, SWITCH_HEADERS.length).setValues([SWITCH_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
    try { sh.hideSheet(); } catch (e) { /* stays visible */ }
  }
  return sh;
}
function truckSwitches_() {
  if (SWITCH_MEMO) return SWITCH_MEMO;
  const cache = CacheService.getScriptCache();
  const hit = cache.get('truckSwitch');
  if (hit) { try { return (SWITCH_MEMO = JSON.parse(hit)); } catch (e) { /* re-read */ } }
  const props = PropertiesService.getScriptProperties();
  const legacy = props.getProperty('TRUCK_SWITCH');
  if (legacy) { // one-time move out of Script Properties
    let old = {};
    try { old = JSON.parse(legacy) || {}; } catch (e) { /* unreadable: drop it */ }
    saveTruckSwitches_(old);
    props.deleteProperty('TRUCK_SWITCH');
    return SWITCH_MEMO;
  }
  const sw = {};
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SWITCH_TAB);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) { if (r[0] && r[1]) sw[r[0]] = r[1]; });
  }
  try { cache.put('truckSwitch', JSON.stringify(sw), 21600); } catch (e) { /* fine */ }
  return (SWITCH_MEMO = sw);
}
function saveTruckSwitches_(sw) {
  const sh = switchSheet_();
  const now = new Date();
  const keys = Object.keys(sw).sort();
  const prev = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) { prev[String(r[0]) + '>' + String(r[1])] = r[2]; });
  const rows = keys.map(function (k) { return [k, sw[k], prev[k + '>' + sw[k]] || now]; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
  SWITCH_MEMO = sw;
  try { CacheService.getScriptCache().put('truckSwitch', JSON.stringify(sw), 21600); } catch (e) { /* fine */ }
}
function applyTruckSwitches_(days) {
  const sw = truckSwitches_();
  if (!Object.keys(sw).length) return days;
  Object.keys(days).forEach(function (dk) {
    const day = days[dk];
    const moves = [];
    day.vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) { const to = sw[j.key]; if (to && to !== v.vehicle) moves.push([v, j, to]); });
    });
    moves.forEach(function (m) {
      const v = m[0], j = m[1], to = m[2];
      v.jobs.splice(v.jobs.indexOf(j), 1);
      let t = day.vehicles.find(function (x) { return x.vehicle === to; });
      if (!t) {
        t = { vehicle: to, crewText: v.crewText, jobs: [] }; // a truck not on today's schedule: same crew drove it
        day.vehicles.splice(day.vehicles.indexOf(v) + 1, 0, t);
      }
      j.movedFrom = v.vehicle;
      j.vehicle = to;
      j.crewText = t.crewText;
      t.jobs.push(j);
    });
  });
  return days;
}

function switchTruck(mpin, key, toVehicle) {
  requireCan_(mpin, 'fixall');
  toVehicle = String(toVehicle || '').trim();
  if (!toVehicle) return { ok: false, message: 'Pick a truck.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dk = String(key).split('|')[0];
    const job = findJob_(key);
    if (!job) return { ok: false, message: 'That job is no longer on the schedule.' };
    const from = job.vehicle;
    if (from === toVehicle) return { ok: false, message: 'The job is already on ' + toVehicle + '.' };
    const day = readSchedule_(dk)[dk];
    const dup = day && day.vehicles.some(function (v) {
      return v.vehicle === toVehicle && v.jobs.some(function (j) { return j.contract === job.contract && j.key !== key; });
    });
    if (dup) return { ok: false, message: toVehicle + ' already has its own report for this job today (#' + job.contract + '). Both trucks keep their own report.' };
    const original = String(key).split('|').slice(2).join('|');
    const sw = truckSwitches_();
    if (toVehicle === original) delete sw[key]; else sw[key] = toVehicle;
    const cutoff = dateKey_(addDays_(new Date(), -120));
    Object.keys(sw).forEach(function (k) { if (k.split('|')[0] < cutoff) delete sw[k]; });
    saveTruckSwitches_(sw);
    Object.keys(SCHEDULE_MEMO).forEach(function (k) { delete SCHEDULE_MEMO[k]; });

    // Sent report(s) follow the job to the new truck; nothing is reset.
    const moved = findJob_(key) || job;
    const roster = readRoster_();
    const H = headerIndex_();
    const sh = sheet_(CONFIG.REPORTS_TAB);
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    let n = 0;
    readReports_(dk).filter(function (r) { return r.key === key && !inactive_(r.status); }).forEach(function (r) {
      sh.getRange(r.row, H['Vehicle'] + 1).setValue(toVehicle);
      sh.getRange(r.row, H['Team'] + 1).setValue(teamFor_(toVehicle, moved.crewText, roster));
      sh.getRange(r.row, H['Crew (Schedule)'] + 1).setValue(moved.crewText);
      appendCell_(sh, r.row, H['Notes'] + 1, '[Truck switched from ' + from + ' to ' + toVehicle + ' by a manager ' + stamp + ']');
      n++;
    });
    mgrLog_('Switched truck', dk, toVehicle, job.jobName + ' #' + job.contract, 'From ' + from + ' to ' + toVehicle + (n ? '; report updated' : '; no report yet'));
    afterMgrChange_();
    try { bumpVersion_(); } catch (e) { /* phones refresh a little later */ }
    return { ok: true, message: job.jobName + ' moved to ' + toVehicle + '.' };
  } finally { lock.releaseLock(); }
}

/** Sets the job's sent report(s) to "Reset" so the right person can fill it out. */
function resetReport(mpin, key) {
  requireFixKey_(mpin, key);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dk = String(key).split('|')[0];
    const rows = readReports_(dk).filter(function (r) { return r.key === key && r.status && !inactive_(r.status); });
    if (!rows.length) return { ok: false, message: 'There is no sent report for this job.' };
    const sh = sheet_(CONFIG.REPORTS_TAB);
    const H = headerIndex_();
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    rows.forEach(function (r) {
      sh.getRange(r.row, H['Status'] + 1).setValue('Reset');
      appendCell_(sh, r.row, H['Notes'] + 1, '[Reset by a manager ' + stamp + '. It was sent by ' + (r.by || 'unknown') + '.]');
    });
    const r = rows[rows.length - 1];
    mgrLog_('Reset job report', dk, r.vehicle, r.jobName + ' #' + r.contract, 'Was sent by ' + (r.by || 'unknown') + ' (' + r.status + ')');
    afterMgrChange_();
    return { ok: true, message: 'Report reset. The job shows “Report due” again.' };
  } finally { lock.releaseLock(); }
}

/** Manager sets (or fixes) a job's Arrived / Left site times. Blank "left" = still on site. */
function setSiteTimes(mpin, key, arrive, leave) {
  requireFixKey_(mpin, key);
  const a = parse24_(arrive), l = parse24_(leave);
  if (!a) return { ok: false, message: 'Enter the arrival time.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const before = siteTimesForDate_(String(key).split('|')[0])[key] || {};
    const now = new Date();
    const st = sheet_(CONFIG.STAMPS_TAB);
    appendRows_(st, [[now, key, 'siteArrive', "'" + a], [now, key, 'siteLeave', l ? "'" + l : ''], [now, key, 'siteEdit', 'Manager']]);
    const dk = String(key).split('|')[0];
    const H = headerIndex_();
    const sh = sheet_(CONFIG.REPORTS_TAB);
    ensureHeaders_(sh, REPORT_HEADERS);
    let job = '#' + (String(key).split('|')[1] || '');
    readReports_(dk).filter(function (r) { return r.key === key && !inactive_(r.status); }).forEach(function (r) {
      writeSiteCells_(sh, H, r.row, ["'" + clock12_(a), l ? "'" + clock12_(l) : '', minutesBetween_(a, l), 'Manager edit']);
      job = r.jobName + ' #' + r.contract;
    });
    const fmt = function (x) { return x ? clock12_(x) : '(blank)'; };
    mgrLog_('Edited on-site times', dk, String(key).split('|')[2] || '', job,
      'Arrived ' + fmt(before.arrive) + ' → ' + fmt(a) + '; Left ' + fmt(before.leave) + ' → ' + fmt(l));
    afterMgrChange_();
    return { ok: true, message: 'On-site times saved: ' + clock12_(a) + (l ? ' to ' + clock12_(l) : ' (still on site)') + '.' };
  } finally { lock.releaseLock(); }
}

/** Clears the Arrived / Left site taps for a job (and on its report, if one was sent). */
function clearSiteTimes(mpin, key) {
  requireFixKey_(mpin, key);
  requireCan_(mpin, 'siteundo');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const st = sheet_(CONFIG.STAMPS_TAB);
    appendRows_(st, SITE_FIELDS.concat(['siteEdit']).map(function (f) { return [now, key, f, '']; }));
    const dk = String(key).split('|')[0];
    const H = headerIndex_();
    const sh = sheet_(CONFIG.REPORTS_TAB);
    let job = '';
    readReports_(dk).filter(function (r) { return r.key === key && !inactive_(r.status); }).forEach(function (r) {
      writeSiteCells_(sh, H, r.row, ['', '', '', '']);
      job = r.jobName + ' #' + r.contract;
    });
    mgrLog_('Cleared on-site times', dk, String(key).split('|')[2] || '', job || ('#' + (String(key).split('|')[1] || '')), '');
    afterMgrChange_();
    return { ok: true, message: 'On-site times cleared.' };
  } finally { lock.releaseLock(); }
}

/** A time sheet row for the Fix reports screen: every field, plus links to its photos. */
function truckSheetFix_(t) {
  const links = function (cell, label) {
    return String(cell || '').split('\n').map(function (x) { return x.trim(); }).filter(Boolean).map(function (x) {
      const m = x.match(/^(\w+):\s*(https?:\S+)$/);
      const tag = m ? m[1] : '', url = m ? m[2] : x;
      return { label: tag === 'odoOut' ? 'Odometer out' : tag === 'odoIn' ? 'Odometer in' : label, url: url };
    }).filter(function (x) { return /^https?:/.test(x.url); });
  };
  return {
    driver: t['Driver'], timeOut: t['Time Out'], timeIn: t['Time In'], timeOut24: parse24_(t['Time Out']), timeIn24: parse24_(t['Time In']),
    milesOut: t['Mileage Out'], milesIn: t['Mileage In'], miles: t['Miles Driven'], hours: t['Hours Out'],
    fueled: t['Fueled Up'], noFuelReason: t['No Fuel Reason'], notes: t['Notes'], startedBy: t['Started By'] || '',
    outSource: t['Time Out Source'] || '', inSource: t['Time In Source'] || '', bedSkipped: t['Truck Photo Skipped'] || '',
    photos: links(t['Odometer Photos'], 'Odometer').concat(links(t['Fuel Photo'], 'Fuel receipt / gauge'), links(t['Truck Bed Photo'], 'Truck bed')),
  };
}

/**
 * Manager (or a Lead, for their own truck today/yesterday) edits a truck's time sheet from Fix reports.
 * Unlike the crew form, a blank here clears the field. Creates the time sheet if the crew never started one.
 * Every change is listed in the Manager Log with what it was before.
 */
function editTruckSheet(mpin, dateKey, vehicle, p) {
  requireFix_(mpin, dateKey, vehicle);
  p = p || {};
  const dk = parseDateKey_(dateKey);
  if (!dk || !vehicle) throw new Error('Pick a day and a truck.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dayKey = dk + '|' + vehicle;
    const sh = truckSheet_();
    const cur = readTruckLog_(dk)[dayKey] || null;
    const rec = {};
    TRUCK_HEADERS.forEach(function (h) { rec[h] = cur ? cur[h] : ''; });
    const before = {};
    ['Driver', 'Time Out', 'Mileage Out', 'Time In', 'Mileage In', 'Fueled Up', 'No Fuel Reason', 'Notes'].forEach(function (h) { before[h] = String(rec[h] == null ? '' : rec[h]); });
    if (!cur) {
      const roster = readRoster_();
      const day = readSchedule_(dk)[dk];
      const v = day ? day.vehicles.find(function (x) { return x.vehicle === vehicle; }) : null;
      rec['Crew (Schedule)'] = v ? v.crewText : '';
      rec['Team'] = teamFor_(vehicle, rec['Crew (Schedule)'], roster);
    }
    rec['Date'] = keyToDate_(dk);
    rec['Day Key'] = dayKey;
    rec['Vehicle'] = vehicle;
    const time = function (v, label) {
      v = String(v == null ? '' : v).trim();
      if (!v) return '';
      if (!parse24_(v)) throw new Error(label + ' isn’t a time. Use something like 7:30 AM.');
      return clock12_(parse24_(v));
    };
    const miles = function (v, label) {
      v = String(v == null ? '' : v).trim();
      if (!v) return '';
      const n = num_(v);
      if (n == null || n > 3000000) throw new Error(label + ' isn’t a mileage number.');
      return n;
    };
    if ('driver' in p) rec['Driver'] = String(p.driver || '').trim();
    if ('timeOut' in p) { const t = time(p.timeOut, 'Time out'); if (t !== rec['Time Out']) rec['Time Out Source'] = t ? 'Manager edit' : ''; rec['Time Out'] = t; }
    if ('timeIn' in p) { const t = time(p.timeIn, 'Time in'); if (t !== rec['Time In']) rec['Time In Source'] = t ? 'Manager edit' : ''; rec['Time In'] = t; }
    if ('mileageOut' in p) rec['Mileage Out'] = miles(p.mileageOut, 'Mileage out');
    if ('mileageIn' in p) rec['Mileage In'] = miles(p.mileageIn, 'Mileage in');
    if ('fueled' in p) {
      rec['Fueled Up'] = /^(Yes|No)$/.test(p.fueled) ? p.fueled : '';
      rec['No Fuel Reason'] = rec['Fueled Up'] === 'No' ? String(p.noFuelReason || '').trim() : '';
    }
    if ('notes' in p) rec['Notes'] = String(p.notes || '').trim().slice(0, 2000);
    const mo = num_(rec['Mileage Out']), mi = num_(rec['Mileage In']);
    if (mo != null && mi != null && mi < mo) return { ok: false, message: 'Mileage in is lower than mileage out. Check the odometer numbers.' };
    rec['Miles Driven'] = (mo != null && mi != null) ? Math.round((mi - mo) * 10) / 10 : '';
    const to = parse24_(rec['Time Out']), ti = parse24_(rec['Time In']);
    rec['Paused (min)'] = pausedMin_(rec['Pauses']) || '';
    rec['Hours Out'] = truckHours_(to, ti, rec['Pauses']);
    if (!rec['Started At'] && (rec['Time Out'] || mo != null)) rec['Started At'] = new Date();
    const changes = Object.keys(before).filter(function (h) { return String(rec[h] == null ? '' : rec[h]) !== before[h]; })
      .map(function (h) { return h + ': ' + (before[h] || '(blank)') + ' → ' + (String(rec[h]) || '(blank)'); });
    if (!changes.length) return { ok: true, message: 'Nothing changed.' };
    const values = TRUCK_HEADERS.map(function (h) { return rec[h] == null ? '' : rec[h]; });
    if (cur) sh.getRange(cur.row, 1, 1, values.length).setValues([values]);
    else sh.appendRow(values);
    mgrLog_(cur ? 'Edited truck time sheet' : 'Added truck time sheet', dk, vehicle, '', changes.join('; '));
    afterMgrChange_();
    return { ok: true, message: cur ? 'Time sheet saved.' : 'Time sheet added.', changes: changes.length };
  } finally { lock.releaseLock(); }
}

/** Takes a truck's time sheet out of use (kept as RESET in the Truck Log) so the right crew can start it again. */
function resetTruckSheet(mpin, dateKey, vehicle) {
  requireFix_(mpin, dateKey, vehicle);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const dk = parseDateKey_(dateKey);
    const dayKey = dk + '|' + vehicle;
    const rec = readTruckLog_(dk)[dayKey];
    if (!rec) return { ok: false, message: 'There is no time sheet for this truck on that day.' };
    const sh = truckSheet_();
    sh.getRange(rec.row, TRUCK_HEADERS.indexOf('Day Key') + 1).setValue('RESET|' + dayKey);
    appendCell_(sh, rec.row, TRUCK_HEADERS.indexOf('Notes') + 1, '[Reset by a manager ' + Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a') + ']');
    const now = new Date();
    const st = sheet_(CONFIG.STAMPS_TAB);
    ['timeOut', 'timeIn'].forEach(function (f) { st.appendRow([now, 'TRUCK|' + dayKey, f, '']); });
    mgrLog_('Reset truck time sheet', dk, vehicle, '', 'Driver was ' + (rec['Driver'] || 'not set') + '; out ' + (rec['Time Out'] || '-') + ', in ' + (rec['Time In'] || '-'));
    afterMgrChange_();
    return { ok: true, message: 'Time sheet reset. The truck can start its day again.' };
  } finally { lock.releaseLock(); }
}

/* ---------- Photo previews on the Review screen ---------- */
/** Drive file IDs of a report's photos, in order: [{ tag, id }]. */
function reportPhotoList_(o) {
  const out = [];
  const add = function (text, tag) {
    String(text || '').split('\n').forEach(function (line) {
      const m = line.match(/\/d\/([\w-]{20,})/) || line.match(/[?&]id=([\w-]{20,})/);
      if (!m) return;
      const t = tag || (line.match(/^\s*(\w+)\s*:/) || [])[1] || 'photo';
      if (!out.some(function (x) { return x.id === m[1]; })) out.push({ tag: t, id: m[1] });
    });
  };
  add(o['Delivery Photos'], 'delivery'); add(o['Pickup Photos'], 'pickup'); add(o['Photos'], '');
  return out;
}
function reportsByKeys_(keys) {
  const want = {}, days = {};
  keys.forEach(function (k) { want[k] = true; days[String(k).split('|')[0]] = true; });
  const first = Object.keys(days).sort()[0];
  const out = {};
  if (!first) return out;
  readReportsFull_(first).forEach(function (o) { const k = String(o['Visit Key']); if (want[k]) out[k] = o; }); // the newest active report wins
  return out;
}
const PHOTO_TAG_LABELS = { delivery: 'Setup', pickup: 'Pickup', delay: 'Delay', damage: 'Damage' };
function photoData_(blob) { return 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes()); }
/** Small previews for a few reports at once: { key: [{ tag, label, thumb }] }. */
function getReportThumbs(mpin, keys) {
  if (!can_(mpin, 'review') && !can_(mpin, 'media') && !can_(mpin, 'fixall')) throw new Error('MANAGER');
  keys = (keys || []).slice(0, 8).map(String);
  const reps = reportsByKeys_(keys), out = {};
  keys.forEach(function (k) {
    const o = reps[k];
    out[k] = !o ? [] : reportPhotoList_(o).slice(0, 24).map(function (p, i) {
      let thumb = '';
      try {
        const f = DriveApp.getFileById(p.id);
        let b = null;
        try { b = f.getThumbnail(); } catch (e) { b = null; }
        if (!b || !b.getBytes().length) { const full = f.getBlob(); b = full.getBytes().length < 600000 ? full : null; }
        if (b) thumb = photoData_(b);
      } catch (e) { thumb = ''; }
      return { i: i, id: p.id, tag: p.tag, label: PHOTO_TAG_LABELS[p.tag] || p.tag, thumb: thumb };
    });
  });
  return out;
}
/** One photo at full size for the viewer. */
function getReportPhoto(mpin, key, i) {
  if (!can_(mpin, 'review') && !can_(mpin, 'media') && !can_(mpin, 'fixall')) throw new Error('MANAGER');
  const o = reportsByKeys_([String(key)])[String(key)];
  const p = o ? reportPhotoList_(o)[Number(i)] : null;
  if (!p) throw new Error('That photo isn’t on this report any more.');
  const f = DriveApp.getFileById(p.id);
  return { data: photoData_(f.getBlob()), url: f.getUrl(), name: f.getName(), label: PHOTO_TAG_LABELS[p.tag] || p.tag };
}

/** The roster names in a crew line ("Alex Casey" -> ['Alex', 'Casey']), so each can open a profile. */
let CREW_ROSTER_MEMO = null;
function crewNamesOf_(text) {
  try {
    if (!CREW_ROSTER_MEMO) CREW_ROSTER_MEMO = readRoster_();
    return parseCrew_(String(text || ''), CREW_ROSTER_MEMO).members.map(function (m) { return m.name; });
  } catch (e) { return []; }
}

/* ---------- Change a whole truck's day to another truck (the crew drove a different truck) ---------- */
/*
 * From a truck card: every job on that truck that day moves to the new truck, and everything already sent comes
 * with it unchanged: job reports, the time sheet, checkout, load checks, pit stops, client sign-offs, damage,
 * walkthrough videos, runbacks and score adjustments are relabeled to the new truck. Nothing is reset or re-sent,
 * and the schedule sheet isn't changed (the same switch list as "Switch truck" on one job).
 */
function getTruckSwapChoices(mpin, dk, from) {
  requireCan_(mpin, 'fixall');
  const day = readSchedule_(dk)[dk];
  const log = readTruckLog_(dk);
  const busy = {};
  ((day && day.vehicles) || []).forEach(function (v) { if (v.jobs.length) busy[v.vehicle] = true; });
  Object.keys(log).forEach(function (k) { if (k.indexOf(dk + '|') === 0) busy[k.split('|').slice(1).join('|')] = true; });
  return { ok: true, trucks: readFleet_().list.filter(function (t) { return t.active && t.name !== from; }).map(function (t) { return { name: t.name, busy: !!busy[t.name] }; }) };
}
/** Relabels matching rows in one tab. test(rowObject) → true to change; sets = { header: value }. Returns rows changed. */
function retagTab_(tab, test, sets) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return 0;
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = vals[0].map(String);
  const tzs = tz_();
  let n = 0;
  for (let i = 1; i < vals.length; i++) {
    const o = {};
    head.forEach(function (h, c) { o[h] = vals[i][c] instanceof Date ? Utilities.formatDate(vals[i][c], tzs, 'yyyy-MM-dd') : String(vals[i][c]); });
    if (!test(o)) continue;
    Object.keys(sets).forEach(function (h) { const c = head.indexOf(h); if (c !== -1) sh.getRange(i + 1, c + 1).setValue(sets[h]); });
    n++;
  }
  return n;
}
function switchTruckDay(mpin, dk, from, to) {
  requireCan_(mpin, 'fixall');
  dk = String(dk || ''); from = String(from || ''); to = String(to || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk) || !from || !to) return { ok: false, message: 'Pick a truck.' };
  if (to === from) return { ok: false, message: 'That’s already the truck.' };
  if (readFleet_().list.map(function (t) { return t.name; }).indexOf(to) === -1) return { ok: false, message: 'That truck isn’t in the Trucks tab.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    Object.keys(SCHEDULE_MEMO).forEach(function (k) { delete SCHEDULE_MEMO[k]; });
    const day = readSchedule_(dk)[dk];
    const v = day && day.vehicles.find(function (x) { return x.vehicle === from; });
    if (!v || !v.jobs.length) return { ok: false, message: from + ' has no jobs that day.' };
    const other = day.vehicles.find(function (x) { return x.vehicle === to && x.jobs.length; });
    const log = readTruckLog_(dk);
    if (other || log[dk + '|' + to]) return { ok: false, message: to + ' is already out that day. To move single jobs onto it, use Switch truck on each job in Fix reports.' };
    const keys = v.jobs.map(function (j) { return j.key; });
    const isKey = function (k) { return keys.indexOf(String(k)) !== -1; };
    // 1. The jobs follow (same switch list the one-job switch uses).
    const sw = truckSwitches_();
    keys.forEach(function (k) { const original = String(k).split('|').slice(2).join('|'); if (to === original) delete sw[k]; else sw[k] = to; });
    saveTruckSwitches_(sw);
    Object.keys(SCHEDULE_MEMO).forEach(function (k) { delete SCHEDULE_MEMO[k]; });
    const roster = readRoster_();
    const team = teamFor_(to, v.crewText, roster);
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    const note = '[Truck changed from ' + from + ' to ' + to + ' by a manager ' + stamp + ']';
    // 2. Sent reports: same report, new truck label.
    const H = headerIndex_();
    const rsh = sheet_(CONFIG.REPORTS_TAB);
    let reps = 0;
    readReports_(dk).filter(function (r) { return isKey(r.key) && !inactive_(r.status); }).forEach(function (r) {
      rsh.getRange(r.row, H['Vehicle'] + 1).setValue(to);
      rsh.getRange(r.row, H['Team'] + 1).setValue(team);
      appendCell_(rsh, r.row, H['Notes'] + 1, note);
      reps++;
    });
    // 3. The time sheet moves to the new truck's name (times, miles, photos unchanged).
    let ts = 0;
    const t = log[dk + '|' + from];
    if (t) {
      const tsh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TRUCK_LOG_TAB);
      tsh.getRange(t.row, TRUCK_HEADERS.indexOf('Day Key') + 1).setValue(dk + '|' + to);
      tsh.getRange(t.row, TRUCK_HEADERS.indexOf('Vehicle') + 1).setValue(to);
      tsh.getRange(t.row, TRUCK_HEADERS.indexOf('Team') + 1).setValue(team);
      appendCell_(tsh, t.row, TRUCK_HEADERS.indexOf('Notes') + 1, note);
      ts = 1;
    }
    // 4. Everything else kept per truck or per job.
    const other_ = {};
    try { other_.checkout = retagTab_(CO_TAB, function (o) { return o['Day Key'] === dk + '|' + from; }, { 'Day Key': dk + '|' + to, 'Truck': to }); } catch (e) { other_.checkout = 0; }
    try { other_.loadChecks = retagTab_(LC_TAB, function (o) { return isKey(o['Visit Key']); }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    try { other_.pitStops = retagTab_(PIT_TAB, function (o) { return o['Date'] === dk && o['Truck'] === from; }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    try { retagTab_(CS_TAB, function (o) { return isKey(o['Visit Key']); }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    try { retagTab_(DMG_TAB, function (o) { return isKey(o['Visit Key']); }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    try { retagTab_(VID_TAB, function (o) { return isKey(o['Visit Key']); }, { 'Vehicle': to }); } catch (e) { /* tab missing */ }
    try { retagTab_(RB_TAB, function (o) { return isKey(o['Job Key']); }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    try { retagTab_('Score Adjustments', function (o) { return o['Date'] === dk && o['Truck'] === from; }, { 'Truck': to }); } catch (e) { /* tab missing */ }
    mgrLog_('Changed truck', dk, to, v.jobs.length + ' job' + (v.jobs.length === 1 ? '' : 's'), 'From ' + from + ' to ' + to + ' · ' + reps + ' report(s), ' + (ts ? 'time sheet' : 'no time sheet') + ' moved with it');
    try { CacheService.getScriptCache().remove('lxlive'); } catch (e) { /* fine */ }
    afterMgrChange_();
    try { bumpVersion_(); } catch (e) { /* phones refresh a little later */ }
    return { ok: true, message: from + ' is now ' + to + ' for that day. Reports' + (ts ? ', the time sheet' : '') + ' and checkout came with it.' };
  } finally { lock.releaseLock(); }
}
