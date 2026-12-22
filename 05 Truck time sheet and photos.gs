/* ============================== Truck time sheet ============================== */

function clock12_(hhmm) {
  if (!hhmm) return '';
  const p = String(hhmm).split(':').map(Number);
  return fmtClock_(p[0], p[1] || 0).replace(/^(\d+) /, '$1:00 ');
}

/** "7:12 AM", "7:12:00 PM" or "07:12" -> "07:12" (24-hour). */
function parse24_(v) {
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?$/i);
  if (!m) return '';
  let h = Number(m[1]);
  if (m[3]) h = (h % 12) + (/p/i.test(m[3]) ? 12 : 0);
  return String(h).padStart(2, '0') + ':' + m[2];
}

function num_(v) {
  const s = String(v == null ? '' : v).replace(/[^\d.]/g, '');
  if (!s) return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
}

function truckSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), CONFIG.TRUCK_LOG_TAB, TRUCK_HEADERS);
  ensureHeaders_(sh, TRUCK_HEADERS);
  return sh;
}

/** { 'yyyy-MM-dd|Vehicle': { row, <header>: display value } } */
function readTruckLog_(sinceKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TRUCK_LOG_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const last = sh.getLastRow();
  const first = sinceKey ? firstRowSince_(sh, 1, last, sinceKey) : 2;
  if (first > last) return out;
  sh.getRange(first, 1, last - first + 1, Math.min(TRUCK_HEADERS.length, sh.getMaxColumns())).getDisplayValues().forEach(function (r, i) {
    const o = { row: first + i };
    TRUCK_HEADERS.forEach(function (h, c) { o[h] = r[c] === undefined ? '' : r[c]; });
    if (o['Day Key'] && String(o['Day Key']).indexOf('RESET|') !== 0) out[o['Day Key']] = o; // reset sheets are kept but ignored
  });
  return out;
}

function truckPublic_(o) {
  if (!o) return null;
  return {
    driver: o['Driver'], timeOut: o['Time Out'], timeOut24: parse24_(o['Time Out']), mileageOut: o['Mileage Out'],
    timeIn: o['Time In'], timeIn24: parse24_(o['Time In']), mileageIn: o['Mileage In'],
    miles: o['Miles Driven'], hours: o['Hours Out'], notes: o['Notes'],
    pauses: pauseList_(o['Pauses']), paused: pauseOpen_(o['Pauses']), pausedMin: Number(o['Paused (min)']) || 0,
    fueled: o['Fueled Up'], noFuelReason: o['No Fuel Reason'], hasFuelPhoto: !!o['Fuel Photo'],
    hasBackPhoto: !!o['Truck Bed Photo'], uniform: o['Uniform Check'] || '',
  };
}

function truckDone_(o) {
  return {
    start: !!(o && o['Time Out'] && o['Mileage Out'] !== ''),
    end: !!(o && o['Time In'] && o['Mileage In'] !== ''),
  };
}

/** Most recent mileage recorded for a vehicle before a date, to catch odometer typos. */
function lastMileage_(vehicle, beforeKey, log) {
  let best = null;
  Object.keys(log).forEach(function (k) {
    const o = log[k];
    if (o['Vehicle'] !== vehicle) return;
    const dk = k.split('|')[0];
    if (dk >= beforeKey) return;
    const mi = num_(o['Mileage In']) != null ? num_(o['Mileage In']) : num_(o['Mileage Out']);
    if (mi == null) return;
    if (!best || dk > best.date) best = { date: dk, miles: mi };
  });
  return best;
}

function getTruckDay(pin, dateKey, vehicle) {
  checkPin_(pin);
  const roster = readRoster_();
  const day = readSchedule_(dateKey)[dateKey];
  const v = day ? day.vehicles.find(function (x) { return x.vehicle === vehicle; }) : null;
  const crewText = v ? v.crewText : '';
  const crew = parseCrew_(crewText, roster).members.map(function (m) { return m.name; });
  const others = roster.filter(function (p) { return p.active && crew.indexOf(p.name) === -1; }).map(function (p) { return p.name; });
  const log = readTruckLog_(dateKey_(addDays_(keyToDate_(dateKey), -60)));
  const dayKey = dateKey + '|' + vehicle;
  return {
    key: 'TRUCK|' + dayKey, dateKey: dateKey, dayLabel: niceDate_(dateKey), vehicle: vehicle,
    crewText: crewText, team: teamFor_(vehicle, crewText, roster), crewNames: crew, otherNames: others,
    log: truckPublic_(log[dayKey]), last: lastMileage_(vehicle, dateKey, log), stamps: getStamps_('TRUCK|' + dayKey),
    startedBy: log[dayKey] ? log[dayKey]['Started By'] || '' : '',
    timeline: v ? truckTimeline_(v, siteTimesForDate_(dateKey), log[dayKey], getStamps_('TRUCK|' + dayKey)) : null,
  };
}

/** Saves start and/or end of day for one truck. Blank fields never erase what was saved before. */
function saveTruckDay(pin, p) {
  checkPin_(pin);
  let firstStart = false;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
    const dayKey = p.dateKey + '|' + p.vehicle;
    const sh = truckSheet_();
    const cur = readTruckLog_(p.dateKey)[dayKey] || null;
    if (!(cur && cur['Started At']) && (p.timeOut || num_(p.mileageOut) != null) && p.dateKey === dateKey_(new Date()) && lcBlocks_()) {
      const m = lcMissing_(p.dateKey, p.vehicle);
      if (m.missing.length) throw new Error('Load check: ' + m.missing.length + ' of ' + m.need + ' jobs on this truck aren’t Loaded and Verified yet. Finish the load checks, then start the day.');
    }
    const stamps = getStamps_('TRUCK|' + dayKey);
    const roster = readRoster_();
    const day = readSchedule_(p.dateKey)[p.dateKey];
    const v = day ? day.vehicles.find(function (x) { return x.vehicle === p.vehicle; }) : null;
    const crewText = v ? v.crewText : (cur ? cur['Crew (Schedule)'] : '');

    // Morning entries are signed with the person's own clock-in PIN.
    const startChanged = (p.driver && p.driver !== (cur ? cur['Driver'] : '')) ||
      (p.timeOut && clock12_(p.timeOut) !== (cur ? cur['Time Out'] : '')) ||
      (num_(p.mileageOut) != null && num_(p.mileageOut) !== num_(cur ? cur['Mileage Out'] : ''));
    const startedBy = startChanged ? (p.startedBy || CURRENT_USER_ || '') : '';

    const rec = {};
    TRUCK_HEADERS.forEach(function (h) { rec[h] = cur ? cur[h] : ''; });
    if (startedBy) rec['Started By'] = startedBy;
    rec['Date'] = keyToDate_(p.dateKey);
    rec['Day Key'] = dayKey;
    rec['Vehicle'] = p.vehicle;
    rec['Team'] = teamFor_(p.vehicle, crewText, roster);
    rec['Crew (Schedule)'] = crewText;
    if (p.driver) rec['Driver'] = p.driver;
    if (p.timeOut) {
      rec['Time Out'] = clock12_(p.timeOut);
      rec['Time Out Source'] = timeSource_(['timeOut'], { timeOut: p.timeOut }, stamps, p.phoneStamps);
    }
    if (p.timeIn) {
      rec['Time In'] = clock12_(p.timeIn);
      rec['Time In Source'] = timeSource_(['timeIn'], { timeIn: p.timeIn }, stamps, p.phoneStamps);
    }
    if (num_(p.mileageOut) != null) rec['Mileage Out'] = num_(p.mileageOut);
    if (num_(p.mileageIn) != null) rec['Mileage In'] = num_(p.mileageIn);
    if (p.notes) rec['Notes'] = p.notes;
    if (p.uniform) rec['Uniform Check'] = p.uniform === 'No' ? 'No' + (p.uniformNote ? ': ' + String(p.uniformNote).slice(0, 200) : '') : 'Yes';
    if (p.fueled) {
      rec['Fueled Up'] = p.fueled;
      rec['No Fuel Reason'] = p.fueled === 'No' ? (p.noFuelReason || '') : '';
    }

    const mo = num_(rec['Mileage Out']);
    const mi = num_(rec['Mileage In']);
    rec['Mileage Out'] = mo == null ? '' : mo;
    rec['Mileage In'] = mi == null ? '' : mi;
    if (mo != null && mi != null && mi < mo) throw new Error('Mileage in is lower than mileage out. Check the odometer.');
    rec['Miles Driven'] = (mo != null && mi != null) ? Math.round((mi - mo) * 10) / 10 : '';
    const to = parse24_(rec['Time Out']);
    const ti = parse24_(rec['Time In']);
    if (ti) rec['Pauses'] = pauseClose_(rec['Pauses'], ti); // ending the day closes an open pause
    rec['Paused (min)'] = pausedMin_(rec['Pauses']) || '';
    rec['Hours Out'] = truckHours_(to, ti, rec['Pauses']);

    const saved = (p.photos && p.photos.length) ? savePhotos_(p.photos, truckFolder_(p.vehicle), p.dateKey + ' ' + p.vehicle) : [];
    const odo = photoUrls_(saved, ['odoOut', 'odoIn'], true);
    const fuel = photoUrls_(saved, ['fuel'], false);
    if (odo) rec['Odometer Photos'] = [rec['Odometer Photos'], odo].filter(String).join('\n');
    if (fuel) rec['Fuel Photo'] = [rec['Fuel Photo'], fuel].filter(String).join('\n');
    const bed = photoUrls_(saved, ['truckBack'], false);
    if (bed) rec['Truck Bed Photo'] = [rec['Truck Bed Photo'], bed].filter(String).join('\n');
    if (p.truckSkip && !rec['Truck Bed Photo']) rec['Truck Photo Skipped'] = p.truckSkip;
    if (bed) rec['Truck Photo Skipped'] = '';
    const now = p.savedAt ? new Date(p.savedAt) : new Date();
    if (!rec['Started At'] && (rec['Time Out'] || mo != null)) { rec['Started At'] = now; firstStart = true; }
    if (p.timeIn || num_(p.mileageIn) != null) rec['Ended At'] = now;

    const values = TRUCK_HEADERS.map(function (h) { return rec[h] == null ? '' : rec[h]; });
    if (cur) sh.getRange(cur.row, 1, 1, values.length).setValues([values]);
    else sh.appendRow(values);
    markDone_(p.clientId);
    bumpVersion_('activity');
  } finally {
    lock.releaseLock();
  }
  if (firstStart && p.dateKey === dateKey_(new Date())) lcAlertOnStart_(p.dateKey, p.vehicle, p.startedBy || CURRENT_USER_ || p.driver || '');
  return { ok: true };
}

/* ============================== Pause the day ============================== */
/*
 * Some trucks have jobs hours apart (a morning delivery and an evening pickup). The crew taps Pause day when the gap
 * starts (back at the warehouse, or waiting) and Resume day when they head out again. The time sheet keeps the
 * pauses ("11:30-15:15; 16:00-" in 24-hour time, an open one has no end), and Hours Out leaves the paused time out.
 * Ending the day closes an open pause. A paused truck doesn't get the evening "still to do" push.
 */
function pauseList_(text) {
  return String(text || '').split(/\s*;\s*/).filter(String).map(function (x) {
    const p = x.split('-');
    return { from: parse24_(p[0]), to: parse24_(p[1] || '') };
  }).filter(function (x) { return x.from; });
}
function pauseText_(list) { return list.map(function (x) { return x.from + '-' + (x.to || ''); }).join('; '); }
function pauseOpen_(text) { const l = pauseList_(text); return !!(l.length && !l[l.length - 1].to); }
function pauseClose_(text, at) {
  const l = pauseList_(text);
  if (l.length && !l[l.length - 1].to) l[l.length - 1].to = at;
  return pauseText_(l);
}
function pausedMin_(text) {
  return pauseList_(text).reduce(function (n, x) { return n + (x.to ? Math.max(0, minutesBetween_(x.from, x.to)) : 0); }, 0);
}
function truckHours_(to, ti, pauses) {
  if (!to || !ti) return '';
  return Math.round(Math.max(0, minutesBetween_(to, ti) - pausedMin_(pauses)) / 60 * 100) / 100;
}
/** p = { dateKey, vehicle, action: 'pause' | 'resume', time: 'HH:mm' (optional, defaults to now), clientId }. */
function pauseTruckDay(pin, p) {
  checkPin_(pin);
  p = p || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
    const dayKey = p.dateKey + '|' + p.vehicle;
    const cur = readTruckLog_(p.dateKey)[dayKey];
    if (!cur || !truckDone_(cur).start) return { ok: false, message: 'Start the day first.' };
    if (truckDone_(cur).end) return { ok: false, message: 'This truck’s day is already ended.' };
    const at = parse24_(p.time) || Utilities.formatDate(new Date(), tz_(), 'HH:mm');
    const list = pauseList_(cur['Pauses']);
    const open = list.length && !list[list.length - 1].to;
    if (p.action === 'pause') {
      if (open) return { ok: false, message: 'The day is already paused.' };
      const out = parse24_(cur['Time Out']);
      if (out && hmMin_(at) < hmMin_(out)) return { ok: false, message: 'That’s before the truck left.' };
      list.push({ from: at, to: '' });
    } else {
      if (!open) return { ok: false, message: 'The day isn’t paused.' };
      if (hmMin_(at) < hmMin_(list[list.length - 1].from)) return { ok: false, message: 'That’s before the pause started.' };
      list[list.length - 1].to = at;
    }
    const text = pauseText_(list);
    const sh = truckSheet_();
    const col = function (h) { return TRUCK_HEADERS.indexOf(h) + 1; };
    sh.getRange(cur.row, col('Pauses')).setValue(text);
    sh.getRange(cur.row, col('Paused (min)')).setValue(pausedMin_(text) || '');
    markDone_(p.clientId);
    bumpVersion_('activity');
    const who = CURRENT_USER_ || p.by || '';
    try { mgrLog_(p.action === 'pause' ? 'Day paused' : 'Day resumed', p.dateKey, p.vehicle, who, clock12_(at)); } catch (e) { /* fine */ }
    return { ok: true, pauses: list, paused: p.action === 'pause', pausedMin: pausedMin_(text),
      message: p.action === 'pause' ? 'Day paused at ' + clock12_(at) + '. Tap Resume day when you head out again.' : 'Day resumed at ' + clock12_(at) + '.' };
  } finally { lock.releaseLock(); }
}

/* ============================== Background photo uploads ============================== */

function appendCell_(sh, row, col, text) {
  const cell = sh.getRange(row, col);
  const cur = String(cell.getValue() || '');
  cell.setValue(cur ? cur + '\n' + text : text);
}

/**
 * One photo, sent after its report or time sheet. The report already arrived, so the crew isn't kept
 * waiting; this fills in the photo link on that row.
 */
function uploadPhoto(pin, p) {
  checkPin_(pin);
  if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
  if (!p.photo || !p.photo.dataUrl) throw new Error('Photo data is missing on this phone.');
  if (p.kind === 'runback') return rbPhotoUpload_(p);
  const lock = LockService.getScriptLock();
  const isTruck = p.kind === 'truck';
  const job = { dateKey: p.dateKey, contract: p.contract, jobName: p.jobName, vehicle: p.vehicle };
  lock.waitLock(20000);
  let folder;
  try { folder = isTruck ? truckFolder_(p.vehicle) : jobFolder_(job); } finally { lock.releaseLock(); }
  const saved = savePhotos_([p.photo], folder, p.dateKey + ' ' + p.vehicle, p.photoNumber);
  if (!saved.length) throw new Error('Photo could not be read.');
  const tag = p.photo.tag;
  let truckPhotoSaved = false;

  lock.waitLock(20000);
  try {
    if (isTruck) {
      const sh = truckSheet_();
      const cur = readTruckLog_(p.dateKey)[p.dateKey + '|' + p.vehicle];
      if (!cur) throw new Error('Time sheet for this photo was not found.');
      const colName = tag === 'fuel' ? 'Fuel Photo' : tag === 'truckBack' ? 'Truck Bed Photo' : 'Odometer Photos';
      appendCell_(sh, cur.row, TRUCK_HEADERS.indexOf(colName) + 1, photoUrls_(saved, [tag], colName === 'Odometer Photos'));
      if (tag === 'truckBack') sh.getRange(cur.row, TRUCK_HEADERS.indexOf('Truck Photo Skipped') + 1).setValue('');
      truckPhotoSaved = true;
    } else {
      const sh = sheet_(CONFIG.REPORTS_TAB);
      ensureHeaders_(sh, REPORT_HEADERS);
      const rows = readReports_(p.dateKey);
      const r = rows.find(function (x) { return p.reportId && x.clientId === p.reportId; }) ||
        rows.slice().reverse().find(function (x) { return x.key === p.key && !inactive_(x.status); });
      if (!r) throw new Error('Report for this photo was not found.');
      const colName = tag === 'delivery' ? 'Delivery Photos' : tag === 'pickup' ? 'Pickup Photos' : 'Photos';
      appendCell_(sh, r.row, REPORT_HEADERS.indexOf(colName) + 1, photoUrls_(saved, [tag], colName === 'Photos'));
      const fcol = REPORT_HEADERS.indexOf('Job Photo Folder') + 1;
      if (!sh.getRange(r.row, fcol).getValue()) sh.getRange(r.row, fcol).setValue(folder.getUrl());
    }
    markDone_(p.clientId);
    if (truckPhotoSaved) { try { bumpVersion_('activity'); } catch (e) { /* phones refresh a little later */ } }
    else markScoresDirty_(); // job photos count toward the site-photo score
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
