/* ============================== Job report: the full picture ============================== */
/*
 * One delivery or pickup on one page: the job from the schedule, every report sent for it (truck and decor), and a
 * timeline of everything with a time on it: crew clock-ins (Homebase), the truck leaving and coming back, load
 * checks, arriving and leaving the site, delays, runbacks, the walkthrough video, when the report was filled out and
 * sent, edits, damage reports and manager approval. Opened from Review reports and from Who's on each job.
 */
const REP_STAMP_LABEL = {
  siteArrive: 'Arrived on site', siteLeave: 'Left site', delayStart: 'Delay started', delayEnd: 'Delay ended',
  rbFound: 'Runback: problem found', rbLeft: 'Runback left the warehouse', rbArrived: 'Runback arrived on site',
};

/** Any time-ish value -> { day: 'yyyy-MM-dd', min: minutes since midnight, text: 'h:mm a' }, or null. */
function repWhen_(v, dk) {
  if (v === '' || v == null) return null;
  let d = null;
  if (v instanceof Date) d = v;
  else {
    const s = String(v).replace(/^'/, '').replace(/([ap])\.m\.?/i, '$1m').trim();
    if (!s) return null;
    if (/^\d{1,2}:\d{2}(:\d{2})?(\s*[ap]m)?$/i.test(s)) { // a time of day on the job date
      const t = parse24_(s);
      if (!t) return null;
      const hm = t.split(':').map(Number);
      return { day: dk, min: hm[0] * 60 + hm[1], text: clock12_(t) };
    }
    const m = s.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?\s+(\d{1,2}:\d{2}(?::\d{2})?\s*(?:[ap]m)?)/i);
    if (m) {
      const y = m[3] ? (m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3])) : Number(dk.slice(0, 4));
      const t = parse24_(m[4]);
      if (!t) return null;
      const hm = t.split(':').map(Number);
      const day = y + '-' + pad2_(Number(m[1])) + '-' + pad2_(Number(m[2]));
      return { day: day, min: hm[0] * 60 + hm[1], text: clock12_(t) };
    }
    const p = new Date(s);
    if (!isNaN(p.getTime())) d = p;
  }
  if (!d || isNaN(d.getTime())) return null;
  const t = Utilities.formatDate(d, tz_(), 'HH:mm');
  const hm = t.split(':').map(Number);
  return { day: dateKey_(d), min: hm[0] * 60 + hm[1], text: clock12_(t) };
}

/** The whole job behind a report key (dk|contract|truck) or an event key (dk|contract|DEL or PU). */
function getReportDetail(tok, key) {
  if (!can_(tok, 'review') && !can_(tok, 'participation') && !can_(tok, 'runbacks') && !can_(tok, 'rblist')) requireCan_(tok, 'review');
  key = String(key || '');
  const parts = key.split('|');
  const dk = parts[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { missing: true };
  const digits = function (c) { return String(c || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, ''); };
  const cno = digits(parts[1]);
  if (!cno) return { missing: true };
  const all = readReportsFull_(dk).filter(function (o) { return o.dateKey === dk && digits(String(o['Visit Key']).split('|')[1] || o['Contract #']) === cno; });
  const kindOf = function (o) { return /\.PU$/.test(String(String(o['Visit Key']).split('|')[1] || '')) ? 'PU' : eventKind_(o['Del/PU']); };
  let kind = parts[2] === 'PU' || parts[2] === 'DEL' ? parts[2] : '';
  if (!kind) { const me = all.filter(function (o) { return String(o['Visit Key']) === key; })[0]; kind = me ? kindOf(me) : (/\.PU$/.test(parts[1]) ? 'PU' : 'DEL'); }
  const reps = all.filter(function (o) { return kindOf(o) === kind; });
  const evk = evKey_(dk, cno, kind);
  const tl = [];
  const add = function (when, label, who, note, type) { if (when) tl.push({ day: when.day, min: when.min, time: when.text, label: label, who: who || '', note: note || '', type: type || '' }); };

  // The job on the schedule.
  const roster = readRoster_();
  const ev = serviceEvents_(dk, dk)[evk];
  const lines = ev ? ev.lines : [];
  const J = lines.length ? lines[0].j : null;
  const info = ev ? partDetails_(ev, deptsForEvent_(kind, lines, roster), [], roster) : null;
  const vehicles = [];
  lines.forEach(function (x) { if (vehicles.indexOf(x.v.vehicle) === -1) vehicles.push(x.v.vehicle); });
  reps.forEach(function (o) { const v = String(o['Vehicle'] || ''); if (v && vehicles.indexOf(v) === -1) vehicles.push(v); });
  const visitKeys = {};
  lines.forEach(function (x) { visitKeys[x.j.key] = x.v.vehicle; try { visitKeys[repKey_(x.j)] = x.v.vehicle; } catch (e) { /* fine */ } });
  reps.forEach(function (o) { visitKeys[String(o['Visit Key'])] = String(o['Vehicle'] || ''); });

  // Crew clock-ins from Homebase (the Attendance tab), for everyone on these trucks.
  const crew = [];
  const crewNames = {};
  lines.forEach(function (x) {
    try { parseCrew_(x.v.crewText, roster).members.forEach(function (m) { if (!crewNames[m.name]) { crewNames[m.name] = x.v.vehicle; } }); } catch (e) { /* no crew line */ }
  });
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
    const got = {};
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function (r) {
        const d = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
        if (d !== dk || !crewNames[String(r[2])]) return;
        got[String(r[2])] = { expected: r[4], clockIn: r[5], status: r[8] === true ? 'Excused' : String(r[7] || '') };
      });
    }
    Object.keys(crewNames).forEach(function (n) {
      const g = got[n] || {};
      const w = repWhen_(g.clockIn, dk);
      const exp = repWhen_(g.expected, dk);
      crew.push({ name: n, vehicle: crewNames[n], clockIn: w ? w.text : '', expected: exp ? exp.text : '', status: g.status || (w ? '' : 'No clock-in found') });
      add(w, 'Clocked in', n, g.status && g.status !== 'On time' ? g.status : '', 'clock');
    });
  } catch (e) { /* no attendance tab */ }

  // Truck time sheets.
  const trucks = [];
  const tlog = readTruckLog_(dk);
  vehicles.forEach(function (v) {
    const t = tlog[dk + '|' + v];
    if (!t) return;
    trucks.push({ vehicle: v, driver: t['Driver'], timeOut: t['Time Out'], timeIn: t['Time In'], outSource: t['Time Out Source'], inSource: t['Time In Source'],
      milesOut: t['Mileage Out'], milesIn: t['Mileage In'], miles: t['Miles Driven'], hours: t['Hours Out'], fueled: t['Fueled Up'], noFuel: t['No Fuel Reason'],
      uniform: t['Uniform Check'], notes: t['Notes'], startedBy: t['Started By'] });
    add(repWhen_(t['Started At'], dk), 'Truck time sheet started', t['Started By'] || t['Driver'], v, 'truck');
    add(repWhen_(t['Time Out'], dk), 'Left the warehouse', v, t['Time Out Source'], 'truck');
    add(repWhen_(t['Time In'], dk), 'Back at the warehouse', v, t['Time In Source'], 'truck');
    add(repWhen_(t['Ended At'], dk), 'Truck time sheet finished', t['Driver'], v, 'truck');
  });

  // Load checks.
  const lcs = readLoadChecks_(dk);
  const loadChecks = [];
  Object.keys(visitKeys).forEach(function (k) {
    const c = lcs[k];
    if (!c) return;
    ['loaded', 'verified'].forEach(function (s) {
      if (!c[s]) return;
      const w = repWhen_(c[s].at, dk);
      loadChecks.push({ step: LC_STEP_NAME[s], vehicle: visitKeys[k], by: c[s].by, role: c[s].role, how: c[s].how, at: w ? (w.day !== dk ? niceDate_(w.day) + ' ' : '') + w.text : '' });
      add(w, 'Load check: ' + LC_STEP_NAME[s].toLowerCase(), c[s].by, visitKeys[k], 'check');
    });
  });

  // The reports, with every earlier version.
  const versions = {};
  readReports_(dk).forEach(function (r) { if (visitKeys[r.key] != null || reps.some(function (o) { return String(o['Visit Key']) === r.key; })) (versions[r.key] = versions[r.key] || []).push({ status: r.status, by: r.by, at: r.at }); });
  // Linxup truck GPS: when each truck really got to and left this job.
  let GPS = null;
  try { GPS = lxOn_() ? lxVisits_(dk, lines.map(function (x) { return { key: x.j.key, vehicle: x.v.vehicle, address: x.j.address }; })) : null; } catch (e) { GPS = { error: String(e && e.message || e) }; }
  const gw = function (hm) { const m = hmMin_(hm); return m == null ? null : { day: dk, min: m, text: clock12_(hm) }; };
  const reports = reps.map(function (o) {
    const x = reviewItem_(o);
    const k = x.key;
    const tm = function (h) { const w = repWhen_(o[h], dk); return w ? w.text : ''; };
    x.times = {
      delayStart: tm('Delay Start'), delayEnd: tm('Delay End'), delaySrc: String(o['Delay Time Source'] || ''), crewWaiting: String(o['Crew Waiting'] || ''), clientContact: String(o['Client Contact'] || ''),
      rbFound: tm('Runback Found'), rbLeft: tm('Runback Left Warehouse'), rbArrived: tm('Runback Arrived'), rbWait: o['Crew Wait for Runback (min)'], rbSrc: String(o['Runback Time Source'] || ''), rbRunBy: String(o['Runback Run By'] || ''),
      siteSrc: String(o['Site Time Source'] || ''), filledAt: (function () { const w = repWhen_(o['Filled Out At (Phone)'], dk); return w ? (w.day !== dk ? niceDate_(w.day) + ' ' : '') + w.text : ''; })(),
    };
    x.history = (versions[k] || []).filter(function (v) { return inactive_(v.status); });
    const who = x.by || x.vehicle;
    const aw = repWhen_(o['Arrived On Site'], dk), lw = repWhen_(o['Left Site'], dk);
    const g = GPS && !GPS.error ? GPS[k] : null;
    if (g && !g.none) {
      const tapA = aw && aw.day === dk ? minHm_(aw.min) : '', tapL = lw && lw.day === dk ? minHm_(lw.min) : '';
      x.gps = { arrive: clock12_(g.arrive), leave: g.leave ? clock12_(g.leave) : '', arriveNote: lxTapNote_(tapA, g.arrive, 'Arrived'), leaveNote: g.leave ? lxTapNote_(tapL, g.leave, 'Leaving site') : '' };
      add(gw(g.arrive), 'Truck at the job (Linxup GPS)', x.vehicle, x.gps.arriveNote, x.gps.arriveNote ? 'bad' : 'truck');
      if (g.leave) add(gw(g.leave), 'Truck left the job (Linxup GPS)', x.vehicle, x.gps.leaveNote, x.gps.leaveNote ? 'bad' : 'truck');
    } else if (g && g.none) x.gps = { none: true };
    add(aw, 'Arrived on site', x.vehicle, x.times.siteSrc, 'site');
    add(lw, 'Left site', x.vehicle, x.site && x.site.min !== '' && x.site.min != null ? fmtMinutes_(x.site.min) + ' on site' : '', 'site');
    add(repWhen_(o['Delay Start'], dk), 'Delay started', x.vehicle, [String(o['Delay Reason'] || ''), String(o['Delay Caused By'] || '')].filter(Boolean).join(' · '), 'bad');
    add(repWhen_(o['Delay End'], dk), 'Delay ended', x.vehicle, o['Delay Minutes'] !== '' && o['Delay Minutes'] != null ? fmtMinutes_(o['Delay Minutes']) : '', 'bad');
    add(repWhen_(o['Runback Found'], dk), 'Runback: problem found', x.vehicle, String(o['Runback Items'] || o['Runback Reason'] || ''), 'bad');
    add(repWhen_(o['Runback Left Warehouse'], dk), 'Runback left the warehouse', String(o['Runback Run By'] || ''), '', 'bad');
    add(repWhen_(o['Runback Arrived'], dk), 'Runback arrived on site', String(o['Runback Run By'] || ''), '', 'bad');
    add(repWhen_(o['Filled Out At (Phone)'], dk), 'Report filled out on the phone', who, x.vehicle, 'report');
    add(repWhen_(o['Submitted At'], dk), 'Report sent', who, x.vehicle + (x.status !== 'Completed' ? ' · marked not done' : ''), 'report');
    x.history.forEach(function (v) { add(repWhen_(v.at.replace(/^\w{3}\s+/, ''), dk), 'Earlier report (' + String(v.status).toLowerCase() + ')', v.by, x.vehicle, 'report'); });
    const ap = String(x.approved || '').match(/(\d{1,2}\/\d{1,2})\s+(\d{1,2}:\d{2}\s*[AP]M)/i);
    if (ap) add(repWhen_(ap[1] + ' ' + ap[2], dk), 'Approved by a manager', '', x.vehicle, 'ok');
    return x;
  });
  // No report yet: show the live taps from the job card.
  if (!reports.length) {
    try {
      const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.STAMPS_TAB);
      if (sh && sh.getLastRow() > 1) {
        const last = sh.getLastRow(), first = Math.max(2, last - 3000);
        sh.getRange(first, 1, last - first + 1, 4).getValues().forEach(function (r) {
          const k = String(r[1]);
          if (visitKeys[k] == null || !REP_STAMP_LABEL[r[2]]) return;
          add(repWhen_(r[3], dk) || repWhen_(r[0], dk), REP_STAMP_LABEL[r[2]], visitKeys[k], 'Tapped on the job card', /^rb|^delay/.test(r[2]) ? 'bad' : 'site');
        });
      }
    } catch (e) { /* no stamps */ }
  }

  // Walkthrough videos.
  const videos = [];
  try {
    sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) {
      const k = String(o['Visit Key']);
      if (visitKeys[k] == null && !(String(o['Visit Key']).indexOf(dk + '|') === 0 && digits(o['Contract #']) === cno)) return;
      const w = repWhen_(o['Uploaded At'], dk);
      videos.push({ by: String(o['Recorded By'] || ''), seconds: Number(o['Seconds']) || 0, kind: String(o['Kind'] || ''), vehicle: String(o['Vehicle'] || ''), link: String(o['Link'] || ''), at: w ? (w.day !== dk ? niceDate_(w.day) + ' ' : '') + w.text : '' });
      add(w, 'Walkthrough video uploaded', String(o['Recorded By'] || ''), [String(o['Kind'] || ''), Number(o['Seconds']) ? Math.round(Number(o['Seconds'])) + ' sec' : ''].filter(Boolean).join(' · '), 'video');
    });
  } catch (e) { /* no videos */ }

  // Runbacks from the Report a runback button and damage reports on this contract that day.
  const rbButton = [];
  try {
    rbRows_().forEach(function (o) {
      if (o.dateKey !== dk || digits(o['Contract #']) !== cno) return;
      const office = o['Source'] === 'Office';
      rbButton.push({ id: o['ID'], reason: rbType_(o['Reason']), dept: o['Department'], items: o['Items'], runBy: o['Run By'], by: o['Reported By'], status: o['Status'], trip: o['Trip (min)'],
        cause: o['Caused By'] || rbCauseOf_('', o['Department']), itemType: o['Item Type'] || rbItemTypes_('', o['Items']).join(', '), source: office ? 'Office' : 'Field', locations: o['Locations'] || '',
        notReported: office && !rbFieldReported_(dk, cno, o['ID']) });
      add(repWhen_(o['Problem Found'], dk) || repWhen_(o['Started At'], dk), office ? 'Runback logged by the office' : 'Runback reported', o['Reported By'], [o['Reason'], o['Department']].filter(Boolean).join(' · '), 'bad');
      add(repWhen_(o['Left Warehouse'], dk), 'Runback left the warehouse', o['Run By'], '', 'bad');
      add(repWhen_(o['Arrived On Site'], dk), 'Runback arrived on site', o['Run By'], '', 'bad');
    });
  } catch (e) { /* none */ }
  const damage = [];
  try {
    dmgRows_().forEach(function (o) {
      const d = parseDateKey_(o['Date']) || String(o['Visit Key']).split('|')[0];
      if (d !== dk || digits(o['Contract #']) !== cno) return;
      damage.push({ id: o['ID'], type: o['Type'], items: o['Items'], qty: o['Qty'], cause: o['Cause'], by: o['Reported By'], status: o['Status'], decidedBy: o['Decided By'], note: o['Decision Note'], lead: o['Sales Lead'] });
      add(repWhen_(o['Reported At'], dk), 'Damage reported', o['Reported By'], [o['Qty'] ? '(' + o['Qty'] + ')' : '', o['Items']].filter(Boolean).join(' '), 'bad');
      add(repWhen_(o['Decided At'], dk), 'Damage decided: ' + String(o['Status'] || '').toLowerCase(), o['Decided By'], o['Decision Note'], 'ok');
    });
  } catch (e) { /* none */ }

  // Participation (who's on the job) and its hand changes.
  let part = null;
  if (ev) {
    const c = partChanges_()[evk] || {};
    const over = {};
    Object.keys(c).forEach(function (d) { over[d] = c[d].inc; add(repWhen_(c[d].at, dk), (c[d].inc ? 'Added ' : 'Removed ') + d + ' on this job', c[d].by, c[d].note, 'part'); });
    part = { key: evk, depts: partFinal_(deptsForEvent_(kind, lines, roster), over) };
  }

  // On-site taps per truck (so a manager can clear a wrong Arrived from this page).
  const siteNow = [];
  try {
    const st = siteTimesForDate_(dk);
    Object.keys(visitKeys).forEach(function (k) { if (st[k] && (st[k].arrive || st[k].leave)) siteNow.push({ key: k, vehicle: visitKeys[k], arrive: st[k].arrive ? clock12_(st[k].arrive) : '', leave: st[k].leave ? clock12_(st[k].leave) : '' }); });
  } catch (e) { /* none */ }
  tl.sort(function (a, b) { return a.day === b.day ? a.min - b.min : (a.day < b.day ? -1 : 1); });
  tl.forEach(function (x) { x.dayLabel = x.day === dk ? '' : niceDate_(x.day); });
  return {
    key: key, eventKey: evk, dateKey: dk, label: niceDate_(dk), contract: cno, kind: kind,
    job: (J && J.jobName) || (reps[0] && String(reps[0]['Job Name'])) || 'Job', onSchedule: !!ev, info: info, vehicles: vehicles,
    gpsOn: !!GPS, gpsError: GPS && GPS.error ? GPS.error : '',
    reports: reports, site: siteNow, crew: crew, trucks: trucks, loadChecks: loadChecks, videos: videos, runbacks: rbButton, damage: damage, part: part, timeline: tl,
    canEdit: can_(tok, 'fixall') || can_(tok, 'review'), canApprove: can_(tok, 'review'),
  };
}
function fmtMinutes_(m) {
  m = Math.round(Number(m) || 0);
  if (m < 60) return m + ' min';
  return Math.floor(m / 60) + ' hr' + (m % 60 ? ' ' + (m % 60) + ' min' : '');
}

/**
 * Managers (Fix any report, or Review): add photos and/or a note to a report that was already sent, without
 * replacing anything in it. Photos are saved in the job's folder and added to the matching photo column; the note
 * is added under the crew's notes with who added it and when. Logged in the manager log.
 */
const ADD_PHOTO_TAGS = ['delivery', 'pickup', 'damage', 'delay', 'other'];
function addToReport(tok, key, p) {
  if (!can_(tok, 'fixall') && !can_(tok, 'review')) requireCan_(tok, 'fixall');
  p = p || {};
  key = String(key || '');
  const dk = key.split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false, message: 'That report wasn’t found.' };
  const photos = (p.photos || []).slice(0, 12).filter(function (x) { return x && ADD_PHOTO_TAGS.indexOf(x.tag) !== -1 && /^data:image\//.test(String(x.dataUrl || '')); });
  const note = String(p.note || '').trim().slice(0, 1000);
  if (!photos.length && !note) return { ok: false, message: 'Add a photo or a note first.' };
  let who = 'a manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  return addToReportCore_(key, dk, photos, note, who);
}
function addToReportCore_(key, dk, photos, note, who) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cur = readReports_(dk).filter(function (r) { return r.key === key && !inactive_(r.status); }).pop();
    if (!cur) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
    const sh = sheet_(CONFIG.REPORTS_TAB);
    ensureHeaders_(sh, REPORT_HEADERS);
    const H = headerIndex_();
    const vals = sh.getRange(cur.row, 1, 1, REPORT_HEADERS.length).getValues()[0];
    const get = function (h) { return String(vals[H[h]] == null ? '' : vals[H[h]]); };
    const set = function (h, v) { sh.getRange(cur.row, H[h] + 1).setValue(v); };
    const add = function (h, text) { if (!text) return; const old = get(h).trim(); set(h, old ? old + '\n' + text : text); };
    let saved = [];
    if (photos.length) {
      const folder = jobFolder_({ contract: String(cur.contract).replace(/^'/, ''), jobName: cur.jobName || 'Job' });
      saved = savePhotos_(photos.map(function (x) { return { tag: x.tag, dataUrl: x.dataUrl, takenAt: x.takenAt }; }), folder, dk + ' ' + cur.vehicle + ' added');
      add('Photos', photoUrls_(saved, ['delay', 'damage', 'other'], true));
      add('Delivery Photos', photoUrls_(saved, ['delivery'], false));
      add('Pickup Photos', photoUrls_(saved, ['pickup'], false));
      if (!get('Job Photo Folder')) set('Job Photo Folder', folder.getUrl());
    }
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    const lines = [];
    if (note) lines.push(note);
    lines.push('[' + (saved.length ? saved.length + ' photo' + (saved.length === 1 ? '' : 's') + (note ? ' and a note' : '') : 'Note') + ' added by ' + who + ' ' + stamp + ']');
    add('Notes', lines.join('\n'));
    mgrLog_('Added to job report', dk, cur.vehicle, cur.jobName + ' #' + String(cur.contract).replace(/^'/, ''),
      (saved.length ? saved.length + ' photo(s)' : '') + (saved.length && note ? ' and ' : '') + (note ? 'a note: ' + note.slice(0, 200) : '') + ' (by ' + who + ')');
    afterMgrChange_();
    return { ok: true, added: saved.length, message: (saved.length ? saved.length + ' photo' + (saved.length === 1 ? '' : 's') : '') + (saved.length && note ? ' and the note' : note ? 'Note' : '') + ' added to the report.' };
  } finally { lock.releaseLock(); }
}


/* ---------- Manage one job from the job itself (managers) ---------- */
/**
 * What the Manage job screen needs beyond the report detail: the Fix-screen data for this job's trucks (report
 * buttons, on-site times, switch truck, time sheets, score adjustments), and the client delay billing status.
 */
function getJobManage(tok, key) {
  if (!can_(tok, 'fixall') && !can_(tok, 'fixown') && !can_(tok, 'review')) throw new Error('MANAGER');
  key = String(key || '');
  const dk = key.split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false };
  const cno = String(key.split('|')[1] || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, '');
  const out = { ok: true, dateKey: dk, contract: cno, can: { fix: can_(tok, 'fixall') || can_(tok, 'fixown'), money: can_(tok, 'refunds'), runbacks: can_(tok, 'runbacks'), crew: can_(tok, 'crewmgr'), siteUndo: can_(tok, 'siteundo') } };
  if (out.can.fix) {
    try {
      const d = getManagerDay(tok, dk);
      d.vehicles = d.vehicles.filter(function (v) { return v.jobs.some(function (j) { return String(j.contract || '').replace(/\D/g, '') === cno; }); })
        .map(function (v) { v.jobs = v.jobs.filter(function (j) { return String(j.contract || '').replace(/\D/g, '') === cno; }); return v; });
      out.day = d;
    } catch (e) { out.dayErr = String(e && e.message || e); }
  }
  if (out.can.money) {
    try {
      const rows = dbRows_();
      out.billing = {};
      mnDelays_(dk, dk).forEach(function (x) {
        if (String(x.contract || '').replace(/\D/g, '') !== cno) return;
        const cur = rows[x.key];
        out.billing[x.key] = { status: cur ? cur.status : 'Not billed', charge: cur && cur.charge ? cur.charge : null, collected: cur ? cur.collected : 0, mins: x.mins, people: x.people };
      });
      out.statuses = DB_STATUSES;
    } catch (e) { out.billingErr = String(e && e.message || e); }
  }
  return out;
}
/**
 * Managers (Fix any report, or Review): take one photo off a sent report. The file goes to Drive's trash (it can be
 * restored from there for 30 days), the report's photo columns drop it, and the change is noted on the report and in
 * the Manager Log.
 */
function removeReportPhoto(tok, key, id) {
  if (!can_(tok, 'fixall') && !can_(tok, 'review')) requireCan_(tok, 'fixall');
  key = String(key || ''); id = String(id || '');
  const dk = key.split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk) || !/^[\w-]{20,}$/.test(id)) return { ok: false, message: 'That photo wasn’t found.' };
  let who = 'a manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  return removeReportPhotoCore_(key, dk, id, who);
}
function removeReportPhotoCore_(key, dk, id, who) {
  if (!/^[\w-]{20,}$/.test(String(id || ''))) return { ok: false, message: 'That photo wasn’t found.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let cur;
  try {
    cur = readReports_(dk).filter(function (r) { return r.key === key && !inactive_(r.status); }).pop();
    if (!cur) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
    const sh = sheet_(CONFIG.REPORTS_TAB);
    const H = headerIndex_();
    let found = false;
    ['Photos', 'Delivery Photos', 'Pickup Photos'].forEach(function (h) {
      if (H[h] == null) return;
      const cell = sh.getRange(cur.row, H[h] + 1);
      const old = String(cell.getValue() || '');
      const lines = old.split('\n');
      const keep = lines.filter(function (line) { return line.indexOf(id) === -1; });
      if (keep.length !== lines.length) { found = true; cell.setValue(keep.join('\n').trim()); }
    });
    if (!found) return { ok: false, message: 'That photo isn’t on this report any more. Refresh.' };
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    if (H['Notes'] != null) {
      const nc = sh.getRange(cur.row, H['Notes'] + 1);
      const old = String(nc.getValue() || '').trim();
      nc.setValue((old ? old + '\n' : '') + '[Photo removed by ' + who + ' ' + stamp + ']');
    }
  } finally { lock.releaseLock(); }
  let trashed = false;
  try { DriveApp.getFileById(id).setTrashed(true); trashed = true; } catch (e) { /* no access: it's off the report anyway */ }
  try { mgrLog_('Removed a job report photo', dk, cur.vehicle, cur.jobName + ' #' + String(cur.contract).replace(/^'/, ''), 'Drive file ' + id + (trashed ? ' moved to Drive trash' : ' left in Drive') + ' (by ' + who + ')'); } catch (e) { /* fine */ }
  try { afterMgrChange_(); } catch (e) { /* scores catch up */ }
  return { ok: true, message: trashed ? 'Photo removed. It’s in Drive’s trash for 30 days if you need it back.' : 'Photo removed from the report.' };
}
