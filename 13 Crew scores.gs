/* ============================== Crew scores ============================== */
/*
 * The 2027 incentive score: 10 categories adding up to 100 points (weights in Settings > "Score weights").
 * Each category is the share of that person's chances they got right this month, so the score is fair no matter
 * how many days someone worked. Everyone on a truck that day shares that truck's results; attendance, punctuality
 * and uniform are per person. A category with nothing to count yet is left out and the rest scale up to 100.
 * Resets every month. Monthly bonus tiers (Settings > "Bonus tiers") are shown to managers and owners only.
 *
 *   Runbacks            each job without a runback caused by the crew's own department (Settings: Delivery)
 *   Attendance          each expected day clocked in (on a truck, or a start time set for them that day; an excused
 *                       day counts; other days, like most weekends, are optional)
 *   Equipment care      each truck-day without crew-caused damage (Transport, Setup / Teardown, or "Our fault"),
 *                       and not marked down by a manager
 *   Truck checklist     time sheet start and end, fuel photo, truck bed photo, and every job Loaded and Verified before the truck leaves (from 11/23)
 *   Winning the day     each truck-day where every job got done, every set time was hit (37 Set times.gs) and no
 *                       delay was caused by the crew
 *   Fulfillment         each job completed with its delivery / pickup photos
 *   Paperwork           each job with a report sent
 *   Punctuality         each Mon–Sun week with no late clock-in (one 1–5 minute warning allowed)
 *   Uniform             each day the Start-day uniform check said yes (the people named, and whoever started the
 *                       day, lose it on a no)
 *   End-of-day checkout each truck-day checked out in the app (from 11/20) and not sent back
 */
const SCORE_DEFAULTS = [
  { key: 'runbacks', name: 'Runbacks', points: 20, label: 'Runbacks', hint: 'Load right so nothing has to be run out' },
  { key: 'attendance', name: 'Attendance', points: 15, label: 'Attendance', hint: 'Show up for every scheduled day' },
  { key: 'equipment', name: 'Equipment care', points: 10, label: 'Equipment care', hint: 'Wrap, strap and handle gear so nothing gets damaged' },
  { key: 'truck', name: 'Truck checklist', points: 10, label: 'Truck checklist', hint: 'Time sheet, fuel photo, truck bed photo, loaded and verified before leaving' },
  { key: 'winDay', name: 'Winning the day', points: 10, label: 'Winning the day', hint: 'Finish every job, hit every set time, no delays on us' },
  { key: 'fulfillment', name: 'Fulfillment', points: 10, label: 'Fulfillment', hint: 'Complete each job with delivery and pickup photos' },
  { key: 'paperwork', name: 'Paperwork', points: 10, label: 'Paperwork', hint: 'Send a report for every job' },
  { key: 'onTime', name: 'Punctuality', points: 5, label: 'Punctuality', hint: 'Clock in on time every day, Mon–Sun (one 5-min warning)' },
  { key: 'uniform', name: 'Uniform', points: 5, label: 'Uniform and appearance', hint: 'In uniform at Start day, every day' },
  { key: 'checkout', name: 'Checkout', points: 5, label: 'End-of-day checkout', hint: 'Check the truck out in the app after unloading' },
];
/** Weights from Settings ("Runbacks=20, Attendance=15, …"); anything not listed keeps its default. */
function scoreMetrics_() {
  const w = {};
  (CONFIG.SCORE_WEIGHTS || []).forEach(function (x) {
    const m = String(x).split('=');
    if (m.length === 2 && !isNaN(Number(m[1]))) w[m[0].trim().toLowerCase()] = Number(m[1]);
  });
  return SCORE_DEFAULTS.map(function (d) {
    const k = [d.name, d.label, d.key].map(function (x) { return x.toLowerCase(); }).find(function (x) { return w[x] != null; });
    return Object.assign({}, d, { points: k ? w[k] : d.points });
  });
}
let SCORE_METRICS = SCORE_DEFAULTS;
/** Monthly bonus tiers, best first: [{ min: 96, amount: 150 }, …] from Settings "96=150, 93=100, 90=50". */
function bonusTiers_() {
  const t = (CONFIG.BONUS_TIERS || []).map(function (x) { const m = String(x).split('='); return { min: Number(m[0]), amount: Number(String(m[1] || '').replace(/[$,\s]/g, '')) }; })
    .filter(function (x) { return !isNaN(x.min) && !isNaN(x.amount); });
  return (t.length ? t : [{ min: 96, amount: 150 }, { min: 93, amount: 100 }, { min: 90, amount: 50 }]).sort(function (a, b) { return b.min - a.min; });
}
function bonusFor_(score) {
  if (score == null) return null;
  const t = bonusTiers_().find(function (x) { return score >= x.min; });
  return t ? t.amount : 0;
}

function blankTally_() {
  const t = {};
  SCORE_DEFAULTS.forEach(function (m) { t[m.key] = { e: 0, p: 0 }; });
  return t;
}

function scoreOf_(t) {
  let w = 0, s = 0;
  SCORE_METRICS.forEach(function (m) {
    if (t[m.key].p) { w += m.points; s += m.points * t[m.key].e / t[m.key].p; }
  });
  return w ? Math.round((s / w) * 1000) / 10 : null;
}
const CREW_DAMAGE_CAUSES = ['Transport', 'Setup / Teardown'];
const OK_NOT_DONE = ['Client changed plans', 'Weather', 'Moved to another truck'];

/** Runbacks, damage, checkouts and load checks for the month, read once. */
function scoreExtras_(startKey) {
  const x = { rb: {}, dmgOurs: {}, co: {}, lc: {}, specEx: {} };
  try { x.specEx = specExcuses_(); } catch (e) { x.specEx = {}; }
  const crewDepts = (CONFIG.RUNBACK_CREW_DEPTS || ['Delivery']).map(function (d) { return String(d).toLowerCase(); });
  const isCrew = function (d) { return deptNames_(d).some(function (n) { return crewDepts.indexOf(n.toLowerCase()) !== -1; }); };
  try { readRunbackReports_().forEach(function (r) { if (r.dateKey >= startKey && isCrew(r.dept)) x.rb[r.dateKey + '|' + String(r.contract).replace(/\D/g, '')] = r.dept; }); } catch (e) { /* none */ }
  x.isCrewDept = isCrew;
  try {
    dmgRows_().forEach(function (o) {
      if (o['Status'] === DMG_DECISIONS.ours) x.dmgOurs[String(o['Visit Key'])] = true;
    });
  } catch (e) { /* none */ }
  try { coRows_().forEach(function (o) { if (o.dk >= startKey) x.co[o.dk + '|' + o['Truck']] = o['Status']; }); } catch (e) { /* none */ }
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(LC_TAB);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, LC_HEADERS.length).getDisplayValues().forEach(function (r) {
        const key = String(r[2]), dk = key.split('|')[0];
        if (dk < startKey || String(r[10]) === 'Removed') return;
        const o = x.lc[key] || (x.lc[key] = {});
        o[String(r[6]).toLowerCase()] = String(r[0] || '') || true; // when it was checked, to compare with when the truck left
      });
    }
  } catch (e) { /* none */ }
  return x;
}

/** Tallies every person's metrics between two dates. Today's unfinished items don't count against anyone. */
function computeScores_(startKey, endKey) {
  SCORE_METRICS = scoreMetrics_();
  const todayKey = dateKey_(new Date());
  const sched = readSchedule_(startKey, endKey < todayKey ? endKey : todayKey);
  const roster = readRoster_();
  const teamOf = {};
  roster.forEach(function (r) { teamOf[r.name] = r.team; });
  const reports = readReports_(startKey).filter(function (r) { return r.status && !inactive_(r.status); });
  const log = readTruckLog_(startKey);
  const adjs = readAdjustments_(startKey, endKey);
  const extras = scoreExtras_(startKey);
  const people = {};
  const today = [];
  const present = {}; // 'dk|name': seen working that day (their truck started its day, or they sent a report)
  reports.forEach(function (r) { if (r.by && r.date) present[r.date + '|' + rosterName_(r.by, roster)] = true; });
  const personOf = function (name) { return people[name] || (people[name] = { name: name, team: teamOf[name] || '', days: {}, t: blankTally_(), miss: [], notes: [] }); };

  Object.keys(sched).filter(function (k) { return k >= startKey && k <= endKey && k <= todayKey; }).sort().forEach(function (dk) {
    const isToday = dk === todayKey;
    const day = sched[dk];
    const dayReports = reports.filter(function (r) { return r.date === dk; });
    const byKey = {};
    dayReports.forEach(function (r) { byKey[r.key] = r; });
    const used = {};

    day.vehicles.forEach(function (v) {
      const tt = truckTally_(v, dk, isToday, dayReports, byKey, used, log, extras);
      if (!tt) return;
      const t = tt.t, liveDone = tt.liveDone, liveTotal = tt.liveTotal;
      const adj = adjFor_(adjs, dk, v.vehicle);
      const crewAdj = adj.filter(function (a) { return !a.person; });
      const members = parseCrew_(v.crewText, roster).members;
      const crewVoid = crewAdj.filter(function (a) { return a.action === 'Void day'; })[0];
      if (crewVoid) {
        members.forEach(function (m) { personOf(m.name).notes.push({ d: dk, v: v.vehicle, row: crewVoid.row, type: 'void', w: 'Day not counted (whole crew)' + (crewVoid.reason ? ': ' + crewVoid.reason : '') }); });
        if (isToday) today.push({ vehicle: v.vehicle, crewText: v.crewText, team: teamFor_(v.vehicle, v.crewText, roster), done: liveDone, total: liveTotal });
        return; // the whole truck-day doesn't count
      }
      applyCredit_(t, crewAdj);
      applyTake_(t, crewAdj);
      const o = log[dk + '|' + v.vehicle];
      const uni = o ? String(o['Uniform Check'] || '') : '';
      if ((o && (o['Time Out'] || o['Started By'])) || dayReports.some(function (r) { return r.vehicle === v.vehicle; })) members.forEach(function (m) { present[dk + '|' + m.name] = true; });

      members.forEach(function (m) {
        const mine = adj.filter(function (a) { return a.person && a.person.toLowerCase() === m.name.toLowerCase(); });
        const p = personOf(m.name);
        const myVoid = mine.filter(function (a) { return a.action === 'Void day'; })[0];
        if (myVoid) { p.notes.push({ d: dk, v: v.vehicle, row: myVoid.row, type: 'void', w: 'Day not counted for you' + (myVoid.reason ? ': ' + myVoid.reason : '') }); return; }
        const tm = JSON.parse(JSON.stringify(t));
        // Uniform: per person, from the Start-day check.
        const um = [];
        if (uni) {
          const first = m.name.toLowerCase().split(/\s+/)[0];
          const note = uni.replace(/^No:?\s*/i, '').toLowerCase();
          const startedBy = String(o['Started By'] || '').toLowerCase();
          const named = /^no/i.test(uni) && (new RegExp('\\b' + first.replace(/[^a-z0-9]/g, '') + '\\b').test(note) || (startedBy && startedBy === m.name.toLowerCase()));
          tm.uniform.p++;
          if (!named) tm.uniform.e++;
          else um.push({ k: 'uniform', w: 'Uniform check: ' + uni.replace(/^No:?\s*/i, 'not in uniform: ') + (startedBy === m.name.toLowerCase() ? ' (you started the day)' : '') });
        }
        applyCredit_(tm, mine);
        applyTake_(tm, mine);
        p.days[dk] = true;
        SCORE_DEFAULTS.forEach(function (x) { p.t[x.key].e += tm[x.key].e; p.t[x.key].p += tm[x.key].p; });
        tt.miss.concat(um).forEach(function (x) { if (tm[x.k].e < tm[x.k].p) p.miss.push({ d: dk, v: v.vehicle, k: x.k, w: x.w }); });
        crewAdj.concat(mine).filter(function (a) { return a.action !== 'Void day'; }).forEach(function (a) {
          p.notes.push({ d: dk, v: v.vehicle, row: a.row, type: a.action === 'Take points' ? 'take' : 'credit', w: (a.action === 'Take points' ? 'Marked down by a manager: ' : 'Credit given: ') + a.items.join(', ') + (a.reason ? ' (' + a.reason + ')' : '') });
        });
      });
      if (isToday) today.push({ vehicle: v.vehicle, crewText: v.crewText, team: teamFor_(v.vehicle, v.crewText, roster), done: liveDone, total: liveTotal });
    });
  });

  addOnTime_(people, startKey, endKey < todayKey ? endKey : todayKey, todayKey, adjs);
  addAttendance_(people, startKey, endKey < todayKey ? endKey : todayKey, todayKey, adjs, present);

  const offN = turnedOffNames_(); // turned-off accounts aren't scored or ranked any more
  const list = Object.keys(people).map(function (n) {
    const p = people[n];
    const rates = {};
    SCORE_METRICS.forEach(function (m) { rates[m.key] = p.t[m.key].p ? p.t[m.key].e / p.t[m.key].p : null; });
    return { name: p.name, team: p.team, days: Object.keys(p.days).length, score: scoreOf_(p.t), rates: rates, t: p.t, week: p.week || null,
      miss: p.miss || [], notes: p.notes || [] };
  }).filter(function (p) { return p.score != null && !offN[String(p.name).toLowerCase()]; });
  list.sort(function (a, b) { return b.score - a.score || b.days - a.days || a.name.localeCompare(b.name); });
  let rank = 0;
  list.forEach(function (p) { p.ranked = p.days >= CONFIG.MIN_DAYS_TO_RANK; if (p.ranked) p.rank = ++rank; });
  return { people: list, today: today };
}

/**
 * Attendance: each day someone was expected (on a truck, or a start time set for them that day) is one chance;
 * a missed clock-in loses it unless excused. Extra (optional) days and days off don't count either way.
 * A manager's Give credit / Take points / Void day for that person and day (Attendance, or All) applies here.
 */
function addAttendance_(people, startKey, lastKey, todayKey, adjs, present) {
  // Attendance = they showed up. Any clock-in that day counts, whatever the time (being late is Punctuality's job),
  // and so does being seen working: their truck started its day, or they sent a report.
  let att = {};
  try { att = readAttendance_(startKey); } catch (e) { att = {}; }
  present = present || {};
  Object.keys(att).forEach(function (k) {
    const parts = k.split('|'), dk = parts[0], name = parts[1];
    if (dk < startKey || dk > lastKey) return;
    let st = att[k];
    if (!attCounts_(st)) return;
    const p = people[name];
    if (!p) return; // only people on a truck this month are scored
    const fix = personAdj_(adjs, dk, name, 'attendance');
    if (fix === 'void') return;
    let here = st !== ATT_STATUS.MISSED || !!present[k];
    if (fix === 'credit') here = true;
    if (fix === 'take') here = false;
    p.t.attendance.p++;
    if (here) p.t.attendance.e++;
    else p.miss.push({ d: dk, v: '', k: 'attendance', w: fix === 'take' ? 'Marked down by a manager' : 'Not there: no clock-in and not seen working that day' });
  });
}
/** A manager's adjustment for one person's day in one category: 'void', 'credit', 'take' or ''. Person-only adjustments
 *  (made from the Scores screen) apply whatever truck they were on; whole-crew voids apply to everyone that day. */
function personAdj_(adjs, dk, name, key) {
  const n = String(name).toLowerCase();
  const mine = adjs.filter(function (a) { return a.dateKey === dk && (a.person ? a.person.toLowerCase() === n : a.action === 'Void day'); });
  if (mine.some(function (a) { return a.action === 'Void day'; })) return 'void';
  const hit = mine.filter(function (a) { return a.keys.indexOf(key) !== -1; });
  if (hit.some(function (a) { return a.action === 'Take points'; })) return 'take';
  if (hit.some(function (a) { return a.action === 'Give credit'; })) return 'credit';
  return '';
}

/** One truck's results for one day: opportunities (p) and earned (e) per metric. */
function truckTally_(v, dk, isToday, dayReports, byKey, used, log, extras) {
  extras = extras || { rb: {}, dmgOurs: {}, co: {}, lc: {}, isCrewDept: function () { return false; } };
  const jobs = v.jobs.filter(function (j) { return !isExcluded_(j); });
  if (!jobs.length) return null;
  const t = blankTally_();
  const miss = []; // what was marked off, for the manager's score review
  let liveDone = 0, liveTotal = 0;
  const add = function (key, ok, what) {
    liveTotal++;
    if (ok) liveDone++;
    if (isToday && !ok) return;
    t[key].p++;
    if (ok) t[key].e++;
    else miss.push({ k: key, w: what || '' });
  };
  const jobLabel = function (j) { return '#' + j.contract + (j.jobName ? ' ' + String(j.jobName).slice(0, 40) : ''); };
  let allDone = true, crewDelay = '', crewDamage = '', setMiss = '';
  const cno = function (c) { return String(c || '').replace(/^'/, '').replace(/\D/g, ''); };
  jobs.forEach(function (j) {
    let r = byKey[repKey_(j)]; // a decor line sharing the truck's report is credited with it
    let shared = false;
    if (r) used[r.key] = true;
    else {
      r = dayReports.find(function (x) { return x.contract === j.contract && !used[x.key] && !byKey[j.key]; }) || null;
      if (r) used[r.key] = true;
    }
    // Two trucks on one job work it as a team: when the other truck sent the report, this truck shares the
    // report and photo points (its own arrive / leave times stay its own and aren't judged from their report).
    if (!r) {
      r = dayReports.find(function (x) { return cno(x.contract) === cno(j.contract) && x.key !== j.key && x.vehicle !== v.vehicle && x.status && x.type !== 'Times only'; })
        || dayReports.find(function (x) { return cno(x.contract) === cno(j.contract) && x.key !== j.key && x.vehicle !== v.vehicle && x.status; }) || null;
      shared = !!r;
    }
    add('paperwork', !!r, 'No report for ' + jobLabel(j));
    // Runbacks: a runback on this job caused by the crew's own department.
    const rbK = dk + '|' + String(j.contract).replace(/\D/g, '');
    const rbDept = extras.rb[rbK] || (r && !shared && /Runback/.test(r.outcome) && extras.isCrewDept(r.rbDept) ? r.rbDept : '');
    if (r || !isToday) add('runbacks', !rbDept, 'Runback on ' + jobLabel(j) + (rbDept ? ' (' + rbDept + ')' : ''));
    if (!r) { if (!isToday) allDone = false; return; }
    if (r.status === 'Not Completed' && OK_NOT_DONE.indexOf(r.reason) === -1) allDone = false;
    if (!shared && /Delay/.test(r.outcome) && extras.isCrewDept(r.delayBy)) crewDelay = crewDelay || jobLabel(j);
    // Set time (Employee Time column): arrived by it, plus the grace minutes, unless a manager excused it.
    const spec = typeof specTime_ === 'function' ? specTime_(j.empTime) : null;
    if (spec && r.arrive && !shared && !(extras.specEx || {})[j.key]) {
      const res = specResult_(spec, r.arrive);
      if (res.status === 'missed') setMiss = setMiss || 'Missed the ' + spec.text + ' set time on ' + jobLabel(j) + ' (arrived ' + clock12_(parse24_(r.arrive)) + ', ' + res.late + ' min late)';
    }
    if ((!shared && /Damaged/.test(r.outcome) && CREW_DAMAGE_CAUSES.indexOf(r.dmgCause) !== -1) || extras.dmgOurs[j.key]) crewDamage = crewDamage || jobLabel(j) + (r.dmgCause ? ' (' + r.dmgCause + ')' : '');
    // Fulfillment: the job got done, with its delivery / pickup photos.
    if (r.status === 'Completed' && r.type === 'Times only') {
      // Second truck on a shared job: its photos come from the truck that sent the full report.
      const full = dayReports.some(function (x) { return String(x.contract).replace(/^'/, '') === String(j.contract) && x.status === 'Completed' && x.type !== 'Times only'; });
      add('fulfillment', full, 'No full report or photos from any truck for ' + jobLabel(j));
    } else if (r.status === 'Completed') {
      const needDel = /Drop-off|Setup/.test(r.work);
      const needPu = /Pickup|Teardown/.test(r.work);
      // Photos are a team effort on a shared job: any truck's photos of that kind count.
      const anyOf = function (f) { return dayReports.some(function (x) { return cno(x.contract) === cno(j.contract) && !!x[f]; }); };
      const noDel = needDel && !r.delPhotos && !anyOf('delPhotos'), noPu = needPu && !r.puPhotos && !anyOf('puPhotos');
      add('fulfillment', !noDel && !noPu, noDel || noPu ? 'No ' + (noDel && noPu ? 'delivery or pickup' : noDel ? 'delivery' : 'pickup') + ' photo for ' + jobLabel(j) : '');
    } else if (OK_NOT_DONE.indexOf(r.reason) === -1) add('fulfillment', false, jobLabel(j) + ' not completed' + (r.reason ? ' (' + r.reason + ')' : ''));
  });
  const o = log[dk + '|' + v.vehicle];
  const done = truckDone_(o);
  add('truck', done.start && done.end, !o ? 'No time sheet' : !done.start ? 'Time sheet: start of day missing' : 'Time sheet: end of day missing');
  const excused = o && o['Fueled Up'] === 'No' && CONFIG.FUEL_EXCUSES.indexOf(o['No Fuel Reason']) !== -1;
  if (!excused) add('truck', !!(o && o['Fueled Up'] === 'Yes' && o['Fuel Photo']),
    !o || !o['Fueled Up'] ? 'Fuel not answered' : o['Fueled Up'] === 'Yes' ? 'Fueled up but no gauge photo' : 'Didn’t fuel up' + (o['No Fuel Reason'] ? ' (' + o['No Fuel Reason'] + ')' : ''));
  add('truck', !!(o && o['Truck Bed Photo']), 'No truck bed photo');
  if (dk >= (parseDateKey_(String(CONFIG.LOAD_CHECKS_FROM || '')) || '2026-11-23')) {
    // Every job has to be Loaded and Verified (by a manager) before the truck leaves the warehouse.
    const need = jobs.filter(function (j) { return typeof lcNeeds_ !== 'function' || lcNeeds_(j); });
    const left = o ? lcWhen_(o['Time Out'], dk) : null;
    const before = function (at) {
      if (!left) return true; // no time out on the time sheet: checked at all is enough
      const w = lcWhen_(at, dk);
      return !w || w.day < dk || (w.day === dk && w.min <= left.min);
    };
    let never = 0, late = 0;
    const wk = lcWeekend_(dk); // weekends: Loaded is enough (no manager may be around to verify)
    need.forEach(function (j) {
      const c = extras.lc[j.key] || {};
      if (!(c.loaded && (c.verified || wk))) never++;
      else if (!before(c.loaded) || (!wk && !before(c.verified))) late++;
    });
    if (need.length) add('truck', !never && !late, never && late ? 'Left at ' + left.text + ' before ' + (never + late) + ' of ' + need.length + ' jobs were loaded and verified'
      : late ? 'Left at ' + left.text + ' before ' + late + ' of ' + need.length + (late === 1 ? ' job was' : ' jobs were') + ' loaded and verified (checked after it left)'
      : (left ? 'Left at ' + left.text + ' with ' : '') + never + ' of ' + need.length + ' jobs not load-checked (Loaded and Verified)');
  }
  if (!isToday || allDone) add('winDay', allDone && !crewDelay && !setMiss, !allDone ? 'Not every job got done' : crewDelay ? 'Delay caused by the crew on ' + crewDelay : setMiss);
  add('equipment', !crewDamage, 'Damage on ' + crewDamage);
  if (dk >= (parseDateKey_(String(CONFIG.CHECKOUT_FROM || '')) || '2026-11-20') && done.end) {
    const st = extras.co[dk + '|' + v.vehicle];
    add('checkout', !!st && st !== 'Sent back', !st ? 'Truck not checked out' : 'Checkout sent back by a manager');
  }
  return { t: t, miss: miss, liveDone: liveDone, liveTotal: liveTotal };
}

/* ---------- Manager score adjustments ---------- */
/*
 * Corrections for miscommunications, kept in the "Score Adjustments" tab (nothing in reports or time sheets
 * is changed): "Give credit" counts missed items as done; "Void day" takes the day out of the score
 * completely (for one person or the whole truck crew). Removing an adjustment marks it Removed, never deletes it.
 */
const ADJ_HEADERS = ['Date', 'Truck', 'Person (blank = whole crew)', 'Action', 'Items', 'Reason', 'Added', 'Status'];
const ADJ_ITEMS = { runbacks: 'Runbacks', attendance: 'Attendance', equipment: 'Equipment care', truck: 'Truck checklist', winDay: 'Winning the day',
  fulfillment: 'Fulfillment', paperwork: 'Paperwork', onTime: 'Punctuality', uniform: 'Uniform', checkout: 'Checkout' };
/* Adjustments saved before the 2027 categories still count, in the category that replaced them. */
const ADJ_LEGACY = { 'Job reports': 'paperwork', 'Site photos': 'fulfillment', 'Time sheet': 'truck', 'Fuel photo': 'truck', 'Truck bed photo': 'truck' };
function adjSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), 'Score Adjustments', ADJ_HEADERS);
  ensureHeaders_(sh, ADJ_HEADERS);
  return sh;
}
function readAdjustments_(fromKey, toKey) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Score Adjustments');
  if (!sh || sh.getLastRow() < 2) return [];
  const roster = readRoster_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, ADJ_HEADERS.length).getValues().map(function (r, i) {
    const items = String(r[4] || '').split(',').map(function (x) { return x.trim(); }).filter(String);
    const keys = items.some(function (x) { return /^all/i.test(x); }) ? Object.keys(ADJ_ITEMS)
      : Object.keys(ADJ_ITEMS).filter(function (k) { return items.indexOf(ADJ_ITEMS[k]) !== -1 || items.some(function (x) { return ADJ_LEGACY[x] === k; }); });
    return { row: i + 2, dateKey: cellDateKey_(r[0]), truck: canonicalTruck_(String(r[1] || '').trim()), person: rosterName_(r[2], roster),
      action: /void/i.test(String(r[3])) ? 'Void day' : /take/i.test(String(r[3])) ? 'Take points' : 'Give credit', items: items, keys: keys, reason: String(r[5] || ''),
      added: r[6] instanceof Date ? Utilities.formatDate(r[6], tz_(), 'M/d h:mm a') : String(r[6] || ''), status: String(r[7] || 'Active') };
  }).filter(function (a) { return a.dateKey && a.dateKey >= fromKey && a.dateKey <= toKey && !/removed/i.test(a.status); });
}
function adjFor_(adjs, dk, vehicle) {
  return adjs.filter(function (a) { return a.dateKey === dk && (!a.truck || a.truck === vehicle); });
}
function applyCredit_(t, adjs) {
  adjs.filter(function (a) { return a.action === 'Give credit'; }).forEach(function (a) {
    a.keys.forEach(function (k) { if (t[k] && k !== 'attendance' && k !== 'onTime') t[k].e = t[k].p; });
  });
}
/** "Take points": a manager marks a category down for that day (equipment care, uniform and other judgment calls). */
function applyTake_(t, adjs) {
  adjs.filter(function (a) { return a.action === 'Take points'; }).forEach(function (a) {
    a.keys.forEach(function (k) { if (!t[k] || k === 'attendance' || k === 'onTime') return; if (!t[k].p) t[k].p = 1; t[k].e = Math.max(0, Math.min(t[k].e, t[k].p - 1)); });
  });
}
function afterScoreChange_() {
  CacheService.getScriptCache().remove('scoreboard');
  clearMgrCache_();
  try { buildScoreboard_(); } catch (e) { /* rebuilt by the 5-minute trigger */ }
  try { refreshScoresTab(); } catch (e) { /* refreshed in the morning */ }
}

/** Manager: give credit or void a day for a truck crew or one person. */
function addScoreAdjustment(mpin, a) {
  requireCan_(mpin, 'scoreadj');
  a = a || {};
  const dk = parseDateKey_(a.dateKey);
  if (!dk || (!a.truck && !a.person)) return { ok: false, message: 'Missing the day, and the truck or person.' };
  const action = a.action === 'Void day' ? 'Void day' : a.action === 'Take points' ? 'Take points' : 'Give credit';
  const items = action === 'Void day' ? ['All'] : (a.items || []).filter(function (x) { return (x === 'All' && action === 'Give credit') || Object.keys(ADJ_ITEMS).some(function (k) { return ADJ_ITEMS[k] === x; }); });
  if (!items.length) return { ok: false, message: action === 'Take points' ? 'Pick what to take points for.' : 'Pick what to give credit for.' };
  if (!String(a.reason || '').trim()) return { ok: false, message: 'Add a short reason so it’s clear later.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    adjSheet_().appendRow([keyToDate_(dk), a.truck || '', a.person || '', action, items.join(', '), String(a.reason).trim(), new Date(), 'Active']);
    mgrLog_('Score ' + (action === 'Void day' ? 'day voided' : action === 'Take points' ? 'points taken' : 'credit given'), dk, a.truck, a.person || 'Whole crew', items.join(', ') + ' — ' + String(a.reason).trim());
  } finally { lock.releaseLock(); }
  afterScoreChange_();
  return { ok: true, message: action === 'Void day' ? 'Day taken out of the score' + (a.person ? ' for ' + a.person : ' for the crew') + '.'
    : action === 'Take points' ? 'Points taken' + (a.person ? ' from ' + a.person : ' from the crew') + '.' : 'Credit given' + (a.person ? ' to ' + a.person : ' to the crew') + '.' };
}
function removeScoreAdjustment(mpin, row) {
  requireCan_(mpin, 'scoreadj');
  const sh = adjSheet_();
  row = Number(row);
  if (!(row >= 2 && row <= sh.getLastRow())) return { ok: false, message: 'That adjustment wasn’t found.' };
  const r = sh.getRange(row, 1, 1, ADJ_HEADERS.length).getValues()[0];
  sh.getRange(row, ADJ_HEADERS.length).setValue('Removed ' + Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a'));
  mgrLog_('Score adjustment removed', cellDateKey_(r[0]), r[1], r[2] || 'Whole crew', r[3] + ': ' + r[4] + ' — ' + r[5]);
  afterScoreChange_();
  return { ok: true, message: 'Adjustment removed. The score is back to what the crew earned.' };
}

/** What a truck missed on a day (for the Fix screen), plus any adjustments already made. */
function truckScoreInfo_(v, dk, dayReports, log, adjs) {
  const byKey = {};
  dayReports.forEach(function (r) { byKey[r.key] = r; });
  SCORE_METRICS = scoreMetrics_();
  const tt = truckTally_(v, dk, false, dayReports, byKey, {}, log, scoreExtras_(dk));
  const missed = [];
  if (tt) Object.keys(ADJ_ITEMS).forEach(function (k) { const x = tt.t[k]; if (x.p > x.e) missed.push(ADJ_ITEMS[k] + (x.p > 1 ? ' (' + (x.p - x.e) + ' of ' + x.p + ')' : '')); });
  return { missed: missed, adjustments: adjFor_(adjs, dk, v.vehicle).map(function (a) { return { row: a.row, person: a.person, action: a.action, items: a.items.join(', '), reason: a.reason, added: a.added }; }) };
}

function monthRange_(d) {
  const start = new Date(d.getFullYear(), d.getMonth(), 1);
  const end = new Date(d.getFullYear(), d.getMonth() + 1, 0);
  return { startKey: dateKey_(start), endKey: dateKey_(end), label: Utilities.formatDate(start, tz_(), 'MMMM yyyy') };
}

/** Live scoreboard for the crew app: scores and what to work on, never the point details. */
/*
 * Scores are rebuilt only when something that affects them changed (a report, time sheet, photo, tap,
 * schedule or roster edit, attendance import, Excused tick or score adjustment marks them "dirty"),
 * or when the day rolls over. Otherwise the saved scoreboard is served as is.
 */
function markScoresDirty_() {
  try { PropertiesService.getScriptProperties().setProperty('SCORES_DIRTY', '1'); } catch (e) { /* next build catches up */ }
}
const SCORE_RULES = '2027-10cat-att2'; // bump when the scoring rules change, so a scoreboard saved under the old rules is rebuilt
function scoresFresh_(d) {
  const props = PropertiesService.getScriptProperties();
  return !!d && d.rules === SCORE_RULES && d.month === monthRange_(new Date()).label && d.builtDay === dateKey_(new Date()) && props.getProperty('SCORES_DIRTY') !== '1';
}
function cachedScoreboard_() {
  const hit = getBig_('scoreboard');
  if (!hit) return null;
  try { return JSON.parse(hit); } catch (e) { return null; }
}

function getScoreboard(pin, mpin) {
  checkPin_(pin);
  let d = cachedScoreboard_();
  if (!scoresFresh_(d)) { ensureScoreTrigger_(); d = buildScoreboard_(); }
  return scoresFor_(d, pin, mpin);
}

/** Every 5 minutes (5 AM to 11 PM): rebuilds only if something changed, so most runs end right away. */
function refreshScoreboard() {
  const h = Number(Utilities.formatDate(new Date(), tz_(), 'H'));
  if (h < 5 || h > 22) return;
  if (scoresFresh_(cachedScoreboard_())) return;
  buildScoreboard_();
}

function ensureScoreTrigger_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCORE_TRIGGER') === '1') return;
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'refreshScoreboard'; });
  if (!has) ScriptApp.newTrigger('refreshScoreboard').timeBased().everyMinutes(5).create();
  props.setProperty('SCORE_TRIGGER', '1');
}

function buildScoreboard_() {
  // Clear the flag first: anything saved while this runs marks it again and gets picked up next time.
  try { PropertiesService.getScriptProperties().setProperty('SCORES_DIRTY', '0'); } catch (e) { /* fine */ }
  const m = monthRange_(new Date());
  const r = computeScores_(m.startKey, m.endKey);
  const out = {
    rules: SCORE_RULES,
    month: m.label,
    builtDay: dateKey_(new Date()),
    through: Utilities.formatDate(new Date(), tz_(), 'EEE M/d h:mm a'),
    minDays: CONFIG.MIN_DAYS_TO_RANK,
    tiers: bonusTiers_(),
    metrics: SCORE_METRICS.map(function (x) { return { label: x.label, points: x.points, hint: x.hint }; }),
    people: r.people.map(function (p) {
      return {
        name: p.name, team: p.team, days: p.days, score: Math.round(p.score), ranked: p.ranked, rank: p.rank || null, week: p.week,
        attention: SCORE_METRICS.filter(function (x) { return p.rates[x.key] != null && p.rates[x.key] < 0.9; }).map(function (x) { return x.label; }),
        detail: scoreDetail_(p), exact: p.score, bonus: bonusFor_(p.score),
      };
    }),
    today: r.today,
  };
  try { putBig_('scoreboard', JSON.stringify(out), 21600); } catch (e) { /* too big to cache */ }
  return out;
}

/** One person's breakdown: points per category, every item marked off, and any credits or voided days. */
function scoreDetail_(p) {
  const used = SCORE_METRICS.filter(function (m) { return p.t[m.key].p; });
  const weight = used.reduce(function (s, m) { return s + m.points; }, 0) || 1;
  return {
    metrics: SCORE_METRICS.map(function (m) {
      const x = p.t[m.key];
      const share = x.p ? (m.points / weight) * 100 : 0; // categories with nothing to do are left out and the rest scale up
      return { key: m.key, label: m.label, done: x.e, of: x.p, max: Math.round(share * 10) / 10,
        earned: x.p ? Math.round(share * x.e / x.p * 10) / 10 : null, perItem: x.p ? Math.round(share / x.p * 10) / 10 : 0 };
    }),
    miss: (p.miss || []).slice(0, 120),
    notes: (p.notes || []).slice(0, 60),
  };
}

/** Who may see everyone's points and details: Managers and Owners (accounts), or the manager PIN. */
function canSeeScores_(pin, mpin) {
  if (String(pin || '').indexOf('A.') === 0) { const a = acctFromToken_(pin); if (a && canRole_(a.role, 'scores')) return true; }
  if (String(mpin || '').indexOf('A.') === 0) { const b = acctFromToken_(mpin); return !!b && canRole_(b.role, 'scores'); }
  return !!mpin && checkManager(mpin);
}

/** Crew see placement only (rank, name, team). Signed in as themselves, they also see their own points and details. */
function scoresFor_(d, pin, mpin) {
  if (canSeeScores_(pin, mpin)) return Object.assign({}, d, { full: true });
  const me = String(pin || '').indexOf('A.') === 0 ? CURRENT_USER_ : '';
  return Object.assign({}, d, {
    full: false, tiers: undefined,
    people: d.people.map(function (p) {
      if (me && p.name === me) { const o = Object.assign({}, p, { self: true }); delete o.bonus; return o; } // their own score, never dollars
      return { name: p.name, team: p.team, ranked: p.ranked, rank: p.rank, days: p.ranked ? null : p.days };
    }),
  });
}

function scoreTableRows_(people) {
  return people.map(function (p) {
    const pct = function (k) { return p.rates[k] == null ? '' : Math.round(p.rates[k] * 100) + '%'; };
    return [p.ranked ? p.rank : '-', p.name, p.team, p.days, p.score, p.ranked ? '$' + bonusFor_(p.score) : '']
      .concat(SCORE_DEFAULTS.map(function (m) { return pct(m.key); }));
  });
}
const SCORE_TABLE_HEADERS = ['Rank', 'Name', 'Team', 'Days Worked', 'Score (of 100)', 'Bonus tier'].concat(SCORE_DEFAULTS.map(function (m) { return m.name + ' %'; }));

function writeScoreTab_(name, title, people) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1).setValue(title).setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1).setValue('10 categories, ' + scoreMetrics_().map(function (m) { return m.name + ' ' + m.points; }).join(', ') + '. Each is the share done, so days worked don\'t matter. Ranked after ' +
    CONFIG.MIN_DAYS_TO_RANK + ' days. "-" = not enough days yet. Bonus tier is for managers and owners only.').setFontColor('#666666');
  sh.getRange(4, 1, 1, SCORE_TABLE_HEADERS.length).setValues([SCORE_TABLE_HEADERS]).setFontWeight('bold').setBackground('#eef1f5');
  const rows = scoreTableRows_(people);
  if (rows.length) sh.getRange(5, 1, rows.length, SCORE_TABLE_HEADERS.length).setValues(rows);
  sh.setFrozenRows(4);
  return sh;
}

/** Current month's full breakdown (office only). Runs every morning and from the menu. */
function refreshScoresTab() {
  const m = monthRange_(new Date());
  const r = computeScores_(m.startKey, m.endKey);
  writeScoreTab_(CONFIG.SCORES_TAB, 'Crew scores: ' + m.label + ' (through ' + Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a') + ')', r.people);
}

/** On the 1st: saves last month as its own tab and emails the results. */
function sendMonthlyScores_() {
  const last = new Date();
  last.setDate(0);
  const m = monthRange_(last);
  const r = computeScores_(m.startKey, m.endKey);
  writeScoreTab_('Scores ' + m.startKey.slice(0, 7), 'Final crew scores: ' + m.label, r.people);
  const ranked = r.people.filter(function (p) { return p.ranked; });
  const medal = ['🥇', '🥈', '🥉'];
  let html = '<div style="font-family:Arial,sans-serif;font-size:14px"><h2 style="margin:0 0 6px">Crew scores: ' + esc_(m.label) + '</h2>';
  html += '<p>' + (ranked.length ? 'Top performers: ' + ranked.slice(0, 3).map(function (p, i) { return medal[i] + ' <b>' + esc_(p.name) + '</b> (' + p.score + ')'; }).join(' &nbsp; ') : 'No one reached the minimum days worked.') + '</p>';
  html += '<table cellpadding="6" style="border-collapse:collapse"><tr style="background:#eee">' +
    ['Rank', 'Name', 'Team', 'Days', 'Score', 'Bonus'].concat(SCORE_DEFAULTS.map(function (m) { return m.name; })).map(function (h) { return '<th align="left">' + h + '</th>'; }).join('') + '</tr>';
  r.people.forEach(function (p) {
    const pct = function (k) { return p.rates[k] == null ? '-' : Math.round(p.rates[k] * 100) + '%'; };
    html += '<tr><td>' + (p.ranked ? p.rank : '-') + '</td><td>' + esc_(p.name) + '</td><td>' + esc_(p.team) + '</td><td>' + p.days + '</td><td><b>' + p.score + '</b></td><td>' +
      (p.ranked ? '$' + bonusFor_(p.score) : '-') + '</td>' + SCORE_DEFAULTS.map(function (m) { return '<td>' + pct(m.key) + '</td>'; }).join('') + '</tr>';
  });
  html += '</table><p style="color:#666">Saved in the "Scores ' + m.startKey.slice(0, 7) + '" tab. Scores reset today for ' +
    Utilities.formatDate(new Date(), tz_(), 'MMMM') + '.</p></div>';
  MailApp.sendEmail({ to: CONFIG.ALERT_EMAILS.join(','), subject: 'Tentwell crew scores: ' + m.label, htmlBody: html });
}

function sendMonthlyScoresNow() {
  sendMonthlyScores_();
  SpreadsheetApp.getUi().alert('Monthly scores for last month were saved to a new tab and emailed.');
}

/** Several adjustments at once (a lost on-time week covers its late days), one score rebuild. */
function addScoreAdjustments(mpin, list) {
  requireCan_(mpin, 'scoreadj');
  list = (list || []).slice(0, 14);
  if (!list.length) return { ok: false, message: 'Nothing to adjust.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let n = 0, last = null;
  try {
    list.forEach(function (a) {
      const dk = parseDateKey_(a.dateKey);
      if (!dk || !a.person || !String(a.reason || '').trim()) return;
      const action = a.action === 'Void day' ? 'Void day' : a.action === 'Take points' ? 'Take points' : 'Give credit';
      const items = action === 'Void day' ? ['All'] : (a.items || []).filter(function (x) { return Object.keys(ADJ_ITEMS).some(function (k) { return ADJ_ITEMS[k] === x; }); });
      if (!items.length) return;
      adjSheet_().appendRow([keyToDate_(dk), a.truck || '', a.person, action, items.join(', '), String(a.reason).trim(), new Date(), 'Active']);
      mgrLog_('Score ' + (action === 'Void day' ? 'day voided' : action === 'Take points' ? 'points taken' : 'credit given'), dk, a.truck || '', a.person, items.join(', ') + ' — ' + String(a.reason).trim());
      n++; last = { action: action, person: a.person };
    });
  } finally { lock.releaseLock(); }
  if (!n) return { ok: false, message: 'Nothing was saved.' };
  afterScoreChange_();
  return { ok: true, message: last.action === 'Void day' ? 'Day taken out of ' + last.person + '’s score.' : 'Credit given to ' + last.person + (n > 1 ? ' for ' + n + ' days.' : '.') };
}

/** A load check's time or a time sheet's Time Out -> { day, min, text } (min = minutes after midnight). */
function lcWhen_(v, dk) {
  if (v === true || v == null || v === '') return null;
  try { return repWhen_(v, dk); } catch (e) { return null; }
}
