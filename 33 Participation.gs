/* ============================== Weekly participation review ============================== */
/*
 * Nov 24, 2026 decor & fulfillment meeting: each department is measured on the deliveries and pickups it took part
 * in. The app fills that in from the schedule (deptsForEvent_ in 08 Manager dashboard.gs); here a manager checks it
 * each week, adds or removes a department on a job, and signs the week off. Decor leads mark the deliveries Decor
 * prepared ("Prepared by Decor"), which gives Decor credit for orders another crew delivers.
 *
 * Every change is one row in the "Job Participation" tab (latest row wins) with who, when and, after sign-off, why.
 * Sign-offs live in the "Participation Weeks" tab. Nothing is ever deleted; a reopened week says who reopened it and why.
 */
const PARTW_TAB = 'Participation Weeks';
const PARTW_HEADERS = ['Week Start', 'Week End', 'Status', 'By', 'At', 'Events', 'Hand Changes', 'Note'];

/** One service event key: day | contract digits | DEL or PU (same as the dashboard). */
function evKey_(dk, contract, kind) {
  return dk + '|' + String(contract || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, '') + '|' + (kind === 'PU' ? 'PU' : 'DEL');
}
/** Departments after the hand changes: o = { Decor: true, Warehouse: false }. */
function partFinal_(auto, o) {
  o = o || {};
  return DEPT_LIST.filter(function (d) { return o[d] === true || (o[d] !== false && auto.indexOf(d) !== -1); });
}
/** The latest hand change for each event + department: { 'key': { Decor: {inc, by, at, note} } }. */
function partChanges_() {
  const out = {};
  try {
    sheetRows_(PART_TAB, PART_HEADERS).forEach(function (o) {
      const k = String(o['Event']).replace(/^'/, '');
      if (!k) return;
      (out[k] = out[k] || {})[String(o['Department'])] = { inc: /^y/i.test(String(o['Included'])), by: String(o['Set By'] || ''), at: fmtWhen_(o['Set At']), note: String(o['Note'] || '') };
    });
  } catch (e) { /* no tab yet */ }
  return out;
}

/** Monday of the week a day is in. */
function partWeekOf_(dk) { return weekStart_(dk); }
/** Signed-off weeks: { '2026-12-14': { by, at, note } } (a later "Reopened" row unlocks it). */
let PARTW_MEMO = null;
function partWeeks_() {
  if (PARTW_MEMO) return PARTW_MEMO;
  const out = {};
  try {
    sheetRows_(PARTW_TAB, PARTW_HEADERS).forEach(function (o) {
      const wk = cellDateKey_(o['Week Start']);
      if (!wk) return;
      if (String(o['Status']) === 'Signed off') out[wk] = { by: String(o['By'] || ''), at: fmtWhen_(o['At']), note: String(o['Note'] || '') };
      else delete out[wk];
    });
  } catch (e) { /* no tab yet */ }
  PARTW_MEMO = out;
  return out;
}
/** The sign-off for the week a day is in, or null. */
function partWeekLock_(dk) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dk || ''))) return null;
  return partWeeks_()[partWeekOf_(dk)] || null;
}

/** Every delivery and pickup between two days, grouped from the schedule: { key: { key, dateKey, contract, kind, lines } }. */
function serviceEvents_(fromKey, toKey) {
  const sched = readSchedule_(fromKey, toKey);
  const ev = {};
  Object.keys(sched).sort().forEach(function (dk) {
    if (dk < fromKey || dk > toKey) return;
    sched[dk].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        if (isExcluded_(j) || !j.contract) return;
        const kind = eventKind_(j.delPu);
        const k = evKey_(dk, j.contract, kind);
        (ev[k] = ev[k] || { key: k, dateKey: dk, contract: String(j.contract), kind: kind, lines: [] }).lines.push({ v: v, j: j });
      });
    });
  });
  return ev;
}

/** Who is asking, and what they may change: everything ('participation') or only Decor prep ('decorprep'). */
function partWho_(tok) {
  const role = roleOfTok_(tok);
  if (!role) throw new Error(accountsOn_() && String(tok || '').indexOf('A.') === 0 ? 'PIN' : 'MANAGER');
  const full = canRole_(role, 'participation');
  const prep = full || (canRole_(role, 'decorprep') && (rankOf_(role) >= 2.5 || onDecorTeam_()));
  if (!full && !prep) throw new Error('MANAGER');
  return { role: role, full: full, name: CURRENT_USER_ || (CURRENT_ACCT_ && CURRENT_ACCT_.name) || role };
}
/** Is the signed-in person on the Decor team in the Crew Roster? */
function onDecorTeam_() {
  const name = String((CURRENT_ACCT_ && CURRENT_ACCT_.name) || CURRENT_USER_ || '').trim().toLowerCase();
  if (!name) return false;
  try {
    return readRoster_().some(function (r) {
      const names = [r.name].concat(r.aliases || []).map(function (x) { return String(x).trim().toLowerCase(); });
      return names.indexOf(name) !== -1 && /decor/i.test(r.team);
    });
  } catch (e) { return false; }
}

/** One week (Monday to Sunday) of deliveries and pickups with the departments on each. */
function getParticipationWeek(tok, wk) {
  const me = partWho_(tok);
  const today = dateKey_(new Date());
  wk = /^\d{4}-\d{2}-\d{2}$/.test(String(wk || '')) ? partWeekOf_(String(wk)) : partWeekOf_(today);
  const end = dateKey_(addDays_(keyToDate_(wk), 6));
  const ev = serviceEvents_(wk, end);
  const roster = readRoster_();
  const ch = partChanges_();
  // Runbacks already reported on these jobs (past days): which departments missed something.
  const errs = {};
  if (wk <= today) {
    try {
      runbackList_(wk, end < today ? end : today).forEach(function (r) {
        let k = evKey_(r.dateKey, r.contract, 'DEL');
        if (!ev[k]) { const o = evKey_(r.dateKey, r.contract, 'PU'); if (ev[o]) k = o; }
        if (!ev[k]) return;
        const e = errs[k] = errs[k] || { depts: [], what: [] };
        deptNames_(r.dept).forEach(function (d) { if (e.depts.indexOf(d) === -1) e.depts.push(d); });
        const w = [r.reason, r.items].filter(Boolean).join(': ');
        if (w) e.what.push(w);
      });
    } catch (e) { /* no runbacks to show */ }
  }
  // Reports already sent for these jobs (so the card can open the full report).
  const sent = {};
  if (wk <= today) {
    try {
      readReportsFull_(wk).forEach(function (o) {
        if (o.dateKey < wk || o.dateKey > end) return;
        const c = String(String(o['Visit Key']).split('|')[1] || o['Contract #']);
        const kind = /\.PU$/.test(c) ? 'PU' : eventKind_(o['Del/PU']);
        const k = evKey_(o.dateKey, c, kind);
        (sent[k] = sent[k] || []).push({ key: String(o['Visit Key']), vehicle: String(o['Vehicle'] || ''), by: String(o['Submitted By'] || ''), done: String(o['Status']) === 'Completed' });
      });
    } catch (e) { /* no reports */ }
  }
  let hand = 0, decorPrep = 0, nDel = 0, nPu = 0;
  const days = {};
  Object.keys(ev).forEach(function (k) {
    const e = ev[k];
    const auto = deptsForEvent_(e.kind, e.lines, roster);
    const c = ch[k] || {};
    const over = {};
    Object.keys(c).forEach(function (d) { over[d] = c[d].inc; });
    const depts = partFinal_(auto, over);
    const changed = {};
    Object.keys(c).forEach(function (d) { if ((auto.indexOf(d) !== -1) !== c[d].inc) { changed[d] = c[d]; hand++; } });
    const er = errs[k] || null;
    const errDepts = er ? er.depts.filter(function (d) { return !!deptName_(d); }).map(deptName_) : [];
    if (e.kind === 'PU') nPu++; else nDel++;
    if (e.kind === 'DEL' && depts.indexOf('Decor') !== -1) decorPrep++;
    const vehicles = [];
    e.lines.forEach(function (x) { if (vehicles.indexOf(x.v.vehicle) === -1) vehicles.push(x.v.vehicle); });
    const first = e.lines[0].j;
    const info = partDetails_(e, auto, depts, roster);
    (days[e.dateKey] = days[e.dateKey] || []).push({
      key: k, contract: e.contract, kind: e.kind, job: first.jobName || '', time: first.empTime || first.custArrival || '', vehicles: vehicles,
      auto: auto, depts: depts, changed: changed, info: info, reports: sent[k] || [],
      err: er ? { depts: er.depts, what: er.what.slice(0, 3), missing: errDepts.filter(function (d) { return depts.indexOf(d) === -1; }) } : null,
    });
  });
  const lock = partWeeks_()[wk] || null;
  return {
    weekStart: wk, weekEnd: end, today: today, lock: lock, full: me.full, me: me.name,
    prevWeek: dateKey_(addDays_(keyToDate_(wk), -7)), nextWeek: dateKey_(addDays_(keyToDate_(wk), 7)), thisWeek: partWeekOf_(today),
    scoreStart: deptScoreStart_(), depts: DEPT_LIST,
    counts: { events: nDel + nPu, del: nDel, pu: nPu, decorPrep: decorPrep, hand: hand },
    days: Object.keys(days).sort().map(function (dk) {
      return { dateKey: dk, label: niceDate_(dk), events: days[dk].sort(function (a, b) { return a.kind === b.kind ? String(a.job).localeCompare(String(b.job)) : (a.kind === 'DEL' ? -1 : 1); }) };
    }),
  };
}

/** Adds or removes one department on one delivery or pickup. p = { event, dept, include, why }. */
function setParticipation(tok, p) {
  const me = partWho_(tok);
  p = p || {};
  const key = String(p.event || '');
  const m = key.match(/^(\d{4}-\d{2}-\d{2})\|(\d+)\|(DEL|PU)$/);
  if (!m) return { ok: false, message: 'Unknown job.' };
  const dept = String(p.dept || '');
  if (DEPT_LIST.indexOf(dept) === -1) return { ok: false, message: 'Unknown department.' };
  if (!me.full && !(dept === 'Decor' && m[3] === 'DEL')) return { ok: false, message: 'You can only mark deliveries Prepared by Decor.' };
  const inc = !!p.include;
  const why = String(p.why || '').trim().slice(0, 300);
  const lock = partWeekLock_(m[1]);
  if (lock && !why) return { ok: false, needWhy: true, message: 'This week was signed off by ' + lock.by + '. Type why you’re changing it first.' };
  const e = serviceEvents_(m[1], m[1])[key];
  if (!e) return { ok: false, message: 'That job isn’t on the schedule for ' + niceDate_(m[1]) + ' any more.' };
  const auto = deptsForEvent_(e.kind, e.lines, readRoster_());
  const L = LockService.getScriptLock();
  L.waitLock(20000);
  let depts;
  try {
    const c = partChanges_()[key] || {};
    const over = {};
    Object.keys(c).forEach(function (d) { over[d] = c[d].inc; });
    const was = partFinal_(auto, over).indexOf(dept) !== -1;
    if (was === inc) return { ok: true, same: true, depts: partFinal_(auto, over) };
    const sh = ensureSheet_(SpreadsheetApp.getActive(), PART_TAB, PART_HEADERS);
    ensureHeaders_(sh, PART_HEADERS);
    sh.appendRow(["'" + key, keyToDate_(m[1]), "'" + m[2], m[3] === 'PU' ? 'Pickup' : 'Delivery', dept, inc ? 'Yes' : 'No', me.name, new Date(), why, was ? 'Yes' : 'No', lock ? 'Yes' : '']);
    over[dept] = inc;
    depts = partFinal_(auto, over);
  } finally { L.releaseLock(); }
  try { PropertiesService.getScriptProperties().setProperty('SCORES_DIRTY', '1'); } catch (e) { /* scores catch up later */ }
  try { clearMgrCache_(); } catch (e) { /* dashboard refreshes on its own */ }
  const changed = (auto.indexOf(dept) !== -1) !== inc;
  return { ok: true, depts: depts, change: changed ? { inc: inc, by: me.name, at: fmtWhen_(new Date()), note: why } : null,
    message: dept === 'Decor' && m[3] === 'DEL' ? (inc ? 'Marked Prepared by Decor.' : 'No longer Prepared by Decor.') : (inc ? dept + ' added.' : dept + ' removed.') };
}

/** Management signs off a week's participation (before or after it happens). Later changes then need a reason. */
function signOffParticipationWeek(tok, wk, note) {
  requireCan_(tok, 'participation');
  const me = partWho_(tok);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(wk || ''))) return { ok: false, message: 'Pick a week.' };
  wk = partWeekOf_(String(wk));
  if (partWeeks_()[wk]) return { ok: true, same: true, lock: partWeeks_()[wk], message: 'Already signed off.' };
  const W = getParticipationWeek(tok, wk);
  const sh = ensureSheet_(SpreadsheetApp.getActive(), PARTW_TAB, PARTW_HEADERS);
  ensureHeaders_(sh, PARTW_HEADERS);
  sh.appendRow([keyToDate_(wk), keyToDate_(W.weekEnd), 'Signed off', me.name, new Date(), W.counts.events, W.counts.hand, String(note || '').trim().slice(0, 300)]);
  PARTW_MEMO = null;
  try { clearMgrCache_(); } catch (e) { /* fine */ }
  return { ok: true, lock: partWeeks_()[wk], message: 'Week signed off. Changes now need a reason.' };
}
/** Reopens a signed-off week (the reason is kept). */
function reopenParticipationWeek(tok, wk, why) {
  requireCan_(tok, 'participation');
  const me = partWho_(tok);
  why = String(why || '').trim().slice(0, 300);
  if (!why) return { ok: false, message: 'Type why you’re reopening the week.' };
  wk = partWeekOf_(String(wk || ''));
  if (!partWeeks_()[wk]) return { ok: true, same: true, message: 'That week isn’t signed off.' };
  const sh = ensureSheet_(SpreadsheetApp.getActive(), PARTW_TAB, PARTW_HEADERS);
  ensureHeaders_(sh, PARTW_HEADERS);
  sh.appendRow([keyToDate_(wk), keyToDate_(dateKey_(addDays_(keyToDate_(wk), 6))), 'Reopened', me.name, new Date(), '', '', why]);
  PARTW_MEMO = null;
  return { ok: true, message: 'Week reopened.' };
}

/*
 * The job details a manager needs to decide who's on it: address, times, each truck and its crew, the items and the
 * notes from the schedule, why the app picked each department, and hints (the items mention a tent but Tent isn't ticked).
 */
const PART_HINTS = [
  { dept: 'Tent', re: /\b(tents?|canopy|canopies|frame|sidewalls?|marquee|pole tent|high peak|clear ?top)\b/i },
  { dept: 'Decor', re: /\b(linens?|drape|draping|floral|centerpieces?|backdrops?|chargers?|napkins?|runners?|table ?cloths?|overlays?|chair ?covers?|sashes|decor)\b/i },
  { dept: 'Custom Decor', re: /\b(custom|signage|neon|balloon|marquee letters?|monogram)\b/i },
];
function partDetails_(e, auto, depts, roster) {
  const uniq = function (a) { return a.filter(function (x, i) { return x && a.indexOf(x) === i; }); };
  const J = e.lines.map(function (x) { return x.j; });
  const crews = [];
  e.lines.forEach(function (x) {
    if (crews.some(function (c) { return c.vehicle === x.v.vehicle; })) return;
    let team = '';
    try { team = teamFor_(x.v.vehicle, x.v.crewText, roster) || ''; } catch (err) { team = ''; }
    crews.push({ vehicle: x.v.vehicle, crew: oneLine_(x.v.crewText || '').slice(0, 120), team: team });
  });
  const items = uniq(J.map(function (j) { return String(j.items || '').trim(); })).join('\n').slice(0, 2000);
  const notes = uniq(J.map(function (j) { return String(j.notesFull || j.notes || '').trim(); })).join('\n').slice(0, 1200);
  const word = function (re, text) { const m = String(text).match(re); return m ? m[0] : ''; };
  // Why each automatic department is on (same rules as deptsForEvent_).
  const nameNotes = J.map(function (j) { return (j.jobName || '') + ' ' + (j.notesFull || j.notes || ''); }).join(' ');
  const truckV = crews.filter(function (c) { return c.team !== 'Decor'; }).map(function (c) { return c.vehicle; });
  const decorV = crews.filter(function (c) { return c.team === 'Decor'; }).map(function (c) { return c.vehicle; });
  const why = {};
  auto.forEach(function (d) {
    if (d === 'Sales' || d === 'Logistics') why[d] = 'On every delivery and pickup';
    else if (d === 'Warehouse') why[d] = 'On every delivery';
    else if (d === 'Delivery') why[d] = 'Truck on the job: ' + truckV.join(', ');
    else if (d === 'Decor') why[d] = decorV.length ? 'Decor crew on the job: ' + decorV.join(', ') : 'Notes mention “' + word(/decor|drape|draping|linen|floral|centerpiece|backdrop/i, nameNotes) + '”';
    else if (d === 'Tent') why[d] = 'Notes mention “' + word(/\btent|canopy|frame|sidewall|marquee|pole\b/i, nameNotes) + '”';
    else if (d === 'Custom Decor') why[d] = 'Notes mention custom work';
  });
  // Hints: the items or notes point to a department that isn't ticked.
  const hints = [];
  PART_HINTS.forEach(function (h) {
    if (depts.indexOf(h.dept) !== -1) return;
    if (h.dept === 'Custom Decor' && e.kind === 'PU') return;
    const w = word(h.re, items) || word(h.re, notes);
    if (w) hints.push({ dept: h.dept, word: w, where: word(h.re, items) ? 'items' : 'notes' });
  });
  return {
    address: J.map(function (j) { return j.address; }).filter(Boolean)[0] || '',
    arrive: J.map(function (j) { return j.custArrival; }).filter(Boolean)[0] || '',
    crewTime: J.map(function (j) { return j.empTime; }).filter(Boolean)[0] || '',
    crews: crews, items: items, notes: notes, why: why, hints: hints,
    flags: uniq([].concat.apply([], J.map(function (j) { return (j.flags || []).map(function (f) { return f.text; }); }))),
  };
}
