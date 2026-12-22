/* ============================== Employee profiles ============================== */
/*
 * One person on one page: position and team, phone, this month's score and rank, on-time clock-ins (Homebase),
 * streaks, the jobs they worked lately and where they're scheduled next. Opened by tapping a name anywhere in the
 * app; on a computer, hovering a name shows a preview card.
 * Who can open them: anyone with "Employee profiles" in Positions and access (Supervisor, Manager, Owner by default),
 * and everyone can open their own.
 */
const PROFILE_DAYS_BACK = 90;

/** The roster person for a name (or one of their other names), or null. */
function profPerson_(name, roster) {
  const k = String(name || '').trim().toLowerCase();
  if (!k) return null;
  return roster.filter(function (p) { return p.name.toLowerCase() === k || (p.aliases || []).some(function (a) { return a.toLowerCase() === k; }); })[0] || null;
}
/** Their account (for position and phone): same name, or same Homebase ID. */
function profAccount_(p) {
  const low = p.name.toLowerCase();
  const names = [low].concat((p.aliases || []).map(function (a) { return a.toLowerCase(); }));
  const list = readAccounts_().filter(function (a) { return a.status !== 'Disabled'; });
  return list.filter(function (a) { return names.indexOf(a.name.toLowerCase()) !== -1; })[0] ||
    (p.hbId ? list.filter(function (a) { return a.hbId && String(a.hbId) === String(p.hbId); })[0] : null) || null;
}

function getEmployeeProfile(tok, name) {
  const role = roleOfTok_(tok);
  if (!role) throw new Error(accountsOn_() && String(tok || '').indexOf('A.') === 0 ? 'PIN' : 'MANAGER');
  const roster = readRoster_();
  const p = profPerson_(name, roster);
  if (!p) return { missing: true, message: 'No one called ' + String(name || '') + ' is on the Crew Roster.' };
  const self = myRosterName_(roster) === p.name;
  if (!self && !canRole_(role, 'profiles')) throw new Error('MANAGER');
  const full = canRole_(role, 'profiles');
  const cache = CacheService.getScriptCache();
  const ck = 'prof1_' + p.name.toLowerCase().replace(/[^a-z0-9]/g, '_').slice(0, 60);
  let out = null;
  try { const hit = cache.get(ck); if (hit) out = JSON.parse(hit); } catch (e) { out = null; }
  if (!out) {
    out = buildProfile_(p, roster);
    try { cache.put(ck, JSON.stringify(out), 300); } catch (e) { /* too big to cache */ }
  }
  out.self = self;
  out.full = full;
  try { out.start = profStart_(p.name, tok); } catch (e) { out.start = null; }
  if (!full) { delete out.email; if (out.score) delete out.score.bonus; } // their own profile: never dollars
  return out;
}

function buildProfile_(p, roster) {
  const today = dateKey_(new Date());
  const from = dateKey_(addDays_(new Date(), -PROFILE_DAYS_BACK));
  const ahead = dateKey_(addDays_(new Date(), 7));
  const acct = profAccount_(p);
  const out = {
    name: p.name, team: p.team || '', active: p.active !== false, position: acct ? acct.role : 'Crew',
    phone: acct && acct.phone ? fmtPhone_(acct.phone) : '', tel: acct && acct.phone ? acct.phone : '',
    email: (acct && acct.email) || p.email || '', hbName: p.hbName || '', lastSeen: acct && acct.last ? fmtWhen_(new Date(acct.last)) : '',
    builtAt: Utilities.formatDate(new Date(), tz_(), 'h:mm a'),
  };

  // This month's score and rank (the same numbers as the Scores tab).
  try {
    let d = cachedScoreboard_();
    if (!scoresFresh_(d)) d = buildScoreboard_();
    const me = (d.people || []).filter(function (x) { return x.name === p.name; })[0];
    const ranked = (d.people || []).filter(function (x) { return x.ranked; }).length;
    if (me) {
      out.score = { score: me.score, rank: me.rank, ranked: me.ranked, of: ranked, days: me.days, bonus: me.bonus || 0, month: d.month, minDays: d.minDays,
        attention: me.attention || [], week: me.week || null,
        metrics: ((me.detail && me.detail.metrics) || []).filter(function (m) { return m.of; }).map(function (m) { return { label: m.label, earned: m.earned, max: m.max, done: m.done, of: m.of }; }) };
    } else out.score = { score: null, month: d.month, minDays: d.minDays };
  } catch (e) { out.score = null; }

  // On-time clock-ins (Attendance tab, filled from Homebase).
  const att = [];
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function (r) {
        if (String(r[2]) !== p.name) return;
        const dk = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
        if (!dk || dk < from || dk > today) return;
        const st = r[8] === true ? 'Excused' : String(r[7] || '');
        const t = function (v) { const w = repWhen_(v, dk); return w ? w.text : ''; };
        att.push({ dateKey: dk, label: niceDate_(dk), expected: t(r[4]), clockIn: t(r[5]), late: Number(r[6]) || 0, status: st });
      });
    }
  } catch (e) { /* no attendance yet */ }
  att.sort(function (a, b) { return a.dateKey < b.dateKey ? -1 : a.dateKey > b.dateKey ? 1 : 0; });
  const counted = att.filter(function (a) { return attCounts_(a.status) && a.status !== 'Excused'; });
  const sum = function (list) {
    const o = { days: list.length, on: 0, grace: 0, late: 0, missed: 0, rate: null };
    list.forEach(function (a) { if (a.status === ATT_STATUS.ON) o.on++; else if (a.status === ATT_STATUS.GRACE) o.grace++; else if (a.status === ATT_STATUS.LATE) o.late++; else if (a.status === ATT_STATUS.MISSED) o.missed++; });
    if (o.days) o.rate = Math.round(o.on / o.days * 1000) / 10;
    return o;
  };
  const d30 = dateKey_(addDays_(new Date(), -30));
  out.onTime = { last30: sum(counted.filter(function (a) { return a.dateKey >= d30; })), last90: sum(counted), recent: att.slice(-12).reverse() };
  const streak = function (list, good) {
    let cur = 0, best = 0, run = 0;
    list.forEach(function (x) { if (good(x)) { run++; if (run > best) best = run; } else run = 0; });
    cur = run;
    return { cur: cur, best: best };
  };
  const onStreak = streak(counted, function (a) { return a.status === ATT_STATUS.ON; });

  // Jobs: the last 90 days and the next 7, from the schedule.
  const sched = readSchedule_(from, ahead);
  let reps = {};
  try {
    readReportsFull_(from).forEach(function (o) { reps[String(o['Visit Key'])] = o; });
  } catch (e) { reps = {}; }
  const jobs = [], upcoming = [];
  const daysWorked = {};
  const monthStart = today.slice(0, 8) + '01';
  Object.keys(sched).sort().forEach(function (dk) {
    if (dk < from || dk > ahead) return;
    sched[dk].vehicles.forEach(function (v) {
      let mem = [];
      try { mem = parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }); } catch (e) { mem = []; }
      if (mem.indexOf(p.name) === -1) return;
      const list = v.jobs.filter(function (j) { return !isExcluded_(j); });
      if (!list.length) return;
      const others = mem.filter(function (n) { return n !== p.name; });
      if (dk > today) {
        const first = list[0];
        upcoming.push({ dateKey: dk, label: niceDate_(dk), vehicle: v.vehicle, start: first.empTime || '', jobs: list.length, first: first.jobName || '', with: others.join(', '),
          team: (function () { try { return teamFor_(v.vehicle, v.crewText, roster); } catch (e) { return ''; } })() });
        return;
      }
      daysWorked[dk] = true;
      list.forEach(function (j) {
        let key = j.key;
        try { key = repKey_(j); } catch (e) { key = j.key; }
        const o = reps[key] || reps[j.key] || null;
        const flags = [];
        if (o) {
          const oc = String(o['Outcome'] || '');
          if (String(o['Status']) !== 'Completed') flags.push('Not done');
          if (oc.indexOf('Runback') !== -1) flags.push('Runback');
          if (oc.indexOf('Delay') !== -1) flags.push('Delay');
          if (oc.indexOf('Damage') !== -1 || String(o['Damage Type'] || '')) flags.push('Damage');
        }
        jobs.push({ dateKey: dk, label: niceDate_(dk), vehicle: v.vehicle, job: j.jobName || '', contract: String(j.contract || ''), kind: eventKind_(j.delPu),
          key: o ? String(o['Visit Key']) : key, reported: !!o, sentBy: o ? String(o['Submitted By'] || '') : '', flags: flags, with: others.join(', ') });
      });
    });
  });
  const reported = jobs.filter(function (j) { return j.reported; });
  const cleanStreak = streak(reported, function (j) { return !j.flags.length; });
  out.streaks = {
    onTime: onStreak,
    clean: cleanStreak,
    days: Object.keys(daysWorked).filter(function (k) { return k >= monthStart; }).length,
    jobs: jobs.filter(function (j) { return j.dateKey >= monthStart; }).length,
  };
  out.recentJobs = jobs.slice(-12).reverse();
  out.upcoming = upcoming;
  out.totals = { jobs: jobs.length, flagged: jobs.filter(function (j) { return j.flags.length; }).length, days: Object.keys(daysWorked).length, since: niceDate_(from) };
  return out;
}

/* ---------- Start times on the profile ---------- */
/*
 * A person's start times, the way the app works them out (startTimeFor_ in 12 On time and Homebase.gs): a one-day
 * time for them wins, then a one-day time for everyone, then their usual days, then the company default. Changing a
 * day here writes the same Start Times tab Settings uses; people on a truck in the next 3 days get the usual schedule
 * text (25 Schedule texts.gs) when their time changes.
 */
function profStart_(name, tok) {
  const today = dateKey_(new Date());
  const rows = stRows_();
  const rules = readStartTimes_();
  const defMin = parseClockMin_(CONFIG.DEFAULT_START_TIME);
  const mine = rows.filter(function (r) { return r.person === name && r.min != null; });
  const usual = mine.filter(function (r) { return !r.dateKey && (r.every || r.dows); }).map(function (r) {
    return { row: r.row, dows: r.every ? [0, 1, 2, 3, 4, 5, 6] : r.dows.slice().sort(), days: stDaysLabel_(r), time: r.time, min: r.min };
  });
  const end = dateKey_(addDays_(new Date(), 7));
  const trucks = {};
  try {
    const roster = readRoster_();
    const sched = readSchedule_(today, end);
    Object.keys(sched).forEach(function (dk) {
      sched[dk].vehicles.forEach(function (v) {
        let mem = [];
        try { mem = parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }); } catch (e) { mem = []; }
        if (mem.indexOf(name) !== -1 && v.jobs.some(function (j) { return !isExcluded_(j); })) (trucks[dk] = trucks[dk] || []).push(v.vehicle);
      });
    });
  } catch (e) { /* schedule unavailable */ }
  const days = [];
  for (let i = 0; i <= 7; i++) {
    const dk = dateKey_(addDays_(new Date(), i));
    const dow = keyToDate_(dk).getDay();
    const min = startTimeFor_(rules, dk, name);
    const own = mine.filter(function (r) { return r.dateKey === dk; })[0];
    const all = rows.filter(function (r) { return r.dateKey === dk && !r.person && r.min != null; })[0];
    const reg = usual.filter(function (u) { return u.dows.indexOf(dow) !== -1; })[0];
    const source = own ? 'day' : all ? 'everyone' : reg ? 'usual' : 'default';
    days.push({ dateKey: dk, label: niceDate_(dk), dow: dow, time: minLabel_(min), min: min, source: source, row: own ? own.row : 0, trucks: trucks[dk] || [] });
  }
  return { def: minLabel_(defMin), defMin: defMin, usual: usual, days: days, canEdit: !!tok && can_(tok, 'starttimes') };
}
function startEditor_(tok) {
  const role = roleOfTok_(tok);
  if (!(isOwnerPin_(tok) || (role && canRole_(role, 'starttimes')))) throw new Error('MANAGER');
  return CURRENT_USER_ || role || 'Owner';
}
/** Sets one person's start time: one day (p.kind 'day', p.date) or their usual days (p.kind 'regular', p.dows, p.row to change one). */
function setPersonStart(tok, p) {
  startEditor_(tok);
  p = p || {};
  const roster = readRoster_();
  const who = profPerson_(p.person, roster);
  if (!who) return { ok: false, message: 'That person isn’t on the Crew Roster.' };
  if (p.kind === 'day' && String(p.date || '') < dateKey_(new Date())) return { ok: false, message: 'Pick today or a later day.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let r;
  try { r = stApply_({ row: p.kind === 'regular' ? Number(p.row) || 0 : 0, kind: p.kind === 'regular' ? 'regular' : 'day', person: who.name, dows: p.dows, date: p.date, time: p.time, note: '' }); } finally { lock.releaseLock(); }
  if (!r.ok) return r;
  stAfterChange_(r.what);
  try { CacheService.getScriptCache().remove('prof1_' + who.name.toLowerCase().replace(/[^a-z0-9]/g, '_').slice(0, 60)); } catch (e) { /* fine */ }
  return { ok: true, start: profStart_(who.name, tok), message: r.message };
}
/** Undoes one: a one-day time (p.kind 'day', p.date) goes back to their usual time; a usual-days row (p.row) is removed. */
function clearPersonStart(tok, p) {
  startEditor_(tok);
  p = p || {};
  const who = profPerson_(p.person, readRoster_());
  if (!who) return { ok: false, message: 'That person isn’t on the Crew Roster.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let what = '';
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.START_TIMES_TAB);
    const rows = stRows_().filter(function (r) {
      if (r.person !== who.name) return false;
      return p.kind === 'day' ? r.dateKey === String(p.date || '') : (!r.dateKey && r.row === Number(p.row));
    }).sort(function (a, b) { return b.row - a.row; });
    if (!sh || !rows.length) return { ok: true, same: true, start: profStart_(who.name, tok), message: 'Nothing to change.' };
    rows.forEach(function (r) { sh.deleteRow(r.row); });
    what = who.name + ': ' + (p.kind === 'day' ? niceDate_(p.date) + ' back to the usual time' : 'removed ' + stDaysLabel_(rows[0]) + ' at ' + rows[0].time);
  } finally { lock.releaseLock(); }
  stAfterChange_(what);
  return { ok: true, start: profStart_(who.name, tok), message: p.kind === 'day' ? 'Back to the usual time.' : 'Usual time removed.' };
}
