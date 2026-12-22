/* ============================== Set times ============================== */
/*
 * A job has a set time when its Employee Time column holds one time ("10 AM") or a short window ("10 AM - 12 PM",
 * up to Settings > "Longest set-time window", 3 hours by default). A wide window like 8 AM - 6 PM is not a set time.
 * The crew hits it when their Arrived tap (or the arrival on their report) is by the time, or by the end of the
 * window, plus Settings > "Set-time grace (minutes)". Missing one costs the truck's crew "Winning the day" for that
 * day, unless a manager excuses it (stored in the "Set Time Excuses" tab). Operations shows the hit rate by truck and
 * by person, and the latest misses.
 */
const SPEC_EX_TAB = 'Set Time Excuses';
const SPEC_EX_HEADERS = ['Visit Key', 'Date', 'Job', 'Reason', 'Excused By', 'Excused At', 'Status'];

function specGrace_() { const g = Number(CONFIG.SET_TIME_GRACE_MIN); return isNaN(g) ? 10 : Math.max(0, g); }
function specMaxWindow_() { const h = Number(CONFIG.SET_TIME_MAX_WINDOW_HRS); return (isNaN(h) || h <= 0 ? 3 : h) * 60; }

/** "10 AM" -> { by: 600, text }; "10 AM - 12 PM" -> { from: 600, to: 720, by: 720, text }; a wide window or no time -> null. */
function specTime_(empTime) {
  const s = String(empTime || '').replace(/\./g, '').trim();
  if (!s || /tbd|any ?time|flex|call/i.test(s)) return null;
  const re = /(\d{1,2})(?::(\d{2}))?\s*(am|pm|a|p)?\b/gi;
  const times = [];
  let m;
  while ((m = re.exec(s)) && times.length < 3) {
    let h = Number(m[1]);
    const mm = Number(m[2] || 0);
    if (h > 23 || mm > 59) continue;
    const ap = String(m[3] || '').toLowerCase();
    if (ap) h = (h % 12) + (ap[0] === 'p' ? 12 : 0);
    times.push({ min: h * 60 + mm, ap: !!ap });
  }
  if (!times.length || times.length > 2) return null;
  // "10-12" with one AM/PM: the other side follows it.
  if (times.length === 2) {
    if (!times[0].ap && times[1].ap) { let x = times[0].min % 720 + (times[1].min >= 720 ? 720 : 0); if (x > times[1].min) x -= 720; times[0].min = x; }
    let a = times[0].min, b = times[1].min;
    if (b < a) b += 720;
    if (b - a > specMaxWindow_() || b === a) return b === a ? { by: b, text: clock12_(minHm_(b)) } : null;
    return { from: a, to: b, by: b, text: clock12_(minHm_(a)) + ' – ' + clock12_(minHm_(b)) };
  }
  if (!times[0].ap && times[0].min < 6 * 60) times[0].min += 720; // "2" alone is 2 PM
  return { by: times[0].min, text: clock12_(minHm_(times[0].min)) };
}
function minHm_(m) { return String(Math.floor(m / 60) % 24).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'); }
function hmMin_(t) { const p = parse24_(t); if (!p) return null; const a = p.split(':').map(Number); return a[0] * 60 + a[1]; }

/** Hit, missed or unknown for one arrival ("HH:mm"). late = minutes after the time (0 when hit). */
function specResult_(spec, arrive) {
  const a = hmMin_(arrive);
  if (a == null) return { status: 'unknown', late: null };
  const late = a - spec.by;
  if (late <= specGrace_()) return { status: 'hit', late: 0, early: spec.from != null && a < spec.from };
  return { status: 'missed', late: late };
}

/** Excused set times: { visitKey: { reason, by, at } }. */
function specExcuses_() {
  const out = {};
  try {
    sheetRows_(SPEC_EX_TAB, SPEC_EX_HEADERS).forEach(function (o) {
      const k = String(o['Visit Key']).replace(/^'/, '');
      if (!k) return;
      if (String(o['Status']) === 'Removed') delete out[k];
      else out[k] = { reason: String(o['Reason'] || ''), by: String(o['Excused By'] || ''), at: fmtWhen_(o['Excused At']) };
    });
  } catch (e) { /* no tab yet */ }
  return out;
}

/** Arrival ("HH:mm") per visit key: the report's Arrived On Site wins, else the live Arrived tap. */
function specArrivals_(fromKey) {
  const out = {};
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.STAMPS_TAB);
    if (sh && sh.getLastRow() > 1) {
      const last = sh.getLastRow(), first = Math.max(2, last - 6000);
      sh.getRange(first, 1, last - first + 1, 4).getDisplayValues().forEach(function (r) {
        if (r[2] !== 'siteArrive' || String(r[1]).slice(0, 10) < fromKey) return;
        out[r[1]] = parse24_(r[3]) || '';
      });
    }
  } catch (e) { /* no stamps */ }
  try {
    readReportsFull_(fromKey).forEach(function (o) {
      const a = cellTime_(o['Arrived On Site']);
      if (a) out[String(o['Visit Key'])] = a;
    });
  } catch (e) { /* no reports */ }
  return out;
}

/** Set-time results between two days (today counts once the crew has arrived). */
function setTimeStats_(fromKey, toKey) {
  const today = dateKey_(new Date());
  const to = toKey < today ? toKey : today;
  const sched = readSchedule_(fromKey, to);
  const arr = specArrivals_(fromKey);
  const ex = specExcuses_();
  const roster = readRoster_();
  const list = [];
  Object.keys(sched).sort().forEach(function (dk) {
    if (dk < fromKey || dk > to) return;
    sched[dk].vehicles.forEach(function (v) {
      let crew = [];
      try { crew = parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }); } catch (e) { crew = []; }
      v.jobs.forEach(function (j) {
        if (isExcluded_(j)) return;
        const spec = specTime_(j.empTime);
        if (!spec) return;
        const res = specResult_(spec, arr[j.key]);
        if (dk === today && res.status === 'unknown') return; // not there yet
        const e = ex[j.key];
        list.push({ dateKey: dk, label: niceDate_(dk), key: j.key, job: j.jobName || '', contract: String(j.contract || ''), kind: eventKind_(j.delPu), vehicle: v.vehicle, crew: crew,
          set: spec.text, arrived: arr[j.key] ? clock12_(arr[j.key]) : '', late: res.late, early: !!res.early,
          status: e && res.status === 'missed' ? 'excused' : res.status, excuse: e || null });
      });
    });
  });
  const tally = function (rows) {
    const o = { n: 0, hit: 0, missed: 0, excused: 0, unknown: 0, rate: null };
    rows.forEach(function (x) { o[x.status]++; if (x.status !== 'unknown') o.n++; });
    const judged = o.hit + o.missed;
    if (judged) o.rate = Math.round(o.hit / judged * 1000) / 10;
    return o;
  };
  const group = function (keyOf) {
    const g = {};
    list.forEach(function (x) { [].concat(keyOf(x)).forEach(function (k) { if (k) (g[k] = g[k] || []).push(x); }); });
    return Object.keys(g).map(function (k) { return Object.assign({ name: k }, tally(g[k])); })
      .filter(function (r) { return r.hit + r.missed; })
      .sort(function (a, b) { return (a.rate == null ? 101 : a.rate) - (b.rate == null ? 101 : b.rate) || b.missed - a.missed; });
  };
  return Object.assign(tally(list), {
    grace: specGrace_(), maxWindow: specMaxWindow_() / 60,
    byTruck: group(function (x) { return x.vehicle; }),
    byPerson: group(function (x) { return x.crew; }),
    misses: list.filter(function (x) { return x.status === 'missed' || x.status === 'excused' || x.status === 'unknown'; }).reverse().slice(0, 25),
  });
}

/** Operations: excuse a missed set time (it stops costing the crew points), or take the excuse back. */
function excuseSetTime(tok, key, reason, undo) {
  requireCan_(tok, 'scoreadj');
  key = String(key || '');
  const dk = key.split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false, message: 'Unknown job.' };
  reason = String(reason || '').trim().slice(0, 300);
  if (!undo && !reason) return { ok: false, message: 'Type why it’s excused.' };
  const who = CURRENT_USER_ || roleOfTok_(tok) || 'Manager';
  const j = findJob_(key);
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SPEC_EX_TAB, SPEC_EX_HEADERS);
  ensureHeaders_(sh, SPEC_EX_HEADERS);
  sh.appendRow(["'" + key, keyToDate_(dk), j ? (j.jobName || '') + ' #' + j.contract : '', reason, who, new Date(), undo ? 'Removed' : 'Excused']);
  try { PropertiesService.getScriptProperties().setProperty('SCORES_DIRTY', '1'); } catch (e) { /* fine */ }
  try { clearMgrCache_(); } catch (e) { /* fine */ }
  return { ok: true, message: undo ? 'Excuse removed. It counts as missed again.' : 'Excused. It won’t cost the crew points.' };
}
