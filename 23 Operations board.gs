/* ============================== Operations board (manager home) ============================== */
/*
 * The live part of the Operations screen: every truck today from load checks to checkout, what needs a manager
 * (damage to decide, checkouts to approve, trucks that left without load checks, missing reports, tomorrow's
 * load checks) and a feed of what just happened. Cached for a minute per data version.
 */
function tailRows_(tab, width, n) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return [];
  const last = sh.getLastRow(), first = Math.max(2, last - n + 1);
  return sh.getRange(first, 1, last - first + 1, Math.min(width, sh.getLastColumn())).getValues();
}
const OPS_DONE = ['Completed', 'Times only'];

function getOpsBoard(mpin) {
  requireCan_(mpin, 'ops');
  return opsBoardFor_(mpin, opsBoardAll_());
}
/** Only the attention items this person can act on. */
function opsBoardFor_(mpin, b) {
  const need = { damage: 'damage', checkouts: 'checkout', reports: 'review', videos: 'review' };
  const out = Object.assign({}, b);
  if (b.queue) out.queue = b.queue.filter(function (q) { return !need[q.key] || can_(mpin, need[q.key]); });
  out.access = accessFor_(mpin);
  return out;
}
function opsBoardAll_() {
  const version = currentVersion_();
  const now = new Date(), todayKey = dateKey_(now);
  const ck = 'opsboard:' + todayKey + ':' + version;
  const cache = CacheService.getScriptCache();
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }

  const t = buildJobs_(0, version);
  let tm = null;
  try { tm = buildJobs_(1, version); } catch (e) { tm = null; }
  const colors = t.truckColors || {};
  // "verified" here means Ready: Loaded and Verified, or just Loaded on a weekend (no manager needed then).
  const lcCount = function (v, dk) {
    const need = v.jobs.filter(function (j) { return j.lc; });
    const wk = lcWeekend_(dk);
    return { need: need.length, loaded: need.filter(function (j) { return j.lc.loaded; }).length, verified: need.filter(function (j) { return j.lc.loaded && (j.lc.verified || wk); }).length, weekend: wk };
  };
  const trucks = t.vehicles.filter(function (v) { return v.jobs.length; }).map(function (v) {
    const lc = lcCount(v, t.dateKey);
    const tr = v.truck || {};
    return {
      vehicle: v.vehicle, team: v.team, color: colors[v.vehicle] || '', crew: v.crewNames && v.crewNames.length ? v.crewNames.join(', ') : v.crewText, names: v.crewNames || [],
      lc: lc, started: tr.timeOut || '', ended: tr.timeIn || '',
      leftWithout: !!tr.timeOut && lc.need > 0 && lc.verified < lc.need,
      jobs: v.jobs.map(function (j) { return OPS_DONE.indexOf(j.status) !== -1 ? 'done' : j.status === 'Not Completed' ? 'notdone' : j.site && j.site.arrive && !j.site.leave ? 'onsite' : 'pending'; }),
      checkout: v.checkout ? v.checkout.status : '', checkoutBy: v.checkout ? (v.checkout.reviewedBy || v.checkout.by) : '',
      uniform: tr.uniform || '',
    };
  });

  let tomorrow = null;
  if (tm && tm.vehicles) {
    const tv = tm.vehicles.filter(function (v) { return v.jobs.length; });
    const notReady = tv.filter(function (v) { const c = lcCount(v, tm.dateKey); return c.need && c.verified < c.need; });
    tomorrow = { label: tm.label, trucks: tv.length, ready: tv.length - notReady.length,
      missing: notReady.reduce(function (s, v) { const c = lcCount(v, tm.dateKey); return s + (c.need - c.verified); }, 0), notReady: notReady.map(function (v) { return v.vehicle; }) };
  }

  // What needs a manager
  const queue = [];
  try {
    const open = dmgRows_().filter(function (o) { return o['Status'] === DMG_OPEN; })
      .sort(function (a, b) { return (a['Due By'] || 0) - (b['Due By'] || 0); });
    if (open.length) {
      const o = open[0], h = o['Due By'] instanceof Date ? Math.round((o['Due By'] - now) / 3600000) : null;
      queue.push({ key: 'damage', act: 'mgrdamage', count: open.length, level: h != null && h <= 12 ? 'bad' : 'warn', title: 'Damage to decide',
        sub: 'Oldest: ' + o['Job'] + ' #' + String(o['Contract #']).replace(/^'/, '') + (h != null ? ' · ' + (h > 0 ? h + ' hr left' : 'due now') : '') });
    }
  } catch (e) { /* no tab yet */ }
  try {
    const since = dateKey_(addDays_(now, -14));
    const wait = coRows_().filter(function (o) { return o['Status'] === 'Waiting for approval' && o.dk >= since; });
    if (wait.length) queue.push({ key: 'checkouts', act: 'mgrcheckouts', count: wait.length, level: 'warn', title: 'Checkouts to approve',
      sub: wait.slice(0, 3).map(function (o) { return o['Truck'] + (o['After Hours'] === 'Yes' ? ' (after hours)' : ''); }).join(' · ') });
  } catch (e) { /* no tab yet */ }
  const left = trucks.filter(function (x) { return x.leftWithout; });
  if (left.length) queue.push({ key: 'left', act: 'opstruck', count: left.length, level: 'bad', title: 'Left without load checks',
    sub: left.map(function (x) { return x.vehicle + ' · ' + (x.lc.need - x.lc.verified) + ' of ' + x.lc.need + ' not verified'; }).join(' · ') });
  // Reports missing: past days in the last week, plus today's trucks that already ended their day.
  try {
    const from = dateKey_(addDays_(now, -7));
    const sched = readSchedule_(from, todayKey);
    const st = reportStatusByKey_(from);
    let missing = 0, worst = '';
    Object.keys(sched).filter(function (k) { return k >= from && k < todayKey; }).forEach(function (k) {
      sched[k].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (!isExcluded_(j) && !st[repKey_(j)]) { missing++; worst = worst || niceDate_(k); } }); });
    });
    if (missing) queue.push({ key: 'reports', act: 'review', count: missing, level: 'neutral', title: 'Job reports missing', sub: 'Last 7 days · oldest ' + worst });
  } catch (e) { /* skip */ }
  try {
    const vm = videosMissing_(dateKey_(addDays_(now, -7)), dateKey_(addDays_(now, -1)));
    if (vm.count) queue.push({ key: 'videos', act: 'review', count: vm.count, level: 'neutral', title: 'Walkthrough videos missing', sub: 'Deliveries and pickups in the last 7 days · oldest ' + vm.worst });
  } catch (e) { /* skip */ }
  const wt = openTaskCount_();
  if (wt) queue.push({ key: 'tasks', act: 'tasks', count: wt, level: 'neutral', title: 'Warehouse tasks open', sub: 'Crew back early can take these' });
  if (tomorrow && tomorrow.missing) queue.push({ key: 'tomorrow', act: 'opstomorrow', count: tomorrow.missing, level: 'neutral', title: 'Load checks for tomorrow',
    sub: tomorrow.notReady.length + ' of ' + tomorrow.trucks + ' trucks not Ready yet' });

  // Live activity
  const feed = [];
  const push = function (when, who, what) { if (when instanceof Date && !isNaN(when)) feed.push({ t: when.getTime(), who: String(who || ''), what: what }); };
  try {
    tailRows_(CONFIG.REPORTS_TAB || 'Job Reports', 17, 25).forEach(function (r) {
      push(r[0], r[8], 'sent the report for ' + r[4] + (r[9] && r[9] !== 'Completed' ? ' (' + r[9] + ')' : '') + (/Damaged/.test(r[16]) ? ', damage noted' : /Runback/.test(r[16]) ? ', runback' : ''));
    });
  } catch (e) { /* none */ }
  try { tailRows_(LC_TAB, LC_HEADERS.length, 25).forEach(function (r) { if (r[10] !== 'Removed') push(r[0], r[7], 'checked ' + r[6] + ' on ' + r[4]); }); } catch (e) { /* none */ }
  try { tailRows_(CO_TAB, CO_HEADERS.length, 15).forEach(function (r) { push(r[4], r[3], 'checked out ' + r[2] + (r[5] === 'Yes' ? ' (after hours)' : '')); if (r[17]) push(r[17], r[16], (r[15] === 'Approved' ? 'approved ' : 'sent back ') + r[2] + '’s checkout'); }); } catch (e) { /* none */ }
  try { tailRows_(RB_TAB, RB_HEADERS.length, 10).forEach(function (r) { push(r[18], r[15], 'reported a runback: ' + (r[12] || 'department not set') + (r[13] ? ', ' + String(r[13]).slice(0, 40) : '')); }); } catch (e) { /* none */ }
  try { tailRows_(DMG_TAB, DMG_HEADERS.length, 15).forEach(function (r) { if (r[19] instanceof Date) push(r[19], r[18], 'decided ' + r[17] + ' on #' + String(r[4]).replace(/^'/, '')); }); } catch (e) { /* none */ }
  feed.sort(function (a, b) { return b.t - a.t; });

  const out = {
    builtAt: Utilities.formatDate(now, tz_(), 'h:mm a'), label: t.label, dateKey: t.dateKey,
    trucks: trucks, tomorrow: tomorrow, queue: queue,
    summary: { trucks: trucks.length, ready: trucks.filter(function (x) { return !x.lc.need || x.lc.verified === x.lc.need; }).length,
      jobs: trucks.reduce(function (s, x) { return s + x.jobs.length; }, 0), done: trucks.reduce(function (s, x) { return s + x.jobs.filter(function (j) { return j === 'done'; }).length; }, 0) },
    feed: feed.slice(0, 10).map(function (f) { return { t: Utilities.formatDate(new Date(f.t), tz_(), dateKey_(new Date(f.t)) === todayKey ? 'h:mm a' : 'EEE h:mm a'), who: f.who, what: f.what }; }),
  };
  try { cache.put(ck, JSON.stringify(out), 60); } catch (e) { /* fine */ }
  return out;
}
