/* ============================== Web app ============================== */

function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  t.mgrHash = managerHash_();
  return t.evaluate()
    // The Tentwell Crew home-screen app shows this page inside its own full-screen frame, so it must be allowed to.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setTitle('Tentwell Event Rentals')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/**
 * A short fingerprint of the app's page code, so an open phone can tell a newer version was put live since it
 * opened and ask to be reopened. Cached for 2 minutes (worked out from the page files, not by hand).
 */
function getAppBuild(pin) {
  checkPin_(pin);
  const c = CacheService.getScriptCache();
  const hit = c.get('appbuild');
  if (hit) return hit;
  const idx = HtmlService.createTemplateFromFile('Index').getRawContent();
  const names = ['Index'].concat((idx.match(/include_\('(\w+)'\)/g) || []).map(function (m) { return m.replace(/^include_\('|'\)$/g, ''); }));
  if (names.indexOf('Manager') === -1) names.push('Manager');
  const all = names.map(function (n) { try { return HtmlService.createTemplateFromFile(n).getRawContent(); } catch (e) { return ''; } }).join('\n');
  const b = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, all, Utilities.Charset.UTF_8)).slice(0, 10);
  c.put('appbuild', b, 120);
  return b;
}

/** Pastes one of the app's code files into the page (Index.html lists them in order). */
function include_(name) { return HtmlService.createTemplateFromFile(name).getRawContent(); }

/** A short fingerprint of the manager screens' code, so phones know when their saved copy is out of date. */
function managerHash_() {
  const raw = include_('Manager');
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw)).slice(0, 12);
}

/** The manager screens' code, sent only to phones that have the manager PIN. */
function getManagerCode(mpin) {
  if (String(mpin || '').indexOf('A.') === 0) requireRole_(mpin, 'Lead'); else checkManager_(mpin);
  return { v: managerHash_(), code: include_('Manager') };
}

/*
 * Signing in: once personal clock-in PINs are set up (Crew Roster > Clock-in PIN), each person signs in
 * with their own PIN and the phone gets a pass for the day (until 4 AM). Everything they send is then
 * tied to their name automatically. Before any personal PIN is set, the shared CREW_PIN still works.
 */
let CURRENT_USER_ = '';
function checkPin_(pin) {
  if (String(pin || '').indexOf('A.') === 0) {
    const a = acctFromToken_(pin);
    if (a) { CURRENT_ACCT_ = a; CURRENT_USER_ = a.name; return; }
    throw new Error('PIN');
  }
  if (accountsOn_()) throw new Error('PIN'); // shared PINs stop working once everyone has an account
  const who = userFromToken_(pin);
  if (who) { CURRENT_USER_ = who; return; }
  if (!crewPinsOn_() && String(pin) === String(CONFIG.CREW_PIN)) { CURRENT_USER_ = ''; return; }
  throw new Error('PIN');
}
function tokenSecret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('TOKEN_SECRET', s); }
  return s;
}
function sign_(text) {
  return Utilities.computeHmacSha256Signature(text, tokenSecret_()).map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
function makeToken_(name) {
  const now = new Date();
  const exp = new Date(now.getFullYear(), now.getMonth(), now.getDate() + (now.getHours() < 4 ? 0 : 1), 4, 0, 0);
  const body = Utilities.base64EncodeWebSafe(JSON.stringify({ n: name, e: exp.getTime() }), Utilities.Charset.UTF_8);
  return 'T.' + body + '.' + sign_(body);
}
function userFromToken_(tok) {
  const parts = String(tok || '').split('.');
  if (parts.length !== 3 || parts[0] !== 'T' || sign_(parts[1]) !== parts[2]) return '';
  try {
    const o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[1])).getDataAsString());
    return o.e > Date.now() ? o.n : '';
  } catch (e) { return ''; }
}
function signInMode() { return { personal: crewPinsOn_(), accounts: accountsOn_() }; }

/** Sign-in from the phone. Personal clock-in PIN (or the manager PIN), else the shared crew PIN before setup. */
function signIn(pin, device) {
  pin = String(pin || '').trim();
  const cache = CacheService.getScriptCache();
  const fk = 'signfail:' + String(device || 'x').slice(0, 40);
  const fails = Number(cache.get(fk) || 0);
  if (fails >= 5) return { ok: false, message: 'Too many wrong PINs on this phone. Wait 15 minutes, or ask the office.' };
  if (!crewPinsOn_()) {
    if (pin === String(CONFIG.CREW_PIN)) return { ok: true, token: pin, name: '' };
  } else {
    const who = crewPins_()[pinHash_(pin)] || (CONFIG.MANAGER_PIN && pin === String(CONFIG.MANAGER_PIN) ? 'Manager' : '') || (isOwnerPin_(pin) ? 'Owner' : '');
    if (who) { cache.remove(fk); return { ok: true, token: makeToken_(who), name: who === 'Manager' ? '' : who }; }
  }
  cache.put(fk, String(fails + 1), 900);
  const left = 5 - fails - 1;
  return { ok: false, message: (crewPinsOn_() ? 'That PIN wasn’t recognized. Use the PIN you clock in with.' : 'That PIN didn’t work. Ask the office for the crew PIN.') + (left <= 0 ? ' This phone is locked for 15 minutes.' : left <= 2 ? ' ' + left + (left === 1 ? ' try' : ' tries') + ' left.' : '') };
}

/** Jobs for yesterday (-1), today (0) or tomorrow (+1, view only), grouped by truck / cart. */
/* ============================== Live updates ============================== */
/*
 * A "data version" stamp changes whenever the schedule or crew roster is edited, or a report / time sheet comes in.
 * Phones ask for just this stamp about once a minute (very cheap) and reload only when it changed.
 */
/** "<schedule stamp>.<activity stamp>": phones tell office schedule edits apart from crew activity. */
function currentVersion_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('dataVer2');
  if (hit) return hit;
  const props = PropertiesService.getScriptProperties();
  const v = (props.getProperty('SCHED_VER') || '0') + '.' + (props.getProperty('ACT_VER') || '0');
  cache.put('dataVer2', v, 21600);
  return v;
}

function bumpVersion_(kind, noScores) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(kind === 'activity' ? 'ACT_VER' : 'SCHED_VER', String(Date.now()));
  if (!noScores) props.setProperty('SCORES_DIRTY', '1');
  const cache = CacheService.getScriptCache();
  cache.remove('dataVer2');
  if (kind !== 'activity') cache.remove('calendar');
}

/** Installable edit/change trigger on the spreadsheet: schedule or roster edits bump the version. */
function onScheduleChange(e) {
  try {
    if (e && e.range) {
      const name = e.range.getSheet().getName();
      if (name === CONFIG.GS_PROJECTS_TAB || name === CONFIG.GS_PAYMENTS_TAB) {
        PropertiesService.getScriptProperties().setProperty('GS_UPDATED', new Date().toISOString());
        clearMgrCache_();
        return;
      }
      if (name === SETTINGS_TAB) { CacheService.getScriptCache().remove('settings'); bumpVersion_(); return; }
      if (name === ACCOUNTS_TAB) { onAccountsEdited_(); return; }
      if (name === CONFIG.ATTENDANCE_TAB || name === CONFIG.START_TIMES_TAB || name === 'Score Adjustments') { markScoresDirty_(); return; }
      if (name === CONFIG.ROSTER_TAB) { try { processRosterPins_(); } catch (err) { console.error('PINs: ' + err); } }
      if (name === CONFIG.TRUCKS_TAB) {
        CacheService.getScriptCache().remove('fleet');
        FLEET_MEMO = null;
        try { migrateTruckNames_(); } catch (err) { console.error('Trucks: ' + err); }
        bumpVersion_(); // names and colors show on every screen
        return;
      }
      if (!isScheduleTab_(name) && name !== CONFIG.ROSTER_TAB) return;
    }
    if (e && !e.range && /REMOVE_ROW|INSERT_ROW|OTHER/.test(String(e.changeType || ''))) {
      // Rows deleted or added on the Trucks tab (no range is given for these): re-apply truck names.
      const active = e.source && e.source.getActiveSheet ? e.source.getActiveSheet().getName() : '';
      if (active === CONFIG.TRUCKS_TAB) {
        CacheService.getScriptCache().remove('fleet');
        FLEET_MEMO = null;
        try { migrateTruckNames_(); } catch (err) { console.error('Trucks: ' + err); }
      }
    }
  } catch (err) { /* no range info: count it as a change */ }
  bumpVersion_();
}

function ensureEditTrigger_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('EDIT_TRIGGER') === '1') return;
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'onScheduleChange'; });
  if (!has) {
    const ss = SpreadsheetApp.getActive();
    ScriptApp.newTrigger('onScheduleChange').forSpreadsheet(ss).onEdit().create();
    ScriptApp.newTrigger('onScheduleChange').forSpreadsheet(ss).onChange().create();
  }
  props.setProperty('EDIT_TRIGGER', '1');
}

/** The cheap check phones make about once a minute. */
function getVersion(pin) {
  checkPin_(pin);
  try { wtWatch_(); } catch (e) { /* the warehouse sheet check never blocks the update check */ }
  return currentVersion_();
}

/**
 * The Today / Yesterday / Tomorrow screen. Built once per change and shared by every phone: the answer is
 * cached under the day + the data version, and any schedule edit, report, time sheet, tap or manager change
 * bumps the version, so nobody ever gets an out-of-date copy. (Cached up to 10 minutes as a safety net.)
 */
function getJobs(pin, offset, mpin) {
  checkPin_(pin);
  try { ensureEditTrigger_(); } catch (e) { /* trigger setup is retried next time */ }
  try { if (!CacheService.getScriptCache().get('fleetPlan') && !PropertiesService.getScriptProperties().getProperty('FLEET_PLAN_2027')) fleetPlan2027_(); CacheService.getScriptCache().put('fleetPlan', '1', 21600); } catch (e) { console.error('Fleet plan: ' + e); }
  const version = currentVersion_();
  // Back as far as JOBS_PAST_DAYS (the office a year): earlier days are view-only (see buildJobs_).
  const off = Math.max(-pastLimitDays_(), Math.min(calLimitDays_(mpin), Number(offset) || 0));
  const ck = 'jobs:' + dateKey_(new Date()) + ':' + off + ':' + version;
  const hit = getBig_(ck);
  if (hit) { try { return withMe_(JSON.parse(hit)); } catch (e) { /* rebuild */ } }
  const out = buildJobs_(off, version);
  try { out.runbacksOpen = off <= 0 ? openRunbacks_() : []; } catch (e) { out.runbacksOpen = []; }
  try { putBig_(ck, JSON.stringify(out), 600); } catch (e) { /* too big to cache: still fine */ }
  return withMe_(out);
}
/** Adds who the signed-in person is on the schedule (answers are cached for everyone, so this goes on after). */
function withMe_(out) {
  try { out.me = myRosterName_(); } catch (e) { out.me = ''; }
  out.meSigned = !!CURRENT_ACCT_ || !!CURRENT_USER_;
  try { out.psMode = psPickupMode_(psRoleNow_()) ? 'pickup' : 'delivery'; } catch (e) { out.psMode = 'delivery'; }
  try { out.signMode = csMode_(psRoleNow_()); } catch (e) { out.signMode = false; }
  try { out.gsLinks = gsLinksFor_(); } catch (e) { out.gsLinks = false; }
  // Always this server's own version, never one saved in the cache from before an update
  // (that made a freshly updated page think it was out of date for up to 10 minutes).
  return out;
}

/** CacheService holds 100 KB per value; bigger answers are split into pieces. */
function putBig_(key, text, secs) {
  const cache = CacheService.getScriptCache();
  const size = 90000;
  const n = Math.ceil(text.length / size) || 1;
  const parts = {};
  for (let i = 0; i < n; i++) parts[key + '#' + i] = text.slice(i * size, (i + 1) * size);
  parts[key] = 'parts:' + n;
  cache.putAll(parts, secs);
}
function getBig_(key) {
  const cache = CacheService.getScriptCache();
  const head = cache.get(key);
  if (!head || head.indexOf('parts:') !== 0) return null;
  const n = Number(head.slice(6));
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(key + '#' + i);
  const got = cache.getAll(keys);
  let text = '';
  for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return null; text += got[keys[i]]; }
  return text;
}

const JOBS_PAST_DAYS = 90;
function pastLimitDays_() { return CURRENT_ACCT_ && isOffice_(CURRENT_ACCT_.role) ? 365 : JOBS_PAST_DAYS; }
function buildJobs_(off, version) {
  // Yesterday and today take reports and taps; future days and days before yesterday are view-only
  // (late reports for older days go through Fix reports). past = an older day: the list still shows each job's report status.
  const canReport = off <= 0 && off >= -1;
  const past = off < -1;
  const key = dateKey_(addDays_(new Date(), off));
  const day = readSchedule_(key)[key];
  if (!day) return { dateKey: key, label: niceDate_(key), found: false, canReport: canReport, past: past, vehicles: [], version: version };
  const roster = readRoster_();
  const status = reportStatusByKey_(key);
  const log = readTruckLog_(key);
  const stamps = canReport ? stampsForDate_(key) : {};
  const site = canReport ? siteTimesForDate_(key, stamps) : {};
  const lcOn = lcInWindow_(off);
  const lcChecks = lcOn ? readLoadChecks_(key) : {};
  let cos = {};
  if (canReport) { try { cos = readCheckouts_(key); } catch (e) { cos = {}; } }
  let stRules = [];
  try { stRules = readStartTimes_(); } catch (e) { stRules = []; }
  let vids = {};
  if (canReport) { try { vids = readVideos_(key); } catch (e) { vids = {}; } }
  let smc = {};
  try { smc = smCounts_(); } catch (e) { smc = {}; }
  let psProg = {};
  let psProgPU = {};
  if (lcOn) { try { psProg = psDay_(key, day); } catch (e) { psProg = {}; } try { psProgPU = psDay_(key, day, 'Pickup'); } catch (e) { psProgPU = {}; } }
  // Shared jobs: what the other trucks on the same job have done (report sent, photos, on site, report started).
  let dayReps = [];
  try { dayReps = canReport ? readReports_(key).filter(function (r) { return !inactive_(r.status) && r.status; }) : []; } catch (e) { dayReps = []; }
  const starts = canReport ? repStarts_(key) : {};
  const nPhotos = function (s) { return (String(s || '').match(/https?:/g) || []).length; };
  const partnerOf = function (j, veh) {
    const k = dayReps.filter(function (r) { return r.vehicle === veh && String(r.contract).replace(/\D/g, '') === String(j.contract).replace(/\D/g, ''); }).pop();
    const pv = day.vehicles.find(function (x) { return x.vehicle === veh; });
    const pj = pv && pv.jobs.find(function (x) { return String(x.contract) === String(j.contract); });
    const st = pj ? starts[pj.key] : null;
    const out = { vehicle: veh };
    if (k) { out.sent = k.type === 'Times only' ? 'times' : 'full'; out.by = k.by; out.at = String(k.at || '').replace(/^\w+ [\d/]+ /, ''); out.del = nPhotos(k.delPhotos); out.pu = nPhotos(k.puPhotos); out.status = k.status; }
    else if (st) { out.started = st.at; out.by = st.by; }
    const s2 = pj ? site[pj.key] : null;
    if (s2) { out.arrive = s2.arrive; out.leave = s2.leave; }
    return out;
  };
  let pits = {};
  try { pits = off === 0 ? readPits_(key) : (off === -1 ? readPits_(key) : {}); } catch (e) { pits = {}; }
  let csMap = {};
  try { csMap = csDay_(key); } catch (e) { csMap = {}; }
  let psSpare = {};
  try {
    const pu = [];
    day.vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (String(j.delPu || '').toUpperCase() === 'PU' && j.contract) pu.push(j.contract); }); });
    if (pu.length) psSpare = psSpares_(pu);
  } catch (e) { psSpare = {}; }
  const byContract = {};
  day.vehicles.forEach(function (v) { v.jobs.forEach(function (j) { (byContract[j.contract] = byContract[j.contract] || []).push(v.vehicle); }); });
  return {
    dateKey: key,
    label: day.label,
    found: true,
    canReport: canReport,
    past: past,
    pitLong: pitLongMin_(),
    version: version,
    names: roster.filter(function (r) { return r.active; }).map(function (r) { return r.name; }),
    truckColors: fleetColors_(),
    truckFormer: fleetFormer_(),
    loadChecks: lcOn,
    tasksOpen: off === 0 ? openTaskCount_() : 0,
    shopDue: off === 0 ? shopDueCount_() : 0,
    loadCheckBlock: lcOn && lcBlocks_(),
    vehicles: day.vehicles.filter(function (v) { return v.jobs.length || (v.stops && v.stops.length); }).map(function (v) {
      return {
        vehicle: v.vehicle,
        crewText: v.crewText,
        trailer: v.trailer || '',
        crewNames: parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }),
        starts: startsFor_(stRules, key, parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; })),
        team: teamFor_(v.vehicle, v.crewText, roster),
        truck: truckPublic_(log[key + '|' + v.vehicle]),
        pits: pitPublic_(pits[v.vehicle]),
        checkout: coPublic_(cos[key + '|' + v.vehicle]),
        load: truckLoad_(v.jobs),
        jobs: v.jobs.map(function (j) {
          const o = jobPublic_(j, status[repKey_(j)] || 'Pending');
          if (site[j.key]) o.site = { arrive: site[j.key].arrive, leave: site[j.key].leave };
          const ds = stamps[j.key];
          if (ds && ds.delayStart) o.delay = { start: ds.delayStart, end: ds.delayEnd || '' }; // started from the job card
          const others = (byContract[j.contract] || []).filter(function (x) { return x !== v.vehicle; });
          if (others.length) {
            o.alsoOn = others.filter(function (x, i, a) { return a.indexOf(x) === i; });
            if (canReport) o.partners = o.alsoOn.map(function (veh) { return partnerOf(j, veh); });
          }
          if (lcOn && lcNeeds_(j)) o.lc = lcPublic_(lcChecks[j.key]);
          if (lcOn && psProg[j.key]) o.ps = psProg[j.key];
          if (lcOn && psProgPU[j.key]) o.psp = psProgPU[j.key]; // pickups (the pickup way, being tested)
          if (csMap[j.key] && !psIsPU_(j)) o.sign = csMap[j.key];
          if (String(j.delPu || '').toUpperCase() === 'PU' && psSpare[psContract_(j.contract)]) o.spares = psSpare[psContract_(j.contract)];
          if (canReport) { const vd = vidPublic_(j, vids); if (vd) o.video = vd; }
          const nm = smc[mediaContract_(j.contract)];
          if (nm) o.maps = nm;
          return o;
        }),
        stops: (v.stops || []).map(function (s) {
          const o = stopPublic_(s);
          if (site[s.key]) o.site = { arrive: site[s.key].arrive, leave: site[s.key].leave };
          const ds = stamps[s.key];
          if (ds && ds.delayStart) o.delay = { start: ds.delayStart, end: ds.delayEnd || '' };
          return o;
        }),
      };
    }),
  };
}

/* ---------- Calendar: week / month / year ---------- */
const CAL_CREW_DAYS = 28;   // crew can page about 4 weeks ahead (or the Settings look-ahead, if longer)
const CAL_MGR_DAYS = 400;   // managers and owners: the whole schedule
/** How many days ahead this person may look: managers and owners see everything, crew about 4 weeks. Call after checkPin_. */
function calLimitDays_(mpin) {
  if (CURRENT_ACCT_ && isOffice_(CURRENT_ACCT_.role)) return CAL_MGR_DAYS;
  try { if (mpin && checkManager(mpin)) return CAL_MGR_DAYS; } catch (e) { /* not a manager */ }
  return Math.max(CONFIG.LOOKAHEAD_DAYS, CAL_CREW_DAYS);
}
/** One calendar day: the trucks out, their crew, jobs and load. */
function calDay_(d, today, day, roster, rules) {
  const k = dateKey_(d);
  return {
    dateKey: k, offset: Math.round((d - today) / 86400000),
    weekday: Utilities.formatDate(d, tz_(), 'EEE'), dayNum: Utilities.formatDate(d, tz_(), 'd'), month: Utilities.formatDate(d, tz_(), 'MMM'),
    found: !!day,
    vehicles: day ? day.vehicles.filter(function (v) { return v.jobs.length; }).map(function (v) {
      return {
        vehicle: v.vehicle, crewText: v.crewText, team: teamFor_(v.vehicle, v.crewText, roster),
        crewNames: parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; }),
        starts: rules ? startsFor_(rules, k, parseCrew_(v.crewText, roster).members.map(function (m) { return m.name; })) : null,
        jobs: v.jobs.length, load: truckLoad_(v.jobs).size,
        pickups: v.jobs.filter(function (j) { return /PU/.test(j.delPu); }).length,
        // A preview of each job for the calendar: what kind of items, never how many (the pull sheet is for loading).
        list: v.jobs.map(calJobPreview_),
      };
    }) : [],
  };
}
function calJobPreview_(j) {
  const parts = String(j.address || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  const city = parts.length >= 3 ? parts[parts.length - 2] : parts.length === 2 ? parts[1].replace(/\s+[A-Z]{2}\s*\d{5}.*$/, '') : '';
  const load = crewLoad_(j.load);
  return { name: String(j.jobName || '').slice(0, 80), kind: /PU/.test(j.delPu || '') ? 'Pickup' : /DEL/.test(j.delPu || '') ? 'Delivery' : String(j.delPu || ''),
    time: String(j.empTime || '').slice(0, 30), city: city.slice(0, 40), size: load ? load.size : '',
    items: load ? load.groups.map(function (g) { return String(g.name || '').replace(/^\s*\d+\s*[x×]\s*/i, ''); }).slice(0, 8) : [] };
}
/* Someone opened the report form on a shared job: the other trucks see "started the report" (kept 18 hours). */
function repStarts_(dk) { try { return JSON.parse(CacheService.getScriptCache().get('rstart:' + dk) || '{}'); } catch (e) { return {}; } }
function markReportStarted(pin, key, by) {
  checkPin_(pin);
  const dk = String(key || '').split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false };
  const job = findJob_(key);
  if (!job) return { ok: false };
  const m = repStarts_(dk);
  if (m[key]) return { ok: true };
  m[key] = { veh: job.vehicle, by: CURRENT_USER_ || String(by || '').slice(0, 40), at: Utilities.formatDate(new Date(), tz_(), 'h:mm a') };
  try { CacheService.getScriptCache().put('rstart:' + dk, JSON.stringify(m), 64800); } catch (e) { return { ok: false }; }
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  return { ok: true };
}
/**
 * Days from fromKey to toKey (at most 62), for the Week and Month views. Crew are held to about 4 weeks ahead;
 * managers and owners can page through the whole schedule. Cached per range and data version.
 */
function getCalendarRange(pin, fromKey, toKey, mpin) {
  checkPin_(pin);
  const todayKey = dateKey_(new Date()), today = keyToDate_(todayKey);
  const limit = calLimitDays_(mpin);
  const maxKey = dateKey_(addDays_(today, limit));
  const minKey = dateKey_(addDays_(today, limit >= CAL_MGR_DAYS ? -400 : -40));
  const ok = function (k) { return /^\d{4}-\d{2}-\d{2}$/.test(String(k || '')); };
  let from = ok(fromKey) ? String(fromKey) : todayKey, to = ok(toKey) ? String(toKey) : dateKey_(addDays_(today, 6));
  if (from < minKey) from = minKey;
  if (to > maxKey) to = maxKey;
  if (dateKey_(addDays_(keyToDate_(from), 61)) < to) to = dateKey_(addDays_(keyToDate_(from), 61));
  const version = currentVersion_();
  const ck = 'calr:' + todayKey + ':' + from + ':' + to + ':' + version;
  const cache = CacheService.getScriptCache();
  const hit = getBig_(ck);
  if (hit) { try { return withMe_(JSON.parse(hit)); } catch (e) { /* rebuild */ } }
  const roster = readRoster_();
  const days = [];
  if (from <= to) {
    const sched = readSchedule_(from, to);
    let rules = [];
    try { rules = readStartTimes_(); } catch (e) { rules = []; }
    for (let d = keyToDate_(from); dateKey_(d) <= to; d = addDays_(d, 1)) days.push(calDay_(d, today, sched[dateKey_(d)], roster, rules));
  }
  const out = { version: version, truckColors: fleetColors_(), todayKey: todayKey, maxKey: maxKey, minKey: minKey, full: limit >= CAL_MGR_DAYS, defStart: minLabel_(parseClockMin_(CONFIG.DEFAULT_START_TIME)),
    names: roster.filter(function (r) { return r.active; }).map(function (r) { return r.name; }), from: from, to: to, days: days };
  try { putBig_(ck, JSON.stringify(out), 300); } catch (e) { /* too big to cache */ }
  return withMe_(out);
}
/** Year view (managers and owners): how many trucks and jobs each day of the year. Cached 10 minutes per data version. */
function getCalendarYear(pin, year, mpin) {
  checkPin_(pin);
  if (calLimitDays_(mpin) < CAL_MGR_DAYS) throw new Error('MANAGER');
  const y = Math.max(2000, Math.min(2100, Number(year) || new Date().getFullYear()));
  const version = currentVersion_();
  const ck = 'caly:' + y + ':' + version;
  const cache = CacheService.getScriptCache();
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const sched = readSchedule_(y + '-01-01', y + '-12-31');
  const days = {};
  Object.keys(sched).forEach(function (k) {
    if (k.slice(0, 4) !== String(y)) return;
    const v = sched[k].vehicles.filter(function (x) { return x.jobs.length; });
    if (v.length) days[k] = [v.length, v.reduce(function (n, x) { return n + x.jobs.length; }, 0)];
  });
  const out = { year: y, todayKey: dateKey_(new Date()), days: days, version: version };
  try { cache.put(ck, JSON.stringify(out), 600); } catch (e) { /* too big */ }
  return out;
}

function getJobDetail(pin, key) {
  checkPin_(pin);
  let job = findJob_(key);
  if (!job) return { missing: true };
  if (job.shareKey) { const main = findJob_(job.shareKey); if (main) { job = main; key = main.key; } } // decor line: the shared report is the truck's
  const roster = readRoster_();
  const partners = partnerLines_(job);
  let crew = parseCrew_(job.crewText, roster).members;
  partners.forEach(function (x) { parseCrew_(x.crewText, roster).members.forEach(function (m) { if (crew.indexOf(m) === -1) crew = crew.concat([m]); }); });
  const crewNames = crew.map(function (m) { return m.name; });
  const others = roster.filter(function (p) { return p.active && crewNames.indexOf(p.name) === -1; }).map(function (p) { return p.name; });
  return {
    key: job.key,
    job: {
      dateKey: job.dateKey, contract: job.contract, jobName: job.jobName, vehicle: job.vehicle,
      crewText: job.crewText, team: teamFor_(job.vehicle, job.crewText, roster), delPu: job.delPu,
      address: job.address, notes: job.notes,
      flags: job.flags, timing: job.timing, empTime: job.empTime, custArrival: job.custArrival, dayOf: job.dayOf,
    },
    dayLabel: niceDate_(job.dateKey),
    crewNames: crewNames,
    otherNames: others,
    crewCount: crew.length,
    stamps: getStamps_(key),
    status: reportStatusByKey_(job.dateKey)[key] || 'Pending',
    hasTent: hasTent_(job),
    handoff: /PU/.test(job.delPu || '') ? handoffFor_(job) : null,
    shared: sharedJob_(job),
    team: partners.length ? { vehicle: job.vehicle, crew: oneLine_(job.crewText), decor: partners.map(function (x) { return { vehicle: x.vehicle, crew: oneLine_(x.crewText) }; }) } : null,
  };
}
/** The decor lines sharing this truck job's report: [{ vehicle, crewText }]. */
function partnerLines_(job) {
  if (!job || !job.sharedWith || !job.sharedWith.length) return [];
  const day = readSchedule_(job.dateKey)[job.dateKey];
  if (!day) return [];
  return day.vehicles.filter(function (v) { return job.sharedWith.indexOf(v.vehicle) !== -1; }).map(function (v) { return { vehicle: v.vehicle, crewText: v.crewText }; });
}

/*
 * Two or more trucks on the same job the same day (rentals truck + decor truck): one truck sends the Full report
 * (questions and job site photos); the others send "Times only" (who, arrived and left site, notes). Every truck
 * still logs its own time sheet. Returns the other trucks and what each has sent, or null for a one-truck job.
 */
function sharedJob_(job) {
  const day = readSchedule_(job.dateKey)[job.dateKey];
  if (!day) return null;
  const trucks = [];
  const partners = (job.sharedWith || []).concat(job.shareVehicle ? [job.shareVehicle] : []);
  day.vehicles.forEach(function (v) {
    if (v.vehicle === job.vehicle || partners.indexOf(v.vehicle) !== -1) return; // a decor partner shares this report instead
    v.jobs.forEach(function (j) { if (j.contract === job.contract && !j.shareKey && !j.sharedWith && trucks.indexOf(v.vehicle) === -1) trucks.push(v.vehicle); });
  });
  if (!trucks.length) return null;
  const reports = readReports_(job.dateKey).filter(function (r) { return String(r.contract).replace(/^'/, '') === String(job.contract) && !inactive_(r.status); });
  const others = trucks.map(function (t) {
    const r = reports.filter(function (x) { return x.vehicle === t; }).pop();
    const n = function (s) { return (String(s || '').match(/https?:/g) || []).length; };
    return { vehicle: t, sent: r ? (r.type === 'Times only' ? 'times' : 'full') : '', by: r ? r.by : '', at: r ? String(r.at || '').replace(/^\w+ [\d/]+ /, '') : '',
      del: r ? n(r.delPhotos) : 0, pu: r ? n(r.puPhotos) : 0 };
  });
  return { others: others, fullBy: (others.filter(function (o) { return o.sent === 'full'; })[0] || {}).vehicle || '' };
}

/** On-site "Now" tap: records the server time for one delay / runback field. */
function stampTime(pin, key, field) {
  checkPin_(pin);
  // Instant taps: the phone sends { key, field, at, clientId } in the background (maybe a little later, from the outbox).
  let at = '', clientId = '';
  if (key && typeof key === 'object') { field = key.field; at = String(key.at || ''); clientId = String(key.clientId || ''); key = String(key.key || ''); }
  if (STAMP_FIELDS.indexOf(field) === -1) throw new Error('Unknown time field');
  if (clientId && alreadyDone_(clientId)) return String(alreadyDone_(clientId));
  const now = new Date();
  let t = Utilities.formatDate(now, tz_(), 'HH:mm');
  // Use the time the person actually tapped, if it's believable (up to 12 hours ago, or a few minutes fast).
  if (/^\d{2}:\d{2}$/.test(at)) {
    const diff = hmMin_(t) - hmMin_(at);
    if (diff >= -3 && diff <= 720) t = at;
  }
  if (clientId) CacheService.getScriptCache().put('done:' + clientId, t, 21600);
  sheet_(CONFIG.STAMPS_TAB).appendRow([now, key, field, "'" + t]);
  if (SITE_FIELDS.indexOf(field) !== -1) {
    if (getStamps_(key).siteEdit) sheet_(CONFIG.STAMPS_TAB).appendRow([now, key, 'siteEdit', '']);
    // Report already sent (e.g. "Leaving site" tapped after the report): put the live time on it.
    try { patchReportSite_(key, field, t); } catch (e) { console.error('Site patch: ' + e); }
    try { bumpVersion_('activity'); } catch (e) { /* phones refresh a little later */ }
  } else if (field === 'delayStart' || field === 'delayEnd') {
    try { bumpVersion_('activity'); } catch (e) { /* the rest of the crew see it on their next refresh */ }
  }
  return t;
}

/**
 * "Not there yet?": the crew takes back an Arrived tap made by mistake (before Leaving site and before the report),
 * so they can tap Arrived again when they really pull up. The tap stays in Live Stamps with a blank after it.
 */
function undoSiteArrive(pin, key) {
  checkPin_(pin);
  if (!can_(pin, 'siteundo')) return { ok: false, message: 'Only the owner can undo an arrival. Ask them to fix it.' };
  key = String(key || '');
  const dk = key.split('|')[0];
  if (dk !== dateKey_(new Date())) return { ok: false, message: 'Only today’s arrival can be undone here. Ask a manager to fix an earlier day.' };
  const st = getStamps_(key);
  if (!st.siteArrive) return { ok: true, same: true, message: 'There’s no arrival to undo.' };
  if (st.siteLeave) return { ok: false, message: 'You already tapped Leaving site. Ask a manager to fix the times.' };
  if (readReports_(dk).some(function (r) { return r.key === key && !inactive_(r.status); })) return { ok: false, message: 'The report is already sent. Ask a manager to fix the times.' };
  const now = new Date();
  sheet_(CONFIG.STAMPS_TAB).appendRow([now, key, 'siteArrive', '']);
  try { mgrLog_('Arrival undone', dk, key.split('|')[2] || '', '#' + (key.split('|')[1] || ''), 'Arrived ' + clock12_(parse24_(st.siteArrive) || st.siteArrive) + ' taken back by ' + (CURRENT_USER_ || 'the crew')); } catch (e) { /* fine */ }
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  return { ok: true, message: 'Arrival undone. Tap Arrived when you get there.' };
}

function submitReport(pin, p) {
  checkPin_(pin);
  if (p && p.lang === 'es') esToEnFields_(p, ['notes', 'extraLeft', 'runback.items', 'runback.notes', 'runback.clientNote', 'damage.item', 'damage.notes', 'extra.what', 'extra.notes', 'notDoneNote', 'uniformNote']);
  const edit = !!p.managerEdit;
  let after = null; // alerts sent once the lock is released
  { const j0 = findJob_(p.key); if (j0 && j0.shareKey) p.key = j0.shareKey; } // a decor line sends the truck's shared report
  if (edit) requireFixKey_(p.managerEdit.mpin, p.key);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
    if (!edit && !p.submittedBy) p.submittedBy = CURRENT_USER_;
    const sched = findJob_(p.key);
    const partnersCrew = sched ? partnerLines_(sched).map(function (x) { return x.vehicle + ': ' + oneLine_(x.crewText); }) : [];
    const job = sched ? {
      dateKey: sched.dateKey, contract: sched.contract, jobName: sched.jobName, vehicle: sched.vehicle,
      crewText: sched.crewText + (partnersCrew.length ? '\n+ ' + partnersCrew.join('\n+ ') : ''), team: teamFor_(sched.vehicle, sched.crewText, readRoster_()),
      delPu: sched.delPu, address: sched.address,
    } : p.job; // job was moved or deleted after the crew opened it; keep what they saw

    const stamps = getStamps_(p.key);
    const d = p.delay || {};
    const rb = p.runback || {};
    const dm = p.damage || {};
    const ex = p.extra || {};
    const delayVals = { delayStart: d.start, delayEnd: d.end };
    const rbVals = { rbFound: rb.found, rbLeft: rb.left, rbArrived: rb.arrived };
    const site = p.site || {};
    const siteVals = { siteArrive: site.arrive, siteLeave: site.leave };
    const t = clock12_;
    const list = function (a) { return (a || []).join(', '); };

    const row = {
      'Submitted At': new Date(),
      'Job Date': keyToDate_(job.dateKey),
      'Visit Key': p.key,
      'Contract #': "'" + job.contract,
      'Job Name': job.jobName,
      'Vehicle': job.vehicle,
      'Team': job.team,
      'Crew (Schedule)': job.crewText,
      'Submitted By': p.submittedBy,
      'Status': p.status === 'Not Completed' ? 'Not Completed' : 'Completed',
      'Not Completed Reason': p.notCompletedReason || '',
      'Del/PU': job.delPu,
      'Work Done': list(p.workDone),
      'Crew Size': p.crewSize || '',
      'Site Conditions': list(p.conditions),
      'Ran Long': p.ranLong || '',
      'Outcome': list(p.outcome),
      'Delay Start': t(d.start),
      'Delay End': t(d.end),
      'Delay Minutes': minutesBetween_(d.start, d.end),
      'Delay Time Source': timeSource_(['delayStart', 'delayEnd'], delayVals, stamps, p.phoneStamps),
      'Delay Reason': d.reason || '',
      'Delay Caused By': d.causedBy || '',
      'Crew Waiting': d.crewWaiting || '',
      'Client Contact': d.contact || '',
      'Runback Found': t(rb.found),
      'Runback Left Warehouse': t(rb.left),
      'Runback Arrived': t(rb.arrived),
      'Crew Wait for Runback (min)': minutesBetween_(rb.found, rb.arrived),
      'Runback Trip (min)': minutesBetween_(rb.left, rb.arrived),
      'Runback Time Source': timeSource_(['rbFound', 'rbLeft', 'rbArrived'], rbVals, stamps, p.phoneStamps),
      'Runback Reason': rb.reason || '',
      'Runback Department': deptNames_(rb.dept).join(', '),
      'Runback Items': rb.items || '',
      'Runback Run By': rb.runBy || '',
      'Runback Caused By': rb.reason || rb.dept ? rbCauseOf_(rb.cause, rb.dept) : '',
      'Runback Client Note': rbCauseOf_(rb.cause, rb.dept) === 'Client' ? String(rb.clientNote || '').slice(0, 1000) : '',
      'Runback Billable': rbCauseOf_(rb.cause, rb.dept) === 'Client' ? String(rb.bill || 'Sales lead decides') : '',
      'Runback Item Type': (Array.isArray(rb.itemType) ? rb.itemType : String(rb.itemType || '').split(/\s*,\s*/)).filter(function (x) { return RB_ITEM_TYPES.indexOf(x) !== -1; }).join(', '),
      'Damage Item': dm.item || '',
      'Damage Qty': dm.qty || '',
      'Damage Type': dm.type || '',
      'Damage Cause': dm.cause || '',
      'Client Asked for Extra': ex.asked || '',
      'Extra Details': ex.details || '',
      'Photos': '',
      'Notes': p.notes || '',
      'Tent Quality': (p.tentQuality || []).join(', '),
      'Extra Equipment Left': p.extraLeft || '',
      'Note for Pickup Team': p.pickupNote || '',
      'Address': job.address || '',
      'Filled Out At (Phone)': p.savedAt ? new Date(p.savedAt) : '',
      'Photo Skipped Reason': p.photoSkip || '',
      'Client ID': p.clientId || '',
      'Arrived On Site': site.arrive ? "'" + t(site.arrive) : '',
      'Left Site': site.leave ? "'" + t(site.leave) : '',
      'Minutes On Site': minutesBetween_(site.arrive, site.leave),
      'Report Type': p.helper ? 'Times only' : 'Full',
      'Main Report Truck': p.helper ? String(p.mainTruck || '').slice(0, 40) : '',
      'Site Time Source': stamps.siteEdit && (site.arrive || '') === (stamps.siteArrive || '') && (site.leave || '') === (stamps.siteLeave || '')
        ? 'Manager edit' : timeSource_(SITE_FIELDS, siteVals, stamps, p.phoneStamps),
    };
    if (p.photos && p.photos.length) {
      const folder = jobFolder_(job);
      const saved = savePhotos_(p.photos, folder, job.dateKey + ' ' + job.vehicle);
      row['Photos'] = photoUrls_(saved, ['delay', 'damage'], true);
      row['Delivery Photos'] = photoUrls_(saved, ['delivery'], false);
      row['Pickup Photos'] = photoUrls_(saved, ['pickup'], false);
      row['Job Photo Folder'] = folder.getUrl();
    }

    const sh = sheet_(CONFIG.REPORTS_TAB);
    ensureHeaders_(sh, REPORT_HEADERS);
    if (edit) {
      // Manager edit: keep the crew's photos, original phone time and system notes; log what changed.
      const old = readReportsFull_(job.dateKey).filter(function (o) { return String(o['Visit Key']) === p.key; }).pop();
      if (!old) throw new Error('The report to edit was not found. It may have been reset or replaced.');
      // Photos added while editing go with the crew's photos; they never replace them.
      ['Photos', 'Delivery Photos', 'Pickup Photos'].forEach(function (h) {
        const o = String(old[h] || '').trim(), n = String(row[h] || '').trim();
        row[h] = o && n ? o + '\n' + n : (n || o);
      });
      ['Job Photo Folder', 'Filled Out At (Phone)', 'Manager Approved'].forEach(function (h) {
        if (!row[h] && old[h]) row[h] = old[h];
      });
      if (!row['Photo Skipped Reason'] && old['Photo Skipped Reason'] && !(row['Delivery Photos'] || row['Pickup Photos'])) row['Photo Skipped Reason'] = old['Photo Skipped Reason'];
      const sys = String(old['Notes'] || '').split('\n').filter(function (l) { return /^\[.*\]$/.test(l.trim()); });
      const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
      let editor = 'a manager';
      try { const ea = acctFromToken_(p.managerEdit.mpin); if (ea) editor = ea.name + (rankOf_(ea.role) < 3 ? ' (lead)' : ''); } catch (e) { /* shared PIN */ }
      row['Notes'] = [p.notes || ''].concat(sys).concat(['[Edited by ' + editor + ' ' + stamp + ']']).filter(String).join('\n');
      const changes = EDIT_COMPARE.filter(function (h) {
        return String(cmpVal_(old[h])) !== String(cmpVal_(row[h]));
      }).map(function (h) { return h + ': ' + (cmpVal_(old[h]) || '(blank)') + ' → ' + (cmpVal_(row[h]) || '(blank)'); });
      p._changes = changes;
      p._oldBy = String(old['Submitted By'] || '');
    }
    // A resubmission replaces the earlier report for the same job visit.
    const H = headerIndex_();
    readReports_(job.dateKey).forEach(function (r) {
      if (r.key === p.key && !inactive_(r.status)) sh.getRange(r.row, H['Status'] + 1).setValue('Replaced');
    });
    sh.appendRow(REPORT_HEADERS.map(function (h) { return row[h] === undefined ? '' : row[h]; }));
    markDone_(p.clientId);
    if (!edit) { try { writeHandoff_(p.key, Object.assign({ dateKey: job.dateKey }, row)); } catch (e) { console.error('Handoff index: ' + e); forgetHandoff_(); } }
    if (edit) {
      mgrLog_('Edited job report', job.dateKey, job.vehicle, job.jobName + ' #' + job.contract,
        (p._changes.length ? p._changes.join('; ') : 'No changes') + ' (originally sent by ' + (p._oldBy || 'unknown') + ')');
      afterMgrChange_();
    } else bumpVersion_('activity');
    if (!edit) after = { key: p.key, row: row };
    return { ok: true, changes: edit ? p._changes.length : undefined };
  } finally {
    lock.releaseLock();
    if (after) afterReport_(after.key, after.row);
  }
}
/** Damage goes to the sales lead; a runback alerts the office and its department. */
function afterReport_(key, row) {
  try { damageFromReport_(key, row); } catch (e) { console.error('Damage review: ' + e); }
  if (String(row['Outcome'] || '').indexOf('Runback') !== -1) {
    runbackAlert_({ source: 'a job report', jobName: row['Job Name'], contract: String(row['Contract #'] || '').replace(/^'/, ''), vehicle: row['Vehicle'],
      dept: row['Runback Department'], reason: row['Runback Reason'], items: row['Runback Items'], found: row['Runback Found'], left: row['Runback Left Warehouse'],
      arrived: row['Runback Arrived'], wait: row['Crew Wait for Runback (min)'], runBy: row['Runback Run By'], by: row['Submitted By'],
      notes: String(row['Notes'] || '').split('\n').filter(function (l) { return !/^\[.*\]$/.test(l.trim()); }).join('\n').trim(),
      cause: row['Runback Caused By'], clientNote: row['Runback Client Note'], bill: row['Runback Billable'], itemType: row['Runback Item Type'], date: String(key).split('|')[0], fieldReported: true,
      locations: (function () { try { return tapLocText_(key); } catch (e) { return ''; } })() });
  }
}
