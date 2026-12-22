/* ============================== Load checks (job-by-job loading inspections) ============================== */
/*
 * 2027 Operations: every job is checked twice as it is loaded, by two different, identified people:
 *   1. Loaded   — a Lead (truck / loading lead), Manager or Owner, as the job goes on the truck.
 *   2. Verified — a Manager or Owner, before another job blocks access.
 * A truck is "Ready" once every job on it has both (jobs skipped by Settings > "Skip jobs whose notes contain" are left out). Checks can be done the night before (today through
 * two days ahead). Roles come from Manager > Accounts (owners choose who is a Lead or Manager).
 * Saved in the "Load Checks" tab; an undo marks the row Removed (nothing is deleted).
 */
const LC_TAB = 'Load Checks';
const LC_HEADERS = ['Checked At', 'Date', 'Visit Key', 'Truck', 'Job', 'Contract #', 'Step', 'By', 'Role', 'How', 'Status', 'Removed By'];
const LC_STEP_NAME = { loaded: 'Loaded', verified: 'Verified' };
const LC_DAYS_BACK = 0;
const LC_DAYS_AHEAD = 2;

function lcSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), LC_TAB, LC_HEADERS);
  ensureHeaders_(sh, LC_HEADERS);
  return sh;
}
/** Every job gets a load check (deliveries and pickups), except jobs skipped in Settings. */
function lcNeeds_(j) { return !isExcluded_(j); }
/** Settings > "Load checks: block Start day until Ready". */
function lcBlocks_() { return CONFIG.LOAD_CHECK_BLOCK === true || /^(y|yes|true|on)$/i.test(String(CONFIG.LOAD_CHECK_BLOCK || '')); }
/** Days the app shows load checks for, as offsets from today. */
function lcInWindow_(off) { return off >= -LC_DAYS_BACK && off <= LC_DAYS_AHEAD; }

/** { visitKey: { loaded: {by, at, role, how}, verified: {...} } } for one day (removed checks left out). */
function readLoadChecks_(dk) {
  const sh = SpreadsheetApp.getActive().getSheetByName(LC_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, LC_HEADERS.length).getDisplayValues().forEach(function (r) {
    const key = String(r[2]);
    if (key.indexOf(dk + '|') !== 0) return;
    const step = String(r[6]).toLowerCase();
    if (!LC_STEP_NAME[step]) return;
    if (String(r[10]) === 'Removed') return; // undone: the row stays as a record
    const o = out[key] || (out[key] = {});
    o[step] = { by: r[7], role: r[8], how: r[9], at: r[0] };
  });
  return out;
}
function lcPublic_(c) {
  c = c || {};
  const one = function (x) { return x ? { by: x.by, at: x.at ? Utilities.formatDate(new Date(x.at), tz_(), 'h:mm a') : '', day: x.at ? dateKey_(new Date(x.at)) : '', how: x.how } : null; };
  return { loaded: one(c.loaded), verified: one(c.verified) };
}

/**
 * Who is signing, and what they're allowed to sign. Personal sign-in (account) is the strongest;
 * a manager or owner PIN needs a name; a personal clock-in PIN uses that person's role. The shared crew PIN can't sign.
 */
function lcActor_(mpin, name) {
  if (CURRENT_ACCT_) return { name: CURRENT_ACCT_.name, rank: rankOf_(CURRENT_ACCT_.role), role: CURRENT_ACCT_.role, how: 'Signed in' };
  let mgr = false;
  try { mgr = !!(mpin && checkManager(mpin)); } catch (e) { mgr = false; }
  const typed = String(name || '').trim();
  if (mgr) {
    const own = (typeof isOwnerPin_ === 'function' && isOwnerPin_(mpin));
    return { name: CURRENT_USER_ || typed, rank: own ? 4 : 3, role: own ? 'Owner' : 'Manager', how: own ? 'Owner PIN' : 'Manager PIN' };
  }
  const who = CURRENT_USER_;
  if (!who) return { name: '', rank: 0, role: '', how: '', needSignIn: true };
  let role = '';
  try {
    const a = readAccounts_().find(function (x) { return x.name.toLowerCase() === who.toLowerCase() && x.status !== 'Disabled'; });
    if (a) role = a.role;
  } catch (e) { role = ''; }
  return { name: who, rank: rankOf_(role), role: role || 'Crew', how: 'Personal PIN' };
}

/** Find a scheduled job by its key (date|contract|truck). */
function lcJob_(key) {
  const dk = String(key).split('|')[0];
  const day = readSchedule_(dk)[dk];
  if (!day) return null;
  for (let i = 0; i < day.vehicles.length; i++) {
    const j = day.vehicles[i].jobs.find(function (x) { return x.key === key; });
    if (j) return { dk: dk, vehicle: day.vehicles[i].vehicle, job: j };
  }
  return null;
}

/** Sign (or undo) one step of a job's load check. Returns that job's checks. */
function saveLoadCheck(pin, key, step, undo, mpin, name, note) {
  checkPin_(pin);
  step = String(step || '').toLowerCase();
  if (!LC_STEP_NAME[step]) throw new Error('Unknown check.');
  const found = lcJob_(key);
  if (!found) return { ok: false, message: 'This job is no longer on the schedule. Refresh.' };
  const off = Math.round((keyToDate_(found.dk) - keyToDate_(dateKey_(new Date()))) / 86400000);
  if (!lcInWindow_(off)) return { ok: false, message: 'Load checks are for today through two days ahead.' };
  if (!lcNeeds_(found.job)) return { ok: false, message: 'This job is skipped in Settings, so it doesn’t need a load check.' };
  const me = lcActor_(mpin, name);
  if (me.needSignIn) return { ok: false, needManager: true, message: 'Load checks need to show who did them. Sign in with your own account, or use the manager PIN.' };
  if (!me.name) return { ok: false, needName: true, message: 'Pick your name first, so the check shows who did it.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = readLoadChecks_(found.dk)[key] || {};
    const sh = lcSheet_();
    if (undo) {
      const had = cur[step];
      if (!had) return { ok: true, lc: lcPublic_(cur), message: 'Already cleared.' };
      if (had.by.toLowerCase() !== me.name.toLowerCase() && me.rank < 3) return { ok: false, message: 'Only ' + had.by + ' or a manager can undo this check.' };
      if (step === 'loaded' && cur.verified && me.rank < 3) return { ok: false, message: 'It’s already verified. Ask a manager to undo the verification first.' };
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, LC_HEADERS.length).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][2]) === key && String(rows[i][6]).toLowerCase() === step && String(rows[i][10]) !== 'Removed') {
          sh.getRange(i + 2, 11, 1, 2).setValues([['Removed', me.name]]);
          break;
        }
      }
      delete cur[step];
      mgrLog_('Load check undone', found.dk, found.vehicle, found.job.jobName, LC_STEP_NAME[step] + ' (was ' + had.by + ') by ' + me.name);
    } else {
      if (cur[step]) return { ok: true, lc: lcPublic_(cur), message: LC_STEP_NAME[step] + ' was already checked by ' + cur[step].by + '.' };
      if (step === 'loaded' && SALES_ROLES.indexOf(me.role) !== -1) return { ok: false, message: 'Loaded is signed by the truck or loading lead.' };
      if (step === 'loaded' && me.rank < 2) return { ok: false, message: 'The Loaded check is for truck leads, loading leads, managers and owners. Owners can make someone a Lead in Manager > Accounts.' };
      if (step === 'loaded') { let blk = ''; try { blk = psLoadBlock_(found.dk, key, found.job, me.role); } catch (e) { blk = ''; } if (blk) return { ok: false, pullSheet: true, message: blk }; }
      if (step === 'verified') {
        if (me.rank < 3) return { ok: false, needManager: true, message: 'Verifying is for managers and owners.' };
        if (!cur.loaded) return { ok: false, message: 'Check Loaded first. Verifying comes second.' };
        if (cur.loaded.by.toLowerCase() === me.name.toLowerCase()) return { ok: false, message: 'A different person has to verify. ' + me.name + ' already checked Loaded.' };
      }
      const now = new Date();
      const how = me.how + (note ? ' · ' + String(note).slice(0, 120) : '');
      sh.appendRow([now, keyToDate_(found.dk), key, found.vehicle, found.job.jobName, found.job.contract ? "'" + found.job.contract : '', LC_STEP_NAME[step], me.name, me.role, how, 'Active', '']);
      cur[step] = { by: me.name, role: me.role, how: how, at: now };
    }
    bumpVersion_('activity');
    return { ok: true, lc: lcPublic_(cur), message: undo ? 'Check cleared.' : LC_STEP_NAME[step] + ' check saved' };
  } finally { lock.releaseLock(); }
}

/** Weekend days (Sat, Sun): no manager may be around to verify, so a job is Ready once it's Loaded.
 *  A manager can still check Verified; it just isn't required to start the day, and nobody loses points for it. */
function lcWeekend_(dk) { const d = keyToDate_(dk); const w = d ? d.getDay() : -1; return w === 0 || w === 6; }
/** Which jobs on a truck still need checks: [{ job, missing: 'Loaded' | 'Verified' }]. */
function lcMissing_(dk, vehicle) {
  const day = readSchedule_(dk)[dk];
  const v = day ? day.vehicles.find(function (x) { return x.vehicle === vehicle; }) : null;
  if (!v) return { need: 0, missing: [] };
  const checks = readLoadChecks_(dk);
  const need = v.jobs.filter(lcNeeds_);
  const wk = lcWeekend_(dk);
  return {
    need: need.length,
    missing: need.map(function (j) { const c = checks[j.key] || {}; let items = ''; try { if (psUses_(j)) items = psLine_(dk, j.key, j.contract); } catch (e) { items = ''; } return { job: j.jobName, contract: j.contract, items: items, missing: !c.loaded ? (wk ? 'Loaded' : 'Loaded and Verified') : !c.verified && !wk ? 'Verified' : '' }; })
      .filter(function (x) { return x.missing; }),
  };
}

/** Called when a truck's day is started: if it isn't Ready, the alert list gets an email. */
function lcAlertOnStart_(dk, vehicle, by) {
  try {
    const m = lcMissing_(dk, vehicle);
    if (!m.need || !m.missing.length) return;
    const list = m.missing.map(function (x) { return '<li><b>' + esc_(x.job) + '</b> #' + esc_(String(x.contract || '')) + ' — missing ' + x.missing + (x.items ? ' · pull sheet ' + x.items : '') + '</li>'; }).join('');
    mgrLog_('Truck left without load checks', dk, vehicle, by || '', m.missing.length + ' of ' + m.need + ' jobs not fully checked');
    try { pushLoadCheck_(dk, vehicle, m.missing.length, by); } catch (e) { /* email still goes */ }
    if (!(CONFIG.ALERT_EMAILS || []).length) return;
    MailApp.sendEmail({ to: CONFIG.ALERT_EMAILS.join(','), subject: 'Load check: ' + vehicle + ' started without all checks (' + niceDate_(dk) + ')',
      htmlBody: '<p><b>' + esc_(vehicle) + '</b> started its day' + (by ? ' (' + esc_(by) + ')' : '') + ' with ' + m.missing.length + ' of ' + m.need + ' jobs not fully load-checked:</p><ul>' + list + '</ul><p style="color:#666">From the Tentwell Crew app. Checks are in the Load Checks tab.</p>' });
  } catch (e) { console.error(e); }
}

/** Owner settings in the app (Settings screen, and the Load checks switch on Accounts). Written to the Settings tab. */
const APP_SETTINGS_SECTIONS = [
  { id: 'scoring', title: 'Scoring and bonus', sub: 'Weights, tiers, what counts', keys: ['SCORE_WEIGHTS', 'BONUS_TIERS', 'MIN_DAYS_TO_RANK', 'RUNBACK_CREW_DEPTS', 'FUEL_EXCUSES', 'SET_TIME_GRACE_MIN', 'SET_TIME_MAX_WINDOW_HRS', 'LOAD_CHECKS_FROM', 'CHECKOUT_FROM', 'DEPT_TARGET', 'DEPT_SCORE_START'] },
  { id: 'ops', title: 'Operations rules', sub: 'Load checks, videos, checkout, damage', keys: ['LOAD_CHECK_BLOCK', 'PS_PICKUPS', 'CLIENT_SIGN', 'GS_LINK_NAMES', 'PIT_LONG_MIN', 'WALKTHROUGH_VIDEOS', 'CHECKOUT_AFTER_HOURS', 'DAMAGE_REVIEW_HOURS', 'EXCLUDE_NOTE_PATTERNS', 'LOOKAHEAD_DAYS', 'LOAD_MID', 'LOAD_LARGE'] },
  { id: 'start', title: 'Start times', sub: 'Default and each person’s start time', keys: ['DEFAULT_START_TIME', 'GRACE_MINUTES'] },
  { id: 'alerts', title: 'Alerts and emails', sub: 'Who gets emailed', keys: ['ALERT_EMAILS', 'PUSH_REMIND_HOUR', 'SITEMAP_REMIND_DAYS', 'LABOR_WORDS', 'RB_ALERT_WAREHOUSE', 'RB_ALERT_LEADERSHIP', 'SALES_LEAD_EMAILS', 'DEPT_EMAILS', 'WAREHOUSE_ADDRESS'] },
  { id: 'signin', title: 'Sign-in, PINs and texts', sub: 'Phone sign-in, shared PINs, text messages', keys: ['ACCOUNTS_REQUIRED', 'SMS_CODES', 'SCHEDULE_TEXTS', 'SMS_FROM'] },
  { id: 'access', title: 'Positions and access', sub: 'Who can open which screens', keys: [] },
  { id: 'sync', title: 'Connections', sub: 'Push notifications, Linxup truck GPS, Homebase people', keys: ['HOMEBASE_SYNC_DAYS', 'LIVE_SYNC_FROM_HOUR', 'LIVE_SYNC_TO_HOUR'] },
  { id: 'data', title: 'Data and archive', sub: 'Tracking start, how long data is kept', keys: ['TRACK_START', 'KEEP_STAMPS_DAYS', 'KEEP_REPORTS_MONTHS', 'KEEP_OTHER_MONTHS'] },
];
const APP_SETTING_KEYS = APP_SETTINGS_SECTIONS.reduce(function (a, s) { return a.concat(s.keys); }, []);
function getAppSettings_() { return { loadCheckBlock: lcBlocks_() }; }
function ownerOnly_(tok) { if (!isOwnerPin_(tok)) requireRole_(tok, 'Owner'); }

function getAppSettings(tok) {
  ownerOnly_(tok);
  applySettings_();
  return {
    sections: APP_SETTINGS_SECTIONS.map(function (sec) {
      return { id: sec.id, title: sec.title, sub: sec.sub, rows: sec.keys.map(function (k) {
        const row = SETTINGS_ROWS.find(function (r) { return r.key === k; });
        if (!row) return null;
        return { key: k, label: row.label, type: row.type, note: row.note || '', value: row.type === 'yesno' ? !!(CONFIG[k] === true || /^(y|yes|true|on)$/i.test(String(CONFIG[k]))) : settingToCell_(row, CONFIG[k]) };
      }).filter(Boolean) };
    }),
    weights: scoreMetrics_().map(function (m) { return { name: m.name, label: m.label, points: m.points, hint: m.hint }; }),
    tiers: bonusTiers_(),
    start: startTimesForApp_(),
    pins: sharedPinStatus_(),
  };
}

function saveAppSetting(tok, key, value) {
  ownerOnly_(tok);
  if (APP_SETTING_KEYS.indexOf(key) === -1) throw new Error('That setting can’t be changed from the app.');
  const row = SETTINGS_ROWS.find(function (r) { return r.key === key; });
  let v = row.type === 'yesno' ? (value === true || /^(y|yes|true|on)$/i.test(String(value))) : cellToSetting_(row, value);
  if (v === undefined) throw new Error(row.type === 'time' ? 'Type a time like 7:00 AM.' : 'Type a number.');
  if (key === 'SCORE_WEIGHTS') {
    const total = v.reduce(function (s, x) { const n = Number(String(x).split('=')[1]); return s + (isNaN(n) ? 0 : n); }, 0);
    if (total !== 100) throw new Error('Score weights add up to ' + total + '. They need to add up to 100.');
  }
  if (key === 'BONUS_TIERS' && v.some(function (x) { const m = String(x).split('='); return m.length !== 2 || isNaN(Number(m[0])) || isNaN(Number(String(m[1]).replace(/[$,\s]/g, ''))); })) throw new Error('Write each tier as score=dollars, like 96=150.');
  if ((key === 'LOAD_CHECKS_FROM' || key === 'CHECKOUT_FROM') && !parseDateKey_(String(v))) throw new Error('Type a date like 2026-11-23.');
  if (key === 'TRACK_START' && String(v).trim() && !parseDateKey_(String(v))) throw new Error('Type a date like 2026-11-02, or leave it blank.');
  if (/_HOUR$/.test(key) && (v < 0 || v > 23 || v % 1)) throw new Error('Type an hour from 0 to 23 (13 = 1 PM).');
  if (row.type === 'number' && v < 0) throw new Error('Type a number that isn’t negative.');
  if (key === 'DEPT_TARGET' && (v < 50 || v > 100)) throw new Error('Type a target from 50 to 100.');
  if (key === 'KEEP_REPORTS_MONTHS' && v < 25) throw new Error('Keep reports at least 25 months so the dashboard can compare a year with the one before.');
  if (/EMAILS$/.test(key) && v.some(function (x) { return !/[^@\s]+@[^@\s]+\.[^@\s]+/.test(String(x)); })) throw new Error('Each entry needs an email address' + (key === 'ALERT_EMAILS' ? '.' : ', like Warehouse=warehouse@example.com.'));
  const cell = writeSetting_(row, v);
  if (key === 'SCHEDULE_TEXTS' && v === true) ensureScheduleTextsTrigger_();
  if (key === 'PUSH_REMIND_HOUR') { try { CONFIG.PUSH_REMIND_HOUR = v; if (pushOn_()) ensurePushTrigger_(); } catch (e) { console.error('Push trigger: ' + e); } }
  if (key === 'DEFAULT_START_TIME' || key === 'GRACE_MINUTES' || key === 'DEPT_TARGET' || key === 'TRACK_START') { try { clearMgrCache_(); } catch (e) { /* fine */ } }
  bumpVersion_('activity');
  if (/^(SCORE_WEIGHTS|BONUS_TIERS|MIN_DAYS_TO_RANK|RUNBACK_CREW_DEPTS|LOAD_CHECKS_FROM|CHECKOUT_FROM)$/.test(key)) { try { markScoresDirty_(); } catch (e) { /* next build */ } }
  mgrLog_('Setting changed', dateKey_(new Date()), '', CURRENT_USER_ || 'Owner', row.label + ' = ' + cell);
  return { ok: true, value: row.type === 'yesno' ? v : cell, settings: getAppSettings_(), message: 'Saved' };
}

/** Saves one setting in the Settings tab and applies it now. Returns the cell text. */
function writeSetting_(row, v) {
  setupSettings_();
  const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_TAB);
  const labels = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  const cell = settingToCell_(row, v);
  for (let i = 0; i < labels.length; i++) {
    if (String(labels[i][0]).trim() === row.label) { sh.getRange(i + 2, 2, 1, 1).setNumberFormat('@').setValues([[cell]]); break; }
  }
  CacheService.getScriptCache().remove('settings');
  CONFIG[row.key] = v;
  return cell;
}

/* Shared PINs (crew, manager, owner): set from Settings. They're never shown, only whether each one is set. */
function sharedPinStatus_() {
  const p = PropertiesService.getScriptProperties();
  return { crew: !!p.getProperty('CREW_PIN'), manager: !!p.getProperty('MANAGER_PIN'), owner: !!p.getProperty('OWNER_PIN'), accounts: accountsOn_() };
}
function setSharedPin(tok, which, pin) {
  ownerOnly_(tok);
  const KEYS = { crew: 'CREW_PIN', manager: 'MANAGER_PIN', owner: 'OWNER_PIN' };
  const k = KEYS[which];
  if (!k) throw new Error('Unknown PIN.');
  pin = String(pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) return { ok: false, message: 'Use 4 to 8 digits.' };
  const props = PropertiesService.getScriptProperties();
  const clash = Object.keys(KEYS).some(function (w) { return w !== which && props.getProperty(KEYS[w]) === pin; });
  if (clash) return { ok: false, message: 'That PIN is already used for another one. Pick a different PIN.' };
  props.setProperty(k, pin);
  CONFIG[k] = pin;
  try { clearMgrCache_(); } catch (e) { /* fine */ }
  mgrLog_(which.charAt(0).toUpperCase() + which.slice(1) + ' PIN changed (in the app)', '', '', CURRENT_USER_ || 'Owner', '');
  return { ok: true, pins: sharedPinStatus_(), message: which === 'crew' ? 'Crew PIN changed. Phones using the old one will ask for the new one.' : which === 'manager' ? 'Manager PIN changed.' : 'Owner PIN changed. Use it next time you sign in with the owner PIN.' };
}
