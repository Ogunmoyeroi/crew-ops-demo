/* ============================== Push notifications (OneSignal) ============================== */
/*
 * Phones that installed the Tentwell Crew home-screen app (your-username.github.io/tentwell-crew) can get push notifications.
 * The home-screen page runs OneSignal's free web-push service; each person turns notifications on once in their
 * Settings, and the page links that phone to their Account ID. The app sends a push by asking OneSignal for
 * "these Account IDs" (OneSignal's external_id), so a phone shared by two people gets whoever is signed in.
 *
 * Owner: App settings > Connections > Push notifications holds the OneSignal App ID and REST API key (Script
 * Properties, never a sheet). Each person can mute runback pushes or missing-step pushes in their own Settings.
 *
 * Who gets what:
 *   Runbacks      the sales lead on the job, the warehouse manager(s) and leadership (the people whose emails are
 *                 in Settings > Runback emails), and anyone whose email is on the alert list.
 *   Missing steps truck leads at the reminder hour (Settings > Push reminder hour): a job report, the end-of-day
 *                 time sheet or the checkout still missing for their truck today. Managers on the alert list: a truck
 *                 that started without load checks, a checkout to approve, and the morning count of what's missing.
 */
const OS_APP_PROP = 'ONESIGNAL_APP_ID';
const OS_KEY_PROP = 'ONESIGNAL_KEY';

function osApp_() { return PropertiesService.getScriptProperties().getProperty(OS_APP_PROP) || ''; }
function osKey_() { return PropertiesService.getScriptProperties().getProperty(OS_KEY_PROP) || ''; }
function pushOn_() { return !!(osApp_() && osKey_()); }
/** What a phone needs to link itself: the OneSignal App ID and this person's Account ID. */
function pushInfo_(a) { const app = osApp_(); return app && a ? { app: app, id: String(a.id) } : null; }

/** Account for a name from the schedule, roster or Goodshuffle ("Jane", "Jane Smith"). */
function acctForName_(name) {
  const k = String(name || '').trim().toLowerCase();
  if (!k) return null;
  const list = readAccounts_().filter(function (a) { return a.status !== 'Off' && a.status !== 'Disabled'; });
  let hit = list.filter(function (a) { return a.name.toLowerCase() === k; })[0];
  if (!hit) { try { const r = rosterName_(name).toLowerCase(); hit = list.filter(function (a) { return rosterName_(a.name).toLowerCase() === r; })[0]; } catch (e) { /* no roster */ } }
  if (!hit) { const first = k.split(/\s+/)[0]; const same = list.filter(function (a) { return a.name.toLowerCase().split(/\s+/)[0] === first; }); if (same.length === 1) hit = same[0]; }
  return hit || null;
}
function acctsForEmails_(emails) {
  const want = [].concat(emails || []).map(function (e) { return String(e).trim().toLowerCase(); }).filter(String);
  return readAccounts_().filter(function (a) { return a.email && want.indexOf(a.email) !== -1; });
}
/** Managers who asked for alerts (their email is in Settings > Alert emails). */
function alertAccts_() { return acctsForEmails_(CONFIG.ALERT_EMAILS || []); }

/**
 * Sends one push. to = accounts (or Account IDs); kind = 'runbacks' | 'steps' (each person can mute a kind).
 * Never throws: push is a bonus on top of the emails.
 */
function push_(to, kind, title, body, tag) {
  try {
    if (!pushOn_()) return 0;
    const ids = [];
    [].concat(to || []).forEach(function (x) {
      const a = typeof x === 'string' ? acctById_(x) : x;
      if (!a || !a.id) return;
      const n = a.notify || {};
      if (kind === 'runbacks' && n.pushRunbacks === false) return;
      if (kind === 'steps' && n.pushSteps === false) return;
      if (ids.indexOf(String(a.id)) === -1) ids.push(String(a.id));
    });
    if (!ids.length) return 0;
    const payload = {
      app_id: osApp_(), target_channel: 'push', include_aliases: { external_id: ids },
      headings: { en: String(title).slice(0, 80) }, contents: { en: String(body).slice(0, 240) },
      url: APP_LINK, web_push_topic: tag ? String(tag).slice(0, 60) : undefined, ttl: 86400,
    };
    const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications?c=push', {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true,
      headers: { Authorization: 'Key ' + osKey_() },
    });
    if (r.getResponseCode() >= 300) console.error('Push ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 300));
    return ids.length;
  } catch (e) { console.error('Push: ' + e); return 0; }
}

/* ---------- Runbacks ---------- */
function pushRunback_(r) {
  if (!pushOn_()) return;
  const to = [];
  try { const lead = salesLeadFor_(r.contract); const a = lead ? acctForName_(lead) : null; if (a) to.push(a); } catch (e) { /* no lead */ }
  acctsForEmails_([].concat(CONFIG.RB_ALERT_WAREHOUSE || [], CONFIG.RB_ALERT_LEADERSHIP || [])).forEach(function (a) { to.push(a); });
  alertAccts_().forEach(function (a) { to.push(a); });
  const client = rbCauseOf_(r.cause, r.dept) === 'Client';
  const title = (client ? 'Client runback' : 'Tentwell runback') + (r.vehicle ? ' · ' + r.vehicle : '');
  const body = (r.jobName || 'Job') + (r.contract ? ' #' + r.contract : '') + ': ' + [rbType_(r.reason), r.items].filter(String).join(' · ') +
    (r.office && r.fieldReported === false ? ' (not reported by the field)' : '');
  push_(to, 'runbacks', title, body, 'rb-' + (r.contract || ''));
}

/* ---------- Missing steps ---------- */
/** Leads (or above) on a truck's crew; everyone on it when nobody is a lead. */
function truckLeads_(crewText) {
  let names = [];
  try { names = parseCrew_(crewText, readRoster_()).members.map(function (m) { return m.name; }); } catch (e) { names = []; }
  const accts = names.map(acctForName_).filter(Boolean);
  const leads = accts.filter(function (a) { return rankOf_(a.role) >= 2; });
  return leads.length ? leads : accts;
}
/** Runs at the reminder hour: each truck lead gets one push listing what's still missing for their truck today. */
function pushStepReminders() {
  applySettings_();
  if (!pushOn_()) return;
  const dk = dateKey_(new Date());
  const day = readSchedule_(dk)[dk];
  if (!day) return;
  const reports = {};
  readReports_(dk).forEach(function (r) { if (r.date === dk && !inactive_(r.status)) { reports[r.key] = true; reports['c|' + r.contract] = true; } });
  const log = readTruckLog_(dk);
  let cos = {};
  try { cos = readCheckouts_(dk); } catch (e) { cos = {}; }
  day.vehicles.forEach(function (v) {
    const jobs = v.jobs.filter(function (j) { return !isExcluded_(j); });
    if (!jobs.length) return;
    const miss = [];
    const noRep = jobs.filter(function (j) { return !reports[repKey_(j)] && !reports['c|' + j.contract]; });
    if (noRep.length) miss.push(noRep.length === 1 ? 'job report for ' + noRep[0].jobName : noRep.length + ' job reports');
    const o = log[dk + '|' + v.vehicle];
    const paused = !!(o && pauseOpen_(o['Pauses'])); // paused for a later job: not done yet, so no nudge for the end of day
    if (!paused && !truckDone_(o).end) miss.push('end-of-day time sheet');
    if (!paused && !cos[dk + '|' + v.vehicle]) miss.push('checkout');
    if (!miss.length) return;
    push_(truckLeads_(v.crewText), 'steps', v.vehicle + ': still to do', 'Still missing today: ' + miss.join(', ') + '. Missing steps cost the truck points.', 'steps-' + v.vehicle);
  });
}
/** Morning: managers on the alert list get the count from yesterday (the email has the details). */
function pushMorningSummary_(res) {
  if (!pushOn_() || !res || !res.found) return;
  const n = (res.missing || []).length;
  push_(alertAccts_(), 'steps', 'Yesterday’s reports', n ? n + ' job report' + (n === 1 ? '' : 's') + ' missing. Details are in the morning email.' : 'Every job report is in.', 'morning');
}
function pushLoadCheck_(dk, vehicle, missingCount, by) {
  push_(alertAccts_(), 'steps', 'Load check: ' + vehicle, vehicle + ' started its day' + (by ? ' (' + by + ')' : '') + ' with ' + missingCount + ' job' + (missingCount === 1 ? '' : 's') + ' not Loaded and Verified.', 'lc-' + vehicle);
}
function pushCheckout_(vehicle, by, after, issues) {
  push_(alertAccts_(), 'steps', 'Checkout to approve', vehicle + ' was checked out by ' + by + (after ? ' after hours' : '') + (issues ? ', with pickup issues' : '') + '.', 'co-' + vehicle);
}
/** Keeps one daily trigger for the reminder hour (re-made when the hour changes). */
function ensurePushTrigger_() {
  const props = PropertiesService.getScriptProperties();
  const h = Math.max(0, Math.min(23, Number(CONFIG.PUSH_REMIND_HOUR) || 18));
  if (props.getProperty('PUSH_TRIGGER_HOUR') === String(h)) return;
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'pushStepReminders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('pushStepReminders').timeBased().everyDays(1).atHour(h).nearMinute(5).create();
  props.setProperty('PUSH_TRIGGER_HOUR', String(h));
}

/* ---------- Owner: connect OneSignal ---------- */
function getPushSetup(tok) {
  ownerOnly_(tok);
  return { on: pushOn_(), app: osApp_(), hour: Number(CONFIG.PUSH_REMIND_HOUR) || 18 };
}
function setPushKeys(tok, app, key) {
  ownerOnly_(tok);
  app = String(app || '').trim(); key = String(key || '').trim();
  if (!/^[0-9a-f-]{36}$/i.test(app)) return { ok: false, message: 'The App ID looks like 8-4-4-4-12 letters and numbers. Copy it from OneSignal > Settings > Keys & IDs.' };
  if (key.length < 20) return { ok: false, message: 'Paste the whole REST API key from OneSignal.' };
  const r = UrlFetchApp.fetch('https://api.onesignal.com/apps/' + app, { headers: { Authorization: 'Key ' + key }, muteHttpExceptions: true });
  const code = r.getResponseCode();
  if (code === 401 || code === 403) return { ok: false, message: 'OneSignal didn’t accept that key for this App ID.' };
  if (code === 404) return { ok: false, message: 'OneSignal doesn’t have an app with that ID.' };
  const p = PropertiesService.getScriptProperties();
  p.setProperty(OS_APP_PROP, app); p.setProperty(OS_KEY_PROP, key);
  try { ensurePushTrigger_(); } catch (e) { console.error('Push trigger: ' + e); }
  try { mgrLog_('Push connected', '', '', CURRENT_USER_ || 'Owner', app); } catch (e) { /* fine */ }
  return { ok: true, on: true, app: app, hour: Number(CONFIG.PUSH_REMIND_HOUR) || 18, message: 'Push notifications connected. Each person turns them on in their Settings.' };
}
function clearPushKeys(tok) {
  ownerOnly_(tok);
  const p = PropertiesService.getScriptProperties();
  p.deleteProperty(OS_APP_PROP); p.deleteProperty(OS_KEY_PROP);
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'pushStepReminders') ScriptApp.deleteTrigger(t); });
  p.deleteProperty('PUSH_TRIGGER_HOUR');
  return { ok: true, on: false, app: '', message: 'Push notifications disconnected.' };
}
/** Owner: a test push to themselves. */
function sendTestPush(tok) {
  const a = myAcct_(tok);
  if (!pushOn_()) return { ok: false, message: 'Push isn’t connected yet.' };
  const n = push_([a], '', 'Tentwell Crew test', 'Push notifications work on this phone.', 'test');
  return { ok: !!n, message: n ? 'Sent. It should show on every phone where you turned notifications on.' : 'Nothing sent.' };
}
