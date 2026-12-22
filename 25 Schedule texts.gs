/* ============================== Schedule change texts ============================== */
/*
 * Every hour from 6 AM to 9 PM the app compares the next few days of the schedule with what it saw last time. When a
 * person's truck or start time changes, or they are added to or taken off a day, they get a text from the company
 * RingCentral number (phone numbers come from Accounts). Changes made overnight go out at 6 AM.
 * Settings > "Text people when their schedule changes" turns it on. Every text is logged in the "Text Log" tab.
 */
const TXT_TAB = 'Text Log';
const TXT_HEADERS = ['Sent At', 'To', 'Phone', 'Message', 'Result'];
const SCHED_SNAP = 'SCHED_SNAP';
const SCHED_DAYS = 3; // today and the next two days

function schedTextsOn_() { return CONFIG.SCHEDULE_TEXTS === true || /^(y|yes|true|on)$/i.test(String(CONFIG.SCHEDULE_TEXTS || '')); }
function clockMin_(m) { if (m == null || isNaN(m)) return ''; const h = Math.floor(m / 60), mi = m % 60; return ((h + 11) % 12 + 1) + ':' + (mi < 10 ? '0' : '') + mi + (h < 12 ? ' AM' : ' PM'); }

/** { dateKey: { personName: 'truck|start' } } for today and the next days. */
function schedSnapshot_() {
  const today = new Date(), from = dateKey_(today), to = dateKey_(addDays_(today, SCHED_DAYS - 1));
  const sched = readSchedule_(from, to);
  const roster = readRoster_();
  let rules = [];
  try { rules = readStartTimes_(); } catch (e) { rules = []; }
  const out = {};
  Object.keys(sched).filter(function (k) { return k >= from && k <= to; }).forEach(function (dk) {
    const day = out[dk] = {};
    sched[dk].vehicles.forEach(function (v) {
      if (!v.jobs.some(function (j) { return !isExcluded_(j); })) return;
      parseCrew_(v.crewText, roster).members.forEach(function (m) {
        let start = null;
        try { start = startTimeFor_(rules, dk, m.name); } catch (e) { start = null; }
        day[m.name] = v.vehicle + '|' + (start == null ? '' : start);
      });
    });
  });
  return out;
}
/** Compares two snapshots: [{ name, dk, text }]. */
function schedChanges_(prev, cur) {
  const out = [];
  Object.keys(cur).forEach(function (dk) {
    if (!prev[dk]) return; // a day we hadn't looked at yet: nothing to compare
    const a = prev[dk], b = cur[dk];
    const label = niceDate_(dk);
    Object.keys(b).forEach(function (n) {
      const nb = b[n].split('|'), st = clockMin_(nb[1] === '' ? null : Number(nb[1]));
      if (!a[n]) { out.push({ name: n, dk: dk, text: 'Tentwell: You were added to the schedule for ' + label + ': ' + nb[0] + (st ? ', start ' + st : '') + '.' }); return; }
      if (a[n] === b[n]) return;
      const na = a[n].split('|'), was = clockMin_(na[1] === '' ? null : Number(na[1]));
      const parts = [];
      if (na[0] !== nb[0]) parts.push('now on ' + nb[0] + ' (was ' + na[0] + ')');
      if (na[1] !== nb[1] && st) parts.push('start ' + st + (was ? ' (was ' + was + ')' : ''));
      if (parts.length) out.push({ name: n, dk: dk, text: 'Tentwell: Your schedule changed for ' + label + ': ' + parts.join(', ') + '.' });
    });
    Object.keys(a).forEach(function (n) { if (!b[n]) out.push({ name: n, dk: dk, text: 'Tentwell: You’re no longer on the schedule for ' + label + '. Check the app or ask a manager.' }); });
  });
  return out;
}
/** Hourly trigger. */
function scheduleTextsSweep() {
  applySettings_();
  if (!schedTextsOn_()) return;
  const now = new Date(), hr = now.getHours();
  if (hr < 6 || hr >= 21) return; // quiet hours: the change is still pending and goes out at 6 AM
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const cur = schedSnapshot_();
    let prev = null;
    try { prev = JSON.parse(props.getProperty(SCHED_SNAP) || 'null'); } catch (e) { prev = null; }
    props.setProperty(SCHED_SNAP, JSON.stringify(cur));
    if (!prev) return; // first run: just remember the schedule
    const changes = schedChanges_(prev, cur);
    if (!changes.length) return;
    const phones = {};
    const optOut = {};
    readAccounts_().forEach(function (a) { if (a.phone && a.status !== 'Disabled') phones[a.name.toLowerCase()] = a.phone; if (a.notify && a.notify.schedTexts === false) optOut[a.name.toLowerCase()] = true; });
    const sh = ensureSheet_(SpreadsheetApp.getActive(), TXT_TAB, TXT_HEADERS);
    changes.forEach(function (c) {
      const ph = phones[c.name.toLowerCase()];
      let result = 'Sent';
      if (optOut[c.name.toLowerCase()]) result = 'Turned off by them';
      else if (!ph) result = 'No phone on file';
      else if (!rcConnected_()) result = 'RingCentral not connected';
      else { try { rcSendSms_(ph, c.text); } catch (e) { result = 'Failed: ' + String(e.message || e).slice(0, 150); } }
      sh.appendRow([now, c.name, ph ? "'" + fmtPhone_(ph) : '', c.text, result]);
    });
  } finally { lock.releaseLock(); }
}
function ensureScheduleTextsTrigger_() {
  try {
    const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'scheduleTextsSweep'; });
    if (!has) ScriptApp.newTrigger('scheduleTextsSweep').timeBased().everyHours(1).create();
    PropertiesService.getScriptProperties().deleteProperty(SCHED_SNAP); // start fresh: no texts for changes made before it was on
    scheduleTextsSweep();
  } catch (e) { console.error('Schedule texts trigger: ' + e); }
}
