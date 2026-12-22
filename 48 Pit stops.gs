/* ============================== Pit stops ============================== */
/*
 * Any stop on the road that isn't a job: gas, food, restroom, a store run. The crew tap Pit stop on their truck
 * card, pick what kind, and tap Back on the road when they leave. Everyone on the day sees each truck's stops and
 * how long they took; stops longer than Settings > "Pit stops: flag longer than (minutes)" show in red.
 * If Linxup GPS is connected, where the truck was parked is added from its GPS stop at that time.
 *
 * Pit Stops tab, one row per stop (the row is finished when they tap Back on the road):
 *   Saved At, Date, Truck, Crew, Type, Note, Started, Ended, Minutes, Started By, Ended By, GPS, ID
 */
const PIT_TAB = 'Pit Stops';
const PIT_HEADERS = ['Saved At', 'Date', 'Truck', 'Crew', 'Type', 'Note', 'Started', 'Ended', 'Minutes', 'Started By', 'Ended By', 'GPS', 'ID'];
const PIT_TYPES = ['Gas', 'Food', 'Restroom', 'Store / supplies', 'Other'];

function pitSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), PIT_TAB, PIT_HEADERS); ensureHeaders_(sh, PIT_HEADERS); return sh; }
function pitLongMin_() { const n = Number(CONFIG.PIT_LONG_MIN); return n > 0 ? n : 20; }

/** { truck: [{ id, type, note, start, end, min, by }] } for one day, oldest first. */
function readPits_(dk) {
  const sh = SpreadsheetApp.getActive().getSheetByName(PIT_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const tzs = tz_();
  sh.getRange(2, 1, sh.getLastRow() - 1, PIT_HEADERS.length).getValues().forEach(function (r, i) {
    const d = r[1] instanceof Date ? Utilities.formatDate(r[1], tzs, 'yyyy-MM-dd') : String(r[1]);
    if (d !== dk) return;
    const t = String(r[2]);
    (out[t] = out[t] || []).push({ row: i + 2, id: String(r[12]), type: String(r[4]), note: String(r[5] || ''), start: pitHm_(r[6]), end: pitHm_(r[7]),
      min: r[8] === '' ? '' : Number(r[8]), by: String(r[9] || ''), gps: String(r[11] || '') });
  });
  Object.keys(out).forEach(function (t) { out[t].sort(function (a, b) { return hmMin_(a.start) - hmMin_(b.start); }); });
  return out;
}
function pitHm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  return parse24_(String(v || '').replace(/^'/, '')) || '';
}
function pitPublic_(list) {
  return (list || []).map(function (p) { return { id: p.id, type: p.type, note: p.note, start: p.start, end: p.end, min: p.min, by: p.by }; });
}

/** p = { action: 'start' | 'end', dateKey, vehicle, type, note, time (HH:mm, phone), by, clientId } */
function pitStop(pin, p) {
  checkPin_(pin);
  p = p || {};
  if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(p.dateKey || '')) || !p.vehicle) return { ok: false, message: 'Pick a truck first.' };
  if (p.dateKey !== dateKey_(new Date())) return { ok: false, message: 'Pit stops are for today’s trucks.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = readTruckLog_(p.dateKey)[p.dateKey + '|' + p.vehicle];
    if (!cur || !truckDone_(cur).start) return { ok: false, message: 'Start the day on the time sheet first.' };
    const list = readPits_(p.dateKey)[p.vehicle] || [];
    const open = list.filter(function (x) { return !x.end; }).pop();
    const at = parse24_(p.time) || Utilities.formatDate(new Date(), tz_(), 'HH:mm');
    const who = CURRENT_USER_ || String(p.by || '').trim().slice(0, 60);
    const sh = pitSheet_();
    const col = function (h) { return PIT_HEADERS.indexOf(h) + 1; };
    let msg, logLine;
    if (p.action === 'start') {
      if (open) return { ok: false, message: 'There’s already a pit stop running. Tap Back on the road first.' };
      if (truckDone_(cur).end) return { ok: false, message: 'This truck’s day is already ended.' };
      const type = PIT_TYPES.indexOf(p.type) !== -1 ? p.type : '';
      if (!type) return { ok: false, message: 'Pick what kind of stop.' };
      const note = String(p.note || '').trim().slice(0, 200);
      if (type === 'Other' && !note) return { ok: false, message: 'Say what the stop is for.' };
      const id = 'P' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
      sh.appendRow([new Date(), keyToDate_(p.dateKey), p.vehicle, String(cur['Crew (Schedule)'] || ''), type, note, "'" + at, '', '', who, '', '', id]);
      msg = type + ' stop started at ' + clock12_(at) + '. Tap Back on the road when you leave.';
      logLine = type + (note ? ' (' + note + ')' : '') + ' from ' + clock12_(at);
    } else {
      if (!open) return { ok: false, message: 'No pit stop is running.' };
      const mins = Math.max(0, hmMin_(at) - hmMin_(open.start));
      let gps = '';
      try { gps = pitGps_(p.dateKey, p.vehicle, open.start); } catch (e) { gps = ''; }
      sh.getRange(open.row, col('Ended'), 1, 2).setValues([["'" + at, mins]]);  // times stored as text so Sheets never shifts them
      sh.getRange(open.row, col('Ended By')).setValue(who);
      if (gps) sh.getRange(open.row, col('GPS')).setValue(gps);
      msg = 'Back on the road · ' + open.type + ' stop took ' + mins + ' min.';
      logLine = open.type + ' ' + clock12_(open.start) + '–' + clock12_(at) + ' (' + mins + ' min)' + (mins > pitLongMin_() ? ' · LONG' : '');
    }
    markDone_(p.clientId);
    bumpVersion_('activity');
    try { mgrLog_(p.action === 'start' ? 'Pit stop started' : 'Pit stop ended', p.dateKey, p.vehicle, who, logLine); } catch (e) { /* fine */ }
    return { ok: true, pits: pitPublic_(readPits_(p.dateKey)[p.vehicle]), message: msg };
  } finally { lock.releaseLock(); }
}
/** Where the truck was parked during the stop, from Linxup (a Google Maps link), when GPS is connected. */
function pitGps_(dk, truck, startHm) {
  const stops = lxStops_(dk);
  if (!stops || !stops[truck]) return '';
  const t = hmMin_(startHm);
  const near = stops[truck].filter(function (s) { const b = hmMin_(s.b), e = s.e ? hmMin_(s.e) : 24 * 60; return b <= t + 15 && e >= t - 5; })[0];
  return near ? 'https:' + '//maps.google.com/?q=' + near.lat + ',' + near.lng : '';
}
