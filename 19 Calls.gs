/* ============================== Calls (RingCentral) ============================== */
/*
 * Call volume from RingCentral, uploaded with Manager > Upload a file:
 *  - Analytics > Company Numbers > Export (the "Trend" tab: one row per day, week or month with Total Calls / Answered), or
 *  - a call log (one row per call), which is counted up per day.
 * Rows are kept in the "Calls (uploaded)" tab, one per day / week / month, so uploads merge and a re-upload just refreshes.
 */
const CALLS_TAB = 'Calls (uploaded)';
const CALLS_HEAD = ['Period Start', 'Period', 'Covers From', 'Covers To', 'Total Calls', 'Answered', 'Missed', 'Missed with VM', 'Inbound', 'Outbound', 'Source', 'Unique Callers'];

function callsNum_(v) { const n = Number(String(v == null ? '' : v).replace(/[^\d.\-]/g, '')); return String(v).trim() === '' || isNaN(n) ? null : n; }
function weekStart_(k) { const d = keyToDate_(k); return dateKey_(addDays_(d, -((d.getDay() + 6) % 7))); } // Monday
function monthEnd_(k) { const d = keyToDate_(k); return dateKey_(new Date(d.getFullYear(), d.getMonth() + 1, 0)); }
function daysBetween_(a, b) { return Math.round((keyToDate_(b) - keyToDate_(a)) / 86400000); }

/** Is this a RingCentral export? Returns { type, rows: [{start, period, from, to, total, answered, missed, vm, inb, outb}] } or null. */
function callsDetect_(vals, fileName) {
  const low = function (x) { return String(x == null ? '' : x).trim().toLowerCase(); };
  // 1) Trend widget: a header row with "Total Calls", then rows that start with a date.
  for (let h = 0; h < Math.min(vals.length, 40); h++) {
    const head = vals[h].map(low);
    const total = head.indexOf('total calls');
    if (total < 1) continue;
    const col = function (re, not) { for (let i = 1; i < head.length; i++) if (re.test(head[i]) && !(not && not.test(head[i]))) return i; return -1; };
    const c = { total: total, answered: col(/^answered/), vm: col(/missed with vm|voicemail/), missed: col(/^missed|abandon|unanswered|not answered/, /vm|voicemail/), inb: col(/inbound/), outb: col(/outbound/) };
    const pts = [];
    for (let r = h + 1; r < vals.length; r++) {
      const k = cellDateKey_(vals[r][0]);
      const t = callsNum_(vals[r][c.total]);
      if (!k || t == null) { if (pts.length) break; continue; }
      const g = function (i) { return i < 0 ? null : callsNum_(vals[r][i]); };
      pts.push({ start: k, total: t, answered: g(c.answered), missed: g(c.missed), vm: g(c.vm), inb: g(c.inb), outb: g(c.outb) });
    }
    if (!pts.length) continue;
    // The export's own date range ("Start Date" / "End Date"), so a first or last month that's only partly covered says so.
    let from = '', to = '';
    for (let r = 0; r < vals.length && !from; r++) {
      const hd = vals[r].map(low), si = hd.indexOf('start date'), ei = hd.indexOf('end date');
      if (si < 0 || ei < 0) continue;
      for (let q = r + 1; q < vals.length; q++) { const a = cellDateKey_(vals[q][si]), b = cellDateKey_(vals[q][ei]); if (a && b) { from = a; to = b; break; } }
    }
    pts.sort(function (a, b) { return a.start.localeCompare(b.start); });
    let gap = 0;
    for (let i = 1; i < pts.length; i++) { const d = daysBetween_(pts[i - 1].start, pts[i].start); if (d > 0 && (!gap || d < gap)) gap = d; }
    const period = gap ? (gap === 1 ? 'Day' : gap <= 7 ? 'Week' : 'Month') : (from && to && from === to ? 'Day' : /-01$/.test(pts[0].start) ? 'Month' : 'Day');
    pts.forEach(function (p) {
      p.period = period;
      const end = period === 'Day' ? p.start : period === 'Week' ? dateKey_(addDays_(keyToDate_(p.start), 6)) : monthEnd_(p.start);
      p.from = from && from > p.start ? from : p.start;
      p.to = to && to < end ? to : end;
      if (p.missed == null && p.answered != null) p.missed = Math.max(0, p.total - p.answered);
    });
    return { type: 'trend', period: period, rows: pts, from: from || pts[0].from, to: to || pts[pts.length - 1].to };
  }
  // 2) Call log: one row per call, with a date and a result (Missed, Accepted, Voicemail, Call connected...).
  for (let h = 0; h < Math.min(vals.length, 20); h++) {
    const head = vals[h].map(low);
    const find = function (re) { for (let i = 0; i < head.length; i++) if (re.test(head[i])) return i; return -1; };
    const di = find(/^(date|start time|call start|date\/time|date & time|start)$/), ri = find(/^(action result|result|call result)$/);
    if (di < 0 || ri < 0) continue;
    const dir = find(/^(direction|call direction|type|action)$/);
    const days = {};
    let n = 0;
    for (let r = h + 1; r < vals.length; r++) {
      const k = cellDateKey_(vals[r][di]);
      if (!k) continue;
      const res = low(vals[r][ri]), dv = dir < 0 ? '' : low(vals[r][dir]);
      const x = days[k] || (days[k] = { start: k, period: 'Day', from: k, to: k, total: 0, answered: 0, missed: 0, vm: 0, inb: 0, outb: 0 });
      x.total++; n++;
      const out = /outbound|outgoing/.test(dv);
      if (out) x.outb++; else x.inb++;
      if (/voicemail/.test(res)) { x.vm++; x.missed++; }
      else if (/missed|no answer|abandon|rejected|busy|hang ?up/.test(res)) x.missed++;
      else if (/accepted|connected|answered|call completed/.test(res)) x.answered++;
    }
    if (!n) continue;
    const rows = Object.keys(days).sort().map(function (k) { return days[k]; });
    return { type: 'log', period: 'Day', rows: rows, from: rows[0].start, to: rows[rows.length - 1].start, calls: n };
  }
  return null;
}

function uploadCalls_(tok, fileName, det) {
  let who = 'Manager';
  try { const a = acctFromToken_(tok); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  // Once RingCentral is connected, calls only come from the nightly sync (an upload would mix two counts).
  if (rcConnected_()) return { ok: false, kind: 'calls', message: 'Calls now come straight from RingCentral every night, so call uploads are turned off. Nothing was changed. (Job Reports > Calls (RingCentral) > Sync calls now pulls the latest right away.)' };
  const res = callsSave_(det.rows, 'Upload ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy'));
  const added = res.added, updated = res.updated, same = res.same;
  PropertiesService.getScriptProperties().setProperty('UPLOAD_calls', JSON.stringify({ at: new Date().toISOString(), by: who, file: String(fileName || '').slice(0, 80), rows: det.rows.length }));
  clearMgrCache_();
  const unit = { Day: 'days', Week: 'weeks', Month: 'months' }[det.period];
  const total = det.rows.reduce(function (s, x) { return s + x.total; }, 0);
  const fmt = function (k) { return Utilities.formatDate(keyToDate_(k), tz_(), 'M/d/yyyy'); };
  const msg = 'RingCentral calls: ' + det.rows.length + ' ' + unit + ' (' + total.toLocaleString('en-US') + ' calls, ' + fmt(det.from) + ' to ' + fmt(det.to) + '). ' +
    added + ' new, ' + updated + ' updated, ' + same + ' already there.' +
    (det.period === 'Month' ? ' This file has monthly totals only, so weekly numbers can\'t be shown. In RingCentral, set the Trend to Daily before exporting to get weeks.' : '');
  try { mgrLog_('Uploaded calls', '', '', who, String(fileName || '') + ' · ' + msg); } catch (e) { /* fine */ }
  return { ok: true, kind: 'calls', added: added, updated: updated, same: same, rows: det.rows.length, period: det.period, total: total, message: msg };
}

/** Merges day / week / month rows into the Calls tab (same period + start date = replaced). */
function callsSave_(rows, source) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let added = 0, updated = 0, same = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(CALLS_TAB);
    if (!sh) sh = ss.insertSheet(CALLS_TAB);
    const v = function (n) { return n == null ? '' : n; };
    const toRow = function (x, src) { return [x.start, x.period, x.from, x.to, x.total, v(x.answered), v(x.missed), v(x.vm), v(x.inb), v(x.outb), src, v(x.unique)]; };
    const key = function (r) { return r[1] + '|' + r[0]; };
    const canon = function (r) { return r.slice(0, 10).concat([r[11]]).map(function (x) { return String(x === '' || x == null ? '' : x); }).join('|'); };
    const order = [], at = {};
    readCalls_().forEach(function (x) { const r = toRow(x, x.source || ''); at[key(r)] = order.length; order.push(r); });
    rows.forEach(function (x) {
      const r = toRow(x, source), k = key(r);
      if (at[k] === undefined) { at[k] = order.length; order.push(r); added++; return; }
      if (canon(order[at[k]]) === canon(r)) { same++; return; }
      order[at[k]] = r; updated++;
    });
    order.sort(function (a, b) { return a[0] === b[0] ? a[1].localeCompare(b[1]) : a[0].localeCompare(b[0]); });
    sh.clearContents();
    const out = [CALLS_HEAD].concat(order);
    sh.getRange(1, 1, out.length, CALLS_HEAD.length).setNumberFormat('@').setValues(out);
    sh.getRange(1, 1, 1, CALLS_HEAD.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  } finally { lock.releaseLock(); }
  return { added: added, updated: updated, same: same };
}

function readCalls_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CALLS_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = function (v) { return v === '' || v == null ? null : Number(v); };
  return sh.getRange(2, 1, sh.getLastRow() - 1, CALLS_HEAD.length).getValues().map(function (r) {
    const k = cellDateKey_(r[0]);
    if (!k || !/^(Day|Week|Month)$/.test(String(r[1]))) return null;
    return { start: k, period: String(r[1]), from: cellDateKey_(r[2]) || k, to: cellDateKey_(r[3]) || k, total: Number(r[4]) || 0,
      answered: n(r[5]), missed: n(r[6]), vm: n(r[7]), inb: n(r[8]), outb: n(r[9]), source: String(r[10] || ''), unique: n(r[11]) };
  }).filter(Boolean);
}

/** Calls for the dashboard: weeks (when there's daily or weekly data), months, and years. */
function callsBlock_(R) {
  const L = readCalls_();
  if (!L.length) { let api = false; try { api = rcConnected_(); } catch (e) { /* not connected */ } return { available: false, api: api, upload: uploadInfo_('calls') }; }
  const today = R.toKey;
  const day = {}, wkRow = {}, moRow = {};
  L.forEach(function (x) { if (x.period === 'Day') day[x.start] = x; else if (x.period === 'Week') wkRow[x.start] = x; else moRow[x.start.slice(0, 7)] = x; });
  const add = function (t, x) { t.total += x.total; if (x.answered != null) { t.answered += x.answered; t.ansN++; } if (x.unique != null) { t.uniq += x.unique; t.uqN++; } };
  const blank = function () { return { total: 0, answered: 0, ansN: 0, uniq: 0, uqN: 0, days: 0 }; };
  // Months: from daily rows when they cover more of the month than the monthly total does.
  const mo = {};
  const dayMo = {};
  Object.keys(day).forEach(function (k) { const m = k.slice(0, 7), t = dayMo[m] || (dayMo[m] = Object.assign(blank(), { from: k, to: k })); add(t, day[k]); t.days++; if (k < t.from) t.from = k; if (k > t.to) t.to = k; });
  Object.keys(moRow).forEach(function (m) { const x = moRow[m], t = Object.assign(blank(), { from: x.from, to: x.to }); add(t, x); t.days = daysBetween_(x.from, x.to) + 1; mo[m] = t; });
  Object.keys(dayMo).forEach(function (m) { if (!mo[m] || dayMo[m].days >= mo[m].days) mo[m] = dayMo[m]; });
  // Weeks: RingCentral's own weeks when the upload is weekly (whatever day they start on); Monday to Sunday from daily rows.
  const wkKeys = Object.keys(wkRow).sort();
  const startDow = wkKeys.length ? keyToDate_(wkKeys[wkKeys.length - 1]).getDay() : 1;
  const wStart = function (k) { const d = keyToDate_(k); return dateKey_(addDays_(d, -((d.getDay() - startDow + 7) % 7))); };
  const wk = {};
  const dayWk = {};
  Object.keys(day).forEach(function (k) { const w = wStart(k), t = dayWk[w] || (dayWk[w] = blank()); add(t, day[k]); t.days++; });
  wkKeys.forEach(function (w) { const t = blank(); add(t, wkRow[w]); t.days = daysBetween_(wkRow[w].from, wkRow[w].to) + 1; t.from = wkRow[w].from; t.to = wkRow[w].to; wk[wStart(w)] = t; });
  Object.keys(dayWk).forEach(function (w) { if (!wk[w] || dayWk[w].days >= wk[w].days) wk[w] = dayWk[w]; }); // daily data (e.g. the automatic sync) wins when it covers the week
  // Months from weekly rows (by the month each week starts in) when there's no monthly or daily total for that month.
  if (wkKeys.length) {
    const wkMo = {};
    wkKeys.forEach(function (w) { const x = wkRow[w], m = w.slice(0, 7), t = wkMo[m] || (wkMo[m] = Object.assign(blank(), { from: x.from, to: x.to })); add(t, x); t.days += daysBetween_(x.from, x.to) + 1; if (x.from < t.from) t.from = x.from; if (x.to > t.to) t.to = x.to; });
    Object.keys(wkMo).forEach(function (m) { if (!mo[m]) { wkMo[m].approx = true; mo[m] = wkMo[m]; } });
  }
  const hasWeeks = Object.keys(wk).length > 0;
  const rate = function (t) { return t && t.ansN && t.total ? Math.round(t.answered / t.total * 100) : null; };
  const pack = function (t) { return t ? { total: t.total, answered: t.ansN ? t.answered : null, unique: t.uqN ? t.uniq : null, rate: rate(t), days: t.days, from: t.from || '', to: t.to || '' } : null; };

  const out = { weekStarts: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][startDow], available: true, gran: Object.keys(day).length ? 'day' : hasWeeks ? 'week' : 'month', upload: uploadInfo_('calls') };
  out.first = L.reduce(function (a, x) { return !a || x.from < a ? x.from : a; }, '');
  out.latest = L.reduce(function (a, x) { return x.to > a ? x.to : a; }, '');
  if (hasWeeks) {
    const tw = wStart(today);
    const wkey = function (n) { return dateKey_(addDays_(keyToDate_(tw), 7 * n)); };
    out.thisWeek = Object.assign({ key: tw }, pack(wk[tw]) || { total: 0 });
    out.lastWeek = Object.assign({ key: wkey(-1) }, pack(wk[wkey(-1)]));
    out.weekBefore = Object.assign({ key: wkey(-2) }, pack(wk[wkey(-2)]));
    const ly = wStart(dateKey_(addDays_(keyToDate_(wkey(-1)), -364)));
    out.lastWeekLy = wk[ly] ? Object.assign({ key: ly }, pack(wk[ly])) : null;
    out.weeks = [];
    for (let i = -25; i <= 0; i++) {
      const k = wkey(i), lk = wStart(dateKey_(addDays_(keyToDate_(k), -364)));
      out.weeks.push({ key: k, total: wk[k] ? wk[k].total : null, unique: wk[k] && wk[k].uqN ? wk[k].uniq : null, days: wk[k] ? wk[k].days : 0, rate: rate(wk[k]), ly: wk[lk] ? wk[lk].total : null });
    }
  }
  // Selected dashboard period (only with daily data).
  if (Object.keys(day).length) {
    const sum = function (a, b) { const t = blank(); Object.keys(day).forEach(function (k) { if (k >= a && k <= b) { add(t, day[k]); t.days++; } }); return t.days ? pack(t) : null; };
    out.period = sum(R.fromKey, R.toKey);
    out.prevPeriod = sum(R.prevFromKey, R.prevToKey);
  }
  // Months and years.
  const year = Number(today.slice(0, 4)), curM = today.slice(0, 7);
  const ym = function (y, m) { return y + '-' + (m < 9 ? '0' : '') + (m + 1); };
  const yrs = {};
  Object.keys(mo).forEach(function (m) { const y = Number(m.slice(0, 4)), t = yrs[y] || (yrs[y] = { year: y, total: 0, answered: 0, ansN: 0, months: 0, byM: Array(12).fill(null), rateM: Array(12).fill(null), part: Array(12).fill(false) });
    const i = Number(m.slice(5, 7)) - 1;
    t.total += mo[m].total; if (mo[m].ansN) { t.answered += mo[m].answered; t.ansN++; } t.months++;
    t.byM[i] = mo[m].total; t.rateM[i] = rate(mo[m]);
    t.part[i] = m !== curM && (mo[m].from > m + '-01' || mo[m].to < monthEnd_(m + '-01'));
  });
  out.year = year;
  out.years = Object.keys(yrs).map(Number).sort().map(function (y) { const t = yrs[y]; return { year: y, total: t.total, rate: t.ansN && t.total ? Math.round(t.answered / t.total * 100) : null, months: t.months, byM: t.byM, rateM: t.rateM, part: t.part }; });
  const nowI = Number(today.slice(5, 7)) - 1;
  const mPack = function (k) { return mo[k] ? Object.assign({ key: k }, pack(mo[k])) : null; };
  const mBack = function (n) { const d = new Date(year, nowI - n, 1); return ym(d.getFullYear(), d.getMonth()); };
  const lastM = mBack(1), beforeM = mBack(2);
  out.curMonth = mPack(curM);
  out.lastMonth = mPack(lastM);
  out.monthBefore = mPack(beforeM);
  out.lastMonthLy = mPack((Number(lastM.slice(0, 4)) - 1) + lastM.slice(4));
  out.rows = L.length;
  try { out.api = rcConnected_(); out.synced = rcProps_().getProperty(RC.SYNCED) || ''; } catch (e) { /* not connected */ }
  return out;
}

/* ------------------------- RingCentral API: automatic nightly sync ------------------------- */
/*
 * Job Reports > Calls > Connect RingCentral stores a private RingCentral app's Client ID, Client Secret and an admin's JWT
 * (in Script Properties, never in a cell). Every night the company call log is pulled into the "Call Log (RingCentral)" tab
 * (one row per call), then counted per day into the Calls tab: calls from outside callers, answered, missed, and
 * unique callers (the same number on the same day counts once).
 */
const RC = { SERVER: 'https://platform.ringcentral.com', ID: 'RC_CLIENT_ID', SECRET: 'RC_CLIENT_SECRET', JWT: 'RC_JWT',
  CURSOR: 'RC_SYNC_CURSOR', SYNCED: 'RC_LAST_SYNC', LOG_TAB: 'Call Log (RingCentral)', BACKFILL_DAYS: 400, HOUR: 4 };
const RC_LOG_HEAD = ['Call ID', 'Session', 'Date', 'Time', 'Direction', 'From Number', 'From Name', 'To Number', 'To Name', 'Result', 'Duration (sec)', 'Outside Caller'];

function rcProps_() { return PropertiesService.getScriptProperties(); }
function rcConnected_() { const p = rcProps_(); return !!(p.getProperty(RC.ID) && p.getProperty(RC.SECRET) && p.getProperty(RC.JWT)); }

/** Access token from the JWT (cached until shortly before it expires). */
function rcToken_(force) {
  const cache = CacheService.getScriptCache();
  if (!force) { const t = cache.get('rcTok'); if (t) return t; }
  const p = rcProps_();
  const id = p.getProperty(RC.ID), sec = p.getProperty(RC.SECRET), jwt = p.getProperty(RC.JWT);
  if (!id || !sec || !jwt) throw new Error('RingCentral is not connected. Use Job Reports > Calls > Connect RingCentral.');
  const res = UrlFetchApp.fetch(RC.SERVER + '/restapi/oauth/token', {
    method: 'post', muteHttpExceptions: true,
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(id + ':' + sec) },
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: jwt },
  });
  const code = res.getResponseCode(), body = res.getContentText();
  if (code >= 300) {
    let m = body;
    try { const j = JSON.parse(body); m = j.error_description || j.message || j.error || body; } catch (e) { /* plain text */ }
    throw new Error('RingCentral sign-in failed (' + code + '): ' + String(m).slice(0, 200) + '. Check the Client ID, Client Secret and JWT, and that the app uses "JWT auth flow".');
  }
  const j = JSON.parse(body);
  cache.put('rcTok', j.access_token, Math.max(60, Math.min(21600, (Number(j.expires_in) || 3600) - 300)));
  return j.access_token;
}

/**
 * Sends a text from the company's RingCentral number (Settings "Text messages from", else the first number on the
 * connected login that can send texts). Needs the RingCentral app's "SMS" permission.
 */
function rcSendSms_(toDigits, text) {
  let from = String(CONFIG.SMS_FROM || '').replace(/\D/g, '');
  if (from.length === 10) from = '1' + from;
  if (!from) {
    const cache = CacheService.getScriptCache();
    from = cache.get('rcSmsFrom') || '';
    if (!from) {
      const nums = rcGet_('/restapi/v1.0/account/~/extension/~/phone-number', { perPage: 100 }).records || [];
      const n = nums.find(function (x) { return (x.features || []).indexOf('SmsSender') !== -1; });
      if (!n) throw new Error('No number on the connected RingCentral login can send texts.');
      from = String(n.phoneNumber).replace(/\D/g, '');
      cache.put('rcSmsFrom', from, 21600);
    }
  }
  const res = UrlFetchApp.fetch(RC.SERVER + '/restapi/v1.0/account/~/extension/~/sms', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + rcToken_(), Accept: 'application/json' },
    payload: JSON.stringify({ from: { phoneNumber: '+' + from }, to: [{ phoneNumber: '+1' + toDigits }], text: text }),
  });
  const code = res.getResponseCode();
  if (code >= 300) throw new Error('RingCentral text failed (' + code + '): ' + res.getContentText().slice(0, 200));
  return true;
}
/** Menu: send yourself a test text, to check texting works before managers rely on it. */
function testSmsMenu() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Test a text', 'Your cell number (10 digits):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const ph = normPhone_(r.getResponseText());
  if (!ph) { ui.alert('That isn’t a 10-digit number.'); return; }
  try { rcSendSms_(ph, 'Test from the Tentwell Crew App. Sign-in codes can be texted.'); ui.alert('Sent. If it arrives, managers will get their sign-in codes by text.'); }
  catch (e) { ui.alert('The text didn’t go through:\n\n' + e.message + '\n\nUntil this works, codes go by email.'); }
}

/** One GET to the RingCentral API. Waits and retries when RingCentral says to slow down. */
function rcGet_(pathOrUrl, params) {
  const qs = Object.keys(params || {}).map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).join('&');
  const url = /^https?:/.test(pathOrUrl) ? pathOrUrl : RC.SERVER + pathOrUrl + (qs ? '?' + qs : '');
  let force = false;
  for (let attempt = 0; attempt < 6; attempt++) {
    const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + rcToken_(force), Accept: 'application/json' } });
    const code = res.getResponseCode();
    if (code === 401 && !force) { force = true; continue; }
    if (code === 429 || code === 503) {
      let wait = 60;
      const h = res.getAllHeaders();
      Object.keys(h).forEach(function (k) { if (k.toLowerCase() === 'retry-after' && Number(h[k])) wait = Number(h[k]); });
      Utilities.sleep(Math.min(65, wait) * 1000);
      continue;
    }
    const body = res.getContentText();
    if (code === 403) throw new Error('RingCentral won’t share the company call log with this login (403). The JWT has to belong to a RingCentral admin, and the app needs the "Read Call Log" permission. ' + body.slice(0, 160));
    if (code >= 300) throw new Error('RingCentral error ' + code + ': ' + body.slice(0, 200));
    return body ? JSON.parse(body) : {};
  }
  throw new Error('RingCentral kept asking to slow down. The sync will try again tonight.');
}

/** Every call in the company call log between two times (follows the pages). */
function rcFetchCalls_(fromIso, toIso) {
  const out = [];
  let url = '/restapi/v1.0/account/~/call-log', params = { dateFrom: fromIso, dateTo: toIso, view: 'Simple', type: 'Voice', perPage: 1000, page: 1 };
  for (let i = 0; i < 100; i++) {
    const j = rcGet_(url, params);
    (j.records || []).forEach(function (r) { out.push(r); });
    const next = j.navigation && j.navigation.nextPage && j.navigation.nextPage.uri;
    if (!next || !(j.records || []).length) break;
    url = next; params = null;
    Utilities.sleep(6500); // the call log allows about 10 requests a minute
  }
  return out;
}

/** A call-log record as a row for the Call Log tab. Calls between extensions aren't outside callers. */
function rcRow_(r) {
  const st = new Date(r.startTime), f = r.from || {}, t = r.to || {};
  const dir = String(r.direction || '');
  const outside = dir === 'Inbound' ? !!f.phoneNumber : dir === 'Outbound' ? !!t.phoneNumber : false;
  return [String(r.id || ''), String(r.telephonySessionId || r.sessionId || r.id || ''), dateKey_(st), Utilities.formatDate(st, tz_(), 'h:mm a'), dir,
    String(f.phoneNumber || f.extensionNumber || ''), String(f.name || ''), String(t.phoneNumber || t.extensionNumber || ''), String(t.name || ''),
    String(r.result || ''), Number(r.duration) || 0, outside ? 'Yes' : 'No'];
}

function rcLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RC.LOG_TAB);
  if (!sh) { sh = ss.insertSheet(RC.LOG_TAB); sh.getRange(1, 1, 1, RC_LOG_HEAD.length).setValues([RC_LOG_HEAD]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}

/** Adds new calls to the Call Log tab (a call already there is updated, never doubled). */
function rcSave_(records) {
  if (!records.length) return 0;
  const sh = rcLogSheet_();
  const old = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, RC_LOG_HEAD.length).getDisplayValues() : [];
  const at = {}, rows = [];
  old.forEach(function (r) { if (r[0]) { at[r[0]] = rows.length; rows.push(r); } });
  let added = 0;
  records.forEach(function (rec) {
    const r = rcRow_(rec);
    if (!r[0]) return;
    if (at[r[0]] === undefined) { at[r[0]] = rows.length; rows.push(r); added++; } else rows[at[r[0]]] = r;
  });
  rows.sort(function (a, b) { return (a[2] + a[3]).localeCompare(b[2] + b[3]) || String(a[0]).localeCompare(String(b[0])); });
  sh.getRange(2, 1, rows.length, RC_LOG_HEAD.length).setNumberFormat('@').setValues(rows);
  return added;
}

/** Counts the Call Log tab per day into the Calls tab. Repeat rows of one call (transfers, ring groups) count once. */
function rcRollup_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RC.LOG_TAB);
  if (!sh || sh.getLastRow() < 2) return 0;
  const days = {};
  const seen = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, RC_LOG_HEAD.length).getDisplayValues().forEach(function (r) {
    const dk = parseDateKey_(r[2]);
    if (!dk || r[11] !== 'Yes') return;
    const d = days[dk] || (days[dk] = { start: dk, period: 'Day', from: dk, to: dk, total: 0, answered: 0, missed: 0, vm: 0, inb: 0, outb: 0, unique: 0, callers: {} });
    const key = dk + '|' + (r[1] || r[0]);
    const res = String(r[9]).toLowerCase();
    const ok = /accepted|call connected|answered/.test(res);
    if (r[4] === 'Outbound') { if (!seen[key]) { seen[key] = 'out'; d.outb++; } return; }
    if (seen[key]) { // another row of the same inbound call: answered if any part was
      if (ok && seen[key] === 'missed') { seen[key] = 'ok'; d.answered++; d.missed--; }
      return;
    }
    seen[key] = ok ? 'ok' : 'missed';
    d.total++; d.inb++;
    if (ok) d.answered++; else { d.missed++; if (/voicemail/.test(res)) d.vm++; }
    const num = String(r[5]).replace(/\D/g, '').slice(-10);
    if (num && !d.callers[num]) { d.callers[num] = true; d.unique++; }
  });
  const rows = Object.keys(days).sort().map(function (k) { const d = days[k]; delete d.callers; return d; });
  callsSave_(rows, 'RingCentral API');
  return rows.length;
}

/** Nightly: pulls new calls (re-checking the last 3 days), counts them, refreshes the dashboard. First run backfills in steps. */
function syncRingCentral() {
  if (!rcConnected_()) return { ok: false, message: 'RingCentral is not connected.' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, message: 'A sync is already running.' };
  const p = rcProps_(), t0 = Date.now(), now = new Date();
  let added = 0, done = true;
  try {
    const cursor = p.getProperty(RC.CURSOR);
    let cur = cursor ? addDays_(new Date(cursor), -3) : addDays_(now, -RC.BACKFILL_DAYS);
    while (cur < now) {
      if (Date.now() - t0 > 240000) { done = false; break; } // keep well inside Apps Script's 6-minute limit; the rest is picked up next run
      const end = new Date(Math.min(addDays_(cur, 31).getTime(), now.getTime()));
      added += rcSave_(rcFetchCalls_(cur.toISOString(), end.toISOString()));
      p.setProperty(RC.CURSOR, end.toISOString());
      cur = end;
    }
  } finally { lock.releaseLock(); }
  rcRollup_();
  p.setProperty(RC.SYNCED, new Date().toISOString());
  clearMgrCache_();
  return { ok: true, added: added, done: done };
}

function rcEnsureTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncRingCentral'; });
  if (!has) ScriptApp.newTrigger('syncRingCentral').timeBased().atHour(RC.HOUR).everyDays(1).create();
}

/* Menu: Job Reports > Calls */
function connectRingCentral() {
  const ui = SpreadsheetApp.getUi();
  const ask = function (title, text) {
    const r = ui.prompt(title, text, ui.ButtonSet.OK_CANCEL);
    return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : null;
  };
  const id = ask('Connect RingCentral (1 of 3)', 'Paste the Client ID of your RingCentral app (developers.ringcentral.com > Console > your app > Credentials):');
  if (!id) return;
  const sec = ask('Connect RingCentral (2 of 3)', 'Paste the Client Secret:');
  if (!sec) return;
  const jwt = ask('Connect RingCentral (3 of 3)', 'Paste the JWT credential (it starts with "eyJ"). It must be made by a RingCentral admin:');
  if (!jwt) return;
  const p = rcProps_();
  const before = { id: p.getProperty(RC.ID), sec: p.getProperty(RC.SECRET), jwt: p.getProperty(RC.JWT) };
  p.setProperties({ RC_CLIENT_ID: id, RC_CLIENT_SECRET: sec, RC_JWT: jwt });
  try {
    rcToken_(true);
    rcGet_('/restapi/v1.0/account/~/call-log', { view: 'Simple', type: 'Voice', perPage: 1, dateFrom: addDays_(new Date(), -7).toISOString() });
  } catch (e) {
    // Put back what was there, so a typo doesn't break a working connection.
    if (before.id) p.setProperties({ RC_CLIENT_ID: before.id, RC_CLIENT_SECRET: before.sec, RC_JWT: before.jwt }); else [RC.ID, RC.SECRET, RC.JWT].forEach(function (k) { p.deleteProperty(k); });
    CacheService.getScriptCache().remove('rcTok');
    ui.alert('Couldn’t connect to RingCentral', String(e.message || e), ui.ButtonSet.OK);
    return;
  }
  rcEnsureTrigger_();
  mgrLog_('RingCentral connected', '', '', '', '');
  ui.alert('RingCentral connected', 'The call log syncs every night around ' + RC.HOUR + ' AM. Now loading past calls (up to about a year). This can take a few minutes. If it says there’s more to load, run Calls > Sync calls now again.', ui.ButtonSet.OK);
  syncRingCentralMenu();
}
function syncRingCentralMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const r = syncRingCentral();
    if (!r.ok) { ui.alert(r.message); return; }
    ui.alert('Calls synced', r.added + ' new calls added.' + (r.done ? ' Everything is up to date. The Manager dashboard now shows them.' : ' There’s more history to load: run Calls > Sync calls now again (or it finishes tonight).'), ui.ButtonSet.OK);
  } catch (e) { ui.alert('RingCentral sync failed', String(e.message || e), ui.ButtonSet.OK); }
}
function ringCentralStatusMenu() {
  const p = rcProps_();
  const sh = SpreadsheetApp.getActive().getSheetByName(RC.LOG_TAB);
  const last = p.getProperty(RC.SYNCED);
  SpreadsheetApp.getUi().alert('RingCentral: ' + (rcConnected_() ? 'connected' : 'NOT connected') +
    '\nLast sync: ' + (last ? Utilities.formatDate(new Date(last), tz_(), 'EEE M/d h:mm a') : 'never') +
    '\nCalls in the Call Log tab: ' + (sh && sh.getLastRow() > 1 ? sh.getLastRow() - 1 : 0) +
    '\nNightly sync: ' + (ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncRingCentral'; }) ? 'on (around ' + RC.HOUR + ' AM)' : 'off'));
}
function disconnectRingCentral() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Disconnect RingCentral?', 'The nightly call sync stops. Calls already loaded stay on the dashboard.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  [RC.ID, RC.SECRET, RC.JWT].forEach(function (k) { rcProps_().deleteProperty(k); });
  CacheService.getScriptCache().remove('rcTok');
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncRingCentral') ScriptApp.deleteTrigger(t); });
  ui.alert('RingCentral disconnected.');
}

/** Menu: removes every uploaded call row and keeps only what the RingCentral sync pulled. */
function clearUploadedCallsMenu() {
  const ui = SpreadsheetApp.getUi();
  const L = readCalls_();
  const up = L.filter(function (x) { return x.source !== 'RingCentral API'; });
  const keep = L.length - up.length;
  if (!up.length) { ui.alert('Nothing to clear', 'All call numbers already come from the RingCentral sync (' + keep + ' days).', ui.ButtonSet.OK); return; }
  const msg = 'This removes ' + up.length + ' rows that came from uploaded RingCentral files and keeps ' + keep + ' days from the automatic sync.' +
    (rcConnected_() ? '' : '\n\nRingCentral is NOT connected yet, so the Calls section will be empty until you connect it (Calls (RingCentral) > Connect RingCentral).') +
    '\n\nA copy of the tab is saved as "' + CALLS_TAB + ' (before reset)". Continue?';
  if (ui.alert('Use RingCentral only?', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CALLS_TAB);
  const old = ss.getSheetByName(CALLS_TAB + ' (before reset)');
  if (old) ss.deleteSheet(old);
  sh.copyTo(ss).setName(CALLS_TAB + ' (before reset)').hideSheet();
  sh.clearContents();
  sh.getRange(1, 1, 1, CALLS_HEAD.length).setValues([CALLS_HEAD]).setFontWeight('bold');
  if (keep) rcRollup_(); // rebuild the synced days
  PropertiesService.getScriptProperties().deleteProperty('UPLOAD_calls');
  clearMgrCache_();
  try { mgrLog_('Calls reset to RingCentral only', '', '', '', up.length + ' uploaded rows removed'); } catch (e) { /* fine */ }
  ui.alert('Done', 'Uploaded call rows removed. ' + (keep ? 'The dashboard now shows only calls synced from RingCentral.' : 'Connect RingCentral to start filling the Calls section.'), ui.ButtonSet.OK);
}
