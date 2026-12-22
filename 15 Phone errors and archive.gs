/* ============================== Phone errors ============================== */
/*
 * When something breaks on a crew phone, the phone sends a short report here and it lands in the "App Errors" tab:
 * when, which phone, who was signed in, which screen, the message and where in the code it happened.
 * Limited to 200 a hour overall and repeats of the same error from the same phone within 10 minutes are skipped.
 */
const ERRORS_TAB = 'App Errors';
const ERROR_HEADERS = ['When', 'Phone (device id)', 'Person', 'Screen', 'Kind', 'Message', 'Where in the code', 'Phone / browser', 'Had signal'];
const ERRORS_KEEP = 3000;
function logClientError(pin, e) {
  e = e || {};
  const cache = CacheService.getScriptCache();
  const hour = 'errN:' + Utilities.formatDate(new Date(), tz_(), 'yyyyMMddHH');
  const n = Number(cache.get(hour) || 0);
  if (n >= 200) return { ok: false };
  const cut = function (v, len) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').slice(0, len); };
  const msg = cut(e.msg, 500);
  const device = cut(e.device, 40);
  const dup = 'errD:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, device + '|' + msg)).slice(0, 22);
  if (cache.get(dup)) return { ok: true, repeat: true };
  cache.put(dup, '1', 600);
  cache.put(hour, String(n + 1), 3700);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { ok: false };
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), ERRORS_TAB, ERROR_HEADERS);
    const at = Number(e.at) > 0 ? new Date(Number(e.at)) : new Date();
    const safe = function (v) { const t = String(v); return /^[=+\-@]/.test(t) ? "'" + t : t; }; // never let a phone write a formula
    sh.appendRow([at, safe(device), safe(cut(e.who, 60)), safe(cut(e.view, 30)), safe(cut(e.kind, 20)), safe(msg), safe(cut(e.stack, 1500)), safe(cut(e.ua, 200)), e.online === false ? 'No' : 'Yes']);
    const last = sh.getLastRow();
    if (last > ERRORS_KEEP + 500) sh.deleteRows(2, last - 1 - ERRORS_KEEP);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ============================== Nightly archive ============================== */
/*
 * Keeps the working tabs small so the app stays fast as history piles up. Every night (2 AM) rows older than
 * the Settings-tab limits are copied to a separate "Tentwell Crew App Archive" spreadsheet (same tab names, same
 * columns) and then removed here. Nothing is deleted without being copied first. The 12-month dashboard and
 * its "vs prior 12 months" comparison need about two years of reports, so those are kept 25 months.
 */
const ARCHIVE_PLAN = [
  { tab: function () { return CONFIG.STAMPS_TAB; }, header: 'Stamped At', keep: 'KEEP_STAMPS_DAYS', unit: 'days' },
  { tab: function () { return CONFIG.REPORTS_TAB; }, header: 'Job Date', keep: 'KEEP_REPORTS_MONTHS', unit: 'months' },
  { tab: function () { return CONFIG.TRUCK_LOG_TAB; }, header: 'Date', keep: 'KEEP_REPORTS_MONTHS', unit: 'months' },
  { tab: function () { return CONFIG.TIMELINE_TAB; }, header: 'Date', keep: 'KEEP_OTHER_MONTHS', unit: 'months' },
  { tab: function () { return CONFIG.ATTENDANCE_TAB; }, header: 'Date', keep: 'KEEP_OTHER_MONTHS', unit: 'months' },
];
const ARCHIVE_MAX_ROWS = 5000; // per tab per night, so one run never hits the 6-minute limit

function archiveBook_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ARCHIVE_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* deleted or no access: make a new one */ } }
  const main = SpreadsheetApp.getActive();
  const book = SpreadsheetApp.create('Tentwell Crew App Archive');
  try {
    const parents = DriveApp.getFileById(main.getId()).getParents();
    if (parents.hasNext()) DriveApp.getFileById(book.getId()).moveTo(parents.next());
  } catch (e) { /* stays in My Drive */ }
  props.setProperty('ARCHIVE_ID', book.getId());
  return book;
}

function cutoffKey_(n, unit) {
  const d = new Date();
  if (unit === 'days') return dateKey_(addDays_(d, -n));
  return dateKey_(new Date(d.getFullYear(), d.getMonth() - n, d.getDate()));
}

/** Moves one tab's old rows to the archive. Returns how many rows moved. */
function archiveTab_(plan) {
  const ss = SpreadsheetApp.getActive();
  const name = plan.tab();
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 3) return 0;
  const keep = Number(CONFIG[plan.keep]);
  if (!(keep > 0)) return 0;
  const width = sh.getLastColumn();
  const header = sh.getRange(1, 1, 1, width).getValues()[0];
  const col = header.map(String).indexOf(plan.header);
  if (col === -1) return 0;
  const cutoff = cutoffKey_(keep, plan.unit);
  const dates = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues();

  // Old rows, grouped into runs of neighbouring rows (usually one block at the top).
  const runs = [];
  let count = 0;
  for (let i = 0; i < dates.length && count < ARCHIVE_MAX_ROWS; i++) {
    const v = dates[i][0];
    const k = v instanceof Date ? dateKey_(v) : parseDateKey_(v);
    if (!k || k >= cutoff) continue;
    const row = i + 2;
    const last = runs[runs.length - 1];
    if (last && last.start + last.n === row) last.n++;
    else runs.push({ start: row, n: 1 });
    count++;
  }
  if (!count) return 0;

  // 1) Copy to the archive (oldest first), 2) only then remove here, bottom-up so row numbers stay right.
  const book = archiveBook_();
  let arc = book.getSheetByName(name);
  if (!arc) {
    arc = book.insertSheet(name);
    arc.getRange(1, 1, 1, width).setValues([header]).setFontWeight('bold');
    arc.setFrozenRows(1);
  }
  const rows = [];
  runs.forEach(function (r) { sh.getRange(r.start, 1, r.n, width).getValues().forEach(function (x) { rows.push(x); }); });
  const at = arc.getLastRow() + 1;
  if (arc.getMaxColumns() < width) arc.insertColumnsAfter(arc.getMaxColumns(), width - arc.getMaxColumns());
  arc.getRange(at, 1, rows.length, width).setValues(rows);
  SpreadsheetApp.flush();
  if (arc.getLastRow() < at + rows.length - 1) throw new Error('Archive copy of ' + name + ' did not save; nothing was removed.');
  runs.slice().reverse().forEach(function (r) { sh.deleteRows(r.start, r.n); });
  return count;
}

/** Nightly (2 AM) trigger, and Job Reports > Archive old rows now. */
function nightlyArchive() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'busy';
  const moved = [];
  try {
    ARCHIVE_PLAN.forEach(function (plan) {
      try {
        const n = archiveTab_(plan);
        if (n) moved.push(plan.tab() + ': ' + n);
      } catch (e) { console.error('Archive ' + plan.tab() + ': ' + e); moved.push(plan.tab() + ': failed (' + e.message + ')'); }
    });
    // Keep the small lookup tabs tidy: drop switches older than 120 days, rebuild the handoff index.
    try {
      const sw = truckSwitches_();
      const cutoff = dateKey_(addDays_(new Date(), -120));
      const keep = {};
      Object.keys(sw).forEach(function (k) { if (k.split('|')[0] >= cutoff) keep[k] = sw[k]; });
      if (Object.keys(keep).length !== Object.keys(sw).length) saveTruckSwitches_(keep);
    } catch (e) { console.error('Truck switches tidy: ' + e); }
    try { rebuildHandoffIndex_(); } catch (e) { console.error('Handoff index: ' + e); }
  } finally { lock.releaseLock(); }
  // New hires get an account and people who left lose access (Homebase, or the Crew Roster without it).
  try { if (readAccounts_().length) provisionAccounts_(); } catch (e) { console.error('Accounts sync: ' + e); }
  // Trucks: 2027 IDs on the switch date, and saved records follow renames and spelling fixes.
  try { fleetNightly_(); } catch (e) { console.error('Fleet: ' + e); }
  if (moved.length) {
    try { mgrLog_('Archived old rows', '', '', '', moved.join('; ')); } catch (e) { /* fine */ }
    const c = CacheService.getScriptCache();
    ['scoreboard', 'handoff'].forEach(function (k) { c.remove(k); });
    clearMgrCache_();
  }
  return moved.length ? moved.join('\n') : 'Nothing old enough to archive.';
}

function ensureArchiveTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'nightlyArchive'; });
  if (!has) ScriptApp.newTrigger('nightlyArchive').timeBased().atHour(2).everyDays(1).create();
}

function archiveNowMenu() {
  ensureArchiveTrigger_();
  const r = nightlyArchive();
  SpreadsheetApp.getUi().alert(r === 'busy' ? 'Another update is running. Try again in a minute.' : 'Archive done.\n\n' + r +
    '\n\nKept here: Live Stamps ' + CONFIG.KEEP_STAMPS_DAYS + ' days; reports and time sheets ' + CONFIG.KEEP_REPORTS_MONTHS +
    ' months; timeline and attendance ' + CONFIG.KEEP_OTHER_MONTHS + ' months (change these on the Settings tab).');
}
function openArchiveMenu() {
  const id = PropertiesService.getScriptProperties().getProperty('ARCHIVE_ID');
  const ui = SpreadsheetApp.getUi();
  if (!id) { ui.alert('Nothing has been archived yet. The archive spreadsheet is created the first time old rows are moved.'); return; }
  const url = 'https://docs.google.com/spreadsheets/d/' + id + '/edit';
  ui.showModalDialog(HtmlService.createHtmlOutput('<p style="font-family:sans-serif">The archive is a separate spreadsheet next to this one:</p>' +
    '<p style="font-family:sans-serif"><a href="' + url + '" target="_blank">Open Tentwell Crew App Archive</a></p>').setWidth(380).setHeight(140), 'Archive');
}
