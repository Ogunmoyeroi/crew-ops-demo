/* ============================== Warehouse task board ============================== */
/*
 * Managers post warehouse tasks (wash 40 chairs, re-bag tent #12, pull Saturday's linens). Crew who are back early
 * see them on Today, take one ("I've got it"), and mark it done.
 *
 * Where it lives: the "Warehouse Tasks" tab of the Warehouse Prep_Timeline spreadsheet, next to the prep list, so
 * the warehouse manager can type tasks straight into the sheet. The board also shows the prep jobs from the
 * "Warehouse Prep Timeline" tab. An edit trigger on that spreadsheet tells the app something changed, so phones
 * and the shop TV (board.html on the home-screen site) update within seconds.
 *
 * Rows typed in the sheet get their ID, Created At and defaults filled in by the app; gray columns are the app's.
 */
const WT_TAB = 'Warehouse Tasks';
// Laid out like the Warehouse Prep Timeline tab: the first 10 columns are for people; the rest are the app's (hidden).
const WT_HEADERS = ['Task', 'Assigned To', 'Details', 'Started', 'Due Date', 'Priority', 'Initial', 'Done', 'Area', 'Note',
  'Status', 'Taken By', 'Taken At', 'Done By', 'Done At', 'Created By', 'Created At', 'ID'];
const WT_SHOWN = 10;
const WT_LAYOUT = '2';
const WT_ALIASES = { 'Due': 'Due Date' }; // older tabs
const WT_AREAS = ['Warehouse', 'Tent', 'Decor', 'Linens', 'Trucks', 'Cleaning', 'Other'];
const WT_PRIORITIES = ['Normal', 'Urgent'];
const WT_STATUSES = ['Open', 'Doing', 'Done'];
const PREP_SS_DEFAULT = ''  /* set PREP_SS_ID in Script Properties */;
const PREP_TAB = 'Warehouse Prep Timeline';
const WT_BOARD_URL = 'https://your-username.github.io/tentwell-crew/board.html';

/* ---------- The spreadsheet and tab ---------- */
let WT_BOOK = null;
function prepBookId_() { return PropertiesService.getScriptProperties().getProperty('PREP_SS_ID') || PREP_SS_DEFAULT; }
function wtBook_() {
  if (WT_BOOK) return WT_BOOK;
  try { WT_BOOK = SpreadsheetApp.openById(prepBookId_()); } catch (e) {
    throw new Error('The app can’t open the Warehouse Prep_Timeline sheet. The Google account the app runs as needs edit access to it.');
  }
  return WT_BOOK;
}
function wtSheet_() {
  const ss = wtBook_();
  let sh = ss.getSheetByName(WT_TAB);
  if (!sh) return wtCreateTab_(ss);
  const H = wtCols_(sh);
  if (H['Started'] == null && H['Status'] != null) return wtRelayout_(ss, sh);
  const missing = WT_HEADERS.filter(function (h) { return H[h] == null; });
  if (missing.length) {
    let c = sh.getLastColumn();
    if (sh.getMaxColumns() < c + missing.length) sh.insertColumnsAfter(sh.getMaxColumns(), c + missing.length - sh.getMaxColumns());
    missing.forEach(function (h) { c++; sh.getRange(1, c).setValue(h).setFontWeight('bold'); });
    WT_COLS = null;
  }
  return sh;
}
let WT_COLS = null;
function wtCols_(sh) {
  if (WT_COLS) return WT_COLS;
  const o = {};
  if (sh.getLastColumn() > 0) sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach(function (h, i) {
    let k = String(h || '').replace(/\s+/g, ' ').trim(); k = WT_ALIASES[k] || k;
    if (k && o[k] == null) o[k] = i;
  });
  return (WT_COLS = o);
}
function wtBox_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
/** Turns rows (objects keyed by header) into sheet rows in WT_HEADERS order, with the checkboxes set from Status. */
function wtGrid_(list) {
  return list.map(function (o) {
    const st = wtPick_(o['Status'], WT_STATUSES, 'Open');
    return WT_HEADERS.map(function (h) {
      if (h === 'Started') return st !== 'Open';
      if (h === 'Done') return st === 'Done';
      if (h === 'Status') return st;
      const v = o[h];
      return v == null ? '' : v;
    });
  });
}
/** First use: makes the tab in the same style as the Warehouse Prep Timeline tab. */
function wtCreateTab_(ss, at) {
  const sh = ss.insertSheet(WT_TAB, at != null ? at : Math.min(1, ss.getNumSheets()));
  WT_COLS = null;
  wtStyle_(sh);
  try { wtSetNames_(sh); } catch (e) { /* names dropdown is added on the next manager visit */ }
  wtMoveOld_(sh);
  return sh;
}
function wtStyle_(sh) {
  const n = WT_HEADERS.length, rows = Math.max(sh.getMaxRows(), 300);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() > n) sh.deleteColumns(n + 1, sh.getMaxColumns() - n);
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  const NAVY = '#1f3864';
  sh.getRange(1, 1, 1, n).setValues([WT_HEADERS]).setFontWeight('bold').setFontSize(10).setBackground(NAVY).setFontColor('#ffffff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 34);
  [250, 135, 300, 80, 95, 85, 60, 80, 110, 200, 80, 110, 120, 110, 120, 100, 120, 140].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  const body = function (col, k) { return sh.getRange(2, col, rows - 1, k || 1); };
  body(1, n).setFontSize(10).setVerticalAlignment('middle');
  body(1, 3).setWrap(true);
  body(10).setWrap(true);
  [4, 6, 7, 8, 9].forEach(function (c) { body(c).setHorizontalAlignment('center'); });
  body(5).setHorizontalAlignment('right');
  const list = function (vals, strict) { return SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(!strict).build(); };
  body(4).insertCheckboxes();
  body(8).insertCheckboxes();
  body(5).setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Pick a date').build()).setNumberFormat('m/d/yyyy');
  body(6).setDataValidation(list(WT_PRIORITIES, true));
  body(9).setDataValidation(list(WT_AREAS, true));
  body(11).setDataValidation(list(WT_STATUSES, true));
  [13, 15, 17].forEach(function (c) { body(c).setNumberFormat('m/d h:mm am/pm'); });
  // Light blue and white rows, like the prep list; filter buttons in the header like a table.
  try { sh.getBandings().forEach(function (b) { b.remove(); }); } catch (e) { /* none */ }
  try { sh.getRange(1, 1, rows, WT_SHOWN).applyRowBanding(SpreadsheetApp.BandingTheme.BLUE, true, false).setHeaderRowColor(NAVY).setFirstRowColor('#ffffff').setSecondRowColor('#deeaf6'); } catch (e) { /* banding is a nice-to-have */ }
  try { if (sh.getFilter()) sh.getFilter().remove(); sh.getRange(1, 1, rows, WT_SHOWN).createFilter(); } catch (e) { /* fine */ }
  const rowR = sh.getRange(2, 1, rows - 1, WT_SHOWN), areaR = body(9);
  const rule = function () { return SpreadsheetApp.newConditionalFormatRule(); };
  const AREA = { Warehouse: ['#0b8043', '#ffffff'], Tent: ['#b7e1cd', '#0d3d23'], Decor: ['#ffe599', '#5c4400'], Linens: ['#c9daf8', '#1c3a6e'],
    Trucks: ['#fce5cd', '#7a3b00'], Cleaning: ['#d9d2e9', '#3d2a66'], Other: ['#e7e6e6', '#3c4043'] };
  const rules = Object.keys(AREA).map(function (a) { return rule().whenTextEqualTo(a).setBackground(AREA[a][0]).setFontColor(AREA[a][1]).setBold(true).setRanges([areaR]).build(); });
  rules.push(
    rule().whenFormulaSatisfied('=AND($A2<>"",$H2=TRUE)').setBackground('#efefef').setFontColor('#999999').setStrikethrough(true).setRanges([rowR]).build(),
    rule().whenFormulaSatisfied('=AND($A2<>"",ISNUMBER($E2),$E2<TODAY())').setBackground('#f4cccc').setRanges([rowR]).build(),
    rule().whenFormulaSatisfied('=AND($A2<>"",$F2="Urgent")').setBackground('#fce5cd').setRanges([rowR]).build(),
    rule().whenFormulaSatisfied('=AND($A2<>"",$D2=TRUE)').setBackground('#fff2cc').setRanges([rowR]).build());
  sh.setConditionalFormatRules(rules);
  sh.getRange(1, 1).setNote('Type a task in any empty row. It shows on the crew board and the shop TV within seconds.\n\n' +
    'Tick Started when someone is on it and Done when it’s finished. Initial fills in by itself when a task is marked done in the app.\n' +
    'Red row = past its due date. Peach = urgent. Yellow = started. Gray = done.');
  sh.hideColumns(WT_SHOWN + 1, n - WT_SHOWN);
  PropertiesService.getScriptProperties().setProperty('WT_LAYOUT', WT_LAYOUT);
}
/** The tab from v140 (Status dropdown) becomes the prep-style layout. The old tab is kept, renamed and hidden. */
function wtRelayout_(ss, old) {
  const OH = wtCols_(old);
  const last = old.getLastRow();
  const vals = last > 1 ? old.getRange(2, 1, last - 1, old.getLastColumn()).getValues() : [];
  const list = vals.map(function (r) { const o = {}; Object.keys(OH).forEach(function (h) { o[h] = r[OH[h]]; }); return o; })
    .filter(function (o) { return String(o['Task'] || '').trim(); });
  const at = old.getIndex() - 1;
  let name = WT_TAB + ' (old layout)', i = 2;
  while (ss.getSheetByName(name)) name = WT_TAB + ' (old layout ' + (i++) + ')';
  old.setName(name);
  WT_COLS = null;
  PropertiesService.getScriptProperties().setProperty('WT_MOVED', '1');
  const sh = wtCreateTab_(ss, at);
  if (list.length) sh.getRange(2, 1, list.length, WT_HEADERS.length).setValues(wtGrid_(list));
  try { old.hideSheet(); } catch (e) { /* fine */ }
  WT_COLS = null;
  return sh;
}
/** One time: tasks saved on the old tab (Schedule 2026) move to the new one; the old tab is renamed, not deleted. */
function wtMoveOld_(sh) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('WT_MOVED') === '1') return;
  let ss = null;
  try { ss = SpreadsheetApp.getActive(); } catch (e) { ss = null; }
  const old = ss && ss.getId() !== wtBook_().getId() ? ss.getSheetByName(WT_TAB) : null;
  if (old && old.getLastRow() > 1) {
    const OH = colIndex_(old);
    const list = old.getRange(2, 1, old.getLastRow() - 1, old.getLastColumn()).getValues()
      .map(function (r) { const o = {}; Object.keys(OH).forEach(function (h) { o[WT_ALIASES[h] || h] = r[OH[h]]; }); return o; })
      .filter(function (o) { return String(o['Task'] || '').trim(); });
    if (list.length) sh.getRange(2, 1, list.length, WT_HEADERS.length).setValues(wtGrid_(list));
    try { old.setName(WT_TAB + ' (moved)'); } catch (e) { /* a tab with that name already exists */ }
  }
  props.setProperty('WT_MOVED', '1');
}
/** The Assigned To dropdown: everyone with an active account (typing another name is still allowed). */
function wtNames_() {
  try {
    return readAccounts_().filter(function (a) { return a.name && a.status !== 'Disabled'; }).map(function (a) { return a.name; })
      .filter(function (n, i, a) { return a.indexOf(n) === i; }).sort();
  } catch (e) { return []; }
}
function wtSetNames_(sh) {
  const names = wtNames_();
  if (!names.length) return;
  const H = wtCols_(sh);
  sh.getRange(2, H['Assigned To'] + 1, sh.getMaxRows() - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(names.slice(0, 480), true).setAllowInvalid(true).build());
}

/* ---------- Reading tasks (and tidying rows typed in the sheet) ---------- */
function wtNewId_() { return 'T' + Utilities.formatDate(new Date(), tz_(), 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10); }
function wtPick_(v, list, dflt) {
  const s = String(v == null ? '' : v).trim().toLowerCase();
  if (!s) return dflt;
  for (let i = 0; i < list.length; i++) if (list[i].toLowerCase() === s) return list[i];
  if (list === WT_STATUSES) { if (/progress|taken|working/.test(s)) return 'Doing'; if (/complete|finished|✓|yes/.test(s)) return 'Done'; return 'Open'; }
  return dflt;
}
function wtRead_() {
  const sh = wtSheet_(), H = wtCols_(sh);
  const last = sh.getLastRow();
  const out = { sh: sh, H: H, rows: [], fixes: [] };
  if (last < 2) return out;
  const vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  const now = new Date();
  vals.forEach(function (r, i) {
    const o = { row: i + 2 };
    WT_HEADERS.forEach(function (h) { o[h] = H[h] != null ? r[H[h]] : ''; });
    if (!String(o['Task'] || '').trim()) return;
    ['Assigned To', 'Taken By', 'Done By', 'Created By'].forEach(function (h) { o[h] = String(o[h] || '').trim(); });
    const fix = function (h, v) { o[h] = v; out.fixes.push([o.row, H[h] + 1, v]); };
    if (!String(o['ID']).trim()) { fix('ID', wtNewId_()); o._new = true; if (!(o['Created At'] instanceof Date)) fix('Created At', now); if (!o['Created By']) fix('Created By', 'Sheet'); }
    // The checkboxes are what people tick; Status follows them.
    const st = wtBox_(o['Done']) ? 'Done' : wtBox_(o['Started']) ? 'Doing' : 'Open';
    if (st !== o['Status']) fix('Status', st);
    if (st === 'Done' && !wtBox_(o['Started'])) fix('Started', true);
    const pr = wtPick_(o['Priority'], WT_PRIORITIES, 'Normal'); if (pr !== o['Priority']) fix('Priority', pr);
    if (!String(o['Area']).trim()) fix('Area', 'Warehouse');
    if (st === 'Doing') {
      if (!o['Taken By'] && o['Assigned To']) fix('Taken By', o['Assigned To']);
      if (!(o['Taken At'] instanceof Date)) fix('Taken At', now);
      if (o['Done At'] || o['Done By']) { fix('Done At', ''); fix('Done By', ''); }
    } else if (st === 'Done') {
      if (!(o['Done At'] instanceof Date)) fix('Done At', now);
      if (!o['Done By'] && (o['Taken By'] || o['Assigned To'])) fix('Done By', o['Taken By'] || o['Assigned To']);
      if (!String(o['Initial'] || '').trim() && o['Done By']) fix('Initial', wtInitials_(o['Done By']));
    } else {
      if (o['Taken By'] || o['Taken At']) { fix('Taken By', ''); fix('Taken At', ''); }
      if (o['Done By'] || o['Done At']) { fix('Done By', ''); fix('Done At', ''); }
    }
    out.rows.push(o);
  });
  return out;
}
function wtWrite_(sh, fixes) { fixes.forEach(function (f) { sh.getRange(f[0], f[1]).setValue(f[2]); }); }
/** All tasks. Pass locked=true when the caller already holds the script lock. */
function wtRows_(locked) {
  const res = wtRead_();
  if (!res.fixes.length) return res.rows;
  if (locked) { wtWrite_(res.sh, res.fixes); return res.rows; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return res.rows.filter(function (o) { return !o._new; });
  try { const again = wtRead_(); wtWrite_(again.sh, again.fixes); return again.rows; } finally { lock.releaseLock(); }
}
function wtDueKey_(v) { return v instanceof Date ? dateKey_(v) : (parseDateKey_(String(v || '')) || ''); }
function wtPublic_(o) {
  const due = wtDueKey_(o['Due Date']);
  return { id: String(o['ID']), task: String(o['Task']), details: String(o['Details'] || ''), area: String(o['Area'] || ''), assigned: String(o['Assigned To'] || ''),
    due: due, dueLabel: due ? niceDate_(due) : '', urgent: o['Priority'] === 'Urgent', status: o['Status'] || 'Open', by: String(o['Created By'] || ''),
    takenBy: String(o['Taken By'] || ''), takenAt: shopWhen_(o['Taken At']), doneBy: String(o['Done By'] || ''), doneAt: shopWhen_(o['Done At']),
    doneDay: o['Done At'] instanceof Date ? dateKey_(o['Done At']) : '', note: String(o['Note'] || ''), created: shopWhen_(o['Created At']) };
}

/** Shop time stamps: day, date and time ("Thu 12/17 9:02 AM"). */
function shopWhen_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'EEE M/d h:mm a') : String(v || '').trim(); }

/* ---------- Prep jobs (the Warehouse Prep Timeline tab) ---------- */
function prepSheet_() { const ss = wtBook_(); return ss.getSheetByName(PREP_TAB) || ss.getSheets()[0]; }
function prepCols_(sh) {
  const norm = function (s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); };
  const hs = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(norm);
  const find = function (re) { for (let i = 0; i < hs.length; i++) if (re.test(hs[i])) return i; return null; };
  return { contract: find(/^contract/), job: find(/^job name|^job$/), task: find(/^task|^items/), prep: find(/^prep start$/), fin: find(/^final date/),
    del: find(/^delivery date/), initial: find(/^initial/), check: find(/^manager check$/), cat: find(/^category/), prepAt: find(/^prep started/), checkAt: find(/^manager checked/), initAt: find(/^initialed/) };
}
function prepJobs_() {
  const sh = prepSheet_();
  const last = sh.getLastRow();
  if (last < 2 || sh.getLastColumn() < 2) return [];
  const C = prepCols_(sh);
  const n = last - 1, w = sh.getLastColumn();
  const vals = sh.getRange(2, 1, n, w).getValues();
  const shown = sh.getRange(2, 1, n, w).getDisplayValues();
  let links = [], forms = [];
  if (C.contract != null) {
    try { links = sh.getRange(2, C.contract + 1, n, 1).getRichTextValues(); } catch (e) { links = []; }
    try { forms = sh.getRange(2, C.contract + 1, n, 1).getFormulas(); } catch (e) { forms = []; }
  }
  const val = function (r, k) { return C[k] == null ? '' : r[C[k]]; };
  const out = [];
  vals.forEach(function (r, i) {
    const contract = C.contract == null ? '' : String(shown[i][C.contract] || '').trim();
    const job = String(val(r, 'job') || '').trim();
    if (!contract && !job) return;
    let url = '';
    const rt = links[i] && links[i][0];
    if (rt) { url = rt.getLinkUrl() || ''; if (!url) { const runs = rt.getRuns(); for (let k = 0; k < runs.length && !url; k++) url = runs[k].getLinkUrl() || ''; } }
    if (!url && forms[i] && forms[i][0]) { const m = String(forms[i][0]).match(/HYPERLINK\(\s*"([^"]+)"/i); if (m) url = m[1]; }
    const items = String(val(r, 'task') || '').split(/\r?\n/).map(function (line) {
      const sub = /^\s*[•·\-*]/.test(line);
      return { t: line.replace(/^[\s•·\-*]+/, '').trim(), sub: sub };
    }).filter(function (x) { return x.t; });
    const fin = wtDueKey_(val(r, 'fin')), del = wtDueKey_(val(r, 'del'));
    const num = (contract.match(/#\s*(\d{6,})/) || [])[1] || '';
    // "(CPU)" next to the name in the sheet = a customer pick-up (prep it for the customer, not a truck).
    const CPU_RE = /\s*\(?\b(CPU|customer pick[\s-]?up|will[\s-]?call)\b\)?/i;
    const cpu = CPU_RE.test(job) || CPU_RE.test(contract);
    out.push({ r: i + 2, key: contract || job, num: num, url: /^https?:\/\//.test(url) ? url : '', cpu: cpu, job: (job || contract.replace(/\s*\(#\d+\)\s*$/, '')).replace(CPU_RE, '').trim(),
      title: (contract.replace(/\s*\(#\d+\)\s*$/, '') || job).replace(CPU_RE, '').trim(), items: items.slice(0, 40), more: Math.max(0, items.length - 40),
      cat: String(val(r, 'cat') || '').trim(), fin: fin, finLabel: fin ? niceDate_(fin) : '', del: del, delLabel: del ? niceDate_(del) : '',
      prep: val(r, 'prep') === true, check: val(r, 'check') === true, initial: String(val(r, 'initial') || '').trim(),
      prepAt: C.prepAt == null ? '' : shopWhen_(r[C.prepAt]), checkAt: C.checkAt == null ? '' : shopWhen_(r[C.checkAt]), initAt: C.initAt == null ? '' : shopWhen_(r[C.initAt]) });
  });
  out.sort(function (a, b) { return (a.check - b.check) || String(a.fin || '9').localeCompare(String(b.fin || '9')) || String(a.del || '9').localeCompare(String(b.del || '9')); });
  return out;
}

/* ---------- Live updates ---------- */
function wtVer_() { return PropertiesService.getScriptProperties().getProperty('WT_VER') || '0'; }
function wtBump_() {
  PropertiesService.getScriptProperties().setProperty('WT_VER', String(Date.now()));
  bumpVersion_('activity', true);
}
/** Installable edit/change trigger on the Warehouse Prep_Timeline spreadsheet (made once, by ensureWtTrigger_). */
function onWarehouseBookEdit(e) {
  try {
    if (e && e.range) {
      const name = e.range.getSheet().getName();
      if (name === WT_TAB) {
        const lock = LockService.getScriptLock();
        if (lock.tryLock(10000)) { try { wtRows_(true); } finally { lock.releaseLock(); } }
      } else if (name !== PREP_TAB && name !== COR_TAB) return;
    }
  } catch (err) { console.error('Warehouse sheet edit: ' + err); }
  wtBump_();
}
/*
 * Safety net for the edit trigger: about once a minute (when anyone's app checks for updates) the two tabs are read
 * and compared with last time. If the sheet changed and the trigger missed it, the app is told anyway. So an edit
 * in the sheet reaches the phones and the TV within about a minute even when the trigger isn't working.
 */
function wtWatch_(force) {
  try {
    const cache = CacheService.getScriptCache();
    if (!force && cache.get('wtwatch')) return;
    cache.put('wtwatch', '1', 50);
    const ss = wtBook_();
    const parts = [];
    [PREP_TAB, WT_TAB, COR_TAB].forEach(function (n) {
      const sh = ss.getSheetByName(n);
      if (sh && sh.getLastRow() > 0 && sh.getLastColumn() > 0) parts.push(n + ':' + JSON.stringify(sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues()));
    });
    const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, parts.join('|'), Utilities.Charset.UTF_8));
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('WT_HASH') !== h) { props.setProperty('WT_HASH', h); wtBump_(); }
  } catch (e) { console.error('Warehouse sheet check: ' + e); }
}
function ensureWtTrigger_() {
  const props = PropertiesService.getScriptProperties();
  const id = prepBookId_();
  // Re-checked every few hours: a trigger that was removed or broke gets made again.
  const cache = CacheService.getScriptCache();
  if (props.getProperty('WT_TRIGGER') === id && cache.get('wttrigok')) return;
  const mine = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'onWarehouseBookEdit'; });
  mine.filter(function (t) { return t.getTriggerSourceId() !== id; }).forEach(function (t) { ScriptApp.deleteTrigger(t); });
  if (!mine.some(function (t) { return t.getTriggerSourceId() === id; })) {
    ScriptApp.newTrigger('onWarehouseBookEdit').forSpreadsheet(id).onEdit().create();
    ScriptApp.newTrigger('onWarehouseBookEdit').forSpreadsheet(id).onChange().create();
  }
  props.setProperty('WT_TRIGGER', id);
  cache.put('wttrigok', '1', 21600);
}

/* ---------- The board (shared by phones and the shop TV, rebuilt only after a change) ---------- */
function wtBoard_() {
  const ck = 'wtboard:' + wtVer_();
  const hit = getBig_(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const since = addDays_(new Date(), -2);
  const rows = wtRows_().filter(function (o) { return o['Status'] !== 'Done' || (o['Done At'] instanceof Date && o['Done At'] >= since); });
  const order = function (o) { return (o['Status'] === 'Done' ? 2 : 0) + (o['Priority'] === 'Urgent' ? 0 : 0.5); };
  rows.sort(function (a, b) {
    return order(a) - order(b) || String(wtDueKey_(a['Due Date']) || '9').localeCompare(String(wtDueKey_(b['Due Date']) || '9')) ||
      ((a['Created At'] instanceof Date ? a['Created At'].getTime() : 0) - (b['Created At'] instanceof Date ? b['Created At'].getTime() : 0));
  });
  let prep = [], prepErr = '';
  try { prep = prepJobs_(); } catch (e) { prepErr = String(e.message || e); }
  const ss = wtBook_();
  const b = { v: wtVer_(), tasks: rows.map(wtPublic_), prep: prep, prepErr: prepErr,
    sheetUrl: ss.getUrl() + '#gid=' + wtSheet_().getSheetId(), prepUrl: ss.getUrl() + '#gid=' + prepSheet_().getSheetId(),
    at: Utilities.formatDate(new Date(), tz_(), 'h:mm a'), today: dateKey_(new Date()) };
  try { putBig_(ck, JSON.stringify(b), 300); } catch (e) { /* fine */ }
  return b;
}

/** The Tasks screen: open and in-progress tasks, what was finished in the last 2 days, and the prep jobs. */
function getTasks(pin, mpin) {
  checkPin_(pin);
  let canAdd = false;
  try { canAdd = !!mpin && can_(mpin, 'tasks'); } catch (e) { canAdd = false; }
  try { ensureWtTrigger_(); } catch (e) { console.error('Warehouse trigger: ' + e); }
  wtWatch_();
  const b = wtBoard_();
  const out = { canAdd: canAdd, areas: WT_AREAS, me: CURRENT_USER_ || '', tasks: b.tasks, prep: b.prep, prepErr: b.prepErr, today: b.today, at: shopWhen_(new Date()) };
  try { out.orders = corBoard_(); } catch (e) { out.orders = []; out.ordersErr = String(e.message || e); }
  try { const hints = corTruckHints_(out.orders); out.orders.forEach(function (o) { if (hints[o.id]) o.sched = hints[o.id]; }); } catch (e) { /* hints are extra */ }
  if (canAdd) {
    out.names = wtNames_();
    out.sheetUrl = b.sheetUrl;
    out.prepUrl = b.prepUrl;
    const cache = CacheService.getScriptCache();
    if (!cache.get('wtnames')) { try { wtSetNames_(wtSheet_()); cache.put('wtnames', '1', 21600); } catch (e) { /* next time */ } }
  }
  return out;
}

/* ---------- Changes from the app ---------- */
function wtInitials_(name) { return String(name || '').split(/\s+/).filter(Boolean).map(function (w) { return w[0].toUpperCase(); }).join('').slice(0, 3); }
function wtSet_(sh, H, o, h, v) {
  sh.getRange(o.row, H[h] + 1).setValue(v); o[h] = v;
  if (h === 'Status') {
    const started = v !== 'Open', done = v === 'Done';
    if (H['Started'] != null && wtBox_(o['Started']) !== started) { sh.getRange(o.row, H['Started'] + 1).setValue(started); o['Started'] = started; }
    if (H['Done'] != null && wtBox_(o['Done']) !== done) { sh.getRange(o.row, H['Done'] + 1).setValue(done); o['Done'] = done; }
    if (!done && H['Initial'] != null && o['Initial']) { sh.getRange(o.row, H['Initial'] + 1).setValue(''); o['Initial'] = ''; }
  }
  if (h === 'Done By' && v && H['Initial'] != null && !String(o['Initial'] || '').trim()) { const i = wtInitials_(v); sh.getRange(o.row, H['Initial'] + 1).setValue(i); o['Initial'] = i; }
}
function wtFields_(t, me) {
  const due = parseDateKey_(t.due) || '';
  return { 'Task': String(t.task || '').trim().slice(0, 200), 'Details': String(t.details || '').trim().slice(0, 1000),
    'Area': WT_AREAS.indexOf(t.area) !== -1 ? t.area : 'Warehouse', 'Assigned To': String(t.assigned || '').trim().slice(0, 60),
    'Due Date': due ? keyToDate_(due) : '', 'Priority': t.urgent ? 'Urgent' : 'Normal' };
}
function addTask(pin, mpin, t) {
  checkPin_(pin);
  requireCan_(mpin, 'tasks');
  const me = whoIs_(mpin);
  t = t || {};
  const f = wtFields_(t);
  if (!f['Task']) return { ok: false, message: 'Say what needs to be done.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = wtSheet_(), H = wtCols_(sh);
    const rec = Object.assign(f, { 'ID': wtNewId_(), 'Created At': new Date(), 'Created By': me.name || String(t.by || '').slice(0, 60) || 'Manager', 'Status': 'Open',
      'Taken By': '', 'Taken At': '', 'Done By': '', 'Done At': '', 'Note': '' });
    rec['Started'] = false; rec['Done'] = false; rec['Initial'] = '';
    const row = new Array(sh.getLastColumn()).fill('');
    WT_HEADERS.forEach(function (h) { if (H[h] != null) row[H[h]] = rec[h]; });
    // Checkbox rows count as filled, so the next free row is the one after the last task.
    const at = wtRead_().rows.reduce(function (m, o) { return Math.max(m, o.row); }, 1) + 1;
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    wtBump_();
    return { ok: true, task: wtPublic_(rec), message: 'Task posted' };
  } finally { lock.releaseLock(); }
}
/** Managers: change any part of a task (text, area, who it's for, due date, urgency, status). */
function editTask(pin, mpin, id, t) {
  checkPin_(pin);
  requireCan_(mpin, 'tasks');
  const me = whoIs_(mpin).name || 'Manager';
  t = t || {};
  const f = wtFields_(t);
  if (!f['Task']) return { ok: false, message: 'Say what needs to be done.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = wtRows_(true);
    const o = rows.find(function (x) { return x['ID'] === id; });
    if (!o) return { ok: false, message: 'That task is gone. Refresh.' };
    const sh = wtSheet_(), H = wtCols_(sh);
    Object.keys(f).forEach(function (h) { if (String(o[h]) !== String(f[h])) wtSet_(sh, H, o, h, f[h]); });
    const st = wtPick_(t.status, WT_STATUSES, o['Status']);
    if (st !== o['Status']) {
      wtSet_(sh, H, o, 'Status', st);
      if (st === 'Open') ['Taken By', 'Taken At', 'Done By', 'Done At'].forEach(function (h) { wtSet_(sh, H, o, h, ''); });
      if (st === 'Doing') { wtSet_(sh, H, o, 'Taken By', o['Taken By'] || o['Assigned To'] || me); wtSet_(sh, H, o, 'Taken At', new Date()); wtSet_(sh, H, o, 'Done By', ''); wtSet_(sh, H, o, 'Done At', ''); }
      if (st === 'Done') { wtSet_(sh, H, o, 'Done By', o['Taken By'] || o['Assigned To'] || me); wtSet_(sh, H, o, 'Done At', new Date()); }
    }
    wtBump_();
    return { ok: true, task: wtPublic_(o), message: 'Task updated' };
  } finally { lock.releaseLock(); }
}
/** take / untake / done / reopen (anyone signed in); remove (managers). */
function updateTask(pin, mpin, id, action, name, note) {
  checkPin_(pin);
  const who = CURRENT_USER_ || (CURRENT_ACCT_ && CURRENT_ACCT_.name) || String(name || '').trim().slice(0, 60);
  if (!who && action !== 'remove') return { ok: false, needName: true, message: 'Pick your name first, so the board shows who has it.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = wtRows_(true).find(function (x) { return x['ID'] === id; });
    if (!o) return { ok: false, message: 'That task is gone. Refresh.' };
    const sh = wtSheet_(), H = wtCols_(sh);
    const set = function (h, v) { wtSet_(sh, H, o, h, v); };
    if (action === 'take') {
      if (o['Status'] === 'Doing' && o['Taken By'] && o['Taken By'] !== who) return { ok: false, message: o['Taken By'] + ' already has it.' };
      set('Status', 'Doing'); set('Taken By', who); set('Taken At', new Date());
    } else if (action === 'untake') {
      set('Status', 'Open'); set('Taken By', ''); set('Taken At', '');
    } else if (action === 'done') {
      set('Status', 'Done'); set('Done By', who); set('Done At', new Date()); if (note) set('Note', String(note).slice(0, 300));
      if (!o['Taken By']) { set('Taken By', who); }
    } else if (action === 'reopen') {
      set('Status', 'Open'); set('Taken By', ''); set('Taken At', ''); set('Done By', ''); set('Done At', '');
    } else if (action === 'remove') {
      requireCan_(mpin, 'tasks');
      sh.deleteRow(o.row);
      wtBump_();
      return { ok: true, removed: true, message: 'Task removed' };
    } else throw new Error('Unknown action.');
    wtBump_();
    return { ok: true, task: wtPublic_(o), message: action === 'done' ? 'Nice. Marked done.' : action === 'take' ? 'It’s yours.' : 'Updated' };
  } finally { lock.releaseLock(); }
}
/** Managers: tick or untick Prep Start on a prep job (also stamps the Prep Started time, like editing the sheet does). */
function setPrepStart(pin, mpin, row, key, on) {
  checkPin_(pin);
  requireCan_(mpin, 'tasks');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = prepSheet_(), C = prepCols_(sh);
    if (C.prep == null) return { ok: false, message: 'The prep sheet has no Prep Start column.' };
    row = Number(row);
    if (!(row >= 2 && row <= sh.getLastRow())) return { ok: false, message: 'That job moved. Refresh.' };
    const shown = sh.getRange(row, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    const here = String((C.contract != null && shown[C.contract]) || (C.job != null && shown[C.job]) || '').trim();
    if (here !== String(key || '').trim()) return { ok: false, message: 'That job moved. Refresh.' };
    sh.getRange(row, C.prep + 1).setValue(!!on);
    if (C.prepAt != null) sh.getRange(row, C.prepAt + 1).setValue(on ? new Date() : '');
    wtBump_();
    return { ok: true, message: on ? 'Prep started' : 'Prep start cleared' };
  } finally { lock.releaseLock(); }
}

/* ---------- The shop TV (read-only board, opened with a secret link instead of a sign-in) ---------- */
function tvCheck_(key) {
  const k = PropertiesService.getScriptProperties().getProperty('WT_TV_KEY');
  if (!k || String(key || '') !== k) throw new Error('BOARD');
}
function getShopBoardLink(pin, mpin, reset) {
  checkPin_(pin);
  requireCan_(mpin, 'tasks');
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('WT_TV_KEY');
  if (!k || reset) { k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); props.setProperty('WT_TV_KEY', k); }
  try { ensureWtTrigger_(); } catch (e) { console.error('Warehouse trigger: ' + e); }
  return { url: WT_BOARD_URL + '#k=' + k, reset: !!reset };
}
/** The cheap "anything new?" check the TV makes every few seconds. */
function shopBoardVer(key) { tvCheck_(key); wtWatch_(); return wtVer_(); }
function getShopBoard(key) {
  tvCheck_(key);
  const b = wtBoard_();
  const today = dateKey_(new Date());
  return { v: b.v, at: Utilities.formatDate(new Date(), tz_(), 'h:mm a'), today: today, prepErr: b.prepErr ? 'The prep list couldn’t be read.' : '',
    tasks: b.tasks.filter(function (t) { return t.status !== 'Done' || t.doneDay === today; })
      .map(function (t) { return { id: t.id, task: t.task, details: t.details, area: t.area, assigned: t.assigned, due: t.due, dueLabel: t.dueLabel, urgent: t.urgent, status: t.status, takenBy: t.takenBy, doneBy: t.doneBy, doneAt: t.doneAt }; }),
    prep: b.prep.map(function (p) { return { key: p.key, job: p.job, title: p.title, items: p.items, more: p.more, cat: p.cat, fin: p.fin, finLabel: p.finLabel, del: p.del, delLabel: p.delLabel, prep: p.prep, check: p.check }; }) };
}

/** Count for the Today screen and the Operations board. */
function openTaskCount_() {
  try { return wtBoard_().tasks.filter(function (t) { return t.status !== 'Done'; }).length; } catch (e) { return 0; }
}
/** The Shop tab's badge: customer orders for today or late, plus open tasks. */
function shopDueCount_() {
  let n = openTaskCount_();
  try { n += corBoard_().filter(function (o) { return !o.done && !o.truck && (o.today || o.late); }).length; } catch (e) { /* tasks only */ }
  return n;
}
