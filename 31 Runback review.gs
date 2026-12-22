/* ============================== Runback review (Operations) ============================== */
/*
 * Managers see every runback counted on the dashboard (job reports, the Report a runback button and the uploaded
 * runback log, each counted once per day + contract) and can change which department caused it, for example when a
 * department disputes one or it was really the client. Each change is written back where the runback lives and
 * logged in the "Runback Changes" tab (who changed it, from what, to what, and why).
 * "Client" and "Not sure" never count against a department's success rate or a crew's score.
 */
const RBC_TAB = 'Runback Changes';
const RBC_HEADERS = ['Changed At', 'Source', 'Ref', 'Job Date', 'Contract #', 'Job', 'From', 'To', 'Changed By', 'Why'];
const RB_REVIEW_DAYS = { '30': 30, '90': 90, '180': 180 };
const RB_DEPT_CHOICES = ['Delivery', 'Warehouse', 'Tent', 'Decor', 'Custom Decor', 'Sales', 'Logistics', 'Client', 'Not sure'];

function rbcRows_() {
  try { return sheetRows_(RBC_TAB, RBC_HEADERS); } catch (e) { return []; }
}
/** The latest change for each runback: { 'button|RB-..': {from, to, by, at, why} }. */
function rbcLatest_() {
  const out = {};
  rbcRows_().forEach(function (o) {
    const k = String(o['Source']) + '|' + String(o['Ref']).replace(/^'/, '');
    out[k] = { from: String(o['From'] || ''), to: String(o['To'] || ''), by: String(o['Changed By'] || ''), at: fmtWhen_(o['Changed At']), why: String(o['Why'] || '') };
  });
  return out;
}

/** Every counted runback in the last 30, 90 or 180 days, newest first, with what the filters need. */
function getRunbackReview(mpin, period) {
  if (!can_(mpin, 'runbacks')) requireCan_(mpin, 'rblist');
  const days = RB_REVIEW_DAYS[String(period)] || 30;
  const list = runbackList_(dateKey_(addDays_(new Date(), -days)), dateKey_(new Date()));
  const counts = {};
  list.forEach(function (o) { (deptNames_(o.dept).length ? deptNames_(o.dept) : ['Not set']).forEach(function (d) { counts[d] = (counts[d] || 0) + 1; }); });
  return { period: String(days), days: days, list: list, choices: RB_DEPT_CHOICES, types: RB_TYPES_TW, itemTypes: RB_ITEM_TYPES,
    canEdit: can_(mpin, 'runbacks'), canLog: can_(mpin, 'rblog'),
    counts: Object.keys(counts).map(function (k) { return { label: k, value: counts[k] }; }).sort(function (a, b) { return b.value - a.value; }) };
}
/**
 * Every counted runback between two days, newest first. One per day + contract: a job report's Runback wins, then the
 * crew's Report a runback button, then one the office logged, then the uploaded log. A runback only the office (or
 * the uploaded log) has is flagged notReported: the crew never reported it in the app.
 */
function runbackList_(from, today) {
  const changes = rbcLatest_();
  const seen = {};
  const list = [];
  const leads = {};
  const leadOf = function (c) { if (!c) return ''; if (leads[c] == null) { try { leads[c] = salesLeadFor_(c) || ''; } catch (e) { leads[c] = ''; } } return leads[c]; };
  const add = function (o) {
    const k = o.dateKey + '|' + o.contract;
    if (o.contract && seen[k]) {
      if (o.source === 'office') { seen[k].office = o.by || 'the office'; } // the office logged it too: the crew still gets the credit
      if (o.photos && o.photos.length) seen[k].photos = (seen[k].photos || []).concat(o.photos); // delivery photos from the runback button
      if (o.rbId && !seen[k].rbId) seen[k].rbId = o.rbId; // so photos can be added to it later
      return;
    }
    if (o.contract) seen[k] = o;
    o.change = changes[(o.source === 'office' ? 'button' : o.source) + '|' + o.ref] || null;
    o.date = niceDate_(o.dateKey);
    o.type = rbType_(o.reason);
    o.cause = o.cause || rbCauseOf_('', o.dept);
    o.itemTypes = rbItemTypes_(o.itemType, o.items);
    o.lead = leadOf(o.contract);
    o.notReported = o.source === 'office' || o.source === 'log';
    o.repKey = o.contract ? o.dateKey + '|' + o.contract + '|' + (o.kind || 'DEL') : '';
    delete o.itemType;
    list.push(o);
  };
  // 1. Job reports with a Runback (these win, as on the dashboard).
  readReportsFull_(from).forEach(function (o) {
    if (String(o['Outcome']).indexOf('Runback') === -1 || o.dateKey < from || o.dateKey > today) return;
    const p = String(o['Visit Key']).split('|');
    add({ source: 'report', ref: String(o['Visit Key']), dateKey: o.dateKey, contract: String(p[1] || '').replace(/^'/, '').replace(/\.[A-Z]+$/, ''),
      kind: /\.PU$/.test(String(p[1] || '')) ? 'PU' : eventKind_(o['Del/PU']),
      job: String(o['Job Name'] || ''), vehicle: String(o['Vehicle'] || ''), dept: String(o['Runback Department'] || ''), dept2: '',
      reason: String(o['Runback Reason'] || ''), items: String(o['Runback Items'] || ''), by: String(o['Submitted By'] || ''), runBy: String(o['Runback Run By'] || ''),
      cause: String(o['Runback Caused By'] || ''), itemType: String(o['Runback Item Type'] || ''), clientNote: String(o['Runback Client Note'] || ''), bill: String(o['Runback Billable'] || ''),
      trip: o['Runback Trip (min)'] === '' ? null : Number(o['Runback Trip (min)']) });
  });
  // 2. The Report a runback button: the crew's first, then the ones the office logged.
  const rows = rbRows_().filter(function (o) { return o['Reason'] && o.dateKey >= from && o.dateKey <= today; });
  [false, true].forEach(function (officePass) {
    rows.forEach(function (o) {
      if ((o['Source'] === 'Office') !== officePass) return;
      add({ source: officePass ? 'office' : 'button', ref: String(o['ID']), dateKey: o.dateKey, contract: String(o['Contract #']).replace(/^'/, '').trim(), job: String(o['Job'] || ''),
        kind: o['Del/PU'] ? eventKind_(o['Del/PU']) : 'DEL',
        vehicle: String(o['Truck'] || ''), dept: String(o['Department'] || ''), dept2: '', reason: String(o['Reason'] || ''), items: String(o['Items'] || ''),
        by: String(o['Reported By'] || ''), runBy: String(o['Run By'] || ''), open: o['Status'] === 'Open',
        cause: String(o['Caused By'] || ''), itemType: String(o['Item Type'] || ''), clientNote: String(o['Client Note'] || ''), bill: String(o['Billable'] || ''),
        trip: o['Trip (min)'] === '' ? null : Number(o['Trip (min)']), locations: String(o['Locations'] || ''),
        photos: String(o['Photos'] || '').split(/\s+/).filter(function (u) { return /^https:\/\//.test(u); }), rbId: String(o['ID']) });
    });
  });
  // 3. The uploaded runback log.
  let start = '';
  try { start = trackStart_(); } catch (e) { start = ''; }
  try {
    readRunbackLogRows_().forEach(function (x) {
      if (x.dateKey < from || x.dateKey > today || (start && x.dateKey < start)) return;
      add({ source: 'log', ref: String(x.row), dateKey: x.dateKey, contract: x.contract, job: x.job, vehicle: '', dept: deptNames_([x.dept, x.dept2].join(', ')).join(', '), dept2: '',
        reason: runbackKind_(x.desc), items: x.desc, by: '', runBy: x.who });
    });
  } catch (e) { /* no log uploaded */ }
  list.sort(function (a, b) { return a.dateKey === b.dateKey ? 0 : (a.dateKey < b.dateKey ? 1 : -1); });
  return list;
}

/** The uploaded log with sheet row numbers (so a change can be written back). */
function readRunbackLogRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RUNBACK_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().map(function (r, i) {
    return { row: i + 2, dateKey: cellDateKey_(r[0]), contract: String(r[1]).replace(/^'/, '').trim(), job: String(r[2]), desc: String(r[3]), who: String(r[4]).trim(),
      dept: String(r[5]).trim(), dept2: String(r[6]).trim() };
  }).filter(function (o) { return o.dateKey; });
}

/** Changes which department caused a runback. p = { source, ref, dept, why }. */
function setRunbackDept(mpin, p) {
  requireCan_(mpin, 'runbacks');
  p = p || {};
  // One or more departments (a missing linen and a missing tent top on one trip = Decor and Tent).
  const picked = deptNames_(Array.isArray(p.depts) ? p.depts.join(', ') : p.dept);
  if (!picked.length || picked.some(function (d) { return RB_DEPT_CHOICES.indexOf(d) === -1; })) return { ok: false, message: 'Pick at least one department.' };
  const dept = RB_DEPT_CHOICES.filter(function (d) { return picked.indexOf(d) !== -1; }).join(', ');
  const why = String(p.why || '').trim().slice(0, 300);
  const ref = String(p.ref || '');
  // A week management signed off only changes with a reason (it's logged with the change).
  const needWhy = function (dk) { if (!why && partWeekLock_(dk)) throw new Error('WHY'); };
  let who = 'Manager';
  try { const a = acctFromToken_(mpin); if (a) who = a.name; } catch (e) { /* shared PIN */ }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let from = '', dk = '', contract = '', job = '';
  try {
    if (p.source === 'button' || p.source === 'office') {
      const o = rbRows_().filter(function (x) { return x['ID'] === ref; })[0];
      if (!o) return { ok: false, message: 'That runback isn’t in the Runback Reports tab any more.' };
      from = o['Department']; dk = o.dateKey; contract = String(o['Contract #']).replace(/^'/, ''); job = o['Job'];
      needWhy(dk);
      rbSheet_().getRange(o.row, RB_HEADERS.indexOf('Department') + 1).setValue(dept);
    } else if (p.source === 'report') { // a job report's Runback Department
      const sh = sheet_(CONFIG.REPORTS_TAB);
      const H = reportCols_(sh);
      const kc = H['Visit Key'], dc = H['Runback Department'];
      if (kc == null || dc == null) return { ok: false, message: 'The report tab is missing the Runback Department column.' };
      const keys = sh.getRange(2, kc + 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues();
      let row = 0;
      for (let i = keys.length - 1; i >= 0; i--) { if (String(keys[i][0]) === ref) { row = i + 2; break; } }
      if (!row) return { ok: false, message: 'Couldn’t find that job report.' };
      needWhy(ref.split('|')[0]);
      from = String(sh.getRange(row, dc + 1).getDisplayValue());
      sh.getRange(row, dc + 1).setValue(dept);
      const parts = ref.split('|');
      dk = parts[0]; contract = String(parts[1] || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '');
      try { job = String(sh.getRange(row, H['Job Name'] + 1).getDisplayValue()); } catch (e) { job = ''; }
    } else if (p.source === 'log') {
      const sh = SpreadsheetApp.getActive().getSheetByName(RUNBACK_TAB);
      const row = Number(ref);
      if (!sh || !row || row < 2 || row > sh.getLastRow()) return { ok: false, message: 'That row of the runback log moved. Refresh and try again.' };
      const v = sh.getRange(row, 1, 1, 7).getValues()[0];
      from = [String(v[5]).trim(), String(v[6]).trim()].filter(Boolean).join(' + ');
      dk = cellDateKey_(v[0]); contract = String(v[1]).replace(/^'/, ''); job = String(v[2]);
      needWhy(dk);
      sh.getRange(row, 6, 1, 2).setValues([[dept, '']]); // one department now; the second one is cleared
    } else return { ok: false, message: 'Unknown runback.' };
    if (String(from) === dept) return { ok: true, same: true, message: 'Already ' + dept + '.' };
    const log = ensureSheet_(SpreadsheetApp.getActive(), RBC_TAB, RBC_HEADERS);
    ensureHeaders_(log, RBC_HEADERS);
    log.appendRow([new Date(), p.source === 'office' ? 'button' : p.source, p.source === 'report' ? "'" + ref : ref, dk ? keyToDate_(dk) : '', contract ? "'" + contract : '', job, from || '(none)', dept, who, why]);
  } catch (e) {
    if (String(e && e.message) === 'WHY') return { ok: false, needWhy: true, message: 'That week was signed off. Type why you’re changing it, then save.' };
    throw e;
  } finally { lock.releaseLock(); }
  try { PropertiesService.getScriptProperties().setProperty('SCORES_DIRTY', '1'); } catch (e) { /* scores catch up on the next build */ }
  try { clearMgrCache_(); } catch (e) { /* dashboard refreshes on its own */ }
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  const blame = picked.filter(function (d) { return !!deptName_(d); });
  return { ok: true, dept: dept, change: { from: from || '(none)', to: dept, by: who, at: fmtWhen_(new Date()), why: why },
    message: !blame.length ? 'Saved. It no longer counts against a department.' : 'Saved: counts against ' + blame.join(' and ') + '.' };
}
