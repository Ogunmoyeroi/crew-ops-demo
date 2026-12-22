/* ============================== End-of-day checkout, damage review, runback alerts ============================== */
/*
 * 2027 Operations, phase 2.
 *
 * Checkout (unloading sign-off): when a truck is back, someone on the crew checks it out in the app: truck unloaded,
 * every pickup counted contract by contract (all there / missing / damaged), equipment condition, paperwork in,
 * truck ready for tomorrow and anything the warehouse still needs. A Manager or Owner (a different person) approves
 * it or sends it back. Late returns: when no manager is there, the crew still checks out; it is marked "After hours"
 * and a manager approves it the next morning from the app (truck bed photo and the crew's answers are right there).
 *
 * Damage review: every job report with Damaged / Missing, and every pickup counted short at checkout, goes into the
 * "Damage Review" tab and is emailed to the contract's sales lead. The sales lead (or a manager) decides in the app:
 * charge the client, don't charge (customer service), or our fault. With no decision after the review window
 * (Settings, 48 hours), it moves to "Charge: no reply" and the office is emailed so eligible charges go ahead.
 *
 * Runback alerts: a new runback (from the button or a job report) emails the alert list and the department's email.
 */
const CO_TAB = 'Checkouts';
const CO_HEADERS = ['Date', 'Day Key', 'Truck', 'Submitted By', 'Submitted At', 'After Hours', 'Truck Unloaded', 'Pickups Counted',
  'Pickup Issues', 'Equipment Condition', 'Condition Notes', 'Paperwork In', 'Truck Ready', 'Warehouse Needs', 'Notes',
  'Status', 'Reviewed By', 'Reviewed At', 'Manager Note'];
const DMG_TAB = 'Damage Review';
const DMG_HEADERS = ['ID', 'Reported At', 'Date', 'Visit Key', 'Contract #', 'Job', 'Truck', 'Source', 'Type', 'Items', 'Qty', 'Cause',
  'Photos', 'Reported By', 'Sales Lead', 'Sales Lead Email', 'Due By', 'Status', 'Decided By', 'Decided At', 'Decision Note', 'Reminded'];
const DMG_OPEN = 'Waiting for sales lead';
const DMG_DECISIONS = { charge: 'Charge client', nocharge: 'No charge (customer service)', ours: 'Our fault (no charge)' };
const DMG_AUTO = 'Charge: no reply in time';
const APP_LINK = 'https://your-username.github.io/tentwell-crew/';

/* ---------- small helpers ---------- */
function nameEmailMap_(list) {
  const out = {};
  (list || []).forEach(function (x) {
    const m = String(x).split('=');
    if (m.length === 2 && m[0].trim() && /@/.test(m[1])) out[m[0].trim().toLowerCase()] = m[1].trim();
  });
  return out;
}
/** A person's email: Settings "Sales lead emails" (Name=email), then an account with that name (full or first name). */
function emailForName_(name) {
  const n = String(name || '').trim().toLowerCase();
  if (!n) return '';
  const map = nameEmailMap_(CONFIG.SALES_LEAD_EMAILS);
  if (map[n]) return map[n];
  const first = n.split(/\s+/)[0];
  const k = Object.keys(map).find(function (x) { return x.split(/\s+/)[0] === first; });
  if (k) return map[k];
  try {
    const a = readAccounts_().filter(function (x) { return x.email && x.status !== 'Disabled'; });
    const hit = a.find(function (x) { return x.name.toLowerCase() === n; }) || a.find(function (x) { return x.name.toLowerCase().split(/\s+/)[0] === first; });
    if (hit) return hit.email;
  } catch (e) { /* no accounts */ }
  return '';
}
/** Sales lead for a contract #, from the uploaded Goodshuffle Projects export. */
function salesLeadFor_(contract) {
  const c = String(contract || '').replace(/\D/g, '');
  if (!c) return '';
  const cache = CacheService.getScriptCache();
  let map = null;
  const hit = cache.get('leadByContract');
  if (hit) { try { map = JSON.parse(hit); } catch (e) { map = null; } }
  if (!map) {
    map = {};
    try {
      const ex = readExport_(CONFIG.GS_PROJECTS_TAB, GS_PROJECT_COLS);
      if (ex.ok && ex.cols.lead !== undefined) {
        ex.rows.forEach(function (r) {
          const id = String(projectId_(r, ex.cols) || '').replace(/\D/g, '');
          const lead = String(r[ex.cols.lead] || '').trim();
          if (id && lead) map[id] = lead;
        });
      }
    } catch (e) { /* no export */ }
    try { cache.put('leadByContract', JSON.stringify(map), 1800); } catch (e) { /* too big: fine */ }
  }
  return map[c] || '';
}
function deptEmail_(dept) {
  const map = nameEmailMap_(CONFIG.DEPT_EMAILS);
  return map[String(dept || '').trim().toLowerCase()] || '';
}
function alertTo_(extra) {
  return (CONFIG.ALERT_EMAILS || []).concat(extra ? [extra] : []).filter(function (x, i, a) { return x && a.indexOf(x) === i; }).join(',');
}
function sheetRows_(tab, headers) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues().map(function (r, i) {
    const o = { row: i + 2 };
    headers.forEach(function (h, c) { o[h] = r[c]; });
    return o;
  });
}
function whoIs_(mpin) {
  if (CURRENT_ACCT_) return { name: CURRENT_ACCT_.name, rank: rankOf_(CURRENT_ACCT_.role) };
  let mgr = false;
  try { mgr = !!(mpin && checkManager(mpin)); } catch (e) { mgr = false; }
  if (mgr) return { name: CURRENT_USER_ || '', rank: isOwnerPin_(mpin) ? 4 : 3 };
  let rank = 1;
  try { const a = readAccounts_().find(function (x) { return x.name === CURRENT_USER_; }); if (a) rank = rankOf_(a.role); } catch (e) { rank = 1; }
  return { name: CURRENT_USER_ || '', rank: rank };
}
const fmtWhen_ = function (d) { return d instanceof Date ? Utilities.formatDate(d, tz_(), 'M/d h:mm a') : String(d || ''); };

/* ============================== Checkout ============================== */
function coSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), CO_TAB, CO_HEADERS); ensureHeaders_(sh, CO_HEADERS); return sh; }
function coRows_() {
  return sheetRows_(CO_TAB, CO_HEADERS).map(function (o) { o.dk = o['Date'] instanceof Date ? dateKey_(o['Date']) : (parseDateKey_(String(o['Date'])) || ''); return o; });
}
function coPublic_(o) {
  if (!o) return null;
  return { status: o['Status'], by: o['Submitted By'], at: fmtWhen_(o['Submitted At']), afterHours: o['After Hours'] === 'Yes',
    unloaded: o['Truck Unloaded'], counted: o['Pickups Counted'], issues: o['Pickup Issues'], condition: o['Equipment Condition'],
    conditionNotes: o['Condition Notes'], paperwork: o['Paperwork In'], ready: o['Truck Ready'], needs: o['Warehouse Needs'], notes: o['Notes'],
    reviewedBy: o['Reviewed By'], reviewedAt: fmtWhen_(o['Reviewed At']), managerNote: o['Manager Note'] };
}
/** { 'dateKey|truck': checkout } for one day (latest submission per truck). */
function readCheckouts_(dk) {
  const out = {};
  coRows_().forEach(function (o) { if (o.dk === dk) out[dk + '|' + o['Truck']] = o; });
  return out;
}

/**
 * The crew checks a truck out. p: { dateKey, vehicle, unloaded, pickups: [{key, job, contract, result: 'All here'|'Missing'|'Damaged', note}],
 * condition, conditionNotes, paperwork, ready, needs, notes, by }
 */
function saveCheckout(pin, p, mpin) {
  checkPin_(pin);
  p = p || {};
  const dk = parseDateKey_(p.dateKey);
  if (!dk) throw new Error('Missing date.');
  const today = dateKey_(new Date());
  if (dk > today || dk < dateKey_(addDays_(new Date(), -2))) return { ok: false, message: 'Checkout is for today (or a day or two back).' };
  const me = whoIs_(mpin);
  const by = me.name || String(p.by || '').trim().slice(0, 60);
  if (!by) return { ok: false, message: 'Pick your name first, so the checkout shows who did it.' };
  const day = readSchedule_(dk)[dk];
  const v = day ? day.vehicles.find(function (x) { return x.vehicle === p.vehicle; }) : null;
  if (!v) return { ok: false, message: 'That truck isn’t on the schedule for this day.' };
  const pus = v.jobs.filter(function (j) { return /PU/i.test(j.delPu || '') && !isExcluded_(j); });
  const given = {};
  (p.pickups || []).forEach(function (x) { given[x.key] = x; });
  const errs = [];
  if (!p.unloaded) errs.push('Is the truck unloaded?');
  pus.forEach(function (j) {
    const x = given[j.key];
    if (!x || !x.result) errs.push('Count the pickup for ' + j.jobName);
    else if (x.result !== 'All here' && !String(x.note || '').trim()) errs.push(j.jobName + ': say what’s ' + (x.result === 'Missing' ? 'missing' : 'damaged'));
  });
  if (!p.condition) errs.push('How is the equipment?');
  if (p.condition && p.condition !== 'Clean and good' && !String(p.conditionNotes || '').trim()) errs.push('Say what needs cleaning or fixing');
  if (!p.paperwork) errs.push('Is the paperwork turned in?');
  if (!p.ready) errs.push('Is the truck ready for tomorrow?');
  if (errs.length) return { ok: false, errors: errs, message: errs[0] };
  const now = new Date();
  const after = now.getHours() >= Number(CONFIG.CHECKOUT_AFTER_HOURS || 18) || dk < today;
  const counted = pus.map(function (j) { return j.jobName + ' #' + j.contract + ': ' + given[j.key].result; }).join('\n');
  const issues = pus.filter(function (j) { return given[j.key].result !== 'All here'; })
    .map(function (j) { return j.jobName + ' #' + j.contract + ' (' + given[j.key].result + '): ' + String(given[j.key].note).trim().slice(0, 300); }).join('\n');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let rec;
  try {
    const sh = coSheet_();
    const cur = readCheckouts_(dk)[dk + '|' + v.vehicle] || null;
    if (cur && cur['Status'] === 'Approved') return { ok: false, message: 'This checkout is already approved by ' + cur['Reviewed By'] + '. Ask a manager to send it back first.' };
    rec = {
      'Date': keyToDate_(dk), 'Day Key': dk + '|' + v.vehicle, 'Truck': v.vehicle, 'Submitted By': by, 'Submitted At': now, 'After Hours': after ? 'Yes' : 'No',
      'Truck Unloaded': String(p.unloaded).slice(0, 60), 'Pickups Counted': counted || 'No pickups', 'Pickup Issues': issues,
      'Equipment Condition': String(p.condition).slice(0, 60), 'Condition Notes': String(p.conditionNotes || '').trim().slice(0, 500),
      'Paperwork In': String(p.paperwork).slice(0, 60), 'Truck Ready': String(p.ready).slice(0, 60),
      'Warehouse Needs': String(p.needs || '').trim().slice(0, 500), 'Notes': String(p.notes || '').trim().slice(0, 500),
      'Status': 'Waiting for approval', 'Reviewed By': '', 'Reviewed At': '', 'Manager Note': '',
    };
    const vals = CO_HEADERS.map(function (h) { return rec[h]; });
    if (cur) sh.getRange(cur.row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
    bumpVersion_('activity');
  } finally { lock.releaseLock(); }
  // Pickups counted short or damaged go to the sales lead, like a damage report.
  pus.forEach(function (j) {
    const x = given[j.key];
    if (x.result === 'All here') return;
    try {
      addDamage_({ key: j.key, dateKey: dk, contract: j.contract, jobName: j.jobName, vehicle: v.vehicle, source: 'Checkout count',
        type: x.result, items: String(x.note).trim(), qty: '', cause: '', photos: '', by: by });
    } catch (e) { console.error('Damage from checkout: ' + e); }
  });
  if (after || issues) {
    try {
      try { pushCheckout_(v.vehicle, by, after, issues); } catch (e) { /* email still goes */ }
      MailApp.sendEmail({ to: alertTo_(), subject: 'Checkout to approve: ' + v.vehicle + ' (' + niceDate_(dk) + ')' + (issues ? ' · pickup issues' : ''),
        htmlBody: '<p><b>' + esc_(v.vehicle) + '</b> was checked out by ' + esc_(by) + (after ? ' after hours' : '') + '.</p>' + coEmailBody_(rec) +
          '<p><a href="' + APP_LINK + '">Open the Tentwell Crew app</a> → Manager → Checkouts to approve it.</p>' });
    } catch (e) { console.error(e); }
  }
  return { ok: true, checkout: coPublic_(rec), message: 'Checked out. A manager will approve it.' };
}
function coEmailBody_(r) {
  const row = function (k, v) { return v ? '<tr><td style="color:#666;padding:2px 12px 2px 0;vertical-align:top">' + k + '</td><td>' + esc_(String(v)).replace(/\n/g, '<br>') + '</td></tr>' : ''; };
  return '<table>' + row('Unloaded', r['Truck Unloaded']) + row('Pickups', r['Pickups Counted']) + row('Pickup issues', r['Pickup Issues']) +
    row('Equipment', r['Equipment Condition']) + row('', r['Condition Notes']) + row('Paperwork', r['Paperwork In']) + row('Truck ready', r['Truck Ready']) +
    row('Warehouse needs', r['Warehouse Needs']) + row('Notes', r['Notes']) + '</table>';
}

/** Manager or owner approves a checkout, or sends it back with a note (it must be a different person from who submitted). */
function reviewCheckout(mpin, dateKey, vehicle, approve, note) {
  requireCan_(mpin, 'checkout');
  const me = whoIs_(mpin);
  const dk = parseDateKey_(dateKey);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = readCheckouts_(dk)[dk + '|' + vehicle];
    if (!cur) return { ok: false, message: 'No checkout for that truck yet.' };
    const name = me.name || 'Manager';
    if (approve && cur['Submitted By'] && String(cur['Submitted By']).toLowerCase() === name.toLowerCase()) return { ok: false, message: 'A different person has to approve. You submitted this checkout.' };
    if (!approve && !String(note || '').trim()) return { ok: false, message: 'Say what needs fixing so the crew knows.' };
    const sh = coSheet_();
    const c = CO_HEADERS.indexOf('Status') + 1;
    sh.getRange(cur.row, c, 1, 4).setValues([[approve ? 'Approved' : 'Sent back', name, new Date(), String(note || '').trim().slice(0, 500)]]);
    mgrLog_(approve ? 'Checkout approved' : 'Checkout sent back', dk, vehicle, cur['Submitted By'], (note || '') + ' (by ' + name + ')');
    bumpVersion_('activity');
    return { ok: true, message: approve ? 'Approved.' : 'Sent back to the crew.' };
  } finally { lock.releaseLock(); }
}

/* ============================== Damage review ============================== */
function dmgSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), DMG_TAB, DMG_HEADERS); ensureHeaders_(sh, DMG_HEADERS); return sh; }
function dmgRows_() { return sheetRows_(DMG_TAB, DMG_HEADERS).filter(function (o) { return o['ID']; }); }
function dmgPublic_(o) {
  const due = o['Due By'] instanceof Date ? o['Due By'] : null;
  return { id: o['ID'], at: fmtWhen_(o['Reported At']), dateKey: o['Date'] instanceof Date ? dateKey_(o['Date']) : String(o['Date']),
    contract: String(o['Contract #']).replace(/^'/, ''), job: o['Job'], vehicle: o['Truck'], source: o['Source'], type: o['Type'], items: o['Items'],
    qty: o['Qty'], cause: o['Cause'], photos: String(o['Photos'] || '').split(/\s*\n\s*/).filter(String), by: o['Reported By'], lead: o['Sales Lead'],
    leadEmail: o['Sales Lead Email'], due: due ? fmtWhen_(due) : '', hoursLeft: due ? Math.round((due - new Date()) / 3600000) : null,
    status: o['Status'], decidedBy: o['Decided By'], decidedAt: fmtWhen_(o['Decided At']), note: o['Decision Note'] };
}
/** Adds (or updates, for the same job and source) a damage item and emails the sales lead. */
function addDamage_(d) {
  const lead = salesLeadFor_(d.contract);
  const email = emailForName_(lead);
  const hours = Number(CONFIG.DAMAGE_REVIEW_HOURS || 48);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let rec, isNew;
  try {
    const sh = dmgSheet_();
    const cur = dmgRows_().find(function (o) { return o['Visit Key'] === d.key && o['Source'] === d.source; });
    if (cur && cur['Status'] !== DMG_OPEN) return null; // already decided: a resubmitted report doesn't reopen it
    const now = new Date();
    isNew = !cur;
    rec = {
      'ID': cur ? cur['ID'] : 'D' + Utilities.formatDate(now, tz_(), 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10),
      'Reported At': cur ? cur['Reported At'] : now, 'Date': keyToDate_(d.dateKey), 'Visit Key': d.key, 'Contract #': d.contract ? "'" + d.contract : '',
      'Job': d.jobName, 'Truck': d.vehicle, 'Source': d.source, 'Type': d.type || '', 'Items': String(d.items || '').slice(0, 500), 'Qty': d.qty || '',
      'Cause': d.cause || '', 'Photos': d.photos || '', 'Reported By': d.by || '', 'Sales Lead': lead, 'Sales Lead Email': email,
      'Due By': cur ? cur['Due By'] : new Date(now.getTime() + hours * 3600000), 'Status': DMG_OPEN, 'Decided By': '', 'Decided At': '', 'Decision Note': '',
      'Reminded': cur ? cur['Reminded'] : '',
    };
    const vals = DMG_HEADERS.map(function (h) { return rec[h]; });
    if (cur) sh.getRange(cur.row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
  } finally { lock.releaseLock(); }
  if (isNew) {
    ensureDamageTrigger_();
    try { dmgEmail_(rec, false); } catch (e) { console.error('Damage email: ' + e); }
  }
  return rec;
}
function dmgEmail_(r, reminder) {
  const to = r['Sales Lead Email'] || alertTo_();
  const due = r['Due By'] instanceof Date ? Utilities.formatDate(r['Due By'], tz_(), 'EEE M/d h:mm a') : '';
  const photos = String(r['Photos'] || '').split(/\s*\n\s*/).filter(String).map(function (u, i) { return '<a href="' + esc_(u) + '">Photo ' + (i + 1) + '</a>'; }).join(' · ');
  MailApp.sendEmail({
    to: to, cc: r['Sales Lead Email'] ? (alertTo_() || undefined) : undefined,
    subject: (reminder ? 'Reminder: ' : '') + 'Damage to review: ' + r['Job'] + ' #' + String(r['Contract #']).replace(/^'/, '') + (due ? ' (decide by ' + due + ')' : ''),
    htmlBody: '<p>' + (r['Sales Lead'] ? 'Hi ' + esc_(String(r['Sales Lead']).split(' ')[0]) + ',' : 'No sales lead was found for this contract, so this went to the alert list.') + '</p>' +
      '<p>The crew reported <b>' + esc_(r['Type'] || 'damage') + '</b> on <b>' + esc_(r['Job']) + '</b> #' + esc_(String(r['Contract #']).replace(/^'/, '')) +
      ' (' + esc_(niceDate_(r['Date'] instanceof Date ? dateKey_(r['Date']) : String(r['Date']))) + ', ' + esc_(r['Truck']) + ').</p>' +
      '<table>' + [['Items', r['Items']], ['Qty', r['Qty']], ['Cause', r['Cause']], ['Reported by', r['Reported By']], ['From', r['Source']]]
        .filter(function (x) { return x[1]; }).map(function (x) { return '<tr><td style="color:#666;padding:2px 12px 2px 0">' + x[0] + '</td><td>' + esc_(String(x[1])) + '</td></tr>'; }).join('') + '</table>' +
      (photos ? '<p>' + photos + '</p>' : '') +
      (function () { // the contract's folder and walkthrough videos, so the sales lead sees the condition before and after
        const L = contractLinks_(r['Contract #']);
        const parts = L.videos.map(function (v) { return '<a href="' + esc_(v.url) + '">' + esc_(v.kind) + ' walkthrough video</a>'; });
        if (L.folder) parts.push('<a href="' + esc_(L.folder) + '">All photos and videos for this contract</a>');
        return parts.length ? '<p>' + parts.join(' · ') + '</p>' : '';
      })() +
      '<p><b>Please decide by ' + esc_(due) + ':</b> charge the client, no charge (customer service), or our fault. ' +
      'Open the <a href="' + APP_LINK + '">Tentwell Crew app</a> → Manager → Damage to review. With no decision by then, it is marked "Charge" and the office goes ahead.</p>',
    name: 'Tentwell Crew App',
  });
}
/** The sales lead or a manager decides. */
function decideDamage(mpin, id, decision, note) {
  const role = requireCan_(mpin, 'damage');
  const me = whoIs_(mpin);
  if (!DMG_DECISIONS[decision]) throw new Error('Pick a decision.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = dmgRows_().find(function (o) { return o['ID'] === id; });
    if (!cur) return { ok: false, message: 'That item no longer exists.' };
    // Sales Leads decide damage on their own contracts only.
    if (role === 'Sales Lead' && !sameName_(cur['Sales Lead'], me.name)) return { ok: false, message: 'This is ' + (cur['Sales Lead'] || 'another sales lead') + '’s contract. Sales Leads decide damage on their own contracts.' };
    const sh = dmgSheet_();
    const c = DMG_HEADERS.indexOf('Status') + 1;
    sh.getRange(cur.row, c, 1, 4).setValues([[DMG_DECISIONS[decision], me.name || 'Manager', new Date(), String(note || '').trim().slice(0, 500)]]);
    mgrLog_('Damage decided', cur['Date'] instanceof Date ? dateKey_(cur['Date']) : '', cur['Truck'], cur['Job'], DMG_DECISIONS[decision] + (note ? ': ' + note : '') + ' (by ' + (me.name || 'Manager') + ')');
    bumpVersion_('activity');
    return { ok: true, message: DMG_DECISIONS[decision] + '.' };
  } finally { lock.releaseLock(); }
}
/** Hourly: a reminder halfway through the window, and "Charge: no reply in time" when it runs out. */
function damageSweep() {
  applySettings_();
  const now = new Date();
  const hours = Number(CONFIG.DAMAGE_REVIEW_HOURS || 48);
  const expired = [];
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(DMG_TAB);
    if (!sh) return;
    dmgRows_().forEach(function (o) {
      if (o['Status'] !== DMG_OPEN || !(o['Due By'] instanceof Date)) return;
      const left = (o['Due By'] - now) / 3600000;
      if (left <= 0) {
        sh.getRange(o.row, DMG_HEADERS.indexOf('Status') + 1, 1, 4).setValues([[DMG_AUTO, 'App (no reply)', now, 'No decision within ' + hours + ' hours']]);
        expired.push(o);
      } else if (left <= hours / 2 && !o['Reminded']) {
        sh.getRange(o.row, DMG_HEADERS.indexOf('Reminded') + 1).setValue(now);
        try { dmgEmail_(o, true); } catch (e) { console.error(e); }
      }
    });
  } finally { lock.releaseLock(); }
  if (expired.length) {
    MailApp.sendEmail({ to: alertTo_(), subject: expired.length + ' damage ' + (expired.length === 1 ? 'charge is' : 'charges are') + ' ready to go ahead (no reply in ' + hours + ' hours)',
      htmlBody: '<p>No decision came in time, so these are marked "Charge":</p><ul>' + expired.map(function (o) {
        return '<li><b>' + esc_(o['Job']) + '</b> #' + esc_(String(o['Contract #']).replace(/^'/, '')) + ': ' + esc_(o['Type'] || '') + ' · ' + esc_(o['Items'] || '') + (o['Sales Lead'] ? ' (sales lead ' + esc_(o['Sales Lead']) + ')' : '') + '</li>';
      }).join('') + '</ul><p>Details are in the Damage Review tab.</p>' });
    bumpVersion_('activity');
  }
}
function ensureDamageTrigger_() {
  try {
    const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'damageSweep'; });
    if (!has) ScriptApp.newTrigger('damageSweep').timeBased().everyHours(1).create();
  } catch (e) { console.error('Damage trigger: ' + e); }
}
/** Called after a crew job report is saved. */
function damageFromReport_(key, row) {
  if (String(row['Outcome'] || '').indexOf('Damaged / Missing') === -1) return;
  const parts = String(key).split('|');
  addDamage_({ key: key, dateKey: parts[0], contract: String(row['Contract #'] || '').replace(/^'/, ''), jobName: row['Job Name'], vehicle: row['Vehicle'],
    source: 'Job report', type: row['Damage Type'], items: row['Damage Item'], qty: row['Damage Qty'], cause: row['Damage Cause'],
    photos: row['Photos'] || '', by: row['Submitted By'] });
}

/* ============================== Runback alerts ============================== */
/**
 * Every runback is emailed when it's first reported: to the contract's sales lead (Goodshuffle Projects export,
 * emails from Settings > Sales lead emails or their account), the departments it traces back to (Settings > Department
 * emails) and the office (Settings > Alert emails). Tentwell runbacks and client runbacks are labeled clearly; a client
 * runback carries what the client said and whether to bill them for the trip.
 */
function runbackAlert_(r) {
  try { pushRunback_(r); } catch (e) { console.error('Runback push: ' + e); }
  try {
    const cause = rbCauseOf_(r.cause, r.dept);
    const depts = deptNames_(r.dept).filter(function (d) { return d !== 'Client' && d !== 'Not sure'; });
    const lead = r.contract ? salesLeadFor_(r.contract) : '';
    const leadEmail = lead ? emailForName_(lead) : '';
    const to = (CONFIG.ALERT_EMAILS || []).concat(CONFIG.RB_ALERT_WAREHOUSE || [], CONFIG.RB_ALERT_LEADERSHIP || [], depts.map(deptEmail_), [leadEmail])
      .filter(function (x, i, a) { return x && a.indexOf(x) === i; }).join(',');
    if (!to) return;
    const job = (r.jobName || '') + (r.contract ? ' #' + r.contract : '');
    const label = (r.office && r.fieldReported === false ? '⚠ ' : '') + (cause === 'Client' ? 'Client runback' : 'Tentwell runback' + (depts.length ? ' (' + depts.join(', ') + ')' : ''));
    const items = String(r.itemType || '') || rbItemTypes_('', r.items).join(', ');
    const rows = [['Category', cause === 'Client' ? 'Client caused: the client changed or added something' : 'Tentwell caused' + (depts.length ? ': ' + depts.join(', ') : '')],
      ['Job', job], ['Date', r.date ? niceDate_(r.date) : ''], ['Truck', r.vehicle], ['Sales lead', lead], ['Type', rbType_(r.reason)], ['Kind of item', items], ['Items', r.items],
      ['Problem found', r.found], ['Left warehouse', r.left], ['Arrived', r.arrived], ['Crew waited', r.wait ? r.wait + ' min' : ''],
      ['Run by', r.runBy], ['Reported by', r.by], ['Reported from', r.office ? 'The office' : 'The crew (field)'], ['Where the taps were', r.locations], ['Delivery photos', r.photos ? r.photos + ' uploading to the job’s photo folder (also linked in Operations › Runbacks)' : '']].filter(function (x) { return x[1]; });
    const box = function (title, text, color) {
      return text ? '<div style="margin:12px 0;padding:10px 12px;border-left:3px solid ' + color + ';background:#f6f6f4"><div style="font-size:12px;color:#666;text-transform:uppercase;letter-spacing:.04em">' +
        title + '</div><div style="white-space:pre-wrap">' + esc_(String(text)) + '</div></div>' : '';
    };
    const bill = cause === 'Client' ? (r.bill || 'Sales lead decides') : '';
    MailApp.sendEmail({ to: to, subject: label + ': ' + job + (bill === 'Bill the client' ? ' · bill the client' : bill === 'Sales lead decides' ? ' · bill?' : ''),
      htmlBody: '<p style="font-size:16px"><b>' + esc_(label) + '</b> reported' + (r.source ? ' from ' + esc_(r.source) : '') + '.</p>' +
        (r.office && r.fieldReported === false ? '<p style="padding:8px 12px;background:#FDE8E8;border-radius:6px"><b>Not reported by the field.</b> The crew hasn’t reported this runback in the app yet. It shows on Operations &gt; Runbacks until they do.</p>' : '') +
        (cause === 'Client' ? '<p style="padding:8px 12px;background:#FFF4E0;border-radius:6px">' + (bill === 'Bill the client' ? 'The crew says to <b>bill the client</b> for this trip.' :
          bill === 'No charge' ? 'The crew marked this trip <b>no charge</b>.' : '<b>Sales lead:</b> decide whether to bill the client for this trip.') + '</p>' : '') +
        '<table>' + rows.map(function (x) {
          return '<tr><td style="color:#666;padding:2px 12px 2px 0;vertical-align:top">' + x[0] + '</td><td>' + esc_(String(x[1])) + '</td></tr>'; }).join('') + '</table>' +
        box('From the client', r.clientNote, '#E8A33D') + box('Notes for the team', r.notes, '#111') +
        '<p style="color:#666">From the Tentwell Crew app. All runbacks are in the Runback Reports and Job Reports tabs.</p>', name: 'Tentwell Crew App' });
  } catch (e) { console.error('Runback alert: ' + e); }
}

/* ============================== Manager lists ============================== */
function getCheckoutList(mpin) {
  requireCan_(mpin, 'checkout');
  const me = whoIs_(mpin);
  const since = dateKey_(addDays_(new Date(), -14));
  const rows = coRows_().filter(function (o) { return o.dk >= since; }).sort(function (a, b) { return (b['Submitted At'] || 0) - (a['Submitted At'] || 0); });
  let photos = {};
  try { const log = readTruckLog_(since); Object.keys(log).forEach(function (k) { photos[k] = String(log[k]['Truck Bed Photo'] || '').split(/\s*\n\s*/).filter(String); }); } catch (e) { photos = {}; }
  return { me: me.name, items: rows.map(function (o) { return Object.assign(coPublic_(o), { dateKey: o.dk, label: niceDate_(o.dk), vehicle: o['Truck'], bed: photos[o.dk + '|' + o['Truck']] || [] }); }) };
}
function getDamageList(mpin) {
  const role = requireCan_(mpin, 'damage');
  const me = whoIs_(mpin);
  const since = addDays_(new Date(), -45);
  const mine = function (o) { return role !== 'Sales Lead' || sameName_(o['Sales Lead'], me.name); };
  return { me: me.name, items: dmgRows_().filter(function (o) { return mine(o) && (o['Status'] === DMG_OPEN || (o['Reported At'] instanceof Date && o['Reported At'] >= since)); })
    .sort(function (a, b) { return (a['Status'] === DMG_OPEN ? 0 : 1) - (b['Status'] === DMG_OPEN ? 0 : 1) || (b['Reported At'] - a['Reported At']); }).map(dmgPublic_) };
}
