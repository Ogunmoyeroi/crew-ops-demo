/* ============================== Refunds and delay money (Owner page) ============================== */
/*
 * Refunds: money given back to a client (full, partial, or a credit on the next order). Kept apart from runbacks and
 * delays, and they don't change anyone's score. Each one is tied to its contract, the project manager (the contract's
 * sales lead) and the department that caused it, so the year can be read by project manager, department, reason
 * and month. Owners, and anyone with "Refunds and delay money" access (Managers by default), log and edit them.
 *
 * Delay money, at the labor rate (Owner sets it; $50 an hour to start), counted per person on the crew:
 *   Tentwell-caused delays     what the lost time cost us
 *   Client-caused delays  what we can charge the client, and what was actually billed and collected
 *   Weather               counted on its own (no one's fault)
 * A client delay's billing (Not billed / Billed / Collected / Waived, and the amount collected) is kept in the
 * "Delay Billing" tab, so the Owner page can show how much was really collected, minus the refunds given.
 */
const RF_TAB = 'Refunds';
const RF_HEADERS = ['ID', 'Logged At', 'Logged By', 'Refund Date', 'Contract #', 'Client / Job', 'Job Date', 'Project Manager', 'Department', 'Reason', 'Amount ($)', 'Type', 'Notes', 'Status', 'Changed By', 'Changed At'];
const RF_REASONS = ['Missing item', 'Wrong item', 'Damaged or dirty item', 'Late or delayed', 'Missed time window', 'Setup error', 'No-show', 'Service complaint', 'Pricing or billing error', 'Weather', 'Other'];
const RF_DEPTS = ['Delivery', 'Warehouse', 'Tent', 'Decor', 'Custom Decor', 'Sales', 'Logistics', 'Office', 'Client / Venue', 'Not sure'];
const RF_TYPES = ['Partial refund', 'Full refund', 'Credit on next order'];
const DB_TAB = 'Delay Billing';
const DB_HEADERS = ['Key', 'Date', 'Contract #', 'Job', 'Charge ($)', 'Status', 'Collected ($)', 'Changed By', 'Changed At'];
const DB_STATUSES = ['Not billed', 'Billed', 'Collected', 'Waived'];
const MN_CFG_PROP = 'MONEY_CFG';

function mnCfg_() {
  let c = {};
  try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty(MN_CFG_PROP) || '{}'); } catch (e) { c = {}; }
  return { rate: Number(c.rate) > 0 ? Number(c.rate) : 50 };
}
function mnWho_(tok) { try { const a = acctFromToken_(tok); if (a) return a.name; } catch (e) { /* shared PIN */ } return CURRENT_USER_ || 'Manager'; }
function mnCan_(tok) { checkPin_(tok); requireCan_(tok, 'refunds'); }
function mnNum_(v) { const n = Number(String(v == null ? '' : v).replace(/[$,\s]/g, '')); return isNaN(n) ? 0 : n; }
function mnSheet_(name, headers) { const sh = ensureSheet_(SpreadsheetApp.getActive(), name, headers); ensureHeaders_(sh, headers); return sh; }

/* ---------- Refunds ---------- */
function rfRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RF_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  return sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j]; });
    return o;
  }).filter(function (o) { return o['ID'] && String(o['Status']) !== 'Removed'; });
}
function rfPublic_(o) {
  return { id: String(o['ID']), date: cellDateKey_(o['Refund Date']) || '', contract: String(o['Contract #']).replace(/^'/, ''), client: String(o['Client / Job'] || ''),
    jobDate: cellDateKey_(o['Job Date']) || '', pm: String(o['Project Manager'] || ''), dept: String(o['Department'] || ''), reason: String(o['Reason'] || ''),
    amount: mnNum_(o['Amount ($)']), type: String(o['Type'] || ''), notes: String(o['Notes'] || ''), by: String(o['Logged By'] || '') };
}
/** Fills the form from a contract #: client / job name, the latest job date, and its project manager. */
function lookupRefundContract(tok, contract) {
  mnCan_(tok);
  const c = String(contract || '').replace(/\D/g, '');
  if (!c) return { ok: false, message: 'Type the contract #.' };
  let best = null;
  try {
    const sched = readSchedule_(dateKey_(addDays_(new Date(), -200)), dateKey_(addDays_(new Date(), 60)));
    Object.keys(sched).forEach(function (dk) {
      sched[dk].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (String(j.contract).replace(/\D/g, '') === c && (!best || dk > best.dk)) best = { dk: dk, name: j.jobName }; }); });
    });
  } catch (e) { best = null; }
  let pm = '';
  try { pm = salesLeadFor_(c) || ''; } catch (e) { pm = ''; }
  return { ok: true, contract: c, client: best ? best.name : '', jobDate: best ? best.dk : '', pm: pm, found: !!best };
}
/** Add or change a refund. r: { id?, date, contract, client, jobDate, pm, dept, reason, amount, type, notes } */
function saveRefund(tok, r) {
  mnCan_(tok);
  r = r || {};
  const amount = Math.round(mnNum_(r.amount) * 100) / 100;
  if (!(amount > 0)) return { ok: false, message: 'Type the refund amount.' };
  if (amount > 100000) return { ok: false, message: 'That amount looks too big. Check it.' };
  const contract = String(r.contract || '').replace(/\D/g, '');
  if (!contract && !String(r.client || '').trim()) return { ok: false, message: 'Add the contract # or the client.' };
  if (RF_REASONS.indexOf(r.reason) === -1) return { ok: false, message: 'Pick a reason.' };
  if (RF_DEPTS.indexOf(r.dept) === -1) return { ok: false, message: 'Pick the department.' };
  const type = RF_TYPES.indexOf(r.type) !== -1 ? r.type : RF_TYPES[0];
  const dk = parseDateKey_(String(r.date || '')) || dateKey_(new Date());
  const jdk = parseDateKey_(String(r.jobDate || ''));
  const who = mnWho_(tok);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = mnSheet_(RF_TAB, RF_HEADERS);
    const vals = { 'Refund Date': keyToDate_(dk), 'Contract #': contract ? "'" + contract : '', 'Client / Job': String(r.client || '').trim().slice(0, 200), 'Job Date': jdk ? keyToDate_(jdk) : '',
      'Project Manager': String(r.pm || '').trim().slice(0, 80), 'Department': r.dept, 'Reason': r.reason, 'Amount ($)': amount, 'Type': type, 'Notes': String(r.notes || '').trim().slice(0, 1000) };
    const H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    if (r.id) {
      const cur = rfRows_().filter(function (o) { return String(o['ID']) === String(r.id); })[0];
      if (!cur) return { ok: false, message: 'That refund is gone. Refresh.' };
      const row = sh.getRange(cur._row, 1, 1, H.length).getValues()[0];
      Object.keys(vals).concat(['Changed By', 'Changed At']).forEach(function (k) { const i = H.indexOf(k); if (i !== -1) row[i] = k === 'Changed By' ? who : k === 'Changed At' ? new Date() : vals[k]; });
      sh.getRange(cur._row, 1, 1, H.length).setValues([row]);
      return { ok: true, id: String(r.id), message: 'Refund updated.' };
    }
    const id = 'RF' + Utilities.formatDate(new Date(), tz_(), 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    const rec = Object.assign({ 'ID': id, 'Logged At': new Date(), 'Logged By': who, 'Status': 'Active', 'Changed By': '', 'Changed At': '' }, vals);
    sh.appendRow(H.map(function (k) { return rec[k] === undefined ? '' : rec[k]; }));
    try { mgrLog_('Refund logged', contract, String(r.client || ''), who, '$' + amount + ' · ' + r.reason + ' · ' + r.dept); } catch (e) { /* log is a bonus */ }
    return { ok: true, id: id, message: 'Refund of $' + amount.toFixed(2).replace(/\.00$/, '') + ' logged.' };
  } finally { lock.releaseLock(); }
}
function removeRefund(tok, id) {
  mnCan_(tok);
  const cur = rfRows_().filter(function (o) { return String(o['ID']) === String(id); })[0];
  if (!cur) return { ok: true };
  const sh = SpreadsheetApp.getActive().getSheetByName(RF_TAB);
  const H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const set = function (k, v) { const i = H.indexOf(k); if (i !== -1) sh.getRange(cur._row, i + 1).setValue(v); };
  set('Status', 'Removed'); set('Changed By', mnWho_(tok)); set('Changed At', new Date());
  return { ok: true, message: 'Refund removed.' };
}

/* ---------- Delays, priced ---------- */
function mnSide_(causedBy, reason) {
  let c = String(causedBy || '').trim();
  if (!c || /not sure/i.test(c)) c = delayKind_(reason, c).on;
  if (/weather/i.test(c)) return 'Weather';
  if (/client|venue|customer/i.test(c)) return 'Client';
  return 'Tentwell';
}
/** Every delay in the date range: from job reports, plus the delay log rows the crew didn't already report. */
function mnDelays_(from, to) {
  const out = [];
  const seen = {};
  try {
    readReportsFull_(from).forEach(function (o) {
      if (o.dateKey > to || String(o['Outcome']).indexOf('Delay') === -1) return;
      const key = String(o['Visit Key']);
      const p = key.split('|');
      const contract = String(o['Contract #'] || p[1] || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, '');
      seen[o.dateKey + '|' + contract] = true;
      const crewN = Number(o['Crew Size']) || String(o['Crew (Schedule)'] || '').split(/[,&/]+/).filter(function (x) { return x.trim(); }).length || 1;
      out.push({ key: 'R:' + key, dateKey: o.dateKey, contract: contract, job: String(o['Job Name'] || ''), truck: String(o['Vehicle'] || p[2] || ''), mins: Number(o['Delay Minutes']) || 0,
        people: crewN, reason: String(o['Delay Reason'] || ''), dept: String(o['Delay Caused By'] || ''), side: mnSide_(o['Delay Caused By'], o['Delay Reason']), source: 'Crew report', logBillable: 0, logBilled: '' });
    });
  } catch (e) { /* no reports */ }
  try {
    readDelayLog_().forEach(function (x) {
      if (x.dateKey < from || x.dateKey > to) return;
      if (x.contract && seen[x.dateKey + '|' + x.contract]) return;
      const k = 'L:' + x.dateKey + '|' + x.contract + '|' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, x.reason + '|' + x.mins)).slice(0, 8);
      const kind = delayKind_(x.reason, x.dept).on;
      out.push({ key: k, dateKey: x.dateKey, contract: x.contract, job: x.job, truck: '', mins: x.mins, people: x.people || 1, reason: x.reason, dept: x.dept,
        side: mnSide_(x.dept || kind, x.reason), source: 'Delay log', logBillable: x.billable || 0, logBilled: x.billed || '', lead: x.lead || '' });
    });
  } catch (e) { /* no log */ }
  return out;
}
function dbRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(DB_TAB);
  const m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, DB_HEADERS.length).getValues().forEach(function (r, i) {
    if (r[0]) m[String(r[0])] = { row: i + 2, status: String(r[5] || 'Not billed'), collected: mnNum_(r[6]), charge: mnNum_(r[4]) };
  });
  return m;
}
/** Client delay billing: status (Not billed / Billed / Collected / Waived) and the amount collected. */
function setDelayBilling(tok, key, status, collected) {
  mnCan_(tok);
  key = String(key || '');
  if (!/^[RL]:/.test(key)) return { ok: false, message: 'Unknown delay.' };
  if (DB_STATUSES.indexOf(status) === -1) return { ok: false, message: 'Pick a status.' };
  const parts = key.slice(2).split('|');
  const dk = parts[0];
  const d = mnDelays_(dk, dk).filter(function (x) { return x.key === key; })[0];
  if (!d) return { ok: false, message: 'That delay isn’t on the list any more. Refresh.' };
  const rate = mnCfg_().rate;
  const charge = d.logBillable > 0 ? d.logBillable : Math.round(d.mins / 60 * d.people * rate * 100) / 100;
  const got = status === 'Collected' ? (collected === '' || collected == null ? charge : Math.max(0, mnNum_(collected))) : 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = mnSheet_(DB_TAB, DB_HEADERS);
    const cur = dbRows_()[key];
    const row = [key, keyToDate_(dk), d.contract ? "'" + d.contract : '', d.job, charge, status, got || '', mnWho_(tok), new Date()];
    if (cur) sh.getRange(cur.row, 1, 1, DB_HEADERS.length).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true, message: status === 'Collected' ? 'Marked collected ($' + got + ').' : 'Marked ' + status.toLowerCase() + '.' };
}
/** Owner: the labor rate used to price delays. */
function setLaborRate(tok, rate) {
  ownerOnly_(tok);
  const r = Math.round(mnNum_(rate) * 100) / 100;
  if (!(r > 0 && r < 1000)) return { ok: false, message: 'Type a rate in dollars an hour.' };
  PropertiesService.getScriptProperties().setProperty(MN_CFG_PROP, JSON.stringify({ rate: r }));
  return { ok: true, message: 'Labor rate set to $' + r + ' an hour.' };
}

/* ---------- The Owner page screen ---------- */
function getMoneyYear(tok, year) {
  mnCan_(tok);
  const y = /^20\d\d$/.test(String(year)) ? Number(year) : Number(Utilities.formatDate(new Date(), tz_(), 'yyyy'));
  const from = y + '-01-01', to = y + '-12-31';
  const rate = mnCfg_().rate;
  const money = function (n) { return Math.round(n * 100) / 100; };
  // Refunds
  // Sales Leads see their own refunds and delays (their contracts); everyone else sees the company.
  const role = roleOfTok_(tok), meName = (CURRENT_ACCT_ && CURRENT_ACCT_.name) || '';
  const own = role === 'Sales Lead';
  const leadMemo = {};
  const myContract = function (c) { if (!own) return true; c = String(c || ''); if (!c) return false; if (leadMemo[c] == null) { try { leadMemo[c] = salesLeadFor_(c) || ''; } catch (e) { leadMemo[c] = ''; } } return sameName_(leadMemo[c], meName); };
  const refunds = rfRows_().map(rfPublic_).filter(function (r) { return r.date >= from && r.date <= to && (!own || sameName_(r.pm, meName) || myContract(r.contract)); }).sort(function (a, b) { return b.date.localeCompare(a.date); });
  const by = function (list, f, val) { const o = {}; list.forEach(function (x) { const k = f(x) || 'Not set'; if (!o[k]) o[k] = { name: k, amount: 0, count: 0 }; o[k].amount += val(x); o[k].count++; }); return Object.keys(o).map(function (k) { o[k].amount = money(o[k].amount); return o[k]; }).sort(function (a, b) { return b.amount - a.amount; }); };
  const amt = function (r) { return r.amount; };
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const byMonth = months.map(function (m, i) { const list = refunds.filter(function (r) { return Number(r.date.slice(5, 7)) === i + 1; }); return { name: m, amount: money(list.reduce(function (s, r) { return s + r.amount; }, 0)), count: list.length }; });
  // Delays
  const bill = dbRows_();
  const delays = mnDelays_(from, to).map(function (d) {
    const hrs = d.mins / 60 * d.people;
    const value = d.side === 'Client' && d.logBillable > 0 ? d.logBillable : hrs * rate;
    const b = bill[d.key];
    let status = b ? b.status : (d.side === 'Client' ? (/^y/i.test(d.logBilled) ? 'Billed' : 'Not billed') : '');
    return { key: d.key, date: d.dateKey, contract: d.contract, job: d.job, truck: d.truck, mins: d.mins, people: d.people, personHours: Math.round(hrs * 10) / 10, reason: d.reason,
      dept: d.dept, side: d.side, value: money(value), status: status, collected: b && b.status === 'Collected' ? b.collected : 0, source: d.source };
  }).filter(function (d) { return myContract(d.contract); }).sort(function (a, b) { return b.date.localeCompare(a.date); });
  const side = function (s) { return delays.filter(function (d) { return d.side === s; }); };
  const sum = function (list, f) { return money(list.reduce(function (t, x) { return t + f(x); }, 0)); };
  const ace = side('Tentwell'), cli = side('Client'), wx = side('Weather');
  const collected = sum(cli, function (d) { return d.collected; });
  const refundTotal = sum(refunds, amt);
  const people = readAccounts_().filter(function (a) { return a.status === 'Active' && isOffice_(a.role); }).map(function (a) { return a.name; }).sort();
  return {
    ok: true, mine: own ? meName : '', year: y, years: [y - 1, y, y + 1].filter(function (x) { return x <= Number(Utilities.formatDate(new Date(), tz_(), 'yyyy')); }), rate: rate, owner: roleOfTok_(tok) === 'Owner',
    refunds: { total: refundTotal, count: refunds.length, byPM: by(refunds, function (r) { return r.pm; }, amt), byDept: by(refunds, function (r) { return r.dept; }, amt),
      byReason: by(refunds, function (r) { return r.reason; }, amt), byMonth: byMonth, list: refunds },
    delays: {
      ace: { count: ace.length, personHours: Math.round(sum(ace, function (d) { return d.personHours; }) * 10) / 10, cost: sum(ace, function (d) { return d.value; }),
        byDept: by(ace, function (d) { return d.dept || 'Not set'; }, function (d) { return d.value; }) },
      client: { count: cli.length, personHours: Math.round(sum(cli, function (d) { return d.personHours; }) * 10) / 10, charge: sum(cli, function (d) { return d.value; }),
        billed: sum(cli.filter(function (d) { return d.status === 'Billed' || d.status === 'Collected'; }), function (d) { return d.value; }), collected: collected,
        waived: sum(cli.filter(function (d) { return d.status === 'Waived'; }), function (d) { return d.value; }),
        notBilled: sum(cli.filter(function (d) { return !d.status || d.status === 'Not billed'; }), function (d) { return d.value; }), list: cli.slice(0, 200) },
      weather: { count: wx.length, personHours: Math.round(sum(wx, function (d) { return d.personHours; }) * 10) / 10 },
    },
    net: money(collected - refundTotal),
    options: { reasons: RF_REASONS, depts: RF_DEPTS, types: RF_TYPES, statuses: DB_STATUSES, people: people },
  };
}
