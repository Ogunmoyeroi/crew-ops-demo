/* ============================== Pull sheets (item checklists for load checks) ============================== */
/*
 * A Goodshuffle pull sheet (PDF) is read on the phone or computer that uploads it (js_pullsheet.html) and saved here
 * as a list of items by contract number. On the day, each delivery visit for that contract shows the list; anyone
 * signed in checks items off as they go on the truck. When every item is checked, the lead confirms "loaded,
 * strapped, ready" and the job's Loaded check is saved (21 Load checks.gs), noted "Pull sheet N/N".
 *
 * State model
 *   Pull Sheets tab, one Active row per contract (an upload of the same contract marks the older row Replaced):
 *     sheet = { contract, title, sales, delivery, cats: [{ name, items: [{ id, qty, name, sub, attrs, notes }] }] }
 *   Pull Sheet Checks tab, an audit row per tap (never edited; the latest row per visit + item wins):
 *     { at, day, visitKey, contract, itemId, item, qty, count, by, role, how, status, leaveExtras }
 *   What a job sends to the app: ps = { total, done } (lines fully checked), and on the pull sheet screen
 *     checks = { itemId: { n, by, at, leave } } (n above qty = extras; leave = extras stay on site).
 *   Pickups for a contract get spares = [{ name, n }]: extras left on site at its delivery.
 * Item ids come from the item name, so re-uploading an updated sheet keeps the checks for items that didn't change.
 */
const PS_TAB = 'Pull Sheets';
const PS_HEADERS = ['Uploaded At', 'Contract #', 'Job', 'Uploaded By', 'Role', 'Lines', 'Pieces', 'Source', 'Status', 'Sheet', 'File ID'];
// File ID: the uploaded PDF itself, saved in the contract's job folder (like site maps) so crews can open the real pull sheet.
const PSC_TAB = 'Pull Sheet Checks';
const PSC_HEADERS = ['Checked At', 'Date', 'Visit Key', 'Contract #', 'Item Id', 'Item', 'Qty', 'Count', 'By', 'Role', 'How', 'Status', 'Extras Left On Site', 'External', 'Note', 'Kind'];
// Kind: Delivery (checked while loading) or Pickup (checked back at the end of the job). Older rows are Delivery.
// External = the line (or the rest of it) comes separately: a sub-rental or another employee brings it. Note = who brings it,
// or why a line is short. A line is "addressed" when it's fully loaded, marked external, or short with a reason;
// Loaded can't be signed until every line is addressed (saveLoadCheck in 21 Load checks.gs).
const PS_SHORT_REASONS = ['Not enough in stock', 'Coming on a later trip', 'Damaged / pulled from the load', 'Client changed the order'];
// Count can be more than Qty: crews often take spares. "Extras Left On Site" = the spares were left with the client
// (in case one gets damaged), so the pickup crew knows to bring back more than the pull sheet says.

function psSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), PS_TAB, PS_HEADERS); ensureHeaders_(sh, PS_HEADERS); return sh; }
function pscSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), PSC_TAB, PSC_HEADERS); ensureHeaders_(sh, PSC_HEADERS); return sh; }
function psContract_(c) { return String(c == null ? '' : c).replace(/[^0-9]/g, ''); }
/** Deliveries load the pull sheet; pickups don't. */
function psIsPU_(j) { return String((j && j.delPu) || '').toUpperCase() === 'PU'; }
/** Which visits use the pull sheet checklist: deliveries (kind 'Delivery', the old way) or pickups (kind 'Pickup'). */
function psUses_(j, kind) { return !!j && !!psContract_(j.contract) && (kind === 'Pickup' ? psIsPU_(j) : !psIsPU_(j)); }
/*
 * The pickup way (being tested): deliveries only show the pull sheet to read; pickups get the checklist, so the crew
 * bring back everything that went out (plus spares left on site). Settings > "Pull sheets: checklist on pickups for
 * everyone" turns it on for all; until then only Owners see it, so the crew keep the delivery checklist.
 */
function psPickupAll_() { return /^(y|yes|true|on)$/i.test(String(CONFIG.PS_PICKUPS || '')); }
function psPickupMode_(role) { return psPickupAll_() || role === 'Owner'; }
function psRoleNow_() { return CURRENT_ACCT_ ? CURRENT_ACCT_.role : ''; }

/** Active pull sheets by contract: { contract: { row, sheet, by, at } }. Cached until a pull sheet changes. */
function psAll_() {
  const ver = PropertiesService.getScriptProperties().getProperty('PS_VER') || '0';
  const ck = 'psall:' + ver;
  const hit = getBig_(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const sh = SpreadsheetApp.getActive().getSheetByName(PS_TAB);
  const out = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, PS_HEADERS.length).getValues().forEach(function (r, i) {
      if (String(r[8]) !== 'Active') return;
      const c = psContract_(r[1]);
      if (!c) return;
      let sheet = null;
      try { sheet = JSON.parse(String(r[9] || '')); } catch (e) { sheet = null; }
      if (!sheet || !sheet.cats) return;
      out[c] = { row: i + 2, sheet: sheet, by: String(r[3] || ''), at: r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'M/d h:mm a') : '', file: String(r[10] || '') };
    });
  }
  try { putBig_(ck, JSON.stringify(out), 21600); } catch (e) { /* big sheets just aren't cached */ }
  return out;
}
function psItems_(sheet) { return (sheet.cats || []).reduce(function (a, c) { return a.concat(c.items || []); }, []); }

/** Latest count per visit + item for one day: { visitKey: { itemId: { n, by, at } } }. */
function psChecksDay_(dk, kind) {
  kind = kind || 'Delivery';
  const sh = SpreadsheetApp.getActive().getSheetByName(PSC_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, PSC_HEADERS.length).getValues().forEach(function (r) {
    const key = String(r[2]);
    if (key.indexOf(dk + '|') !== 0 || String(r[11]) === 'Removed' || (String(r[15] || '') || 'Delivery') !== kind) return;
    const o = out[key] || (out[key] = {});
    o[String(r[4])] = { n: Number(r[7]) || 0, by: String(r[8] || ''), at: r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'h:mm a') : '', leave: r[12] === true || String(r[12]).toUpperCase() === 'TRUE',
      ext: r[13] === true || String(r[13]).toUpperCase() === 'TRUE', note: String(r[14] || '') };
  });
  Object.keys(out).forEach(function (k) { Object.keys(out[k]).forEach(function (id) { const x = out[k][id]; if (!x.n && !x.ext && !x.note) delete out[k][id]; }); });
  return out;
}
function psProgress_(sheet, checks) {
  const items = psItems_(sheet);
  checks = checks || {};
  return { total: items.length, done: items.filter(function (it) { return checks[it.id] && checks[it.id].n >= it.qty; }).length,
    short: items.filter(function (it) { return checks[it.id] && checks[it.id].n > 0 && checks[it.id].n < it.qty; }).length,
    extra: items.filter(function (it) { return checks[it.id] && checks[it.id].n > it.qty; }).length };
}
/*
 * Split loads: a big job can go out on several trucks the same day (same contract, a visit per truck). They share one
 * pull sheet: each truck records how many of each line it took, and a line is loaded when the trucks together have
 * the pull sheet amount. combined = { itemId: { n: total, trucks: [{ key, truck, n, by, at, leave }] } }.
 */
function psSiblings_(dk, contract, day, kind) {
  const c = psContract_(contract), out = [];
  day = day || (readSchedule_(dk)[dk]);
  if (!day) return out;
  day.vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (psUses_(j, kind) && psContract_(j.contract) === c) out.push({ key: j.key, truck: v.vehicle }); }); });
  return out;
}
function psCombined_(checksDay, sibs) {
  const comb = {};
  sibs.forEach(function (sb) {
    const ch = checksDay[sb.key] || {};
    Object.keys(ch).forEach(function (id) {
      const x = comb[id] || (comb[id] = { n: 0, trucks: [] });
      x.n += ch[id].n;
      if (ch[id].ext) x.ext = { by: ch[id].by, note: ch[id].note, truck: sb.truck };
      else if (ch[id].note) x.reason = ch[id].note;
      x.trucks.push({ key: sb.key, truck: sb.truck, n: ch[id].n, by: ch[id].by, at: ch[id].at, leave: !!ch[id].leave, ext: !!ch[id].ext, note: ch[id].note });
    });
  });
  return comb;
}
function psProgressC_(sheet, comb, mine, bonus) {
  bonus = bonus || {};
  const items = psItems_(sheet).map(function (it) { return bonus[it.id] ? Object.assign({}, it, { qty: it.qty + bonus[it.id] }) : it; });
  const n = function (it) { return comb[it.id] ? comb[it.id].n : 0; };
  return { total: items.length, done: items.filter(function (it) { return n(it) >= it.qty; }).length,
    short: items.filter(function (it) { return n(it) > 0 && n(it) < it.qty; }).length,
    extra: items.filter(function (it) { return n(it) > it.qty; }).length,
    external: items.filter(function (it) { return comb[it.id] && comb[it.id].ext; }).length,
    addressed: items.filter(function (it) { const x = comb[it.id]; return n(it) >= it.qty || (x && (x.ext || x.reason)); }).length,
    mine: mine ? items.filter(function (it) { return mine[it.id] && mine[it.id].n > 0; }).length : 0 };
}
/** Other trucks' counts for each item, for one visit's pull sheet screen: { itemId: [{ truck, n, by, at }] }. */
function psOthers_(comb, key) {
  const o = {};
  Object.keys(comb).forEach(function (id) {
    const t = comb[id].trucks.filter(function (x) { return x.key !== key; }).map(function (x) { return { truck: x.truck, n: x.n, by: x.by, at: x.at, ext: x.ext, note: x.note }; });
    if (t.length) o[id] = t;
  });
  return o;
}
/**
 * For the jobs list: { visitKey: { total, done, short, extra, addressed, mine, split } } for the day's visits that have
 * a pull sheet. kind 'Delivery' = deliveries (the checklist while loading); 'Pickup' = pickups (checked back).
 */
function psDay_(dk, day, kind) {
  kind = kind || 'Delivery';
  const all = psAll_();
  if (!Object.keys(all).length) return {};
  let checks = null, spares = null;
  const out = {};
  day.vehicles.forEach(function (v) {
    v.jobs.forEach(function (j) {
      if (!psUses_(j, kind)) return;
      const p = all[psContract_(j.contract)];
      if (!p) return;
      if (!checks) checks = psChecksDay_(dk, kind);
      let bonus = {};
      if (kind === 'Pickup') { if (!spares) spares = psSparesById_(day); bonus = spares[psContract_(j.contract)] || {}; }
      const sibs = psSiblings_(dk, j.contract, day, kind);
      const pr = psProgressC_(p.sheet, psCombined_(checks, sibs), checks[j.key] || {}, bonus);
      pr.split = sibs.filter(function (x) { return x.key !== j.key; }).map(function (x) { return x.truck; });
      if (p.file) pr.file = p.file;
      out[j.key] = pr;
    });
  });
  return out;
}
/** Spares left on site, by item, for the day's pickups: { contract: { itemId: n } }. */
function psSparesById_(day) {
  const cs = [];
  day.vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (psIsPU_(j) && j.contract) cs.push(j.contract); }); });
  const sp = cs.length ? psSpares_(cs) : {};
  const out = {};
  Object.keys(sp).forEach(function (c) { out[c] = {}; sp[c].forEach(function (x) { if (x.id) out[c][x.id] = (out[c][x.id] || 0) + x.n; }); });
  return out;
}

/** The office (positions with "Add and replace pull sheets") saves pull sheets read on their phone or computer. Crew and leads can't add, replace or change them. */
function savePullSheet(pin, sheet, mpin, name) {
  checkPin_(pin);
  const me = lcActor_(mpin, name);
  if (me.needSignIn || !me.name) return { ok: false, needManager: true, message: 'Adding a pull sheet needs to show who did it. Sign in with your own account.' };
  // Crew and leads only check items off; the list itself comes from the office (managers and owners).
  if (!canRole_(me.role, 'pullsheets')) return { ok: false, message: 'Adding or replacing a pull sheet is for the office (sales, managers and owners). Crew and leads check items off.' };
  sheet = sheet || {};
  const c = psContract_(sheet.contract);
  if (!c) return { ok: false, message: 'No contract number found on that pull sheet.' };
  const cats = (sheet.cats || []).map(function (cat) {
    return { name: String(cat.name || 'Items').slice(0, 60), items: (cat.items || []).slice(0, 300).map(function (it) {
      return { id: String(it.id || '').slice(0, 70), qty: Math.max(0, Math.min(100000, Math.round(Number(it.qty) || 0))), name: String(it.name || '').slice(0, 160),
        sub: !!it.sub, attrs: String(it.attrs || '').slice(0, 200), notes: String(it.notes || '').slice(0, 300) };
    }).filter(function (it) { return it.id && it.name && it.qty > 0; }) };
  }).filter(function (cat) { return cat.items.length; });
  if (!cats.length) return { ok: false, message: 'No items found on that pull sheet.' };
  const clean = { contract: c, title: String(sheet.title || '').slice(0, 160), sales: String(sheet.sales || '').slice(0, 80), delivery: String(sheet.delivery || '').slice(0, 160), cats: cats };
  // A sheet cell holds 50,000 characters: very long pull sheets drop notes, then details, to fit.
  if (JSON.stringify(clean).length > 48000) psItems_(clean).forEach(function (it) { it.notes = ''; });
  if (JSON.stringify(clean).length > 48000) psItems_(clean).forEach(function (it) { it.attrs = ''; });
  if (JSON.stringify(clean).length > 48000) return { ok: false, message: 'That pull sheet is too long to save in one piece.' };
  const lines = psItems_(clean).length, pieces = psItems_(clean).reduce(function (n, it) { return n + it.qty; }, 0);
  // The PDF itself goes in the job folder next to the site maps and photos, viewable by link like site maps.
  let fileId = '';
  if (sheet.b64) {
    try {
      const bytes = Utilities.base64Decode(String(sheet.b64));
      if (bytes.length > SM_MAX_BYTES) return { ok: false, message: 'That PDF is over 20 MB.' };
      const folder = jobFolder_({ contract: c, jobName: (clean.title || 'Job').replace(/\s*#\d+\s*$/, '') });
      const f = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', 'Pull sheet - ' + (cleanName_(clean.title || c) || c) + '.pdf'));
      smShare_(f.getId());
      fileId = f.getId();
    } catch (e) { console.error('Pull sheet PDF: ' + e); }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = psSheet_();
    if (sh.getLastRow() > 1) {
      const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
      vals.forEach(function (r, i) { if (psContract_(r[1]) === c && String(r[8]) === 'Active') sh.getRange(i + 2, 9).setValue('Replaced'); });
    }
    sh.appendRow([new Date(), "'" + c, clean.title, me.name, me.role, lines, pieces, String(sheet.file || '').slice(0, 120), 'Active', JSON.stringify(clean), fileId]);
    PropertiesService.getScriptProperties().setProperty('PS_VER', String(Date.now()));
    bumpVersion_('activity', true);
  } finally { lock.releaseLock(); }
  const upcoming = psUpcoming_(c);
  return { ok: true, contract: c, lines: lines, pieces: pieces, jobs: upcoming,
    file: fileId, message: 'Pull sheet saved: ' + lines + ' lines' + (sheet.b64 && !fileId ? ' (the PDF itself couldn’t be saved; the list is)' : '') + (upcoming.length ? '' : '. No delivery for #' + c + ' on the schedule in the next 2 weeks yet; it will show up once it’s scheduled.') };
}
/** Deliveries for a contract from today through 14 days out (for the upload message). */
function psUpcoming_(c) {
  const from = dateKey_(new Date()), to = dateKey_(addDays_(new Date(), 14));
  const out = [];
  try {
    const sched = readSchedule_(from, to);
    Object.keys(sched).forEach(function (dk) {
      sched[dk].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (psUses_(j) && psContract_(j.contract) === c) out.push({ day: dk, truck: v.vehicle, job: j.jobName }); }); });
    });
  } catch (e) { /* message only */ }
  return out;
}
/** The pull sheet screen for one visit: the list, who checked what, and the job's load check. */
function getPullSheet(pin, key) {
  checkPin_(pin);
  const found = lcJob_(key);
  if (!found) return { ok: false, message: 'This job is no longer on the schedule. Refresh.' };
  const p = psAll_()[psContract_(found.job.contract)];
  const lc = lcPublic_(readLoadChecks_(found.dk)[key]);
  const pickupWay = psPickupMode_(psRoleNow_()), isPU = psIsPU_(found.job);
  const base = { ok: true, key: key, job: found.job.jobName, contract: psContract_(found.job.contract), truck: found.vehicle, lc: lc, weekend: lcWeekend_(found.dk),
    mode: isPU ? 'pickup' : 'delivery', pickupWay: pickupWay };
  if (p && p.file) base.file = p.file;
  if (!p || (isPU && !pickupWay)) return Object.assign(base, { none: true });
  // The pickup way: deliveries just show the pull sheet (read only).
  if (!isPU && pickupWay) return Object.assign(base, { readOnly: true, sheet: p.sheet, by: p.by, at: p.at });
  const kind = isPU ? 'Pickup' : 'Delivery';
  const day = psChecksDay_(found.dk, kind);
  const checks = day[key] || {};
  const sched = readSchedule_(found.dk)[found.dk];
  const sibs = psSiblings_(found.dk, found.job.contract, sched, kind);
  const comb = psCombined_(day, sibs);
  const bonus = isPU ? ((psSparesById_(sched || { vehicles: [] })[psContract_(found.job.contract)]) || {}) : {};
  return Object.assign(base, { sheet: p.sheet, by: p.by, at: p.at, bonus: bonus,
    checks: checks, others: psOthers_(comb, key), split: sibs.filter(function (x) { return x.key !== key; }).map(function (x) { return x.truck; }),
    progress: psProgressC_(p.sheet, comb, checks, bonus) });
}
/**
 * Check (count = qty), mark short (0 < count < qty) or uncheck (count = 0) one item for a visit.
 * Anyone signed in with their own name can check items; undoing someone else's check needs a lead or above.
 * `queued` is the phone-clock time when the tap was made without signal (kept in the How column).
 */
function checkPullItem(pin, key, itemId, count, mpin, name, queued, leave, ext, note) {
  checkPin_(pin);
  const found = lcJob_(key);
  if (!found) return { ok: false, message: 'This job is no longer on the schedule.' };
  const off = Math.round((keyToDate_(found.dk) - keyToDate_(dateKey_(new Date()))) / 86400000);
  if (!lcInWindow_(off)) return { ok: false, message: 'Pull sheets are checked today through two days ahead.' };
  const p = psAll_()[psContract_(found.job.contract)];
  if (!p) return { ok: false, message: 'This job has no pull sheet anymore.' };
  const it = psItems_(p.sheet).find(function (x) { return x.id === itemId; });
  if (!it) return { ok: false, message: 'That item isn’t on the pull sheet anymore. Refresh.' };
  const me = lcActor_(mpin, name);
  const isPU = psIsPU_(found.job), pickupWay = psPickupMode_(me.role);
  if (isPU && !pickupWay) return { ok: false, message: 'Pickups don’t have a pull sheet checklist yet.' };
  if (!isPU && pickupWay) return { ok: false, message: 'Deliveries show the pull sheet to read. Items are checked back at pickup.' };
  const kind = isPU ? 'Pickup' : 'Delivery';
  if (me.needSignIn || !me.name) return { ok: false, needManager: true, message: 'Item checks show who did them. Sign in with your own account.' };
  // Extras allowed (spares), up to double the line plus 50.
  const n = Math.max(0, Math.min(it.qty * 2 + 50, Math.round(Number(count) || 0)));
  let lv = !!leave && n > 0;
  ext = !!ext;
  note = String(note || '').trim().slice(0, 120);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const all = psChecksDay_(found.dk, kind);
    const cur = (all[key] || {})[itemId];
    const lc = readLoadChecks_(found.dk)[key] || {};
    const sched = readSchedule_(found.dk)[found.dk];
    const sibs = psSiblings_(found.dk, found.job.contract, sched, kind);
    const bonus = isPU ? ((psSparesById_(sched || { vehicles: [] })[psContract_(found.job.contract)]) || {}) : {};
    const want = it.qty + (bonus[it.id] || 0);
    const otherN = sibs.reduce(function (m, sb) { return m + (sb.key !== key && all[sb.key] && all[sb.key][itemId] ? all[sb.key][itemId].n : 0); }, 0);
    if (isPU || otherN + n <= it.qty) lv = false; // only extras on a delivery can be left on site
    if (cur && n < cur.n && cur.by.toLowerCase() !== me.name.toLowerCase() && me.rank < 2) return { ok: false, message: 'Only ' + cur.by + ' or a lead can undo that check.' };
    if (lc.verified && me.rank < 3 && (!cur || cur.n !== n)) return { ok: false, message: 'This job is already verified. Ask a manager to change it.' };
    if (ext && !cur_ext_ok_(me)) return { ok: false, message: 'Marking a line as external delivery is for leads, managers and owners.' };
    if (otherN + n >= want && !ext) note = ''; // all of it: no short reason needed
    if ((cur ? cur.n : 0) !== n || (!!(cur && cur.leave) !== lv) || (!!(cur && cur.ext) !== ext) || ((cur && cur.note) || '') !== note) {
      const how = me.how + (queued ? ' · tapped ' + String(queued).slice(0, 20) + ' without signal' : '');
      pscSheet_().appendRow([new Date(), keyToDate_(found.dk), key, "'" + psContract_(found.job.contract), it.id, it.name, want, n, me.name, me.role, how, 'Active', lv, ext, note, kind]);
      bumpVersion_('activity', true);
    }
    const checks = Object.assign({}, all[key] || {});
    if (n || ext || note) checks[itemId] = { n: n, by: me.name, at: Utilities.formatDate(new Date(), tz_(), 'h:mm a'), leave: lv, ext: ext, note: note }; else delete checks[itemId];
    all[key] = checks;
    const comb = psCombined_(all, sibs);
    const prog = psProgressC_(p.sheet, comb, checks, bonus);
    return { ok: true, item: itemId, check: checks[itemId] || null, others: (psOthers_(comb, key)[itemId]) || [], progress: prog, allDone: prog.addressed === prog.total, canLoad: me.rank >= 2, lc: lcPublic_(lc) };
  } finally { lock.releaseLock(); }
}

/** For load-check emails and the Start day warning: "12/20 items" for a visit, or ''. */
function psLine_(dk, key, contract, checksDay) {
  if (psPickupAll_()) return '';
  const p = psAll_()[psContract_(contract)];
  if (!p) return '';
  const cd = checksDay || psChecksDay_(dk);
  const pr = psProgressC_(p.sheet, psCombined_(cd, psSiblings_(dk, contract)));
  return pr.done + '/' + pr.total + ' items';
}

/**
 * Spares left on site, by contract: { contract: [{ name, n }] } from the most recent delivery that left extras.
 * Shown on the pickup's job card so the crew brings back the pull sheet count plus the spares.
 */
function psSpares_(contracts) {
  const want = {};
  (contracts || []).forEach(function (c) { c = psContract_(c); if (c) want[c] = true; });
  if (!Object.keys(want).length) return {};
  const sh = SpreadsheetApp.getActive().getSheetByName(PSC_TAB);
  if (!sh || sh.getLastRow() < 2) return {};
  const latest = {}; // contract -> day -> visitKey -> itemId -> row (latest)
  sh.getRange(2, 1, sh.getLastRow() - 1, PSC_HEADERS.length).getValues().forEach(function (r) {
    const c = psContract_(r[3]);
    if (!want[c] || String(r[11]) === 'Removed' || (String(r[15] || '') || 'Delivery') !== 'Delivery') return;
    const day = String(r[2]).split('|')[0];
    const d = ((latest[c] = latest[c] || {})[day] = latest[c][day] || {});
    (d[String(r[2])] = d[String(r[2])] || {})[String(r[4])] = r;
  });
  const out = {};
  Object.keys(latest).forEach(function (c) {
    const days = Object.keys(latest[c]).sort();
    for (let i = days.length - 1; i >= 0; i--) {
      // All trucks of that delivery day together: extras = total loaded - pull sheet amount, if any truck marked them as left on site.
      const items = {};
      Object.keys(latest[c][days[i]]).forEach(function (vk) {
        const rows = latest[c][days[i]][vk];
        Object.keys(rows).forEach(function (id) {
          const r = rows[id], x = items[id] || (items[id] = { id: id, name: String(r[5]), qty: Number(r[6]) || 0, n: 0, leave: false });
          x.n += Number(r[7]) || 0;
          if (r[12] === true || String(r[12]).toUpperCase() === 'TRUE') x.leave = true;
        });
      });
      const list = Object.keys(items).map(function (id) { return items[id]; }).filter(function (x) { return x.leave && x.n > x.qty; })
        .map(function (x) { return { id: x.id, name: x.name, n: x.n - x.qty }; });
      if (list.length) { out[c] = list; break; }
    }
  });
  return out;
}

function cur_ext_ok_(me) { return me.rank >= 2; }
/** For saveLoadCheck: '' when Loaded may be signed, else why not (pull sheet lines not addressed yet). */
function psLoadBlock_(dk, key, job, role) {
  if (!psUses_(job) || psPickupMode_(role)) return ''; // the pickup way: loading isn't held up by the pull sheet
  const p = psAll_()[psContract_(job.contract)];
  if (!p) return '';
  const pr = psProgressC_(p.sheet, psCombined_(psChecksDay_(dk), psSiblings_(dk, job.contract)));
  const left = pr.total - pr.addressed;
  return left > 0 ? left + ' pull sheet ' + (left === 1 ? 'line still needs' : 'lines still need') + ' to be loaded, marked short with a reason, or marked external delivery before this job can be marked Loaded.' : '';
}
