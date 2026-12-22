/* ============================== Customer pick-ups and drop-offs at the warehouse ============================== */
/*
 * Goodshuffle orders the customer collects (or brings back) at the warehouse. Warehouse staff add one from its
 * Goodshuffle pull sheet PDF (or by hand), then walk it through three steps, each saved with who and when:
 *
 *   Customer pick-up (outgoing):  1 Staged (photos of the staged order)  2 Loaded (photos in the customer's vehicle)
 *                                 3 Customer signed (signature on the phone, or a photo of the signed receipt)
 *   Customer drop-off (return):   1 Unloaded (photos as it came back)    2 Checked in (count and condition note)
 *                                 3 Customer signed
 *
 * Kept in the "Customer Orders" tab of the Warehouse Prep_Timeline spreadsheet (one row per order; the first
 * columns are for people, the rest the app's). Photos, signatures, receipts and the pull sheet PDF are saved in the
 * job's Drive folder with the other job photos. The board updates live like warehouse tasks.
 */
const COR_TAB = 'Customer Orders';
const COR_HEADERS = ['Date', 'Time', 'Type', 'Customer', 'Contract #', 'Phone', 'Status', 'Staged', 'Loaded', 'Signed', 'Notes',
  'Staged By', 'Staged At', 'Staged Photos', 'Loaded By', 'Loaded At', 'Loaded Photos', 'Count Note',
  'Customer Name', 'Signed Via', 'Signature', 'Receipt Photo', 'Handed Off By', 'Handed Off At',
  'Pull Sheet File', 'Items', 'Created By', 'Created At', 'ID', 'Truck By', 'Truck At', 'Team Notes', 'Moved From'];
const COR_VISIBLE = 11;
const COR_TYPES = ['Pick-up', 'Drop-off'];
const COR_STEPS = {
  'Pick-up': { stage: 'Staged', load: 'Loaded', sign: 'Customer signed' },
  'Drop-off': { stage: 'Unloaded', load: 'Checked in', sign: 'Customer signed' },
};

function corSheet_() {
  const ss = wtBook_();
  let sh = ss.getSheetByName(COR_TAB);
  if (!sh) {
    sh = ss.insertSheet(COR_TAB);
    sh.getRange(1, 1, 1, COR_HEADERS.length).setValues([COR_HEADERS]).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
    sh.getRange('E:E').setNumberFormat('@');
    try { sh.hideColumns(COR_VISIBLE + 1, COR_HEADERS.length - COR_VISIBLE); } catch (e) { /* stays visible */ }
    [90, 80, 80, 200, 100, 120, 110, 70, 70, 70, 240].forEach(function (w, i) { try { sh.setColumnWidth(i + 1, w); } catch (e) { /* fine */ } });
  } else {
    const added = ensureHeaders_(sh, COR_HEADERS);
    added.forEach(function (h) { try { sh.hideColumns(COR_HEADERS.indexOf(h) + 1); } catch (e) { /* stays visible */ } });
  }
  return sh;
}
function corRows_() {
  const sh = corSheet_();
  if (sh.getLastRow() < 2) return [];
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, COR_HEADERS.length).getValues();
  const tzs = tz_();
  return vals.map(function (r, i) {
    const o = { row: i + 2 };
    COR_HEADERS.forEach(function (h, c) { o[h] = r[c]; });
    o.dateKey = r[0] instanceof Date ? Utilities.formatDate(r[0], tzs, 'yyyy-MM-dd') : (parseDateKey_(String(r[0] || '')) || '');
    return o;
  }).filter(function (o) { return o['ID']; });
}
function corWhen_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'EEE M/d h:mm a') : String(v || ''); }
function corList_(v) { return String(v || '').split('\n').filter(function (x) { return /https?:/.test(x); }); }
function corPublic_(o, full) {
  const type = COR_TYPES.indexOf(String(o['Type'])) !== -1 ? String(o['Type']) : 'Pick-up';
  const L = COR_STEPS[type];
  const step = function (k, by, at, photos) { return { label: L[k], done: !!o[by], by: String(o[by] || ''), at: corWhen_(o[at]), photos: photos ? corList_(o[photos]).length : 0 }; };
  const out = {
    id: String(o['ID']), type: type, dateKey: o.dateKey, date: o.dateKey ? niceDate_(o.dateKey) : '', time: String(o['Time'] || ''),
    customer: String(o['Customer'] || ''), contract: String(o['Contract #'] || '').replace(/^'/, ''), phone: String(o['Phone'] || ''), notes: String(o['Notes'] || ''),
    status: String(o['Status'] || 'Scheduled'),
    steps: { stage: step('stage', 'Staged By', 'Staged At', 'Staged Photos'), load: step('load', 'Loaded By', 'Loaded At', 'Loaded Photos'),
      sign: { label: L.sign, done: !!o['Handed Off By'], by: String(o['Handed Off By'] || ''), at: corWhen_(o['Handed Off At']), customer: String(o['Customer Name'] || ''),
        via: String(o['Signed Via'] || ''), photos: (o['Signature'] ? 1 : 0) + (o['Receipt Photo'] ? 1 : 0) } },
    countNote: String(o['Count Note'] || ''), file: String(o['Pull Sheet File'] || ''), hasItems: !!String(o['Items'] || ''),
    itemCount: (String(o['Items'] || '').match(/"qty":/g) || []).length, created: corWhen_(o['Created At']), createdBy: String(o['Created By'] || ''),
  };
  out.done = out.steps.sign.done;
  out.movedFrom = String(o['Moved From'] || '') ? niceDate_(String(o['Moved From'])) : '';
  // Notes from sales and the warehouse for whoever handles the order, newest last: [{ id, by, role, at, text }].
  const tn = corTeamNotes_(o);
  out.noteCount = tn.length;
  out.lastNote = tn.length ? { by: tn[tn.length - 1].by, role: tn[tn.length - 1].role, at: tn[tn.length - 1].at, text: String(tn[tn.length - 1].text).slice(0, 140) } : null;
  if (full) out.teamNotes = tn;
  // Going out on an Tentwell truck instead (Tentwell delivers, or Tentwell picks it back up): off the pickups list, kept for the record.
  out.truck = !out.done && !!o['Truck By'] ? { by: String(o['Truck By']), at: corWhen_(o['Truck At']) } : null;
  if (full) { try { out.items = JSON.parse(String(o['Items'] || 'null')); } catch (e) { out.items = null; } }
  return out;
}
/** The board: open orders from a week back through two weeks ahead, and ones finished in the last 3 days. */
function corBoard_() {
  const today = dateKey_(new Date());
  const from = dateKey_(addDays_(new Date(), -7)), to = dateKey_(addDays_(new Date(), 14)), recent = dateKey_(addDays_(new Date(), -3));
  return corRows_().map(function (o) { return corPublic_(o); })
    .filter(function (o) { return o.done ? o.dateKey >= recent : (!o.dateKey || (o.dateKey >= (o.truck ? recent : from) && o.dateKey <= to)); })
    .sort(function (a, b) { return (a.done - b.done) || (a.dateKey < b.dateKey ? -1 : a.dateKey > b.dateKey ? 1 : 0) || (a.time < b.time ? -1 : 1); })
    .map(function (o) { o.today = o.dateKey === today; o.late = !o.done && !o.truck && o.dateKey && o.dateKey < today; return o; });
}
/**
 * Open customer orders whose contract is also on the truck schedule as the same trip by Tentwell (a pick-up the delivery
 * team is taking out, or a drop-off Tentwell is picking up), within 3 days of the order's date: { orderId: 'Fri 12/18 · 1 Titan' }.
 * Shown as a hint so staff can take it off the pickups list. Cached with the schedule's version.
 */
function corTruckHints_(orders) {
  const open = orders.filter(function (o) { return !o.done && !o.truck && o.contract && o.dateKey; });
  if (!open.length) return {};
  const ck = 'cortruck:' + currentVersion_() + ':' + open.map(function (o) { return o.id + o.dateKey; }).join(',').length;
  const c = CacheService.getScriptCache();
  const hit = c.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const keys = open.map(function (o) { return o.dateKey; }).sort();
  const from = dateKey_(addDays_(keyToDate_(keys[0]), -3)), to = dateKey_(addDays_(keyToDate_(keys[keys.length - 1]), 3));
  const byContract = {};
  let days = {};
  try { days = readSchedule_(from, to); } catch (e) { return {}; }
  Object.keys(days).forEach(function (dk) {
    ((days[dk] && days[dk].vehicles) || []).forEach(function (v) {
      (v.jobs || []).forEach(function (j) {
        const num = String(j.contract || '').replace(/\D/g, '');
        if (!num || j.stop) return;
        const kind = /PU/.test(String(j.delPu || '')) && !/DEL/.test(String(j.delPu || '')) ? 'PU' : 'DEL';
        (byContract[num] = byContract[num] || []).push({ dk: dk, kind: kind, vehicle: String(v.vehicle || j.vehicle || '') });
      });
    });
  });
  const out = {};
  open.forEach(function (o) {
    const want = o.type === 'Pick-up' ? 'DEL' : 'PU';
    const near = (byContract[o.contract] || []).filter(function (x) { return x.kind === want && Math.abs(keyToDate_(x.dk) - keyToDate_(o.dateKey)) <= 3 * 86400000; })[0];
    if (near) out[o.id] = niceDate_(near.dk) + (near.vehicle ? ' · ' + near.vehicle : '');
  });
  try { c.put(ck, JSON.stringify(out), 600); } catch (e) { /* fine */ }
  return out;
}
/**
 * Take an order off the pickups list because an Tentwell truck is doing that trip (or put it back with undo: true).
 * Anyone signed in. Re-uploading the Goodshuffle export keeps it off: the upload updates the same row.
 */
function customerOrderTruck(pin, id, p) {
  checkPin_(pin);
  p = p || {};
  const who = corWho_(p);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let o;
  try {
    o = corFind_(id);
    if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
    if (o['Handed Off By']) return { ok: false, message: 'This one is already signed off.' };
    const sh = corSheet_();
    const H = {};
    COR_HEADERS.forEach(function (h, i) { H[h] = i + 1; });
    const pub = corPublic_(o);
    if (p.undo) {
      sh.getRange(o.row, H['Truck By']).setValue(''); sh.getRange(o.row, H['Truck At']).setValue('');
      sh.getRange(o.row, H['Status']).setValue(pub.steps.load.done ? COR_STEPS[pub.type].load : pub.steps.stage.done ? COR_STEPS[pub.type].stage : (pub.type === 'Pick-up' ? 'Scheduled' : 'Expected'));
    } else {
      sh.getRange(o.row, H['Truck By']).setValue(who); sh.getRange(o.row, H['Truck At']).setValue(new Date());
      sh.getRange(o.row, H['Status']).setValue(pub.type === 'Pick-up' ? 'Tentwell truck delivering' : 'Tentwell truck picking up');
    }
    o = corFind_(id);
  } finally { lock.releaseLock(); }
  wtBump_();
  try { mgrLog_(p.undo ? 'Customer order back on the pickups list' : 'Customer order going by Tentwell truck', o.dateKey, '', who, String(o['Customer'] || '') + ' #' + String(o['Contract #'] || '') + ' (' + o['Type'] + ')'); } catch (e) { /* fine */ }
  return { ok: true, order: corPublic_(o, true), orders: corBoard_(), message: p.undo ? 'Back on the pickups list.' : 'Off the pickups list: going on an Tentwell truck.' };
}
function corFind_(id) { return corRows_().filter(function (o) { return String(o['ID']) === String(id || ''); })[0] || null; }
function corFolder_(o) { return jobFolder_({ contract: String(o['Contract #'] || '').replace(/^'/, '') || 'Customer orders', jobName: String(o['Customer'] || 'Customer order') }); }
function corSave_(folder, dataUrl, name) {
  const m = String(dataUrl || '').match(/^data:(image\/(?:png|jpeg|jpg|webp));base64,(.+)$/);
  if (!m) return '';
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + (m[1] === 'image/png' ? '.png' : '.jpg'))).getUrl();
}
function corWho_(p) { return CURRENT_USER_ || String((p && p.by) || '').trim().slice(0, 60) || 'Warehouse'; }

/* ---------- Notes on an order (sales leads and warehouse staff) ---------- */
function corTeamNotes_(o) {
  try { const a = JSON.parse(String(o['Team Notes'] || '[]')); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function corNoteRole_() { const r = (CURRENT_ACCT_ && CURRENT_ACCT_.role) || ''; return r === 'Crew' ? 'Warehouse' : r; }
function corNoteNew_(text, who) {
  return { id: 'N' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), by: who, role: corNoteRole_(), at: corWhen_(new Date()), text: String(text).trim().slice(0, 1000) };
}
function corNotesWrite_(sh, row, list) {
  const col = COR_HEADERS.indexOf('Team Notes') + 1;
  sh.getRange(row, col).setValue(list.length ? JSON.stringify(list.slice(-60)).slice(0, 48000) : '');
}
/**
 * Move an order to another day (and time). Anyone signed in. Noted on the order with who, from and to, and when.
 * 'Moved From' keeps the Goodshuffle date, so re-uploading the same export doesn't move it back; a new date from
 * Goodshuffle still wins.
 */
function moveCustomerOrder(pin, id, p) {
  checkPin_(pin);
  p = p || {};
  const dk = parseDateKey_(String(p.date || ''));
  if (!dk) return { ok: false, message: 'Pick the new date.' };
  const who = corWho_(p);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let o, msg;
  try {
    o = corFind_(id);
    if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
    if (o['Handed Off By']) return { ok: false, message: 'This one is already signed off.' };
    const sh = corSheet_();
    const H = {};
    COR_HEADERS.forEach(function (h, i) { H[h] = i + 1; });
    const oldDk = o.dateKey, oldT = String(o['Time'] || ''), time = p.time == null ? oldT : String(p.time || '').trim().slice(0, 40);
    if (oldDk === dk && oldT === time) return { ok: true, order: corPublic_(o, true), orders: corBoard_(), message: 'No change.' };
    sh.getRange(o.row, H['Date']).setValue(Utilities.formatDate(keyToDate_(dk), tz_(), 'M/d/yyyy'));
    sh.getRange(o.row, H['Time']).setValue(time);
    if (!String(o['Moved From'] || '') && oldDk) sh.getRange(o.row, H['Moved From']).setValue(oldDk);
    const from = (oldDk ? niceDate_(oldDk) : 'no date') + (oldT ? ' ' + oldT : ''), to = niceDate_(dk) + (time ? ' ' + time : '');
    const list = corTeamNotes_(o);
    list.push(corNoteNew_('Moved from ' + from + ' to ' + to + (p.why ? ': ' + String(p.why).trim().slice(0, 300) : '') + '.', who));
    corNotesWrite_(sh, o.row, list);
    msg = 'Moved to ' + to + '.';
    o = corFind_(id);
    try { mgrLog_('Customer order moved', dk, '', who, String(o['Customer'] || '') + ' #' + String(o['Contract #'] || '') + ': ' + from + ' → ' + to); } catch (e) { /* fine */ }
  } finally { lock.releaseLock(); }
  wtBump_();
  return { ok: true, order: corPublic_(o, true), orders: corBoard_(), message: msg };
}

/** Add a note to an order. Anyone signed in. */
function addCustomerOrderNote(pin, id, p) {
  checkPin_(pin);
  p = p || {};
  const text = String(p.text || '').trim();
  if (text.length < 2) return { ok: false, message: 'Write the note first.' };
  const who = corWho_(p);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let o;
  try {
    o = corFind_(id);
    if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
    const list = corTeamNotes_(o);
    list.push(corNoteNew_(text, who));
    corNotesWrite_(corSheet_(), o.row, list);
    o = corFind_(id);
  } finally { lock.releaseLock(); }
  wtBump_();
  try { mgrLog_('Customer order note', o.dateKey, '', who, String(o['Customer'] || '') + ' #' + String(o['Contract #'] || '') + ': ' + text.slice(0, 120)); } catch (e) { /* fine */ }
  return { ok: true, order: corPublic_(o, true), message: 'Note added.' };
}
/** Remove a note: the person who wrote it, or a manager with warehouse task access. */
function removeCustomerOrderNote(pin, mpin, id, noteId) {
  checkPin_(pin);
  let mgr = false;
  try { mgr = !!mpin && can_(mpin, 'tasks'); } catch (e) { mgr = false; }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let o;
  try {
    o = corFind_(id);
    if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
    const list = corTeamNotes_(o);
    const n = list.filter(function (x) { return x.id === noteId; })[0];
    if (!n) return { ok: true, order: corPublic_(o, true), message: 'Already removed.' };
    if (!mgr && n.by !== (CURRENT_USER_ || '')) return { ok: false, message: 'Only ' + n.by + ' or a manager can remove this note.' };
    corNotesWrite_(corSheet_(), o.row, list.filter(function (x) { return x.id !== noteId; }));
    o = corFind_(id);
  } finally { lock.releaseLock(); }
  wtBump_();
  return { ok: true, order: corPublic_(o, true), message: 'Note removed.' };
}

/** One order with its item list (for the order screen). */
function getCustomerOrder(pin, id) {
  checkPin_(pin);
  const o = corFind_(id);
  if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
  const pub = corPublic_(o, true);
  try { pub.sched = corTruckHints_([pub])[pub.id] || ''; } catch (e) { /* no hint */ }
  return { ok: true, order: pub, canEdit: false };
}
/**
 * p = { type, contract, customer, phone, date (yyyy-mm-dd), time, notes, items (parsed pull sheet), pdf (base64) or fileId, by }
 * Anyone signed in can add one. Uploading the same contract again updates its open order of that type (new date,
 * time, items), like the schedule does; a finished order is left alone and a new one is made.
 */
function addCustomerOrder(pin, p) {
  checkPin_(pin);
  p = p || {};
  const who = corWho_(p);
  let r;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { r = corAdd_(p, who, { rows: corRows_() }); } finally { lock.releaseLock(); }
  if (!r.ok) return r;
  wtBump_();
  try { mgrLog_('Customer ' + r.type.toLowerCase() + (r.updated ? ' updated' : ' added'), r.dk, '', who, (r.customer || '') + (r.contract ? ' #' + r.contract : '')); } catch (e) { /* fine */ }
  return { ok: true, orders: corBoard_(), fileId: r.fileId, updated: r.updated, message: 'Customer ' + r.type.toLowerCase() + (r.updated ? ' updated' : ' saved') + ' for ' + niceDate_(r.dk) + '.' };
}
/** Many at once (a Goodshuffle project list export): list = [p, …] as above. One save, one board update. */
function addCustomerOrders(pin, list) {
  checkPin_(pin);
  list = (list || []).slice(0, 150);
  if (!list.length) return { ok: false, message: 'Nothing to add.' };
  const who = corWho_(list[0]);
  let added = 0, updated = 0;
  const bad = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cache = { rows: corRows_() };
    list.forEach(function (p) {
      const r = corAdd_(p || {}, who, cache);
      if (!r.ok) bad.push(((p && (p.customer || p.contract)) || 'An order') + ': ' + r.message);
      else if (r.updated) updated++; else added++;
    });
  } finally { lock.releaseLock(); }
  wtBump_();
  try { mgrLog_('Customer orders from Goodshuffle', dateKey_(new Date()), '', who, added + ' added, ' + updated + ' updated'); } catch (e) { /* fine */ }
  const parts = [];
  if (added) parts.push(added + ' added');
  if (updated) parts.push(updated + ' updated');
  return { ok: !!(added + updated), orders: corBoard_(), added: added, updated: updated, errors: bad.slice(0, 5),
    message: (parts.length ? 'Customer orders: ' + parts.join(', ') + '.' : 'Nothing was added.') + (bad.length ? ' ' + bad.length + ' skipped: ' + bad[0] : '') };
}
/**
 * One order, inside the lock. Uploading the same contract again updates its open order of that type (date, time,
 * items) like the schedule does; a finished order is left alone and a new one is made. Blank fields don't wipe
 * what's there, and a top-level-only item list (itemsWeak) doesn't replace a full pull sheet list.
 */
function corAdd_(p, who, cache) {
  const type = COR_TYPES.indexOf(p.type) !== -1 ? p.type : '';
  if (!type) return { ok: false, message: 'Pick pick-up or drop-off.' };
  const customer = String(p.customer || '').trim().slice(0, 120);
  const contract = String(p.contract || '').replace(/\D/g, '').slice(0, 12);
  if (!customer && !contract) return { ok: false, message: 'Add the customer or the contract #.' };
  const dk = parseDateKey_(String(p.date || ''));
  if (!dk) return { ok: false, message: 'Pick the date.' };
  let items = '';
  if (p.items && p.items.cats) {
    const slim = { title: String(p.items.title || ''), delivery: String(p.items.delivery || ''), cats: (p.items.cats || []).slice(0, 40).map(function (c) {
      return { name: String(c.name || '').slice(0, 80), items: (c.items || []).slice(0, 200).map(function (it) { return { qty: Number(it.qty) || 0, name: String(it.name || '').slice(0, 120), sub: !!it.sub }; }) }; }) };
    items = JSON.stringify(slim).slice(0, 48000);
  }
  const sh = corSheet_();
  const same = contract ? cache.rows.filter(function (o) { return String(o['Contract #']).replace(/\D/g, '') === contract && String(o['Type']) === type && !o['Handed Off By']; })[0] : null;
  let fileId = String(p.fileId || '').replace(/[^\w-]/g, '') || (same ? String(same['Pull Sheet File'] || '') : '');
  if (p.pdf) {
    try {
      const bytes = Utilities.base64Decode(String(p.pdf));
      if (bytes.length > 20 * 1024 * 1024) return { ok: false, message: 'That PDF is over 20 MB.' };
      const f = corFolder_({ 'Contract #': contract, 'Customer': customer }).createFile(Utilities.newBlob(bytes, 'application/pdf', 'Pull sheet - ' + (cleanName_(customer || contract) || contract) + ' (customer ' + type.toLowerCase() + ').pdf'));
      smShare_(f.getId());
      fileId = f.getId();
    } catch (e) { return { ok: false, message: 'The PDF couldn’t be saved. Try again.' }; }
  }
  const H = {};
  COR_HEADERS.forEach(function (h, i) { H[h] = i + 1; });
  const set = function (row, h, v) { sh.getRange(row, H[h]).setValue(v); };
  const dateText = Utilities.formatDate(keyToDate_(dk), tz_(), 'M/d/yyyy');
  if (same) {
    const movedFrom = String(same['Moved From'] || '');
    if (movedFrom && movedFrom === dk) { /* moved in the app; Goodshuffle still has the old date: keep the app's */ }
    else {
      if (same.dateKey !== dk) set(same.row, 'Date', dateText);
      if (movedFrom) set(same.row, 'Moved From', '');
    }
    if (p.time != null && !(movedFrom && movedFrom === dk) && String(p.time) !== String(same['Time'] || '')) set(same.row, 'Time', String(p.time || ''));
    if (customer && customer !== String(same['Customer'] || '')) set(same.row, 'Customer', customer);
    if (p.phone && String(p.phone) !== String(same['Phone'] || '')) set(same.row, 'Phone', String(p.phone));
    if (p.notes && !String(same['Notes'] || '').trim()) set(same.row, 'Notes', String(p.notes || '').slice(0, 1000));
    if (items && (!p.itemsWeak || !String(same['Items'] || '').trim()) && items !== String(same['Items'] || '')) set(same.row, 'Items', items);
    if (fileId && fileId !== String(same['Pull Sheet File'] || '')) set(same.row, 'Pull Sheet File', fileId);
    if (p.teamNote && String(p.teamNote).trim().length > 1) {
      const list = corTeamNotes_(same);
      if (!list.some(function (x) { return x.text === String(p.teamNote).trim(); })) { list.push(corNoteNew_(p.teamNote, who)); corNotesWrite_(sh, same.row, list); same['Team Notes'] = JSON.stringify(list); }
    }
    same.dateKey = dk;
  } else {
    const id = 'C' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const vals = { 'Date': dateText, 'Time': String(p.time || ''), 'Type': type, 'Customer': customer, 'Contract #': contract, 'Phone': String(p.phone || ''),
      'Status': type === 'Pick-up' ? 'Scheduled' : 'Expected', 'Staged': false, 'Loaded': false, 'Signed': false, 'Notes': String(p.notes || '').slice(0, 1000),
      'Pull Sheet File': fileId, 'Items': items, 'Created By': who, 'Created At': new Date(), 'ID': id,
      'Team Notes': p.teamNote && String(p.teamNote).trim().length > 1 ? JSON.stringify([corNoteNew_(p.teamNote, who)]) : '' };
    sh.appendRow(COR_HEADERS.map(function (h) { return h in vals ? vals[h] : ''; }));
    try { sh.getRange(sh.getLastRow(), H['Staged'], 1, 3).insertCheckboxes(); } catch (e) { /* fine */ }
    const o = { row: sh.getLastRow(), dateKey: dk };
    COR_HEADERS.forEach(function (h) { o[h] = h in vals ? vals[h] : ''; });
    cache.rows.push(o);
  }
  return { ok: true, updated: !!same, fileId: fileId, type: type, dk: dk, customer: customer, contract: contract };
}

/**
 * The three steps. step = 'stage' | 'load' | 'sign'; p = { photos: [dataUrl], note, name, sig (PNG), receipt (photo), by, undo }
 */
function customerOrderStep(pin, id, step, p) {
  checkPin_(pin);
  p = p || {};
  const who = corWho_(p);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let o;
  try {
    o = corFind_(id);
    if (!o) return { ok: false, message: 'That order was removed. Refresh.' };
    const pub = corPublic_(o);
    if (pub.truck && !p.undo) return { ok: false, message: 'This one is going on an Tentwell truck. Put it back on the pickups list first.' };
    const L = COR_STEPS[pub.type];
    const sh = corSheet_();
    const H = {};
    COR_HEADERS.forEach(function (h, i) { H[h] = i + 1; });
    const set = function (h, v) { sh.getRange(o.row, H[h]).setValue(v); };
    const stamp = new Date();
    const label = (o.dateKey || dateKey_(stamp)) + ' customer ' + pub.type.toLowerCase() + ' ';
    if (p.undo) {
      if (step === 'sign') { ['Customer Name', 'Signed Via', 'Signature', 'Receipt Photo', 'Handed Off By', 'Handed Off At'].forEach(function (h) { set(h, ''); }); set('Signed', false); }
      else if (step === 'load') { if (pub.steps.sign.done) return { ok: false, message: 'Undo the customer sign-off first.' }; ['Loaded By', 'Loaded At', 'Count Note'].forEach(function (h) { set(h, ''); }); set('Loaded', false); }
      else if (step === 'stage') { if (pub.steps.load.done) return { ok: false, message: 'Undo “' + L.load + '” first.' }; ['Staged By', 'Staged At'].forEach(function (h) { set(h, ''); }); set('Staged', false); }
      set('Status', step === 'stage' ? (pub.type === 'Pick-up' ? 'Scheduled' : 'Expected') : step === 'load' ? L.stage : L.load);
    } else {
      const photos = (p.photos || []).filter(function (d) { return /^data:image\//.test(String(d)); }).slice(0, 12);
      if (step !== 'stage' && !pub.steps.stage.done) return { ok: false, message: 'Do “' + L.stage + '” first.' };
      if (step === 'stage' && !photos.length) return { ok: false, message: 'Take at least one photo of the order ' + (pub.type === 'Pick-up' ? 'staged' : 'as it came back') + '.' };
      if (step === 'load' && pub.type === 'Pick-up' && !photos.length) return { ok: false, message: 'Take at least one photo of the order in the customer’s vehicle.' };
      if (step === 'load' && pub.type === 'Drop-off' && !String(p.note || '').trim()) return { ok: false, message: 'Write the count: all back, or what’s missing or damaged.' };
      if (step === 'sign' && String(p.name || '').trim().length < 2) return { ok: false, message: 'Type the customer’s name.' };
      const folder = photos.length || p.sig || p.receipt ? corFolder_(o) : null;
      const saved = photos.map(function (d, i) { return corSave_(folder, d, label + L[step].toLowerCase() + ' ' + (i + 1)); }).filter(String);
      if (step === 'stage') {
        if (!saved.length) return { ok: false, message: 'Take at least one photo of the order ' + (pub.type === 'Pick-up' ? 'staged' : 'as it came back') + '.' };
        set('Staged By', who); set('Staged At', stamp); set('Staged', true);
        set('Staged Photos', [String(o['Staged Photos'] || '')].concat(saved).filter(String).join('\n'));
        if (!pub.steps.load.done) set('Status', L.stage);
      } else if (step === 'load') {
        if (!pub.steps.stage.done) return { ok: false, message: 'Do “' + L.stage + '” first.' };
        const note = String(p.note || '').trim().slice(0, 1000);
        if (pub.type === 'Pick-up' && !saved.length) return { ok: false, message: 'Take at least one photo of the order in the customer’s vehicle.' };
        if (pub.type === 'Drop-off' && !note) return { ok: false, message: 'Write the count: all back, or what’s missing or damaged.' };
        set('Loaded By', who); set('Loaded At', stamp); set('Loaded', true);
        if (saved.length) set('Loaded Photos', [String(o['Loaded Photos'] || '')].concat(saved).filter(String).join('\n'));
        if (note) set('Count Note', note);
        if (!pub.steps.sign.done) set('Status', L.load);
      } else if (step === 'sign') {
        if (!pub.steps.stage.done) return { ok: false, message: 'Do “' + L.stage + '” first.' };
        const name = String(p.name || '').trim().slice(0, 80);
        if (name.length < 2) return { ok: false, message: 'Type the customer’s name.' };
        let sig = '', rec = '';
        if (p.sig) { if (!/^data:image\/png;base64,/.test(String(p.sig)) || String(p.sig).length > 600000) return { ok: false, message: 'Have the customer sign in the box.' }; sig = corSave_(folder, p.sig, label + 'signature - ' + cleanName_(name)); }
        else if (p.receipt) rec = corSave_(folder, p.receipt, label + 'signed receipt - ' + cleanName_(name));
        if (!sig && !rec) return { ok: false, message: 'Get a signature or a photo of the signed receipt.' };
        set('Customer Name', name); set('Signed Via', sig ? 'Signature in the app' : 'Signed paper receipt (photo)');
        set('Signature', sig); set('Receipt Photo', rec); set('Handed Off By', who); set('Handed Off At', stamp); set('Signed', true); set('Status', 'Done');
      } else return { ok: false, message: 'Unknown step.' };
    }
    o = corFind_(id);
  } finally { lock.releaseLock(); }
  wtBump_();
  try { mgrLog_('Customer order: ' + (p.undo ? 'undid ' : '') + COR_STEPS[corPublic_(o).type][step], o.dateKey, '', who, String(o['Customer'] || '') + ' #' + String(o['Contract #'] || '')); } catch (e) { /* fine */ }
  return { ok: true, order: corPublic_(o, true), message: p.undo ? 'Undone.' : COR_STEPS[corPublic_(o).type][step] + ' · saved ' + Utilities.formatDate(new Date(), tz_(), 'h:mm a') + '.' };
}
/** A photo, signature or receipt on an order, for anyone signed in (only files on that order). kind = stage | load | sig | receipt */
function getCustomerOrderPhoto(pin, id, kind, i) {
  checkPin_(pin);
  const o = corFind_(id);
  if (!o) return { ok: false, message: 'That order was removed.' };
  const list = kind === 'stage' ? corList_(o['Staged Photos']) : kind === 'load' ? corList_(o['Loaded Photos']) : kind === 'sig' ? corList_(o['Signature']) : corList_(o['Receipt Photo']);
  const url = list[Number(i) || 0];
  const fid = url ? driveId_(url) : '';
  if (!fid) return { ok: false, message: 'That photo isn’t on the order any more.' };
  const b = DriveApp.getFileById(fid).getBlob();
  if (b.getBytes().length > 9000000) return { ok: false, message: 'That photo is too big to show here.' };
  return { ok: true, data: photoData_(b), count: list.length };
}
/** Managers (warehouse task access): remove an order added by mistake. */
function removeCustomerOrder(pin, mpin, id) {
  checkPin_(pin);
  if (!can_(mpin, 'tasks')) throw new Error('MANAGER');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const o = corFind_(id); if (o) corSheet_().deleteRow(o.row); } finally { lock.releaseLock(); }
  wtBump_();
  return { ok: true, orders: corBoard_(), message: 'Removed.' };
}
