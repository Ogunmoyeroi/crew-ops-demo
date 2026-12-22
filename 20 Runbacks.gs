/* ============================== Runbacks (Report a runback) ============================== */
/*
 * Anyone can report a runback from the home screen: pick the job from a list of recent jobs or type the
 * contract #, tap Now at each step (problem found, left the warehouse, arrived on site), and say what happened.
 * A runback can be saved after any step and finished later; open runbacks show on the home screen.
 * Saved in the "Runback Reports" tab. The dashboard counts each runback once (same day + contract as a job
 * report's Runback or a row of the uploaded runback log counts once).
 */
const RB_TAB = 'Runback Reports';
const RB_HEADERS = ['ID', 'Date', 'Job Key', 'Contract #', 'Job', 'Truck', 'Problem Found', 'Left Warehouse', 'Arrived On Site',
  'Trip (min)', 'Crew Wait (min)', 'Reason', 'Department', 'Items', 'Run By', 'Reported By', 'Notes', 'Status', 'Started At', 'Updated At', 'Del/PU',
  'Caused By', 'Client Note', 'Billable', 'Item Type', 'Source', 'Locations', 'Photos'];
/** Tentwell (one of our departments) or Client. A runback counted against the Client department is the client's. */
function rbCauseOf_(cause, dept) {
  if (cause === 'Client' || cause === 'Tentwell') return cause;
  return deptNames_(dept).indexOf('Client') !== -1 ? 'Client' : 'Tentwell';
}
const RB_BACK_DAYS = 14;
const RB_TYPES_TW = ['Missing item', 'Wrong item / quantity', 'Broken or not ready', 'Loading error', 'Other'];
const RB_ITEM_TYPES = ['Tent & poles', 'Tables', 'Chairs', 'Linens', 'Lighting & power', 'Decor', 'Dance floor & staging', 'Heating & cooling', 'Bar & catering', 'Other'];
/** One name per kind of runback, so older reports (Item forgotten, Loaded on the wrong truck) count with the new ones. */
function rbType_(reason) {
  const s = String(reason || '').trim();
  const old = { 'Item forgotten': 'Missing item', 'Item broken or not ready': 'Broken or not ready', 'Loaded on the wrong truck': 'Loading error' };
  return old[s] || s;
}
/** What kind of item it was: the crew's pick, or a guess from what they typed (for older runbacks and the uploaded log). */
function rbItemTypes_(picked, text) {
  const p = String(picked || '').split(/\s*,\s*/).filter(function (x) { return RB_ITEM_TYPES.indexOf(x) !== -1; });
  if (p.length) return p;
  const s = String(text || '').toLowerCase();
  if (!s) return [];
  const out = [];
  const t = function (re, k) { if (re.test(s) && out.indexOf(k) === -1) out.push(k); };
  t(/tent|pole|stake|sidewall|side wall|canopy|frame|pipe|weight|ballast|tarp|strap|\btops?\b/, 'Tent & poles');
  t(/table|highboy|cocktail rd|banquet/, 'Tables');
  t(/chair|chiavari|bench|stool/, 'Chairs');
  t(/linen|napkin|cloth|runner|skirt|overlay|spandex/, 'Linens');
  t(/light|bulb|string|cord|extension|generator|power|cable|uplight/, 'Lighting & power');
  t(/drape|draping|centerpiece|backdrop|arch|decor|flower|candle|lounge|sofa|rug/, 'Decor');
  t(/dance ?floor|stage|staging|deck|subfloor/, 'Dance floor & staging');
  t(/heater|propane|fan|\bac\b|air condition|cooler/, 'Heating & cooling');
  t(/bar\b|china|glass|plate|flatware|chafer|catering|cup|beverage/, 'Bar & catering');
  return out;
}

function rbSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), RB_TAB, RB_HEADERS);
  ensureHeaders_(sh, RB_HEADERS);
  return sh;
}

/** Jobs from today back RB_BACK_DAYS days, newest first, for the "Which job?" list. */
function getRunbackJobs(pin) {
  checkPin_(pin);
  const version = currentVersion_();
  const today = new Date(), tk = dateKey_(today);
  const ck = 'rbjobs:' + tk + ':' + version;
  const cache = CacheService.getScriptCache();
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const from = dateKey_(addDays_(today, -RB_BACK_DAYS));
  const sched = readSchedule_(from, tk);
  const days = Object.keys(sched).filter(function (k) { return k >= from && k <= tk; }).sort().reverse().map(function (k) {
    const jobs = [];
    sched[k].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) { jobs.push({ key: j.key, jobName: j.jobName, contract: String(j.contract || ''), vehicle: v.vehicle, delPu: j.delPu || '' }); });
    });
    return { dateKey: k, label: niceDate_(k), jobs: jobs };
  }).filter(function (d) { return d.jobs.length; });
  const out = { todayKey: tk, days: days, open: openRunbacks_(), recent: recentRunbacks_() };
  try { cache.put(ck, JSON.stringify(out), 300); } catch (e) { /* too big: fine */ }
  return out;
}

/** Jobs on the schedule with this contract #, from about 4 months back to a month ahead. */
function findRunbackContract(pin, contract) {
  checkPin_(pin);
  const c = String(contract || '').replace(/[^\d]/g, '');
  if (c.length < 4) return { ok: false, message: 'Type at least 4 digits of the contract #.' };
  const today = new Date();
  const sched = readSchedule_(dateKey_(addDays_(today, -120)), dateKey_(addDays_(today, 30)));
  const hits = [];
  Object.keys(sched).sort().reverse().forEach(function (k) {
    sched[k].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        const jc = String(j.contract || '').replace(/[^\d]/g, '');
        if (jc && (jc === c || (c.length >= 5 && jc.indexOf(c) !== -1))) hits.push({ key: j.key, dateKey: k, label: niceDate_(k), jobName: j.jobName, contract: String(j.contract), vehicle: v.vehicle, delPu: j.delPu || '' });
      });
    });
  });
  return { ok: true, contract: c, hits: hits.slice(0, 12) };
}

function rbRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RB_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const w = Math.min(RB_HEADERS.length, sh.getMaxColumns()); // a column added later (Photos) may not exist yet
  return sh.getRange(2, 1, sh.getLastRow() - 1, w).getDisplayValues().map(function (r, i) {
    const o = { row: i + 2 };
    RB_HEADERS.forEach(function (h, c) { o[h] = c < w ? r[c] : ''; });
    o.dateKey = parseDateKey_(o['Date']) || o['Date'];
    return o;
  }).filter(function (o) { return o['ID']; });
}
function rbPublic_(o) {
  return { id: o['ID'], dateKey: o.dateKey, jobKey: o['Job Key'], contract: String(o['Contract #']).replace(/^'/, ''), jobName: o['Job'], vehicle: o['Truck'],
    found: parse24_(o['Problem Found']), left: parse24_(o['Left Warehouse']), arrived: parse24_(o['Arrived On Site']),
    reason: o['Reason'], dept: o['Department'], items: o['Items'], runBy: o['Run By'], by: o['Reported By'], notes: o['Notes'], status: o['Status'],
    cause: o['Caused By'] || (o['Reason'] || o['Department'] ? rbCauseOf_('', o['Department']) : ''), clientNote: o['Client Note'], bill: o['Billable'], itemType: o['Item Type'] || '', source: o['Source'] || 'Field' };
}
/** Runbacks sent in the last 3 days, for "Add photos" on the Report a runback screen. */
function recentRunbacks_() {
  const from = dateKey_(addDays_(new Date(), -2));
  return rbRows_().filter(function (o) { return o['Status'] !== 'Open' && o['Reason'] && o.dateKey >= from; })
    .map(function (o) { return { id: String(o['ID']), dateKey: o.dateKey, contract: String(o['Contract #']).replace(/^'/, ''), jobName: String(o['Job'] || ''), vehicle: String(o['Truck'] || ''), photos: rbPhotoCount_(o) }; })
    .sort(function (a, b) { return a.dateKey < b.dateKey ? 1 : a.dateKey > b.dateKey ? -1 : 0; }).slice(0, 12);
}
function rbPhotoCount_(o) { return String(o['Photos'] || '').split(/\s+/).filter(function (u) { return /^https:\/\//.test(u); }).length; }
const RB_PHOTO_LIMIT = 12; // photos on one runback, counting ones added later
/** Runbacks started today or yesterday that don't have an arrival time yet. */
function openRunbacks_() {
  const y = dateKey_(addDays_(new Date(), -1));
  return rbRows_().filter(function (o) { return o['Status'] === 'Open' && o.dateKey >= y; }).map(rbPublic_);
}

/**
 * Saves a runback (new, or an update to one started earlier: same id). Blank times stay blank.
 * Status is Done once it has an arrival time, otherwise Open.
 */
function saveRunback(pin, p) {
  checkPin_(pin);
  if (p && p.lang === 'es') esToEnFields_(p, ['items', 'notes', 'clientNote']);
  p = p || {};
  const id = String(p.id || '').replace(/[^\w-]/g, '').slice(0, 40);
  if (!id) throw new Error('Missing runback id.');
  const contract = String(p.contract || '').replace(/[^\d]/g, '');
  const jobName = String(p.jobName || '').trim().slice(0, 200);
  if (!contract && !jobName) return { ok: false, message: 'Pick the job, or type its contract #.' };
  if (!p.reason) return { ok: false, message: 'Pick what happened.' };
  const cause = rbCauseOf_(p.cause, p.dept);
  if (cause === 'Client') p.dept = 'Client';
  const t = function (v) { v = String(v || '').trim(); return v ? (parse24_(v) ? clock12_(parse24_(v)) : '') : ''; };
  const found = t(p.found), left = t(p.left), arrived = t(p.arrived);
  if (arrived && !left && p.source !== 'Office') return { ok: false, message: 'Add the time the runback left the warehouse.' };
  const mins = function (a, b) { const x = parse24_(a), y = parse24_(b); return x && y ? minutesBetween_(x, y) : ''; };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true, id: id };
    const office = p.source === 'Office';
    if (office && !can_(p.mtok, 'rblog')) return { ok: false, message: 'Only the office can log a runback here. Ask a manager to turn on Log a runback for you.' };
    const sh = rbSheet_();
    const cur = rbRows_().find(function (o) { return o['ID'] === id; }) || null;
    const dk = parseDateKey_(p.dateKey) || (cur && cur.dateKey) || dateKey_(new Date());
    const now = new Date();
    const rec = {
      'ID': id, 'Date': keyToDate_(dk), 'Job Key': String(p.jobKey || ''), 'Contract #': contract ? "'" + contract : '', 'Job': jobName,
      'Truck': String(p.vehicle || '').slice(0, 60), 'Problem Found': found, 'Left Warehouse': left, 'Arrived On Site': arrived,
      'Trip (min)': mins(left, arrived), 'Crew Wait (min)': mins(found, arrived),
      'Reason': String(p.reason || '').slice(0, 80), 'Department': deptNames_(p.dept).join(', ').slice(0, 120), 'Items': String(p.items || '').trim().slice(0, 500),
      'Run By': String(p.runBy || '').slice(0, 60), 'Reported By': (cur && cur['Reported By']) || CURRENT_USER_ || String(p.by || '').slice(0, 60),
      'Notes': String(p.notes || '').trim().slice(0, 1000), 'Status': arrived ? 'Done' : 'Open',
      'Started At': cur ? cur['Started At'] : now, 'Updated At': now,
      'Del/PU': (function () { try { const j = p.jobKey ? findJob_(String(p.jobKey)) : null; return j ? eventKind_(j.delPu) : (cur ? cur['Del/PU'] : ''); } catch (e) { return ''; } })(),
      'Caused By': cause, 'Client Note': cause === 'Client' ? String(p.clientNote || '').trim().slice(0, 1000) : '', 'Billable': cause === 'Client' ? String(p.bill || 'Sales lead decides').slice(0, 40) : '',
      'Item Type': (Array.isArray(p.itemType) ? p.itemType : String(p.itemType || '').split(/\s*,\s*/)).filter(function (x) { return RB_ITEM_TYPES.indexOf(x) !== -1; }).join(', '),
      'Source': office ? 'Office' : (cur && cur['Source']) || 'Field',
      'Locations': cur && cur['Locations'] ? cur['Locations'] : '',
      'Photos': cur && cur['Photos'] ? cur['Photos'] : '', // delivery photos upload after the runback is sent
    };
    if (office) rec['Status'] = 'Done'; // the office logs it after the fact; nothing for the crew to finish
    const locs = rbLocSave_(id, p.locs, p.jobKey, rec['Reported By']);
    if (locs) rec['Locations'] = [rec['Locations'], locs].filter(String).join(' · ');
    const values = RB_HEADERS.map(function (h) { return rec[h] == null ? '' : rec[h]; });
    if (cur) sh.getRange(cur.row, 1, 1, values.length).setValues([values]);
    else sh.appendRow(values);
    markDone_(p.clientId);
    bumpVersion_('activity');
    try { clearMgrCache_(); } catch (e) { /* dashboard refreshes on its own */ }
    if (!cur) runbackAlert_({ source: office ? 'the office (Log a runback)' : 'the Report a runback button', office: office, fieldReported: office ? rbFieldReported_(dk, contract, id) : true,
      itemType: rec['Item Type'], locations: rec['Locations'], jobName: jobName, contract: contract, vehicle: rec['Truck'], dept: rec['Department'], reason: rec['Reason'],
      items: rec['Items'], found: found, left: left, arrived: arrived, wait: rec['Crew Wait (min)'], runBy: rec['Run By'], by: rec['Reported By'], notes: rec['Notes'],
      cause: cause, clientNote: rec['Client Note'], bill: rec['Billable'], date: dk, photos: Math.max(0, Math.min(6, Number(p.photoCount) || 0)) });
    return { ok: true, id: id, status: rec['Status'],
      message: arrived ? 'Runback sent. Thanks for logging it.' : 'Runback saved. Finish it from the home screen when the runback gets there.' };
  } finally { lock.releaseLock(); }
}

/** Runbacks reported with the Report a runback button, for the dashboard (only finished or started ones with a reason). */
function readRunbackReports_() {
  try {
    return rbRows_().map(function (o) {
      const jk = String(o['Job Key'] || '');
      return { dateKey: o.dateKey, contract: String(o['Contract #']).replace(/^'/, '').trim(), job: o['Job'], reason: o['Reason'], dept: o['Department'],
        kind: o['Del/PU'] ? eventKind_(o['Del/PU']) : (/\.PU\|/.test(jk) ? 'PU' : 'DEL'),
        items: o['Items'], trip: o['Trip (min)'] === '' ? null : Number(o['Trip (min)']), wait: o['Crew Wait (min)'] === '' ? null : Number(o['Crew Wait (min)']),
        by: o['Reported By'], runBy: o['Run By'], vehicle: o['Truck'], status: o['Status'], cause: o['Caused By'] || rbCauseOf_('', o['Department']), source: o['Source'] || 'Field', itemType: o['Item Type'] || '' };
    }).filter(function (o) { return o.dateKey && o.reason; });
  } catch (e) { return []; }
}

/** True when the crew reported a runback for this day + contract (a job report's Runback, or the button from the field). */
function rbFieldReported_(dk, contract, exceptId) {
  const c = String(contract || '').replace(/\D/g, '');
  if (!c) return false;
  try {
    if (readReportsFull_(dk).some(function (o) {
      if (o.dateKey !== dk || String(o['Outcome']).indexOf('Runback') === -1) return false;
      return String(String(o['Visit Key']).split('|')[1] || '').replace(/\D/g, '') === c;
    })) return true;
  } catch (e) { /* no reports */ }
  return rbRows_().some(function (o) {
    return o['ID'] !== exceptId && o.dateKey === dk && (o['Source'] || 'Field') !== 'Office' && String(o['Contract #']).replace(/\D/g, '') === c;
  });
}

/* ---------- Spanish free text ---------- */
/** "Faltaban 4 postes" -> "Faltaban 4 postes (EN: 4 poles were missing)", for text typed on a phone set to Spanish. */
function esToEn_(text) {
  const s = String(text || '').trim();
  if (!s || /\(EN: /.test(s)) return text;
  try {
    const en = LanguageApp.translate(s, 'es', 'en');
    if (en && en.trim().toLowerCase() !== s.toLowerCase()) return s + ' (EN: ' + en.trim() + ')';
  } catch (e) { console.error('Translate: ' + e); }
  return text;
}
/** Adds the English to each free-text field (paths like 'runback.notes'), so emails and the sheet read in English too. */
function esToEnFields_(p, paths) {
  paths.forEach(function (path) {
    const parts = path.split('.');
    let o = p;
    for (let i = 0; i < parts.length - 1; i++) { o = o && o[parts[i]]; }
    const k = parts[parts.length - 1];
    if (o && typeof o[k] === 'string' && o[k].trim()) o[k] = esToEn_(o[k]);
  });
}
/** Phone set to Spanish: a message from the app that isn't in the phone's word list (cached a week). */
function translateUi(pin, list) {
  checkPin_(pin);
  const cache = CacheService.getScriptCache();
  const out = {};
  [].concat(list || []).slice(0, 20).forEach(function (s) {
    s = String(s || '').slice(0, 400);
    if (!s) return;
    const k = 'es:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s)).slice(0, 22);
    let t = cache.get(k);
    if (t == null) {
      try { t = LanguageApp.translate(s, 'en', 'es'); } catch (e) { t = ''; }
      try { cache.put(k, t || '', 21600); } catch (e) { /* fine */ }
    }
    if (t) out[s] = t;
  });
  return out;
}

/* ---------- Delivery photos (uploaded one at a time after the runback is sent, like job report photos) ---------- */
/** Saves one runback delivery photo in the job's photo folder and links it on the runback's row (Photos). */
function rbPhotoUpload_(p) {
  const id = String(p.runbackId || '').replace(/[^\w-]/g, '').slice(0, 40);
  if (!id) throw new Error('Missing runback id.');
  const cur = rbRows_().find(function (o) { return o['ID'] === id; });
  if (!cur) throw new Error('The runback for this photo was not found.');
  if (rbPhotoCount_(cur) >= RB_PHOTO_LIMIT) { markDone_(p.clientId); return { ok: true, skipped: 'This runback already has ' + RB_PHOTO_LIMIT + ' photos.' }; }
  const contract = String(cur['Contract #']).replace(/^'/, '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let folder;
  try { folder = contract ? jobFolder_({ contract: contract, jobName: cur['Job'] }) : subFolder_(getPhotoFolder_(), 'Runbacks'); } finally { lock.releaseLock(); }
  const saved = savePhotos_([Object.assign({}, p.photo, { tag: 'runback' })], folder, (cur.dateKey || dateKey_(new Date())) + ' ' + (cur['Truck'] || 'runback'), p.photoNumber);
  if (!saved.length) throw new Error('Photo could not be read.');
  lock.waitLock(20000);
  try {
    const sh = rbSheet_();
    const row = rbRows_().find(function (o) { return o['ID'] === id; });
    if (!row) throw new Error('The runback for this photo was not found.');
    appendCell_(sh, row.row, RB_HEADERS.indexOf('Photos') + 1, saved[0].url);
    markDone_(p.clientId);
  } finally { lock.releaseLock(); }
  try { bumpVersion_('activity'); clearMgrCache_(); } catch (e) { /* refreshes on its own */ }
  return { ok: true };
}
