/* ============================== Site plans and floor plans ============================== */
/*
 * Dec 2026 rules: a contract needs a SITE PLAN when there's a tent on it, and a FLOOR PLAN (layout) when our crew
 * does labor on a setup (delivery) job. Anything else can still get "other info" uploads. The app reads the tent and
 * the labor from the schedule (crew items, notes, job text; labor words are in Settings > "Labor words"), and the
 * office can override either one per contract ("Not needed" / "Needed"). Each file has a Kind: Site plan, Floor plan
 * or Other.
 *
 * Sales or the office adds a job's site map (the PDF or picture attached to the order in Goodshuffle) to the
 * contract once, from Operations > Site maps. Every delivery and pickup for that contract then shows a "Site map"
 * button on the crew's job card, which opens it full screen on their phone (Drive's viewer, so PDFs and photos both
 * zoom). Files are saved in the contract's job folder next to its photos; the list lives in the "Site Maps" tab.
 * Removing a map hides it from the app and keeps the file.
 */
const SM_TAB = 'Site Maps';
const SM_HEADERS = ['Contract #', 'Job', 'Name', 'Type', 'File ID', 'Link', 'Added By', 'Added At', 'Status', 'Removed By', 'Removed At', 'Kind'];
const SM_KINDS = ['Site plan', 'Floor plan', 'Other'];
const SM_DOCS = { site: 'Site plan', floor: 'Floor plan' };
const SM_MAX_BYTES = 20 * 1024 * 1024;
const SM_TYPES = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', heic: 'image/heic', heif: 'image/heif', webp: 'image/webp', gif: 'image/gif' };

function smSheet_() {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SM_TAB, SM_HEADERS);
  ensureHeaders_(sh, SM_HEADERS);
  return sh;
}
/** Every map with its row: [{ row, contract, job, name, type, id, link, by, at, active }]. */
function smRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SM_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, SM_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, contract: mediaContract_(r[0]), job: String(r[1] || ''), name: String(r[2] || ''), type: String(r[3] || ''), id: String(r[4] || ''),
      link: String(r[5] || ''), by: String(r[6] || ''), at: r[7], active: /^(Active|)$/.test(String(r[8] || '')), none: String(r[8]) === 'Not needed',
      rule: String(r[8]) === 'Rule', kind: SM_KINDS.indexOf(String(r[11] || '')) !== -1 ? String(r[11]) : smKind_(String(r[2] || ''), true) };
  }).filter(function (m) { return m.contract && m.id; });
}
/** { contract: number of maps } for the job cards. */
function smCounts_() {
  const out = {};
  try { smRows_().forEach(function (m) { if (m.active) out[m.contract] = (out[m.contract] || 0) + 1; }); } catch (e) { /* no tab yet */ }
  return out;
}
function smPublic_(m) {
  return { id: m.id, name: m.name, kind: m.kind, type: /pdf/i.test(m.type) ? 'PDF' : 'Picture', by: m.by, at: fmtWhen_(m.at) };
}
/** Kind from a file name: "floor plan", "layout", "seating" -> Floor plan; "site", "tent", "map" -> Site plan; else Other. */
function smKind_(name, legacy) {
  const s = String(name || '').toLowerCase();
  if (/floor|layout|seating|table ?plan|room ?plan|diagram/.test(s)) return 'Floor plan';
  if (/site|tent|plot|map|survey|aerial|staking/.test(s)) return 'Site plan';
  return legacy ? 'Site plan' : 'Other';
}
const SM_KIND_ORDER = { 'Site plan': 0, 'Floor plan': 1, 'Other': 2 };
function smLaborRe_() {
  const w = (CONFIG.LABOR_WORDS && CONFIG.LABOR_WORDS.length ? CONFIG.LABOR_WORDS : ['labor', 'set up', 'setup', 'set-up', 'install', 'full service'])
    .map(function (x) { return String(x).trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s*'); }).filter(String);
  return new RegExp('\\b(' + w.join('|') + ')', 'i');
}
const SM_NO_LABOR = /\b(no|without)\s+(set\s*-?\s*up|labor)|drop\s*-?\s*off\s+only|client\s+(to\s+)?set|self\s*-?\s*set/i;
const SM_TENT = /\btents?\b|canopy|canopies|marquee|sailcloth|clear ?span|clear ?top|high peak|pole tent|frame tent/i;
/** Overrides set in the office: { contract: { site: 'need'|'skip', floor: 'need'|'skip' } } (latest wins). */
function smRules_(rows) {
  const out = {};
  (rows || smRows_()).forEach(function (m) {
    if (m.none) { const o = out[m.contract] = out[m.contract] || {}; o.site = o.site || 'skip'; o.floor = o.floor || 'skip'; return; }
    if (!m.rule) return;
    const p = m.name.split(':');
    if (!SM_DOCS[p[1]]) return;
    (out[m.contract] = out[m.contract] || {})[p[1]] = p[0] === 'auto' ? '' : p[0];
  });
  return out;
}
/**
 * What a contract needs, from its schedule lines: { site: { need, why, rule }, floor: { need, why, rule } }.
 * jobs = the contract's schedule jobs (any days in view).
 */
function smNeeds_(jobs, rule) {
  rule = rule || {};
  let tentWhy = '', laborWhy = '';
  const re = smLaborRe_();
  jobs.forEach(function (j) {
    const text = [j.jobName, j.items, j.notesFull || j.notes].join('\n');
    if (!tentWhy) {
      let tent = false;
      try { tent = hasTent_(j) || SM_TENT.test(text); } catch (e) { tent = SM_TENT.test(text); }
      if (tent) { const m = text.match(SM_TENT) || ['tent']; tentWhy = 'Tent on the order (“' + String(m[0]).trim() + '”)'; }
    }
    if (!laborWhy && eventKind_(j.delPu) !== 'PU' && !SM_NO_LABOR.test(text)) {
      const m = text.match(re);
      if (m) laborWhy = 'Labor on the setup (“' + String(m[0]).trim() + '”)';
    }
  });
  const one = function (doc, autoWhy, label) {
    const r = rule[doc] || '';
    if (r === 'need') return { need: true, why: 'Marked as needed by the office', rule: r };
    if (r === 'skip') return { need: false, why: 'Marked not needed by the office', rule: r };
    return { need: !!autoWhy, why: autoWhy || label, rule: '' };
  };
  return { site: one('site', tentWhy, 'No tent on the order'), floor: one('floor', laborWhy, 'No labor on the setup') };
}
/** Lets crew phones that aren't signed in to Google open the file in Drive's viewer. */
function smShare_(id) {
  const f = DriveApp.getFileById(id);
  try {
    if (f.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* the viewer asks them to sign in */ }
  }
  return f;
}

/** The maps for one contract, ready to show (anyone signed in to the app). */
function getSiteMaps(pin, contract) {
  checkPin_(pin);
  const c = mediaContract_(contract);
  const list = smRows_().filter(function (m) { return m.active && m.contract === c; });
  return {
    contract: c, job: list.length ? list[list.length - 1].job : '',
    maps: list.reverse().sort(function (a, b) { return SM_KIND_ORDER[a.kind] - SM_KIND_ORDER[b.kind]; }).map(function (m) {
      const o = smPublic_(m);
      try { const f = smShare_(m.id); o.open = f.getUrl(); } catch (e) { o.open = m.link; }
      o.src = 'https://drive.google.com/file/d/' + m.id + '/preview';
      return o;
    }),
  };
}

/** Sales and office: upcoming jobs (and the last few days) with how many maps each contract has. */
function getSiteMapJobs(tok, q, past) {
  requireCan_(tok, 'sitemaps');
  let sync = null;
  try { sync = smSyncInbox_(false); } catch (e) { console.error('Site map folder: ' + e); }
  const from = dateKey_(addDays_(new Date(), past ? -3 : 0));
  const soonTo = dateKey_(addDays_(new Date(), smRemindDays_()));
  const rows = smRows_();
  const rules = smRules_(rows);
  const to = dateKey_(addDays_(new Date(), 21));
  const counts = {};
  const byC = {};
  const has = {};
  rows.forEach(function (m) {
    if (!m.active) return;
    counts[m.contract] = (counts[m.contract] || 0) + 1;
    (byC[m.contract] = byC[m.contract] || []).push(smPublic_(m));
    (has[m.contract] = has[m.contract] || {})[m.kind] = true;
  });
  Object.keys(byC).forEach(function (c) { byC[c].sort(function (a, b) { return SM_KIND_ORDER[a.kind] - SM_KIND_ORDER[b.kind]; }); });
  const sched = readSchedule_(from, to);
  const jobsByC = {};
  Object.keys(sched).forEach(function (dk) { sched[dk].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { const c = mediaContract_(j.contract); if (c) (jobsByC[c] = jobsByC[c] || []).push(j); }); }); });
  const needsC = {};
  const needsOf = function (c) {
    if (needsC[c]) return needsC[c];
    const n = smNeeds_(jobsByC[c] || [], rules[c]);
    ['site', 'floor'].forEach(function (d) { n[d].have = !!(has[c] && has[c][SM_DOCS[d]]); });
    n.missing = ['site', 'floor'].filter(function (d) { return n[d].need && !n[d].have; }).map(function (d) { return SM_DOCS[d]; });
    n.ready = !n.missing.length;
    return (needsC[c] = n);
  };
  const words = String(q || '').toLowerCase().split(/\s+/).filter(String);
  const digits = mediaContract_(q);
  const days = [];
  Object.keys(sched).sort().forEach(function (dk) {
    if (dk < from || dk > to) return;
    const seen = {};
    const list = [];
    sched[dk].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        const c = mediaContract_(j.contract);
        if (!c || isExcluded_(j)) return;
        const k = c + '|' + eventKind_(j.delPu);
        if (seen[k]) { if (seen[k].vehicles.indexOf(v.vehicle) === -1) seen[k].vehicles.push(v.vehicle); return; }
        if (digits.length >= 4 && c.indexOf(digits) === -1) return;
        if (digits.length < 4 && words.length && !words.every(function (w) { return String(j.jobName || '').toLowerCase().indexOf(w) !== -1; })) return;
        const nd = needsOf(c);
        seen[k] = { contract: c, job: j.jobName || '', kind: eventKind_(j.delPu), vehicles: [v.vehicle], address: j.address || '', maps: counts[c] || 0, list: byC[c] || [],
          needs: { site: nd.site, floor: nd.floor }, missing: nd.missing, ready: nd.ready,
          soon: !nd.ready && eventKind_(j.delPu) !== 'PU' && dk <= soonTo, inSoon: dk <= soonTo };
        list.push(seen[k]);
      });
    });
    if (list.length) days.push({ dateKey: dk, label: niceDate_(dk), today: dk === dateKey_(new Date()), jobs: list });
  });
  const all = days.reduce(function (n, d) { return n + d.jobs.length; }, 0);
  const have = days.reduce(function (n, d) { return n + d.jobs.filter(function (j) { return j.ready; }).length; }, 0);
  const soon = days.reduce(function (n, d) { return n + d.jobs.filter(function (j) { return j.soon; }).length; }, 0);
  return { q: String(q || ''), past: !!past, days: days, total: all, withMaps: have, soon: soon, remindDays: smRemindDays_(),
    inbox: sync ? sync.url : '', unmatched: sync ? sync.unmatched : [], added: sync ? sync.added : 0 };
}

/** Adds a site map to a contract. p = { contract, job, name, mime, b64 }. */
function addSiteMap(tok, p) {
  requireCan_(tok, 'sitemaps');
  p = p || {};
  const c = mediaContract_(p.contract);
  if (!c) return { ok: false, message: 'Pick a job first.' };
  const ext = String(p.name || '').split('.').pop().toLowerCase();
  const type = SM_TYPES[ext] || (/^(application\/pdf|image\/(png|jpeg|heic|heif|webp|gif))$/.test(String(p.mime || '')) ? String(p.mime) : '');
  if (!type) return { ok: false, message: 'Site maps can be a PDF or a picture (JPG, PNG, HEIC).' };
  let bytes;
  try { bytes = Utilities.base64Decode(String(p.b64 || '')); } catch (e) { return { ok: false, message: 'That file didn’t come through. Try again.' }; }
  if (!bytes.length) return { ok: false, message: 'That file is empty.' };
  if (bytes.length > SM_MAX_BYTES) return { ok: false, message: 'That file is over 20 MB. Save a smaller PDF from Goodshuffle and try again.' };
  const who = CURRENT_USER_ || roleOfTok_(tok) || 'Office';
  const job = String(p.job || '').trim();
  const kind = SM_KINDS.indexOf(String(p.kind || '')) !== -1 ? String(p.kind) : smKind_(p.name);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let folder;
  try { folder = jobFolder_({ contract: c, jobName: job || 'Job' }); } finally { lock.releaseLock(); }
  const base = cleanName_(String(p.name || 'site map').replace(/\.[^.]+$/, '')) || 'site map';
  const file = folder.createFile(Utilities.newBlob(bytes, type, 'Site map - ' + base + '.' + (ext && SM_TYPES[ext] ? ext : (type === 'application/pdf' ? 'pdf' : 'jpg'))));
  smShare_(file.getId());
  lock.waitLock(20000);
  try {
    const sh = smSheet_();
    sh.appendRow(["'" + c, job, base, type, file.getId(), file.getUrl(), who, new Date(), 'Active', '', '', kind]);
  } finally { lock.releaseLock(); }
  try { bumpVersion_('schedule'); } catch (e) { /* phones pick it up on the next refresh */ }
  try { mgrLog_('Site map', '', c, who, 'Added ' + base + ' to #' + c + (job ? ' ' + job : '')); } catch (e) { /* fine */ }
  return { ok: true, message: kind + ' added. Crews on #' + c + ' can open it from their job card.', maps: smRows_().filter(function (m) { return m.active && m.contract === c; }).sort(function (a, b) { return SM_KIND_ORDER[a.kind] - SM_KIND_ORDER[b.kind]; }).map(smPublic_) };
}

/** Hides a map from the app (the file stays in Drive). */
function removeSiteMap(tok, id) {
  requireCan_(tok, 'sitemaps');
  const who = CURRENT_USER_ || roleOfTok_(tok) || 'Office';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let c = '';
  try {
    const m = smRows_().filter(function (x) { return x.id === String(id || '') && x.active; })[0];
    if (!m) return { ok: false, message: 'That map was already removed.' };
    c = m.contract;
    SpreadsheetApp.getActive().getSheetByName(SM_TAB).getRange(m.row, SM_HEADERS.indexOf('Status') + 1, 1, 3).setValues([['Removed', who, new Date()]]);
  } finally { lock.releaseLock(); }
  try { bumpVersion_('schedule'); } catch (e) { /* fine */ }
  return { ok: true, message: 'Removed from the app. The file is still in the job’s Drive folder.', maps: smRows_().filter(function (m) { return m.active && m.contract === c; }).map(smPublic_) };
}

/* ---------- Site maps folder: drop the Goodshuffle PDF in, the app attaches it ---------- */
/*
 * A Drive folder, "Tentwell Site Maps", shared with the sales leads. Anyone saves the site map from Goodshuffle into it
 * with the contract # in the file name ("100000090 site map.pdf"); every 15 minutes (and whenever Site maps is
 * opened) the app attaches each new file to that contract. Files with no contract # in the name are listed on the
 * Site maps screen so someone can rename them.
 */
const SM_INBOX_PROP = 'SM_INBOX_ID';
function smRemindDays_() { const n = Number(CONFIG.SITEMAP_REMIND_DAYS); return isNaN(n) || n < 1 ? 3 : Math.min(14, Math.round(n)); }
function smInbox_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(SM_INBOX_PROP);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { /* make a new one */ } }
  const f = DriveApp.createFolder('Tentwell Site Maps (drop Goodshuffle site maps here)');
  f.setDescription('Save each Goodshuffle site map here with the contract # in the file name, like "100000090 site map.pdf". The Tentwell Crew App attaches it to that job within 15 minutes.');
  p.setProperty(SM_INBOX_PROP, f.getId());
  smShareInbox_(f);
  try { ensureSmTrigger_(); } catch (e) { console.error('Site map trigger: ' + e); }
  return f;
}
/** Sales leads and everyone who can add site maps get edit access to the folder. */
function smShareInbox_(f) {
  const emails = {};
  try { Object.keys(nameEmailMap_(CONFIG.SALES_LEAD_EMAILS)).forEach(function (k) { emails[nameEmailMap_(CONFIG.SALES_LEAD_EMAILS)[k]] = true; }); } catch (e) { /* none */ }
  try { readAccounts_().forEach(function (a) { if (a.email && a.status !== 'Disabled' && rankOf_(a.role) >= 2.5) emails[a.email] = true; }); } catch (e) { /* none */ }
  Object.keys(emails).forEach(function (e) { try { f.addEditor(e); } catch (x) { console.error('Share ' + e + ': ' + x); } });
}
function ensureSmTrigger_() {
  if (ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'siteMapSync'; })) return;
  ScriptApp.newTrigger('siteMapSync').timeBased().everyMinutes(15).create();
}
function siteMapSync() { try { smSyncInbox_(true); } catch (e) { console.error('Site map folder: ' + e); } }
/** Attaches new files in the folder. Returns { url, added, unmatched: [{ name, url }] }. */
function smSyncInbox_(force) {
  const cache = CacheService.getScriptCache();
  const f = smInbox_();
  if (!force && cache.get('smsync')) return JSON.parse(cache.get('smsync'));
  const known = {};
  smRows_().forEach(function (m) { known[m.id] = true; });
  // Contracts on the schedule (last week to two months out) win when a name has more than one number.
  const sched = {};
  try {
    const s = readSchedule_(dateKey_(addDays_(new Date(), -7)), dateKey_(addDays_(new Date(), 60)));
    Object.keys(s).forEach(function (dk) { s[dk].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { const c = mediaContract_(j.contract); if (c && !sched[c]) sched[c] = j.jobName || ''; }); }); });
  } catch (e) { /* no schedule */ }
  let added = 0;
  const unmatched = [];
  const it = f.getFiles();
  let n = 0;
  while (it.hasNext() && n < 200) {
    const file = it.next(); n++;
    if (known[file.getId()] || file.isTrashed()) continue;
    const mime = file.getMimeType();
    if (!/^(application\/pdf|image\/)/.test(mime)) continue;
    const nums = (file.getName().match(/\d{6,12}/g) || []).map(mediaContract_);
    const c = nums.filter(function (x) { return sched[x] != null; })[0] || (nums.length === 1 ? nums[0] : '');
    if (!c) { unmatched.push({ name: file.getName(), url: file.getUrl() }); continue; }
    smShare_(file.getId());
    const base = cleanName_(file.getName().replace(/\.[^.]+$/, '')) || 'site map';
    smSheet_().appendRow(["'" + c, sched[c] || '', base, mime, file.getId(), file.getUrl(), 'Site maps folder', new Date(), 'Active', '', '', smKind_(file.getName())]);
    added++;
  }
  if (added) { try { bumpVersion_('schedule'); } catch (e) { /* fine */ } }
  const out = { url: f.getUrl(), added: added, unmatched: unmatched.slice(0, 20) };
  try { cache.put('smsync', JSON.stringify(out), 60); } catch (e) { /* fine */ }
  return out;
}

/** Office override for one contract: doc = 'site' | 'floor', rule = 'need' | 'skip' | 'auto' (back to what the schedule says). */
function setPlanRule(tok, contract, job, doc, rule) {
  requireCan_(tok, 'sitemaps');
  const c = mediaContract_(contract);
  if (!c || !SM_DOCS[doc] || ['need', 'skip', 'auto'].indexOf(rule) === -1) return { ok: false, message: 'Pick a job first.' };
  const who = CURRENT_USER_ || roleOfTok_(tok) || 'Office';
  smSheet_().appendRow(["'" + c, String(job || ''), rule + ':' + doc, '', 'rule-' + doc + '-' + Date.now(), '', who, new Date(), 'Rule', '', '', '']);
  return { ok: true, message: rule === 'skip' ? 'No ' + SM_DOCS[doc].toLowerCase() + ' needed for #' + c + '.' : rule === 'need' ? SM_DOCS[doc] + ' needed for #' + c + '.' : 'Back to what the schedule says for #' + c + '.' };
}
/** Morning: each sales lead gets one email (and a push) for their deliveries in the next few days with no site map. */
function siteMapReminders_() {
  const today = dateKey_(new Date());
  const to = dateKey_(addDays_(new Date(), smRemindDays_()));
  const rows = smRows_();
  const rules = smRules_(rows);
  const have = {};
  rows.forEach(function (m) { if (m.active) (have[m.contract] = have[m.contract] || {})[m.kind] = true; });
  const sched = readSchedule_(today, to);
  const jobsByC = {};
  Object.keys(sched).forEach(function (dk) { sched[dk].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { const c = mediaContract_(j.contract); if (c) (jobsByC[c] = jobsByC[c] || []).push(j); }); }); });
  const byLead = {};
  const seen = {};
  Object.keys(sched).sort().forEach(function (dk) {
    if (dk < today || dk > to) return;
    sched[dk].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        const c = mediaContract_(j.contract);
        if (!c || seen[c] || isExcluded_(j) || eventKind_(j.delPu) === 'PU') return;
        seen[c] = true;
        const nd = smNeeds_(jobsByC[c] || [j], rules[c]);
        const miss = ['site', 'floor'].filter(function (d) { return nd[d].need && !(have[c] && have[c][SM_DOCS[d]]); }).map(function (d) { return SM_DOCS[d] + ' (' + (d === 'site' ? 'tent' : 'labor') + ')'; });
        if (!miss.length) return;
        let lead = '';
        try { lead = salesLeadFor_(c) || ''; } catch (e) { lead = ''; }
        (byLead[lead] = byLead[lead] || []).push({ c: c, job: j.jobName || 'Job', day: niceDate_(dk), miss: miss.join(', ') });
      });
    });
  });
  let inbox = '';
  try { inbox = smInbox_().getUrl(); } catch (e) { inbox = ''; }
  Object.keys(byLead).forEach(function (lead) {
    const jobs = byLead[lead];
    const to = (lead ? emailForName_(lead) : '') || (CONFIG.ALERT_EMAILS || []).join(',');
    if (!to) return;
    const rows = jobs.map(function (x) { return '<tr><td style="padding:4px 10px 4px 0">' + esc_(x.day) + '</td><td style="padding:4px 10px 4px 0">#' + esc_(x.c) + '</td><td style="padding:4px 10px 4px 0">' + esc_(x.job) + '</td><td style="padding:4px 0;color:#b42318">Needs ' + esc_(x.miss) + '</td></tr>'; }).join('');
    try {
      MailApp.sendEmail({ to: to, name: 'Tentwell Crew App', subject: 'Site or floor plans needed: ' + jobs.length + ' job' + (jobs.length === 1 ? '' : 's') + ' in the next ' + smRemindDays_() + ' days',
        htmlBody: '<p>' + (lead ? 'Hi ' + esc_(lead.split(' ')[0]) + ', these' : 'These') + ' deliveries are missing a plan in the Tentwell Crew App, so the crew can’t pull it up on site. A tent needs a site plan; labor on a setup needs a floor plan:</p>' +
          '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' +
          '<p>Save the plan from Goodshuffle into the <a href="' + inbox + '">Tentwell Site Maps folder</a> with the contract # and the kind in the file name (like “' + jobs[0].c + ' site plan.pdf” or “' + jobs[0].c + ' floor plan.pdf”). It attaches within 15 minutes. Or add it in the app: Operations › Site maps. If a job doesn’t need one, tap “Not needed” there.</p>' });
    } catch (e) { console.error('Site map reminder: ' + e); }
    try { const a = lead ? acctForName_(lead) : null; if (a) push_([a], 'steps', 'Plans needed', jobs.length + ' delivery' + (jobs.length === 1 ? '' : 's') + ' in the next ' + smRemindDays_() + ' days missing a site or floor plan: ' + jobs.slice(0, 3).map(function (x) { return x.job; }).join(', ') + (jobs.length > 3 ? '…' : ''), 'sitemaps'); } catch (e) { /* fine */ }
  });
}
