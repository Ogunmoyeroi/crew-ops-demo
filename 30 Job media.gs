/* ============================== Job photos and videos, by contract ============================== */
/*
 * One place per contract for the sales lead and managers: every delivery and pickup visit with its photos (setup,
 * pickup, damage close-ups) and walkthrough videos, damage reports, and the contract's Drive folder (photos and
 * videos are saved there together, ready to attach in Goodshuffle).
 */
const MEDIA_DAYS = 400;

function mediaContract_(v) { return String(v || '').replace(/^'/, '').replace(/\D/g, ''); }

/** Search by contract # or by job / client name. A contract # (6+ digits) opens that contract. */
function getContractMedia(mpin, q) {
  requireCan_(mpin, 'media');
  q = String(q || '').trim();
  const since = dateKey_(addDays_(new Date(), -MEDIA_DAYS));
  const reports = readReportsFull_(since);
  const digits = mediaContract_(q);
  if (digits.length >= 6) return mediaFor_(digits, reports);
  // Name search: the contracts whose job name matches, newest first.
  const words = q.toLowerCase().split(/\s+/).filter(String);
  const hits = {};
  reports.forEach(function (o) {
    const c = mediaContract_(o['Contract #']), name = String(o['Job Name'] || '');
    if (!c) return;
    const n = name.toLowerCase();
    if (words.length && !words.every(function (w) { return n.indexOf(w) !== -1; })) return;
    const h = hits[c] || (hits[c] = { contract: c, job: name, last: '', visits: 0 });
    h.visits++;
    if (o.dateKey > h.last) { h.last = o.dateKey; h.job = name; }
  });
  const list = Object.keys(hits).map(function (k) { return hits[k]; }).sort(function (a, b) { return a.last < b.last ? 1 : -1; }).slice(0, 30)
    .map(function (h) { return { contract: h.contract, job: h.job, last: niceDate_(h.last), visits: h.visits }; });
  return { search: true, q: q, list: list };
}

function mediaFor_(contract, reports) {
  const visits = {};
  let folder = '', job = '';
  reports.forEach(function (o) {
    if (mediaContract_(o['Contract #']) !== contract) return;
    const k = String(o['Visit Key']);
    const lines = function (v) { return String(v || '').split('\n').filter(String).length; };
    visits[k] = Object.assign(reviewItem_(o), { key: k, dateKey: o.dateKey, date: niceDate_(o.dateKey), delPu: String(o['Del/PU'] || ''), vehicle: String(o['Vehicle'] || ''),
      by: String(o['Submitted By'] || ''), status: String(o['Status'] || ''), outcome: String(o['Outcome'] || ''),
      photos: lines(o['Delivery Photos']) + lines(o['Pickup Photos']) + lines(o['Photos']), skipped: String(o['Photo Skipped Reason'] || ''), videos: [], report: true });
    folder = String(o['Job Photo Folder'] || '') || folder;
    job = String(o['Job Name'] || '') || job;
  });
  sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) {
    if (mediaContract_(o['Contract #']) !== contract || !o['Link']) return;
    const k = String(o['Visit Key']);
    const dk = vidKeyDate_(o['Job Date']);
    const v = visits[k] || (visits[k] = { key: k, dateKey: dk, date: dk ? niceDate_(dk) : '', delPu: '', vehicle: String(o['Vehicle'] || ''), by: '', status: '', outcome: '', photos: 0, skipped: '', videos: [] });
    v.videos.push({ url: String(o['Link']), kind: String(o['Kind'] || '') || (/PU/.test(v.delPu) ? 'Pickup' : 'Setup'), by: String(o['Recorded By'] || ''), secs: Number(o['Seconds']) || null, at: fmtWhen_(o['Uploaded At']) });
    job = job || String(o['Job Name'] || '');
  });
  let damage = [];
  try {
    damage = dmgRows_().filter(function (o) { return mediaContract_(o['Contract #']) === contract; }).map(dmgPublic_)
      .map(function (d) { return { date: niceDate_(d.dateKey), type: d.type, items: d.items, qty: d.qty, cause: d.cause, status: d.status, lead: d.lead, photos: d.photos, by: d.by }; });
  } catch (e) { damage = []; }
  const list = Object.keys(visits).map(function (k) { return visits[k]; })
    .sort(function (a, b) { return a.dateKey === b.dateKey ? (/PU/.test(a.delPu) ? 1 : 0) - (/PU/.test(b.delPu) ? 1 : 0) : (a.dateKey < b.dateKey ? -1 : 1); });
  return { contract: contract, job: job, folder: folder, visits: list, damage: damage,
    lead: (function () { try { return salesLeadFor_(contract) || ''; } catch (e) { return ''; } })() };
}

/** For emails: the contract's Drive folder and its walkthrough videos. */
function contractLinks_(contract) {
  contract = mediaContract_(contract);
  const out = { folder: '', videos: [] };
  try {
    sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) { if (mediaContract_(o['Contract #']) === contract && o['Link']) out.videos.push({ url: String(o['Link']), kind: String(o['Kind'] || 'Setup') }); });
  } catch (e) { /* no videos tab */ }
  try {
    const r = readReportsFull_(dateKey_(addDays_(new Date(), -120))).filter(function (o) { return mediaContract_(o['Contract #']) === contract && o['Job Photo Folder']; }).pop();
    if (r) out.folder = String(r['Job Photo Folder']);
  } catch (e) { /* none */ }
  return out;
}

/* ---------- Preview inside the app ---------- */
function driveId_(url) {
  const s = String(url || '');
  const m = s.match(/\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/) || s.match(/^([\w-]{25,})$/);
  return m ? m[1] : '';
}
/**
 * A walkthrough video to play in the app: Drive's player, embedded. Only videos listed in the Walkthrough Videos tab.
 * The file is set to "anyone with the link can view" (or anyone at Tentwell, if your Google Workspace doesn't allow that)
 * so the player works on crew phones that aren't signed in to Google.
 */
function getVideoPreview(pin, url) {
  checkPin_(pin);
  const id = driveId_(url);
  if (!id) return { ok: false, message: 'That video link isn’t a Drive file.' };
  const known = sheetRows_(VID_TAB, VID_HEADERS).some(function (o) { return String(o['File ID']) === id || driveId_(o['Link']) === id; });
  if (!known) return { ok: false, message: 'That video isn’t one of the job walkthroughs.' };
  const f = DriveApp.getFileById(id);
  try {
    if (f.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) { /* the player asks them to sign in */ }
  }
  return { ok: true, src: 'https://drive.google.com/file/d/' + id + '/preview', open: f.getUrl(), name: f.getName() };
}
/** A damage photo (or any job photo) as an image the app can show. Managers only; only files saved by the app. */
function getJobPhoto(mpin, url) {
  if (!can_(mpin, 'media') && !can_(mpin, 'damage') && !can_(mpin, 'review')) throw new Error('MANAGER');
  const id = driveId_(url);
  if (!id) return { ok: false, message: 'That photo link isn’t a Drive file.' };
  const f = DriveApp.getFileById(id);
  const type = String(f.getMimeType() || '');
  if (!/^image\//.test(type)) return { ok: false, message: 'That file isn’t a photo.' };
  let ok = false;
  try { const root = getPhotoFolder_().getId(); const ps = f.getParents(); while (ps.hasNext() && !ok) { const p = ps.next(); const pp = p.getParents(); ok = p.getId() === root || (pp.hasNext() && pp.next().getId() === root); } } catch (e) { ok = false; }
  if (!ok) return { ok: false, message: 'That photo isn’t in the Tentwell job photo folders.' };
  const b = f.getBlob();
  if (b.getBytes().length > 9000000) return { ok: false, message: 'That photo is too big to show here. Open it in Drive.', open: f.getUrl() };
  return { ok: true, data: photoData_(b), open: f.getUrl(), name: f.getName() };
}

/**
 * Operations search box, before anything is typed: the jobs from the last week through tomorrow, newest first, one per
 * contract (today's and tomorrow's first), with whether each has its report. The phone filters this list as they type.
 */
function getRecentJobs(mpin) {
  requireCan_(mpin, 'media');
  const today = dateKey_(new Date());
  const from = dateKey_(addDays_(new Date(), -7));
  const to = dateKey_(addDays_(new Date(), 1));
  const reported = {};
  try { readReports_(from).forEach(function (r) { if (!inactive_(r.status)) reported[mediaContract_(r.contract) + '|' + r.date] = r.status || 'Sent'; }); } catch (e) { /* no reports */ }
  const sched = readSchedule_(from, to);
  const seen = {};
  const out = [];
  Object.keys(sched).sort().reverse().forEach(function (dk) {
    if (dk < from || dk > to) return;
    sched[dk].vehicles.forEach(function (v) {
      v.jobs.forEach(function (j) {
        const c = mediaContract_(j.contract);
        if (!c || isExcluded_(j)) return;
        if (seen[c]) { if (seen[c].trucks.indexOf(v.vehicle) === -1 && seen[c].dateKey === dk) seen[c].trucks.push(v.vehicle); return; }
        seen[c] = { contract: c, job: j.jobName || '', dateKey: dk, date: niceDate_(dk), when: dk === today ? 'Today' : dk > today ? 'Tomorrow' : '',
          kind: eventKind_(j.delPu) === 'PU' ? 'Pickup' : 'Delivery', trucks: [v.vehicle], status: reported[c + '|' + dk] || (dk < today ? 'No report' : '') };
        out.push(seen[c]);
      });
    });
  });
  return { list: out.slice(0, 80) };
}
