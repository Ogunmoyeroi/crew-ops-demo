/* ============================== Walkthrough videos ============================== */
/*
 * After setting up a delivery, the crew records a walkthrough video of up to 60 seconds from the job card. The phone sends
 * the file straight to Google Drive in pieces (a resumable upload the server opens), so big phone videos work and a
 * dropped piece is just sent again. If the phone can't reach Drive directly, the pieces go through the app instead.
 * Videos land in each contract’s job folder, next to its photos, and each is listed in the "Walkthrough Videos" tab.
 * Settings > "Ask for a walkthrough video after setup" turns the button on or off.
 */
const VID_TAB = 'Walkthrough Videos';
const VID_HEADERS = ['Uploaded At', 'Job Date', 'Visit Key', 'Contract #', 'Job Name', 'Vehicle', 'Recorded By', 'Seconds', 'Size MB', 'File ID', 'Link', 'Kind'];
const VID_MAX_SEC = 60;
const VID_MAX_MB = 400;
const VID_PIECE = 4 * 1024 * 1024; // pieces sent through the app (a multiple of 256 KB, as Drive requires)

function vidOn_() { const v = CONFIG.WALKTHROUGH_VIDEOS; return v === true || v == null || /^(y|yes|true|on)$/i.test(String(v)); }
/** Deliveries (after setup) and pickups (on arrival, before loading) each get a walkthrough. */
function vidNeeds_(j) { return vidOn_() && /DEL|PU/.test(String(j.delPu || '')) && !isExcluded_(j); }
function vidKind_(delPu) { return /PU/.test(String(delPu || '')) && !/DEL/.test(String(delPu || '')) ? 'Pickup' : 'Setup'; }

function vidJobFolder_(job) { return jobFolder_(job); } // the contract's job folder, next to its photos (one place per contract)
function vidKeyDate_(v) { return v instanceof Date ? dateKey_(v) : (parseDateKey_(String(v || '')) || ''); }

/** { visitKey: { url, by, at, secs } } for one day: the newest video per job. */
function readVideos_(dk) {
  const out = {};
  sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) {
    if (!o['Link'] || vidKeyDate_(o['Job Date']) !== dk) return;
    out[String(o['Visit Key'])] = { url: String(o['Link']), by: String(o['Recorded By'] || ''), at: fmtWhen_(o['Uploaded At']), secs: Number(o['Seconds']) || null };
  });
  return out;
}
/** For the job card: whether to ask, and the video if there is one. */
function vidPublic_(j, vids) {
  if (!vidNeeds_(j) && !vids[j.key]) return null;
  return vids[j.key] || { none: true };
}

/** Opens a Drive upload for one video. The phone sends the file to `url` (or in pieces through relayVideoPiece). */
function startVideoUpload(pin, p) {
  checkPin_(pin);
  p = p || {};
  if (!vidOn_()) return { ok: false, message: 'Walkthrough videos are turned off in Settings.' };
  const job = findJob_(String(p.key || ''));
  if (!job) return { ok: false, message: 'That job isn’t on the schedule any more. Refresh and try again.' };
  const size = Number(p.size) || 0, secs = p.secs == null ? null : Number(p.secs);
  const mime = /^video\/[\w.+-]+$/.test(String(p.type || '')) ? String(p.type) : 'video/mp4';
  if (!size) return { ok: false, message: 'That video is empty. Record it again.' };
  if (size > VID_MAX_MB * 1024 * 1024) return { ok: false, message: 'That video is too big (' + Math.round(size / 1048576) + ' MB). Record a shorter one, up to 60 seconds.' };
  if (secs != null && !isNaN(secs) && secs > VID_MAX_SEC + 5) return { ok: false, message: 'That video is ' + Math.round(secs) + ' seconds. Keep it to 60 seconds.' };
  const who = CURRENT_USER_ || String(p.by || '').trim().slice(0, 60) || 'Crew';
  const dk = String(job.key).split('|')[0];
  const ext = (mime.split('/')[1] || 'mp4').replace('quicktime', 'mov').replace(/[^\w]/g, '');
  const name = dk + ' ' + job.vehicle + ' ' + vidKind_(job.delPu).toLowerCase() + ' walkthrough (' + who + ').' + ext;
  let folder;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { folder = vidJobFolder_({ contract: job.contract, jobName: job.jobName }); } finally { lock.releaseLock(); }
  const headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime, 'X-Upload-Content-Length': String(size) };
  if (/^https:\/\/[\w.-]+$/.test(String(p.origin || ''))) headers.Origin = String(p.origin); // lets the phone send straight to Drive
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post', contentType: 'application/json; charset=UTF-8', headers: headers, muteHttpExceptions: true,
    payload: JSON.stringify({ name: name, parents: [folder.getId()], mimeType: mime, description: job.jobName + ' #' + job.contract + ' · ' + job.vehicle + ' · recorded by ' + who }),
  });
  const h = res.getHeaders();
  const url = h.Location || h.location;
  if (res.getResponseCode() !== 200 || !url) throw new Error('Drive didn’t open the upload (' + res.getResponseCode() + '). Try again in a minute.');
  if (!PropertiesService.getScriptProperties().getProperty('VID_START')) PropertiesService.getScriptProperties().setProperty('VID_START', dateKey_(new Date()));
  const id = 'V' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  CacheService.getScriptCache().put('vup:' + id, JSON.stringify({ url: url, key: job.key, kind: vidKind_(job.delPu), contract: job.contract, jobName: job.jobName, vehicle: job.vehicle, size: size, mime: mime, secs: secs, by: who }), 21600);
  return { ok: true, id: id, url: url, piece: VID_PIECE };
}
function vidUpload_(id) {
  const hit = CacheService.getScriptCache().get('vup:' + id);
  if (!hit) throw new Error('This upload expired. Tap Record walkthrough again.');
  return JSON.parse(hit);
}
/** Next byte Drive still needs, from a 308 reply's Range header ("bytes=0-4194303"). */
function vidNext_(res) { const h = res.getHeaders(); const r = String(h.Range || h.range || ''); const m = r.match(/-(\d+)$/); return m ? Number(m[1]) + 1 : 0; }

/** One piece through the app, for phones that can't send to Drive directly. */
function relayVideoPiece(pin, id, start, b64) {
  checkPin_(pin);
  const u = vidUpload_(id);
  const bytes = Utilities.base64Decode(String(b64 || ''));
  start = Number(start) || 0;
  if (!bytes.length || start + bytes.length > u.size) throw new Error('Video piece is the wrong size.');
  const res = UrlFetchApp.fetch(u.url, { method: 'put', contentType: u.mime, payload: bytes, muteHttpExceptions: true,
    headers: { 'Content-Range': 'bytes ' + start + '-' + (start + bytes.length - 1) + '/' + u.size } });
  const code = res.getResponseCode();
  if (code === 308) return { ok: true, done: false, next: vidNext_(res) };
  if (code === 200 || code === 201) return finishVideo_(id, u, JSON.parse(res.getContentText()).id);
  throw new Error('Drive stopped the upload (' + code + '). Tap Try again.');
}
/** After the phone sent everything straight to Drive: ask Drive for the file and record it. */
function finishVideoUpload(pin, id) {
  checkPin_(pin);
  const u = vidUpload_(id);
  const res = UrlFetchApp.fetch(u.url, { method: 'put', muteHttpExceptions: true, headers: { 'Content-Range': 'bytes */' + u.size } });
  const code = res.getResponseCode();
  if (code === 200 || code === 201) return finishVideo_(id, u, JSON.parse(res.getContentText()).id);
  if (code === 308) return { ok: false, next: vidNext_(res), message: 'Part of the video is still missing.' };
  throw new Error('Drive lost this upload (' + code + '). Record it again.');
}
/** Where the upload got to, so the phone can pick up after a dropped piece. */
function videoUploadStatus(pin, id) {
  checkPin_(pin);
  const u = vidUpload_(id);
  const res = UrlFetchApp.fetch(u.url, { method: 'put', muteHttpExceptions: true, headers: { 'Content-Range': 'bytes */' + u.size } });
  const code = res.getResponseCode();
  if (code === 200 || code === 201) return finishVideo_(id, u, JSON.parse(res.getContentText()).id);
  if (code === 308) return { ok: true, done: false, next: vidNext_(res) };
  throw new Error('Drive lost this upload (' + code + '). Record it again.');
}
function finishVideo_(id, u, fileId) {
  const cache = CacheService.getScriptCache();
  const done = cache.get('vdone:' + id);
  if (done) return JSON.parse(done);
  const f = DriveApp.getFileById(fileId);
  const dk = String(u.key).split('|')[0];
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), VID_TAB, VID_HEADERS);
    ensureHeaders_(sh, VID_HEADERS);
    sh.appendRow([new Date(), keyToDate_(dk), u.key, "'" + u.contract, u.jobName, u.vehicle, u.by, u.secs == null || isNaN(u.secs) ? '' : Math.round(u.secs),
      Math.round(u.size / 104857.6) / 10, fileId, f.getUrl(), u.kind || 'Setup']);
  } finally { lock.releaseLock(); }
  try { bumpVersion_('activity'); } catch (e) { /* phones refresh a little later */ }
  const out = { ok: true, done: true, video: { url: f.getUrl(), by: u.by, at: fmtWhen_(new Date()), secs: u.secs == null || isNaN(u.secs) ? null : Math.round(u.secs) }, message: (u.kind === 'Pickup' ? 'Pickup' : 'Setup') + ' walkthrough saved' };
  cache.put('vdone:' + id, JSON.stringify(out), 21600);
  return out;
}
/** Deliveries and pickups on finished days with no walkthrough video (for the Operations board). */
function videosMissing_(fromKey, toKey) {
  if (!vidOn_()) return { count: 0, worst: '' };
  const props = PropertiesService.getScriptProperties();
  let start = props.getProperty('VID_START');
  if (!start) { start = dateKey_(new Date()); props.setProperty('VID_START', start); } // the day videos were first asked for
  if (start > fromKey) fromKey = start;
  if (fromKey > toKey) return { count: 0, worst: '' };
  const have = {};
  sheetRows_(VID_TAB, VID_HEADERS).forEach(function (o) { if (o['Link']) have[String(o['Visit Key'])] = true; });
  const sched = readSchedule_(fromKey, toKey);
  let count = 0, worst = '';
  Object.keys(sched).sort().forEach(function (k) {
    if (k < fromKey || k > toKey) return;
    sched[k].vehicles.forEach(function (v) { v.jobs.forEach(function (j) { if (vidNeeds_(j) && !have[j.key] && k >= vidStartFor_(j.delPu)) { count++; worst = worst || niceDate_(k); } }); });
  });
  return { count: count, worst: worst };
}
/** The first day a video was asked for: deliveries from when videos started, pickups from when pickup videos started. */
function vidStartFor_(delPu) {
  const props = PropertiesService.getScriptProperties();
  const key = vidKind_(delPu) === 'Pickup' ? 'VID_PU_START' : 'VID_START';
  let v = props.getProperty(key);
  if (!v) { v = dateKey_(new Date()); props.setProperty(key, v); }
  return v;
}
