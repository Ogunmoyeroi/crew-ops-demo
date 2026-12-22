/* ============================== The crew's report on the Job summary ============================== */
/*
 * As soon as a truck sends its end-of-day report, the Job summary shows it to everyone: status, who sent it and
 * when, on-site times, work done, notes, delay and runback, and the photos. People who worked the job (and leads,
 * today and yesterday) and managers (any day) can edit the notes and add or delete photos. Every change is noted
 * on the report and written to the Manager Log.
 */
function jsrDigits_(c) { return String(c || '').replace(/^'/, '').replace(/\.[A-Z]+$/, '').replace(/\D/g, ''); }
/** The active reports for this job: same day, same contract, same kind (delivery or pickup), any truck. */
function jsrReports_(key, kind) {
  const dk = String(key || '').split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return [];
  const cno = jsrDigits_(String(key).split('|')[1]);
  if (!cno) return [];
  const want = /PU/.test(String(kind || '')) && !/DEL/.test(String(kind || '')) ? 'PU' : /DEL/.test(String(kind || '')) ? 'DEL' : '';
  const latest = {};
  readReportsFull_(dk).forEach(function (o) {
    const vk = String(o['Visit Key'] || '');
    if (vk.split('|')[0] !== dk || jsrDigits_(o['Contract #']) !== cno) return;
    const dp = String(o['Del/PU'] || '');
    if (want && dp && dp.indexOf(want) === -1) return;
    latest[vk] = o;
  });
  return Object.keys(latest).map(function (vk) { return latest[vk]; }).filter(function (o) { return !inactive_(String(o['Status'] || '')); });
}
/** Who may change this report: managers (Fix or Review), office roles, leads and the truck's crew on today or yesterday. */
function jsrCanEdit_(pin, o) {
  try { if (pin && /^A\./.test(String(pin)) && (can_(pin, 'fixall') || can_(pin, 'review'))) return true; } catch (e) { /* not a manager */ }
  const role = (CURRENT_ACCT_ && CURRENT_ACCT_.role) || '';
  if (role && isOffice_(role)) return true;
  const me = CURRENT_USER_ || '';
  if (!me) return false;
  const dk = String(o['Visit Key'] || '').split('|')[0];
  const today = dateKey_(new Date()), yest = dateKey_(addDays_(new Date(), -1));
  if (dk !== today && dk !== yest) return false;
  if (rankOf_(role || 'Crew') >= 2) return true;
  const crew = [o['Crew (Schedule)'], o['Team'], o['Submitted By']].map(String).join(',');
  return crew.split(/\s*[,&\/+\n]\s*|\s+and\s+/).some(function (n) { return n && sameName_(n, me); });
}
function jsrCleanNotes_(t) { return String(t || '').trim(); }
function jsrPublic_(pin, o) {
  const when = function (v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'EEE M/d h:mm a') : String(v || ''); };
  const list = reportPhotoList_(o);
  const num = function (h) { return o[h] === '' || o[h] == null ? '' : String(o[h]); };
  return {
    vk: String(o['Visit Key']), vehicle: String(o['Vehicle'] || ''), status: String(o['Status'] || ''), reason: String(o['Not Completed Reason'] || ''),
    by: String(o['Submitted By'] || ''), at: when(o['Submitted At']), crew: String(o['Crew (Schedule)'] || o['Team'] || ''),
    arrive: cellTime_(o['Arrived On Site']), leave: cellTime_(o['Left Site']),
    work: String(o['Work Done'] || ''), outcome: String(o['Outcome'] || ''), notes: jsrCleanNotes_(o['Notes']),
    delay: num('Delay Minutes') || o['Delay Reason'] ? { min: num('Delay Minutes'), reason: String(o['Delay Reason'] || ''), by: String(o['Delay Caused By'] || '') } : null,
    runback: o['Runback Reason'] || o['Runback Items'] ? { reason: String(o['Runback Reason'] || ''), items: String(o['Runback Items'] || '') } : null,
    damage: o['Damage Item'] ? String(o['Damage Qty'] || '') + ' ' + String(o['Damage Item']) + (o['Damage Type'] ? ' (' + o['Damage Type'] + ')' : '') : '',
    extra: o['Extra Details'] ? String(o['Extra Details']) : '',
    photos: list.map(function (p, i) { return { i: i, id: p.id, tag: p.tag, label: PHOTO_TAG_LABELS[p.tag] || (p.tag === 'other' ? 'Other' : p.tag) }; }),
    canEdit: jsrCanEdit_(pin, o),
  };
}
/** pin = the person's sign-in (or the manager token); key = the job key; kind = its Del/PU. */
function getJobReport(pin, key, kind) {
  checkPin_(pin);
  return { ok: true, reports: jsrReports_(key, kind).map(function (o) { return jsrPublic_(pin, o); }) };
}
function jsrFind_(pin, vk) {
  const dk = String(vk || '').split('|')[0];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return null;
  return readReportsFull_(dk).filter(function (o) { return String(o['Visit Key']) === String(vk) && !inactive_(String(o['Status'] || '')); }).pop() || null;
}
/** Small pictures for one report (up to 30). */
function getJobReportThumbs(pin, vk) {
  checkPin_(pin);
  const o = jsrFind_(pin, vk);
  if (!o) return { ok: false, message: 'That report was reset or replaced.' };
  return { ok: true, thumbs: reportPhotoList_(o).slice(0, 30).map(function (p, i) {
    let thumb = '';
    try {
      const f = DriveApp.getFileById(p.id);
      let b = null;
      try { b = f.getThumbnail(); } catch (e) { b = null; }
      if (!b || !b.getBytes().length) { const full = f.getBlob(); b = full.getBytes().length < 600000 ? full : null; }
      if (b) thumb = photoData_(b);
    } catch (e) { thumb = ''; }
    return { i: i, id: p.id, thumb: thumb };
  }) };
}
function getJobReportPhoto(pin, vk, i) {
  checkPin_(pin);
  const o = jsrFind_(pin, vk);
  const p = o ? reportPhotoList_(o)[Number(i)] : null;
  if (!p) return { ok: false, message: 'That photo isn’t on the report any more.' };
  const b = DriveApp.getFileById(p.id).getBlob();
  if (b.getBytes().length > 9000000) return { ok: false, message: 'That photo is too big to show here.' };
  return { ok: true, data: photoData_(b), label: PHOTO_TAG_LABELS[p.tag] || p.tag, count: reportPhotoList_(o).length };
}
function jsrWho_(p) { return CURRENT_USER_ || String((p && p.by) || '').trim().slice(0, 60) || 'Someone'; }
/** Replace the report's notes (what the crew wrote and anything added since). */
function saveJobReportNotes(pin, vk, p) {
  checkPin_(pin);
  p = p || {};
  const o = jsrFind_(pin, vk);
  if (!o) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
  if (!jsrCanEdit_(pin, o)) return { ok: false, message: 'Only the crew on this job, a lead (today or yesterday) or a manager can change this report.' };
  const who = jsrWho_(p);
  const text = String(p.notes == null ? '' : p.notes).trim().slice(0, 4000);
  const old = jsrCleanNotes_(o['Notes']);
  if (text === old) return { ok: true, message: 'No change.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cur = readReports_(String(vk).split('|')[0]).filter(function (r) { return r.key === vk && !inactive_(r.status); }).pop();
    if (!cur) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
    const sh = sheet_(CONFIG.REPORTS_TAB);
    const H = headerIndex_();
    const stamp = Utilities.formatDate(new Date(), tz_(), 'M/d h:mm a');
    sh.getRange(cur.row, H['Notes'] + 1).setValue((text ? text + '\n' : '') + '[Notes edited by ' + who + ' ' + stamp + ']');
    mgrLog_('Job report notes edited', cur.date, cur.vehicle, cur.jobName + ' #' + String(cur.contract).replace(/^'/, ''), 'Was: ' + old.slice(0, 300) + ' (by ' + who + ')');
  } finally { lock.releaseLock(); }
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  const o2 = jsrFind_(pin, vk);
  return { ok: true, report: o2 ? jsrPublic_(pin, o2) : null, message: 'Notes saved.' };
}
/** Add photos (tag: delivery, pickup, delay, damage or other) and an optional note to the report. */
function addJobReportPhotos(pin, vk, p) {
  checkPin_(pin);
  p = p || {};
  const o = jsrFind_(pin, vk);
  if (!o) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
  if (!jsrCanEdit_(pin, o)) return { ok: false, message: 'Only the crew on this job, a lead (today or yesterday) or a manager can change this report.' };
  const photos = (p.photos || []).slice(0, 12).filter(function (x) { return x && ADD_PHOTO_TAGS.indexOf(x.tag) !== -1 && /^data:image\//.test(String(x.dataUrl || '')); });
  const note = String(p.note || '').trim().slice(0, 1000);
  if (!photos.length && !note) return { ok: false, message: 'Add a photo first.' };
  const r = addToReportCore_(String(vk), String(vk).split('|')[0], photos, note, jsrWho_(p));
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  const o2 = jsrFind_(pin, vk);
  r.report = o2 ? jsrPublic_(pin, o2) : null;
  return r;
}
/** Delete one photo from the report (it goes to Drive's trash for 30 days). */
function removeJobReportPhoto(pin, vk, id, p) {
  checkPin_(pin);
  const o = jsrFind_(pin, vk);
  if (!o) return { ok: false, message: 'That report was reset or replaced. Refresh.' };
  if (!jsrCanEdit_(pin, o)) return { ok: false, message: 'Only the crew on this job, a lead (today or yesterday) or a manager can change this report.' };
  const r = removeReportPhotoCore_(String(vk), String(vk).split('|')[0], String(id || ''), jsrWho_(p));
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
  const o2 = jsrFind_(pin, vk);
  r.report = o2 ? jsrPublic_(pin, o2) : null;
  return r;
}
