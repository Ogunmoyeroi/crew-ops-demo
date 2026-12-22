/* ============================== Client sign-off on deliveries ============================== */
/*
 * After a delivery, the client signs on the crew's phone that they received what's on the pull sheet and are
 * satisfied. If the client isn't there (drop-off, venue staff only), the crew mark "Client not on site", pick a
 * reason and take a photo of the setup instead.
 *
 * Being tested: Settings > "Client sign-off on deliveries for everyone" = No shows it to Owners only; Yes = everyone.
 * It doesn't affect any scores yet.
 *
 * Client Sign-offs tab, one row per save (never edited; the latest row per visit wins):
 *   Saved At, Date, Visit Key, Contract #, Job, Truck, Status (Signed / Not on site), Client Name, Satisfied,
 *   Signature (Drive link to the PNG), Reason, Photo (Drive link), Items (pull sheet lines shown), By, Role,
 *   Signed At (Phone)
 * The signature and photo are saved in the job's Drive folder next to its other photos.
 */
const CS_TAB = 'Client Sign-offs';
const CS_HEADERS = ['Saved At', 'Date', 'Visit Key', 'Contract #', 'Job', 'Truck', 'Status', 'Client Name', 'Satisfied', 'Signature', 'Reason', 'Photo', 'Items', 'By', 'Role', 'Signed At (Phone)'];
const CS_REASONS = ['Drop-off, no one there', 'Only venue staff on site', 'Client left before we finished', 'Other'];

/** Goodshuffle links on the job summary: the office always; anyone else listed by name in Settings (leads with an account). */
function gsLinksFor_() {
  const a = CURRENT_ACCT_;
  if (!a) return false;
  if (isOffice_(a.role)) return true;
  const list = Array.isArray(CONFIG.GS_LINK_NAMES) ? CONFIG.GS_LINK_NAMES : String(CONFIG.GS_LINK_NAMES || '').split(',');
  const first = String(a.name || '').trim().split(/\s+/)[0];
  return list.some(function (n) { n = String(n || '').trim(); return n && (sameName_(n, a.name) || (n.indexOf(' ') === -1 && sameName_(n, first))); });
}
function csSheet_() { const sh = ensureSheet_(SpreadsheetApp.getActive(), CS_TAB, CS_HEADERS); ensureHeaders_(sh, CS_HEADERS); return sh; }
function csAll_() { return /^(y|yes|true|on)$/i.test(String(CONFIG.CLIENT_SIGN || '')); }
function csMode_(role) { return csAll_() || role === 'Owner'; }

/** Sign-offs for one day: { visitKey: { status, name, at, by, reason, sig, photo } } (latest save per visit). */
function csDay_(dk) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CS_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, CS_HEADERS.length).getValues().forEach(function (r) {
    const key = String(r[2]);
    if (key.indexOf(dk + '|') !== 0) return;
    const st = String(r[6] || '');
    if (st !== 'Signed' && st !== 'Not on site') { delete out[key]; return; }
    out[key] = { status: st, name: String(r[7] || ''), at: r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'h:mm a') : '',
      by: String(r[13] || ''), reason: String(r[10] || ''), sig: String(r[9] || ''), photo: String(r[11] || '') };
  });
  return out;
}

function csSaveImage_(folder, dataUrl, name) {
  const m = String(dataUrl || '').match(/^data:(image\/(?:png|jpeg|jpg|webp));base64,(.+)$/);
  if (!m) return '';
  const ext = m[1] === 'image/png' ? 'png' : m[1] === 'image/webp' ? 'webp' : 'jpg';
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '.' + ext)).getUrl();
}

/**
 * p = { name, sig (PNG data URL) } when the client signs, or { absent: true, reason, note, photo (data URL) }
 * when they aren't there. Also { by, clientId, signedAt }.
 */
function saveClientSign(pin, key, p) {
  checkPin_(pin);
  p = p || {};
  if (alreadyDone_(p.clientId)) return { ok: true, duplicate: true };
  const found = lcJob_(key);
  if (!found) return { ok: false, message: 'This job is no longer on the schedule. Refresh.' };
  if (psIsPU_(found.job)) return { ok: false, message: 'Client sign-off is for deliveries.' };
  if (!csMode_(psRoleNow_())) return { ok: false, message: 'Client sign-off isn’t turned on yet.' };
  const absent = !!p.absent;
  const name = String(p.name || '').trim().slice(0, 80);
  let reason = String(p.reason || '').trim();
  const note = String(p.note || '').trim().slice(0, 300);
  if (absent) {
    if (CS_REASONS.indexOf(reason) === -1) return { ok: false, message: 'Pick why the client isn’t there.' };
    if (reason === 'Other' && !note) return { ok: false, message: 'Say why the client isn’t there.' };
    if (note) reason = reason === 'Other' ? note : reason + ' · ' + note;
    if (!/^data:image\//.test(String(p.photo || ''))) return { ok: false, message: 'Take a photo of the setup first.' };
  } else {
    if (name.length < 2) return { ok: false, message: 'Have the client type their name.' };
    if (!/^data:image\/png;base64,/.test(String(p.sig || '')) || String(p.sig).length > 600000) return { ok: false, message: 'Have the client sign in the box.' };
  }
  const by = CURRENT_USER_ || String(p.by || '').trim().slice(0, 60);
  const role = CURRENT_ACCT_ ? CURRENT_ACCT_.role : '';
  const contract = psContract_(found.job.contract);
  const folder = jobFolder_({ contract: contract, jobName: found.job.jobName || 'Job' });
  const label = found.dk + ' ' + found.vehicle + ' client ';
  const sig = absent ? '' : csSaveImage_(folder, p.sig, label + 'signature - ' + cleanName_(name));
  const photo = absent ? csSaveImage_(folder, p.photo, label + 'not on site - setup photo') : '';
  if (!absent && !sig) return { ok: false, message: 'The signature didn’t come through. Try again.' };
  if (absent && !photo) return { ok: false, message: 'The photo didn’t come through. Try again.' };
  let items = '';
  try { const ps = psAll_()[contract]; if (ps) items = psItems_(ps.sheet).length; } catch (e) { items = ''; }
  const phoneAt = p.signedAt ? new Date(Number(p.signedAt)) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    csSheet_().appendRow([new Date(), keyToDate_(found.dk), key, "'" + contract, found.job.jobName, found.vehicle, absent ? 'Not on site' : 'Signed',
      absent ? '' : name, absent ? '' : 'Yes', sig, absent ? reason : '', photo, items, by, role, phoneAt && !isNaN(phoneAt) ? phoneAt : '']);
    markDone_(p.clientId);
  } finally { lock.releaseLock(); }
  try { bumpVersion_('activity'); } catch (e) { /* phones pick it up on the next refresh */ }
  const sign = { status: absent ? 'Not on site' : 'Signed', name: absent ? '' : name, at: Utilities.formatDate(new Date(), tz_(), 'h:mm a'), by: by, reason: absent ? reason : '', sig: sig, photo: photo };
  return { ok: true, sign: sign, message: absent ? 'Saved: client not on site.' : 'Signed by ' + name + '.' };
}
