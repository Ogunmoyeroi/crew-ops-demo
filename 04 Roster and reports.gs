/* ============================== Roster & teams ============================== */

function readRoster_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER_TAB);
  if (!sh || sh.getLastRow() < 2) return markTurnedOff_(INITIAL_ROSTER.map(function (r) { return { name: r[0], team: r[1], active: true, email: '' }; }));
  // "Also On Schedule As": other names the schedule (or a tab) uses for this person, comma-separated.
  // Name = what the app shows ("AV"); Also On Schedule As = "Avery" -> the schedule's "Avery" is read as AV.
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const aliasCol = head.findIndex(function (h) { return /also on schedule|^aliases?$|other names|schedule name/.test(h); });
  const width = Math.max(6, aliasCol + 1);
  return markTurnedOff_(sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(width, sh.getMaxColumns())).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return {
        name: String(r[0]).trim(),
        team: String(r[1]).trim() || 'Truck',
        active: r[2] === true || /^(y|yes|true|x)$/i.test(String(r[2]).trim()),
        email: String(r[3] || '').trim(),
        hbName: String(r[4] || '').trim(),
        hbId: String(r[5] || '').trim(),
        aliases: aliasCol >= 0 ? String(r[aliasCol] || '').split(/\s*[,;]\s*/).map(function (x) { return x.trim(); }).filter(String) : [],
      };
    }));
}
/**
 * People whose app account is turned off (Accounts: Status = Disabled, by hand or because they left Homebase) count
 * as inactive on the roster: they drop out of name lists, pickers and the scoreboard. Matched by Homebase ID or name
 * (including their other names); someone who also has an account that's on stays active.
 */
function markTurnedOff_(list) {
  let accts;
  try { accts = readAccounts_(); } catch (e) { return list; }
  const off = accts.filter(function (a) { return a.status === 'Disabled'; });
  if (!off.length) return list;
  const on = accts.filter(function (a) { return a.status !== 'Disabled'; });
  list.forEach(function (r) {
    const names = [r.name, r.hbName].concat(r.aliases || []).filter(Boolean);
    const m = function (a) { return (r.hbId && a.hbId && String(a.hbId) === String(r.hbId)) || names.some(function (n) { return sameName_(n, a.name); }); };
    if (off.some(m) && !on.some(m)) { r.active = false; r.turnedOff = true; }
  });
  return list;
}
/** Names that shouldn't show anywhere any more: roster people turned off, and turned-off accounts not on the roster. */
function turnedOffNames_() {
  const out = {};
  try {
    const roster = readRoster_();
    roster.forEach(function (r) { if (r.turnedOff) [r.name].concat(r.aliases || []).forEach(function (n) { out[String(n).toLowerCase()] = true; }); });
    const accts = readAccounts_();
    const onNames = accts.filter(function (a) { return a.status !== 'Disabled'; }).map(function (a) { return a.name.toLowerCase(); });
    const activeRoster = roster.filter(function (r) { return r.active; }).map(function (r) { return r.name.toLowerCase(); });
    accts.forEach(function (a) { const n = a.name.toLowerCase(); if (a.status === 'Disabled' && n && onNames.indexOf(n) === -1 && activeRoster.indexOf(n) === -1) out[n] = true; });
  } catch (e) { /* nothing hidden */ }
  return out;
}
/** A name typed on the schedule or a tab -> the roster's name for that person (their Name or one of their other names). */
function rosterName_(text, roster) {
  const k = String(text || '').trim().toLowerCase();
  if (!k) return '';
  const hit = (roster || readRoster_()).find(function (p) { return p.name.toLowerCase() === k || (p.aliases || []).some(function (a) { return a.toLowerCase() === k; }); });
  return hit ? hit.name : String(text).trim();
}

/**
 * The signed-in person's name on the schedule (the roster's Name), so the app knows who "you" are without asking.
 * Tries, in order: the same name, one of their "Also On Schedule As" names, the roster email, the Homebase link,
 * then a first name or nickname that only one active person on the roster has ("Sam Rivera" -> "Sam").
 * '' when they aren't on the crew roster (an office account, say).
 */
function myRosterName_(roster) {
  const a = typeof CURRENT_ACCT_ !== 'undefined' ? CURRENT_ACCT_ : null;
  const name = String((a && a.name) || CURRENT_USER_ || '').trim();
  if (!name) return '';
  roster = (roster || readRoster_()).filter(function (p) { return p.active !== false; });
  const low = name.toLowerCase();
  let hit = roster.filter(function (p) { return p.name.toLowerCase() === low || (p.aliases || []).some(function (x) { return x.toLowerCase() === low; }); })[0];
  if (!hit && a && a.email) hit = roster.filter(function (p) { return p.email && p.email.toLowerCase() === a.email; })[0];
  if (!hit && a && a.hbId) hit = roster.filter(function (p) { return p.hbId && String(p.hbId) === String(a.hbId); })[0];
  if (!hit) {
    const first = givenName_(name.split(/\s+/)[0]);
    const same = roster.filter(function (p) { return [p.name].concat(p.aliases || []).some(function (x) { return givenName_(String(x).split(/\s+/)[0]) === first; }); });
    if (first && same.length === 1) hit = same[0];
  }
  return hit ? hit.name : '';
}

/** Matches roster names inside a crew string like "Alex Jordan Casey Riley Morgan". */
function parseCrew_(text, roster) {
  let rest = ' ' + String(text || '').replace(/[,&/+]+/g, ' ').replace(/\s+/g, ' ') + ' ';
  const members = [];
  const labels = [];
  roster.forEach(function (p) { [p.name].concat(p.aliases || []).forEach(function (n) { labels.push({ n: n, p: p }); }); });
  labels.sort(function (a, b) { return b.n.length - a.n.length; }).forEach(function (l) {
    const re = new RegExp('\\s' + escapeRe_(l.n) + '(?=\\s)', 'i');
    if (re.test(rest)) {
      if (members.indexOf(l.p) === -1) members.push(l.p);
      rest = rest.replace(re, ' ');
    }
  });
  const unknown = rest.trim() ? rest.trim().split(' ') : [];
  return { members: members, unknown: unknown };
}

function escapeRe_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

function teamFor_(vehicle, crewText, roster) {
  const members = parseCrew_(crewText, roster).members;
  const decor = members.filter(function (m) { return /decor/i.test(m.team); }).length;
  const truck = members.length - decor;
  if (decor > truck) return 'Decor';
  if (truck > decor) return 'Truck';
  return /drape|decor/i.test(vehicle) ? 'Decor' : 'Truck';
}

/* ============================== Reports & stamps ============================== */

/**
 * Where each report column really is in the Job Reports tab (by its header), so a column that was moved,
 * inserted or added later is still read correctly. Falls back to the standard position.
 */
function reportCols_(sh) {
  const idx = headerIndex_();
  try {
    const w = sh.getLastColumn();
    const head = sh.getRange(1, 1, 1, w).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
    REPORT_HEADERS.forEach(function (h) { const i = head.indexOf(h); if (i !== -1) idx[h] = i; });
    idx._width = w;
  } catch (e) { idx._width = REPORT_HEADERS.length; }
  return idx;
}
/** A report's job date: the Job Date cell (date or text), else the date in its Visit Key. */
function reportDateKey_(d, visitKey) {
  if (d instanceof Date && !isNaN(d)) return dateKey_(d);
  const t = d ? parseDateKey_(String(d)) : '';
  if (t) return t;
  const m = String(visitKey || '').match(/^(\d{4}-\d{2}-\d{2})\|/);
  return m ? m[1] : '';
}
function headerIndex_() {
  const idx = {};
  REPORT_HEADERS.forEach(function (h, i) { idx[h] = i; });
  return idx;
}

/**
 * First data row whose date (in one column) is on or after sinceKey. Rows are added in time order and a
 * report or time sheet is never added before its own date, so everything from that row down is recent.
 */
function firstRowSince_(sh, col, last, sinceKey) {
  const vals = sh.getRange(2, col, last - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const d = vals[i][0];
    if (d === '' || d == null) continue;
    const k = d instanceof Date ? dateKey_(d) : parseDateKey_(String(d));
    if (!k) return i + 2; // a date we can't read: keep everything from here (filtered by date later)
    if (k >= sinceKey) return i + 2;
  }
  return last + 1;
}

function readReports_(sinceKey) {
  const sh = sheet_(CONFIG.REPORTS_TAB);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const H = reportCols_(sh);
  const first = sinceKey ? firstRowSince_(sh, H['Visit Key'] + 1, last, sinceKey) : 2;
  if (first > last) return [];
  const width = H._width;
  return sh.getRange(first, 1, last - first + 1, width).getValues().map(function (v, i) {
    const d = reportDateKey_(v[H['Job Date']], v[H['Visit Key']]);
    return {
      row: first + i,
      clientId: String(v[H['Client ID']] || ''),
      key: String(v[H['Visit Key']]),
      contract: String(v[H['Contract #']]),
      date: d,
      status: String(v[H['Status']]),
      vehicle: String(v[H['Vehicle']]),
      jobName: String(v[H['Job Name']]),
      reason: String(v[H['Not Completed Reason']]),
      by: String(v[H['Submitted By']]),
      work: String(v[H['Work Done']] || ''),
      type: H['Report Type'] != null ? String(v[H['Report Type']] || '') : '',
      delPhotos: String(v[H['Delivery Photos']] || ''),
      puPhotos: String(v[H['Pickup Photos']] || ''),
      at: v[H['Submitted At']] instanceof Date ? Utilities.formatDate(v[H['Submitted At']], tz_(), 'EEE M/d h:mm a') : '',
      arrive: H['Arrived On Site'] < width ? cellTime_(v[H['Arrived On Site']]) : '',
      leave: H['Left Site'] < width ? cellTime_(v[H['Left Site']]) : '',
      siteSrc: H['Site Time Source'] < width ? String(v[H['Site Time Source']] || '') : '',
      outcome: String(v[H['Outcome']] || ''),
      rbDept: String(v[H['Runback Department']] || ''),
      dmgCause: String(v[H['Damage Cause']] || ''),
      delayBy: String(v[H['Delay Caused By']] || ''),
    };
  });
}

/** Latest active status per visit key: 'Completed' or 'Not Completed'. */
function reportStatusByKey_(sinceKey) {
  const out = {};
  readReports_(sinceKey).forEach(function (r) {
    if (r.status && !inactive_(r.status)) out[r.key] = r.status;
  });
  return out;
}

function getStamps_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.STAMPS_TAB);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const last = sh.getLastRow();
  const first = Math.max(2, last - 3000);
  sh.getRange(first, 1, last - first + 1, 4).getDisplayValues().forEach(function (r) {
    if (r[1] === key) out[r[2]] = r[3]; // later rows overwrite earlier ones
  });
  return out;
}

function minutesBetween_(a, b) {
  if (!a || !b) return '';
  const pa = a.split(':').map(Number);
  const pb = b.split(':').map(Number);
  let d = (pb[0] * 60 + pb[1]) - (pa[0] * 60 + pa[1]);
  if (d < 0) d += 1440; // went past midnight
  return d;
}

/**
 * How each time was recorded: 'Live' (Now button, server clock), 'Phone clock' (Now button with no signal),
 * 'Entered' (typed or scrolled in). Returns 'Mixed' when the filled times differ.
 */
function timeSource_(fields, values, stamps, phone) {
  phone = phone || {};
  const kinds = fields.filter(function (f) { return values[f]; }).map(function (f) {
    if (stamps[f] && stamps[f] === values[f]) return 'Live';
    if (phone[f] && phone[f] === values[f]) return 'Phone clock';
    return 'Entered';
  });
  if (!kinds.length) return '';
  return kinds.every(function (k) { return k === kinds[0]; }) ? kinds[0] : 'Mixed';
}

/* ---------- Offline resends: never save the same submission twice ---------- */
function alreadyDone_(id) { return id ? CacheService.getScriptCache().get('done:' + id) : null; }
function markDone_(id) { if (id) CacheService.getScriptCache().put('done:' + id, '1', 21600); }

/** Adds any missing header cells (and columns) so new fields have a home on older tabs. */
function ensureHeaders_(sh, headers) {
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  const cur = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  const added = [];
  headers.forEach(function (h, i) {
    if (!cur[i]) { sh.getRange(1, i + 1).setValue(h).setFontWeight('bold'); added.push(h); }
  });
  return added;
}

function getPhotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PHOTO_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* folder deleted; make a new one */ }
  }
  const folder = DriveApp.createFolder(CONFIG.PHOTO_FOLDER_NAME);
  props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  return folder;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function cleanName_(s) { return String(s || '').replace(/[\\/:*?"<>|#%]+/g, '-').replace(/\s+/g, ' ').trim().slice(0, 80); }

/** One folder per contract (e.g. "100000042 - Jane Doe Wedding"), ready to drag into Goodshuffle. */
function jobFolder_(job) { return subFolder_(getPhotoFolder_(), cleanName_(job.contract + ' - ' + job.jobName)); }
function truckFolder_(vehicle) { return subFolder_(subFolder_(getPhotoFolder_(), 'Trucks'), cleanName_(vehicle)); }

const PHOTO_LABELS = { delivery: 'delivery-setup', pickup: 'pickup-arrival', delay: 'delay', damage: 'damage', odoOut: 'odometer-out', odoIn: 'odometer-in', fuel: 'fuel', truckBack: 'truck-bed', runback: 'runback-delivery' };

/** Saves photos into a folder and returns [{ tag, url }]. */
function savePhotos_(photos, folder, prefix, number) {
  if (!photos || !photos.length) return [];
  const count = {};
  return photos.map(function (p) {
    const m = String(p.dataUrl).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
    if (!m) return null;
    count[p.tag] = number || (count[p.tag] || 0) + 1;
    const taken = p.takenAt ? Utilities.formatDate(new Date(p.takenAt), tz_(), 'yyyy-MM-dd HH.mm') : 'unknown time';
    const name = prefix + ' ' + (PHOTO_LABELS[p.tag] || p.tag) + ' ' + count[p.tag] + ' (taken ' + taken + ').jpg';
    const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name));
    return { tag: p.tag, url: file.getUrl() };
  }).filter(Boolean);
}

function photoUrls_(list, tags, withTag) {
  return list.filter(function (x) { return tags.indexOf(x.tag) !== -1; })
    .map(function (x) { return withTag ? x.tag + ': ' + x.url : x.url; }).join('\n');
}
