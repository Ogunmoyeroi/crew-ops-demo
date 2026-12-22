/* ============================== Crew management (Manage > Crew) ============================== */
/*
 * One place for managers and owners to look after the people: everyone on the Crew Roster (and office accounts),
 * their clock-ins with a way to excuse one and say why, notes and documents (a doctor's note, a certification),
 * write-ups for disciplinary action, and their phone, email, PIN and notifications (the same things they can change
 * in their own Settings).
 *
 * Who can open it: "Crew management" in App settings > Positions and access (Managers by default; Owners always).
 * A manager can change the phone, email, PIN and notifications of people below their own position; only the Owner
 * can change another manager's or owner's. Roles and turning accounts off stay in Accounts and sign-in (Owner).
 *
 * Privacy: write-ups, excuse reasons and attached files are NOT kept in the shared schedule spreadsheet. They go in a
 * separate spreadsheet, "Tentwell Crew Records (private)", and a Drive folder, "Tentwell Crew Records - files (private)", both
 * owned by the account the app runs as and shared with nobody. The app hands a file to a manager only after checking
 * their access, and never makes a share link. The Attendance tab only gets the Excused tick and "Excused by <name>".
 */
const CR_FOLDER_PROP = 'CREW_REC_FOLDER';
const CR_BOOK_PROP = 'CREW_REC_BOOK';
const CR_TAB = 'Records';
const CR_HEADERS = ['Record ID', 'Person', 'Account ID', 'Kind', 'Date', 'Level', 'Title', 'Details', 'Clock-in Date',
  'File ID', 'File Name', 'File Type', 'Added By', 'Added At', 'Status', 'Removed By', 'Removed At'];
const CR_KINDS = ['Write-up', 'Excuse', 'Note', 'Document'];
const CR_LEVELS = ['Coaching', 'Verbal warning', 'Written warning', 'Final warning', 'Suspension'];
const CR_REASONS = ['Doctor’s note', 'Family emergency', 'Car trouble', 'Approved by a manager', 'Weather or road closure', 'Schedule mix-up', 'Other'];
const CR_MAX_BYTES = 10 * 1024 * 1024;
const CR_TYPES = { pdf: 'application/pdf', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', heic: 'image/heic', heif: 'image/heif', webp: 'image/webp',
  doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };

/* ---------- Private storage ---------- */
function crFolder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(CR_FOLDER_PROP);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { /* make a new one */ } }
  const f = DriveApp.createFolder('Tentwell Crew Records - files (private)');
  f.setDescription('Doctor’s notes, write-ups and other employee files added in the Tentwell Crew App (Manage > Crew). Do not share this folder: the app shows these files to managers itself.');
  p.setProperty(CR_FOLDER_PROP, f.getId());
  return f;
}
function crBook_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(CR_BOOK_PROP);
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* make a new one */ } }
  const ss = SpreadsheetApp.create('Tentwell Crew Records (private)');
  try { DriveApp.getFileById(ss.getId()).moveTo(crFolder_()); } catch (e) { /* stays in My Drive */ }
  const sh = ss.getSheets()[0];
  sh.setName(CR_TAB);
  sh.getRange(1, 1, 1, CR_HEADERS.length).setValues([CR_HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('I:I').setNumberFormat('@');
  p.setProperty(CR_BOOK_PROP, ss.getId());
  return ss;
}
function crSheet_() {
  const ss = crBook_();
  let sh = ss.getSheetByName(CR_TAB);
  if (!sh) { sh = ss.insertSheet(CR_TAB); sh.getRange(1, 1, 1, CR_HEADERS.length).setValues([CR_HEADERS]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
/** Every record, newest first. */
function crRows_() {
  const id = PropertiesService.getScriptProperties().getProperty(CR_BOOK_PROP);
  if (!id) return [];
  const sh = crSheet_();
  if (sh.getLastRow() < 2) return [];
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, CR_HEADERS.length).getValues().forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    const d = r[4] instanceof Date ? dateKey_(r[4]) : String(r[4] || '');
    out.push({ row: i + 2, id: String(r[0]), person: String(r[1]), acct: String(r[2]), kind: String(r[3]), dateKey: d, level: String(r[5] || ''), title: String(r[6] || ''),
      details: String(r[7] || ''), attDate: String(r[8] || '').replace(/^'/, ''), fileId: String(r[9] || ''), fileName: String(r[10] || ''), fileType: String(r[11] || ''),
      by: String(r[12] || ''), at: r[13] instanceof Date ? r[13].getTime() : 0, status: String(r[14] || 'Active') });
  });
  return out.sort(function (a, b) { return b.at - a.at; });
}
function crPublic_(r) {
  return { id: r.id, kind: r.kind, dateKey: r.dateKey, date: r.dateKey ? niceDate_(r.dateKey) : '', level: r.level, title: r.title, details: r.details,
    attDate: r.attDate, file: r.fileId ? { name: r.fileName, type: r.fileType, image: /^image\//.test(r.fileType) } : null, by: r.by,
    at: r.at ? Utilities.formatDate(new Date(r.at), tz_(), 'M/d/yyyy h:mm a') : '' };
}
/** Saves an attached file into the person's private folder. f = { name, mime, b64 }. */
function crSaveFile_(person, label, f) {
  if (!f || !f.b64) return null;
  const ext = String(f.name || '').split('.').pop().toLowerCase();
  const type = CR_TYPES[ext] || (/^(application\/pdf|image\/(png|jpeg|heic|heif|webp))$/.test(String(f.mime || '')) ? String(f.mime) : '');
  if (!type) throw new Error('Attach a PDF, a picture (JPG, PNG, HEIC) or a Word file.');
  let bytes;
  try { bytes = Utilities.base64Decode(String(f.b64)); } catch (e) { throw new Error('That file didn’t come through. Try again.'); }
  if (!bytes.length) throw new Error('That file is empty.');
  if (bytes.length > CR_MAX_BYTES) throw new Error('That file is over 10 MB. Take the picture again or save a smaller PDF.');
  const folder = subFolder_(crFolder_(), cleanName_(person) || 'Unknown');
  const base = cleanName_(String(f.name || 'file').replace(/\.[^.]+$/, '')) || 'file';
  const file = folder.createFile(Utilities.newBlob(bytes, type, Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd') + ' ' + label + ' - ' + base + '.' + (CR_TYPES[ext] ? ext : type === 'application/pdf' ? 'pdf' : 'jpg')));
  return { id: file.getId(), name: file.getName(), type: type };
}
function crAppend_(o) {
  const sh = crSheet_();
  const id = 'cr-' + Utilities.getUuid().slice(0, 10);
  sh.appendRow([id, o.person, o.acct || '', o.kind, o.dateKey ? keyToDate_(o.dateKey) : '', o.level || '', String(o.title || '').slice(0, 120), String(o.details || '').slice(0, 4000),
    o.attDate ? "'" + o.attDate : '', o.file ? o.file.id : '', o.file ? o.file.name : '', o.file ? o.file.type : '', o.by, new Date(), 'Active', '', '']);
  return id;
}

/* ---------- Who may do what ---------- */
function crActor_(tok) {
  const role = requireCan_(tok, 'crewmgr');
  return { role: role, name: CURRENT_USER_ || role, acct: (typeof CURRENT_ACCT_ !== 'undefined' && CURRENT_ACCT_) || null };
}
/** Owners change anyone; others only people below their own position (and never themselves here). */
function crCanEdit_(me, a) {
  if (!a) return false;
  if (me.role === 'Owner') return true;
  if (me.acct && me.acct.id === a.id) return false;
  return rankOf_(a.role) < rankOf_(me.role);
}

/* ---------- People ---------- */
/** Everyone: roster people (with their account when there is one) plus accounts that aren't on the roster. */
function crPeople_() {
  const roster = readRoster_();
  const accts = readAccounts_();
  const used = {};
  const out = roster.map(function (p) {
    const a = profAccount_(p);
    if (a) used[a.id] = true;
    return { key: p.name, name: p.name, team: p.team || '', active: p.active !== false && !(a && a.status === 'Disabled'), acct: a, onRoster: true };
  });
  accts.forEach(function (a) {
    if (used[a.id]) return;
    out.push({ key: 'acct:' + a.id, name: a.name, team: 'Office', active: a.status !== 'Disabled', acct: a, onRoster: false });
  });
  return out;
}
function crFind_(key) {
  key = String(key || '');
  return crPeople_().filter(function (p) { return p.key === key; })[0] || null;
}
/** Attendance rows: { name: [{ dateKey, row, expected, clockIn, late, status, excused, note }] } from a date on. */
function crAttendance_(fromKey) {
  const out = {};
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (r, i) {
    const dk = r[1] instanceof Date ? dateKey_(r[1]) : parseDateKey_(r[1]);
    if (!dk || dk < fromKey) return;
    const t = function (v) { const w = repWhen_(v, dk); return w ? w.text : ''; };
    (out[String(r[2])] = out[String(r[2])] || []).push({ dateKey: dk, row: i + 2, expected: t(r[4]), clockIn: t(r[5]), late: Number(r[6]) || 0,
      status: String(r[7] || ''), excused: r[8] === true, note: String(r[9] || '') });
  });
  Object.keys(out).forEach(function (k) { out[k].sort(function (a, b) { return a.dateKey < b.dateKey ? 1 : a.dateKey > b.dateKey ? -1 : 0; }); });
  return out;
}
function crBad_(st) { return st === ATT_STATUS.LATE || st === ATT_STATUS.GRACE || st === ATT_STATUS.MISSED; }
function crSum_(list) {
  const o = { days: 0, on: 0, late: 0, missed: 0, excused: 0, rate: null };
  list.forEach(function (x) {
    if (!attCounts_(x.status)) return;
    o.days++;
    if (x.excused) { o.excused++; o.on++; } else if (x.status === ATT_STATUS.ON) o.on++; else if (x.status === ATT_STATUS.MISSED) o.missed++; else if (crBad_(x.status)) o.late++;
  });
  if (o.days) o.rate = Math.round(o.on / o.days * 100);
  return o;
}

/** Manage > Crew: the list. */
function getCrewList(tok) {
  const me = crActor_(tok);
  const today = dateKey_(new Date());
  const d30 = dateKey_(addDays_(new Date(), -30)), d14 = dateKey_(addDays_(new Date(), -14)), y1 = dateKey_(addDays_(new Date(), -365));
  const att = crAttendance_(d30);
  let recs = [];
  try { recs = crRows_().filter(function (r) { return r.status === 'Active'; }); } catch (e) { recs = []; }
  const people = crPeople_().map(function (p) {
    const a = p.acct;
    const list = att[p.name] || [];
    const mine = recs.filter(function (r) { return r.person === p.name; });
    return {
      key: p.key, name: p.name, team: p.team, active: p.active, onRoster: p.onRoster,
      role: a ? a.role : 'Crew', acctId: a ? a.id : '', phone: a && a.phone ? fmtPhone_(a.phone) : '', email: a ? a.email : '',
      status: a ? a.status : 'No account', last: a && a.last ? fmtWhen_(new Date(a.last)) : '',
      att: crSum_(list), toReview: list.filter(function (x) { return x.dateKey >= d14 && x.dateKey <= today && crBad_(x.status) && !x.excused; }).length,
      writeups: mine.filter(function (r) { return r.kind === 'Write-up' && r.dateKey >= y1; }).length,
      docs: mine.filter(function (r) { return r.kind !== 'Write-up'; }).length,
      canEdit: crCanEdit_(me, a),
    };
  });
  const teams = {};
  people.forEach(function (p) { if (p.team) teams[p.team] = true; });
  return { people: people, teams: Object.keys(teams).sort(), role: me.role, builtAt: Utilities.formatDate(new Date(), tz_(), 'h:mm a') };
}

/** Manage > Crew > one person. days = how far back the clock-ins go (30–365). */
function getCrewPerson(tok, key, days) {
  const me = crActor_(tok);
  const p = crFind_(key);
  if (!p) return { missing: true, message: 'That person isn’t on the roster or in Accounts any more.' };
  const n = Math.max(30, Math.min(365, Number(days) || 90));
  const from = dateKey_(addDays_(new Date(), -n));
  const list = crAttendance_(from)[p.name] || [];
  let recs = [];
  try { recs = crRows_().filter(function (r) { return r.status === 'Active' && r.person === p.name; }); } catch (e) { recs = []; }
  const excuses = {};
  recs.filter(function (r) { return r.kind === 'Excuse' && r.attDate; }).forEach(function (r) { if (!excuses[r.attDate]) excuses[r.attDate] = crPublic_(r); });
  const a = p.acct;
  let acct = null;
  if (a) {
    const nt = a.notify || {};
    acct = { id: a.id, role: a.role, status: a.status, phone: fmtPhone_(a.phone), email: a.email, source: a.source, hb: !!a.hbId,
      pinSet: !!PropertiesService.getScriptProperties().getProperty('PINH:' + a.id), pin: a.pin, last: a.last ? fmtWhen_(new Date(a.last)) : '',
      mgr: isOffice_(a.role),
      notify: { schedTexts: nt.schedTexts !== false, codeBy: nt.codeBy === 'email' ? 'email' : 'text', pushRunbacks: nt.pushRunbacks !== false, pushSteps: nt.pushSteps !== false } };
  }
  return {
    key: p.key, name: p.name, team: p.team, active: p.active, onRoster: p.onRoster, role: a ? a.role : 'Crew', acct: acct, canEdit: crCanEdit_(me, a),
    days: n, att: crSum_(list), start: crStartInfo_(p.name), clockIns: list.filter(function (x) { return x.status !== ATT_STATUS.WAITING || x.clockIn; }).map(function (x) {
      return { dateKey: x.dateKey, label: niceDate_(x.dateKey), expected: x.expected, clockIn: x.clockIn, late: x.late, status: x.status, excused: x.excused,
        note: x.note, canExcuse: crBad_(x.status) || x.excused, counts: attCounts_(x.status), record: excuses[x.dateKey] || null };
    }),
    records: recs.map(crPublic_), kinds: CR_KINDS, levels: CR_LEVELS, reasons: CR_REASONS,
  };
}

/* ---------- Start times from Manage > Crew: their regular time, or the time they were due on one day ---------- */
/** { def, regular: [{ days, dows, time }], days: { 'yyyy-mm-dd': '8:15 AM' } } for one person. */
function crStartInfo_(name) {
  const out = { def: minLabel_(parseClockMin_(CONFIG.DEFAULT_START_TIME)) || String(CONFIG.DEFAULT_START_TIME), regular: [], days: {} };
  try {
    stRows_().forEach(function (r) {
      if (r.person !== name || r.min == null) return;
      if (r.dateKey) out.days[r.dateKey] = r.time;
      else if (r.every || r.dows) out.regular.push({ days: stDaysLabel_(r), dows: r.every ? [0, 1, 2, 3, 4, 5, 6] : r.dows, time: r.time });
    });
  } catch (e) { /* no Start Times tab yet */ }
  return out;
}
/**
 * p = { key, kind: 'regular' | 'default' | 'day' | 'dayClear', time, dows, dateKey, days }
 * regular: replaces their regular time(s) with one (from today on). default: back to the default time.
 * day: the time they were due on one date (past or future); that day's clock-in is re-scored right away, and if
 * they had no clock-in that day it's recorded as missed. dayClear: that date goes back to their regular time.
 */
function crewSetStart(tok, p) {
  const me = crActor_(tok);
  p = p || {};
  const person = crFind_(p.key);
  if (!person || !person.onRoster) return { ok: false, message: 'Start times are for people on the Crew Roster.' };
  if (person.acct ? !crCanEdit_(me, person.acct) : rankOf_(me.role) < 3) return { ok: false, message: 'You can’t change ' + person.name.split(' ')[0] + '’s start time.' };
  const name = person.name, today = dateKey_(new Date());
  const kind = String(p.kind || '');
  const dk = String(p.dateKey || '');
  if ((kind === 'day' || kind === 'dayClear') && !/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false, message: 'Pick a day.' };
  let msg = '', what = '', from = today;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = stSheet_();
    if (kind === 'regular' || kind === 'default') {
      stRows_().filter(function (r) { return r.person === name && !r.dateKey && (r.every || r.dows); }).sort(function (a, b) { return b.row - a.row; })
        .forEach(function (r) { sh.deleteRow(r.row); });
      if (kind === 'regular') {
        const r = stApply_({ kind: 'regular', person: name, dows: p.dows, time: p.time, note: 'Set in Manage › Crew by ' + me.name });
        if (!r.ok) return r;
        msg = r.message; what = r.what;
      } else { msg = name.split(' ')[0] + ' is back to the default start time.'; what = name + ': back to the default'; }
    } else if (kind === 'day') {
      const r = stApply_({ kind: 'day', person: name, date: dk, time: p.time, note: 'Set in Manage › Crew by ' + me.name });
      if (!r.ok) return r;
      msg = name.split(' ')[0] + ' was due at ' + r.time + ' on ' + niceDate_(dk) + '.'; what = r.what; from = dk;
    } else if (kind === 'dayClear') {
      stRows_().filter(function (r) { return r.person === name && r.dateKey === dk; }).sort(function (a, b) { return b.row - a.row; }).forEach(function (r) { sh.deleteRow(r.row); });
      msg = niceDate_(dk) + ' is back to ' + name.split(' ')[0] + '’s regular start time.'; what = name + ': ' + niceDate_(dk) + ' back to regular'; from = dk;
    } else return { ok: false, message: 'Nothing to change.' };
    // A past day they were due but never clocked in: put it on the record as missed so it's scored.
    if (kind === 'day' && dk < today && !(crAttendance_(dk)[name] || []).some(function (x) { return x.dateKey === dk; })) {
      const exp = minLabel_(parseClockMin_(p.time));
      attendanceSheet_().appendRow([keyToDate_(mondayKey_(dk)), keyToDate_(dk), name, '', exp, '', '', ATT_STATUS.MISSED, false, 'No clock-in; start time set in Manage › Crew by ' + me.name, new Date()]);
      msg += ' No clock-in that day, so it counts as missed. Excuse it if they were off.';
    }
  } finally { lock.releaseLock(); }
  let res = { changed: 0 };
  if (from <= today) { try { res = rescoreAttendance_(from); } catch (e) { /* the nightly re-check catches it */ } }
  stAfterChange_(what + ' (Manage › Crew, by ' + me.name + ')');
  try { CacheService.getScriptCache().remove('prof1_' + name.toLowerCase().replace(/[^a-z0-9]/g, '_').slice(0, 60)); } catch (e) { /* fine */ }
  if (res.changed) msg += (/[.]$/.test(msg) ? '' : '.') + ' Score updated.';
  return { ok: true, message: msg, person: getCrewPerson(tok, p.key, p.days) };
}

/* ---------- Clock-ins: excuse or take it back ---------- */
/** p = { key, dateKey, reason, note, file, undo } */
function excuseClockIn(tok, p) {
  const me = crActor_(tok);
  p = p || {};
  const person = crFind_(p.key);
  if (!person) return { ok: false, message: 'That person isn’t on the roster any more.' };
  const dk = String(p.dateKey || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return { ok: false, message: 'Pick a day.' };
  const reason = CR_REASONS.indexOf(String(p.reason || '')) !== -1 ? String(p.reason) : '';
  if (!p.undo && !reason) return { ok: false, message: 'Pick why it’s excused.' };
  if (!p.undo && reason === 'Other' && !String(p.note || '').trim()) return { ok: false, message: 'Write a short note on why.' };
  let file = null;
  if (!p.undo && p.file) { try { file = crSaveFile_(person.name, 'Excuse', p.file); } catch (e) { return { ok: false, message: String(e.message || e) }; } }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = (crAttendance_(dk)[person.name] || []).filter(function (x) { return x.dateKey === dk; })[0];
    if (!row) return { ok: false, message: 'That clock-in isn’t in the Attendance tab any more.' };
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ATTENDANCE_TAB);
    sh.getRange(row.row, 9, 1, 2).setValues([[!p.undo, p.undo ? '' : 'Excused by ' + me.name + ' (details in Manage > Crew)']]);
    if (p.undo) {
      const csh = crSheet_();
      crRows_().filter(function (r) { return r.status === 'Active' && r.kind === 'Excuse' && r.person === person.name && r.attDate === dk; }).forEach(function (r) {
        csh.getRange(r.row, CR_HEADERS.indexOf('Status') + 1, 1, 3).setValues([['Removed', me.name, new Date()]]);
      });
    } else {
      crAppend_({ person: person.name, acct: person.acct ? person.acct.id : '', kind: 'Excuse', dateKey: dk, title: reason, details: String(p.note || '').trim(), attDate: dk, file: file, by: me.name });
    }
  } finally { lock.releaseLock(); }
  markScoresDirty_();
  try { CacheService.getScriptCache().remove('prof1_' + person.name.toLowerCase().replace(/[^a-z0-9]/g, '_').slice(0, 60)); } catch (e) { /* fine */ }
  try { mgrLog_(p.undo ? 'Clock-in excuse removed' : 'Clock-in excused', dk, '', person.name, 'by ' + me.name); } catch (e) { /* fine */ }
  return { ok: true, message: p.undo ? 'No longer excused. It counts again.' : 'Excused. It no longer counts against ' + person.name.split(' ')[0] + '’s score.', person: getCrewPerson(tok, p.key, p.days) };
}

/* ---------- Write-ups, notes and documents ---------- */
/** p = { key, kind, dateKey, level, title, details, file } */
function addCrewRecord(tok, p) {
  const me = crActor_(tok);
  p = p || {};
  const person = crFind_(p.key);
  if (!person) return { ok: false, message: 'That person isn’t on the roster any more.' };
  const kind = ['Write-up', 'Note', 'Document'].indexOf(String(p.kind)) !== -1 ? String(p.kind) : '';
  if (!kind) return { ok: false, message: 'Pick what you’re adding.' };
  const dk = /^\d{4}-\d{2}-\d{2}$/.test(String(p.dateKey || '')) ? String(p.dateKey) : dateKey_(new Date());
  if (dk > dateKey_(new Date())) return { ok: false, message: 'The date can’t be in the future.' };
  const title = String(p.title || '').trim(), details = String(p.details || '').trim();
  const level = kind === 'Write-up' ? (CR_LEVELS.indexOf(String(p.level)) !== -1 ? String(p.level) : '') : '';
  if (kind === 'Write-up' && !level) return { ok: false, message: 'Pick the level of the write-up.' };
  if (kind === 'Write-up' && !details) return { ok: false, message: 'Write what happened.' };
  if (kind === 'Note' && !details) return { ok: false, message: 'Write the note.' };
  if (kind === 'Document' && !p.file) return { ok: false, message: 'Attach the document.' };
  let file = null;
  try { file = crSaveFile_(person.name, kind, p.file); } catch (e) { return { ok: false, message: String(e.message || e) }; }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    crAppend_({ person: person.name, acct: person.acct ? person.acct.id : '', kind: kind, dateKey: dk, level: level, title: title || (kind === 'Document' && file ? file.name.replace(/^\S+ \S+ - /, '').replace(/\.[^.]+$/, '') : ''), details: details, file: file, by: me.name });
  } finally { lock.releaseLock(); }
  try { mgrLog_(kind + ' added', dk, '', person.name, (level ? level + ', ' : '') + 'by ' + me.name); } catch (e) { /* fine */ }
  return { ok: true, message: kind === 'Write-up' ? 'Write-up saved.' : kind + ' saved.', person: getCrewPerson(tok, p.key, p.days) };
}
/** Takes a record off the profile (kept in the private spreadsheet, marked Removed). */
function removeCrewRecord(tok, key, id, days) {
  const me = crActor_(tok);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let r;
  try {
    r = crRows_().filter(function (x) { return x.id === String(id || '') && x.status === 'Active'; })[0];
    if (!r) return { ok: false, message: 'That was already removed.' };
    if (r.kind === 'Excuse' && r.attDate) return { ok: false, message: 'Take the excuse back from the clock-in instead.' };
    crSheet_().getRange(r.row, CR_HEADERS.indexOf('Status') + 1, 1, 3).setValues([['Removed', me.name, new Date()]]);
  } finally { lock.releaseLock(); }
  try { mgrLog_(r.kind + ' removed', r.dateKey, '', r.person, 'by ' + me.name); } catch (e) { /* fine */ }
  return { ok: true, message: 'Removed from the profile. It stays in the private records sheet marked Removed.', person: getCrewPerson(tok, key, days) };
}
/** The attached file, for a manager to look at: { name, type, b64 }. Never a share link. */
function getCrewFile(tok, id) {
  const me = crActor_(tok);
  const r = crRows_().filter(function (x) { return x.id === String(id || '') && x.status === 'Active' && x.fileId; })[0];
  if (!r) return { ok: false, message: 'That file was removed.' };
  let blob;
  try { blob = DriveApp.getFileById(r.fileId).getBlob(); } catch (e) { return { ok: false, message: 'That file couldn’t be found in Drive.' }; }
  try { mgrLog_('Opened ' + r.kind.toLowerCase() + ' file', r.dateKey, '', r.person, 'by ' + me.name); } catch (e) { /* fine */ }
  return { ok: true, name: r.fileName, type: r.fileType || blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) };
}

/* ---------- Their account: phone, email, notifications, PIN ---------- */
function crAcct_(tok, id) {
  const me = crActor_(tok);
  const a = acctById_(String(id || ''));
  if (!a) throw new Error('That account no longer exists.');
  if (!crCanEdit_(me, a)) throw new Error(me.acct && me.acct.id === a.id ? 'Change your own in Settings.' : 'Only the Owner can change a ' + a.role.toLowerCase() + '’s account.');
  return { me: me, a: a };
}
/** changes = { phone, email, notify: { schedTexts, codeBy, pushRunbacks, pushSteps } } */
function saveCrewAccount(tok, key, id, changes, days) {
  const x = crAcct_(tok, id), a = x.a, me = x.me;
  changes = changes || {};
  const f = {}, notes = [];
  if (changes.phone != null && normPhone_(changes.phone) !== a.phone) {
    const ph = normPhone_(changes.phone);
    if (String(changes.phone).trim() && !ph) return { ok: false, field: 'phone', message: 'Type a 10-digit phone number.' };
    if (ph && readAccounts_().some(function (o) { return o.id !== a.id && o.phone === ph && o.status !== 'Disabled'; })) return { ok: false, field: 'phone', message: 'Another account already uses that phone number.' };
    f['Phone'] = ph ? "'" + fmtPhone_(ph) : ''; notes.push(ph ? 'phone set' : 'phone removed');
  }
  if (changes.email != null && String(changes.email).trim().toLowerCase() !== a.email) {
    const em = String(changes.email).trim().toLowerCase();
    if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) return { ok: false, field: 'email', message: 'That email doesn’t look right.' };
    if (!em && isOffice_(a.role)) return { ok: false, field: 'email', message: 'Managers and owners sign in with their email, so it can’t be blank.' };
    if (em && readAccounts_().some(function (o) { return o.id !== a.id && o.email === em; })) return { ok: false, field: 'email', message: 'Another account already uses that email.' };
    f['Email (managers & owners)'] = em; notes.push('email set');
  }
  if (changes.notify && typeof changes.notify === 'object') {
    const n = Object.assign({}, a.notify || {});
    ['schedTexts', 'pushRunbacks', 'pushSteps'].forEach(function (k) { if (typeof changes.notify[k] === 'boolean') n[k] = changes.notify[k]; });
    if (changes.notify.codeBy === 'email' || changes.notify.codeBy === 'text') n.codeBy = changes.notify.codeBy;
    const txt = notifyText_(n);
    if (txt !== notifyText_(a.notify || {})) { f['Notifications'] = txt; notes.push('notifications'); }
  }
  if (!notes.length) return { ok: true, message: 'Nothing changed.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { patchAccount_(a.id, f); } finally { lock.releaseLock(); }
  try { mgrLog_('Account changed (Crew)', '', '', a.name, notes.join('; ') + ' (by ' + me.name + ')'); } catch (e) { /* fine */ }
  return { ok: true, message: 'Saved.', person: getCrewPerson(tok, key, days) };
}
/** what = 'new' (a PIN shown once) | 'reset' (they make one next time) | 'signout' (every phone) */
function crewPinAction(tok, key, id, what, days) {
  const x = crAcct_(tok, id), a = x.a, me = x.me;
  if (a.status === 'Disabled') return { ok: false, message: 'This account is turned off. The Owner can turn it back on in Accounts and sign-in.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let pin = '', msg = '';
  try {
    if (what === 'new') {
      pin = newPin_();
      PropertiesService.getScriptProperties().setProperty('PINH:' + a.id, acctPinHash_(a.id, pin));
      const f = { 'PIN': 'Set ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy'), 'Session': a.session + 1 };
      if (a.status === 'Needs PIN') f['Status'] = 'Active';
      patchAccount_(a.id, f);
      mgrLog_('New PIN created (Crew)', '', '', a.name, 'by ' + me.name);
    } else if (what === 'reset') {
      const mgr = isOffice_(a.role);
      PropertiesService.getScriptProperties().deleteProperty('PINH:' + a.id);
      patchAccount_(a.id, { 'Status': mgr ? 'Active' : 'Needs PIN', 'PIN': 'Not set', 'Session': a.session + 1 });
      mgrLog_('PIN cleared (Crew)', '', '', a.name, 'by ' + me.name);
      msg = a.name.split(' ')[0] + (mgr ? ' will sign in with a code, then make a new PIN.' : ' will make a new PIN next time they open the app.');
    } else if (what === 'signout') {
      patchAccount_(a.id, { 'Session': a.session + 1 });
      mgrLog_('Signed out everywhere (Crew)', '', '', a.name, 'by ' + me.name);
      msg = a.name + ' is signed out on every phone.';
    } else return { ok: false, message: 'Unknown action.' };
  } finally { lock.releaseLock(); }
  return { ok: true, pin: pin, name: a.name, message: msg, person: getCrewPerson(tok, key, days) };
}
