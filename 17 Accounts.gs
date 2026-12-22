/* ============================== Accounts ============================== */
/*
 * Everyone signs in to the app as themselves.
 *   - Crew and Leads: pick their name, then type a personal 6-digit PIN (never stored readable). The first time,
 *     they make the PIN themselves: pick their name, prove they're crew with the shared crew PIN (the phone fills
 *     it in if it was already signed in), and choose 6 digits. The owner can still make one for them.
 *   - Managers and Owners: type their Tentwell email and get a one-time code by email (the Google mailbox is the proof).
 * Accounts are created and removed automatically from Homebase (or the Crew Roster tab when Homebase isn't
 * connected): a new hire gets an account, someone archived in Homebase loses access the next morning.
 *
 * Roles (each includes everything below it):
 *   Crew     reports, time sheets, calendar, scores
 *   Lead     + fix reports and times for trucks they were on (today and yesterday)
 *   Manager  + dashboard (no money), review, fix any report, switch trucks, score corrections
 *   Owner    + sales and payments, and managing accounts
 *
 * The "Accounts" tab is the list (one row per person). PIN fingerprints live in private Script Properties.
 * Nothing changes for phones until Settings > "Accounts: everyone signs in personally" is set to Yes.
 */
const ACCOUNTS_TAB = 'Accounts';
const ACCT_HEADERS = ['Account ID', 'Name', 'Role', 'Status', 'Sign-in', 'Email (managers & owners)', 'Homebase ID', 'Source', 'PIN', 'Last sign-in', 'Created', 'Updated', 'Session', 'Notes', 'Phone', 'Notifications'];
const ROLES = ['Crew', 'Lead', 'Supervisor', 'Sales Lead', 'Sales Manager', 'Manager', 'Owner'];
// Sales Lead and Sales Manager are office positions: they sign in with their email like managers, but sit below
// Manager, so they can't verify truck loads or manage crew. What each can open: 32 Access.gs.
const ROLE_RANK = { Crew: 1, Lead: 2, Supervisor: 2.5, 'Sales Lead': 2.6, 'Sales Manager': 2.8, Manager: 3, Owner: 4 };
const SALES_ROLES = ['Sales Lead', 'Sales Manager'];
/** Office positions sign in with an email code (managers, owners and sales); crew and leads use a PIN. */
function isOffice_(role) { return rankOf_(role) >= 3 || SALES_ROLES.indexOf(role) !== -1; }
/** Loose name match for sales leads ("Pat Morgan" = "pat  morgan"). */
function sameName_(a, b) { const n = function (x) { return String(x || '').toLowerCase().replace(/[^a-z ]/g, '').replace(/\s+/g, ' ').trim(); }; return !!n(a) && n(a) === n(b); }
const ACCT_STATUSES = ['Active', 'Needs PIN', 'Disabled'];
let ACCT_MEMO = null;
let CURRENT_ACCT_ = null;
function colIndex_(sh) { const o = {}; sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach(function (h, i) { if (h) o[String(h).trim()] = i; }); return o; }

function accountsOn_() { return CONFIG.ACCOUNTS_REQUIRED === true || /^(y|yes|true|on)$/i.test(String(CONFIG.ACCOUNTS_REQUIRED || '')); }
function rankOf_(role) { return ROLE_RANK[role] || 0; }

function acctSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ACCOUNTS_TAB);
  if (!sh) {
    sh = ss.insertSheet(ACCOUNTS_TAB);
    sh.getRange(1, 1, 1, ACCT_HEADERS.length).setValues([ACCT_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('G:G').setNumberFormat('@');
    try {
      sh.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build());
      sh.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ACCT_STATUSES, true).build());
    } catch (e) { /* plain cells are fine */ }
    sh.setColumnWidth(2, 180); sh.setColumnWidth(6, 220); sh.setColumnWidth(14, 280);
  } else ensureHeaders_(sh, ACCT_HEADERS);
  return sh;
}

/** All accounts as objects (cached 10 minutes; every change clears it). */
function readAccounts_() {
  if (ACCT_MEMO) return ACCT_MEMO;
  const cache = CacheService.getScriptCache();
  const hit = cache.get('accounts');
  if (hit) { try { return (ACCT_MEMO = JSON.parse(hit)); } catch (e) { /* re-read */ } }
  const sh = SpreadsheetApp.getActive().getSheetByName(ACCOUNTS_TAB);
  const list = [];
  if (sh && sh.getLastRow() > 1) {
    const H = colIndex_(sh);
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(function (r, i) {
      const id = String(r[H['Account ID']] || '').trim();
      if (!id) return;
      const at = r[H['Last sign-in']];
      list.push({
        row: i + 2, id: id, name: String(r[H['Name']] || '').trim(), role: ROLE_RANK[String(r[H['Role']]).trim()] ? String(r[H['Role']]).trim() : 'Crew',
        status: String(r[H['Status']] || '').trim() || 'Needs PIN', email: String(r[H['Email (managers & owners)']] || '').trim().toLowerCase(),
        hbId: String(r[H['Homebase ID']] || '').trim(), source: String(r[H['Source']] || '').trim(), pin: String(r[H['PIN']] || '').trim(),
        last: at instanceof Date ? at.getTime() : 0, session: Number(r[H['Session']]) || 0, notes: String(r[H['Notes']] || ''),
        phone: H['Phone'] != null ? normPhone_(r[H['Phone']]) : '',
        notify: H['Notifications'] != null ? parseNotify_(r[H['Notifications']]) : {},
      });
    });
  }
  try { cache.put('accounts', JSON.stringify(list), 600); } catch (e) { /* fine */ }
  return (ACCT_MEMO = list);
}
/** A US phone number as 10 digits ('' when it isn't one). Accepts (555) 555-0123, 555.555.0123, +1 555 555 0123… */
function normPhone_(s) {
  let d = String(s == null ? '' : s).replace(/\D/g, '');
  if (d.length === 11 && d.charAt(0) === '1') d = d.slice(1);
  return d.length === 10 ? d : '';
}
function fmtPhone_(d) { return d ? '(' + d.slice(0, 3) + ') ' + d.slice(3, 6) + '-' + d.slice(6) : ''; }
function forgetAccounts_() { ACCT_MEMO = null; try { CacheService.getScriptCache().removeAll(['accounts', 'signNames']); } catch (e) { /* fine */ } }
function acctById_(id) { return readAccounts_().filter(function (a) { return a.id === id; })[0] || null; }

/** Writes the given fields onto one account row (call inside the script lock). */
function patchAccount_(id, fields) {
  const sh = acctSheet_();
  const H = colIndex_(sh);
  const a = acctById_(id);
  if (!a) throw new Error('No account ' + id);
  const row = sh.getRange(a.row, 1, 1, sh.getLastColumn());
  const vals = row.getValues()[0];
  Object.keys(fields).forEach(function (h) { if (H[h] != null) vals[H[h]] = fields[h]; });
  vals[H['Updated']] = new Date();
  row.setValues([vals]);
  forgetAccounts_();
  if (fields['Status'] != null && String(fields['Status']) !== a.status && (fields['Status'] === 'Disabled' || a.status === 'Disabled')) peopleChanged_();
}
function appendAccount_(o) {
  const sh = acctSheet_();
  const H = colIndex_(sh);
  const vals = new Array(sh.getLastColumn()).fill('');
  const set = function (h, v) { if (H[h] != null) vals[H[h]] = v; };
  set('Account ID', o.id); set('Name', o.name); set('Role', o.role || 'Crew'); set('Status', o.status || 'Needs PIN');
  set('Sign-in', isOffice_(o.role) ? 'Email code' : 'PIN'); set('Email (managers & owners)', o.email || '');
  set('Homebase ID', o.hbId || ''); set('Source', o.source || 'Manual'); set('PIN', 'Not set');
  set('Created', new Date()); set('Updated', new Date()); set('Session', 1); set('Notes', o.notes || '');
  set('Phone', o.phone ? "'" + fmtPhone_(o.phone) : '');
  sh.appendRow(vals);
  forgetAccounts_();
}

/* ---------- PINs and sign-in tokens ---------- */
function pinPepper_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('PIN_PEPPER');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('PIN_PEPPER', s); }
  return s;
}
function acctPinHash_(id, pin) {
  return Utilities.computeHmacSha256Signature(id + '|' + String(pin), pinPepper_())
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
/** A fresh random 6-digit PIN that isn't an easy pattern. */
function newPin_() {
  for (;;) {
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
    const n = bytes.slice(0, 4).reduce(function (x, b) { return x * 256 + ((b + 256) % 256); }, 0) % 1000000;
    const pin = String(n).padStart(6, '0');
    if (/^(\d)\1+$/.test(pin) || '0123456789012345'.indexOf(pin) !== -1 || '9876543210987654'.indexOf(pin) !== -1) continue;
    return pin;
  }
}
/**
 * Sign-in token: role and session number are inside, so a role change, PIN reset or disable ends old sign-ins.
 * Normally crew and leads are signed in until 4 AM, managers and owners for 30 days. "Keep me signed in on this
 * phone" (keep) makes it 30 days for crew and leads, 90 for managers and owners, and the phone renews it while in use.
 */
const KEEP_DAYS_CREW = 30, KEEP_DAYS_MGR = 90;
function makeAcctToken_(a, keep) {
  const now = new Date();
  const days = keep ? (isOffice_(a.role) ? KEEP_DAYS_MGR : KEEP_DAYS_CREW) : isOffice_(a.role) ? 30 : 0;
  const exp = days ? now.getTime() + days * 86400000
    : new Date(now.getFullYear(), now.getMonth(), now.getDate() + (now.getHours() < 4 ? 0 : 1), 4, 0, 0).getTime();
  const o = { i: a.id, s: a.session, e: exp };
  if (keep) o.k = 1;
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(o), Utilities.Charset.UTF_8);
  return 'A.' + body + '.' + sign_(body);
}
/** True when this sign-in was made with "Keep me signed in". */
function tokenKeep_(tok) {
  const parts = String(tok || '').split('.');
  if (parts.length !== 3 || parts[0] !== 'A' || sign_(parts[1]) !== parts[2]) return false;
  try { return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[1])).getDataAsString()).k === 1; } catch (e) { return false; }
}
/** Phone, in the background while the app is used: a fresh "keep me signed in" sign-in, so it never runs out. */
function renewSignIn(tok) {
  const a = acctFromToken_(tok);
  if (!a || !tokenKeep_(tok)) return { ok: false };
  return { ok: true, token: makeAcctToken_(a, true) };
}
/** The signed-in account for a token, or null (bad signature, expired, disabled, or signed out everywhere). */
function acctFromToken_(tok) {
  const a = tokAccount_(tok);
  if (!a && String(tok || '').indexOf('A.') === 0) logTokenRefused_(tok);
  return a;
}
function tokAccount_(tok) {
  TOK_WHY_ = '';
  const parts = String(tok || '').split('.');
  if (parts.length !== 3 || parts[0] !== 'A' || sign_(parts[1]) !== parts[2]) { TOK_WHY_ = 'token signature doesn’t match'; return null; }
  let o;
  try { o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[1])).getDataAsString()); } catch (e) { TOK_WHY_ = 'token unreadable'; return null; }
  if (!o || !(o.e > Date.now())) { TOK_WHY_ = 'expired ' + (o && o.e ? Utilities.formatDate(new Date(o.e), tz_(), 'M/d h:mm a') : '?') + (o && o.k ? ' (kept)' : ' (not kept)'); return null; }
  const a = acctById_(o.i);
  if (!a) { TOK_WHY_ = 'no account ' + o.i; return null; }
  if (a.status !== 'Active') { TOK_WHY_ = a.name + ': account status ' + a.status; return null; }
  if (a.session !== o.s) { TOK_WHY_ = a.name + ': signed out everywhere (session ' + o.s + ' → ' + a.session + ')' + (o.k ? ' (kept)' : ''); return null; }
  return a;
}
let TOK_WHY_ = '';
/** Writes why a sign-in was refused to the App Errors tab (once per token), so lost sign-ins can be tracked down. */
function logTokenRefused_(tok) {
  try {
    const key = 'tokNo:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(tok))).slice(0, 22);
    const cache = CacheService.getScriptCache();
    if (cache.get(key)) return;
    cache.put(key, '1', 21600);
    logClientError('', { kind: 'signin-server', msg: 'Sign-in refused: ' + (TOK_WHY_ || 'unknown'), device: 'server', who: '', view: '', at: Date.now() });
  } catch (e) { /* never block on this */ }
}

/* ---------- Permissions ---------- */
/** Throws unless the token's account has at least this role. Returns the account. */
function requireRole_(tok, role) {
  const a = acctFromToken_(tok);
  if (!a) throw new Error(accountsOn_() ? 'PIN' : 'MANAGER');
  if (rankOf_(a.role) < rankOf_(role)) throw new Error('MANAGER');
  CURRENT_ACCT_ = a;
  CURRENT_USER_ = a.name;
  return a;
}
/** Leads may fix reports only for trucks they were on, today or yesterday. */
function leadCanFix_(a, dk, vehicle, key) {
  const today = dateKey_(new Date());
  if (!dk || dk > today || dk < dateKey_(addDays_(new Date(), -1))) return false;
  const day = readSchedule_(dk)[dk];
  if (!day) return false;
  const roster = readRoster_();
  return day.vehicles.some(function (v) {
    if (!parseCrew_(v.crewText, roster).members.some(function (m) { return m.name === a.name; })) return false;
    if (v.vehicle === vehicle) return true;
    // A decor lead can update the truck's report for a job the two teams share.
    return !!key && v.jobs.some(function (j) { return j.shareKey === key; });
  });
}
/** Manager-level check used by the fix tools. With accounts on, Leads pass for their own trucks. */
function requireFix_(mpin, dk, vehicle, key) {
  if (!accountsOn_() || String(mpin || '').indexOf('A.') !== 0) { checkManager_(mpin); return; }
  const a = requireRole_(mpin, 'Lead');
  if (canRole_(a.role, 'fixall')) return;
  if (!canRole_(a.role, 'fixown')) throw new Error('MANAGER');
  if (!leadCanFix_(a, dk, vehicle, key)) throw new Error('Leads can only fix reports for trucks they were on, today or yesterday.');
}
function requireFixKey_(mpin, key) {
  const p = String(key || '').split('|');
  requireFix_(mpin, p[0], p.slice(2).join('|'), String(key || ''));
}
/** For a Lead: the trucks they were on that day (used to filter the Fix screen). */
function leadTrucks_(mpin, dk) {
  if (!accountsOn_() || String(mpin || '').indexOf('A.') !== 0) return null;
  const a = acctFromToken_(mpin);
  if (!a || canRole_(a.role, 'fixall')) return null;
  const day = readSchedule_(dk)[dk];
  if (!day) return [];
  const roster = readRoster_();
  return day.vehicles.filter(function (v) { return parseCrew_(v.crewText, roster).members.some(function (m) { return m.name === a.name; }); })
    .map(function (v) { return v.vehicle; });
}

/* ---------- Sign-in endpoints (phones) ---------- */
/** Names on the sign-in screen: active accounts with a PIN, shown as "Alex S.". */
function getSignInNames() {
  if (!accountsOn_()) return [];
  const cache = CacheService.getScriptCache();
  const hit = cache.get('signNames');
  if (hit) return JSON.parse(hit);
  const out = readAccounts_().filter(function (a) { return (a.status === 'Active' || a.status === 'Needs PIN') && !isOffice_(a.role); })
    .map(function (a) { const p = a.name.split(/\s+/); const o = { id: a.id, label: p[0] + (p.length > 1 ? ' ' + p[p.length - 1].charAt(0) + '.' : '') }; if (a.status === 'Needs PIN') o.setup = true; return o; })
    .sort(function (x, y) { return x.label.localeCompare(y.label); });
  cache.put('signNames', JSON.stringify(out), 600);
  return out;
}

function signInResult_(a, keep) {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try { patchAccount_(a.id, { 'Last sign-in': new Date() }); } catch (e) { /* not critical */ } finally { lock.releaseLock(); }
  }
  const hasPin = !!PropertiesService.getScriptProperties().getProperty('PINH:' + a.id);
  return { ok: true, token: makeAcctToken_(a, !!keep), name: a.name, role: a.role, push: pushInfo_(a), needPin: !hasPin, keep: !!keep };
}

/** Crew and Leads: name + PIN. Five wrong tries locks that person for 15 minutes (and the phone after ten). */
function signInWithPin(id, pin, device, keep) {
  const cache = CacheService.getScriptCache();
  const ak = 'pinfail:' + String(id).slice(0, 60);
  const dk = 'pinfailDev:' + String(device || 'x').slice(0, 40);
  const af = Number(cache.get(ak) || 0), df = Number(cache.get(dk) || 0);
  if (af >= 5 || df >= 10) return { ok: false, message: 'Too many wrong PINs. Wait 15 minutes, or ask the office for a new PIN.' };
  const a = acctById_(String(id));
  pin = String(pin || '').replace(/\D/g, '');
  const stored = a ? PropertiesService.getScriptProperties().getProperty('PINH:' + a.id) : '';
  if (a && a.status === 'Active' && stored && pin.length === 6 && acctPinHash_(a.id, pin) === stored) {
    cache.removeAll([ak]);
    return signInResult_(a, keep);
  }
  cache.put(ak, String(af + 1), 900);
  cache.put(dk, String(df + 1), 900);
  if (af + 1 >= 5) { try { mgrLog_('Account locked for 15 min (5 wrong PINs)', '', '', a ? a.name : String(id), 'Phone ' + String(device || '').slice(0, 12)); } catch (e) { /* fine */ } }
  if (a && a.status === 'Needs PIN') return { ok: false, message: 'You don’t have a PIN yet. Go back and tap your name to make one.' };
  if (a && a.status === 'Disabled') return { ok: false, message: 'This account is turned off. Ask the office.' };
  const left = 5 - af - 1;
  return { ok: false, message: 'That PIN didn’t match.' + (left <= 2 ? ' ' + Math.max(left, 0) + (left === 1 ? ' try' : ' tries') + ' left before a 15-minute lock.' : '') };
}

/**
 * Step one of signing in: everyone types their phone number. Crew and Leads then type (or make) their PIN;
 * Managers and Owners get a code emailed to the address on their account. Lookups are limited per phone.
 */
function findAccountByPhone(phone, device) {
  if (!accountsOn_()) return { ok: false, message: 'Personal sign-in isn’t on yet. Use the crew PIN for now.' };
  const cache = CacheService.getScriptCache();
  const dk = 'phoneTry:' + String(device || 'x').slice(0, 40);
  const n = Number(cache.get(dk) || 0);
  if (n >= 12) return { ok: false, message: 'Too many tries on this phone. Wait 15 minutes, or ask the office.' };
  const ph = normPhone_(phone);
  if (!ph) return { ok: false, message: 'Type your 10-digit phone number.' };
  cache.put(dk, String(n + 1), 900);
  const hits = readAccounts_().filter(function (a) { return a.phone === ph && a.status !== 'Disabled'; });
  if (!hits.length) {
    const off = readAccounts_().some(function (a) { return a.phone === ph; });
    return { ok: false, message: off ? 'This account is turned off. Ask the office.' : 'That number isn’t on file. Ask the office to add your phone number to your account, or pick your name below.' };
  }
  if (hits.length > 1) return { ok: false, message: 'That number is on more than one account. Ask the office to fix it.' };
  const a = hits[0];
  const p = a.name.split(/\s+/);
  const label = p[0] + (p.length > 1 ? ' ' + p[p.length - 1].charAt(0) + '.' : '');
  if (isOffice_(a.role)) {
    // Managers and owners with their own PIN type it like everyone else (a texted or emailed code is the backup).
    if (PropertiesService.getScriptProperties().getProperty('PINH:' + a.id)) return { ok: true, id: a.id, label: label, mgr: true };
    const r = sendPhoneCode_(a, ph);
    if (!r.ok) return r;
    return { ok: true, email: true, id: a.id, label: label, note: r.note };
  }
  return { ok: true, id: a.id, label: label, setup: a.status === 'Needs PIN' };
}
/** Managers and owners on the PIN screen: "Send me a code instead" (forgot the PIN). */
function sendMyCodeInstead(id, device) {
  const a = acctById_(String(id || ''));
  if (!a || a.status === 'Disabled' || !isOffice_(a.role) || !a.phone) return { ok: false, message: 'Ask the owner for a new PIN.' };
  const cache = CacheService.getScriptCache();
  const dk = 'codeInstead:' + String(device || 'x').slice(0, 40);
  const n = Number(cache.get(dk) || 0);
  if (n >= 5) return { ok: false, message: 'Too many tries on this phone. Wait 15 minutes.' };
  cache.put(dk, String(n + 1), 900);
  const r = sendPhoneCode_(a, a.phone);
  if (!r.ok) return r;
  return { ok: true, phone: a.phone, note: r.note };
}
/**
 * Managers and owners: a 6-digit code, texted to their phone through RingCentral (Settings > "Sign-in codes by text"),
 * or emailed when texting is off or doesn't go through. Up to 3 codes per phone every 15 minutes.
 */
function sendPhoneCode_(a, ph) {
  const cache = CacheService.getScriptCache();
  const rk = 'pcodeReq:' + ph;
  const n = Number(cache.get(rk) || 0);
  if (n >= 3) return { ok: false, message: 'Too many codes asked for. Wait 15 minutes.' };
  cache.put(rk, String(n + 1), 900);
  const code = newPin_();
  cache.put('pcode:' + ph, JSON.stringify({ h: acctPinHash_(a.id, code), id: a.id, tries: 0 }), 600);
  let smsErr = '';
  if (smsCodesOn_() && !(a.notify && a.notify.codeBy === 'email' && a.email)) {
    try {
      rcSendSms_(ph, 'Tentwell Crew App sign-in code: ' + code + '. It works for 10 minutes. If you didn’t ask for it, ignore this text.');
      return { ok: true, note: 'We texted a 6-digit code to ' + fmtPhone_(ph).replace(/^\(\d{3}\) \d{3}/, '(•••) •••') + '. It works for 10 minutes.' };
    } catch (e) { smsErr = String(e && e.message || e); console.error('Sign-in text failed: ' + smsErr); }
  }
  if (!a.email) return { ok: false, message: smsErr ? 'The text didn’t go through and there’s no email on your account. Ask the owner.' : 'There’s no email on your account for the sign-in code. Ask the owner to add one.' };
  MailApp.sendEmail({ to: a.email, subject: 'Tentwell Crew App sign-in code: ' + code, name: 'Tentwell Crew App',
    htmlBody: '<p>Your sign-in code for the Tentwell Crew App is:</p><p style="font-size:28px;font-weight:bold;letter-spacing:4px">' + code + '</p><p>It works for 10 minutes. If you didn’t ask for it, you can ignore this email.</p>' });
  const at = a.email.indexOf('@');
  return { ok: true, note: 'We emailed a 6-digit code to ' + a.email.charAt(0) + '•••' + a.email.slice(at) + '. It works for 10 minutes. Check spam if it isn’t there.' };
}
/** Managers and owners who started with their phone number: the texted or emailed code finishes the sign-in. */
function signInWithPhoneCode(phone, code, device, keep) {
  const ph = normPhone_(phone);
  code = String(code || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache();
  const raw = ph ? cache.get('pcode:' + ph) : null;
  if (!raw) return { ok: false, message: 'That code has expired. Tap Send a new code.' };
  const c = JSON.parse(raw);
  if (c.tries >= 5) { cache.remove('pcode:' + ph); return { ok: false, message: 'Too many wrong codes. Tap Send a new code.' }; }
  if (acctPinHash_(c.id, code) !== c.h) {
    c.tries++;
    cache.put('pcode:' + ph, JSON.stringify(c), 600);
    return { ok: false, message: 'That code didn’t match. Use the newest one.' };
  }
  cache.remove('pcode:' + ph);
  const a = acctById_(c.id);
  if (!a || a.status === 'Disabled' || !isOffice_(a.role)) return { ok: false, message: 'This account can’t sign in here. Ask the owner.' };
  if (a.status !== 'Active') { try { patchAccount_(a.id, { 'Status': 'Active' }); a.status = 'Active'; } catch (e) { /* signs in anyway */ } }
  return signInResult_(a, keep);
}
function smsCodesOn_() { return rcConnected_() && !(CONFIG.SMS_CODES === false || /^(n|no|false|off)$/i.test(String(CONFIG.SMS_CODES))); }

/** Easy-to-guess PINs are refused when someone makes their own. */
function weakPin_(pin) {
  return /^(\d)\1+$/.test(pin) || '0123456789012345'.indexOf(pin) !== -1 || '9876543210987654'.indexOf(pin) !== -1 ||
    /^(\d\d)\1\1$/.test(pin) || /^(\d\d\d)\1$/.test(pin);
}
/**
 * First sign-in for Crew and Leads without a PIN: they make their own. The shared crew PIN proves they're on the
 * team; an account can only be set up this way once (after that, only the owner can reset it).
 */
function createMyPin(id, crewPin, newPin, device, keep) {
  const cache = CacheService.getScriptCache();
  const dk = 'pinfailDev:' + String(device || 'x').slice(0, 40);
  const df = Number(cache.get(dk) || 0);
  if (df >= 10) return { ok: false, message: 'Too many wrong tries on this phone. Wait 15 minutes, or ask the office.' };
  if (!accountsOn_()) return { ok: false, message: 'Personal sign-in isn’t on yet. Use the crew PIN for now.' };
  if (!CONFIG.CREW_PIN || String(crewPin || '').trim() !== String(CONFIG.CREW_PIN)) {
    cache.put(dk, String(df + 1), 900);
    return { ok: false, field: 'crew', message: 'That crew PIN didn’t match. Ask your lead or the office for it.' };
  }
  newPin = String(newPin || '').replace(/\D/g, '');
  if (newPin.length !== 6) return { ok: false, field: 'new', message: 'Your PIN needs to be 6 digits.' };
  if (weakPin_(newPin)) return { ok: false, field: 'new', message: 'That PIN is too easy to guess. Pick 6 digits that aren’t a pattern.' };
  if (newPin === String(CONFIG.CREW_PIN) || newPin === String(CONFIG.MANAGER_PIN || '') || newPin === String(CONFIG.OWNER_PIN || '')) return { ok: false, field: 'new', message: 'Pick a PIN that isn’t the crew or manager PIN.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let a;
  try {
    forgetAccounts_();
    a = acctById_(String(id));
    if (!a || isOffice_(a.role)) return { ok: false, message: 'That account can’t be set up here. Ask the office.' };
    if (a.status === 'Disabled') return { ok: false, message: 'This account is turned off. Ask the office.' };
    if (a.status !== 'Needs PIN') return { ok: false, message: 'This account already has a PIN. If that wasn’t you, tell the office right away.' };
    PropertiesService.getScriptProperties().setProperty('PINH:' + a.id, acctPinHash_(a.id, newPin));
    patchAccount_(a.id, { 'Status': 'Active', 'PIN': 'Made by them ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy'), 'Session': a.session + 1 });
    forgetAccounts_();
    a = acctById_(a.id);
  } finally { lock.releaseLock(); }
  try { mgrLog_('Made their own PIN', '', '', a.name, 'Phone ' + String(device || '').slice(0, 12)); } catch (e) { /* fine */ }
  return signInResult_(a, keep);
}

/** Managers and Owners: emails a 6-digit code to their Tentwell address. Same answer whether or not the email exists. */
function requestEmailCode(email) {
  email = String(email || '').trim().toLowerCase();
  const generic = { ok: true, message: 'If that email belongs to a manager or owner, a 6-digit code is on its way. It works for 10 minutes.' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, message: 'Type your full email address.' };
  const cache = CacheService.getScriptCache();
  const rk = 'codeReq:' + email;
  const n = Number(cache.get(rk) || 0);
  if (n >= 3) return { ok: false, message: 'Too many codes asked for. Wait 15 minutes.' };
  cache.put(rk, String(n + 1), 900);
  const a = readAccounts_().filter(function (x) { return x.email === email && x.status !== 'Disabled' && isOffice_(x.role); })[0];
  if (!a) return generic;
  const code = newPin_();
  cache.put('code:' + email, JSON.stringify({ h: acctPinHash_(a.id, code), id: a.id, tries: 0 }), 600);
  MailApp.sendEmail({
    to: email,
    subject: 'Tentwell Crew App sign-in code: ' + code,
    htmlBody: '<p>Your sign-in code for the Tentwell Crew App is:</p><p style="font-size:28px;font-weight:bold;letter-spacing:4px">' + code + '</p>' +
      '<p>It works for 10 minutes. If you didn’t ask for it, you can ignore this email.</p>',
    name: 'Tentwell Crew App',
  });
  return generic;
}
function signInWithEmail(email, code, device, keep) {
  email = String(email || '').trim().toLowerCase();
  code = String(code || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('code:' + email);
  if (!raw) return { ok: false, message: 'That code has expired. Ask for a new one.' };
  const c = JSON.parse(raw);
  if (c.tries >= 5) { cache.remove('code:' + email); return { ok: false, message: 'Too many wrong codes. Ask for a new one.' }; }
  if (acctPinHash_(c.id, code) !== c.h) {
    c.tries++;
    cache.put('code:' + email, JSON.stringify(c), 600);
    return { ok: false, message: 'That code didn’t match. Check the newest email.' };
  }
  cache.remove('code:' + email);
  const a = acctById_(c.id);
  if (!a || a.status === 'Disabled' || !isOffice_(a.role)) return { ok: false, message: 'This account can’t sign in here. Ask the owner.' };
  if (a.status !== 'Active') { try { patchAccount_(a.id, { 'Status': 'Active' }); a.status = 'Active'; } catch (e) { /* signs in anyway */ } }
  return signInResult_(a, keep);
}

/** The phone checks who it is signed in as (role changes show up without signing out). */
function whoAmI(tok) {
  const a = acctFromToken_(tok);
  return a ? { name: a.name, role: a.role, push: pushInfo_(a) } : null;
}

/* ---------- Owner: managing accounts from the app ---------- */
function acctView_(a) {
  return { id: a.id, name: a.name, role: a.role, status: a.status, email: a.email, source: a.source, hb: !!a.hbId,
    pin: a.pin, last: a.last, signIn: isOffice_(a.role) ? 'PIN or code' : 'PIN', phone: fmtPhone_(a.phone) };
}
function listAccounts(tok) {
  requireRole_(tok, 'Owner');
  return { required: accountsOn_(), homebase: hbConnected_(), accounts: readAccounts_().map(acctView_), roles: ROLES, settings: getAppSettings_() };
}

/** Changes role, status, email or name. Any change to role or status ends that person's current sign-ins. */
function saveAccount(tok, id, changes) {
  const me = requireRole_(tok, 'Owner');
  changes = changes || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = acctById_(String(id));
    if (!a) throw new Error('That account no longer exists.');
    const f = {};
    const notes = [];
    if (changes.role && ROLE_RANK[changes.role] && changes.role !== a.role) {
      if (a.id === me.id && rankOf_(changes.role) < 4 && readAccounts_().filter(function (x) { return x.role === 'Owner' && x.status === 'Active'; }).length < 2) {
        throw new Error('You’re the only owner. Make someone else an owner first.');
      }
      f['Role'] = changes.role;
      f['Sign-in'] = isOffice_(changes.role) ? 'Phone + code' : 'PIN';
      if (isOffice_(changes.role) && a.status === 'Needs PIN') f['Status'] = 'Active'; // managers sign in with a code, not a PIN
      notes.push('role ' + a.role + ' → ' + changes.role);
    }
    if (changes.status && ACCT_STATUSES.indexOf(changes.status) !== -1 && changes.status !== a.status) {
      if (a.id === me.id && changes.status === 'Disabled') throw new Error('You can’t turn off your own account.');
      let st = changes.status;
      const hasPin = !!PropertiesService.getScriptProperties().getProperty('PINH:' + a.id);
      if (st === 'Active' && !isOffice_(f['Role'] || a.role) && !hasPin) st = 'Needs PIN';
      f['Status'] = st;
      notes.push('status ' + a.status + ' → ' + st);
    }
    if (changes.email != null && String(changes.email).trim().toLowerCase() !== a.email) {
      const em = String(changes.email).trim().toLowerCase();
      if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) throw new Error('That email doesn’t look right.');
      if (em && readAccounts_().some(function (x) { return x.id !== a.id && x.email === em; })) throw new Error('Another account already uses that email.');
      f['Email (managers & owners)'] = em;
      notes.push('email set');
    }
    if (changes.phone != null && normPhone_(changes.phone) !== a.phone) {
      const ph = normPhone_(changes.phone);
      if (String(changes.phone).trim() && !ph) throw new Error('Type a 10-digit phone number.');
      if (ph && readAccounts_().some(function (x) { return x.id !== a.id && x.phone === ph && x.status !== 'Disabled'; })) throw new Error('Another account already uses that phone number.');
      f['Phone'] = ph ? "'" + fmtPhone_(ph) : '';
      notes.push(ph ? 'phone set' : 'phone removed');
    }
    if (changes.name && String(changes.name).trim() && String(changes.name).trim() !== a.name) {
      f['Name'] = String(changes.name).trim().slice(0, 60);
      notes.push('name ' + a.name + ' → ' + f['Name']);
    }
    if (!notes.length) return { ok: true, message: 'Nothing changed.' };
    const newRole = f['Role'] || a.role;
    if (isOffice_(newRole) && !(f['Email (managers & owners)'] != null ? f['Email (managers & owners)'] : a.email)) {
      throw new Error('Managers and owners sign in with their email. Add their email first.');
    }
    if (f['Role'] || f['Status']) f['Session'] = a.session + 1;
    patchAccount_(a.id, f);
    mgrLog_('Account changed', '', '', a.name, notes.join('; ') + ' (by ' + me.name + ')');
    return { ok: true, message: a.name + ': ' + notes.join(', ') + '.' };
  } finally { lock.releaseLock(); }
}

/** Creates a new PIN and shows it once. The old PIN and any signed-in phones stop working. */
function newAccountPin(tok, id) {
  const me = requireRole_(tok, 'Owner');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = acctById_(String(id));
    if (!a) throw new Error('That account no longer exists.');
    if (a.status === 'Disabled') throw new Error('Turn the account back on first.');
    const pin = newPin_();
    PropertiesService.getScriptProperties().setProperty('PINH:' + a.id, acctPinHash_(a.id, pin));
    const f = { 'PIN': 'Set ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy'), 'Session': a.session + 1 };
    if (a.status === 'Needs PIN') f['Status'] = 'Active';
    patchAccount_(a.id, f);
    mgrLog_('New PIN created', '', '', a.name, 'by ' + me.name);
    return { ok: true, pin: pin, name: a.name };
  } finally { lock.releaseLock(); }
}

/** Forgot their PIN: clears it so they make a new one themselves the next time they open the app. */
function resetAccountPin(tok, id) {
  const me = requireRole_(tok, 'Owner');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = acctById_(String(id));
    if (!a) throw new Error('That account no longer exists.');
    if (a.status === 'Disabled') throw new Error('Turn the account back on first.');
    const mgr = isOffice_(a.role);
    PropertiesService.getScriptProperties().deleteProperty('PINH:' + a.id);
    patchAccount_(a.id, { 'Status': mgr ? 'Active' : 'Needs PIN', 'PIN': 'Not set', 'Session': a.session + 1 });
    mgrLog_('PIN cleared (they make a new one)', '', '', a.name, 'by ' + me.name);
    return { ok: true, message: a.name.split(' ')[0] + (mgr ? ' will sign in with a texted or emailed code, then make a new PIN.' : ' will make a new PIN next time they open the app.') };
  } finally { lock.releaseLock(); }
}

/** Adds someone who isn't in Homebase (office staff, a temp). */
function addAccount(tok, o) {
  const me = requireRole_(tok, 'Owner');
  o = o || {};
  const name = String(o.name || '').trim().slice(0, 60);
  if (!name) throw new Error('Type their name.');
  const role = ROLE_RANK[o.role] ? o.role : 'Crew';
  const email = String(o.email || '').trim().toLowerCase();
  if (isOffice_(role) && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Managers and owners need an email to sign in.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (readAccounts_().some(function (x) { return x.name.toLowerCase() === name.toLowerCase() && x.status !== 'Disabled'; })) throw new Error('There is already an account for ' + name + '.');
    if (email && readAccounts_().some(function (x) { return x.email === email; })) throw new Error('Another account already uses that email.');
    const phone = normPhone_(o.phone);
    if (String(o.phone || '').trim() && !phone) throw new Error('Type a 10-digit phone number.');
    if (phone && readAccounts_().some(function (x) { return x.phone === phone && x.status !== 'Disabled'; })) throw new Error('Another account already uses that phone number.');
    const id = 'm-' + Utilities.getUuid().slice(0, 8);
    appendAccount_({ id: id, name: name, role: role, email: email, phone: phone, source: 'Manual', status: isOffice_(role) ? 'Active' : 'Needs PIN' });
    mgrLog_('Account added', '', '', name, role + ' (by ' + me.name + ')');
    return { ok: true, id: id, message: name + ' added as ' + role + '.' };
  } finally { lock.releaseLock(); }
}

/** Ends every sign-in for one person (lost phone). */
function signOutEverywhere(tok, id) {
  const me = requireRole_(tok, 'Owner');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = acctById_(String(id));
    if (!a) throw new Error('That account no longer exists.');
    patchAccount_(a.id, { 'Session': a.session + 1 });
    mgrLog_('Signed out everywhere', '', '', a.name, 'by ' + me.name);
    return { ok: true, message: a.name + ' is signed out on every phone.' };
  } finally { lock.releaseLock(); }
}

function syncAccountsNow(tok) {
  requireRole_(tok, 'Owner');
  return provisionAccounts_();
}

/* ---------- Automatic provisioning ---------- */
/*
 * Idempotent: safe to run any number of times. Each person is keyed on their Homebase ID ("hb-123") or, without
 * Homebase, their roster name ("r-jorge-smith"), so nobody ever gets two accounts. Never deletes a row:
 * people who leave are set to Disabled, which keeps their history and ends their sign-ins.
 */
function slug_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40); }

function provisionAccounts_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const added = [], disabled = [], renamed = [], warn = [];
  try {
    acctSheet_();
    const roster = readRoster_();
    let people; // { key, name, hbId }
    let source;
    if (hbConnected_()) {
      source = 'Homebase';
      const emps = hbEmployees_().map(function (e) { return { id: String(e.id), name: (String(e.first_name || '') + ' ' + String(e.last_name || '')).trim(), phone: normPhone_(e.phone || e.phone_number || e.mobile_phone || e.cell_phone || '') }; })
        .filter(function (e) { return e.id && e.name; });
      const byHb = {};
      roster.forEach(function (r) { if (r.hbId) byHb[r.hbId] = r; });
      people = emps.map(function (e) { const r = byHb[e.id]; return { key: 'hb-' + e.id, name: r ? r.name : e.name, hbId: e.id, phone: e.phone, rosterInactive: r ? !r.active : false }; })
        .filter(function (p) { return !p.rosterInactive; });
    } else {
      source = 'Crew Roster';
      const rs = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER_TAB);
      if (!rs || rs.getLastRow() < 2) return { ok: false, added: [], disabled: [], updated: [], warnings: ['The Crew Roster tab is empty, so nothing was changed.'], message: 'The Crew Roster tab is empty, so nothing was changed.' };
      people = roster.filter(function (r) { return r.active; }).map(function (r) { return { key: r.hbId ? 'hb-' + r.hbId : 'r-' + slug_(r.name), name: r.name, hbId: r.hbId }; });
    }
    const accts = readAccounts_();
    const byId = {};
    accts.forEach(function (a) { byId[a.id] = a; });
    const byHbId = {};
    accts.forEach(function (a) { if (a.hbId) byHbId[a.hbId] = a; });
    const want = {};
    people.forEach(function (p) {
      want[p.key] = true;
      let a = byId[p.key] || (p.hbId && byHbId[p.hbId]);
      if (!a) {
        // Someone added by hand (an owner, office staff) who is also in the source: link instead of duplicating.
        a = readAccounts_().filter(function (x) { return !x.hbId && x.source === 'Manual' && x.name.toLowerCase() === p.name.toLowerCase(); })[0] || null;
        if (a && p.hbId) patchAccount_(a.id, { 'Homebase ID': p.hbId });
      }
      if (!a) {
        appendAccount_({ id: p.key, name: p.name, role: 'Crew', hbId: p.hbId || '', source: source, status: 'Needs PIN',
          phone: p.phone && !readAccounts_().some(function (x) { return x.phone === p.phone; }) ? p.phone : '' });
        added.push(p.name);
        return;
      }
      want[a.id] = true;
      const f = {};
      if (a.status === 'Disabled' && /^(Homebase|Crew Roster)$/.test(a.source) && /removed in/.test(a.notes)) {
        f['Status'] = PropertiesService.getScriptProperties().getProperty('PINH:' + a.id) ? 'Active' : 'Needs PIN';
        f['Notes'] = '';
        f['Session'] = a.session + 1;
        renamed.push(p.name + ' (back)');
      }
      if (a.name !== p.name && a.source !== 'Manual') { f['Name'] = p.name; renamed.push(a.name + ' → ' + p.name); }
      if (p.phone && !a.phone && !readAccounts_().some(function (x) { return x.phone === p.phone; })) f['Phone'] = "'" + fmtPhone_(p.phone);
      if (Object.keys(f).length) patchAccount_(a.id, f);
    });
    // People who are gone from the source lose access (only accounts the source created).
    const gone = readAccounts_().filter(function (a) { return a.source === source && a.status !== 'Disabled' && !want[a.id] && rankOf_(a.role) < 4; });
    const active = readAccounts_().filter(function (a) { return a.source === source && a.status !== 'Disabled'; }).length;
    if (gone.length && (people.length === 0 || gone.length > Math.max(2, active * 0.3))) {
      warn.push('Skipped turning off ' + gone.length + ' accounts: that is more than expected, so it may be a ' + source + ' glitch. Check the list, then run Sync again or turn them off by hand.');
    } else {
      gone.forEach(function (a) {
        patchAccount_(a.id, { 'Status': 'Disabled', 'Session': a.session + 1, 'Notes': 'Turned off automatically: removed in ' + source + ' ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy') });
        disabled.push(a.name);
      });
    }
  } finally { lock.releaseLock(); }
  const msg = 'From ' + (hbConnected_() ? 'Homebase' : 'the Crew Roster') + ': ' + added.length + ' added, ' + disabled.length + ' turned off' +
    (renamed.length ? ', ' + renamed.length + ' updated' : '') + '.' + (added.length ? '\nNew (need a PIN): ' + added.join(', ') : '') +
    (disabled.length ? '\nTurned off: ' + disabled.join(', ') : '') + (warn.length ? '\n' + warn.join('\n') : '');
  if (added.length || disabled.length || renamed.length || warn.length) { try { mgrLog_('Accounts synced', '', '', '', msg.replace(/\n/g, ' · ')); } catch (e) { /* fine */ } }
  return { ok: true, added: added, disabled: disabled, updated: renamed, warnings: warn, message: msg };
}

/* ---------- Sheet menu ---------- */
function acctSetupOwnerMenu() {
  const ui = SpreadsheetApp.getUi();
  const email = String(Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').toLowerCase();
  acctSheet_();
  const mine = readAccounts_().filter(function (a) { return a.email === email; })[0];
  if (mine && mine.role === 'Owner' && mine.status === 'Active') { ui.alert('You already have an owner account (' + email + ').'); return; }
  const r = ui.prompt('Owner account', 'Your name as it should show in the app (for example Jordan Lee).\nYou will sign in with ' + email + ' and a code sent there.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (mine) patchAccount_(mine.id, { 'Name': r.getResponseText().trim(), 'Role': 'Owner', 'Status': 'Active', 'Sign-in': 'Email code', 'Session': mine.session + 1 });
    else appendAccount_({ id: 'm-' + Utilities.getUuid().slice(0, 8), name: r.getResponseText().trim(), role: 'Owner', email: email, source: 'Manual', status: 'Active' });
  } finally { lock.releaseLock(); }
  mgrLog_('Owner account set up', '', '', r.getResponseText().trim(), email);
  ui.alert('Done. You are an owner.\n\nNext: Job Reports > Accounts > Sync people now, set managers and leads in the app (Manager tab > Accounts), then set "Accounts: everyone signs in personally" to Yes on the Settings tab. Crew make their own PIN the next time they open the app.');
}
function acctSyncMenu() {
  const r = provisionAccounts_();
  SpreadsheetApp.getUi().alert(r.message);
}
function acctStatusMenu() {
  const list = readAccounts_();
  const count = function (f) { return list.filter(f).length; };
  const needs = list.filter(function (a) { return a.status === 'Needs PIN'; }).map(function (a) { return a.name; });
  SpreadsheetApp.getUi().alert('Personal sign-in is ' + (accountsOn_() ? 'ON: everyone signs in as themselves.' : 'OFF: phones still use the shared crew and manager PINs.') +
    '\n\nActive: ' + count(function (a) { return a.status === 'Active'; }) + ' · Needs PIN: ' + needs.length + ' · Turned off: ' + count(function (a) { return a.status === 'Disabled'; }) +
    '\nOwners: ' + count(function (a) { return a.role === 'Owner' && a.status === 'Active'; }) + ' · Managers: ' + count(function (a) { return a.role === 'Manager' && a.status === 'Active'; }) +
    ' · Supervisors: ' + count(function (a) { return a.role === 'Supervisor' && a.status === 'Active'; }) + ' · Leads: ' + count(function (a) { return a.role === 'Lead' && a.status === 'Active'; }) +
    (needs.length ? '\n\nStill need a PIN:\n- ' + needs.join('\n- ') : ''));
}

/** Clears the cached list when someone edits the Accounts tab by hand. */
function onAccountsEdited_() { forgetAccounts_(); peopleChanged_(); }
/** Someone turned on or off: scores rebuild without them, and open apps refresh their name lists. */
function peopleChanged_() {
  try { markScoresDirty_(); } catch (e) { /* fine */ }
  try { bumpVersion_('activity'); } catch (e) { /* fine */ }
}
