/* ============================== My settings (everyone signed in with their own account) ============================== */
/*
 * Each person's own page: their phone and email, changing their PIN, signing out other phones, and which texts and
 * emails they get. Notification choices are saved in the Accounts tab's Notifications column ("schedTexts=off; codeBy=email").
 * A manager's "Email me alerts" adds or removes their email in Settings > Alert emails, so there's one list.
 */
function parseNotify_(txt) {
  const o = {};
  String(txt || '').split(/\s*;\s*/).forEach(function (p) {
    const m = p.match(/^(\w+)\s*=\s*(\w+)$/);
    if (!m) return;
    o[m[1]] = m[2] === 'on' ? true : m[2] === 'off' ? false : m[2];
  });
  return o;
}
function notifyText_(o) { return Object.keys(o).map(function (k) { return k + '=' + (o[k] === true ? 'on' : o[k] === false ? 'off' : o[k]); }).join('; '); }
function myAcct_(tok) {
  const a = acctFromToken_(tok);
  if (!a) throw new Error('PIN');
  CURRENT_ACCT_ = a; CURRENT_USER_ = a.name;
  return a;
}
function myView_(a) {
  const mgr = isOffice_(a.role);
  const n = a.notify || {};
  const alerts = !!a.email && (CONFIG.ALERT_EMAILS || []).map(function (x) { return String(x).toLowerCase(); }).indexOf(a.email) !== -1;
  let sms = false;
  try { sms = rcConnected_(); } catch (e) { sms = false; }
  return {
    signedIn: true, id: a.id, name: a.name, role: a.role, phone: fmtPhone_(a.phone), email: a.email, mgr: mgr,
    pinSet: !!PropertiesService.getScriptProperties().getProperty('PINH:' + a.id),
    last: a.last ? Utilities.formatDate(new Date(a.last), tz_(), 'EEE M/d h:mm a') : '',
    notify: { schedTexts: n.schedTexts !== false, codeBy: n.codeBy === 'email' ? 'email' : 'text', alerts: alerts, pushRunbacks: n.pushRunbacks !== false, pushSteps: n.pushSteps !== false },
    push: pushInfo_(a),
    on: { schedTexts: schedTextsOn_(), sms: sms, smsCodes: smsCodesOn_() },
  };
}
function getMySettings(tok) {
  applySettings_();
  const a = acctFromToken_(tok);
  if (!a) return { signedIn: false, accounts: accountsOn_() };
  return myView_(a);
}
/** Phone (everyone) and email (managers and owners). Both are how people sign in, so each has to be theirs alone. */
function saveMyProfile(tok, p) {
  applySettings_();
  const a = myAcct_(tok);
  p = p || {};
  const fields = {}, changed = [];
  if (p.phone != null) {
    const ph = normPhone_(p.phone);
    if (!ph) return { ok: false, field: 'phone', message: 'Type a 10-digit phone number.' };
    if (readAccounts_().some(function (x) { return x.id !== a.id && x.phone === ph; })) return { ok: false, field: 'phone', message: 'That number is on someone else’s account. Ask the office.' };
    if (ph !== a.phone) { fields['Phone'] = "'" + fmtPhone_(ph); changed.push('phone ' + fmtPhone_(ph)); }
  }
  if (p.email != null && isOffice_(a.role)) {
    const em = String(p.email).trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) return { ok: false, field: 'email', message: 'Type your full email address.' };
    if (readAccounts_().some(function (x) { return x.id !== a.id && x.email === em; })) return { ok: false, field: 'email', message: 'That email is on someone else’s account.' };
    if (em !== a.email) {
      fields['Email (managers & owners)'] = em; changed.push('email ' + em);
      // Keep alert emails pointing at the new address.
      const list = CONFIG.ALERT_EMAILS || [];
      if (a.email && list.map(function (x) { return String(x).toLowerCase(); }).indexOf(a.email) !== -1) {
        const row = SETTINGS_ROWS.find(function (r) { return r.key === 'ALERT_EMAILS'; });
        writeSetting_(row, list.map(function (x) { return String(x).toLowerCase() === a.email ? em : x; }));
      }
    }
  }
  if (!changed.length) return { ok: true, me: myView_(a), message: 'Nothing changed' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { patchAccount_(a.id, fields); } finally { lock.releaseLock(); }
  try { mgrLog_('Changed their own ' + changed.join(' and '), '', '', a.name, ''); } catch (e) { /* fine */ }
  return { ok: true, me: myView_(acctById_(a.id)), message: 'Saved' };
}
/** Everyone changes their own PIN (they need the current one; managers and owners making their first PIN don't). Signs out their other phones; this one gets a new sign-in. */
function changeMyPin(tok, current, next) {
  applySettings_();
  const a = myAcct_(tok);
  const cache = CacheService.getScriptCache();
  const fk = 'mypinfail:' + a.id;
  const fails = Number(cache.get(fk) || 0);
  if (fails >= 5) return { ok: false, message: 'Too many wrong PINs. Wait 15 minutes, or ask the office for a new PIN.' };
  const props = PropertiesService.getScriptProperties();
  const stored = props.getProperty('PINH:' + a.id);
  current = String(current || '').replace(/\D/g, '');
  if (stored && acctPinHash_(a.id, current) !== stored) {
    cache.put(fk, String(fails + 1), 900);
    return { ok: false, field: 'cur', message: 'Your current PIN didn’t match.' };
  }
  next = String(next || '').replace(/\D/g, '');
  if (next.length !== 6) return { ok: false, field: 'new', message: 'Your new PIN needs to be 6 digits.' };
  if (weakPin_(next)) return { ok: false, field: 'new', message: 'That PIN is too easy to guess. Pick 6 digits that aren’t a pattern.' };
  if (next === current) return { ok: false, field: 'new', message: 'That’s the PIN you have now. Pick a new one.' };
  if ([CONFIG.CREW_PIN, CONFIG.MANAGER_PIN, CONFIG.OWNER_PIN].some(function (x) { return x && String(x) === next; })) return { ok: false, field: 'new', message: 'Pick a PIN that isn’t a shared PIN.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    props.setProperty('PINH:' + a.id, acctPinHash_(a.id, next));
    patchAccount_(a.id, { 'PIN': 'Changed by them ' + Utilities.formatDate(new Date(), tz_(), 'M/d/yyyy'), 'Session': a.session + 1, 'Status': 'Active' });
  } finally { lock.releaseLock(); }
  cache.remove(fk);
  try { mgrLog_('Changed their own PIN', '', '', a.name, ''); } catch (e) { /* fine */ }
  const r = signInResult_(acctById_(a.id), tokenKeep_(tok));
  r.message = 'PIN changed. Other phones signed in as you were signed out.';
  return r;
}
/** Ends every other sign-in (a lost phone). This phone gets a fresh sign-in. */
function signOutMyOtherPhones(tok) {
  const a = myAcct_(tok);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { patchAccount_(a.id, { 'Session': a.session + 1 }); } finally { lock.releaseLock(); }
  try { mgrLog_('Signed out their other phones', '', '', a.name, ''); } catch (e) { /* fine */ }
  const r = signInResult_(acctById_(a.id), tokenKeep_(tok));
  r.message = 'Signed out everywhere else.';
  return r;
}
/** schedTexts: on/off · codeBy: text/email (managers) · alerts: on/off (managers, their email in Alert emails). */
function saveMyNotify(tok, key, value) {
  applySettings_();
  const a = myAcct_(tok);
  const mgr = isOffice_(a.role);
  if (key === 'alerts') {
    if (!mgr) throw new Error('MANAGER');
    if (!a.email) return { ok: false, message: 'Add your email first.' };
    const row = SETTINGS_ROWS.find(function (r) { return r.key === 'ALERT_EMAILS'; });
    const list = (CONFIG.ALERT_EMAILS || []).filter(function (x) { return String(x).toLowerCase() !== a.email; });
    if (value === true) list.push(a.email);
    writeSetting_(row, list);
    try { mgrLog_('Alert emails ' + (value === true ? 'on' : 'off'), '', '', a.name, a.email); } catch (e) { /* fine */ }
    return { ok: true, me: myView_(a), message: value === true ? 'You’ll get alert emails' : 'Alert emails off' };
  }
  const n = Object.assign({}, a.notify || {});
  if (key === 'schedTexts') n.schedTexts = value === true;
  else if (key === 'pushRunbacks' || key === 'pushSteps') n[key] = value === true;
  else if (key === 'codeBy' && mgr) {
    if (value === 'email' && !a.email) return { ok: false, message: 'Add your email first.' };
    n.codeBy = value === 'email' ? 'email' : 'text';
  } else throw new Error('Unknown setting.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { acctSheet_(); patchAccount_(a.id, { 'Notifications': notifyText_(n) }); } finally { lock.releaseLock(); }
  return { ok: true, me: myView_(acctById_(a.id)), message: 'Saved' };
}
