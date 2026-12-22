/* ============================== Positions and access ============================== */
/*
 * Positions, lowest to highest: Crew, Lead, Supervisor, Sales Lead, Sales Manager, Manager, Owner. Each screen or action below lists which
 * positions may use it; the Owner can change the ticks in App settings > Positions and access (saved in Script
 * Properties). The Owner always has everything, and App settings and accounts stay Owner-only so nobody is locked out.
 * Every server call checks these; the phones only hide what someone can't use.
 */
const ACCESS = [
  { id: 'ops', label: 'Operations dashboard', note: 'Numbers, needs attention, trucks and crew on the Operations page.', def: ['Supervisor', 'Manager'] },
  { id: 'review', label: 'Review and approve reports', note: 'The review list, report photos and approving reports.', def: ['Supervisor', 'Manager'] },
  { id: 'fixown', label: 'Fix reports for their own trucks', note: 'Today or yesterday, only trucks they were on (or share a job with).', def: ['Lead', 'Supervisor', 'Manager'] },
  { id: 'fixall', label: 'Fix any report or time sheet', note: 'Any truck, any day. Also switching a job to another truck and resetting a report.', def: ['Manager'] },
  { id: 'checkout', label: 'Approve truck checkouts', note: 'Approve or send back end-of-day truck checkouts.', def: ['Supervisor', 'Manager'] },
  { id: 'damage', label: 'Damage decisions', note: 'Decide whether to bill or write off damage.', def: ['Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'runbacks', label: 'Change runback departments', note: 'Change which department caused a runback (on the Runbacks list).', def: ['Sales Manager', 'Manager'] },
  { id: 'rblist', label: 'See every runback', note: 'The Runbacks list on Operations: filter by Tentwell or Client, type, item, department, sales lead and truck.', def: ['Supervisor', 'Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'rblog', label: 'Log a runback (office)', note: 'Sales and the office log a runback from the Runbacks list. If the crew never reported it, it shows as Not reported by the field.', def: ['Supervisor', 'Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'profiles', label: 'Employee profiles', note: 'Tap any name to open their profile: phone, score, clock-ins, streaks, jobs and schedule. Everyone can open their own.', def: ['Supervisor', 'Manager'] },
  { id: 'crewmgr', label: 'Crew management', note: 'Manage > Crew: everyone’s profile, excusing clock-ins (with a reason and a doctor’s note or other file), notes, documents and write-ups, and the phone, email, PIN and notifications of people below their own position. Write-ups and files are kept private.', def: ['Manager'] },
  { id: 'starttimes', label: 'Change start times', note: 'Set a person’s start time for one day or their usual days, from their profile. Settings > Start times stays with the Owner.', def: ['Manager'] },
  { id: 'sitemaps', label: 'Add site maps', note: 'Add the site map (PDF or picture from Goodshuffle) to a job from Operations > Site maps. Every crew on that contract can open it.', def: ['Supervisor', 'Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'siteundo', label: 'Undo on-site times', note: 'Take back an Arrived tap made too early (Not there yet? on the job card) and clear on-site times on a job report or the Fix screen. Owner only unless you tick a position here.', def: [] },
  { id: 'participation', label: 'Weekly participation review', note: 'Set which departments took part in each delivery and pickup, and sign off the week.', def: ['Manager'] },
  { id: 'decorprep', label: 'Mark orders Prepared by Decor', note: 'Mark deliveries Decor prepared, so Decor gets credit. Leads need to be on the Decor team in the Crew Roster.', def: ['Lead', 'Supervisor', 'Manager'] },
  { id: 'media', label: 'Job lookup: photos and videos', note: 'Search past jobs by contract and see their photos and walkthrough videos.', def: ['Supervisor', 'Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'tasks', label: 'Post and remove warehouse tasks', note: 'Everyone can take and finish tasks; this is adding and removing them.', def: ['Supervisor', 'Manager'] },
  { id: 'scores', label: 'See everyone’s scores', note: 'Everyone’s points and what they lost points for. Crew always see their own.', def: ['Supervisor', 'Manager'] },
  { id: 'scoreadj', label: 'Adjust crew scores', note: 'Give credit, take points or void a day.', def: ['Manager'] },
  { id: 'upload', label: 'Upload data files', note: 'Goodshuffle exports, call logs and the runback log.', def: ['Manager'] },
  { id: 'assistant', label: 'Ops assistant', note: 'The chat on the Owner page: log delays, runbacks and notes in plain words, route them to department leads, and look up records. Uses the Anthropic key in App settings > Connections.', def: [] },
  { id: 'refunds', label: 'Refunds and delay money', note: 'Log and edit client refunds (by project manager, department and reason), and mark client delays billed or collected. The totals show on the Owner page.', def: ['Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'pullsheets', label: 'Add and replace pull sheets', note: 'Upload Goodshuffle pull sheet PDFs for deliveries. Crew and leads only check items off.', def: ['Sales Lead', 'Sales Manager', 'Manager'] },
  { id: 'sales', label: 'Sales and money', note: 'The Sales and Owner pages: revenue, payments, quotes. Sales Leads see only their own contracts (no payments or company totals).', def: ['Sales Lead', 'Sales Manager'] },
];
const ACCESS_ROLES = ['Lead', 'Supervisor', 'Sales Lead', 'Sales Manager', 'Manager']; // the Owner always has everything; Crew has none of these
const ACCESS_PROP = 'ACCESS_V1';

function accessMap_() {
  let saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(ACCESS_PROP) || '{}'); } catch (e) { saved = {}; }
  const out = {};
  // Positions added after the owner saved their ticks (saved._roles lists the ones the owner has seen) start from the defaults.
  const seen = Array.isArray(saved._roles) ? saved._roles : ['Lead', 'Supervisor', 'Manager'];
  ACCESS.forEach(function (f) {
    if (!Array.isArray(saved[f.id])) { out[f.id] = f.def.slice(); return; }
    out[f.id] = ACCESS_ROLES.filter(function (r) { return seen.indexOf(r) === -1 ? f.def.indexOf(r) !== -1 : saved[f.id].indexOf(r) !== -1; });
  });
  return out;
}
/** The position behind a sign-in: an account's role, or the shared manager / owner PIN. */
function roleOfTok_(tok) {
  tok = String(tok || '');
  if (tok.indexOf('A.') === 0) {
    const a = acctFromToken_(tok);
    if (!a) return '';
    CURRENT_ACCT_ = a; CURRENT_USER_ = a.name;
    return a.role;
  }
  if (isOwnerPin_(tok) || (!accountsOn_() && !CONFIG.OWNER_PIN && CONFIG.MANAGER_PIN && tok === String(CONFIG.MANAGER_PIN))) return 'Owner';
  if (!accountsOn_() && CONFIG.MANAGER_PIN && tok === String(CONFIG.MANAGER_PIN)) return 'Manager';
  return '';
}
function canRole_(role, id) {
  if (role === 'Owner') return true;
  const m = accessMap_();
  return !!m[id] && m[id].indexOf(role) !== -1;
}
function can_(tok, id) { return canRole_(roleOfTok_(tok), id); }
function requireCan_(tok, id) {
  const role = roleOfTok_(tok);
  if (!role) throw new Error(accountsOn_() && String(tok || '').indexOf('A.') === 0 ? 'PIN' : 'MANAGER');
  if (!canRole_(role, id)) throw new Error('MANAGER');
  return role;
}
/** What this person may use, for the phone to show or hide screens: { ops: true, ... }. */
function accessFor_(tok) {
  const role = roleOfTok_(tok);
  const out = { role: role };
  ACCESS.forEach(function (f) { out[f.id] = canRole_(role, f.id); });
  out.decorTeam = !!role && (function () { try { return onDecorTeam_(); } catch (e) { return false; } })();
  out.settings = role === 'Owner';
  out.accounts = role === 'Owner';
  return out;
}
function getMyAccess(tok) { return accessFor_(tok); }

/* ---------- Owner: App settings > Positions and access ---------- */
function getAccessSettings(tok) {
  ownerOnly_(tok);
  const m = accessMap_();
  return { roles: ACCESS_ROLES, rows: ACCESS.map(function (f) { return { id: f.id, label: f.label, note: f.note, on: m[f.id], def: f.def }; }) };
}
function setAccess(tok, id, role, on) {
  ownerOnly_(tok);
  if (!ACCESS.some(function (f) { return f.id === id; }) || ACCESS_ROLES.indexOf(role) === -1) return { ok: false, message: 'Unknown setting.' };
  const m = accessMap_();
  const list = m[id].filter(function (r) { return r !== role; });
  if (on) list.push(role);
  m[id] = ACCESS_ROLES.filter(function (r) { return list.indexOf(r) !== -1; });
  m._roles = ACCESS_ROLES.slice();
  PropertiesService.getScriptProperties().setProperty(ACCESS_PROP, JSON.stringify(m));
  try { mgrLog_('Changed access', '', '', role, (ACCESS.find(function (f) { return f.id === id; }) || {}).label + ': ' + (on ? 'allowed' : 'not allowed')); } catch (e) { /* fine */ }
  try { clearMgrCache_(); } catch (e) { /* fine */ }
  return { ok: true, settings: getAccessSettings(tok) };
}
function resetAccess(tok) {
  ownerOnly_(tok);
  PropertiesService.getScriptProperties().deleteProperty(ACCESS_PROP);
  return { ok: true, settings: getAccessSettings(tok) };
}
