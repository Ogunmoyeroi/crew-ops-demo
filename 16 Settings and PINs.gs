/* ============================== Settings tab & PINs ============================== */
/*
 * Everyday options live in the "Settings" tab (Setting · Value · What it does), so updating this code never
 * resets them. PINs live in private Script Properties and are changed from Job Reports > PINs; they never sit
 * in a cell. Both are applied at the start of every run (cached for 10 minutes; editing the tab clears it).
 */
const SETTINGS_TAB = 'Settings';
const SETTINGS_ROWS = [
  { key: 'ALERT_EMAILS', label: 'Alert emails', type: 'list', note: 'Who gets the 7 AM missing-report email and other alerts. Separate with commas.' },
  { key: 'DEFAULT_START_TIME', label: 'Default crew start time', type: 'time', note: 'On-time scoring: when crews should clock in, unless the Start Times tab says otherwise.' },
  { key: 'GRACE_MINUTES', label: 'Late grace (minutes)', type: 'number', note: 'One late of this many minutes or less per week is a warning, not a loss.' },
  { key: 'MIN_DAYS_TO_RANK', label: 'Days worked before ranking', type: 'number', note: 'Crew members need this many days in the month to show on the leaderboard.' },
  { key: 'FUEL_EXCUSES', label: 'Fuel excuses (no point loss)', type: 'list', note: '"Didn\'t fill up" reasons that don\'t count against the crew. Separate with commas; must match the app\'s choices.' },
  { key: 'LOOKAHEAD_DAYS', label: 'Calendar look-ahead (days)', type: 'number', note: 'How many days ahead crews can see on the Calendar tab.' },
  { key: 'LOAD_MID', label: 'Load points: Mid', type: 'number', note: 'Jobs at or above this many load points show as Mid. (Job Reports > Preview jobs for a date shows each job\'s points.)' },
  { key: 'LOAD_LARGE', label: 'Load points: Large', type: 'number', note: 'Jobs at or above this many load points show as Large.' },
  { key: 'EXCLUDE_NOTE_PATTERNS', label: 'Skip jobs whose notes contain', type: 'list', note: 'Jobs with any of these words in Notes don\'t need a report. Separate with commas; leave blank for none.' },
  { key: 'HOMEBASE_SYNC_DAYS', label: 'Homebase: days re-checked each morning', type: 'number', note: 'Picks up timecards edited in Homebase.' },
  { key: 'LIVE_SYNC_FROM_HOUR', label: 'Homebase: live sync from (hour, 0-23)', type: 'number', note: 'Today\'s clock-ins are pulled every 15 minutes from this hour...' },
  { key: 'ACCOUNTS_REQUIRED', label: 'Accounts: everyone signs in personally', type: 'yesno', note: 'Yes = crew sign in with their name and personal PIN, managers and owners with an email code; the shared crew and manager PINs stop working. Crew without a PIN make their own the first time (they need the crew PIN once). Set up managers first (Job Reports > Accounts).' },
  { key: 'PIT_LONG_MIN', label: 'Pit stops: flag longer than (minutes)', type: 'number', note: 'A gas, food or restroom stop longer than this shows in red on the truck card and in the manager log. Blank = 20.' },
  { key: 'GS_LINK_NAMES', label: 'Goodshuffle links: also show for', type: 'list', note: 'Names of people outside the office (for example leads) who have a Goodshuffle account. They get the Goodshuffle links on the job summary. Sales, managers and owners always have them. Separate with commas.' },
  { key: 'CLIENT_SIGN', label: 'Client sign-off on deliveries for everyone', type: 'yesno', note: 'No = only Owners see it (to test it). Yes = every delivery asks for the client’s signature (or “client not on site” with a photo). It doesn’t affect scores yet.' },
  { key: 'PS_PICKUPS', label: 'Pull sheets: checklist on pickups for everyone', type: 'yesno', note: 'No = only Owners see the new way (to test it); the crew keep checking the pull sheet while loading deliveries. Yes = everyone: deliveries show the pull sheet to read, and pickups get the checklist so everything that went out comes back.' },
  { key: 'LOAD_CHECK_BLOCK', label: 'Load checks: block Start day until Ready', type: 'yesno', note: 'Yes = a truck can\'t start its day until every job on it is Loaded and Verified. No = the crew sees a warning and managers get an email. Owners can also switch this in the app (Manager > Accounts).' },
  { key: 'SCORE_WEIGHTS', label: 'Score weights (points out of 100)', type: 'list', note: 'Category=points for the monthly crew score. Categories: Runbacks, Attendance, Equipment care, Truck checklist, Winning the day, Fulfillment, Paperwork, Punctuality, Uniform, Checkout.' },
  { key: 'BONUS_TIERS', label: 'Bonus tiers (score=dollars)', type: 'list', note: 'Lowest score for each monthly bonus, e.g. 96=150, 93=100, 90=50. Managers and owners see the tier; crew never see dollar amounts.' },
  { key: 'RUNBACK_CREW_DEPTS', label: 'Runbacks that count against the crew', type: 'list', note: 'Runback departments that cost the truck crew points under Runbacks (e.g. Delivery). Others still show on the dashboard.' },
  { key: 'LOAD_CHECKS_FROM', label: 'Score: load checks count from (date)', type: 'text', note: 'Truck checklist includes the load checks from this date (yyyy-mm-dd).' },
  { key: 'CHECKOUT_FROM', label: 'Score: checkout counts from (date)', type: 'text', note: 'End-of-day checkout counts in the score from this date (yyyy-mm-dd).' },
  { key: 'WALKTHROUGH_VIDEOS', label: 'Ask for a walkthrough video after setup', type: 'yesno', note: 'Yes = delivery jobs (after setup) and pickup jobs (on arrival, before loading) ask for a walkthrough video, up to 60 seconds. Videos save in the job’s Drive folder next to its photos and are listed in the Walkthrough Videos tab.' },
  { key: 'SCHEDULE_TEXTS', label: 'Text people when their schedule changes', type: 'yesno', note: 'Yes = when someone’s truck or start time changes in the next 3 days, or they are added or taken off a day, they get a text (6 AM to 9 PM). Uses RingCentral and the phone numbers in Accounts. Logged in the Text Log tab.' },
  { key: 'SMS_CODES', label: 'Sign-in codes by text', type: 'yesno', note: 'Yes = managers and owners get their sign-in code by text through RingCentral (email if the text fails). Test it with Job Reports > Calls > Send a test text.' },
  { key: 'SMS_FROM', label: 'Text messages from (number)', type: 'text', note: 'The RingCentral number texts come from. Blank = the first number on the connected login that can text.' },
  { key: 'SALES_LEAD_EMAILS', label: 'Sales lead emails (damage review)', type: 'list', note: 'Name=email for each sales lead, e.g. Pat=pat@example.com, Chris=chris@example.com. Names match the Sales Lead column in GS Projects. Sales leads with an account email are found without this.' },
  { key: 'DAMAGE_REVIEW_HOURS', label: 'Damage review window (hours)', type: 'number', note: 'How long the sales lead has to decide on a damage charge before it is marked Charge and the office goes ahead.' },
  { key: 'DEPT_EMAILS', label: 'Department emails (runback alerts)', type: 'list', note: 'Department=email, e.g. Warehouse=warehouse@example.com. Runback alerts go to the alert emails plus that department.' },
  { key: 'LABOR_WORDS', label: 'Labor words (floor plan needed)', type: 'list', note: 'When a delivery’s crew items, notes or job name has one of these, it needs a floor plan. “No setup”, “drop off only” and “client to set up” never count. Separate with commas.' },
  { key: 'SITEMAP_REMIND_DAYS', label: 'Site map reminder (days ahead)', type: 'number', note: 'Each morning the sales lead gets an email and push for deliveries this many days out with no site map. 3 = three days ahead.' },
  { key: 'PUSH_REMIND_HOUR', label: 'Push reminder hour (0-23)', type: 'number', note: 'When truck leads get a push for a missing job report, end-of-day time sheet or checkout. 18 = 6 PM.' },
  { key: 'RB_ALERT_WAREHOUSE', label: 'Runback emails: warehouse manager', type: 'list', note: 'Email(s) that get every runback (Tentwell or Client), on top of the sales lead and the departments involved. Separate with commas.' },
  { key: 'RB_ALERT_LEADERSHIP', label: 'Runback emails: leadership', type: 'list', note: 'Owners / GM email(s) that get every runback. Separate with commas.' },
  { key: 'WAREHOUSE_ADDRESS', label: 'Warehouse address', type: 'text', note: 'Used to show “at the warehouse” when a runback tap is made there.' },
  { key: 'CHECKOUT_AFTER_HOURS', label: 'Checkout: after hours from (hour, 0-23)', type: 'number', note: 'Checkouts sent at or after this hour are marked After hours and emailed so a manager approves them in the morning.' },
  { key: 'LIVE_SYNC_TO_HOUR', label: 'Homebase: live sync until (hour, 0-23)', type: 'number', note: '...until this hour.' },
  { key: 'TRACK_START', label: 'App tracking starts (date)', type: 'text', note: 'Report numbers (reports sent, jobs completed, time on site) only count jobs from this date, so the months before the app aren\'t counted as missing. Blank = the date of the first job report.' },
  { key: 'SET_TIME_GRACE_MIN', label: 'Set-time grace (minutes)', type: 'number', note: 'A job with a set time in the Employee Time column counts as hit when the crew arrives by that time plus this many minutes. Missing one costs the crew Winning the day.' },
  { key: 'SET_TIME_MAX_WINDOW_HRS', label: 'Longest set-time window (hours)', type: 'number', note: 'A window up to this long (10 AM - 12 PM) is a set time: arrive by the end of it. Longer ones (8 AM - 6 PM) aren’t set times.' },
  { key: 'DEPT_SCORE_START', label: 'Department scoring starts', type: 'date', note: 'Department success rates count from this date (YYYY-MM-DD). Earlier numbers show as a trial. Set from the Nov 24, 2026 meeting: Jan 1, 2027.' },
  { key: 'DEPT_TARGET', label: 'Department success target (%)', type: 'number', note: 'Departments at or above this share of contracts without an error show green on the dashboard and CEO summary.' },
  { key: 'KEEP_STAMPS_DAYS', label: 'Archive: keep Live Stamps (days)', type: 'number', note: 'Older Arrived / Leaving / Now taps move to the archive spreadsheet each night.' },
  { key: 'KEEP_REPORTS_MONTHS', label: 'Archive: keep reports & time sheets (months)', type: 'number', note: 'Keep at least 25 so the dashboard can compare 12 months with the 12 before.' },
  { key: 'KEEP_OTHER_MONTHS', label: 'Archive: keep timeline & attendance (months)', type: 'number', note: 'Truck timeline and Homebase attendance rows.' },
];

function settingToCell_(row, v) {
  if (row.type === 'list') return (v || []).join(', ');
  if (row.type === 'yesno') return v === true || /^(y|yes|true|on)$/i.test(String(v)) ? 'Yes' : 'No';
  return v == null ? '' : String(v);
}
function cellToSetting_(row, txt) {
  txt = String(txt == null ? '' : txt).trim();
  if (row.type === 'list') return txt.split(',').map(function (x) { return x.trim(); }).filter(String);
  if (row.type === 'yesno') return /^(y|yes|true|on)$/i.test(txt);
  if (row.type === 'number') { const n = Number(txt); return txt !== '' && !isNaN(n) ? n : undefined; }
  if (row.type === 'time') return parseClockMin_(txt) != null ? txt : undefined;
  return txt;
}

/** Reads the PINs and the Settings tab (cached) and applies them over the defaults in CONFIG. */
function applySettings_() {
  try {
    const props = PropertiesService.getScriptProperties();
    // One-time move of the PINs out of the code.
    let crew = props.getProperty('CREW_PIN');
    if (!crew && CONFIG.CREW_PIN) { crew = String(CONFIG.CREW_PIN); props.setProperty('CREW_PIN', crew); }
    let mgr = props.getProperty('MANAGER_PIN');
    if (!mgr && CONFIG.MANAGER_PIN) { mgr = String(CONFIG.MANAGER_PIN); props.setProperty('MANAGER_PIN', mgr); }
    if (crew) CONFIG.CREW_PIN = crew;
    CONFIG.MANAGER_PIN = mgr || '';
    CONFIG.OWNER_PIN = props.getProperty('OWNER_PIN') || '';
  } catch (e) { /* keep the code defaults */ }
  try {
    const cache = CacheService.getScriptCache();
    let vals = null;
    const hit = cache.get('settings');
    if (hit) vals = JSON.parse(hit);
    else {
      const sh = SpreadsheetApp.getActive().getSheetByName(SETTINGS_TAB);
      if (!sh || sh.getLastRow() < 2) return;
      vals = {};
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) { vals[String(r[0]).trim()] = r[1]; });
      cache.put('settings', JSON.stringify(vals), 600);
    }
    SETTINGS_ROWS.forEach(function (row) {
      if (!(row.label in vals)) return;
      const v = cellToSetting_(row, vals[row.label]);
      if (v !== undefined) CONFIG[row.key] = v;
    });
  } catch (e) { /* keep the code defaults */ }  rolloutOnce_();
}
/*
 * One-time switches the owner asked for, applied once by the server (a Script Property remembers it's done) so a
 * later "No" in Settings sticks. 12/14/2026: pickup checklist and client sign-off turned on for everyone.
 */
function rolloutOnce_() {
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('ROLLOUT_2026_12_14')) return;
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return;
    try {
      if (props.getProperty('ROLLOUT_2026_12_14')) return;
      props.setProperty('ROLLOUT_2026_12_14', String(new Date()));
      ['PS_PICKUPS', 'CLIENT_SIGN'].forEach(function (k) {
        const row = SETTINGS_ROWS.find(function (r) { return r.key === k; });
        if (row) writeSetting_(row, true);
      });
    } finally { lock.releaseLock(); }
    try { mgrLog_('Setting changed', dateKey_(new Date()), '', 'Owner (asked in chat)', 'Pull sheets: checklist on pickups for everyone = Yes; Client sign-off on deliveries for everyone = Yes'); } catch (e) { /* fine */ }
    try { bumpVersion_(); } catch (e) { /* phones pick it up on the next refresh */ }
  } catch (e) { console.error('Rollout: ' + e); }
}

/** Creates the Settings tab with today's values, or adds any rows a newer version introduced. */
function setupSettings_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SETTINGS_TAB);
  const fresh = !sh;
  if (!sh) sh = ss.insertSheet(SETTINGS_TAB);
  if (fresh || sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'What it does']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 280); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 560);
  }
  const have = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  const add = SETTINGS_ROWS.filter(function (r) { return !have[r.label]; })
    .map(function (r) { return [r.label, settingToCell_(r, CONFIG[r.key]), r.note]; });
  if (add.length) {
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 2, add.length, 1).setNumberFormat('@'); // keep "9:00 AM" and lists exactly as typed
    sh.getRange(start, 1, add.length, 3).setValues(add);
  }
  if (!have['PINs']) {
    const n = sh.getLastRow() + 2;
    sh.getRange(n, 1, 1, 3).setValues([['PINs', 'Not stored here', 'Change the crew and manager PINs from Job Reports > PINs. They are kept private and code updates never reset them.']])
      .setFontColor('#666666');
  }
  CacheService.getScriptCache().remove('settings');
}

function promptPin_(title, isSet) {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt(title, (isSet ? 'A PIN is set. ' : 'No PIN is set yet. ') + 'Type the new PIN (4 to 8 digits):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return null;
  const pin = r.getResponseText().trim();
  if (!/^\d{4,8}$/.test(pin)) { ui.alert('Use 4 to 8 digits only. Nothing was changed.'); return null; }
  return pin;
}
function setCrewPinMenu() {
  const props = PropertiesService.getScriptProperties();
  const pin = promptPin_('Change crew PIN', !!props.getProperty('CREW_PIN'));
  if (!pin) return;
  if (pin === props.getProperty('MANAGER_PIN')) { SpreadsheetApp.getUi().alert('The crew PIN can\'t be the same as the manager PIN. Nothing was changed.'); return; }
  props.setProperty('CREW_PIN', pin);
  mgrLog_('Crew PIN changed', '', '', '', '');
  SpreadsheetApp.getUi().alert('Crew PIN changed. Phones still using the old PIN will ask for the new one the next time they load.');
}
function setManagerPinMenu() {
  const props = PropertiesService.getScriptProperties();
  const pin = promptPin_('Change manager PIN', !!props.getProperty('MANAGER_PIN'));
  if (!pin) return;
  if (pin === props.getProperty('CREW_PIN') || pin === props.getProperty('OWNER_PIN')) { SpreadsheetApp.getUi().alert('The manager PIN can\'t be the same as the crew PIN or the owner PIN. Nothing was changed.'); return; }
  props.setProperty('MANAGER_PIN', pin);
  clearMgrCache_();
  mgrLog_('Manager PIN changed', '', '', '', '');
  SpreadsheetApp.getUi().alert('Manager PIN changed. Manager phones will ask for the new PIN the next time they open the Manager tab.');
}
/** Owner PIN: opens the owner Business view (sales, pipeline, costs). Once it's set, the manager PIN opens the Operations view only. */
function setOwnerPinMenu() {
  const props = PropertiesService.getScriptProperties();
  const pin = promptPin_('Change owner PIN', !!props.getProperty('OWNER_PIN'));
  if (!pin) return;
  if (pin === props.getProperty('CREW_PIN') || pin === props.getProperty('MANAGER_PIN')) { SpreadsheetApp.getUi().alert('The owner PIN can\'t be the same as the crew or manager PIN. Nothing was changed.'); return; }
  props.setProperty('OWNER_PIN', pin);
  clearMgrCache_();
  mgrLog_('Owner PIN changed', '', '', '', '');
  SpreadsheetApp.getUi().alert('Owner PIN set.\n\nOwners: Manager tab > sign in with this PIN to see the Business view (sales, pipeline, costs).\nThe manager PIN now opens the Operations view only (no sales or payments).');
}
function pinStatusMenu() {
  const props = PropertiesService.getScriptProperties();
  SpreadsheetApp.getUi().alert('Crew PIN: ' + (props.getProperty('CREW_PIN') ? 'set' : 'NOT set') +
    '\nManager PIN: ' + (props.getProperty('MANAGER_PIN') ? 'set' : 'NOT set (the Manager tab stays locked)') +
    '\nOwner PIN: ' + (props.getProperty('OWNER_PIN') ? 'set (manager PIN = Operations view only)' : 'NOT set (the manager PIN still sees sales)') +
    '\n\nPINs are private and are never shown. Use Change crew PIN / Change manager PIN to set a new one.');
}
