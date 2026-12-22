/* ============================== Menu & setup ============================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Job Reports')
    .addItem('Set up (run once)', 'setup')
    .addItem('Preview jobs for a date', 'previewJobs')
    .addItem('Check missing reports for a date', 'runMissingCheckPrompt')
    .addItem('Build truck timeline for a date', 'timelinePrompt')
    .addItem('Trucks: add new names from the schedule', 'fleetSyncMenu')
    .addItem('Trucks: apply name changes', 'fleetApplyMenu')
    .addItem('Archive old rows now', 'archiveNowMenu')
    .addItem('Open the archive', 'openArchiveMenu')
    .addItem('Check Goodshuffle dashboard data', 'checkGsDataMenu')
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Accounts')
      .addItem('Set up my owner account', 'acctSetupOwnerMenu')
      .addItem('Sync people now (Homebase / roster)', 'acctSyncMenu')
      .addItem('Sign-in status', 'acctStatusMenu'))
    .addSubMenu(SpreadsheetApp.getUi().createMenu('PINs')
      .addItem('Change crew PIN', 'setCrewPinMenu')
      .addItem('Change manager PIN', 'setManagerPinMenu')
      .addItem('Change owner PIN', 'setOwnerPinMenu')
      .addItem('Show which PINs are set', 'pinStatusMenu'))
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Homebase')
      .addItem('Connect Homebase (API key)', 'connectHomebase')
      .addItem('Sync clock-ins now', 'syncHomebaseMenu')
      .addItem('Link crew to Homebase employees', 'linkHomebaseMenu')
      .addItem('Set someone’s regular start time', 'setPersonStartMenu')
      .addItem('Homebase status', 'homebaseStatusMenu')
      .addItem('Test Homebase connection', 'testHomebaseMenu')
      .addSeparator()
      .addItem('Process pasted import (no API)', 'processHomebaseMenu')
      .addItem('Disconnect Homebase', 'disconnectHomebase'))
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Calls (RingCentral)')
      .addItem('Connect RingCentral', 'connectRingCentral')
      .addItem('Send a test text', 'testSmsMenu')
      .addItem('Sync calls now', 'syncRingCentralMenu')
      .addItem('RingCentral status', 'ringCentralStatusMenu')
      .addItem('Use RingCentral only (clear uploaded calls)', 'clearUploadedCallsMenu')
      .addSeparator()
      .addItem('Disconnect RingCentral', 'disconnectRingCentral'))
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Warehouse')
      .addItem('Set up the Tents tab', 'setupTentsMenu')
      .addItem('Assign tent IDs', 'assignTentIds')
      .addItem('Check tent IDs', 'checkTentIds'))
    .addItem('Refresh Scores tab', 'refreshScoresTab')
    .addItem('Send monthly scores for last month', 'sendMonthlyScoresNow')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const reports = ensureSheet_(ss, CONFIG.REPORTS_TAB, REPORT_HEADERS);
  const roster = ensureSheet_(ss, CONFIG.ROSTER_TAB, ROSTER_HEADERS);
  ensureSheet_(ss, CONFIG.STAMPS_TAB, STAMP_HEADERS);
  ensureSheet_(ss, CONFIG.TRUCK_LOG_TAB, TRUCK_HEADERS);
  ensureHeaders_(roster, ROSTER_HEADERS);
  attendanceSheet_();
  ensureSheet_(ss, CONFIG.START_TIMES_TAB, START_TIME_HEADERS);
  ensureSheet_(ss, CONFIG.TIMELINE_TAB, TIMELINE_HEADERS);
  setupFleet_();
  setupSettings_();
  switchSheet_();
  truckSwitches_();
  rebuildHandoffIndex_();
  [[CONFIG.GS_PROJECTS_TAB, 'Goodshuffle > Projects: set the date range, tick "Include archived projects", show the Contract Total, Sales Lead, Client and date columns, Download, then paste the file here (header row included).'],
    [CONFIG.GS_PAYMENTS_TAB, 'Goodshuffle > Finances > Client Activity: pick the date range, Export, then paste the emailed file here (header row included).']].forEach(function (t) {
    const sh = ss.getSheetByName(t[0]) || ss.insertSheet(t[0]);
    if (sh.getLastRow() === 0) sh.getRange(1, 1).setValue(t[1]).setFontColor('#666666');
  });
  const imp = ss.getSheetByName(CONFIG.HOMEBASE_TAB) || ss.insertSheet(CONFIG.HOMEBASE_TAB);
  if (imp.getLastRow() === 0) {
    imp.getRange(1, 1).setValue('Paste or import the Homebase timesheet export here (its header row included), then run Job Reports > Process Homebase import.')
      .setFontColor('#666666');
  }

  if (roster.getLastRow() < 2) {
    roster.getRange(2, 1, INITIAL_ROSTER.length, 4).setValues(INITIAL_ROSTER);
  }
  roster.getRange(2, 3, Math.max(roster.getMaxRows() - 1, 1), 1).insertCheckboxes();
  reports.getRange('B2:B').setNumberFormat('yyyy-mm-dd');

  ['morningCheck', 'eveningNudge', 'refreshScoreboard', 'onScheduleChange', 'homebaseLiveSync', 'nightlyArchive'].forEach(function (fn) {
    ScriptApp.getProjectTriggers()
      .filter(function (t) { return t.getHandlerFunction() === fn; })
      .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  });
  ScriptApp.newTrigger('morningCheck').timeBased().atHour(CONFIG.MORNING_CHECK_HOUR).everyDays(1).create();
  ScriptApp.newTrigger('eveningNudge').timeBased().atHour(CONFIG.EVENING_NUDGE_HOUR).everyDays(1).create();
  ScriptApp.newTrigger('refreshScoreboard').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('homebaseLiveSync').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('nightlyArchive').timeBased().atHour(2).everyDays(1).create();
  PropertiesService.getScriptProperties().setProperty('SCORE_TRIGGER', '1');
  ScriptApp.newTrigger('onScheduleChange').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('onScheduleChange').forSpreadsheet(ss).onChange().create();
  PropertiesService.getScriptProperties().setProperty('EDIT_TRIGGER', '1');
  getPhotoFolder_();

  SpreadsheetApp.getUi().alert('Setup done. Job Reports, Crew Roster, Live Stamps and Truck Log tabs are ready, ' +
    'and the morning check and evening reminder are scheduled.\n\nNext: Deploy > New deployment > Web app.');
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing tab "' + name + '". Run Job Reports > Set up first.');
  return sh;
}
