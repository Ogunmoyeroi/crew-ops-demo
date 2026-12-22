/**
 * Tentwell Job Reports
 * End-of-day crew reports built on top of the "Schedule 2026" tab.
 *
 *  - Web app (Index.html): crew picks their truck, taps a job, answers a short form.
 *  - Job Reports tab:  one row per report (this is what the dashboard reads).
 *  - Live Stamps tab:  on-site "Now" taps for delay / runback times.
 *  - Crew Roster tab:  who is Truck vs Decor, active or not, optional email.
 *  - Truck Log tab:    one row per truck per route day (driver, time out/in, mileage out/in).
 *  - morningCheck():   emails missing reports for yesterday (7 AM).
 *  - eveningNudge():   emails crew members who have an email on the roster about
 *                      today's unfinished reports (8 PM).
 */

const CONFIG = {
  SCHEDULE_TAB: 'Schedule 2026',           // every tab named "Schedule" + a year is read (Schedule 2026, Schedule 2027, ...); this name is only the fallback
  REPORTS_TAB: 'Job Reports',
  ROSTER_TAB: 'Crew Roster',
  STAMPS_TAB: 'Live Stamps',
  TRUCK_LOG_TAB: 'Truck Log',
  ALERT_EMAILS: ['manager@example.com'], // who gets the morning missing-report email
  // PINs: these are only first-time defaults. After the first run they live in private Script Properties and are
  // changed with Job Reports > PINs, so pasting a new version of this code never resets them.
  CREW_PIN: '1111',
  MANAGER_PIN: '',
  OWNER_PIN: '',
  TRACK_START: '',                         // Settings tab: job-report numbers count from this date (blank = date of the first report)                           // set from Job Reports > PINs > Change owner PIN; opens the owner Business view
  LOAD_CHECK_BLOCK: false,
  DEPT_TARGET: 96,
  DEPT_SCORE_START: '2027-01-01',
  SET_TIME_GRACE_MIN: 10,        // minutes after a set time that still count as on time
  SET_TIME_MAX_WINDOW_HRS: 3,    // a window longer than this (like 8 AM - 6 PM) isn't a set time
  SMS_CODES: true,
  SCHEDULE_TEXTS: false,
  WALKTHROUGH_VIDEOS: true,
  SMS_FROM: '',
  SCORE_WEIGHTS: ['Runbacks=20', 'Attendance=15', 'Equipment care=10', 'Truck checklist=10', 'Winning the day=10', 'Fulfillment=10', 'Paperwork=10', 'Punctuality=5', 'Uniform=5', 'Checkout=5'],
  BONUS_TIERS: ['96=100', '93=60', '90=30'],
  RUNBACK_CREW_DEPTS: ['Delivery'],
  LOAD_CHECKS_FROM: '2026-11-23',
  CHECKOUT_FROM: '2026-11-20',
  SALES_LEAD_EMAILS: [],                  // Settings tab: Name=email, for damage reviews
  DEPT_EMAILS: [],                        // Settings tab: Department=email, for runback alerts
  RB_ALERT_WAREHOUSE: [],                 // Settings tab: warehouse manager(s), emailed on every runback
  RB_ALERT_LEADERSHIP: [],                // Settings tab: leadership, emailed on every runback
  WAREHOUSE_ADDRESS: '123 Warehouse Way, Springfield, USA',
  LABOR_WORDS: ['labor', 'set up', 'setup', 'set-up', 'install', 'full service'], // Settings tab: words on the schedule that mean our crew sets up (needs a floor plan)
  SITEMAP_REMIND_DAYS: 3,                // Settings tab: remind the sales lead this many days before a delivery with no site map
  PUSH_REMIND_HOUR: 18,                   // Settings tab: hour (0-23) the truck leads get a push for missing reports, time sheets, checkout // for "at the warehouse" on location taps
  DAMAGE_REVIEW_HOURS: 48,
  CHECKOUT_AFTER_HOURS: 18,                // Settings tab: Yes = a truck can't Start day until every job is loaded and verified
  ACCOUNTS_REQUIRED: false,               // Settings tab: Yes = everyone signs in with their own account (see 17 Accounts)
  PERSONAL_PINS: false,                    // true = everyone signs in with their own clock-in PIN instead of CREW_PIN
  PHOTO_FOLDER_NAME: 'Tentwell Job Report Photos',
  // Paste the Google Drive share link (or file ID) of the Tentwell logo here. Leave '' to show the "Tentwell" badge.
  LOGO_DRIVE_LINK: '',
  MORNING_CHECK_HOUR: 7,                   // trigger fires sometime between 7 and 8 AM
  EVENING_NUDGE_HOUR: 20,                  // trigger fires sometime between 8 and 9 PM
  LONG_DELAY_MINUTES: 240,
  // Crew scores: people need this many days worked in the month before they are ranked.
  MIN_DAYS_TO_RANK: 3,
  // "Didn't fill up" reasons that don't count against the crew (outside their control).
  FUEL_EXCUSES: ['Station closed', 'Fuel card problem', 'Didn’t need fuel'],
  // On-time: when crews are expected to clock in, unless the Start Times tab says otherwise for a date/person.
  DEFAULT_START_TIME: '9:00 AM',
  GRACE_MINUTES: 5,
  HOMEBASE_TAB: 'Homebase Import',
  // Homebase API (Job Reports > Homebase > Connect). The API key is stored privately in Script Properties, never in this code.
  HOMEBASE_API_BASE: 'https://api.joinhomebase.com',
  HOMEBASE_SYNC_DAYS: 7,                   // the morning sync re-checks this many past days (catches timecards edited in Homebase)
  LIVE_SYNC_FROM_HOUR: 6,                  // between these hours, today's clock-ins are pulled every 15 minutes
  LIVE_SYNC_TO_HOUR: 12,
  ATTENDANCE_TAB: 'Attendance',
  START_TIMES_TAB: 'Start Times',
  TIMELINE_TAB: 'Timeline',
  TRUCKS_TAB: 'Trucks',                    // the truck list: names shown in the app, other spellings, active, color
  GS_PROJECTS_TAB: 'GS Projects',          // paste the Goodshuffle Projects list download here
  GS_PAYMENTS_TAB: 'GS Payments',          // paste the Goodshuffle Client Activity (payments) export here
  SCORES_TAB: 'Scores',
  // How many days ahead crews can look on the calendar.
  LOOKAHEAD_DAYS: 14,
  // Load size from "load points" (see summarizeItems_). Below MID = Light, MID to LARGE = Mid, LARGE and up = Large.
  // Use Job Reports > Preview jobs for a date to see each job's points and adjust these.
  LOAD_MID: 20,
  LOAD_LARGE: 50,
  // Nightly archive: how long rows stay in the working tabs before moving to the archive spreadsheet.
  KEEP_STAMPS_DAYS: 60,
  KEEP_REPORTS_MONTHS: 25,
  KEEP_OTHER_MONTHS: 13,
  // Jobs whose Notes contain any of these phrases are NOT expected to have a report (case-insensitive).
  EXCLUDE_NOTE_PATTERNS: [],
  // Turn schedule cell colors (the legend in the Notes header) into labels crews can read.
  SHOW_COLOR_FLAGS: true,
  // Schedule columns (A = 1)
  COL: { JOB: 1, PAID: 2, DELPU: 6, PIC: 7, CREW_ITEMS: 8, ADDRESS: 9, NOTES: 10, CUST_ARRIVAL: 11, EMP_TIME: 12, LINK: 13 },
  // Column holding the day headers ("Tuesday 10/27"). The app scans only this column to find a day quickly.
  DAY_HEADER_COL: 8,
};

const REPORT_HEADERS = [
  'Submitted At', 'Job Date', 'Visit Key', 'Contract #', 'Job Name', 'Vehicle', 'Team', 'Crew (Schedule)',
  'Submitted By', 'Status', 'Not Completed Reason', 'Del/PU', 'Work Done', 'Crew Size', 'Site Conditions',
  'Ran Long', 'Outcome',
  'Delay Start', 'Delay End', 'Delay Minutes', 'Delay Time Source', 'Delay Reason', 'Delay Caused By',
  'Crew Waiting', 'Client Contact',
  'Runback Found', 'Runback Left Warehouse', 'Runback Arrived', 'Crew Wait for Runback (min)',
  'Runback Trip (min)', 'Runback Time Source', 'Runback Reason', 'Runback Department', 'Runback Items',
  'Runback Run By',
  'Damage Item', 'Damage Qty', 'Damage Type', 'Damage Cause',
  'Client Asked for Extra', 'Extra Details', 'Photos', 'Notes', 'Address', 'Filled Out At (Phone)',
  'Delivery Photos', 'Pickup Photos', 'Photo Skipped Reason', 'Job Photo Folder', 'Client ID',
  'Arrived On Site', 'Left Site', 'Minutes On Site', 'Site Time Source',
  'Report Type', 'Main Report Truck', // two trucks on one job: one Full report, the others 'Times only'
  'Tent Quality', 'Extra Equipment Left', 'Note for Pickup Team', 'Manager Approved',
  'Runback Caused By', 'Runback Client Note', 'Runback Billable', 'Runback Item Type', // Tentwell or Client; what the client said; bill the client for the trip?
];
const ROSTER_HEADERS = ['Name', 'Team', 'Active', 'Email', 'Homebase Name', 'Homebase ID'].concat(CONFIG.PERSONAL_PINS ? ['Clock-in PIN'] : []);
const ATTENDANCE_HEADERS = ['Week Of', 'Date', 'Person', 'Homebase Name', 'Expected Start', 'Clock In', 'Minutes Late', 'Status', 'Excused', 'Manager Note', 'Updated'];
const START_TIME_HEADERS = ['Date', 'Start Time', 'Person (blank = everyone)', 'Note'];
const STAMP_HEADERS = ['Stamped At', 'Visit Key', 'Field', 'Time'];
const STAMP_FIELDS = ['delayStart', 'delayEnd', 'rbFound', 'rbLeft', 'rbArrived', 'timeOut', 'timeIn', 'siteArrive', 'siteLeave'];
const SITE_FIELDS = ['siteArrive', 'siteLeave'];
const TIMELINE_HEADERS = ['Date', 'Vehicle', 'Crew', 'Stop', 'Job / Place', 'Contract #', 'Del/PU', 'Arrived', 'Left',
  'Drive To Here (min)', 'On Site (min)', 'Address', 'Time Source', 'Updated'];
const TRUCK_HEADERS = [
  'Date', 'Day Key', 'Vehicle', 'Team', 'Crew (Schedule)', 'Driver',
  'Time Out', 'Time Out Source', 'Mileage Out', 'Time In', 'Time In Source', 'Mileage In',
  'Miles Driven', 'Hours Out', 'Odometer Photos', 'Notes', 'Started At', 'Ended At',
  'Fueled Up', 'No Fuel Reason', 'Fuel Photo',
  'Truck Bed Photo', 'Truck Photo Skipped', 'Started By', 'Uniform Check',
  'Pauses', 'Paused (min)',
];

const INITIAL_ROSTER = [
  ['Alex', 'Truck'], ['Jordan', 'Truck'], ['Casey', 'Truck'], ['Riley', 'Truck'], ['Morgan', 'Truck'],
  ['Taylor', 'Truck'], ['Jamie', 'Truck'], ['Quinn', 'Truck'], ['Avery', 'Truck'], ['Drew', 'Truck'],
  ['Sam', 'Truck'],
  ['Robin', 'Decor'], ['Parker', 'Decor'], ['Skyler', 'Decor'], ['Reese', 'Decor'], ['Emerson', 'Decor'],
].map(function (r) { return [r[0], r[1], true, '']; });

const DAY_RE = /^\s*(mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,?\s+(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?\s*$/i;
const CONTRACT_RE = /\((\d{8,10})\)/;
const CONTRACT_FALLBACK_RE = /\b(\d{9})\b/;
