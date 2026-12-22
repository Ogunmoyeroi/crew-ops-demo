/* ============================== Warehouse: tent IDs ============================== */
/*
 * Every tent (or tent section) gets a permanent ID:
 *   One-piece tent:   TYPE-SIZE-###          FT-2040-001
 *   Section of a tent: TYPE-SIZE-PIECE-###   FT-4020-M-001 (male end), FT-4020-F-001 (female end), FT-4020-MD-001 (middle)
 *   TYPE  FT = Frame Tent, PT = Pole Tent, SCT = Sailcloth Tent, CT = Clear Top Tent, HPT = High Peak Tent
 *   SIZE  width then length in feet, as written, with no "x": 20x40 -> 2040, 40x20 -> 4020 (a different tent).
 *         A round tent with only one size (e.g. a 40' round) uses that number alone: PT-40-001.
 *   PIECE M = male end, F = female end, MD = middle section. Left out for one-piece tents.
 *   ###   counts up within each type + size + piece, starting at 001. Never reused, even after a tent is retired.
 * The team fills in Type, Width, Length and Piece on the Tents tab; Job Reports > Warehouse > Assign tent IDs writes the ID.
 * IDs are written as plain values (not formulas), so sorting or filtering the tab never changes them.
 */
const TENTS_TAB = 'Tents';
const TENT_TYPES = [['Frame Tent', 'FT'], ['Pole Tent', 'PT'], ['Sailcloth Tent', 'SCT'], ['Clear Top Tent', 'CT'], ['High Peak Tent', 'HPT']];
const TENT_STATUSES = ['Out', 'Returned', 'Dirty', 'Cleaning', 'Drying', 'Repair / Hold', 'Inspected', 'Ready', 'Staged', 'Retired'];
const TENT_PIECES = [['One piece', ''], ['Male end', 'M'], ['Female end', 'F'], ['Middle section', 'MD']];
const TENT_HEADERS = ['Tent ID', 'Type', 'Width (ft)', 'Length (ft)', 'Piece', 'Grade (1-4)', 'Status', 'Home Rack', 'Pieces / Kit notes', 'Notes', 'Counted By', 'Counted On', 'ID Assigned'];
const TENT_ID_RE = /^(FT|PT|SCT|CT|HPT)-(\d{2,6})(?:-(M|F|MD))?-(\d{3,})$/;
/** "Male end", "male", "M" -> "M"; blank or "One piece" -> "". Returns null when it can't tell. */
function tentPiece_(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s || /one|whole|single|full/.test(s)) return '';
  if (s === 'm' || /^male/.test(s)) return 'M';
  if (s === 'f' || /female/.test(s)) return 'F';
  if (s === 'md' || /mid/.test(s)) return 'MD';
  return null;
}

/** "Frame Tent", "frame", "FT" -> "FT". */
function tentPrefix_(type) {
  const s = String(type || '').trim().toLowerCase();
  if (!s) return '';
  for (let i = 0; i < TENT_TYPES.length; i++) {
    const name = TENT_TYPES[i][0].toLowerCase(), code = TENT_TYPES[i][1].toLowerCase();
    if (s === code || s === name || s === name.replace(' tent', '') || s.replace(/\s+/g, '') === name.replace(/\s+/g, '')) return TENT_TYPES[i][1];
  }
  if (/sail/.test(s)) return 'SCT';
  if (/clear/.test(s)) return 'CT';
  if (/high ?peak/.test(s)) return 'HPT';
  if (/frame/.test(s)) return 'FT';
  if (/pole/.test(s)) return 'PT';
  return '';
}
/** Width then length (feet), as written, no "x": 20 x 40 -> "2040", 40 x 20 -> "4020". Length blank -> width alone. */
function tentSizeCode_(w, l) {
  const num = function (v) { const s = String(v == null ? '' : v).replace(/[^\d.]/g, ''); return s === '' ? null : Number(s); };
  const a = num(w), b = num(l);
  if (a == null || !(a > 0) || a % 1) return '';
  if (b == null) return String(a);
  if (!(b > 0) || b % 1) return '';
  return String(a) + String(b);
}
function tentsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TENTS_TAB);
  const isNew = !sh;
  if (!sh) sh = ss.insertSheet(TENTS_TAB);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, TENT_HEADERS.length).setValues([TENT_HEADERS]);
  const head = sh.getRange(1, 1, 1, TENT_HEADERS.length);
  head.setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  const n = Math.max(sh.getMaxRows() - 1, 500);
  if (sh.getMaxRows() < 501) sh.insertRowsAfter(sh.getMaxRows(), 501 - sh.getMaxRows());
  const list = function (vals) { return SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(false).build(); };
  sh.getRange(2, 2, n, 1).setDataValidation(list(TENT_TYPES.map(function (t) { return t[0]; })));
  sh.getRange(2, 3, n, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(1, 300).setAllowInvalid(false)
    .setHelpText('Whole feet, e.g. 20 and 40. Leave Length blank for a round tent.').build());
  sh.getRange(2, 5, n, 1).setDataValidation(list(TENT_PIECES.map(function (t) { return t[0]; })));
  sh.getRange(2, 6, n, 1).setDataValidation(list(['1', '2', '3', '4']));
  sh.getRange(2, 7, n, 1).setDataValidation(list(TENT_STATUSES));
  sh.getRange(2, 12, n, 2).setNumberFormat('m/d/yyyy');
  sh.getRange(1, 1).setNote('Leave blank. Job Reports > Warehouse > Assign tent IDs fills it in (e.g. FT-2040-001). Never type or change an ID by hand.');
  sh.getRange(1, 3).setNote('Feet, whole numbers, width first as you’d say it: 20 x 40 -> 2040, 40 x 20 -> 4020 (a different tent).');
  sh.getRange(1, 5).setNote('One piece (leave blank) for tents that are a single top. For sectional tents, one row per section: Male end (M), Female end (F) or Middle section (MD).');
  sh.getRange(1, 6).setNote('1 = like new, 2 = good, 3 = fair (visible wear), 4 = poor / needs repair. Write the full definitions before the count.');
  if (isNew) {
    [160, 130, 80, 80, 120, 80, 110, 100, 220, 220, 110, 100, 110].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    try { sh.getRange(2, 1, n, 1).protect().setDescription('Tent IDs are assigned by the menu').setWarningOnly(true); } catch (e) { /* fine */ }
  }
  return sh;
}
function setupTentsMenu() {
  tentsSheet_().activate();
  SpreadsheetApp.getUi().alert('The Tents tab is ready.\n\nOne row per one-piece tent, and one row per section of a sectional tent (male end, female end, middle). Pick the Type, enter Width then Length in feet, pick the Piece, and fill in what you can (grade, status, home rack, who counted, date). Leave Tent ID blank.\n\nThen run Job Reports > Warehouse > Assign tent IDs.');
}

/** Gives every row that has a type and size (and no ID yet) the next ID for its type + size. Existing IDs never change. */
function assignTentIds() {
  const ui = SpreadsheetApp.getUi();
  const res = assignTentIds_();
  ui.alert(res.message);
}
function assignTentIds_() {
  const sh = tentsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { assigned: 0, message: 'No tents on the Tents tab yet. Add one row per tent (Type, Width, Length), then run this again.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const vals = sh.getRange(2, 1, last - 1, TENT_HEADERS.length).getValues();
    const maxNo = {};
    vals.forEach(function (r) {
      const m = String(r[0]).trim().toUpperCase().match(TENT_ID_RE);
      if (m) { const k = m[1] + '-' + m[2] + (m[3] ? '-' + m[3] : ''); maxNo[k] = Math.max(maxNo[k] || 0, Number(m[4])); }
    });
    const ids = [], stamps = [], problems = [], made = {};
    vals.forEach(function (r, i) {
      const row = i + 2;
      let id = String(r[0]).trim();
      let stamp = r[12];
      const blank = !String(r[1]).trim() && String(r[2]) === '' && String(r[3]) === '';
      if (!id && !blank) {
        const p = tentPrefix_(r[1]), sz = tentSizeCode_(r[2], r[3]), pc = tentPiece_(r[4]);
        if (!p) problems.push('Row ' + row + ': pick a Type (Frame, Pole, Sailcloth, Clear Top or High Peak).');
        else if (!sz) problems.push('Row ' + row + ': Width and Length must be whole feet (e.g. 20 and 40).');
        else if (pc === null) problems.push('Row ' + row + ': Piece should be One piece, Male end, Female end or Middle section.');
        else {
          const k = p + '-' + sz + (pc ? '-' + pc : '');
          maxNo[k] = (maxNo[k] || 0) + 1;
          id = k + '-' + ('00' + maxNo[k]).slice(-3);
          stamp = new Date();
          made[k] = (made[k] || 0) + 1;
        }
      }
      ids.push([id]);
      stamps.push([stamp]);
    });
    const count = Object.keys(made).reduce(function (s, k) { return s + made[k]; }, 0);
    if (count) {
      sh.getRange(2, 1, ids.length, 1).setValues(ids);
      sh.getRange(2, 13, stamps.length, 1).setValues(stamps);
    }
    const lines = Object.keys(made).sort().map(function (k) { return '  ' + k + '-###  × ' + made[k]; });
    let msg = count ? 'Assigned ' + count + ' new tent ID' + (count === 1 ? '' : 's') + ':\n' + lines.join('\n') : 'No new IDs to assign.';
    if (problems.length) msg += '\n\nNeeds fixing first (' + problems.length + '):\n' + problems.slice(0, 12).join('\n') + (problems.length > 12 ? '\n…and ' + (problems.length - 12) + ' more.' : '');
    try { if (count) mgrLog_('Assigned tent IDs', '', '', Session.getActiveUser().getEmail() || 'Sheet', count + ' new: ' + Object.keys(made).sort().join(', ')); } catch (e) { /* fine */ }
    return { assigned: count, made: made, problems: problems, message: msg };
  } finally { lock.releaseLock(); }
}

/** Finds duplicate IDs, IDs typed by hand in the wrong format, and IDs that no longer match the row's type or size. */
function checkTentIds() {
  const res = checkTentIds_();
  SpreadsheetApp.getUi().alert(res.message);
}
function checkTentIds_() {
  const sh = tentsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { issues: [], message: 'No tents yet.' };
  const vals = sh.getRange(2, 1, last - 1, TENT_HEADERS.length).getValues();
  const seen = {}, issues = [], bg = [];
  vals.forEach(function (r, i) {
    const row = i + 2, id = String(r[0]).trim();
    let bad = '';
    if (id) {
      const m = id.match(TENT_ID_RE);
      if (!m) bad = 'not in the TYPE-SIZE-### format';
      else {
        if (seen[id]) bad = 'same ID as row ' + seen[id];
        const p = tentPrefix_(r[1]), sz = tentSizeCode_(r[2], r[3]), pc = tentPiece_(r[4]);
        if (!bad && p && p !== m[1]) bad = 'ID says ' + m[1] + ' but Type is ' + r[1];
        if (!bad && sz && sz !== m[2]) bad = 'ID says size ' + m[2] + ' but the row says ' + sz;
        if (!bad && pc !== null && pc !== (m[3] || '')) bad = 'ID says ' + ({ M: 'male end', F: 'female end', MD: 'middle section' }[m[3]] || 'one piece') + ' but Piece is ' + (r[4] || 'blank (one piece)');
      }
      if (!seen[id]) seen[id] = row;
    } else if (String(r[1]).trim() || String(r[2]) !== '') bad = 'no ID yet (run Assign tent IDs)';
    if (bad) issues.push('Row ' + row + ' ' + (id || '') + ': ' + bad + '.');
    bg.push([bad ? '#fde2e1' : null]);
  });
  sh.getRange(2, 1, bg.length, 1).setBackgrounds(bg);
  const total = vals.filter(function (r) { return String(r[0]).trim(); }).length;
  // Sectional tents: male and female ends should pair up for each type + size.
  const ends = {};
  vals.forEach(function (r) { const m = String(r[0]).trim().match(TENT_ID_RE); if (m && (m[3] === 'M' || m[3] === 'F') && String(r[6]) !== 'Retired') { const k = m[1] + '-' + m[2]; ends[k] = ends[k] || { M: 0, F: 0 }; ends[k][m[3]]++; } });
  const pairs = Object.keys(ends).sort().filter(function (k) { return ends[k].M !== ends[k].F; }).map(function (k) { return k + ': ' + ends[k].M + ' male end' + (ends[k].M === 1 ? '' : 's') + ', ' + ends[k].F + ' female end' + (ends[k].F === 1 ? '' : 's'); });
  const pairTxt = pairs.length ? '\n\nEnds that don’t pair up (worth a recount):\n' + pairs.join('\n') : '';
  return { issues: issues, pairs: pairs, message: (issues.length ? issues.length + ' problem' + (issues.length === 1 ? '' : 's') + ' (highlighted in red on the Tents tab):\n\n' + issues.slice(0, 15).join('\n') + (issues.length > 15 ? '\n…and ' + (issues.length - 15) + ' more.' : '') +
    '\n\nIf a tagged tent was entered wrong, don’t change its ID: set its Status to Retired, note “entry error”, and add a new row for it.'
    : 'All ' + total + ' tent IDs look good: no duplicates, and every ID matches its type, size and piece.') + pairTxt };
}
