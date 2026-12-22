/* ============================== Personal clock-in PINs ============================== */
/*
 * Each person signs in to the app with their own clock-in PIN (the one they use in Homebase), so every
 * report and time sheet is tied to who sent it. PINs are typed into the Crew Roster "Clock-in PIN" column
 * (or pulled from Homebase); the script immediately swaps the number for "✓ set" and keeps only a
 * scrambled (hashed) copy, so PINs are never readable in the sheet.
 */
const PIN_SALT = 'tentwell-crew|';
let hbPinsById_ = {};

function pinHash_(pin) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, PIN_SALT + String(pin).trim(), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
function crewPins_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CREW_PINS') || '{}'); } catch (e) { return {}; }
}
function saveCrewPins_(map) { PropertiesService.getScriptProperties().setProperty('CREW_PINS', JSON.stringify(map)); }
function crewPinsOn_() { return !!CONFIG.PERSONAL_PINS && Object.keys(crewPins_()).length > 0; }

/** Registers one person's PIN. Returns '' or an error message. */
function setCrewPin_(map, name, pin) {
  const h = pinHash_(pin);
  if (map[h] && map[h] !== name) return '✗ already used by ' + map[h];
  Object.keys(map).forEach(function (k) { if (map[k] === name) delete map[k]; });
  map[h] = name;
  return '';
}

/** Turns any PINs typed into the roster into hashes; a cleared cell removes that person's PIN. */
function processRosterPins_() {
  if (!CONFIG.PERSONAL_PINS) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.ROSTER_TAB);
  if (!sh || sh.getLastRow() < 2) return;
  ensureHeaders_(sh, ROSTER_HEADERS);
  const col = ROSTER_HEADERS.indexOf('Clock-in PIN') + 1;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, col).getDisplayValues();
  const map = crewPins_();
  let changed = false;
  vals.forEach(function (r, i) {
    const name = String(r[0]).trim();
    const cell = String(r[col - 1]).trim();
    if (!name) return;
    if (/^\d{3,8}$/.test(cell)) {
      const err = setCrewPin_(map, name, cell);
      sh.getRange(i + 2, col).setValue(err || '✓ set');
      changed = changed || !err;
    } else if (!cell) {
      Object.keys(map).forEach(function (k) { if (map[k] === name) { delete map[k]; changed = true; } });
    }
  });
  if (changed) saveCrewPins_(map);
}

function importHomebasePins_(sh) {
  if (!CONFIG.PERSONAL_PINS) return 0;
  const ids = Object.keys(hbPinsById_);
  if (!ids.length) return 0;
  const col = ROSTER_HEADERS.indexOf('Clock-in PIN') + 1;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, col).getDisplayValues();
  const map = crewPins_();
  let n = 0;
  vals.forEach(function (r, i) {
    const name = String(r[0]).trim(), id = String(r[5]).trim();
    if (!name || !id || !hbPinsById_[id]) return;
    const err = setCrewPin_(map, name, hbPinsById_[id]);
    sh.getRange(i + 2, col).setValue(err || '✓ set (Homebase)');
    if (!err) n++;
  });
  saveCrewPins_(map);
  return n;
}

