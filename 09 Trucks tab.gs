/* ============================== Trucks tab (fleet list) ============================== */
/*
 * One place to manage trucks. Each row: the name shown in the app, other spellings the office types on
 * the schedule ("3 bison", "Bison"), Active, and an optional color. The schedule sheet is never changed;
 * the app just maps whatever is typed to the truck's name. To rename a truck, change its name and put the
 * old name under "Also typed as": past reports, time sheets and photos are moved to the new name.
 * To retire a truck, untick Active (its history stays).
 */
const FLEET_HEADERS = ['Truck Name (shown in app)', 'Also typed as (comma separated)', 'Active', 'Color (optional, e.g. #1f6feb)', 'Notes',
  'New ID (from Jan 1, 2027)', 'Kind', 'Former name'];
let FLEET_MEMO = null;
function normTruck_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }

function readFleet_() {
  if (FLEET_MEMO) return FLEET_MEMO;
  CANON_MEMO = {};
  const cache = CacheService.getScriptCache();
  const hit = cache.get('fleet');
  if (hit) { try { return (FLEET_MEMO = JSON.parse(hit)); } catch (e) { /* rebuild */ } }
  const out = { list: [], map: {} };
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TRUCKS_TAB);
  if (sh && sh.getLastRow() > 1) {
    const w = Math.max(5, Math.min(FLEET_HEADERS.length, sh.getLastColumn()));
    sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues().forEach(function (r) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const aliases = String(r[1] || '').split(',').map(function (x) { return x.trim(); }).filter(String);
      const active = r[2] === true || /^(y|yes|true|x)$/i.test(String(r[2]));
      const color = /^#[0-9a-f]{6}$/i.test(String(r[3]).trim()) ? String(r[3]).trim() : '';
      out.list.push({ name: name, aliases: aliases, active: active, color: color, notes: String(r[4] || '').trim(), newId: String(r[5] || '').trim(), kind: String(r[6] || '').trim(), former: String(r[7] || '').trim() });
      [name].concat(aliases).forEach(function (a) { const n = normTruck_(a); if (n && !out.map[n]) out.map[n] = name; });
    });
  }
  try { cache.put('fleet', JSON.stringify(out), 600); } catch (e) { /* fine */ }
  return (FLEET_MEMO = out);
}
/**
 * The truck a schedule header means. Exact match on a name or "Also typed as" spelling first; otherwise,
 * if a truck's name appears anywhere in the text ("3 Bison / Rover / Bug", "Bison + Penske Nitro",
 * "8 Bison"), that's the truck (the first one mentioned wins). Leading numbers are optional, so "Bison"
 * finds "3 Bison". Text with no truck name in it stays as typed.
 */
let CANON_MEMO = {};
function canonicalTruck_(raw) {
  raw = String(raw || '').trim();
  if (!raw) return raw;
  if (CANON_MEMO[raw] !== undefined) return CANON_MEMO[raw];
  const fleet = readFleet_();
  const n = normTruck_(raw);
  if (fleet.map[n]) return (CANON_MEMO[raw] = fleet.map[n]);
  // A truck mentioned anywhere wins over a trailer ("101 Comet Drifter", "PT1 + TR3": the pickup pulls the trailer).
  const hits = truckMentions_(n, fleet);
  const best = hits.filter(function (h) { return !h.trailer; })[0] || hits[0];
  return (CANON_MEMO[raw] = best ? best.name : raw);
}
function isTrailer_(t) { return /trailer/i.test(String(t && t.kind || '')); }
/** Fleet entries named in a schedule header, first mentioned first: [{ name, pos, len, trailer }]. */
function truckMentions_(n, fleet) {
  const best = {};
  fleet.list.forEach(function (t) {
    const kws = [t.name, t.name.replace(/^\s*\d+\s+/, '')].concat(t.aliases)
      .map(normTruck_).filter(function (k) { return k && !/^\d+$/.test(k); });
    kws.forEach(function (k) {
      const m = (' ' + n + ' ').indexOf(' ' + k + ' ');
      if (m === -1) return;
      const b = best[t.name];
      if (!b || m < b.pos || (m === b.pos && k.length > b.len)) best[t.name] = { pos: m, len: k.length, name: t.name, trailer: isTrailer_(t) };
    });
  });
  return Object.keys(best).map(function (k) { return best[k]; }).sort(function (a, b) { return a.pos - b.pos || b.len - a.len; });
}
/** The trailer a schedule header says the truck is pulling ("101 Comet Drifter" -> Drifter), or ''. */
function trailerIn_(raw) {
  const fleet = readFleet_();
  const hits = truckMentions_(normTruck_(raw), fleet);
  const truck = hits.filter(function (h) { return !h.trailer; })[0];
  const tr = hits.filter(function (h) { return h.trailer; })[0];
  return truck && tr ? tr.name : '';
}
/** Through March 2027, after the switch: { 'BT1': 'Falcon' } so the app can show "BT1 · Falcon" while people learn the IDs. */
function fleetFormer_() {
  const out = {};
  if (!PropertiesService.getScriptProperties().getProperty('FLEET_SWITCHED')) return out;
  if (dateKey_(new Date()) >= FLEET_FORMER_UNTIL) return out;
  readFleet_().list.forEach(function (t) { if (t.former && t.former !== t.name) out[t.name] = t.former; });
  return out;
}
function fleetColors_() {
  const o = {};
  readFleet_().list.forEach(function (t) { if (t.color) o[t.name] = t.color; });
  return o;
}

function setupFleet_() {
  const ss = SpreadsheetApp.getActive();
  const existed = !!ss.getSheetByName(CONFIG.TRUCKS_TAB);
  const sh = ensureSheet_(ss, CONFIG.TRUCKS_TAB, FLEET_HEADERS);
  ensureHeaders_(sh, FLEET_HEADERS);
  if (!existed) {
    sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 260); sh.setColumnWidth(4, 190); sh.setColumnWidth(5, 260);
    syncFleetFromSchedule_();
  }
}

/** Adds any truck name on the schedule (last 30 days to 2 weeks ahead) that isn't on the Trucks tab yet. */
function syncFleetFromSchedule_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.TRUCKS_TAB);
  if (!sh) return [];
  FLEET_MEMO = null;
  CacheService.getScriptCache().remove('fleet');
  const fleet = readFleet_();
  const today = new Date();
  const sched = readSchedule_(dateKey_(addDays_(today, -30)), dateKey_(addDays_(today, CONFIG.LOOKAHEAD_DAYS)));
  const seen = {};
  Object.keys(sched).forEach(function (dk) {
    sched[dk].vehicles.forEach(function (v) {
      const typed = v.typed || v.vehicle;
      if (!typed || !/[a-z]/i.test(typed) || !normTruck_(typed) || fleet.map[normTruck_(typed)] || seen[normTruck_(typed)]) return; // "??" is not a truck
      if (canonicalTruck_(typed) !== typed) return; // contains a known truck's name: that's the truck
      seen[normTruck_(typed)] = typed;
    });
  });
  const added = Object.keys(seen).map(function (k) { return seen[k]; }).sort();
  if (added.length) {
    const start = sh.getLastRow() + 1;
    const stamp = Utilities.formatDate(today, tz_(), 'M/d');
    sh.getRange(start, 1, added.length, 5).setValues(added.map(function (n) { return [n, '', true, '', 'Added from the schedule ' + stamp]; }));
    sh.getRange(start, 3, added.length, 1).insertCheckboxes();
    sh.getRange(start, 3, added.length, 1).setValue(true);
    CacheService.getScriptCache().remove('fleet');
    FLEET_MEMO = null;
  }
  return added;
}

/**
 * Moves stored data (reports, time sheets, live taps, timeline, truck switches) from any name that now maps
 * to a different truck name, so renames and spelling fixes don't leave history behind.
 */
function migrateTruckNames_() {
  FLEET_MEMO = null;
  CacheService.getScriptCache().remove('fleet');
  const fleet = readFleet_();
  if (!fleet.list.length) return { changed: 0 };
  const fix = function (v) { if (!v) return null; const c = canonicalTruck_(String(v)); return c && c !== v ? c : null; };
  const fixKey = function (k, vehAt) {
    const parts = String(k).split('|');
    if (parts.length <= vehAt) return null;
    const veh = parts.slice(vehAt).join('|');
    const c = fix(veh);
    return c ? parts.slice(0, vehAt).concat([c]).join('|') : null;
  };
  let changed = 0;
  const ss = SpreadsheetApp.getActive();
  const rewrite = function (tab, cols) {
    const sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    cols.forEach(function (c) {
      const idx = hdr.indexOf(c.header);
      if (idx === -1) return;
      const rng = sh.getRange(2, idx + 1, sh.getLastRow() - 1, 1);
      const vals = rng.getValues();
      let n = 0;
      vals.forEach(function (r) { const nv = c.fn(r[0]); if (nv !== null && nv !== undefined && nv !== r[0]) { r[0] = nv; n++; } });
      if (n) { rng.setValues(vals); changed += n; }
    });
  };
  rewrite(CONFIG.REPORTS_TAB, [{ header: 'Vehicle', fn: fix }, { header: 'Visit Key', fn: function (k) { return fixKey(k, 2); } }]);
  rewrite(CONFIG.TRUCK_LOG_TAB, [{ header: 'Vehicle', fn: fix }, { header: 'Day Key', fn: function (k) { return /^RESET\|/.test(String(k)) ? null : fixKey(k, 1); } }]);
  rewrite(CONFIG.STAMPS_TAB, [{ header: STAMP_HEADERS[1], fn: function (k) { return /^TRUCK\|/.test(String(k)) ? fixKey(k, 2) : fixKey(k, 2); } }]);
  rewrite(CONFIG.TIMELINE_TAB, [{ header: 'Vehicle', fn: fix }]);
  // Added since: every other tab that saves a truck name or a key with one in it.
  const k2 = function (k) { return fixKey(k, 2); };
  rewrite(HANDOFF_TAB, [{ header: 'Visit Key', fn: k2 }, { header: 'Vehicle', fn: fix }]);
  rewrite(RB_TAB, [{ header: 'Job Key', fn: k2 }, { header: 'Truck', fn: fix }]);
  rewrite(LC_TAB, [{ header: 'Visit Key', fn: k2 }, { header: 'Truck', fn: fix }]);
  rewrite(CO_TAB, [{ header: 'Day Key', fn: function (k) { return fixKey(k, 1); } }, { header: 'Truck', fn: fix }]);
  rewrite(DMG_TAB, [{ header: 'Visit Key', fn: k2 }, { header: 'Truck', fn: fix }]);
  rewrite(VID_TAB, [{ header: 'Visit Key', fn: k2 }, { header: 'Vehicle', fn: fix }]);
  rewrite('Score Adjustments', [{ header: 'Truck', fn: fix }]);
  rewrite(TL_TAB, [{ header: 'Job Key', fn: k2 }, { header: 'Ref', fn: function (k) { return /^\d{4}-\d{2}-\d{2}\|/.test(String(k)) ? k2(k) : null; } }]);
  // Linxup GPS: which tracker is on which truck.
  try {
    const p = PropertiesService.getScriptProperties();
    const lx = JSON.parse(p.getProperty(LX_MAP_PROP) || '{}');
    let n = 0;
    Object.keys(lx).forEach(function (id) { const c = fix(lx[id]); if (c) { lx[id] = c; n++; } });
    if (n) { p.setProperty(LX_MAP_PROP, JSON.stringify(lx)); CacheService.getScriptCache().remove('lxtrucks'); changed += n; }
  } catch (e) { console.error('Linxup links: ' + e); }
  const sw = truckSwitches_();
  let swChanged = false;
  const nsw = {};
  Object.keys(sw).forEach(function (k) {
    const nk = fixKey(k, 2) || k;
    const nv = fix(sw[k]) || sw[k];
    if (nk !== k || nv !== sw[k]) swChanged = true;
    if (normTruck_(nk.split('|').slice(2).join('|')) !== normTruck_(nv)) nsw[nk] = nv;
  });
  if (swChanged) { saveTruckSwitches_(nsw); changed++; }
  if (changed) {
    const c = CacheService.getScriptCache();
    ['scoreboard', 'handoff', 'calendar'].forEach(function (k) { c.remove(k); });
    clearMgrCache_();
    try { rebuildHandoffIndex_(); } catch (e) { forgetHandoff_(); }
    try { bumpVersion_(); bumpVersion_('activity'); } catch (e) { /* later */ }
  }
  return { changed: changed };
}

function fleetSyncMenu() {
  setupFleet_();
  const added = syncFleetFromSchedule_();
  SpreadsheetApp.getUi().alert(added.length
    ? 'Added ' + added.length + ' truck name(s) from the schedule:\n- ' + added.join('\n- ') +
      '\n\nIf one is just a different spelling of a truck already listed, delete its row and add the spelling to that truck\'s "Also typed as" column.'
    : 'Every truck name on the schedule is already on the Trucks tab.');
}
function fleetApplyMenu() {
  const r = migrateTruckNames_();
  SpreadsheetApp.getUi().alert(r.changed ? 'Updated ' + r.changed + ' saved entries to the current truck names.' : 'Everything already uses the current truck names.');
}

/* ---------- 2027 fleet IDs (Fleet Organization & Renaming meeting, Dec 2, 2026) ---------- */
/*
 * Box trucks are numbered in preferred operational order (BT1-BT4), then pickups (PT), trailers (TR), the utility
 * trailer (UT1), utility van (UV1) and office car (OC1), so the same short ID is used on the schedule, paperwork,
 * fuel cards and the vinyl on the truck. Until the switch the app keeps today's names and already understands the
 * new IDs on the schedule ("BT1" = 8 Falcon). On FLEET_SWITCH_DATE the 2 AM job makes the new ID each truck's name,
 * keeps the old one under "Also typed as", and moves every saved record (2026 included) to the new ID.
 * Through March the app shows "BT1 · Falcon". Trailers ride with the truck pulling them ("PT1 + TR3" counts for PT1).
 */
const FLEET_SWITCH_DATE = '2027-01-01';
const FLEET_FORMER_UNTIL = '2027-04-01';
const FLEET_PLAN_2027 = [
  // [name used until the switch, also typed as, new ID, kind, former name]
  ['8 Falcon', ['8 Lease', 'Falcon'], 'BT1', 'Box truck', 'Falcon'],
  ['2 Atlas', ['Atlas', 'Big Atlas'], 'BT2', 'Box truck', 'Atlas'],
  ['1 Titan', ['Titan'], 'BT3', 'Box truck', 'Titan'],
  ['3 Bison', ['Bison'], 'BT4', 'Box truck', 'Bison'],
  ['101 Comet', ['Comet', 'Blue Comet'], 'PT1', 'Pickup truck', 'Comet'],
  ['Ranger', [], 'PT2', 'Pickup truck', 'Ranger'],
  ['Summit', [], 'PT3', 'Pickup truck', 'Summit'],
  ['Scout', [], 'PT4', 'Pickup truck', 'Scout'],
  ['Hauler', [], 'TR1', 'Trailer', 'Hauler'],
  ['Prairie', [], 'TR2', 'Trailer', 'Prairie'],
  ['Drifter', [], 'TR3', 'Trailer', 'Drifter'],
  ['Utility trailer', [], 'UT1', 'Utility trailer', ''],
  ['Van', ['Utility van'], 'UV1', 'Utility van', 'Van'],
  ['Sprout', [], 'OC1', 'Office car', 'Sprout'],
];
/** The color the app gives a truck with no color set (same as the phones work it out), so renaming keeps colors. */
function hashTruckColor_(name) {
  const C = ['#1f6feb', '#d9480f', '#2b8a3e', '#7e22ce', '#c2255c', '#0b7285', '#b35c00', '#364fc7', '#5f3dc4', '#087f5b'];
  let h = 0;
  String(name).split('').forEach(function (c) { h = (h * 31 + c.charCodeAt(0)) >>> 0; });
  return C[h % C.length];
}
function writeFleetRows_(sh, rows) {
  ensureHeaders_(sh, FLEET_HEADERS);
  const w = FLEET_HEADERS.length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(w, sh.getLastColumn())).clearContent().clearDataValidations();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, w).setValues(rows);
    sh.getRange(2, 3, rows.length, 1).insertCheckboxes();
    rows.forEach(function (r, i) { sh.getRange(i + 2, 3).setValue(r[2] === true); });
  }
  CacheService.getScriptCache().remove('fleet');
  FLEET_MEMO = null;
  CANON_MEMO = {};
}
/**
 * One time: tidies the Trucks tab for the 2027 IDs. Planned trucks get their new ID, kind and former name (and the
 * ID as a spelling the schedule may use). Rows that are just "??", or another truck's name plus something
 * ("Comet Drifter", "Rover +lift"), are removed; their saved records move to that truck tonight.
 * Rentals and anything else stay. Colors are kept.
 */
function fleetPlan2027_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FLEET_PLAN_2027')) return false;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return false;
  try {
    if (props.getProperty('FLEET_PLAN_2027')) return false;
    const ss = SpreadsheetApp.getActive();
    const sh = ensureSheet_(ss, CONFIG.TRUCKS_TAB, FLEET_HEADERS);
    FLEET_MEMO = null; CacheService.getScriptCache().remove('fleet');
    const old = readFleet_().list;
    const byNorm = {};
    old.forEach(function (t) { byNorm[normTruck_(t.name)] = t; t.aliases.forEach(function (a) { if (!byNorm[normTruck_(a)]) byNorm[normTruck_(a)] = t; }); });
    const rows = [], words = [];
    const plannedNames = FLEET_PLAN_2027.map(function (p) { return normTruck_(p[0]); });
    FLEET_PLAN_2027.forEach(function (p) {
      const was = byNorm[normTruck_(p[0])] || null;
      const aliases = [];
      // Old spellings carry over, except another planned truck's name (Hauler was listed under Comet: it's TR1).
      p[1].concat(was && normTruck_(was.name) === normTruck_(p[0]) ? was.aliases : []).concat([p[2]]).forEach(function (a) {
        const k = normTruck_(a);
        if (k && k !== normTruck_(p[0]) && plannedNames.indexOf(k) === -1 && aliases.map(normTruck_).indexOf(k) === -1) aliases.push(a);
      });
      rows.push([p[0], aliases.join(', '), was ? was.active : true, (was && was.color) || hashTruckColor_(p[0]), 'ID ' + p[2] + ' from Jan 1, 2027 (fleet meeting 12/2/2026)', p[2], p[3], p[4]]);
      [p[0]].concat(aliases).forEach(function (a) { const k = normTruck_(a).replace(/^\d+\s+/, ''); if (k && !/^\d+$/.test(k)) words.push(k); });
    });
    const planned = {};
    FLEET_PLAN_2027.forEach(function (p) { planned[normTruck_(p[0])] = true; });
    const kept = [];
    old.forEach(function (t) {
      const n = normTruck_(t.name);
      if (planned[n] || !/[a-z]/i.test(t.name) || !n) return;                                   // planned, or "??"
      if (words.some(function (k) { return (' ' + n + ' ').indexOf(' ' + k + ' ') !== -1; })) return; // "Comet Drifter": that truck
      kept.push(t);
    });
    // A kept row that is another kept row's name plus something ("Rover +lift") folds into it.
    const out = kept.filter(function (t) {
      const n = normTruck_(t.name);
      return !kept.some(function (o) { const k = normTruck_(o.name); return o !== t && k && k !== n && (' ' + n + ' ').indexOf(' ' + k + ' ') !== -1; });
    });
    out.forEach(function (t) { rows.push([t.name, t.aliases.join(', '), t.active, t.color, /^Added from the schedule/.test(t.notes || '') ? '' : (t.notes || ''), '', /penske|nitro|rental|lease/i.test(t.name) ? 'Rental' : '', '']); });
    writeFleetRows_(sh, rows);
    props.setProperty('FLEET_PLAN_2027', dateKey_(new Date()));
    props.setProperty('FLEET_MIGRATE_PENDING', '1'); // records under the removed rows move to their truck at 2 AM
    try { mgrLog_('Trucks tab set up for 2027 IDs', '', '', '', 'was ' + old.length + ' rows, now ' + rows.length); } catch (e) { /* fine */ }
    return true;
  } finally { lock.releaseLock(); }
}
/** On the switch date (2 AM job), or when the Owner says so: new IDs become the names, and every record moves. */
function fleetSwitch_(force) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FLEET_SWITCHED')) return false;
  if (!force && dateKey_(new Date()) < FLEET_SWITCH_DATE) return false;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.TRUCKS_TAB);
  if (!sh) return false;
  FLEET_MEMO = null; CacheService.getScriptCache().remove('fleet');
  const list = readFleet_().list;
  const rows = list.map(function (t) {
    if (!t.newId || normTruck_(t.newId) === normTruck_(t.name)) return [t.name, t.aliases.join(', '), t.active, t.color, '', t.newId, t.kind, t.former];
    const aliases = [t.name].concat(t.aliases).filter(function (a) { return normTruck_(a) !== normTruck_(t.newId); });
    return [t.newId, aliases.join(', '), t.active, t.color || hashTruckColor_(t.name), 'Formerly ' + (t.former || t.name), t.newId, t.kind, t.former || t.name.replace(/^\d+\s+/, '')];
  });
  writeFleetRows_(sh, rows);
  props.setProperty('FLEET_SWITCHED', dateKey_(new Date()));
  props.setProperty('FLEET_MIGRATE_PENDING', '1');
  try { mgrLog_('Trucks switched to 2027 IDs', '', '', '', rows.filter(function (r) { return r[5]; }).map(function (r) { return r[7] + ' = ' + r[0]; }).join(', ')); } catch (e) { /* fine */ }
  return true;
}
/** Runs from the 2 AM job: the switch when it's due, then moving saved records to the current names. */
function fleetNightly_() {
  try { fleetPlan2027_(); } catch (e) { console.error('Fleet plan: ' + e); }
  try { fleetSwitch_(false); } catch (e) { console.error('Fleet switch: ' + e); }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FLEET_MIGRATE_PENDING')) return;
  const r = migrateTruckNames_();
  props.deleteProperty('FLEET_MIGRATE_PENDING');
  if (r.changed) try { mgrLog_('Moved saved records to the current truck names', '', '', '', r.changed + ' entries'); } catch (e) { /* fine */ }
}
