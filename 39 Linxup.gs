/* ============================== Linxup truck GPS ============================== */
/*
 * The trucks carry Linxup GPS trackers. With the account's API key (Owner: App settings > Connections), the app
 * reads Linxup's Stops report for a day (every engine-off or idling stop: when it began and ended and where) and
 * matches each truck's stops to its jobs' addresses. The job report then shows when the truck really got to and
 * left each job, next to the crew's Arrived and Leaving site taps, and flags taps that don't match the truck.
 * The key is kept in Script Properties (never in a sheet). Linxup trackers are linked to the app's trucks by
 * name (from the Trucks tab), and the Owner can fix any link. Docs: api.linxup.com/pullapi (v3).
 */
const LX_BASE = 'https://api.linxup.com/pullapi/api/v3';
const LX_KEY_PROP = 'LINXUP_KEY';
const LX_MAP_PROP = 'LINXUP_TRUCKS';    // { trackerId: 'Truck name' } set by hand (wins over the name match)
const LX_SITE_MI = 0.25;                // a stop this close to the job address is "at the job"
const LX_TAP_OFF_MIN = 15;              // a tap this far from the truck's GPS time is flagged

function lxKey_() { return PropertiesService.getScriptProperties().getProperty(LX_KEY_PROP) || ''; }
function lxOn_() { return !!lxKey_(); }

/** A JWT for the API (Linxup's are good for 15 minutes; cached for 13). */
function lxJwt_(key) {
  const cache = CacheService.getScriptCache();
  if (!key) { const hit = cache.get('lxjwt'); if (hit) return hit; }
  const k = key || lxKey_();
  if (!k) throw new Error('Linxup isn’t connected.');
  const r = UrlFetchApp.fetch(LX_BASE + '/jwts', { method: 'post', headers: { 'x-api-key': k }, muteHttpExceptions: true });
  const code = r.getResponseCode();
  const jwt = String(r.getContentText() || '').trim().replace(/^"|"$/g, '');
  if (code !== 200 || jwt.split('.').length < 2) throw new Error(code === 401 || code === 403 ? 'Linxup didn’t accept that API key.' : 'Linxup didn’t answer (' + code + ').');
  if (!key) cache.put('lxjwt', jwt, 780);
  return jwt;
}
/** GET a v3 list, every page. */
function lxGet_(path, params, jwt) {
  const token = jwt || lxJwt_();
  const out = [];
  for (let page = 0; page < 25; page++) {
    const q = Object.keys(params || {}).map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).concat(['page=' + page]).join('&');
    const r = UrlFetchApp.fetch(LX_BASE + path + '?' + q, { headers: { Authorization: 'Bearer ' + token, Accept: 'application/json' }, muteHttpExceptions: true });
    const code = r.getResponseCode();
    if (code === 401 && !jwt) { CacheService.getScriptCache().remove('lxjwt'); throw new Error('Linxup sign-in expired. Try again.'); }
    if (code === 404 && page) break;
    if (code !== 200) throw new Error('Linxup ' + path + ' answered ' + code + '.');
    let arr;
    try { arr = JSON.parse(r.getContentText() || '[]'); } catch (e) { arr = []; }
    if (!Array.isArray(arr)) arr = (arr && (arr.data || arr.items || arr.content)) || [];
    if (!arr.length) break;
    out.push.apply(out, arr);
    if (arr.length < 50) break;
  }
  return out;
}

/** Linxup trackers with the truck each one is linked to: [{ id, name, asset, truck, auto }]. */
function lxTrackers_(jwt) {
  let saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(LX_MAP_PROP) || '{}'); } catch (e) { saved = {}; }
  const fleet = readFleet_().list.map(function (t) { return t.name; });
  return lxGet_('/trackers', {}, jwt).filter(function (t) { return t && t.trackerId != null && t.statusCode !== 'INA'; }).map(function (t) {
    const id = String(t.trackerId), name = String(t.name || ''), asset = t.asset ? [t.asset.year, t.asset.make, t.asset.model].filter(Boolean).join(' ') : '';
    let truck = saved[id] != null ? saved[id] : '', auto = false;
    if (saved[id] == null) {
      [name].some(function (s) { const c = s ? canonicalTruck_(s) : ''; if (c && fleet.indexOf(c) !== -1) { truck = c; auto = true; return true; } return false; });
    }
    return { id: id, name: name, asset: asset, truck: truck, auto: auto };
  });
}
/** { 'Truck name': trackerId } for the linked trackers (cached 30 minutes). */
function lxTruckIds_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('lxtrucks');
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const out = {};
  lxTrackers_().forEach(function (t) { if (t.truck && !out[t.truck]) out[t.truck] = t.id; });
  try { cache.put('lxtrucks', JSON.stringify(out), 1800); } catch (e) { /* fine */ }
  return out;
}

/** Every linked truck's stops on one day: { 'Truck name': [{ b: 'HH:mm', e: 'HH:mm', bm, em, lat, lng }] }. Cached (today 10 min, past days 6 hours). */
function lxStops_(dk) {
  if (!lxOn_()) return null;
  const cache = CacheService.getScriptCache();
  const ck = 'lxstops:' + dk;
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* fetch again */ } }
  const ids = lxTruckIds_();
  const byId = {};
  Object.keys(ids).forEach(function (t) { byId[ids[t]] = t; });
  const out = {};
  if (Object.keys(byId).length) {
    const start = keyToDate_(dk).getTime();
    const end = Math.min(start + 86400000, Date.now());
    const hm = function (ms) { return Utilities.formatDate(new Date(ms), tz_(), 'HH:mm'); };
    lxGet_('/stops', { startDate: start, endDate: end, trackerIds: Object.keys(byId).join(',') }).forEach(function (s) {
      const id = String((s.tracker && s.tracker.trackerId) || s.trackerId || '');
      const truck = byId[id];
      if (!truck || s.latitude == null || !s.beginDate) return;
      const em = s.endDate || Date.now();
      (out[truck] = out[truck] || []).push({ b: hm(s.beginDate), e: s.endDate ? hm(s.endDate) : '', bm: s.beginDate, em: em, lat: Number(s.latitude), lng: Number(s.longitude) });
    });
    Object.keys(out).forEach(function (t) { out[t].sort(function (a, b) { return a.bm - b.bm; }); });
  }
  try { cache.put(ck, JSON.stringify(out), dk === dateKey_(new Date()) ? 600 : 21600); } catch (e) { /* too big for the cache: fine */ }
  return out;
}

/**
 * When the truck got to and left each job, from its Linxup stops: { visitKey: { arrive, leave, mi } }.
 * jobs = [{ key, vehicle, address }]. Back-to-back stops at the same site count as one visit; the first visit wins.
 */
function lxVisits_(dk, jobs) {
  const stops = lxStops_(dk);
  if (!stops) return null;
  const out = {};
  jobs.forEach(function (j) {
    const list = stops[j.vehicle] || [];
    if (!list.length || !j.address) return;
    const site = geo_(j.address);
    if (!site) return;
    let first = -1, last = -1, mi = null;
    for (let i = 0; i < list.length; i++) {
      const d = milesBetween_(site, list[i]);
      if (d != null && d <= LX_SITE_MI) {
        if (first === -1) { first = i; mi = d; }
        last = i;
      } else if (first !== -1) break; // drove away
    }
    if (first === -1) { out[j.key] = { none: true }; return; }
    out[j.key] = { arrive: list[first].b, leave: list[last].e, mi: mi };
  });
  return out;
}
/** "12 min before the truck got there" / "" when the tap and the GPS agree. */
function lxTapNote_(tap, gps, what) {
  const t = hmMin_(tap), g = hmMin_(gps);
  if (t == null || g == null) return '';
  const d = t - g;
  if (Math.abs(d) < LX_TAP_OFF_MIN) return '';
  return 'Crew tapped ' + what + ' ' + Math.abs(d) + ' min ' + (d < 0 ? 'before' : 'after') + ' the truck ' + (what === 'Arrived' ? 'got there' : 'left');
}

/* ---------- Owner: connect Linxup and link its trackers to trucks ---------- */
function getLinxup(tok) {
  ownerOnly_(tok);
  const on = lxOn_();
  const out = { on: on, trucks: readFleet_().list.filter(function (t) { return t.active; }).map(function (t) { return t.name; }), trackers: [] };
  if (!on) return out;
  try { out.trackers = lxTrackers_(); } catch (e) { out.error = String(e && e.message || e); }
  return out;
}
function setLinxupKey(tok, key) {
  ownerOnly_(tok);
  key = String(key || '').trim();
  if (key.length < 10) return { ok: false, message: 'Paste the whole API key from Linxup.' };
  let jwt;
  try { jwt = lxJwt_(key); } catch (e) { return { ok: false, message: String(e.message || e) }; }
  let n = 0;
  try { n = lxGet_('/trackers', {}, jwt).length; } catch (e) { return { ok: false, message: 'The key works, but Linxup wouldn’t list the trackers: ' + (e.message || e) }; }
  PropertiesService.getScriptProperties().setProperty(LX_KEY_PROP, key);
  const c = CacheService.getScriptCache(); c.remove('lxjwt'); c.remove('lxtrucks');
  try { mgrLog_('Linxup connected', '', '', CURRENT_USER_ || 'Owner', n + ' trackers'); } catch (e) { /* fine */ }
  return Object.assign(getLinxup(tok), { ok: true, message: 'Linxup connected: ' + n + ' trackers found.' });
}
function clearLinxupKey(tok) {
  ownerOnly_(tok);
  PropertiesService.getScriptProperties().deleteProperty(LX_KEY_PROP);
  const c = CacheService.getScriptCache(); c.remove('lxjwt'); c.remove('lxtrucks');
  return { ok: true, on: false, trackers: [], message: 'Linxup disconnected. The key was deleted.' };
}
function setLinxupTruck(tok, trackerId, truck) {
  ownerOnly_(tok);
  const p = PropertiesService.getScriptProperties();
  let saved = {};
  try { saved = JSON.parse(p.getProperty(LX_MAP_PROP) || '{}'); } catch (e) { saved = {}; }
  truck = String(truck || '');
  if (truck && readFleet_().list.map(function (t) { return t.name; }).indexOf(truck) === -1) return { ok: false, message: 'That truck isn’t in the Trucks tab.' };
  saved[String(trackerId)] = truck; // '' = not a truck we schedule
  p.setProperty(LX_MAP_PROP, JSON.stringify(saved));
  CacheService.getScriptCache().remove('lxtrucks');
  return Object.assign(getLinxup(tok), { ok: true, message: truck ? 'Linked to ' + truck + '.' : 'Not linked to a truck.' });
}
