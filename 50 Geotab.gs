/* ============================== Geotab truck GPS (for the truck that isn't on Linxup) ============================== */
/*
 * One truck carries a Geotab device instead of Linxup. With a MyGeotab login (Owner: App settings > Connections),
 * the app reads each Geotab vehicle's current position (DeviceStatusInfo: latitude, longitude, speed, driving or not)
 * and shows it in "Where the trucks are" next to the Linxup trucks. The database, user name and password are kept
 * in Script Properties (never in a sheet). Use a MyGeotab user made just for the app, with view-only rights.
 * Geotab vehicles are linked to the app's trucks by name, and the Owner can fix any link.
 */
const GT_PROP = 'GEOTAB_LOGIN';      // { server, database, userName, password }
const GT_MAP_PROP = 'GEOTAB_TRUCKS'; // { deviceId: 'Truck name' }

function gtLogin_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(GT_PROP) || 'null'); } catch (e) { return null; } }
function gtOn_() { const l = gtLogin_(); return !!(l && l.database && l.userName && l.password); }
function gtHost_(server) {
  const s = String(server || 'my.geotab.com').trim().replace(/^https?:\/\//i, '').replace(/\/.*$/, '');
  return /^[a-z0-9.-]+\.geotab\.com$/i.test(s) ? s : 'my.geotab.com';
}
function gtPost_(host, method, params) {
  const r = UrlFetchApp.fetch('https:' + '//' + host + '/apiv1', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ method: method, params: params }), muteHttpExceptions: true });
  let j = null;
  try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) { j = null; }
  if (!j) throw new Error('Geotab didn’t answer (' + r.getResponseCode() + ').');
  if (j.error) {
    const type = (j.error.data && j.error.data.type) || (j.error.errors && j.error.errors[0] && j.error.errors[0].name) || '';
    const err = new Error(/InvalidUser/i.test(type) ? 'Geotab didn’t accept that login.' : /DbUnavailable/i.test(type) ? 'Geotab can’t find that database.' : 'Geotab: ' + (j.error.message || type || 'error'));
    err.gtType = type;
    throw err;
  }
  return j.result;
}
/** Signs in (session cached about 15 minutes): { host, credentials }. */
function gtSession_(login, fresh) {
  const cache = CacheService.getScriptCache();
  if (!login && !fresh) { const hit = cache.get('gtsess'); if (hit) { try { return JSON.parse(hit); } catch (e) { /* sign in again */ } } }
  const L = login || gtLogin_();
  if (!L) throw new Error('Geotab isn’t connected.');
  const host = gtHost_(L.server);
  const r = gtPost_(host, 'Authenticate', { database: L.database, userName: L.userName, password: L.password });
  const path = r && r.path && r.path !== 'ThisServer' ? gtHost_(r.path) : host;
  const s = { host: path, credentials: r.credentials };
  if (!login) cache.put('gtsess', JSON.stringify(s), 900);
  return s;
}
function gtGet_(typeName, extra) {
  const run = function (s) { return gtPost_(s.host, 'Get', Object.assign({ typeName: typeName, credentials: s.credentials }, extra || {})); };
  try { return run(gtSession_()); } catch (e) {
    if (/InvalidUser|SessionExpired/i.test(e.gtType || '')) { CacheService.getScriptCache().remove('gtsess'); return run(gtSession_(null, true)); }
    throw e;
  }
}
/** Geotab vehicles with the truck each is linked to: [{ id, name, truck, auto }]. */
function gtDevices_() {
  let saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(GT_MAP_PROP) || '{}'); } catch (e) { saved = {}; }
  const fleet = readFleet_().list.map(function (t) { return t.name; });
  return (gtGet_('Device', { resultsLimit: 500 }) || []).map(function (d) {
    const id = String(d.id), name = String(d.name || '');
    let truck = saved[id] != null ? saved[id] : '', auto = false;
    if (saved[id] == null) { const c = name ? canonicalTruck_(name) : ''; if (c && fleet.indexOf(c) !== -1) { truck = c; auto = true; } }
    return { id: id, name: name, plate: String(d.licensePlate || ''), truck: truck, auto: auto };
  });
}
/** { 'Truck name': deviceId } (cached 30 minutes). */
function gtTruckIds_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('gttrucks');
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* rebuild */ } }
  const out = {};
  gtDevices_().forEach(function (d) { if (d.truck && !out[d.truck]) out[d.truck] = d.id; });
  try { cache.put('gttrucks', JSON.stringify(out), 1800); } catch (e) { /* fine */ }
  return out;
}
/** Current position of each linked Geotab truck: { truck: { lat, lng, mph, at } }. Speed comes in km/h. */
function gtLatest_() {
  const ids = gtTruckIds_();
  const byId = {};
  Object.keys(ids).forEach(function (t) { byId[ids[t]] = t; });
  const out = {};
  if (!Object.keys(byId).length) return out;
  (gtGet_('DeviceStatusInfo') || []).forEach(function (s) {
    const t = byId[String(s.device && s.device.id)];
    if (!t || s.latitude == null || s.longitude == null) return;
    const kmh = Number(s.speed);
    out[t] = { lat: Number(s.latitude), lng: Number(s.longitude), mph: isFinite(kmh) ? Math.round(kmh * 0.621371) : null, at: lxTime_(s.dateTime), driving: !!s.isDriving, geotab: true };
  });
  return out;
}

/* ---------- Owner settings ---------- */
function getGeotab(tok) {
  ownerOnly_(tok);
  const L = gtLogin_();
  const out = { on: gtOn_(), database: L ? L.database : '', userName: L ? L.userName : '', server: L ? L.server || '' : '',
    trucks: readFleet_().list.filter(function (t) { return t.active; }).map(function (t) { return t.name; }), devices: [] };
  if (!out.on) return out;
  try { out.devices = gtDevices_(); } catch (e) { out.error = String(e && e.message || e); }
  return out;
}
function setGeotabLogin(tok, p) {
  ownerOnly_(tok);
  p = p || {};
  const L = { server: String(p.server || '').trim(), database: String(p.database || '').trim(), userName: String(p.userName || '').trim(), password: String(p.password || '') };
  if (!L.database || !L.userName || !L.password) return { ok: false, message: 'Fill in the database, user name and password.' };
  let n = 0;
  try { const s = gtSession_(L, true); n = (gtPost_(s.host, 'Get', { typeName: 'Device', credentials: s.credentials, resultsLimit: 500 }) || []).length; }
  catch (e) { return { ok: false, message: String(e.message || e) }; }
  PropertiesService.getScriptProperties().setProperty(GT_PROP, JSON.stringify(L));
  const c = CacheService.getScriptCache(); c.remove('gtsess'); c.remove('gttrucks'); c.remove('lxlive');
  try { mgrLog_('Geotab connected', '', '', CURRENT_USER_ || 'Owner', n + ' vehicles'); } catch (e) { /* fine */ }
  return Object.assign(getGeotab(tok), { ok: true, message: 'Geotab connected: ' + n + ' vehicle' + (n === 1 ? '' : 's') + ' found.' });
}
function clearGeotabLogin(tok) {
  ownerOnly_(tok);
  PropertiesService.getScriptProperties().deleteProperty(GT_PROP);
  const c = CacheService.getScriptCache(); c.remove('gtsess'); c.remove('gttrucks'); c.remove('lxlive');
  return { ok: true, on: false, devices: [], message: 'Geotab disconnected. The login was deleted.' };
}
function setGeotabTruck(tok, deviceId, truck) {
  ownerOnly_(tok);
  const p = PropertiesService.getScriptProperties();
  let saved = {};
  try { saved = JSON.parse(p.getProperty(GT_MAP_PROP) || '{}'); } catch (e) { saved = {}; }
  truck = String(truck || '');
  if (truck && readFleet_().list.map(function (t) { return t.name; }).indexOf(truck) === -1) return { ok: false, message: 'That truck isn’t in the Trucks tab.' };
  saved[String(deviceId)] = truck;
  p.setProperty(GT_MAP_PROP, JSON.stringify(saved));
  const c = CacheService.getScriptCache(); c.remove('gttrucks'); c.remove('lxlive');
  return Object.assign(getGeotab(tok), { ok: true, message: truck ? 'Linked to ' + truck + '.' : 'Not linked to a truck.' });
}
