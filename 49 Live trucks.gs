/* ============================== Live truck locations (Linxup) ============================== */
/*
 * Where each truck is right now and how far it is from its next job, from the truck's Linxup GPS tracker.
 * Managers see it on the Operations board ("Where the trucks are") and on each truck card on Today.
 *
 * The latest position comes from Linxup's locations list when the account has it; otherwise from the trackers
 * list if it carries a last position; otherwise from the day's GPS stops (then only where the truck is parked
 * or last parked, not while it drives). Which one is used shows on the board, so it's clear how live it is.
 * Positions are cached for 45 seconds; drive time to the next job comes from Google Maps, cached 4 minutes.
 */
const LIVE_SITE_MI = 0.25;   // this close to a job's address = at the job
const LIVE_WH_MI = 0.25;     // this close to the warehouse = at the warehouse
const LIVE_MOVING_MPH = 4;   // faster than this = driving

function lxNum_(v) { const n = Number(v); return isFinite(n) ? n : null; }
function lxTime_(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return v < 1e12 ? v * 1000 : v;
  const t = Date.parse(String(v));
  return isNaN(t) ? null : t;
}
/** One position from whatever shape Linxup sends: { lat, lng, mph, heading, at (ms) } or null. */
function lxPos_(o) {
  if (!o || typeof o !== 'object') return null;
  const src = o.location || o.lastLocation || o.latestLocation || o.lastKnownLocation || o.position || o.gps || o;
  const lat = lxNum_(src.latitude != null ? src.latitude : src.lat);
  const lng = lxNum_(src.longitude != null ? src.longitude : src.lng != null ? src.lng : src.lon);
  if (lat == null || lng == null || (lat === 0 && lng === 0)) return null;
  const mph = lxNum_(src.speed != null ? src.speed : src.speedMph != null ? src.speedMph : src.mph);
  return { lat: lat, lng: lng, mph: mph == null ? null : Math.round(mph), heading: lxNum_(src.heading != null ? src.heading : src.direction),
    at: lxTime_(src.date || src.gpsDate || src.locationDate || src.timestamp || src.time || src.lastUpdate || src.updatedAt || o.date) };
}
function lxIdOf_(o) { return String((o && ((o.tracker && o.tracker.trackerId) || o.trackerId || o.id)) || ''); }

/** { truck: position } plus which source answered. Cached 45 seconds. */
function lxLatest_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('lxlive');
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* fetch again */ } }
  const out = { trucks: {}, src: 'none', err: '', geotab: [] };
  // The Geotab truck(s) first: always a live position.
  if (gtOn_()) {
    try { const g = gtLatest_(); Object.keys(g).forEach(function (t) { out.trucks[t] = g[t]; out.geotab.push(t); }); }
    catch (e) { out.gtErr = String(e.message || e); }
  }
  const ids = lxOn_() ? lxTruckIds_() : {};
  const byId = {};
  Object.keys(ids).forEach(function (t) { if (!out.trucks[t]) byId[ids[t]] = t; });
  const take = function (list, src) {
    let n = 0;
    (list || []).forEach(function (o) { const t = byId[lxIdOf_(o)], p = lxPos_(o); if (t && p && !out.trucks[t]) { out.trucks[t] = p; n++; } });
    if (n) out.src = out.src === 'none' ? src : out.src;
    return n;
  };
  const tids = Object.keys(byId).join(',');
  if (out.geotab.length) out.src = 'live';
  out.linked = Object.keys(ids);
  out.tried = [];
  if (tids) {
    // Linxup's v3 API isn't fully documented to us, so the live-position list is found by trying the likely
    // addresses; the one that answers with positions is remembered (re-checked every 6 hours when none did).
    const props = PropertiesService.getScriptProperties();
    const known = props.getProperty('LX_LIVE_PATH') || '';
    const now = Date.now();
    const recent = { startDate: now - 20 * 60000, endDate: now, trackerIds: tids };
    const cands = [['/locations', { trackerIds: tids }], ['/locations/latest', { trackerIds: tids }], ['/trackers/locations', { trackerIds: tids }],
      ['/lastLocations', { trackerIds: tids }], ['/latestLocations', { trackerIds: tids }], ['/positions', { trackerIds: tids }],
      ['/breadcrumbs', recent], ['/locations', recent], ['/gps', recent]];
    const tryOne = function (c) {
      try {
        const list = lxGet_(c[0], c[1]);
        // A history list: keep each tracker's newest point.
        const best = {};
        list.forEach(function (o) { const id = lxIdOf_(o), q = lxPos_(o); if (id && q && (!best[id] || (q.at || 0) > (best[id].p.at || 0))) best[id] = { o: o, p: q }; });
        const n = take(Object.keys(best).map(function (k) { return best[k].o; }), 'live');
        out.tried.push(c[0] + (c[1].startDate ? ' (recent)' : '') + ': ' + list.length + ' rows, ' + n + ' trucks');
        return n;
      } catch (e) { out.tried.push(c[0] + ': ' + String(e.message || e).replace(/^Linxup \S+ answered /, '')); return 0; }
    };
    if (known) { const c = cands.filter(function (x) { return x[0] + (x[1].startDate ? '~' : '') === known; })[0]; if (c) tryOne(c); }
    if (!Object.keys(out.trucks).some(function (t) { return byId[ids[t]]; }) && !CacheService.getScriptCache().get('lxprobed')) {
      for (let i = 0; i < cands.length; i++) {
        if (tryOne(cands[i])) { props.setProperty('LX_LIVE_PATH', cands[i][0] + (cands[i][1].startDate ? '~' : '')); break; }
      }
      if (out.src !== 'live') CacheService.getScriptCache().put('lxprobed', '1', 21600);
    }
    if (Object.keys(out.trucks).length < Object.keys(byId).length + out.geotab.length) {
      try { take(lxGet_('/trackers', {}), 'live'); } catch (e) { if (!out.err) out.err = String(e.message || e); }
    }
    // Last resort: where each truck is parked (or last parked) today, from the stops report.
    try {
      let n = 0;
      const days = [0, 1, 2, 3].map(function (b) { const d = new Date(); d.setDate(d.getDate() - b); return dateKey_(d); });
      const stopsBy = {};
      days.forEach(function (dk2) {
        if (!tids || Object.keys(byId).every(function (id) { const t = byId[id]; return out.trucks[t] || stopsBy[t]; })) return;
        const st = lxStops_(dk2) || {};
        Object.keys(st).forEach(function (t) { if (!stopsBy[t] && st[t].length) stopsBy[t] = st[t]; });
      });
      const stops = stopsBy;
      Object.keys(stops).forEach(function (t) {
        if (out.trucks[t]) return;
        const s = stops[t][stops[t].length - 1];
        if (!s) return;
        out.trucks[t] = { lat: s.lat, lng: s.lng, mph: s.e ? null : 0, at: s.e ? s.em : Date.now(), parkedSince: s.bm, fromStops: true, lastStopEnd: s.e ? s.em : null };
        n++;
      });
      if (n && out.src === 'none') out.src = 'stops';
    } catch (e) { if (!out.err) out.err = String(e.message || e); }
  }
  try { cache.put('lxlive', JSON.stringify(out), 45); } catch (e) { /* fine */ }
  return out;
}
/** Drive miles and minutes between two points (Google Maps), cached 4 minutes; straight-line miles if Maps can't. */
function liveDrive_(from, to) {
  const k = 'ldr:' + [from.lat, from.lng, to.lat, to.lng].map(function (x) { return Math.round(x * 500) / 500; }).join(',');
  const cache = CacheService.getScriptCache();
  const hit = cache.get(k);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* again */ } }
  let out = { mi: milesBetween_(from, to), min: null, straight: true };
  try {
    const r = Maps.newDirectionFinder().setOrigin(from.lat, from.lng).setDestination(to.lat, to.lng).setMode(Maps.DirectionFinder.Mode.DRIVING).getDirections();
    const leg = r && r.routes && r.routes[0] && r.routes[0].legs && r.routes[0].legs[0];
    if (leg) out = { mi: Math.round(leg.distance.value / 1609.34 * 10) / 10, min: Math.round(leg.duration.value / 60), straight: false };
  } catch (e) { /* straight-line is fine */ }
  try { cache.put(k, JSON.stringify(out), 240); } catch (e) { /* fine */ }
  return out;
}

/** For managers: where today's trucks are and how far each is from its next stop. */
function getLiveTrucks(mpin) {
  requireCan_(mpin, 'ops');
  const now = Date.now();
  if (!lxOn_() && !gtOn_()) return { on: false, at: now, trucks: {} };
  const L = lxLatest_();
  const dk = dateKey_(new Date());
  const day = readSchedule_(dk)[dk];
  const status = reportStatusByKey_(dk);
  let pits = {};
  try { pits = readPits_(dk); } catch (e) { pits = {}; }
  const wh = geo_(CONFIG.WAREHOUSE_ADDRESS);
  const out = {};
  ((day && day.vehicles) || []).forEach(function (v) {
    if (!v.jobs.length) return;
    const p = L.trucks[v.vehicle];
    if (!p) { out[v.vehicle] = { none: true, why: (L.linked || []).indexOf(v.vehicle) === -1 && (L.geotab || []).indexOf(v.vehicle) === -1 ? 'unlinked' : 'nopos' }; return; }
    const r = { lat: p.lat, lng: p.lng, mph: p.mph, ageMin: p.at ? Math.max(0, Math.round((now - p.at) / 60000)) : null, fromStops: !!p.fromStops, via: p.geotab ? 'Geotab' : 'Linxup' };
    const moving = p.driving || (p.mph != null && p.mph > LIVE_MOVING_MPH);
    const jobs = v.jobs.map(function (j) { return { key: j.key, name: j.jobName, address: j.address, done: (status[repKey_(j)] || 'Pending') !== 'Pending', geo: j.address ? geo_(j.address) : null }; });
    const at = !moving ? jobs.filter(function (j) { const d = milesBetween_(p, j.geo); return d != null && d <= LIVE_SITE_MI; })[0] : null;
    const atWh = !moving && wh && milesBetween_(p, wh) <= LIVE_WH_MI;
    const openPit = (pits[v.vehicle] || []).filter(function (x) { return !x.end; })[0];
    if (at) r.where = 'At ' + at.name;
    else if (atWh) r.where = 'At the warehouse';
    else if (moving) r.where = 'Driving' + (p.mph != null ? ' · ' + p.mph + ' mph' : '');
    else if (openPit) r.where = 'Pit stop · ' + openPit.type;
    else if (p.fromStops && p.lastStopEnd) r.where = 'Last parked here (moving since ' + Utilities.formatDate(new Date(p.lastStopEnd), tz_(), 'h:mm a') + ')';
    else r.where = 'Stopped' + (p.parkedSince ? ' · ' + Math.max(0, Math.round((now - p.parkedSince) / 60000)) + ' min' : '');
    r.state = at ? 'site' : atWh ? 'warehouse' : moving ? 'driving' : 'stopped';
    // Next stop: the first job still waiting on its report that the truck isn't at; once all are done, the warehouse.
    const next = jobs.filter(function (j) { return !j.done && j !== at && j.geo; })[0];
    const dest = next ? { name: next.name, geo: next.geo } : (jobs.every(function (j) { return j.done; }) && wh && !atWh ? { name: 'the warehouse', geo: wh } : null);
    if (dest) {
      const d = liveDrive_(p, dest.geo);
      r.to = dest.name; r.toMi = d.mi; r.toMin = d.min; r.straight = d.straight;
    }
    r.doneJobs = jobs.filter(function (j) { return j.done; }).length; r.jobs = jobs.length;
    out[v.vehicle] = r;
  });
  return { on: true, at: now, src: L.src, err: L.src === 'none' ? (L.err || L.gtErr || '') : '', gtErr: L.gtErr || '', geotab: L.geotab || [], linked: (L.linked || []).length,
    tried: roleOfTok_(mpin) === 'Owner' ? (L.tried || []) : [], trucks: out };
}
