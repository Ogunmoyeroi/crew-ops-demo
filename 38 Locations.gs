/* ============================== Locations at the tap ============================== */
/*
 * Not used by the phones any more (Dec 2026: truck GPS comes from Linxup, see 39 Linxup.gs); kept for the geocoding
 * helpers and any readings already saved. Before that: when someone tapped Arrived or Leaving site, the phone sent one location
 * reading taken at that moment (never ongoing tracking; if the phone says no or has no fix, nothing is saved).
 * The server works out how far that was from the job's address and from the warehouse, saves it in the
 * "Tap Locations" tab, and the job report and runback emails show it ("0.1 mi from the site").
 */
const TL_TAB = 'Tap Locations';
const TL_HEADERS = ['Stamped At', 'Ref', 'Job Key', 'What', 'Lat', 'Lng', 'Accuracy (m)', 'From Site (mi)', 'From Warehouse (mi)', 'By'];
const TL_WHAT = { siteArrive: 'Arrived', siteLeave: 'Left site', rb_found: 'Problem found', rb_left: 'Left the warehouse', rb_arrived: 'Runback arrived', rb_saved: 'Logged' };
const TL_AT_SITE_MI = 0.15;  // closer than this = "at the site"
const TL_AT_WH_MI = 0.2;     // closer than this = "at the warehouse"

/** { lat, lng } for an address, or null. Cached for a week (addresses don't move). */
function geo_(address) {
  const a = String(address || '').replace(/\s+/g, ' ').trim();
  if (a.length < 6) return null;
  const k = 'geo:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, a.toLowerCase())).slice(0, 22);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(k);
  if (hit) { try { const v = JSON.parse(hit); return v && v.lat != null ? v : null; } catch (e) { /* look it up again */ } }
  let out = null;
  try {
    const r = Maps.newGeocoder().setRegion('us').geocode(/indiana|\bIN\b/i.test(a) ? a : a + ', Indiana');
    const g = r && r.results && r.results[0] && r.results[0].geometry && r.results[0].geometry.location;
    if (g) out = { lat: Number(g.lat), lng: Number(g.lng) };
  } catch (e) { console.error('Geocode: ' + e); }
  try { cache.put(k, JSON.stringify(out || {}), out ? 21600 : 3600); } catch (e) { /* fine */ }
  return out;
}
function milesBetween_(a, b) {
  if (!a || !b) return null;
  const R = 3958.8, rad = Math.PI / 180;
  const dLat = (b.lat - a.lat) * rad, dLng = (b.lng - a.lng) * rad;
  const h = Math.sin(dLat / 2) * Math.sin(dLat / 2) + Math.cos(a.lat * rad) * Math.cos(b.lat * rad) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return Math.round(2 * R * Math.asin(Math.sqrt(h)) * 100) / 100;
}
/** "at the site", "0.4 mi from the site", "at the warehouse" (accuracy over 300 m gets "about"). */
function locText_(site, wh, acc) {
  const about = Number(acc) > 300 ? 'about ' : '';
  if (wh != null && wh !== '' && Number(wh) < TL_AT_WH_MI && !(site !== '' && site != null && Number(site) < TL_AT_SITE_MI)) return about + 'at the warehouse';
  if (site == null || site === '') return wh != null && wh !== '' ? about + Number(wh).toFixed(1) + ' mi from the warehouse' : '';
  if (Number(site) < TL_AT_SITE_MI) return about + 'at the site';
  return about + Number(site).toFixed(Number(site) < 10 ? 1 : 0) + ' mi from the site';
}
function tlClean_(p) {
  const lat = Number(p && p.lat), lng = Number(p && p.lng), acc = Number(p && p.acc);
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180 || (lat === 0 && lng === 0)) return null;
  return { lat: Math.round(lat * 1e6) / 1e6, lng: Math.round(lng * 1e6) / 1e6, acc: isFinite(acc) ? Math.round(acc) : '' };
}
/** Saves one reading; returns { site, wh, text }. */
function locRecord_(ref, jobKey, what, loc, by) {
  const L = tlClean_(loc);
  if (!L) return null;
  let site = null, wh = null;
  try { const j = jobKey ? findJob_(String(jobKey)) : null; if (j && j.address) site = milesBetween_(L, geo_(j.address)); } catch (e) { /* no address */ }
  try { wh = milesBetween_(L, geo_(CONFIG.WAREHOUSE_ADDRESS)); } catch (e) { /* no warehouse */ }
  const sh = ensureSheet_(SpreadsheetApp.getActive(), TL_TAB, TL_HEADERS);
  ensureHeaders_(sh, TL_HEADERS);
  sh.appendRow([new Date(), "'" + String(ref || ''), "'" + String(jobKey || ''), String(what), L.lat, L.lng, L.acc, site == null ? '' : site, wh == null ? '' : wh, String(by || '').slice(0, 60)]);
  return { site: site, wh: wh, acc: L.acc, text: locText_(site, wh, L.acc) };
}

/** Runback: the readings the phone took at each Now tap. Returns "Found: at the site · Left: at the warehouse". */
function rbLocSave_(id, locs, jobKey, by) {
  if (!locs || typeof locs !== 'object') return '';
  const out = [];
  ['rb_found', 'rb_left', 'rb_arrived', 'rb_saved'].forEach(function (f) {
    if (!locs[f]) return;
    try {
      const r = locRecord_(id, jobKey, f, locs[f], by);
      if (r && r.text) out.push(TL_WHAT[f] + ': ' + r.text);
    } catch (e) { console.error('Runback location: ' + e); }
  });
  return out.join(' · ');
}

/** The latest reading per tap for some refs (visit keys or runback IDs): { ref: { siteArrive: { text, site, wh, acc, at } } }. */
function tapLocs_(refs) {
  const want = {};
  [].concat(refs || []).forEach(function (r) { if (r) want[String(r)] = true; });
  const out = {};
  const sh = SpreadsheetApp.getActive().getSheetByName(TL_TAB);
  if (!sh || sh.getLastRow() < 2) return out;
  const last = sh.getLastRow(), first = Math.max(2, last - 5000);
  sh.getRange(first, 1, last - first + 1, TL_HEADERS.length).getValues().forEach(function (r) {
    const ref = String(r[1]).replace(/^'/, '');
    if (!want[ref]) return;
    const site = r[7] === '' ? null : Number(r[7]), wh = r[8] === '' ? null : Number(r[8]);
    (out[ref] = out[ref] || {})[String(r[3])] = { text: locText_(site, wh, r[6]), site: site, wh: wh, acc: r[6], at: fmtWhen_(r[0]), far: site != null && site >= 0.5 };
  });
  return out;
}
/** "Arrived: at the site · Left site: 0.3 mi from the site" for a visit key (job report emails). */
function tapLocText_(key) {
  const m = tapLocs_([key])[key] || {};
  return ['siteArrive', 'siteLeave'].filter(function (f) { return m[f] && m[f].text; }).map(function (f) { return TL_WHAT[f] + ': ' + m[f].text; }).join(' · ');
}
