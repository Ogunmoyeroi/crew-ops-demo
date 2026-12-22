/* ============================== Data API (for the app hosted on GitHub) ============================== */
/*
 * The app's screens can load from the home-screen site (your-username.github.io/tentwell-crew) and keep a copy on the
 * phone, so they open instantly. Google then only answers data requests here: the page POSTs
 * { fn: 'getJobs', args: [...] } and gets back { ok: true, v: <result> } or { ok: false, error: '<message>' }.
 *
 * Only the actions the app itself uses can be run (API_FNS, made by the build from the app's code, in
 * "43 API list.gs"). Each action checks the person's sign-in token itself, exactly as when the page called it
 * through google.script.run, so nothing about who can do what changes. The old page (doGet) keeps working too.
 */
function doPost(e) {
  let out;
  try {
    const raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > 60 * 1024 * 1024) throw new Error('That was too big to send.');
    const body = JSON.parse(raw || '{}');
    const fn = String(body.fn || '');
    if (!/^[A-Za-z][A-Za-z0-9]*$/.test(fn) || API_FNS.indexOf(fn) === -1 || typeof globalThis[fn] !== 'function') throw new Error('Unknown action: ' + fn.slice(0, 40));
    const args = Array.isArray(body.args) ? body.args.slice(0, 12) : [];
    const v = globalThis[fn].apply(null, args);
    out = { ok: true, v: v === undefined ? null : v };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err).slice(0, 2000) };
  }
  let text;
  try { text = JSON.stringify(out); } catch (err) { text = JSON.stringify({ ok: false, error: 'The answer couldn’t be sent.' }); }
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}
