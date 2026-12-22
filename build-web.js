#!/usr/bin/env node
/*
 * Tentwell Crew: builds the app for the home-screen site (GitHub Pages), so it opens instantly from the phone.
 *
 *   node tools/build-web.js            builds the test copy into web/next/   (notifications stay with the current app)
 *   node tools/build-web.js --root     builds the full app into web/root/    (the switch-over build, with notifications)
 *
 * It also writes src/43 API list.gs: the server actions the app calls, the only ones the data API will run.
 * deploy.cmd runs this before uploading to Google, so the list always matches the app.
 * No packages needed: plain Node.
 */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const ROOT = path.resolve(__dirname, '..');
const SRC = path.join(ROOT, 'src');
const HOME = path.join(ROOT, 'home-app');
const ROOT_MODE = process.argv.includes('--root');
const A = ROOT_MODE ? '' : '../'; // the test copy uses the icons already on the site
const OUT = path.join(ROOT, 'web', ROOT_MODE ? 'root' : 'next');

const read = (f) => fs.readFileSync(path.join(SRC, f), 'utf8');
const files = fs.readdirSync(SRC);

/* ---------- 1. The data API's list of actions ---------- */
const gs = files.filter((f) => f.endsWith('.gs')).map(read).join('\n');
const pub = new Set([...gs.matchAll(/^function ([A-Za-z][A-Za-z0-9]*)\s*\(/gm)].map((m) => m[1]).filter((n) => !n.endsWith('_')));
const client = files.filter((f) => /^(js_.*|Manager|Index)\.html$/.test(f)).map(read).join('\n');
const named = new Set([...client.matchAll(/['"`]([A-Za-z][A-Za-z0-9]{2,})['"`]/g)].map((m) => m[1]));
const NEVER = new Set(['doGet', 'doPost', 'onOpen', 'onEdit', 'setup']); // entry points and setup never go through the API
const api = [...pub].filter((n) => named.has(n) && !NEVER.has(n)).sort();
if (!api.includes('logClientError') && pub.has('logClientError')) api.push('logClientError');
if (api.length < 50) { console.error('The API list looks wrong (' + api.length + ' actions). Stopping.'); process.exit(1); }
const apiFile = path.join(SRC, '43 API list.gs');
const apiText = '/* Made by tools/build-web.js from the app’s code: the server actions the app can run through the data API\n' +
  '   (42 Data API.gs). Don’t edit by hand; deploy.cmd rebuilds it. */\n' +
  'const API_FNS = [\n' + api.map((n) => "  '" + n + "',").join('\n') + '\n];\n';
if (!fs.existsSync(apiFile) || fs.readFileSync(apiFile, 'utf8') !== apiText) fs.writeFileSync(apiFile, apiText);

/* ---------- 2. The page ---------- */
const depId = fs.readFileSync(path.join(ROOT, 'deployment-id.txt'), 'utf8').trim();
if (!/^AKfyc[\w-]+$/.test(depId)) { console.error('deployment-id.txt doesn’t hold a deployment ID.'); process.exit(1); }
const API_URL = 'https://script.google.com/macros/s/' + depId + '/exec';
const mgrRaw = read('Manager.html');
const mgrHash = crypto.createHash('md5').update(mgrRaw, 'utf8').digest('base64').replace(/\+/g, '-').replace(/\//g, '_').slice(0, 12);

let html = read('Index.html');
html = html.replace(/<\?!= include_\('(\w+)'\) \?>/g, (m, name) => read(name + '.html'));
html = html.replace("'<?= mgrHash ?>'", "'" + mgrHash + "'");
if (/<\?/.test(html)) { console.error('Index.html has a template tag the build doesn’t know.'); process.exit(1); }

const build = crypto.createHash('sha1').update(html).digest('hex').slice(0, 10);
const cfg = { build: build, push: ROOT_MODE, channel: ROOT_MODE ? 'main' : 'next' };
const head = [
  '<meta charset="utf-8">',
  '<title>Tentwell Crew</title>',
  '<meta name="theme-color" content="#000000">',
  '<meta name="apple-mobile-web-app-capable" content="yes">',
  '<meta name="mobile-web-app-capable" content="yes">',
  '<meta name="apple-mobile-web-app-status-bar-style" content="black">',
  '<meta name="apple-mobile-web-app-title" content="Tentwell Crew">',
  '<link rel="manifest" href="manifest.webmanifest">',
  '<link rel="icon" href="' + A + 'favicon-32.png" sizes="32x32">',
  '<link rel="apple-touch-icon" href="' + A + 'apple-touch-icon.png">',
  '<script>window.TW_API = ' + JSON.stringify(API_URL) + '; window.TW_WEB = ' + JSON.stringify(cfg) + ';</script>',
].join('\n');
html = html.replace('<head>\n', '<head>\n' + head + '\n');
html = html.replace('<base target="_top">\n', ''); // only needed inside Google's frame
const swReg = '<script>if (\'serviceWorker\' in navigator) window.addEventListener(\'load\', function () { navigator.serviceWorker.register(\'sw.js\').catch(function () {}); });</script>\n';
html = html.replace('</body>', swReg + '</body>');

/* ---------- 3. Offline copy (service worker) ---------- */
const SHELL = ['./', './index.html', './manifest.webmanifest'].concat(['icon-192.png', 'icon-512.png', 'apple-touch-icon.png', 'favicon-32.png'].map((f) => (A || './') + f));
const sw = `/* Tentwell Crew (${cfg.channel}, build ${build}): keeps the app on the phone so it opens instantly, even with no signal.
   Opening the app shows the saved copy at once and quietly fetches the newest one for next time.
   Data never goes through here: the app talks to Google's data API directly. */
${ROOT_MODE ? "try { importScripts('https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.sw.js'); } catch (e) {}\n" : ''}const CACHE = 'tw-app-${cfg.channel}-${build}';
const FONTS = 'tw-fonts-v1';
const SHELL = ${JSON.stringify(SHELL)};
self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL.map((u) => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k.indexOf('tw-app-${cfg.channel}-') === 0 && k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
function refresh(req, key) {
  return fetch(req, { cache: 'no-cache' }).then((r) => {
    if (r && r.ok && r.type === 'basic') { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(key || req, copy)); }
    return r;
  });
}
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(caches.open(FONTS).then((c) => c.match(req).then((hit) => hit || fetch(req).then((r) => { if (r && (r.ok || r.type === 'opaque')) c.put(req, r.clone()); return r; }))));
    return;
  }
  if (url.origin !== self.location.origin || !url.pathname.startsWith(new URL(self.registration.scope).pathname)) return;
  const key = req.mode === 'navigate' ? './index.html' : req;
  e.respondWith(caches.open(CACHE).then((c) => c.match(key, { ignoreSearch: true }).then((hit) => {
    const fresh = refresh(req, key).catch(() => null);
    if (hit) { e.waitUntil(fresh); return hit; }
    return fresh.then((r) => r || caches.match('./index.html'));
  })));
});
`;

/* ---------- 4. Write it out ---------- */
// files are overwritten in place (no delete needed)
fs.mkdirSync(OUT, { recursive: true });
fs.writeFileSync(path.join(OUT, 'index.html'), html);
fs.writeFileSync(path.join(OUT, 'sw.js'), sw);
const man = JSON.parse(fs.readFileSync(path.join(HOME, 'manifest.webmanifest'), 'utf8'));
if (!ROOT_MODE) { man.id = '/tentwell-crew/next/'; man.name = 'Tentwell Crew (test)'; man.short_name = 'Tentwell Test'; man.icons.forEach((i) => { i.src = A + i.src; }); }
fs.writeFileSync(path.join(OUT, 'manifest.webmanifest'), JSON.stringify(man, null, 2) + '\n');
if (ROOT_MODE) ['icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png', 'favicon-32.png', 'tw-mark.svg']
  .forEach((f) => fs.copyFileSync(path.join(HOME, f), path.join(OUT, f)));
const kb = (n) => Math.round(n / 1024) + ' KB';
console.log('Built ' + path.relative(ROOT, OUT) + ' (build ' + build + '): index.html ' + kb(Buffer.byteLength(html)) + ', ' + api.length + ' server actions in the API list.');
