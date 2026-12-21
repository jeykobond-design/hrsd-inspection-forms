/* HRSD Pipeline inspection forms — offline support.
 * Keeps a copy of the form's own files on the phone so it opens with no signal,
 * and keeps tech memo photos so they show offline. SharePoint data calls (/_api/) always go to the server.
 * VERSION changes with every build, so a new package replaces the old copy the next time the app is opened online. */
const VERSION = 'gh-454f6fe12864';
const FILES = ["apple-touch-icon.png", "barlow-latin-400-normal.woff2", "barlow-latin-500-normal.woff2", "barlow-latin-600-normal.woff2", "barlow-latin-700-normal.woff2", "barlow-semi-condensed-latin-600-normal.woff2", "barlow-semi-condensed-latin-700-normal.woff2", "calc.js", "config.js", "coup_iron.jpg", "coup_pccp.jpg", "coup_rcp.jpg", "daily-app.js", "daily.html", "exports.json", "favicon-64.png", "fonts.css", "forms-app.js", "forms.html", "hrsd_icon_w.png", "icon-192.png", "icon-512.png", "icon-maskable-512.png", "index.html", "jspdf.umd.min.js", "logo-dark.css", "logo.png", "manifest.json", "pdf.js", "pdf.min.js", "pdf.worker.min.js", "pipe.json", "sp.js", "ust_pipe.jpg", "xlsx.full.min.js"];
const APP = 'insp-app-' + VERSION, PHOTOS = 'insp-photos-v1';

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(APP);
    await Promise.all(FILES.map(async f => {
      try { const r = await fetch(f, { credentials: 'same-origin', cache: 'reload' }); if (r.ok) await c.put(f, r); } catch (err) { }
    }));
    await self.skipWaiting();
  })());
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k.startsWith('insp-app-') && k !== APP) await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== location.origin) return;
  if (/\/(_api|_vti_bin|_layouts)\//i.test(url.pathname)) return;          // SharePoint data: always live
  const scope = self.registration.scope;
  if (/\.(jpe?g|png)$/i.test(url.pathname)) {
    // Images: the app's own (saved at install) or photos (Inspection Photos library, or the test copy's device-only photos).
    // Photos are kept so tech memos show offline.
    e.respondWith((async () => {
      const c = await caches.open(PHOTOS);
      const hit = await caches.match(req, { ignoreSearch: true });
      if (hit) return hit;
      const r = await fetch(req);
      if (r.ok) c.put(req, r.clone());
      return r;
    })());
    return;
  }
  if (req.url.startsWith(scope) && /\/config\.js$/i.test(url.pathname)) {
    // Settings: fresh from the server when connected, the saved copy when offline.
    e.respondWith((async () => {
      const c = await caches.open(APP);
      try { const r = await fetch(req, { cache: 'no-store' }); if (r.ok) c.put(req, r.clone()); return r; }
      catch (err) { return (await c.match(req, { ignoreSearch: true })) || Response.error(); }
    })());
    return;
  }
  if (req.url.startsWith(scope)) {
    // The form's own files: from the phone first, the server if missing.
    e.respondWith((async () => {
      const c = await caches.open(APP);
      const hit = await c.match(req, { ignoreSearch: true }) || (req.mode === 'navigate' ? await c.match('index.html') : null);
      if (hit) return hit;
      try { const r = await fetch(req); if (r.ok) c.put(req, r.clone()); return r; }
      catch (err) { return new Response('Offline and this file is not saved on the device.', { status: 503, headers: { 'Content-Type': 'text/plain' } }); }
    })());
    return;
  }
});
