/* HRSD Pipeline inspection forms — SharePoint Server adapter.
 * Gives the page the same storage / photo / download functions it has inside Claude,
 * backed by SharePoint REST (works on SharePoint 2013, 2016, 2019 and Subscription Edition).
 *   - Tests  -> custom list   "Inspection Tests"   (one item per test; full test kept as JSON in the Data column)
 *   - Photos -> document library "Inspection Photos"
 *   - Downloads -> normal browser downloads
 * Settings can be changed in config.js (window.SP_CONFIG).
 */
(function () {
  'use strict';
  const CFG = Object.assign({
    siteUrl: '',                       // blank = found automatically from the page address
    testsList: 'Inspection Tests',
    photoLibrary: 'Inspection Photos',
    refreshSeconds: 30,                // how often the test list is re-read so everyone sees each other's tests
    autoCreate: true,                  // create the list and library on first use (needs Manage Lists permission)
    deviceOnly: false                  // true = test copy with no SharePoint: tests and photos stay on this device
  }, window.SP_CONFIG || {});

  const JSONV = 'application/json;odata=verbose';
  const enc = s => encodeURIComponent(String(s).replace(/'/g, "''"));
  let web = null, digest = null, digestAt = 0, entityType = null, photoRoot = null;

  function banner(msg, kind) {
    let b = document.getElementById('spBanner');
    if (!b) {
      b = document.createElement('div'); b.id = 'spBanner';
      b.style.cssText = 'position:fixed;left:12px;right:12px;bottom:12px;z-index:9999;padding:12px 16px;border-radius:10px;font:500 14px/1.4 Barlow,system-ui,sans-serif;box-shadow:0 6px 24px rgba(0,0,0,.2)';
      document.body.appendChild(b);
    }
    b.style.background = kind === 'ok' ? '#e8f6ee' : '#fff4e5'; b.style.color = '#1d2b4f'; b.style.border = '1px solid ' + (kind === 'ok' ? '#9fd7b5' : '#f3c37a');
    b.textContent = msg; b.hidden = false;
    if (kind === 'ok') setTimeout(() => { b.hidden = true; }, 6000);
  }

  // Network errors (no signal, VPN down, timeout) are marked e.offline so the outbox keeps the change for later.
  async function req(url, opt = {}) {
    const h = Object.assign({ Accept: JSONV }, opt.headers || {});
    if (opt.method && opt.method !== 'GET') { h['X-RequestDigest'] = await getDigest(); if (opt.json !== undefined) h['Content-Type'] = JSONV; }
    const ac = typeof AbortController === 'function' ? new AbortController() : null, to = ac && setTimeout(() => ac.abort(), 20000);
    let r;
    try { r = await fetch(url, { method: opt.method || 'GET', headers: h, credentials: 'same-origin', body: opt.json !== undefined ? JSON.stringify(opt.json) : opt.body, signal: ac && ac.signal }); }
    catch (e) { const x = new Error('no connection to SharePoint'); x.offline = true; throw x; }
    finally { if (to) clearTimeout(to); }
    if (!r.ok) {
      let m = r.status + ' ' + r.statusText;
      try { const j = await r.json(); m = (j.error && j.error.message && (j.error.message.value || j.error.message)) || m; } catch (e) { }
      const e = new Error(m); e.status = r.status; throw e;
    }
    const t = await r.text(); return t ? JSON.parse(t) : null;
  }

  async function findWeb() {
    if (CFG.siteUrl) return CFG.siteUrl.replace(/\/$/, '');
    if (window._spPageContextInfo && _spPageContextInfo.webAbsoluteUrl) return _spPageContextInfo.webAbsoluteUrl;
    // Walk up from the page's folder until a SharePoint site answers.
    const parts = location.pathname.split('/').slice(0, -1);
    for (let i = parts.length; i >= 0; i--) {
      const base = location.origin + parts.slice(0, i).join('/');
      try { const j = await req(base + '/_api/web?$select=Url'); if (j && j.d && j.d.Url) return j.d.Url.replace(/\/$/, ''); } catch (e) { if (e.offline || e.status === 401 || e.status === 403) throw e; }
    }
    throw new Error('This page is not inside a SharePoint site (no SharePoint REST API found).');
  }

  async function getDigest() {
    if (digest && Date.now() - digestAt < 20 * 60 * 1000) return digest;
    let r;
    try { r = await fetch(web + '/_api/contextinfo', { method: 'POST', headers: { Accept: JSONV }, credentials: 'same-origin' }); }
    catch (e) { const x = new Error('no connection to SharePoint'); x.offline = true; throw x; }
    if (!r.ok) throw new Error('Could not get a SharePoint form digest (' + r.status + ')');
    const j = await r.json(); digest = j.d.GetContextWebInformation.FormDigestValue; digestAt = Date.now(); return digest;
  }

  const listUrl = t => web + "/_api/web/lists/getbytitle('" + enc(t) + "')";

  async function ensureList(title, template, fields) {
    try { return await req(listUrl(title) + '?$select=Id,ListItemEntityTypeFullName'); }
    catch (e) {
      if (e.status !== 404 || !CFG.autoCreate) throw e;
      await req(web + '/_api/web/lists', { method: 'POST', json: { __metadata: { type: 'SP.List' }, BaseTemplate: template, Title: title, Description: 'Created by the HRSD Pipeline inspection forms page.' } });
      for (const f of fields || []) {
        await req(listUrl(title) + '/fields/CreateFieldAsXml', { method: 'POST', json: { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: f, Options: 8 } } });
      }
      banner('Set up "' + title + '" on this SharePoint site.', 'ok');
      return await req(listUrl(title) + '?$select=Id,ListItemEntityTypeFullName');
    }
  }

  const F = (name, type, extra = '') => `<Field Type="${type}" DisplayName="${name}" Name="${name}" StaticName="${name}" ${extra}/>`;
  const TEST_FIELDS = [
    F('TestKey', 'Text', 'Indexed="TRUE" MaxLength="64"'),
    F('Data', 'Note', 'NumLines="6" RichText="FALSE" UnlimitedLengthInDocumentLibrary="TRUE"'),
    F('UpdatedMs', 'Number'),
    F('FileName', 'Text'), F('Status', 'Text'), F('InspDate', 'DateTime', 'Format="DateOnly"'),
    F('TestType', 'Text'), F('LineNo', 'Text'), F('SiteLocation', 'Text'), F('FacilityId', 'Text'),
    F('Material', 'Text'), F('Diameter', 'Text'), F('Inspector', 'Text'), F('Contractor', 'Text'),
    F('PreRisk', 'Number', 'Decimals="2"'), F('PostRisk', 'Number', 'Decimals="2"'), F('RUL', 'Number', 'Decimals="1"')
  ];

  /* ---------- phone storage: settings, last copy of the list, and the outbox ---------- */
  const IDB = (() => {
    let p;
    const open = () => p || (p = new Promise((res, rej) => {
      const q = indexedDB.open('insp-sp', 1);
      q.onupgradeneeded = () => { q.result.createObjectStore('kv'); q.result.createObjectStore('out'); };
      q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error);
    }));
    const run = (store, mode, fn) => open().then(d => new Promise((res, rej) => { const t = d.transaction(store, mode), s = t.objectStore(store), r = fn(s); t.oncomplete = () => res(r && r.result); t.onerror = () => rej(t.error); }));
    return {
      get: (st, k) => run(st, 'readonly', s => s.get(k)),
      put: (st, k, v) => run(st, 'readwrite', s => s.put(v, k)),
      del: (st, k) => run(st, 'readwrite', s => s.delete(k)),
      all: st => open().then(d => new Promise((res, rej) => { const out = [], t = d.transaction(st, 'readonly'), c = t.objectStore(st).openCursor(); c.onsuccess = () => { const x = c.result; if (x) { out.push([x.key, x.value]); x.continue(); } }; t.oncomplete = () => res(out); t.onerror = () => rej(t.error); }))
    };
  })();
  const PHOTO_CACHE = 'insp-photos-v1';

  async function init() {
    if (CFG.deviceOnly) { photoRoot = new URL('photos', location.href).pathname; try { localStorage.setItem('insp-sp-photoRoot', photoRoot); } catch (e) { } return; }
    try {
      web = await findWeb();
      const L = await ensureList(CFG.testsList, 100, TEST_FIELDS);
      entityType = L.d.ListItemEntityTypeFullName;
      await ensureList(CFG.photoLibrary, 101, []);
      const rf = await req(listUrl(CFG.photoLibrary) + '/RootFolder?$select=ServerRelativeUrl');
      photoRoot = rf.d.ServerRelativeUrl.replace(/\/$/, '');
      IDB.put('kv', 'meta', { web, entityType, photoRoot }).catch(() => { });
      try { localStorage.setItem('insp-sp-photoRoot', photoRoot); } catch (e) { }
      setOnline(true);
    } catch (e) {
      // No signal: carry on with the settings saved the last time this phone reached SharePoint.
      const m = e.offline ? await IDB.get('kv', 'meta').catch(() => null) : null;
      if (!m) throw e.offline ? new Error('this device has not reached SharePoint yet — open the form once while connected (VPN on)') : e;
      ({ web, entityType, photoRoot } = m); setOnline(false);
    }
  }
  let ready = null; const boot = () => ready || (ready = init());

  /* ---------- sync status chip ---------- */
  let online = true, pending = 0, syncing = false, lastErr = '';
  function setOnline(v) { online = v; chip(); }
  function chip() {
    let c = document.getElementById('spSync');
    if (!c) {
      if (!document.body) return;
      c = document.createElement('div'); c.id = 'spSync'; c.setAttribute('role', 'status');
      c.style.cssText = 'position:fixed;left:12px;bottom:calc(12px + env(safe-area-inset-bottom));z-index:9998;padding:8px 14px;border-radius:999px;font:600 13px/1.3 Barlow,system-ui,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.18);cursor:pointer;max-width:calc(100vw - 24px)';
      c.onclick = () => flush();
      document.body.appendChild(c);
    }
    let t = '', bg = '#e8f6ee', fg = '#11603a';
    if (CFG.deviceOnly) { t = 'Test copy — tests and photos are saved on this device only'; bg = '#eef0fb'; fg = '#2b3192'; }
    else if (lastErr) { t = '⚠ Not sent: ' + lastErr + ' — tap to retry'; bg = '#fdecea'; fg = '#8a1c12'; }
    else if (!online && pending) { t = '● Offline — ' + pending + ' change' + (pending > 1 ? 's' : '') + ' saved on this device, will send when connected'; bg = '#fff4e5'; fg = '#7a4a00'; }
    else if (!online) { t = '● Offline — changes will be saved on this device'; bg = '#fff4e5'; fg = '#7a4a00'; }
    else if (syncing || pending) { t = '↻ Sending ' + pending + ' change' + (pending > 1 ? 's' : '') + ' to SharePoint…'; bg = '#e7f4fb'; fg = '#0b5c80'; }
    c.textContent = t; c.style.background = bg; c.style.color = fg; c.hidden = !t;
  }
  document.addEventListener('DOMContentLoaded', chip);

  /* ---------- tests (db) ---------- */
  const itemIds = {};   // TestKey -> SharePoint item Id
  const serial2iso = s => typeof s === 'number' ? new Date(Math.round((s - 25569) * 864e5)).toISOString() : null;
  const num = x => (typeof x === 'number' && isFinite(x)) ? x : null;
  const cut = (s, n = 255) => String(s == null ? '' : s).slice(0, n);

  async function loadAll() {
    let url = listUrl(CFG.testsList) + '/items?$select=Id,TestKey,Data,UpdatedMs&$orderby=UpdatedMs desc&$top=5000';
    const out = [];
    while (url) {
      const j = await req(url);
      for (const it of j.d.results) {
        if (!it.TestKey || !it.Data) continue;
        itemIds[it.TestKey] = it.Id;
        try { out.push([it.TestKey, JSON.parse(it.Data)]); } catch (e) { }
      }
      url = j.d.__next || null;
    }
    return out;
  }

  const subs = [];
  let timer = null, cache = null;   // cache: [[key, doc]] last list read from SharePoint
  async function deliver() {
    if (!cache) cache = (await IDB.get('kv', 'cache').catch(() => null)) || [];
    const out = await IDB.all('out').catch(() => []);
    const m = new Map(cache);
    for (const [k, v] of out) { if (v.op === 'set') m.set(v.key, v.doc); else if (v.op === 'del') m.delete(v.key); }
    pending = out.length; chip();
    const docs = [...m.entries()].sort((a, b) => (b[1].updatedAt || 0) - (a[1].updatedAt || 0)).map(([id, d]) => ({ id, data: () => d }));
    subs.forEach(([f]) => f({ docs }));
  }
  async function refresh() {
    if (CFG.deviceOnly) return deliver();
    try { cache = await loadAll(); IDB.put('kv', 'cache', cache).catch(() => { }); setOnline(true); }
    catch (e) { if (e.offline) setOnline(false); else banner('Could not read the "' + CFG.testsList + '" list: ' + e.message); }
    await deliver();
  }

  async function findItem(key) {
    if (itemIds[key]) return itemIds[key];
    const j = await req(listUrl(CFG.testsList) + "/items?$select=Id&$filter=TestKey eq '" + enc(key) + "'&$top=1");
    if (j.d.results.length) return (itemIds[key] = j.d.results[0].Id);
    return null;
  }

  async function sendDoc(key, doc) {
    const data = JSON.stringify(doc);
    const body = {
      __metadata: { type: entityType }, Title: cut(doc.siteId || doc.fileName || key), TestKey: key, Data: data,
      UpdatedMs: num(doc.updatedAt) || Date.now(), FileName: cut(doc.fileName), Status: cut(doc.status), InspDate: serial2iso(doc.date),
      TestType: cut(doc.type), LineNo: cut(doc.line), SiteLocation: cut(doc.location), FacilityId: cut(doc.facility), Material: cut(doc.material),
      Diameter: cut(doc.diameter), Inspector: cut(doc.inspector), Contractor: cut(doc.contractor), PreRisk: num(doc.preRisk), PostRisk: num(doc.postRisk), RUL: num(doc.rul)
    };
    const id = await findItem(key);
    if (id) await req(listUrl(CFG.testsList) + '/items(' + id + ')', { method: 'POST', json: body, headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } });
    else { const j = await req(listUrl(CFG.testsList) + '/items', { method: 'POST', json: body }); itemIds[key] = j.d.Id; }
  }
  async function sendDel(key) {
    const id = await findItem(key);
    if (id) await req(listUrl(CFG.testsList) + '/items(' + id + ')', { method: 'POST', headers: { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' } });
    delete itemIds[key];
  }
  async function sendPhoto(name, blob) {
    await req(web + "/_api/web/GetFolderByServerRelativeUrl('" + enc(photoRoot) + "')/Files/add(url='" + enc(name) + "',overwrite=true)",
      { method: 'POST', body: await blob.arrayBuffer() });
  }

  // Send everything in the outbox: photos first, then tests and deletions. Stops at the first network error.
  let flushing = null;
  function flush() { if (CFG.deviceOnly) return Promise.resolve();
    return realFlush(); }
  function realFlush() { return flushing || (flushing = doFlush().finally(() => { flushing = null; })); }
  async function doFlush() {
    let out = await IDB.all('out').catch(() => []);
    if (!out.length) { lastErr = ''; pending = 0; chip(); return; }
    syncing = true; pending = out.length; chip();
    out.sort((a, b) => (a[1].op === 'photo' ? 0 : 1) - (b[1].op === 'photo' ? 0 : 1) || a[1].t - b[1].t);
    let sent = 0;
    try {
      for (const [k, v] of out) {
        const now = await IDB.get('out', k);
        if (!now || now.t !== v.t) continue;            // replaced by a newer change while sending; next pass sends it
        if (v.op === 'photo') await sendPhoto(v.name, v.blob);
        else if (v.op === 'set') { await sendDoc(v.key, v.doc); cache = (cache || []).filter(x => x[0] !== v.key); cache.unshift([v.key, v.doc]); }
        else if (v.op === 'del') { await sendDel(v.key); cache = (cache || []).filter(x => x[0] !== v.key); }
        const again = await IDB.get('out', k);
        if (again && again.t === v.t) await IDB.del('out', k);
        sent++; pending = Math.max(0, pending - 1); lastErr = ''; chip();
      }
      setOnline(true);
    } catch (e) {
      if (e.offline) setOnline(false);
      else { lastErr = e.message; banner('A change could not be saved to SharePoint: ' + e.message + '. It is kept on this device; tap the status at the bottom to try again.'); }
    } finally { syncing = false; }
    if (sent) { if ((await IDB.all('out').catch(() => [])).length) return doFlush(); await refresh(); } else await deliver();
  }
  window.addEventListener('online', () => flush());
  // Phones can lose SharePoint (VPN dropped) without losing Wi-Fi, so also retry every 15 s while changes are waiting.
  setInterval(() => { if (pending && !syncing && !lastErr) flush(); }, 15000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) flush(); });

  async function setDoc(key, doc) {
    const data = JSON.stringify(doc);
    if (data.length > 60000) throw new Error('this test is too large to save in a SharePoint text column (' + data.length + ' characters)');
    if (CFG.deviceOnly) { await deliver(); cache = cache.filter(x => x[0] !== key); cache.unshift([key, doc]); await IDB.put('kv', 'cache', cache); return deliver(); }
    await IDB.put('out', 'doc:' + key, { op: 'set', key, doc, t: Date.now() + Math.random() });
    await deliver(); flush();
  }
  async function delDoc(key) {
    if (CFG.deviceOnly) { await deliver(); cache = cache.filter(x => x[0] !== key); await IDB.put('kv', 'cache', cache); return deliver(); }
    await IDB.put('out', 'doc:' + key, { op: 'del', key, t: Date.now() + Math.random() });
    await deliver(); flush();
  }

  const db = {
    collection() {
      const q = { orderBy: () => q, limit: () => q, onSnapshot(cb, err) {
        subs.push([cb, err]); deliver().then(() => { refresh(); flush(); });
        if (!timer) timer = setInterval(() => { if (!document.hidden) { flush(); refresh(); } }, Math.max(10, CFG.refreshSeconds) * 1000);
        return () => { };
      } };
      return q;
    },
    doc(path) { const key = String(path).split('/').pop(); return { set: d => setDoc(key, d), delete: () => delDoc(key) }; }
  };

  /* ---------- photos (assets) ---------- */
  // A new photo is kept in the outbox and in the photo cache under its SharePoint address,
  // so it shows straight away (online or not) and is uploaded with the next send.
  const savedRoot = () => { try { return localStorage.getItem('insp-sp-photoRoot') || ''; } catch (e) { return ''; } };
  const photoUrl = aid => (photoRoot || savedRoot()) + '/' + encodeURIComponent(aid);
  const assets = {
    async upload(blob) {
      const name = 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8) + (/png/.test(blob.type) ? '.png' : '.jpg');
      if (window.caches) { try { const c = await caches.open(PHOTO_CACHE); await c.put(location.origin + photoUrl(name), new Response(blob, { headers: { 'Content-Type': blob.type || 'image/jpeg' } })); } catch (e) { } }
      if (CFG.deviceOnly) { if (!window.caches || !navigator.serviceWorker || !navigator.serviceWorker.controller) throw new Error('photo storage needs the app to finish installing — reload and try again'); return { id: name }; }
      await IDB.put('out', 'photo:' + name, { op: 'photo', name, blob, t: Date.now() + Math.random() });
      pending++; chip(); flush();
      return { id: name };
    }
  };
  window.SP_PHOTO_URL = photoUrl;

  /* ---------- downloads ---------- */
  const downloads = {
    async save({ filename, data }) {
      const blob = data instanceof Blob ? data : new Blob([data], { type: /\.json$/i.test(filename) ? 'application/json' : 'application/octet-stream' });
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
      return true;
    }
  };

  window.claude = {
    use: async name => {
      if (name === 'downloads') return downloads;
      try { await boot(); }
      catch (e) {
        banner('SharePoint storage is not available: ' + e.message + ' — tests will be kept on this device only until this is fixed. See the install guide.');
        throw e;
      }
      // Test copy: photos stay in the form's own storage on this device (kept with each test, no service worker needed).
      return name === 'db' ? db : name === 'assets' ? (CFG.deviceOnly ? null : assets) : null;
    }
  };

  /* ---------- app install: offline files ---------- */
  if ('serviceWorker' in navigator && window.isSecureContext) {
    window.addEventListener('load', () => { navigator.serviceWorker.register('sw.js').catch(() => { }); });
  }
})();
