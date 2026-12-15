/* Service worker SIMS: menyimpan kerangka aplikasi, Chart.js, dan font agar bisa dibuka tanpa sinyal.
   Data API (Apps Script) tidak pernah di-cache di sini; data tersimpan ada di localStorage halaman. */
const VER = 'sims-v3';
const SHELL = ['./', './index.html', './manifest.json', './icons/icon-192.png', './icons/icon-512.png'];
const CDN = ['https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js', 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'];
const FONT_CSS = ['https://fonts.googleapis.com/css2?family=Barlow:wght@400;500;600;700&family=Barlow+Condensed:ital,wght@1,700;1,800&display=swap'];
const THIRD = /^(cdnjs\.cloudflare\.com|fonts\.googleapis\.com|fonts\.gstatic\.com)$/;

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VER).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== VER).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

/* Dipanggil tombol "Siapkan offline". Berkas wajib gagal => ok:false. Font bersifat opsional. */
async function precache() {
  const c = await caches.open(VER);
  await c.addAll(SHELL);
  for (const u of CDN) {
    const r = await fetch(u, { mode: 'cors' });
    if (!r.ok) throw new Error('Gagal mengunduh ' + u);
    await c.put(u, r);
  }
  for (const u of FONT_CSS) {
    try {
      const r = await fetch(u, { mode: 'cors' });
      if (!r.ok) continue;
      const css = await r.clone().text();
      await c.put(u, r);
      const files = new Set((css.match(/url\((https:[^)]+)\)/g) || []).map(x => x.slice(4, -1)));
      for (const f of files) {
        try { const fr = await fetch(f, { mode: 'cors' }); if (fr.ok) await c.put(f, fr); } catch (err) { /* font opsional */ }
      }
    } catch (err) { /* font opsional */ }
  }
}

self.addEventListener('message', e => {
  if (!e.data || e.data.type !== 'precache' || !e.ports[0]) return;
  const port = e.ports[0];
  e.waitUntil(precache().then(
    () => port.postMessage({ ok: true }),
    err => port.postMessage({ ok: false, error: String(err) })
  ));
});

self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return;

  if (THIRD.test(url.hostname)) {                       // CDN dan font: cache dulu, jaringan bila belum ada
    e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => {
      if (r.ok || r.type === 'opaque') { const cp = r.clone(); caches.open(VER).then(c => c.put(req, cp)); }
      return r;
    })));
    return;
  }
  if (url.origin !== location.origin) return;           // Apps Script dan lainnya: langsung ke jaringan

  e.respondWith(fetch(req).then(r => {                  // berkas sendiri: jaringan dulu, cadangan dari cache
    if (r.ok) { const cp = r.clone(); caches.open(VER).then(c => c.put(req, cp)); }
    return r;
  }).catch(() => caches.match(req, { ignoreSearch: true }).then(hit => hit || caches.match('./index.html'))));
});
