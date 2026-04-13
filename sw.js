// ── AgriSurvey Service Worker v4 ──
// Strategy: Cache-first for app shell + CDN assets (true offline-first).
// Background Sync for queued submissions.

const CACHE_VERSION = 'agrisurvey-v4';

// App shell — pre-cached on install
const STATIC_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './sw.js',
  './icons/icon-72.png',
  './icons/icon-96.png',
  './icons/icon-128.png',
  './icons/icon-144.png',
  './icons/icon-152.png',
  './icons/icon-192.png',
  './icons/icon-384.png',
  './icons/icon-512.png',
];

// CDN assets — pre-cached on install so they work offline
const CDN_ASSETS = [
  'https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/css/all.min.css',
  'https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/webfonts/fa-solid-900.woff2',
  'https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/webfonts/fa-regular-400.woff2',
  'https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js',
];

const SYNC_TAG = 'agrisurvey-sync';

// ── INSTALL: pre-cache app shell + CDN assets ──
self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_VERSION).then(async cache => {
      // Cache app shell — must succeed (these are local)
      await cache.addAll(STATIC_ASSETS);

      // Cache CDN assets — best-effort (network may be unavailable at install time)
      await Promise.allSettled(
        CDN_ASSETS.map(url =>
          fetch(url, { mode: 'cors' })
            .then(res => { if (res.ok) cache.put(url, res); })
            .catch(() => {}) // silently skip if offline at install time
        )
      );
    })
    .then(() => self.skipWaiting())
  );
});

// ── ACTIVATE: purge old caches, claim all clients immediately ──
self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(
        keys.filter(k => k !== CACHE_VERSION).map(k => caches.delete(k))
      ))
      .then(() => self.clients.claim()) // take control of all tabs without reload
  );
});

// ── FETCH: true offline-first routing ──
self.addEventListener('fetch', event => {
  const { request } = event;
  const url = new URL(request.url);

  if (request.method !== 'GET') return;
  if (!url.protocol.startsWith('http')) return;

  // GAS API → always network (POST submissions handled by app)
  if (url.hostname.includes('script.google.com')) return;

  // Google Drive image thumbnails → network with graceful failure (decorative logos)
  if (url.hostname.includes('drive.google.com')) return;

  // HTML navigation → cache-first, fall back to network, then cached shell
  // This is the key fix: login page loads instantly offline
  if (request.mode === 'navigate') {
    event.respondWith(
      caches.match('./index.html').then(cached => {
        if (cached) {
          // Return cached shell immediately; revalidate in background
          fetch(request).then(res => {
            if (res && res.ok) {
              caches.open(CACHE_VERSION).then(c => c.put('./index.html', res));
            }
          }).catch(() => {});
          return cached;
        }
        // Not in cache yet — try network
        return fetch(request)
          .then(res => {
            if (res && res.ok) {
              const clone = res.clone();
              caches.open(CACHE_VERSION).then(c => c.put('./index.html', clone));
            }
            return res;
          })
          .catch(() => new Response(offlineFallbackHTML(), {
            headers: { 'Content-Type': 'text/html' }
          }));
      })
    );
    return;
  }

  // Google Fonts → stale-while-revalidate (decorative, graceful degradation)
  if (
    url.hostname.includes('fonts.googleapis.com') ||
    url.hostname.includes('fonts.gstatic.com')
  ) {
    event.respondWith(staleWhileRevalidate(request));
    return;
  }

  // All other assets (CDN, icons, local files) → cache-first
  event.respondWith(
    caches.match(request).then(cached => {
      if (cached) return cached;
      return fetch(request).then(response => {
        if (response && response.ok) {
          const clone = response.clone();
          caches.open(CACHE_VERSION).then(c => c.put(request, clone));
        }
        return response;
      }).catch(() => {
        // Return empty 200 for non-critical assets to prevent console errors
        return new Response('', { status: 200 });
      });
    })
  );
});

// ── BACKGROUND SYNC: flush pending survey submissions ──
self.addEventListener('sync', event => {
  if (event.tag === SYNC_TAG) {
    event.waitUntil(flushQueue());
  }
});

async function flushQueue() {
  const db = await openDB();
  const queue = await getAllFromStore(db, 'queue');
  if (!queue.length) return;

  const gasUrl = await getConfig(db, 'gas_url');
  if (!gasUrl) return;

  const failed = [];
  for (const item of queue) {
    try {
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(item)
      });
      await markSynced(db, item.id);
    } catch {
      failed.push(item);
    }
  }

  await clearStore(db, 'queue');
  for (const item of failed) {
    await putInStore(db, 'queue', item);
  }

  const clients = await self.clients.matchAll({ type: 'window' });
  clients.forEach(c => c.postMessage({
    type: 'SYNC_COMPLETE',
    synced: queue.length - failed.length,
    failed: failed.length
  }));
}

// ── PUSH NOTIFICATIONS ──
self.addEventListener('push', event => {
  if (!event.data) return;
  const data = event.data.json();
  event.waitUntil(
    self.registration.showNotification(data.title || 'AgriSurvey', {
      body: data.body || '',
      icon: 'icons/icon-192.png',
      badge: 'icons/icon-72.png'
    })
  );
});

// ══════════════════════════════════════════
//  HELPERS
// ══════════════════════════════════════════

function staleWhileRevalidate(request) {
  return caches.open(CACHE_VERSION).then(cache =>
    cache.match(request).then(cached => {
      const networkFetch = fetch(request).then(response => {
        if (response && response.ok) cache.put(request, response.clone());
        return response;
      }).catch(() => cached);
      return cached || networkFetch;
    })
  );
}

// Minimal inline HTML shown if somehow the cache is empty and network is down
function offlineFallbackHTML() {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
  <title>AgriSurvey — Offline</title>
  <style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#0b2416;color:#e8c847;font-family:sans-serif;text-align:center;padding:24px}
  h1{font-size:1.4rem;margin-bottom:8px}.sub{color:rgba(255,255,255,.5);font-size:.9rem;margin-bottom:24px}
  button{background:#e8c847;color:#0b2416;border:none;padding:12px 28px;border-radius:100px;font-size:1rem;font-weight:700;cursor:pointer}
  </style></head><body>
  <div><div style="font-size:3rem;margin-bottom:12px">🌱</div>
  <h1>AgriSurvey</h1>
  <p class="sub">You are offline. Please open the app once while connected to the internet to enable full offline mode.</p>
  <button onclick="location.reload()">Try Again</button></div>
  </body></html>`;
}

// Minimal IndexedDB helpers — mirrors the DB schema used in index.html
function openDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('AgriSurveyDB', 1);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
    req.onupgradeneeded = e => {
      const db = e.target.result;
      ['responses', 'queue', 'config', 'users'].forEach(name => {
        if (!db.objectStoreNames.contains(name))
          db.createObjectStore(name, { keyPath: name === 'config' || name === 'users' ? 'key' : 'id' });
      });
    };
  });
}

function getAllFromStore(db, store) {
  return new Promise((resolve, reject) => {
    const req = db.transaction(store, 'readonly').objectStore(store).getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => reject(req.error);
  });
}

function putInStore(db, store, item) {
  return new Promise((resolve, reject) => {
    const req = db.transaction(store, 'readwrite').objectStore(store).put(item);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
}

function clearStore(db, store) {
  return new Promise((resolve, reject) => {
    const req = db.transaction(store, 'readwrite').objectStore(store).clear();
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  });
}

function getConfig(db, key) {
  return new Promise((resolve, reject) => {
    const req = db.transaction('config', 'readonly').objectStore('config').get(key);
    req.onsuccess = () => resolve(req.result ? req.result.value : null);
    req.onerror = () => reject(req.error);
  });
}

function markSynced(db, id) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction('responses', 'readwrite');
    const store = tx.objectStore('responses');
    const req = store.get(id);
    req.onsuccess = () => {
      const rec = req.result;
      if (rec) { rec.synced = true; store.put(rec); }
      resolve();
    };
    req.onerror = () => reject(req.error);
  });
}
