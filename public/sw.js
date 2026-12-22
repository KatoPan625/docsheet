const prefix = 'docsheet-'
const cacheName = prefix + '__VERSION__'
const urls = '__PRECACHE__'

self.addEventListener('install', event => {
  event.waitUntil(caches.open(cacheName).then(cache =>
    cache.addAll(urls.map(url => new Request(url, { cache: 'reload' }))),
  ))
})

self.addEventListener('activate', event => {
  event.waitUntil(activate())
})

async function activate() {
  const keys = await caches.keys()
  await Promise.all(keys.filter(key => key.startsWith(prefix) && key !== cacheName)
    .map(key => caches.delete(key)))
  await self.clients.claim()
}

async function navigate(request, pathname) {
  try {
    return await fetch(request)
  } catch {
    const cache = await caches.open(cacheName)
    return cache.match(pathname === '/privacy.html' ? pathname : '/index.html', { ignoreVary: true })
  }
}

async function cacheFirst(request) {
  const cache = await caches.open(cacheName)
  const hit = await cache.match(request, { ignoreVary: true })
  if (hit) return hit

  const response = await fetch(request)
  if (response.ok && response.type === 'basic' && !response.redirected) {
    // Keep the original bytes and headers, including for compressed OCR data.
    await cache.put(request, response.clone()).catch(() => {})
  }
  return response
}

self.addEventListener('fetch', event => {
  const { request } = event
  if (request.method !== 'GET') return
  const { origin, pathname } = new URL(request.url)
  if (origin !== self.location.origin) return

  if (request.mode === 'navigate') {
    event.respondWith(navigate(request, pathname))
  } else if (urls.includes(pathname) || pathname.startsWith('/ocr/') || pathname.startsWith('/assets/')) {
    event.respondWith(cacheFirst(request))
  }
})
