/* ============================================================
   R19 Management · service worker
   - Permite abrir la app sin conexión (con los datos guardados en el dispositivo).
   - HTML, CSS y JS: primero red (así siempre se ve la última versión publicada)
     y, si no hay conexión, la copia guardada. Se pide siempre al servidor
     ("no-cache"): GitHub Pages deja guardar los archivos 10 minutos en la memoria
     del navegador y, sin esto, una actualización podía tardar en verse.
   - Imágenes y librería de Microsoft: copia guardada, actualizándose en segundo plano.
   - Nunca guarda en caché las llamadas a Microsoft Graph ni al inicio de sesión.
   Si cambias imágenes o iconos, sube el número de CACHE_VERSION.
   ============================================================ */

const CACHE_VERSION = "r19-v3-4";
const NETWORK_TIMEOUT_MS = 4000;

const MSAL_URL = "https://cdn.jsdelivr.net/npm/@azure/msal-browser@4.26.2/lib/msal-browser.min.js";
const JSPDF_URL = "https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js";

const PRECACHE_URLS = [
  "./",
  "./index.html",
  "./styles.css",
  "./app.js",
  "./manifest.webmanifest",
  "./r19-building.jpg",
  "./icon-192.png",
  "./icon-512.png",
  "./icon-maskable-512.png",
  "./apple-touch-icon.png"
];

self.addEventListener("install", function (event) {
  event.waitUntil((async function () {
    const cache = await caches.open(CACHE_VERSION);
    /* "reload": al instalar una versión nueva, descarga los archivos del servidor, no de la memoria del navegador. */
    await cache.addAll(PRECACHE_URLS.map(function (url) { return new Request(url, { cache: "reload" }); }));

    try {
      const response = await fetch(new Request(MSAL_URL, { mode: "cors", credentials: "omit" }));
      if (response.ok) await cache.put(MSAL_URL, response);
    } catch (error) {
      /* Sin conexión durante la instalación: se guardará la primera vez que se use. */
    }

    await self.skipWaiting();
  })());
});

self.addEventListener("activate", function (event) {
  event.waitUntil((async function () {
    const names = await caches.keys();
    await Promise.all(names.filter(function (name) {
      return name.startsWith("r19-") && name !== CACHE_VERSION;
    }).map(function (name) {
      return caches.delete(name);
    }));
    await self.clients.claim();
  })());
});

self.addEventListener("fetch", function (event) {
  const request = event.request;
  if (request.method !== "GET") return;

  const url = new URL(request.url);

  if (url.href === MSAL_URL || url.href === JSPDF_URL) {
    event.respondWith(cacheFirst(request));
    return;
  }

  if (url.origin !== self.location.origin) return;

  if (request.mode === "navigate") {
    event.respondWith(networkFirst(request, "./index.html"));
    return;
  }

  if (["script", "style", "manifest"].includes(request.destination)) {
    event.respondWith(networkFirst(request));
    return;
  }

  if (request.destination === "image") {
    event.respondWith(staleWhileRevalidate(event));
    return;
  }

  /* Cualquier otro recurso propio: red y, sin conexión, la copia guardada si existe. */
  event.respondWith(fetch(request).catch(async function () {
    const cached = await caches.match(request, { ignoreSearch: true });
    return cached || Response.error();
  }));
});

async function networkFirst(request, cacheKey) {
  const cache = await caches.open(CACHE_VERSION);
  const key = cacheKey || request;

  /* Se pregunta siempre al servidor; si el archivo no ha cambiado, responde muy rápido. */
  const network = fetch(new Request(request.url, { cache: "no-cache", credentials: "same-origin" })).then(function (response) {
    if (response.ok) cache.put(key, response.clone());
    return response;
  });

  const cached = await cache.match(key, { ignoreSearch: true });
  if (!cached) return network;

  const timeout = new Promise(function (resolve) {
    setTimeout(function () { resolve(cached); }, NETWORK_TIMEOUT_MS);
  });

  return Promise.race([network.catch(function () { return cached; }), timeout]);
}

async function cacheFirst(request) {
  const cache = await caches.open(CACHE_VERSION);
  const cached = await cache.match(request.url);
  if (cached) return cached;

  const response = await fetch(request);
  if (response.ok) cache.put(request.url, response.clone());
  return response;
}

async function staleWhileRevalidate(event) {
  const cache = await caches.open(CACHE_VERSION);
  const cached = await cache.match(event.request, { ignoreSearch: true });

  const network = fetch(event.request).then(function (response) {
    if (response.ok) cache.put(event.request, response.clone());
    return response;
  }).catch(function () {
    return cached || Response.error();
  });

  if (cached) {
    event.waitUntil(network);
    return cached;
  }
  return network;
}
