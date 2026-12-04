// ══════════════════════════════════════════════════════════════
// SERVICE WORKER — cachet alleen het "omhulsel" van de app
// (HTML/CSS/JS/iconen), zodat het icoon en de basisopmaak ook
// zonder internet meteen verschijnen. Data komt ALTIJD live uit
// SharePoint — die wordt hier nooit gecachet.
// ══════════════════════════════════════════════════════════════
const CACHE_NAAM = 'rozal-inzien-v10';
const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './css/style.css',
  './js/config.js',
  './js/auth.js',
  './js/graph.js',
  './js/data.js',
  './js/app.js',
  './js/inmeten-excel.js',
  './js/inmeten.js',
  './js/fotos.js',
  './js/boekingen.js',
  './js/gereden.js',
  './js/productfotos.js',
  './js/menu.js',
  './js/msal-browser.min.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
];

self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE_NAAM).then(cache => cache.addAll(APP_SHELL)));
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(namen => Promise.all(namen.filter(n => n !== CACHE_NAAM).map(n => caches.delete(n))))
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  const url = event.request.url;
  // Nooit cachen: Microsoft login/graph verkeer — dat moet altijd live zijn
  if (url.includes('login.microsoftonline.com') || url.includes('graph.microsoft.com') || url.includes('sharepoint.com') || url.includes('azurewebsites.net')) {
    return; // laat gewoon door naar het netwerk
  }
  // Kaart (Gereden-tab): kaarttegels, kaartbibliotheek en adres-opzoeken niet in de cache stoppen
  if (url.includes('cartocdn.com') || url.includes('openstreetmap.org') || url.includes('unpkg.com')) {
    return;
  }

  // Iconen veranderen zelden — die mogen gewoon uit cache (snel)
  if (url.includes('/icons/')) {
    event.respondWith(caches.match(event.request).then(cached => cached || fetch(event.request)));
    return;
  }

  // Alle code (HTML/JS/CSS/manifest): ALTIJD eerst proberen live op te halen,
  // zodat een nieuwe upload direct zichtbaar is. Cache is puur een reserve
  // voor het geval er geen internet is.
  event.respondWith(
    fetch(event.request, { cache: 'no-cache' })   // omzeil de browser-/GitHub-cache: altijd de nieuwste versie ophalen
      .then(resp => {
        const kopie = resp.clone();
        caches.open(CACHE_NAAM).then(cache => cache.put(event.request, kopie));
        return resp;
      })
      .catch(() => caches.match(event.request))
  );
});
