// @ts-check
const CACHE_VERSION = "v1.17.22";
const APP_CACHE = `excel-wb-shell-${CACHE_VERSION}`;
const HEAVY_CACHE = `excel-wb-heavy-${CACHE_VERSION}`;
const RUNTIME_CACHE = `excel-wb-runtime-${CACHE_VERSION}`;
// Spięte z CACHE_VERSION (nie osobna stała) — inaczej npm run release bumpuje tylko
// CACHE_VERSION i literalne ?v= w index.html, a ASSET_V zostaje w tyle: precache
// instalacyjny celuje wtedy w URL-e, których strona już nie prosi (cache miss na
// starcie, offline-first dla JS/CSS realnie nie działa do pierwszego online-visit).
const ASSET_V = CACHE_VERSION;
// plik z menu „Udostępnij” (Android) czeka tu, aż strona go odbierze (app/launch-files.js)
const SHARE_CACHE = "excel-wb-share";
// Pobrany asystent AI (~1,5 GB) = CACHE_KEY w app/local-ai.js; usuwa go tylko użytkownik („Usuń pobrany model”).
const LOCAL_AI_MODEL_CACHE = "local-ai-models-v1";
// Po tylu ms bez odpowiedzi sieci start idzie z cache (patrz handler nawigacji).
const NAVIGATION_TIMEOUT_MS = 3000;

const SHELL_ASSETS = [
  "./",
  "./index.html",
  "./manifest.json",
  `./styles/toast-stack.css?v=${ASSET_V}`,
  `./styles/app.css?v=${ASSET_V}`,
  `./styles/ribbon.css?v=${ASSET_V}`,
  `./styles/quick-wheel.css?v=${ASSET_V}`,
  `./styles/command-palette.css?v=${ASSET_V}`,
  "./assets/fonts/space-grotesk-latin.woff2",
  "./assets/fonts/space-grotesk-latin-ext.woff2",
  `./app/toast-stack.js?v=${ASSET_V}`,
  `./app/core.js?v=${ASSET_V}`,
  `./app/nf-engine.js?v=${ASSET_V}`,
  `./app/nf-bridge.js?v=${ASSET_V}`,
  `./app/language.js?v=${ASSET_V}`,
  `./app/app-dialog.js?v=${ASSET_V}`,
  `./app/office-password.js?v=${ASSET_V}`,
  `./app/theme-early.js?v=${ASSET_V}`,
  `./app/similar-names.js?v=${ASSET_V}`,
  `./app/table-structure.js?v=${ASSET_V}`,
  `./app/analysis.js?v=${ASSET_V}`,
  `./app/analysis-heavy.js?v=${ASSET_V}`, // leniwy (analysis.js) — offline od pierwszego startu
  `./app/cursor-hint.js?v=${ASSET_V}`, // leniwy (core.js)
  `./app/smart-filters.js?v=${ASSET_V}`,
  `./app/filter-bar.js?v=${ASSET_V}`,
  `./app/qs-history.js?v=${ASSET_V}`,
  `./app/undo.js?v=${ASSET_V}`,
  `./app/layout-edit.js?v=${ASSET_V}`,
  `./app/drafts.js?v=${ASSET_V}`,
  `./app/session-resume.js?v=${ASSET_V}`,
  `./app/recent-files.js?v=${ASSET_V}`,
  `./app/row-grow.js?v=${ASSET_V}`,
  `./app/shortcuts.js?v=${ASSET_V}`,
  `./app/app-settings.js?v=${ASSET_V}`,
  `./app/number-format.js?v=${ASSET_V}`,
  `./app/excel-date-format.js?v=${ASSET_V}`,
  `./app/excel-fonts.js?v=${ASSET_V}`,
  `./app/workbook.js?v=${ASSET_V}`,
  `./app/xlsx-wasm.js?v=${ASSET_V}`,
  `./app/xlsx-read-worker.js?v=${ASSET_V}`,
  `./app/wasm/sheet-core.wasm?v=${ASSET_V}`,
  `./app/office-crypt-worker.js?v=${ASSET_V}`, // pliki z hasłem: leniwe, ale mają działać offline od razu po instalacji
  `./app/office-crypt.js?v=${ASSET_V}`,
  `./app/wasm/office-crypt.wasm?v=${ASSET_V}`,
  `./app/xlsx-patch.js?v=${ASSET_V}`,
  `./app/xlsx-grow.js?v=${ASSET_V}`,
  `./app/xlsx-layout.js?v=${ASSET_V}`,
  `./app/table.js?v=${ASSET_V}`,
  `./app/virt-rows.js?v=${ASSET_V}`,
  `./app/conditional-formatting.js?v=${ASSET_V}`,
  `./app/formula-engine.js?v=${ASSET_V}`,
  `./app/formula-backend.js?v=${ASSET_V}`,
  `./app/formula-wasm-worker.js?v=${ASSET_V}`,
  `./app/sheet-ops.js?v=${ASSET_V}`,
  `./app/row-ops.js?v=${ASSET_V}`,
  `./app/cf-rules.js?v=${ASSET_V}`,
  `./app/charts-file.js?v=${ASSET_V}`,
  `./app/charts-draw.js?v=${ASSET_V}`,
  `./app/formula-calc.js?v=${ASSET_V}`,
  `./app/formula-explain.js?v=${ASSET_V}`,
  `./app/data-validation.js?v=${ASSET_V}`,
  `./app/derived-columns.js?v=${ASSET_V}`,
  `./app/formulas.js?v=${ASSET_V}`,
  `./app/edit-tools.js?v=${ASSET_V}`,
  `./app/cell-format.js?v=${ASSET_V}`,
  `./app/sheet-edit-ui.js?v=${ASSET_V}`,
  `./app/formula-ui.js?v=${ASSET_V}`,
  `./app/mini-bar.js?v=${ASSET_V}`,
  `./app/quick-wheel.js?v=${ASSET_V}`,
  `./app/quick-wheel-sheet.js?v=${ASSET_V}`,
  `./app/command-palette.js?v=${ASSET_V}`,
  `./app/sheet-palette.js?v=${ASSET_V}`,
  `./app/frame-compact.js?v=${ASSET_V}`,
  `./app/ribbon-classic.js?v=${ASSET_V}`,
  `./app/ribbon.js?v=${ASSET_V}`,
  `./app/backstage.js?v=${ASSET_V}`,
  `./app/rail.js?v=${ASSET_V}`,
  `./app/drawer-tabs.js?v=${ASSET_V}`,
  `./app/key-bar.js?v=${ASSET_V}`,
  `./app/cell-notes.js?v=${ASSET_V}`,
  `./app/changed-rows.js?v=${ASSET_V}`,
  `./app/anonymize-core.js?v=${ASSET_V}`,
  `./app/anonymize-tools.js?v=${ASSET_V}`,
  `./app/anonymize-zip.js?v=${ASSET_V}`,
  `./app/anonymize-ui.js?v=${ASSET_V}`,
  `./app/autofill.js?v=${ASSET_V}`,
  `./app/header-edit.js?v=${ASSET_V}`,
  `./app/value-filter.js?v=${ASSET_V}`,
  `./app/sheet-ops-ui.js?v=${ASSET_V}`,
  `./app/row-ops-ui.js?v=${ASSET_V}`,
  `./app/cf-rules-ui.js?v=${ASSET_V}`,
  `./app/charts-ui.js?v=${ASSET_V}`,
  `./app/move-cells.js?v=${ASSET_V}`,
  `./app/csv-import.js?v=${ASSET_V}`,
  `./app/ui-controls.js?v=${ASSET_V}`,
  `./app/offline-status.js?v=${ASSET_V}`,
  `./app/transcribe.js?v=${ASSET_V}`,
  `./app/entry-core.js?v=${ASSET_V}`,
  `./app/entry.js?v=${ASSET_V}`,
  `./app/local-ai.js?v=${ASSET_V}`,
  `./app/local-ai-worker.js?v=${ASSET_V}`,
  `./app/nl-query.js?v=${ASSET_V}`,
  `./app/report-layout.js?v=${ASSET_V}`,
  `./app/report.js?v=${ASSET_V}`,
  `./app/report-structure.js?v=${ASSET_V}`,
  `./app/freeze-pane.js?v=${ASSET_V}`,
  `./app/app-frame.js?v=${ASSET_V}`,
  `./app/render-budget.js?v=${ASSET_V}`,
  `./app/scroll-diagnostics.js?v=${ASSET_V}`,
  `./app/debug-loaders.js?v=${ASSET_V}`,
  `./app/build-rows-core.js?v=${ASSET_V}`,
  `./app/build-rows-worker.js?v=${ASSET_V}`,
  `./app/cell-spill.js?v=${ASSET_V}`,
  `./app/launch-files.js?v=${ASSET_V}`,
  `./app/bootstrap.js?v=${ASSET_V}`,
  // Bez nich nie otworzy się żaden plik, więc wersja bez nich nie jest gotowa (~0,36 MB po kompresji). Dawniej dochodziły dopiero
  // po „Aktualizuj”, gdy stare były już skasowane: przy milczącej sieci „Wczytywanie pliku...” kręciło się bez końca.
  `./lib/xlsx.full.min.js?v=${ASSET_V}`,
  `./lib/jszip.min.js?v=${ASSET_V}`,
  "./assets/images/favicon.png?v=20261114-logo",
  "./assets/images/apple-touch-icon.png?v=20261114-logo",
  "./assets/images/icon-192.png?v=20261114-logo",
  "./assets/images/icon-512.png?v=20261114-logo",
  "./assets/images/icon-maskable-192.png?v=20261114-logo",
  "./assets/images/icon-maskable-512.png?v=20261114-logo",
  "./assets/images/logo-mateusz-transparent.webp",
  "./assets/images/logo-mateusz-orange.webp",
  "./assets/images/logo-refresh.webp",
];

// [EN] Large libs + media — separate bucket; still precached so offline stays intact after install
const HEAVY_ASSETS = [
  "./lib/html2canvas.min.js", // „Pobierz PDF” w raporcie — ma działać offline
  `./app/wasm/sheet-formula.wasm?v=${ASSET_V}`, // silnik ~498 funkcji Excela (leniwy Worker, dociągany w tle pod offline)
  "./assets/media/mateusz-intro.mp4",
];

// manifest.json też z pamięci: Safari wstrzymuje na nim „load”, a z nim zejście ekranu powitalnego
function isStaticAsset(url) {
  return /(?:\.(?:css|js|wasm|png|svg|jpg|jpeg|gif|webp|ico|woff2?|mp4)|\/manifest\.json)$/i.test(url.pathname);
}

function isHeavyAsset(url) {
  return /\/lib\/html2canvas\.min\.js$/i.test(url.pathname)
    || /\/assets\/media\/mateusz-intro\.mp4$/i.test(url.pathname)
    || /\/app\/wasm\/sheet-formula\.wasm$/i.test(url.pathname);
}

// Lokalnie (npm run dev) pliki zmieniają się bez podbicia ?v=, więc tam zostaje
// stale-while-revalidate — inaczej po edycji widać by było stary kod aż do release.
function isImmutableAsset(url) {
  if (/^(?:localhost|127\.0\.0\.1|\[::1\])$/.test(self.location.hostname)) return false;
  return url.searchParams.has("v");
}

function cacheNameForUrl(url) {
  if (isHeavyAsset(url)) return HEAVY_CACHE;
  return RUNTIME_CACHE;
}

// Instalacja pobiera wszystko, bez czego nie da się otworzyć pliku. Dzieje się to w tle, pod starą
// wersją, a nowa włącza się dopiero po „Aktualizuj”. Film z intro, silnik formuł i PDF raportu
// dogrywamy po aktywacji, z opóźnieniem, a gdyby service worker został w międzyczasie uśpiony —
// i tak trafią do cache przy pierwszym użyciu, bo handler fetch zapisuje je do HEAVY_CACHE.
self.addEventListener("install", (/** @type {any} */ event) => {
  event.waitUntil(
    // Bez .catch: addAll jest „wszystko albo nic” — połknięty błąd (chwila bez sieci)
    // instalował wersję z PUSTĄ powłoką, a activate kasował poprzedni cache, więc
    // offline aplikacja już nie wstawała. Nieudana instalacja zostawia starą wersję
    // i przeglądarka spróbuje ponownie przy następnym wejściu.
    caches.open(APP_CACHE).then((cache) => cache.addAll(SHELL_ASSETS))
  );
});

function precacheHeavyAssetsLater(delayMs = 8000) {
  return /** @type {Promise<void>} */ (new Promise((resolve) => {
    setTimeout(async () => {
      try {
        const cache = await caches.open(HEAVY_CACHE);
        for (const asset of HEAVY_ASSETS) {
          // Pojedynczo i sekwencyjnie — równoległe addAll potrafi zapchać łącze telefonu.
          if (await cache.match(asset)) continue;
          try { await cache.add(asset); } catch (_) { /* dogramy przy pierwszym użyciu */ }
        }
      } catch (_) {
        // brak miejsca / prywatny tryb — zostaje ścieżka „cache przy pierwszym użyciu"
      }
      resolve();
    }, delayMs);
  }));
}

self.addEventListener("activate", (/** @type {any} */ event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== APP_CACHE && key !== HEAVY_CACHE && key !== RUNTIME_CACHE && key !== SHARE_CACHE && key !== LOCAL_AI_MODEL_CACHE)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
  // Ciężkie zasoby dogrywamy po chwili, już poza ścieżką krytyczną startu — ale NIE przez
  // event.waitUntil: dopóki aktywacja trwa, przeglądarka wstrzymuje WSZYSTKIE zapytania
  // strony (biały ekran po „Aktualizuj” przez 8 s zwłoki + pobieranie; lekcja z Documents
  // Workbench 2026-09-29). Gdy worker zostanie uśpiony wcześniej — pliki trafią do cache
  // przy pierwszym użyciu.
  precacheHeavyAssetsLater();
});

self.addEventListener("message", (event) => {
  if (event.data && event.data.type === "SKIP_WAITING") {
    self.skipWaiting();
  }
});

// share_target (manifest.json): Android wysyła udostępniony arkusz POST-em — odkładamy go
// do cache i przekierowujemy na stronę, która go otworzy (./?open=shared).
async function receiveSharedFile(request) {
  try {
    const form = await request.formData();
    const file = form.getAll("file").find((f) => f && typeof f === "object" && f.size >= 0);
    if (file) {
      const cache = await caches.open(SHARE_CACHE);
      await cache.put("./__shared-file", new Response(file, {
        headers: { "Content-Type": file.type || "application/octet-stream", "X-File-Name": encodeURIComponent(file.name || "arkusz.xlsx") },
      }));
    }
  } catch (_) { /* uszkodzone dane — strona po prostu nic nie otworzy */ }
  return Response.redirect("./?open=shared", 303);
}

self.addEventListener("fetch", (/** @type {any} */ event) => {
  const { request } = event;
  if (request.method === "POST" && new URL(request.url).pathname.endsWith("/share-target")) {
    event.respondWith(receiveSharedFile(request));
    return;
  }
  if (request.method !== "GET") return;

  const reqUrl = new URL(request.url);
  const sameOrigin = reqUrl.origin === self.location.origin;
  // silnik AI (~27 MB wasm, lib/transformers): Transformers.js trzyma go we własnym cache (useWasmCache),
  // kopia w cache wersji aplikacji byłaby pobierana od nowa po każdym wydaniu
  if (sameOrigin && /\/lib\/transformers\/[^/]+\.wasm$/i.test(reqUrl.pathname)) return;

  if (request.mode === "navigate") {
    // Sieć najpierw (świeży index.html, gdy jest zasięg), ale z LIMITEM czasu. Bez niego
    // przy słabym zasięgu („jest kreska, a nic nie przechodzi") start apki z ikony wisiał
    // na białym ekranie aż przeglądarka sama porzuci żądanie — nawet kilkadziesiąt sekund,
    // choć cała apka leży w cache. Po limicie podajemy stronę z cache; żądanie sieciowe
    // leci dalej w tle i jeśli dojdzie, odświeża cache na następne otwarcie.
    const network = fetch(request).then((response) => {
      if (response && response.ok) {
        const copy = response.clone();
        caches.open(RUNTIME_CACHE).then((cache) => cache.put(request, copy)).catch(() => {});
      }
      return response;
    });
    const fromCache = async () => (await caches.match(request)) || caches.match("./index.html");
    event.respondWith(new Promise((resolve) => {
      let settled = false;
      const finish = (res) => { if (!settled && res) { settled = true; resolve(res); } };
      const timer = setTimeout(async () => {
        const cached = await fromCache();
        if (cached) finish(cached);
      }, NAVIGATION_TIMEOUT_MS);
      network
        .then((res) => { clearTimeout(timer); finish(res); })
        .catch(async () => {
          clearTimeout(timer);
          const cached = await fromCache();
          if (cached) finish(cached);
          else finish(Response.error());
        });
    }));
    event.waitUntil(network.catch(() => {}));
    return;
  }

  // &r=… znaczy tylko „zapytaj sieć jeszcze raz” (app/workbook.js): w pamięci plik leży pod zwykłym adresem
  let key = /** @type {Request | string} */ (request);
  if (reqUrl.searchParams.has("r")) {
    const plain = new URL(reqUrl);
    plain.searchParams.delete("r");
    key = plain.href;
  }

  if (sameOrigin && isStaticAsset(reqUrl) && isImmutableAsset(reqUrl)) {
    // Plik z numerem wersji w adresie (?v=…) nigdy się nie zmienia — nowa wersja apki
    // to nowy adres. Dawniej każdy start i tak dopytywał sieć o ~25 takich plików
    // (stale-while-revalidate), czyli komplet zapytań na telefonie przy KAŻDYM otwarciu,
    // w samym środku startu. Teraz: z cache, a sieć tylko gdy pliku w cache brak.
    event.respondWith(
      caches.match(key).then((cached) => cached || fetch(request).then((response) => {
        if (response && response.ok) {
          const copy = response.clone();
          caches.open(cacheNameForUrl(reqUrl)).then((cache) => cache.put(key, copy)).catch(() => {});
        }
        return response;
      }))
    );
    return;
  }

  if (sameOrigin && isStaticAsset(reqUrl)) {
    event.respondWith(
      caches.match(key).then((cached) => {
        const network = fetch(request)
          .then((response) => {
            if (response && response.ok) {
              const copy = response.clone();
              const bucket = isHeavyAsset(reqUrl) ? HEAVY_CACHE : cacheNameForUrl(reqUrl);
              caches.open(bucket).then((cache) => cache.put(key, copy)).catch(() => {});
            }
            return response;
          })
          .catch(() => cached);
        return cached || network;
      })
    );
  }
});
