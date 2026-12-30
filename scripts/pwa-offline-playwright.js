// pwa-offline-playwright.js — zachowanie service workera (sw.js) na PRAWDZIWYM SW.
//
// Własny serwer z logiem żądań i trybem „zawieszonej sieci", adres pwa.localhost (nie
// localhost — tam SW celowo zostawia stale-while-revalidate dla wygody developmentu).
//
// Co musi być prawdą:
//   1. drugie otwarcie NIE pyta serwera o pliki z ?v= (są niezmienne, idą z cache),
//   2. „jest kreska, a nic nie przechodzi" (serwer nie odpowiada na nawigację):
//      apka startuje z cache po ~3 s, a nie wisi na białym ekranie,
//   3. pełny offline: apka startuje, wczytuje plik (xlsx z cache) i pokazuje tabelę,
//   4. worker buildRows ładuje się offline (importScripts z wersją = adres z precache),
//   5. aktualizacja apki zostawia pobrany model asystenta AI (cały i przerwany), kasuje stary cache apki i nieznane cache,
//   6. „Usuń pobrany model” kasuje cały cache modelu i tylko jego, także po przerwanym pobraniu i bez WebGPU,
//   7. „Odśwież aplikację” nie rusza modelu.
//
// APP_DIR=dist: to samo na zbudowanej wersji (po `npm run build`).

const { chromium } = require("playwright");
require("./evaluate-reply.cjs");
const http = require("http");
const fs = require("fs");
const path = require("path");

const REPO = path.join(__dirname, "..");
const ROOT = path.join(REPO, process.env.APP_DIR || "");
// nazwa prosto z aplikacji: zmiana w local-ai.js bez zmiany w sw.js ma tu paść
const AI_CACHE = fs.readFileSync(path.join(REPO, "app/local-ai.js"), "utf8").match(/CACHE_KEY = "([^"]+)"/)[1];
const SHARE_CACHE = "excel-wb-share"; // jedyny inny cache, który aktualizacja ma zostawić
const STALE_CACHES = ["excel-wb-shell-v0.00.01", "excel-wb-heavy-v0.00.01", "excel-wb-runtime-v0.00.01", "nieznany-cache", `${AI_CACHE}-kopia`, "local-ai-models-v0"];
const HOST = "pwa.localhost"; // *.localhost = bezpieczny kontekst (SW działa), ale nie „localhost" z sw.js
let ORIGIN = `http://${HOST}`; // port dopisuje run(): system daje wolny, więc dwie bramki naraz się nie zderzają
const FILE = path.join(__dirname, "stress-test-workbench.xlsx");
// SLEEP_SCALE (run-tests.mjs): skraca przerwy „odczekaj po kroku” w szybkim przebiegu;
// powtórka porażki idzie ze skalą 1 (pełne przerwy). sleepFixed = przerwa, która MUSI
// przeczekać timer aplikacji (debounce, opóźnienie podpowiedzi, bezczynność) — bez skali.
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));
const sleepFixed = (ms) => new Promise((r) => setTimeout(r, ms)); // eslint-disable-line no-unused-vars

const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css", ".json": "application/json", ".png": "image/png", ".webp": "image/webp", ".woff2": "font/woff2", ".mp4": "video/mp4", ".svg": "image/svg+xml" };
let log = [];
let hangNavigations = false;
let swOverride = null; // treść „nowego wydania” sw.js
const hung = [];
const server = http.createServer((req, res) => {
  const url = new URL(req.url, ORIGIN);
  log.push(url.pathname + url.search);
  const isNav = url.pathname === "/" || url.pathname.endsWith(".html");
  if (hangNavigations && isNav) { hung.push(res); return; } // nigdy nie odpowiada
  if (swOverride && url.pathname === "/sw.js") { res.writeHead(200, { "Content-Type": "text/javascript", "Cache-Control": "no-store" }); res.end(swOverride); return; }
  let file = path.join(ROOT, decodeURIComponent(url.pathname));
  if (url.pathname === "/") file = path.join(ROOT, "index.html");
  if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
  fs.createReadStream(file).pipe(res);
});

async function run() {
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  ORIGIN += `:${server.address().port}`;
  const browser = await chromium.launch({
    headless: true,
    args: [`--host-resolver-rules=MAP ${HOST} 127.0.0.1`],
  });
  const context = await browser.newContext({ viewport: { width: 900, height: 800 } });
  await context.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    // przeglądarka testowa nie ma karty graficznej; test-gpu=1 udaje WebGPU z f16, bez tego „bez WebGPU”
    const gpu = localStorage.getItem("test-gpu") ? { requestAdapter: async () => ({ features: new Set(["shader-f16"]) }) } : undefined;
    Object.defineProperty(navigator, "gpu", { configurable: true, value: gpu });
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));

  const results = [];
  const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

  // Pierwsze wejście: instalacja SW + precache powłoki, potem dogranie ciężkich zasobów.
  await page.goto(ORIGIN + "/", { waitUntil: "load" });
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload({ waitUntil: "load" }); // teraz strona jest kontrolowana
  check("SW kontroluje stronę", await page.evaluate(() => !!navigator.serviceWorker.controller));
  // xlsx/jszip trafiają do cache przy pierwszym użyciu (albo po 8 s z activate)
  await page.evaluate(() => ensureXlsxLibs(false));
  await page.evaluate(() => { const wb = XLSX.utils.book_new(); return !!wb; });
  await sleep(1500);

  // 1) Drugie otwarcie: zero zapytań o pliki z ?v=
  log = [];
  await page.reload({ waitUntil: "load" });
  await sleep(1500);
  const versioned = log.filter((u) => /[?&]v=/.test(u) && !u.startsWith("/sw.js"));
  check("ponowne otwarcie nie pyta sieci o pliki z ?v=", versioned.length === 0, versioned.slice(0, 5).join(", ") || `zapytań łącznie: ${log.length}`);

  // 2) Zawieszona sieć przy nawigacji → start z cache po limicie
  hangNavigations = true;
  const t0 = Date.now();
  await page.reload({ waitUntil: "load", timeout: 15000 });
  const waited = Date.now() - t0;
  const booted = await page.evaluate(() => !!document.getElementById("fileInput") && typeof ensureXlsxLibs === "function");
  check("zawieszona sieć: start z cache w < 6 s", booted && waited < 6000, `${waited} ms`);
  hangNavigations = false;
  hung.splice(0).forEach((res) => { try { res.destroy(); } catch (_) {} });

  // 3) + 4) Pełny offline: start, wczytanie pliku, tabela, worker buildRows
  await context.setOffline(true);
  await page.reload({ waitUntil: "load" });
  check("offline: apka startuje", await page.evaluate(() => !!document.getElementById("fileInput")));
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", FILE);
  await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 0, null, { timeout: 20000 }).catch(() => {});
  await page.evaluate(() => loadBtn.click()).catch(() => {});
  await page.waitForFunction(() => document.querySelectorAll("#dataTable tbody tr").length > 5, null, { timeout: 20000 }).catch(() => {});
  check("offline: plik wczytany, tabela jest", await page.evaluate(() => document.querySelectorAll("#dataTable tbody tr").length > 5));
  const workerOk = await page.evaluate(() => new Promise((resolve) => {
    const v = typeof APP_BUILD_VERSION !== "undefined" ? APP_BUILD_VERSION : "1";
    const w = new Worker(`app/build-rows-worker.js?v=${encodeURIComponent(v)}`);
    const done = (ok, why) => { try { w.terminate(); } catch (_) {} resolve({ ok, why }); };
    w.onerror = (e) => done(false, e.message || "error");
    w.onmessage = (e) => done(!!(e.data && e.data.id === -1), JSON.stringify(e.data).slice(0, 80));
    w.postMessage({ type: "buildRows", id: -1, sheet: "x", headerRow: 1, workbook: { SheetNames: [], Sheets: {} }, options: {} });
    setTimeout(() => done(false, "timeout"), 8000);
  }));
  check("offline: worker buildRows się ładuje", workerOk.ok, workerOk.why);
  await context.setOffline(false);

  // 5)–7) Pobrany model asystenta AI
  const swSrc = fs.readFileSync(path.join(ROOT, "sw.js"), "utf8");
  const cacheNames = () => page.evaluate(() => caches.keys());
  const aiContent = () => page.evaluate(async (name) => {
    if (!(await caches.has(name))) return null;
    const cache = await caches.open(name);
    return Promise.all((await cache.keys()).map(async (q) => `${q.url} = ${await (await cache.match(q)).text()}`));
  }, AI_CACHE);
  /** Wpisy jak po pobraniu: `count` pierwszych plików modelu (bez `count`: komplet obu modeli). */
  const putModel = (count) => page.evaluate(async ({ name, n }) => {
    const cache = await caches.open(name);
    const models = Object.values(window.LocalAI.MODELS);
    for (const m of n ? models.slice(0, 1) : models) {
      for (const f of n ? m.files.q4f16.slice(0, n) : Object.values(m.files).flat()) await cache.put(`https://huggingface.co/${m.id}/resolve/main/onnx/${f}`, new Response(`wagi ${f}`));
    }
  }, { name: AI_CACHE, n: count });
  const putMarkers = (names) => page.evaluate((list) => Promise.all(list.map(async (n) => (await caches.open(n)).put("./__test", new Response("x")))), names);
  /** Nowe wydanie pod tym samym adresem → przycisk „Aktualizuj” → strona pod nowym workerem; zwraca cache po sprzątaniu. */
  const update = async (version) => {
    swOverride = swSrc.replace(/CACHE_VERSION\s*=\s*"[^"]+"/, `CACHE_VERSION = "${version}"`);
    await page.evaluate(() => navigator.serviceWorker.getRegistration().then((reg) => reg.update()));
    await page.waitForFunction(() => !document.getElementById("appUpdateBtn").classList.contains("hidden"), null, { timeout: 15000 });
    const nav = page.waitForNavigation({ waitUntil: "load", timeout: 15000 });
    await page.evaluate(() => document.getElementById("appUpdateBtn").click());
    await nav;
    // sprzątanie w activate kończy się po przejęciu strony
    await page.waitForFunction((v) => caches.keys().then((k) => k.filter((x) => x.startsWith("excel-wb-shell-")).join() === `excel-wb-shell-${v}`), version, { timeout: 10000 }).catch(() => {});
    return cacheNames();
  };
  const removeReady = (want, timeout = 10000) => page.waitForFunction((enabled) => {
    const b = /** @type {HTMLButtonElement | undefined} */ (document.querySelectorAll(".lai-dialog .lai-actions button")[2]);
    return !!b && !b.disabled === enabled;
  }, want, { timeout }).then(() => true).catch(() => false);
  /** Okno „Asystent AI” → „Usuń pobrany model”. */
  const removeInDialog = async () => {
    await page.evaluate(() => { document.querySelectorAll("dialog[open]").forEach((d) => /** @type {HTMLDialogElement} */ (d).close()); return window.LocalAI.openSettings(); });
    const offered = await removeReady(true);
    const status = await page.evaluate(() => window.LocalAI.status());
    if (offered) await page.locator(".lai-dialog .lai-actions button").nth(2).click();
    const gone = offered && await page.waitForFunction((name) => caches.has(name).then((has) => !has), AI_CACHE, { timeout: 10000 }).then(() => true).catch(() => false);
    const off = gone && await removeReady(false);
    return { offered, gone, off, gpu: !!status.gpu?.ok, cached: Object.values(status.cached).filter(Boolean).length };
  };

  await page.evaluate(() => localStorage.setItem("test-gpu", "1"));
  await page.reload({ waitUntil: "load" });
  await putModel();
  await putMarkers([SHARE_CACHE, ...STALE_CACHES]);
  const full = await aiContent();
  const oldApp = (await cacheNames()).filter((k) => /^excel-wb-(shell|heavy|runtime)-/.test(k));
  let names = await update("v99.00.01");
  check("aktualizacja: model AI zostaje, plik w plik", full.length > 3 && JSON.stringify(await aiContent()) === JSON.stringify(full), `plików: ${full.length}`);
  const left = names.filter((k) => oldApp.includes(k) || STALE_CACHES.includes(k));
  check("aktualizacja: stare cache apki i nieznane cache skasowane", oldApp.length > 3 && !left.length, `zostały: ${left.join(", ") || "żadne"}`);
  check("aktualizacja: udostępniony plik zostaje jak dotąd", names.includes(SHARE_CACHE));

  const nav = page.waitForNavigation({ waitUntil: "load", timeout: 15000 });
  await page.evaluate(() => { hardRefreshApp(); });
  await nav;
  check("„Odśwież aplikację” nie rusza modelu AI", JSON.stringify(await aiContent()) === JSON.stringify(full));

  await putMarkers([SHARE_CACHE]);
  let before = (await cacheNames()).filter((k) => k !== AI_CACHE);
  let removed = await removeInDialog();
  names = await cacheNames();
  check("komplet: „Usuń pobrany model” kasuje cały cache modelu i tylko jego", removed.gpu && removed.cached === 2 && removed.off && before.every((k) => names.includes(k)), JSON.stringify(removed));

  // przerwane pobranie (2 pliki), raz z WebGPU, raz bez: przeżywa aktualizację i daje się usunąć
  for (const [version, gpu] of /** @type {[string, boolean][]} */ ([["v99.00.02", true], ["v99.00.03", false]])) {
    const label = `przerwane pobranie, ${gpu ? "z" : "bez"} WebGPU`;
    await page.evaluate((on) => (on ? localStorage.setItem("test-gpu", "1") : localStorage.removeItem("test-gpu")), gpu);
    await page.reload({ waitUntil: "load" });
    await putModel(2);
    const part = await aiContent();
    await update(version);
    check(`${label}: przeżywa aktualizację`, part.length === 2 && JSON.stringify(await aiContent()) === JSON.stringify(part));
    before = (await cacheNames()).filter((k) => k !== AI_CACHE);
    removed = await removeInDialog();
    names = await cacheNames();
    check(`${label}: przycisk aktywny, usuwa cały cache i gaśnie`, removed.gpu === gpu && removed.cached === 0 && removed.off && before.every((k) => names.includes(k)), JSON.stringify(removed));
  }
  await page.evaluate(() => window.LocalAI.openSettings());
  check("nic nie pobrano: „Usuń pobrany model” nieaktywny", !(await removeReady(true, 1500)));
  swOverride = null;

  // wasm leży w cache razem z modelem i przeżywa aktualizacje: bez ?v= nowa biblioteka dostałaby stary silnik
  const libVersion = fs.readFileSync(path.join(REPO, "lib/transformers/VERSION"), "utf8").match(/transformers ([\d.]+)/)[1];
  const libUrls = fs.readFileSync(path.join(ROOT, "app/local-ai-worker.js"), "utf8").match(/lib\/transformers\/[^"]+\.(?:mjs|wasm)[^"]*/g) || [];
  check(`silnik AI: biblioteka, mjs i wasm z ?v=${libVersion}`, libUrls.length === 3 && libUrls.every((u) => u.endsWith(`?v=${libVersion}`)), libUrls.join(", "));

  check("brak błędów strony", errors.length === 0, errors.slice(0, 3).join(" | "));
  await browser.close();
  server.close();

  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.detail ? `  (${r.detail})` : ""}`);
    if (!r.ok) failed += 1;
  }
  if (failed) { console.error(`\n${failed} z ${results.length} nie przeszło`); process.exit(1); }
  console.log(`\n✅ PWA: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); server.close(); process.exit(1); });
