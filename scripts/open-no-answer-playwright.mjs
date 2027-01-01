// @ts-check
// „Wczytywanie pliku...” nie może kręcić się bez końca (ta sama naprawa co w Documents Workbench 1.02.38): po „Aktualizuj” milczy sieć
// albo milczy sam plik. Każdy przypadek to jedno „to nie może się stać”, na zbudowanej wersji i z prawdziwym service workerem.
// ENGINE=webkit: jedna przeglądarka, ONLY=słowo: pasujące przypadki, APP_DIR=folder: inna gotowa wersja (np. z main).
import { execFileSync } from "node:child_process";
import { createReadStream, existsSync, readFileSync, rmSync } from "node:fs";
import http from "node:http";
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";

const require = createRequire(import.meta.url);
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const REPO = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const BUILT = path.join(REPO, "output", `dist-otwieranie-${process.pid}`);
const ROOT = path.resolve(process.env.APP_DIR || BUILT);
if (!process.env.APP_DIR) {
  execFileSync(process.execPath, [path.join(REPO, "scripts/build-release.mjs")], { cwd: REPO, stdio: "ignore", env: { ...process.env, DIST_DIR: BUILT } });
  process.on("exit", () => rmSync(BUILT, { recursive: true, force: true }));
}

const VERSION = /CACHE_VERSION = "([^"]+)"/.exec(readFileSync(path.join(ROOT, "sw.js"), "utf8"))?.[1] || "";
const MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
/** @type {Record<string, string>} */
const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css", ".json": "application/json", ".wasm": "application/wasm", ".png": "image/png", ".webp": "image/webp", ".woff2": "font/woff2" };
const LIMITS = { libs: 1500, read: 1500, recent: 1000, store: 1000, wasm: 1000 }; // krótkie, żeby test nie czekał tyle, co człowiek; stary kod limitów nie ma i kręci się dalej

/** Zeszyt z jedną rozpoznawalną wartością. @param {string} mark @param {number} [rows] */
function book(mark, rows = 5) {
  const ws = XLSX.utils.aoa_to_sheet([["Nazwa", "Ile"], ...Array.from({ length: rows }, (_, i) => [i ? `wiersz ${i}` : mark, i])]);
  return Buffer.from(XLSX.write({ SheetNames: ["Dane"], Sheets: { Dane: ws } }, { type: "buffer", bookType: "xlsx" }));
}
const OLD = book("STARE"), FRESH = book("ŚWIEŻE Z DYSKU"), OTHER = book("INNY PLIK"), BIG = book("DUŻY", 4000);
const { loadOfficeCrypt } = await import("../rust/office-crypt/office-crypt.mjs");
const LOCKED = Buffer.from(await (await loadOfficeCrypt(readFileSync(path.join(REPO, "rust/office-crypt/office-crypt.wasm")))).encrypt(new Uint8Array(book("TAJNE")), "haslo"));

/** Serwer jednego przypadku: limits = limity czekania, offline = zrywa połączenia, silent = na te adresy nie odpowiada (odpowiedzi czekają w held), broken = błąd 503, old = cała aplikacja ze starym numerem wersji, newSw = nowe wydanie, log = o co pytano. */
async function serve() {
  const state = { limits: LIMITS, offline: false, silent: /** @type {RegExp | null} */ (null), broken: /** @type {RegExp | null} */ (null), old: false, newSw: "", url: "", log: /** @type {string[]} */ ([]), held: /** @type {{ url: string, answer: () => void, drop: () => void }[]} */ ([]) };
  const send = (/** @type {string} */ pathname, /** @type {http.ServerResponse} */ res) => {
    const file = path.join(ROOT, pathname === "/" ? "index.html" : decodeURIComponent(pathname));
    if (!file.startsWith(ROOT) || !existsSync(file)) { res.writeHead(404).end(); return; }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    // na 127.0.0.1 service worker inaczej obsługuje pliki z ?v=, a tu ma działać jak na produkcji
    const text = () => { const s = readFileSync(file, "utf8"); return state.old ? s.replaceAll(VERSION, "v1.0.0") : s; };
    if (pathname === "/sw.js") res.end((state.newSw || text()).replace(/if \(.*\.test\(self\.location\.hostname\)\) return false;/, ""));
    else if (pathname === "/app/core.js") res.end(text().replace(/(SWB_OPEN_LIMITS\s*=\s*)\{[^}]*\}/, `$1${JSON.stringify(state.limits)}`));
    else if (state.old && /\.(html|js)$/.test(file)) res.end(text());
    else createReadStream(file).pipe(res);
  };
  const server = http.createServer((req, res) => {
    const url = req.url || "/", { pathname } = new URL(url, "http://x");
    state.log.push(url);
    if (state.offline) { req.socket.destroy(); return; }
    if (state.broken?.test(url)) { res.writeHead(503).end(); return; }
    if (state.silent?.test(url)) { state.held.push({ url, answer: () => send(pathname, res), drop: () => { res.writeHead(503).end(); } }); return; }
    send(pathname, res);
  });
  await new Promise((r) => { server.listen(0, "127.0.0.1", () => r(null)); });
  state.url = `http://127.0.0.1:${/** @type {import("node:net").AddressInfo} */ (server.address()).port}/`;
  return { state, stop: () => { server.closeAllConnections(); server.close(); } };
}

// Uchwyt pliku jak na Androidzie. IndexedDB nie przyjmie obiektu z funkcjami (a Safari uchwytów nie ma), więc lista „Ostatnio
// otwierane” dostaje go przy odczycie. window.__disk mówi, jak plik się zachowuje; window.__puts to zapisy na tę listę.
const init = () => {
  const w = /** @type {any} */ (window);
  sessionStorage.setItem("introPlayed", "true");
  localStorage.setItem("swb-lang", "pl");
  localStorage.setItem("swb-seen-version", "v9.99.99");
  if (!localStorage.getItem("test-wznow")) for (const k of Object.keys(localStorage)) if (k.startsWith("swb-active-session")) localStorage.removeItem(k);
  const never = () => new Promise(() => {});
  w.__file = (/** @type {number[]} */ bytes, /** @type {string} */ name, /** @type {string} */ read = "", at = 1767000000000) => {
    const f = new File([new Uint8Array(bytes)], name, { lastModified: at });
    if (read === "milczy") f.arrayBuffer = /** @type {any} */ (never);
    if (read === "zmieniony") f.arrayBuffer = async () => { throw new DOMException("changed", "NotReadableError"); };
    if (read === "później") { const real = f.arrayBuffer.bind(f); f.arrayBuffer = () => new Promise((r) => { w.__answer = () => r(real()); }); }
    return f;
  };
  const handle = w.__handle = {
    kind: "file", name: "plan.xlsx", isSameEntry: async (/** @type {any} */ o) => o === handle,
    queryPermission: async () => w.__disk?.query || "granted",
    requestPermission: async () => {
      w.__asked = (w.__asked || 0) + 1;
      if (w.__disk.answer === "wyjątek") throw new DOMException("revoked", "SecurityError");
      return w.__disk.answer || "granted";
    },
    getFile: async () => {
      const d = w.__disk;
      if (d.getFile === "milczy") return never();
      if (d.getFile === "nie ma") throw new DOMException("gone", "NotFoundError");
      return w.__file(d.bytes, "plan.xlsx", d.read);
    },
  };
  w.__puts = [];
  const put = IDBObjectStore.prototype.put;
  IDBObjectStore.prototype.put = function (/** @type {any} */ v, /** @type {any[]} */ ...a) {
    if (!v?.openedAt) return put.call(this, v, ...a);
    w.__puts.push({ id: v.id, name: v.name, handle: v.handle === handle });
    return put.call(this, { ...v, handle: null }, ...a);
  };
  const result = /** @type {PropertyDescriptor} */ (Object.getOwnPropertyDescriptor(IDBRequest.prototype, "result"));
  Object.defineProperty(IDBRequest.prototype, "result", { ...result, get() {
    const r = result.get?.call(this);
    if (w.__disk && Array.isArray(r)) for (const x of r) if (x?.openedAt && x.name === "plan.xlsx") Object.assign(x, { handle }, w.__disk.noCopy ? { hasCopy: false } : {});
    return r;
  } });
  if (localStorage.getItem("test-pamiec")) { // pamięć przeglądarki milczy
    const { transaction } = IDBDatabase.prototype;
    IDBDatabase.prototype.transaction = function (/** @type {any} */ s, /** @type {any} */ mode, /** @type {any} */ o) {
      const tr = transaction.call(this, s, mode, o);
      Object.defineProperty(tr, "oncomplete", { set() {} });
      return tr;
    };
  }
  if (localStorage.getItem("test-szkic")) { // milczy samo odczytanie szkicu (lista szkiców działa)
    const { get } = IDBObjectStore.prototype;
    IDBObjectStore.prototype.get = function (/** @type {any} */ key) {
      const q = get.call(this, key);
      if (this.transaction.db.name === "swb-drafts") { w.__czeka = true; Object.defineProperty(q, "onsuccess", { set() {} }); this.transaction.oncomplete = null; Object.defineProperty(this.transaction, "oncomplete", { set() {} }); }
      return q;
    };
  }
  const setConsumer = (/** @type {any} */ fn) => { w.__launch = fn; }; // „Otwórz za pomocą”
  if (w.LaunchQueue) w.LaunchQueue.prototype.setConsumer = setConsumer; else w.launchQueue = { setConsumer };
  const disk = localStorage.getItem("test-dysk");
  if (disk) w.__disk = JSON.parse(disk);
};

let failed = 0;
let ran = 0;
const browser = await pw[ENGINE].launch();
/** @type {(() => Promise<void>)[]} */ const cases = [];
/** @param {string} name @param {(x: any) => Promise<[any, unknown]>} fn @param {{ sw?: boolean }} [opts] */
const test = (name, fn, { sw = false } = {}) => cases.push(async () => {
  if (process.env.ONLY && !name.includes(process.env.ONLY)) return;
  ran++;
  const { state: net, stop } = await serve();
  const context = await browser.newContext({ serviceWorkers: sw ? "allow" : "block", locale: "pl-PL", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, acceptDownloads: true });
  await context.addInitScript(init);
  context.setDefaultTimeout(10000);
  const page = await context.newPage();
  /** @type {string[]} */ const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  /** Kod w stronie; page.evaluate samo nie ma limitu, a strona bez sieci może nigdy nie wstać. */
  const js = (/** @type {string} */ code) => { let timer; return Promise.race([page.evaluate(code), new Promise((_, no) => { timer = setTimeout(() => no(new Error(`strona nie odpowiada: ${code.slice(0, 60)}`)), 20000); })]).finally(() => clearTimeout(timer)); };
  const load = async () => { await page.goto(net.url, { waitUntil: "domcontentloaded" }); await page.waitForFunction(() => typeof swbRecent !== "undefined" && document.readyState !== "loading"); };
  const pick = (/** @type {string} */ name, /** @type {Buffer} */ buffer) => page.setInputFiles("#fileInput", { name, mimeType: MIME, buffer });
  /** Otwarty plik o tej nazwie, z tą wartością w tabeli i bez zasłony. */
  const shown = (/** @type {string} */ name, /** @type {string} */ mark, ms = 8000) => page.waitForFunction(([n, m]) => currentFileName === n && document.body.getAttribute("aria-busy") !== "true"
    && !!document.querySelector("#dataTable tbody")?.textContent?.includes(m), [name, mark], { timeout: ms }).then(() => true, () => false);
  /** Zasłona zniknęła i jest dymek z tym tekstem. */
  const toasted = (/** @type {string} */ text, ms = 8000) => page.waitForFunction((x) => document.body.getAttribute("aria-busy") !== "true" && loadingOverlayEl.classList.contains("hidden")
    && [...document.querySelectorAll(".toast")].some((el) => (el.textContent || "").includes(x)), text, { timeout: ms }).then(() => true, () => false);
  const hush = () => js(`document.querySelectorAll(".toast").forEach((el) => el.remove())`);
  const look = () => js(`({ name: currentFileName, handle: !!(currentFileHandle || swbPendingFileHandle), busy: document.body.getAttribute("aria-busy") === "true",
    toast: [...document.querySelectorAll(".toast.error, .toast.warning")].map((el) => el.innerText.replace(/\\s+/g, " ")).join(" | "), dialog: !!document.querySelector(".app-dialog-password") })`);
  const bytes = (/** @type {Buffer} */ b) => JSON.stringify([...b]);
  const noted = (/** @type {string} */ name) => js(`(async () => { for (let i = 0; i < 100 && !(await swbRecent._list()).some((r) => r.name === ${JSON.stringify(name)}); i++) await new Promise((r) => setTimeout(r, 50)); return (await swbRecent._list()).some((r) => r.name === ${JSON.stringify(name)}); })()`);
  /** Plik „plan.xlsx” już raz otwarty, aplikacja uruchomiona od nowa, na dysku to, co mówi disk. */
  const recent = async (disk = "{}", buffer = OLD, stay = false) => {
    if (!stay) await load();
    await pick("plan.xlsx", buffer);
    if (buffer === LOCKED) { await page.fill(".app-dialog-password input", "haslo"); await page.click(".app-dialog-password .app-dialog-actions .btn:not(.ghost)"); }
    await noted("plan.xlsx"); await load();
    await js(`(async () => { window.__disk = Object.assign({ bytes: ${bytes(FRESH)} }, ${disk}); window.__puts.length = 0; await swbRecent.render(); })()`);
  };
  const tap = () => page.locator("#recentFiles .recent-open").first().click();
  const entry = () => js(`swbRecent._list().then((l) => l.filter((r) => r.name === "plan.xlsx").map((r) => [r.id, r.openedAt, !!r.handle]).join())`);
  let ok = false; /** @type {unknown} */ let got;
  try { [ok, got] = await fn({ page, net, js, load, pick, shown, toasted, hush, look, recent, tap, entry, bytes, noted }); } catch (e) { got = /** @type {Error} */ (e).message.split("\n").slice(0, 3).join(" "); }
  if (errors.length) { ok = false; got = { got, errors }; }
  if (!ok) failed++;
  console.log(`${ok ? "ok " : "✗  "} ${ENGINE}: ${name}${ok ? "" : ` ${JSON.stringify(got)}`}`);
  stop(); await context.close(); // najpierw serwer: z wiszącą stroną Chromium się nie zamyka
});

// ── aktualizacja i pamięć offline (prawdziwy service worker) ────────────────
const newSw = () => {
  const sw = readFileSync(path.join(ROOT, "sw.js"), "utf8");
  return sw.replace("ASSET_V = CACHE_VERSION", `ASSET_V = "${VERSION}"`).replace(`CACHE_VERSION = "${VERSION}"`, 'CACHE_VERSION = "v9.99.99"');
};
/** Nowe wydanie czeka na „Aktualizuj”. @param {any} x */
const release = async ({ page, net, js }) => {
  net.newSw = newSw();
  await js(`navigator.serviceWorker.getRegistration().then((r) => r.update()).then(() => 0)`);
  await page.waitForFunction(() => !document.getElementById("appUpdateBtn")?.classList.contains("hidden"));
};
const controlled = async (/** @type {any} */ { page, load, js }) => { await load(); await js(`navigator.serviceWorker.ready.then(() => 0)`); await page.waitForFunction(() => !!navigator.serviceWorker.controller); await load(); };
const cached = `caches.keys().then((all) => Promise.all(all.map(async (k) => (await (await caches.open(k)).keys()).map((q) => [k, new URL(q.url)])))).then((l) => l.flat().filter(([, u]) => /xlsx\\.full|jszip/.test(u.pathname)).map(([k, u]) => k.replace(/-v[\\d.]+$/, "") + u.pathname + u.search.replace(/=v?[\\d.]+/g, "")).sort().join(" "))`;
const ONCE = "excel-wb-shell/lib/jszip.min.js?v excel-wb-shell/lib/xlsx.full.min.js?v";

test("tuż po „Aktualizuj” sieć milczy: plik z „Ostatnio otwierane” i tak się otwiera, a pobrany model AI zostaje", async (x) => {
  const { page, net, js, recent, tap, shown, look } = x;
  await controlled(x); await recent("{}", OLD, true);
  await js(`caches.open("local-ai-models-v1").then((c) => c.put("./__model", new Response("wagi")))`);
  await release(x); const before = await js(cached);
  net.silent = /./; net.log.length = 0;
  await Promise.all([page.waitForEvent("load"), js(`document.getElementById("appUpdateBtn").click()`)]);
  await page.waitForFunction(() => typeof swbRecent !== "undefined" && document.readyState === "complete");
  await js(`(async () => { window.__disk = { bytes: ${JSON.stringify([...FRESH])} }; await swbRecent.render(); })()`);
  await tap(); const a = await shown("plan.xlsx", "ŚWIEŻE"), after = await js(cached), keys = await js(`caches.keys().then((all) => Promise.all(all.map(async (k) => (await (await caches.open(k)).keys()).length ? k : ""))).then((l) => l.filter(Boolean).sort().join())`); // WebKit zostawia po starej wersji pustą przegródkę
  return [a && after === ONCE && /local-ai-models-v1/.test(keys) && !/shell-v1\./.test(keys), { a, before, after, keys, s: await look() }];
}, { sw: true });
test("nowa wersja nie przejmuje strony na czas: „Aktualizuj” nie kasuje jej pamięci, więc plik otwiera się bez sieci", async (x) => {
  const { page, net, js, pick, shown } = x;
  await controlled(x); await release(x);
  net.silent = /./; await js(`(window.__swPost = ServiceWorker.prototype.postMessage, ServiceWorker.prototype.postMessage = () => {}, 0)`); // jak worker, który nie odpowiada
  await Promise.all([page.waitForEvent("load", { timeout: 25000 }), js(`document.getElementById("appUpdateBtn").click()`)]);
  await page.waitForFunction(() => typeof swbRecent !== "undefined" && document.readyState === "complete");
  await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE");
  return [a, { a, keys: await js(`caches.keys()`) }];
}, { sw: true });
test("biblioteki raz zawiodły, potem są w pamięci, a sieć milczy: ponowna próba bierze je z pamięci", async ({ page, net, js, load, pick, shown, toasted, hush }) => {
  net.broken = /^\/lib\/|\/sw\.js/; await load(); await pick("plan.xlsx", OLD); const first = await toasted("Sprawdź internet"); await hush();
  net.broken = null; await js(`navigator.serviceWorker.register("sw.js").then(() => navigator.serviceWorker.ready).then(() => 0)`); await page.waitForFunction(() => !!navigator.serviceWorker.controller);
  net.silent = /./; await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE"); return [first && a, { first, a }];
}, { sw: true });
test("ponowna próba zapisuje biblioteki w pamięci pod zwykłym adresem i tylko raz", async (x) => {
  const { page, net, js, pick, shown, toasted } = x;
  await controlled(x);
  await js(`caches.keys().then((all) => Promise.all(all.map((k) => caches.open(k).then(async (c) => { for (const q of await c.keys()) if (q.url.includes("/lib/")) await c.delete(q); }))))`);
  net.broken = /xlsx\.full|jszip/; await page.reload({ waitUntil: "domcontentloaded" }); await pick("plan.xlsx", OLD); const first = await toasted("Sprawdź internet");
  net.broken = null; await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE"); await page.waitForTimeout(400);
  const keys = (await js(cached)).split(" "), asked = net.log.some((/** @type {string} */ u) => /jszip.*r=/.test(u));
  return [first && a && asked && keys.length === 2 && keys.every((/** @type {string} */ k) => k.endsWith("?v")), { first, a, asked, keys }];
}, { sw: true });

/** Aplikacja uruchomiona od nowa z ikony (nowa karta) bez działającej sieci: wstaje i otwiera plik. @param {any} x */
const startsAgain = async ({ page, net }) => {
  const other = await page.context().newPage();
  other.goto(net.url).catch(() => {});
  if (!await other.waitForFunction(() => typeof swbRecent !== "undefined" && document.readyState === "complete", null, { timeout: 9000 }).then(() => true, () => false)) return "nie wstaje";
  await other.setInputFiles("#fileInput", { name: "plan.xlsx", mimeType: MIME, buffer: OLD });
  return other.waitForFunction(() => currentFileName === "plan.xlsx" && !!document.querySelector("#dataTable tbody")?.textContent?.includes("STARE"), null, { timeout: 9000 }).then(() => "tak", () => "nie otwiera pliku");
};
/** Czeka, aż service worker dojdzie do tego stanu (warunek z „r” = rejestracja). @param {any} js @param {string} when */
const worker = (js, when) => js(`(async () => { for (let i = 0; i < 160; i++) { const r = await navigator.serviceWorker.getRegistration(); if (r && (${when})) return true; await new Promise((ok) => setTimeout(ok, 50)); } return false; })()`);
const stored = `caches.keys().then((all) => Promise.all(all.map(async (k) => [k, (await (await caches.open(k)).keys()).length]))).then((l) => l.filter(([, n]) => n).map(([k]) => k).sort())`;
for (const mode of ["sieć milczy", "bez internetu"])
  test(`„Odśwież”, gdy ${mode}: pamięć offline zostaje, więc aplikacja dalej się uruchamia`, async (x) => {
    const { page, net, js } = x; await controlled(x);
    if (mode === "sieć milczy") net.silent = /./; else net.offline = true;
    const again = page.waitForEvent("load", { timeout: 15000 }).then(() => true, () => false);
    await js(`(hardRefreshApp(), 0)`); const reloaded = await again, up = await startsAgain(x); return [reloaded && up === "tak", { reloaded, up }];
  }, { sw: true });
test("„Odśwież”, gdy nowa wersja dopiero się pobiera: jej pamięć i pamięć obecnej zostają", async (x) => {
  const { page, net, js } = x; await controlled(x);
  net.newSw = newSw(); net.silent = /apple-touch-icon/; // jeden plik nowej wersji idzie wolno
  const again = page.waitForEvent("load", { timeout: 20000 }).then(() => true, () => false);
  await js(`(hardRefreshApp(), 0)`); const reloaded = await again, half = await js(stored);
  net.silent = null; for (const h of net.held) h.answer();
  const ready = await worker(js, "r.waiting");
  const keys = await js(stored); net.silent = /./; const up = await startsAgain(x);
  return [reloaded && ready && half.some((/** @type {string} */ k) => /shell-v1\./.test(k)) && keys.includes("excel-wb-shell-v9.99.99") && up === "tak", { reloaded, ready, half, keys, up }];
}, { sw: true });
test("„Aktualizuj”, gdy nową wersję włączyła już inna karta, a sieć milczy: pamięć nowej wersji zostaje", async (x) => {
  const { page, net, js } = x; await controlled(x); await release(x);
  // niezapisane zmiany: ta karta się nie przeładowuje, tylko zostawia „Aktualizuj”
  await js(`(hasUnsavedChanges = true, navigator.serviceWorker.getRegistration().then((r) => { r.waiting.postMessage({ type: "SKIP_WAITING" }); }).then(() => 0))`);
  const on = await worker(js, `!r.waiting && r.active?.state === "activated"`); await page.waitForTimeout(300);
  net.silent = /./; const again = page.waitForEvent("load", { timeout: 15000 }).then(() => true, () => false);
  await js(`(hasUnsavedChanges = false, document.getElementById("appUpdateBtn").click(), 0)`); const reloaded = await again;
  const keys = await js(stored), up = await startsAgain(x); return [on && reloaded && keys.includes("excel-wb-shell-v9.99.99") && up === "tak", { on, reloaded, keys, up }];
}, { sw: true });
for (const how of ["„Odśwież”", "„Aktualizuj”, którego nowy worker nie przejmuje,"])
  test(`zaraz po wdrożeniu (nowa strona, stary worker) ${how} przy milczącej sieci nie kasuje pamięci nowej wersji`, async (x) => {
    const { page, net, js } = x; net.old = true; await controlled(x);
    net.old = false; await page.reload({ waitUntil: "domcontentloaded" }); const ready = await worker(js, "r.waiting");
    await page.waitForFunction(() => !document.getElementById("appUpdateBtn")?.classList.contains("hidden"));
    const pair = await js(`[APP_BUILD_VERSION, navigator.serviceWorker.controller.scriptURL.split("v=")[1]].join()`);
    net.silent = /./; const again = page.waitForEvent("load", { timeout: 20000 }).then(() => true, () => false);
    await js(how === "„Odśwież”" ? `(hardRefreshApp(), 0)` : `(ServiceWorker.prototype.postMessage = () => {}, document.getElementById("appUpdateBtn").click(), 0)`);
    const reloaded = await again, up = await startsAgain(x), keys = reloaded ? await js(stored) : [];
    return [ready && pair === `${VERSION},v1.0.0` && reloaded && up === "tak" && keys.includes(`excel-wb-shell-${VERSION}`), { ready, pair, reloaded, up, keys }];
  }, { sw: true });
test("aktualizacja włączona w innej karcie zaraz po pierwszym uruchomieniu: ta karta też się przeładowuje", async (x) => {
  const { page, js, load } = x; await load(); await page.waitForFunction(() => !!navigator.serviceWorker.controller); await release(x);
  const again = page.waitForEvent("load", { timeout: 6000 }).then(() => true, () => false);
  await js(`navigator.serviceWorker.getRegistration().then((r) => { r.waiting.postMessage({ type: "SKIP_WAITING" }); }).then(() => 0)`).catch(() => {}); return [await again, {}];
}, { sw: true });

// ── milczą części aplikacji ─────────────────────────────────────────────────
test("biblioteki nie przychodzą: komunikat z „Otwórz plik…”, a gdy sieć wróci, ten sam plik się otwiera", async ({ net, load, pick, toasted, shown, look }) => {
  net.silent = /xlsx\.full|jszip/; await load(); await pick("plan.xlsx", OLD); const a = await toasted("Sprawdź internet"), s = await look();
  net.silent = null; await pick("plan.xlsx", OLD); const b = await shown("plan.xlsx", "STARE"); return [a && !s.busy && s.toast.includes("Otwórz plik") && b, { a, s, b }];
});
test("spóźniona biblioteka z pierwszej próby nie wykonuje się drugi raz", async ({ page, net, js, load, pick, shown, toasted }) => {
  net.silent = /(xlsx\.full|jszip)[^&]*$/; await load(); await pick("plan.xlsx", OLD); const first = await toasted("Sprawdź internet");
  await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE"); await js(`(window.__libs = [XLSX, JSZip], 0)`);
  for (const h of net.held) h.answer(); await page.waitForTimeout(700);
  const same = await js(`__libs[0] === XLSX && __libs[1] === JSZip`); return [first && a && net.held.length >= 2 && same, { first, a, held: net.held.length, same }];
});
test("spóźniony błąd pierwszej próby nie przerywa drugiej", async ({ page, net, load, pick, shown, toasted }) => {
  net.silent = /lib\/jszip/; await load(); await pick("plan.xlsx", OLD); const first = await toasted("Sprawdź internet");
  const old = [...net.held]; await pick("plan.xlsx", OLD); for (let i = 0; i < 200 && net.held.length === old.length; i++) await page.waitForTimeout(20);
  for (const h of old) h.drop(); await page.waitForTimeout(300); net.silent = null; for (const h of net.held.slice(old.length)) h.answer();
  const a = await shown("plan.xlsx", "STARE"), asked = net.log.filter((/** @type {string} */ u) => u.includes("lib/jszip")).length; return [first && a && asked === 2, { first, a, asked }];
});
test("próba zaczęta tuż przed końcem czekania nie zatrzymuje następnego otwierania, gdy sieć wróci", async ({ page, net, js, load, pick, shown }) => {
  net.limits = { ...LIMITS, libs: 5000 }; net.silent = /xlsx\.full|jszip/; await load();
  await js(`(ensureXlsxLibs(false), 0)`); await page.waitForTimeout(3000); // jak stuknięcie w listę, a potem samo otwieranie
  const second = await js(`ensureXlsxLibs(false)`), tries = net.log.filter((/** @type {string} */ u) => u.includes("lib/xlsx")).length;
  net.silent = null; const t0 = Date.now(); await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE", 1700); return [!second && tries === 2 && a, { second, tries, a, ms: Date.now() - t0 }];
});
test("moduł WASM z błędem: otwieranie i zapis idą bez niego, a strona nie pobiera go drugi raz sama", async ({ page, net, js, load, pick, shown }) => {
  net.broken = /sheet-core\.wasm/; await load(); await js(`(window.__own = [], window.__fetch = window.fetch, window.fetch = (...a) => { __own.push(String(a[0]?.url || a[0])); return __fetch(...a); }, 0)`);
  await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE");
  await js(`(updateSheetCell(1, 0, parseCellInput("PO ZMIANIE", 1, 0)), setDirtyState(true), 0)`);
  const [file] = await Promise.all([page.waitForEvent("download"), js(`downloadWorkbook("zapis.xlsx", "xlsx")`)]), saved = XLSX.read(readFileSync(await file.path())).Sheets.Dane.A2.v;
  const own = (await js(`__own`)).filter((/** @type {string} */ u) => u.includes(".wasm")); return [a && saved === "PO ZMIANIE" && !own.length, { a, saved, own }];
});
for (const [file, what] of [["sheet-core\\.wasm", "moduł WASM"], ["xlsx-read-worker", "wątek czytania pliku"]])
  test(`milczy ${what}: plik otwiera się bez niego`, async ({ net, load, pick, shown, look }) => {
    net.silent = new RegExp(file); await load(); await pick("plan.xlsx", OLD); const a = await shown("plan.xlsx", "STARE"), s = await look(); return [a && !s.toast, { a, s }];
  });
test("milczy wątek liczenia wierszy: duży arkusz i tak się rysuje", async ({ net, js, load, pick, shown, look }) => {
  net.silent = /build-rows-worker/; await load(); await js(`(recalcDatesEl.checked = false, syncCellStyleFlags(), 0)`); // przy przeliczaniu dat wątek nie jest używany
  await pick("duży.xlsx", BIG); const a = await shown("duży.xlsx", "DUŻY", 12000), asked = net.held.length > 0; return [a && asked, { a, asked, s: await look() }];
});
test("milczy moduł haseł: jasny komunikat zamiast czekania", async ({ page, net, load, pick }) => {
  net.silent = /office-crypt/; await load(); await pick("tajne.xlsx", LOCKED); await page.fill(".app-dialog-password input", "haslo"); await page.locator(".app-dialog-password .app-dialog-actions .btn:not(.ghost)").click();
  const a = await page.waitForFunction(() => !document.querySelector(".app-dialog-password") && document.body.getAttribute("aria-busy") !== "true" && !!document.querySelector(".toast.error"), null, { timeout: 7000 }).then(() => true, () => false); return [a, { a }];
});

// ── „Ostatnio otwierane” ────────────────────────────────────────────────────
for (const [what, disk] of [["nie oddaje treści", `{ read: "milczy" }`], ["nie odpowiada wcale", `{ getFile: "milczy" }`], ["zniknął", `{ getFile: "nie ma" }`], ["zmienił się w trakcie czytania", `{ read: "zmieniony" }`], ["nie ma zgody", `{ answer: "denied" }`], ["pytanie o zgodę rzuca wyjątek", `{ answer: "wyjątek" }`]])
  test(`plik z listy (${what}): kopia z datą i ostrzeżeniem, bez powiązania; wpis nietknięty i następnym razem otwiera świeży plik`, async ({ page, js, recent, tap, shown, toasted, look, entry }) => {
    await recent(disk); const was = await entry(); await tap();
    const a = await shown("plan.xlsx", "STARE"), warned = await toasted("Otwarto kopię z: dziś"), s = await look(); await page.waitForTimeout(400);
    const puts = await js(`__puts.length`), same = was === await entry();
    await js(`(Object.assign(__disk, { read: "", getFile: "", answer: "granted" }), swbRecent.render(document.body.appendChild(Object.assign(document.createElement("div"), { id: "lista" }))))`);
    await js(`document.querySelector("#lista .recent-open").click()`); const fresh = await shown("plan.xlsx", "ŚWIEŻE"), linked = await js(`currentFileHandle === __handle`);
    return [a && warned && !s.handle && s.toast.includes("Otwórz plik") && !puts && same && fresh && linked, { a, warned, s, puts, same, fresh, linked }];
  });
test("bez zgody i bez kopii: komunikat, a wpis zostaje na liście", async ({ recent, tap, toasted, entry }) => {
  await recent(`{ answer: "denied", noCopy: true }`); const was = await entry(); await tap(); const a = await toasted("Nie udało się odczytać pliku „plan.xlsx”"); return [a && was && was === await entry(), { a, was, now: await entry() }];
});
test("zapis otwartej kopii robi osobny wpis, a wpis oryginału zostaje", async ({ page, js, recent, tap, shown, noted, entry }) => {
  await recent(`{ answer: "denied" }`); const was = await entry(); await tap(); const a = await shown("plan.xlsx", "STARE");
  await Promise.all([page.waitForEvent("download"), js(`downloadWorkbook("plan_kopia.xlsx", "xlsx")`)]); const copy = await noted("plan_kopia.xlsx"), now = await entry();
  return [a && copy && was && was === now, { a, copy, was, now }];
});
test("zapis otwartej kopii przy pełnej liście: ubywa innego pliku, a nie oryginału", async ({ page, js, recent, pick, shown, noted, entry }) => {
  await recent(`{ answer: "denied" }`); const was = await entry();
  for (const n of [1, 2, 3, 4]) { await pick(`nowszy${n}.xlsx`, book(`NOWSZY ${n}`)); await shown(`nowszy${n}.xlsx`, `NOWSZY ${n}`); await noted(`nowszy${n}.xlsx`); }
  await js(`swbRecent.render(document.body.appendChild(Object.assign(document.createElement("div"), { id: "lista" })))`);
  await js(`[...document.querySelectorAll("#lista .recent-open")].find((el) => el.textContent.includes("plan.xlsx")).click()`); const a = await shown("plan.xlsx", "STARE");
  await Promise.all([page.waitForEvent("download"), js(`downloadWorkbook("plan_kopia.xlsx", "xlsx")`)]); const copy = await noted("plan_kopia.xlsx"), now = await entry(), names = await js(`swbRecent._list().then((l) => l.map((r) => r.name))`);
  return [a && copy && was === now && names.length === 5 && !names.includes("nowszy1.xlsx"), { a, copy, was, now, names }];
});
test("szkic przywrócony bez zgody na plik, zapisany jako kopia: wpis oryginału zostaje", async ({ page, js, load, shown, noted, bytes }) => {
  await page.addInitScript(() => {
    const w = /** @type {any} */ (window); w.showOpenFilePicker = async () => [w.__handle];
    const d = /** @type {PropertyDescriptor} */ (Object.getOwnPropertyDescriptor(IDBRequest.prototype, "result")); // uchwyt w szkicu, jak w init na liście
    Object.defineProperty(IDBRequest.prototype, "result", { ...d, get() { const r = d.get?.call(this); if (w.__disk && r?.savedAt && r.fileName === "plan.xlsx") r.handle = w.__handle; return r; } });
  });
  await load(); await js(`(window.__disk = { bytes: ${bytes(OLD)} }, openWorkbookViaFsa(), 0)`); await shown("plan.xlsx", "STARE"); await noted("plan.xlsx");
  const id = await js(`(async () => { updateSheetCell(1, 0, parseCellInput("SZKIC", 1, 0)); setDirtyState(true); swbDrafts.saveImmediately(); await swbDrafts._flush(); return swbDrafts._id(); })()`);
  page.on("dialog", (/** @type {any} */ d) => d.accept()); await load(); await js(`(window.__disk = { bytes: ${bytes(OLD)}, answer: "denied" }, 0)`);
  const ids = `swbRecent._list().then((l) => l.filter((r) => r.name === "plan.xlsx").map((r) => r.id).join())`, was = await js(ids);
  await js(`swbDrafts.restore(${JSON.stringify(id)}).then(String)`); const a = await shown("plan.xlsx", "SZKIC"); await page.waitForFunction(() => !!swbRecent._current()); await page.waitForTimeout(300);
  await Promise.all([page.waitForEvent("download"), js(`downloadWorkbook("plan_kopia.xlsx", "xlsx")`)]); const copy = await noted("plan_kopia.xlsx"), now = await js(ids);
  return [a && copy && was && was === now, { a, copy, was, now }];
});
test("plik z hasłem: na liście leży tylko zaszyfrowany, a kopia pyta o hasło", async ({ page, js, recent, tap }) => {
  await recent(`{ answer: "denied" }`, LOCKED); await tap(); const asked = await page.locator(".app-dialog-password input").waitFor({ timeout: 6000 }).then(() => true, () => false);
  const stored = await js(`new Promise((r) => { const q = indexedDB.open("swb-recent"); q.onsuccess = () => { const g = q.result.transaction("bytes").objectStore("bytes").getAll(); g.onsuccess = () => r(g.result.map((b) => b[0]).join()); }; })`), none = await js(`!workbook`);
  return [asked && stored === "208" && none, { asked, stored, none }];
});

// ── „Otwórz plik…”, „Otwórz za pomocą”, kolejka ─────────────────────────────
test("„Otwórz plik…” z milczącym plikiem: komunikat z przyciskiem, a następny plik się otwiera", async ({ page, js, load, pick, toasted, shown, look }) => {
  await page.addInitScript(() => { /** @type {any} */ (window).showOpenFilePicker = async () => [/** @type {any} */ (window).__handle]; });
  await load(); await js(`(window.__disk = { getFile: "milczy" }, openWorkbookViaFsa(), 0)`); const a = await toasted("Nie udało się odczytać pliku „plan.xlsx”"), s = await look();
  await pick("inny.xlsx", OTHER); const b = await shown("inny.xlsx", "INNY PLIK"); return [a && s.toast.includes("Otwórz plik") && b, { a, s, b }];
});
test("milczący plik nie trzyma kolejki: następny otwiera się od razu, a spóźniona odpowiedź niczego nie podmienia", async ({ page, js, load, pick, shown, look, bytes }) => {
  await load(); await js(`ensureXlsxLibs(false)`); await js(`(handleFile(__file(${bytes(OLD)}, "plan.xlsx", "później")), 0)`); await page.waitForTimeout(200);
  const t0 = Date.now(); await pick("inny.xlsx", OTHER); const a = await shown("inny.xlsx", "INNY PLIK", 1400), ms = Date.now() - t0;
  await js(`__answer()`); await page.waitForTimeout(700); const s = await look(); return [a && s.name === "inny.xlsx" && !s.toast && !s.busy, { a, ms, s }];
});
test("spóźniony plik z hasłem, porzucony dla innego, nie pyta o hasło", async ({ page, js, load, pick, shown, look, bytes }) => {
  await load(); await js(`ensureXlsxLibs(false)`); await js(`(handleFile(__file(${bytes(LOCKED)}, "tajne.xlsx", "później")), 0)`); await page.waitForTimeout(200);
  await pick("inny.xlsx", OTHER); await js(`__answer()`); const a = await shown("inny.xlsx", "INNY PLIK"); await page.waitForTimeout(500); const s = await look(); return [a && !s.dialog && s.name === "inny.xlsx", { a, s }];
});
test("spóźniony plik z listy nie podmienia tego, co człowiek otworzył w międzyczasie", async ({ page, js, recent, tap, pick, shown, look }) => {
  await recent(`{ read: "później" }`); await tap(); await page.waitForFunction(() => !!(/** @type {any} */ (window).__answer)); await pick("inny.xlsx", OTHER); const a = await shown("inny.xlsx", "INNY PLIK");
  await js(`__answer()`); await page.waitForTimeout(1500); const s = await look(); return [a && s.name === "inny.xlsx" && !s.toast && !s.busy, { a, s }];
});
for (const [what, disk] of [["milczący", `{ getFile: "milczy" }`], ["zmieniony w trakcie czytania", `{ read: "zmieniony" }`]])
  test(`„Otwórz za pomocą”: plik ${what} daje komunikat z przyciskiem`, async ({ js, load, toasted, look }) => {
    await load(); await js(`(window.__disk = ${disk}, __launch({ files: [__handle] }), 0)`); const a = await toasted("Nie udało się odczytać pliku „plan.xlsx”"), s = await look(); return [a && s.toast.includes("Otwórz plik"), { a, s }];
  });
/** Drugi plik z „Otwórz za pomocą”. @param {string} name @param {string} data @param {number} [wait] */
const launch = (name, data, wait = 0) => `__launch({ files: [{ kind: "file", name: "${name}", getFile: async () => { await new Promise((r) => setTimeout(r, ${wait})); return __file(${data}, "${name}"); } }] })`;
test("„Otwórz za pomocą”: następny plik nie czeka na milczący, a plik z kolejki nie przerywa późniejszego", async ({ page, net, js, load, shown, look, bytes }) => {
  net.limits = { ...LIMITS, read: 8000 }; await load(); await js(`ensureXlsxLibs(false)`); await js(`(window.__disk = { getFile: "milczy" }, __launch({ files: [__handle] }), 0)`); await page.waitForTimeout(200);
  const t0 = Date.now(); await js(`(${launch("środkowy.xlsx", bytes(OLD), 300)}, ${launch("inny.xlsx", bytes(OTHER))}, 0)`);
  const a = await shown("inny.xlsx", "INNY PLIK", 4000), ms = Date.now() - t0; await page.waitForTimeout(800); const s = await look(); return [a && s.name === "inny.xlsx" && !s.toast && !s.busy, { a, ms, s }];
});
const share = `caches.open("excel-wb-share").then((c) => c.put("./__shared-file", new Response(new Uint8Array(__shared), { headers: { "X-File-Name": "wspolny.xlsx" } })))`;
const OK_BTN = ".app-dialog-actions .btn:not(.ghost)";
test("udostępniony plik: zawieszone sprzątanie pamięci nie przerywa otwierania", async ({ page, js, load, shown, look, bytes }) => {
  await load(); await js(`(window.__shared = ${bytes(OTHER)}, ${share})`).catch(() => {}); await js(`(CacheStorage.prototype.delete = () => new Promise(() => {}), __launch({ targetURL: location.origin + "/?open=shared" }), 0)`);
  await page.locator(OK_BTN).click(); const a = await shown("wspolny.xlsx", "INNY PLIK"), s = await look(); return [a && !s.toast, { a, s }];
});
test("pytanie o udostępniony plik znika, gdy przychodzi nowszy plik", async ({ page, js, load, shown, bytes }) => {
  await load(); await js(`ensureXlsxLibs(false)`); await js(`(window.__shared = ${bytes(OLD)}, ${share})`).catch(() => {}); await js(`(__launch({ targetURL: location.origin + "/?open=shared" }), 0)`); await page.locator(OK_BTN).waitFor();
  await js(`(${launch("inny.xlsx", bytes(OTHER))}, 0)`); const a = await shown("inny.xlsx", "INNY PLIK", 4000), left = await page.locator(".app-dialog").count(); return [a && !left, { a, left }];
});
test("okno hasła porzuconego pliku znika, gdy człowiek otwiera inny", async ({ page, js, load, pick, shown, look, bytes }) => {
  await load(); await pick("tajne.xlsx", LOCKED); await page.locator(".app-dialog-password input").waitFor(); await js(`(${launch("inny.xlsx", bytes(OTHER))}, 0)`);
  const a = await shown("inny.xlsx", "INNY PLIK", 4000), s = await look(); return [a && !s.dialog && !s.toast, { a, s }];
});
test("dwa pliki przy niezapisanych zmianach: jedno pytanie, o ten nowszy", async ({ page, js, load, pick, shown, bytes }) => {
  await load(); await pick("plan.xlsx", OLD); await shown("plan.xlsx", "STARE"); await js(`(updateSheetCell(1, 0, parseCellInput("PRACA", 1, 0)), setDirtyState(true), 0)`);
  const ask = page.locator(".app-dialog-unsaved"); await js(`(${launch("pierwszy.xlsx", bytes(OLD))}, 0)`); await ask.waitFor(); await js(`(document.querySelector(".app-dialog-unsaved").dataset.stare = "1", ${launch("inny.xlsx", bytes(OTHER))}, 0)`);
  const swapped = await page.waitForFunction(() => { const all = document.querySelectorAll(".app-dialog-unsaved"); return all.length === 1 && !(/** @type {HTMLElement} */ (all[0]).dataset.stare); }, null, { timeout: 4000 }).then(() => true, () => false);
  const kept = await js(`workbook.Sheets.Dane.A2.v`); await page.locator(".app-dialog-unsaved .app-dialog-actions .btn").nth(1).click(); const a = await shown("inny.xlsx", "INNY PLIK"); await page.waitForTimeout(400); const left = await ask.count();
  return [swapped && kept === "PRACA" && a && !left, { swapped, kept, a, left }];
});
test("błąd porzuconego pliku nie wyskakuje nad nowym", async ({ page, js, load, pick, shown, look }) => {
  await load(); await js(`ensureXlsxLibs(false)`);
  await js(`(window.__read = readWorkbookFile, window.readWorkbookFile = async (b, n, c) => { if (n === "zly.xlsx") { await new Promise((r) => { window.__answer = r; }); throw new Error("uszkodzony"); } return __read(b, n, c); }, 0)`);
  await pick("zly.xlsx", OLD); await page.waitForFunction(() => !!(/** @type {any} */ (window).__answer)); await pick("inny.xlsx", OTHER); await js(`(setTimeout(__answer, 300), 0)`);
  const a = await shown("inny.xlsx", "INNY PLIK"); await page.waitForTimeout(400); const s = await look(); return [a && !s.toast && !s.busy, { a, s }];
});
test("plik porzucony w trakcie czytania reguł niczego nie zmienia w otwartym", async ({ page, net, js, load, pick, shown, look }) => {
  net.broken = /sheet-core\.wasm/; await load(); await pick("plan.xlsx", OLD); await shown("plan.xlsx", "STARE");
  const state = `[currentDxfs, currentCFRules, cfEvalCache, currentTables, dvNameRefs, dvRulesBySheet, currentFrozenRowsBySheet, currentFrozenColsBySheet, currentSheetViewBySheet, workbook, originalFileBytes]`;
  await js(`(window.__was = ${state}, window.__last = readFrozenRows, window.readFrozenRows = async (...a) => { const r = await __last(...a); await new Promise((ok) => { window.__answer = ok; }); return r; }, 0)`);
  await pick("inny.xlsx", OTHER); await page.waitForFunction(() => !!(/** @type {any} */ (window).__answer)); const same = `${state}.map((v, i) => v === __was[i] ? "" : i).filter((i) => i !== "").join()`, half = await js(same);
  await js(`(swbOpenStart(), __answer(), 0)`); await page.waitForTimeout(500); const after = await js(same), s = await look(); return [half === "" && after === "" && s.name === "plan.xlsx" && !s.busy && !s.toast, { half, after, s }];
});
test("porzucony plik nie jest już czytany", async ({ js, load }) => {
  await load(); const reads = await js(`(async () => { let n = 0; const c = new AbortController();
    const f = { size: 1, name: "a.xlsx", arrayBuffer: async () => { n++; return new ArrayBuffer(1); } };
    await swbReadHandle({ getFile: async () => { c.abort(); return f; } }, 1000, c.signal).catch(() => {}); await new Promise((r) => setTimeout(r, 50)); return n; })()`); return [reads === 0, { reads }];
});

// ── ciche wznowienie ────────────────────────────────────────────────────────
const SESSION = `Object.keys(localStorage).filter((k) => k.startsWith("swb-active-session")).length > 0 && !localStorage.getItem("swb-resume-guard-v1")`;
/** Plik otwarty, sesja zapisana, aplikacja uruchomiona od nowa przy milczącej pamięci, sieci albo pliku. @param {any} x @param {{ draft?: boolean, set?: string }} opts */
const session = async ({ page, js, load, pick, shown, noted }, { draft = false, set = "0" } = {}) => {
  await load(); await js(`(localStorage.setItem("test-wznow", "1"), 0)`); await pick("plan.xlsx", OLD); await shown("plan.xlsx", "STARE"); await noted("plan.xlsx");
  await page.waitForFunction(() => !!swbRecent._current());
  if (draft) await js(`(async () => { updateSheetCell(1, 0, parseCellInput("SZKIC", 1, 0)); setDirtyState(true); swbDrafts.saveImmediately(); await swbDrafts._flush(); })()`);
  await js(`(swbSessionResume.saveNow(true), ${set}, 0)`);
  page.on("dialog", (/** @type {any} */ d) => d.accept());
};
for (const draft of [false, true])
  test(`pamięć przeglądarki milczy przy starcie: ${draft ? "szkic" : "sesja"} zostaje i wraca następnym razem`, async (x) => {
    const { page, js, load, shown } = x;
    await session(x, { draft, set: `localStorage.setItem("test-pamiec", "1")` }); await load(); await page.waitForTimeout(2500);
    const kept = await js(SESSION), s = await x.look(); await js(`(localStorage.removeItem("test-pamiec"), 0)`); await load(); const back = await shown("plan.xlsx", draft ? "SZKIC" : "STARE");
    return [kept && !s.busy && back, { kept, s, back }];
  });
test("biblioteki milczą przy starcie: sesja zostaje i wraca następnym razem", async (x) => {
  const { page, net, js, load, shown } = x; await session(x); net.silent = /xlsx\.full|jszip/; await load(); await page.waitForTimeout(2800);
  const kept = await js(SESSION), s = await x.look(); net.silent = null; await load(); const back = await shown("plan.xlsx", "STARE"); return [kept && !s.busy && back, { kept, s, back }];
});
test("ciche wznowienie: plik nie oddaje treści, więc wraca kopia, a wpis zostaje nietknięty", async (x) => {
  const { page, js, load, shown, entry } = x; await session(x, { set: `localStorage.setItem("test-dysk", '{"read":"milczy","bytes":[]}')` }); const was = (await entry()).split(",").slice(0, 2).join();
  await load(); const a = await shown("plan.xlsx", "STARE"); await page.waitForTimeout(500); const now = (await entry()).split(",").slice(0, 2).join(), kept = await js(SESSION); return [a && was === now && kept, { a, was, now, kept }];
});
test("człowiek otwiera inny plik w trakcie cichego wznowienia: wygrywa jego plik", async (x) => {
  const { page, load, pick, shown, look } = x; await session(x, { set: `localStorage.setItem("test-dysk", '{"read":"milczy","bytes":[]}')` });
  await load(); await page.waitForTimeout(400); await pick("inny.xlsx", OTHER); const a = await shown("inny.xlsx", "INNY PLIK"); await page.waitForTimeout(1500); const s = await look(); return [a && s.name === "inny.xlsx" && !s.busy, { a, s }];
});
for (const [what, set] of [["biblioteki", ""], ["pamięć", `localStorage.setItem("test-pamiec", "1")`], ["plik", `localStorage.setItem("test-dysk", '{"read":"milczy","bytes":[]}')`]])
  test(`aplikacja zamknięta w trakcie czekania przy starcie (${what}): sesja wraca następnym razem`, async (x) => {
    const { page, net, js, load, shown } = x; await session(x, set ? { set } : {}); if (!set) net.silent = /xlsx\.full|jszip/;
    await load(); await page.waitForFunction(() => swbSessionResume._isAutoResuming()); await page.waitForTimeout(300);
    net.silent = null; await js(`(localStorage.removeItem("test-pamiec"), localStorage.removeItem("test-dysk"), 0)`); await load(); const back = await shown("plan.xlsx", "STARE"); return [back, { back }];
  });
test("start, który wywalił aplikację przy samym wczytywaniu pliku, nie powtarza się", async (x) => {
  const { page, js, load, look } = x; await session(x); await page.addInitScript(() => { addEventListener("DOMContentLoaded", () => { /** @type {any} */ (window).readWorkbookFile = () => new Promise(() => {}); }); });
  await load(); const armed = await page.waitForFunction(() => !!localStorage.getItem("swb-resume-guard-v1"), null, { timeout: 5000 }).then(() => true, () => false);
  await js(`(window.addEventListener("pagehide", (e) => e.stopImmediatePropagation(), true), 0)`); const guard = await js(`localStorage.getItem("swb-resume-guard-v1")`); // wywalona strona nie zdąży nic posprzątać
  await page.addInitScript((g) => { if (!sessionStorage.getItem("raz")) { sessionStorage.setItem("raz", "1"); localStorage.setItem("swb-resume-guard-v1", g); } }, guard);
  await load(); await page.waitForTimeout(1200); const s = await look(), sess = await js(`Object.keys(localStorage).some((k) => k.startsWith("swb-active-session"))`); return [armed && !s.busy && !s.name && !sess, { armed, s, sess }];
});
test("milczy odczyt szkicu przy starcie, a człowiek otwiera inny plik: wznowienie od razu ustępuje i zapamiętuje się nowy plik", async (x) => {
  const { page, net, js, load, pick, shown, look } = x; net.limits = { ...LIMITS, store: 8000 }; await session(x, { draft: true, set: `localStorage.setItem("test-szkic", "1")` });
  await load(); await page.waitForFunction(() => !!(/** @type {any} */ (window).__czeka)); await pick("inny.xlsx", OTHER); const a = await shown("inny.xlsx", "INNY PLIK", 4000);
  const ended = await page.waitForFunction(() => !swbSessionResume._isAutoResuming(), null, { timeout: 1500 }).then(() => true, () => false); await js(`(swbSessionResume.saveNow(true), 0)`);
  const saved = await js(`Object.entries(localStorage).filter(([k]) => k.startsWith("swb-active-session")).every(([, v]) => v.includes("inny.xlsx")) && !localStorage.getItem("swb-resume-guard-v1")`), s = await look();
  return [a && ended && saved && !s.toast, { a, ended, saved, s }];
});

const next = async () => { for (let c = cases.shift(); c; c = cases.shift()) await c(); };
await Promise.all([next(), next(), next()]);
await browser.close();
console.log(failed || !ran ? `✗ ${failed} z ${ran} przypadków nie przeszło (${ENGINE})` : `ok  ${ran} przypadków (${ENGINE})`);
process.exit(failed || !ran ? 1 : 0);
