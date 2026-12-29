// file-password-playwright.js — plik .xlsx z hasłem od otwarcia do zapisu, na prawdziwym service workerze.
// Pilnuje, że hasło zostaje na każdej drodze zapisu, a w pamięci przeglądarki (IndexedDB, localStorage, sessionStorage,
// Cache Storage) po całej sesji nie ma ani hasła, ani treści dokumentu.
//   node scripts/file-password-playwright.js     ENGINE=webkit …     VIEW=phone|ipad …     SHOTS=katalog …

const pw = require("playwright");
require("./evaluate-reply.cjs");
const http = require("http");
const fs = require("fs");
const path = require("path");
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");
const settled = require("./table-settled");

const ROOT = path.join(__dirname, "..");
const ENGINE = process.env.ENGINE || "chromium";
const VIEW = process.env.VIEW || "desktop";
const LABEL = `plik z hasłem (${ENGINE}, ${VIEW})`;
const PASS = "Zażółć gęślą 1 "; // polskie znaki i spacja na końcu
const TEXT = "Brzęczyszczykiewicz";
const SHEET = "ZwolnieniaPoufne"; // nazwa arkusza też jest treścią pliku
const RULE = "KowalskiTajny"; // nazwisko wpisane w regułach anonimizacji
const fails = [];
const ok = (name, got, want = true) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)?.slice(0, 400)}, ma być: ${JSON.stringify(want).slice(0, 300)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

let down = false; // „bez internetu”: serwer zrywa każde połączenie
const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css", ".json": "application/json", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".webp": "image/webp", ".png": "image/png" };
const server = http.createServer((q, r) => {
  if (down) { q.socket.destroy(); return; }
  let f = path.join(ROOT, decodeURIComponent(new URL(q.url, "http://x").pathname));
  if (f.endsWith(path.sep)) f += "index.html";
  if (!f.startsWith(ROOT) || !fs.existsSync(f)) { r.writeHead(404); r.end(); return; }
  r.writeHead(200, { "Content-Type": TYPES[path.extname(f)] || "application/octet-stream" });
  fs.createReadStream(f).pipe(r);
});

(async () => {
  const { loadOfficeCrypt } = await import("../rust/office-crypt/office-crypt.mjs");
  const crypt = await loadOfficeCrypt(fs.readFileSync(path.join(ROOT, "rust/office-crypt/office-crypt.wasm")));
  const book = (rows, sheet = "Dane") => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), sheet);
    return new Uint8Array(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  };
  const b64 = (bytes) => Buffer.from(bytes).toString("base64");
  const names = ["Osoba", TEXT, "Nowak", "Kowalska", "Lis", "Wilk"];
  const PLAIN = book(names.map((n, i) => (i ? [n, i * 10, new Date(2026, 2, i)] : [n, "Kwota", "Data"])), SHEET);
  const LOCKED = await crypt.encrypt(PLAIN, PASS);
  const OTHER = book([["Inny", "Plik"], ["jawny", 70]]);
  const STANDARD = fs.readFileSync(path.join(ROOT, "rust/office-crypt/fixtures/protect.xlsx"));
  const broken = Uint8Array.from(LOCKED);
  broken[Math.floor(broken.length / 2)] ^= 0xff;
  // co naprawdę jest w zapisanym pliku: [otwiera się hasłem, B2]
  const inside = async (bytes, sheet = SHEET) => {
    if (bytes[0] !== 0xd0) return ["JAWNY"];
    const zip = await crypt.decrypt(Uint8Array.from(bytes), PASS).catch((e) => e.code);
    if (typeof zip === "string") return [zip];
    await JSZip.loadAsync(zip, { checkCRC32: true });
    return ["z hasłem", XLSX.read(zip).Sheets[sheet].B2?.v];
  };

  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const URL_ = `http://localhost:${server.address().port}/`;
  const browser = await pw[ENGINE].launch();
  const errors = [];
  const size = { phone: { width: 390, height: 844 }, ipad: { width: 820, height: 1180 }, desktop: { width: 1280, height: 860 } }[VIEW];
  const context = await browser.newContext({ locale: "pl-PL", acceptDownloads: true, viewport: size, ...(VIEW === "desktop" ? {} : { hasTouch: true, ...(VIEW === "phone" && { isMobile: true }) }) });
  await context.addInitScript(() => {
    sessionStorage.setItem("introPlayed", "true"); // aplikacja czyta stąd; film powitalny zasłaniał przyciski i na zajętym serwerze wstrzymywał „load”
    const interval = window.setInterval; // licznik czasu Workera (co 1 s) test potrafi też popchnąć sam
    window.setInterval = /** @type {any} */ ((f, ms, ...a) => { if (ms === 1000) window.tick = (n) => { while (n--) f(); }; return interval(f, ms, ...a); });
    const D = window.D = { files: {}, shared: [], writes: 0 };
    // klasa, bo „Ostatnio otwierane” i szkic zapisują uchwyt w IndexedDB, a ta nie przyjmie obiektu z funkcjami
    class Handle {
      constructor(name) { this.kind = "file"; this.name = name; }
      async queryPermission() { return "granted"; }
      async requestPermission() { return "granted"; }
      async isSameEntry(h) { return h.name === this.name; }
      async getFile() { return new File([D.files[this.name]], this.name); }
      async createWritable() {
        if (D.failWrite) throw new DOMException("dysk", "NotAllowedError");
        if (D.lock && D.writing) throw new DOMException("zajęty", "NoModificationAllowedError");
        const parts = [], wait = ++D.writes === 1 && D.slowFirst ? 500 : 20;
        D.writing = true;
        return { write: async (x) => { parts.push(x); }, close: async () => { await new Promise((r) => setTimeout(r, wait)); D.writing = false; D.files[this.name] = new Uint8Array(await new Blob(parts).arrayBuffer()); } };
      }
    }
    D.handle = (name) => new Handle(name);
    if (window.showSaveFilePicker) window.showSaveFilePicker = async (o) => { D.files[o.suggestedName] = new Uint8Array(0); return D.handle(o.suggestedName); };
    window.T = {
      bytes: (b) => Uint8Array.from(atob(b), (x) => x.charCodeAt(0)),
      open(b, name, handle) {
        if (handle) D.files[name] = T.bytes(b);
        window.opening = handleFile(new File([T.bytes(b)], name, { lastModified: 1 }), handle ? D.handle(name) : null).then((r) => { if (r) openDefaultSheet(); return !!r; });
      },
      edit(v) { const n = workbook.SheetNames[0]; workbook.Sheets[n].B2 = { t: "n", v, w: String(v) }; pendingSheetEdits(n).B2 = { t: "n", v }; pendingSheetEdits(n).C2 = { t: "d", v: new Date(2026, 4, 5, 6, 7) }; setDirtyState(true); },
      async drafts() {
        const db = await new Promise((r) => { const q = indexedDB.open("swb-drafts"); q.onsuccess = () => r(q.result); });
        const n = await new Promise((r) => { const q = db.transaction("drafts").objectStore("drafts").count(); q.onsuccess = () => r(q.result); });
        db.close();
        return n;
      },
      toasts: () => [...document.querySelectorAll(".toast")].map((x) => x.textContent).join(" | "),
    };
  });
  const downloads = [];
  const start = async (url = URL_) => {
    const page = await context.newPage();
    page.setDefaultTimeout(10000);
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => { if (m.type() === "error" && !/Failed to load resource|ERR_|Load failed/.test(m.text())) errors.push(m.text()); });
    page.on("download", (d) => downloads.push(d));
    await page.goto(url);
    await page.waitForFunction(() => typeof swbDrafts !== "undefined" && document.readyState === "complete");
    return page;
  };
  const box = (page) => page.locator(".app-dialog").last();
  // okno wjeżdża ze skalowaniem (do 101,x%), więc rozmiary mierzymy dopiero, gdy stoi
  const landed = (page) => page.waitForFunction(() => !document.querySelector(".app-dialog").getAnimations({ subtree: true }).length);
  const field = (page) => page.locator(".app-dialog-password input");
  const click = (page, label) => box(page).getByRole("button", { name: label, exact: true }).click();
  const closed = (page) => page.waitForFunction(() => !document.querySelector(".app-dialog"));
  const open = async (page, bytes, name, { handle = false, password = PASS } = {}) => {
    await page.evaluate(([b, n, h]) => T.open(b, n, h), [b64(bytes), name, handle]);
    if (password !== null) { await field(page).fill(password); await click(page, "Otwórz"); }
    const r = await page.evaluate(() => window.opening);
    if (r) { await page.waitForFunction(() => baseRows.length > 0); await settled(page); }
    return r;
  };
  const isOpen = (page) => page.evaluate(() => [currentFileName, workbook?.Sheets[workbook.SheetNames[0]]?.A2?.v, workbook?.Sheets[workbook.SheetNames[0]]?.B2?.v, hasUnsavedChanges]);
  // zapis przyciskiem „Zapisz”; zwraca zapisane bajty z „dysku” albo z pobrania, null = nic nie wyszło
  const save = async (page, name, { as = false } = {}) => {
    const had = downloads.length;
    await page.evaluate((a) => { window.saving = (a ? saveWorkbookAs() : saveWorkbook()).then(() => "koniec"); }, as);
    const modal = page.locator("#saveAsModal");
    for (;;) {
      const state = await page.evaluate(() => Promise.race([window.saving, new Promise((r) => setTimeout(r, 60, document.querySelector(".app-dialog") ? "pytanie" : !saveAsModal.classList.contains("hidden") ? "nazwa" : "czekam"))]));
      if (state === "pytanie") await box(page).locator("[data-kind=primary]").click();
      else if (state === "nazwa") await modal.locator("button[type=submit]").click();
      else if (state === "koniec" && await modal.isHidden()) break;
    }
    await page.waitForTimeout(ENGINE === "webkit" ? 500 : 150); // pobranie przychodzi osobnym zdarzeniem
    if (downloads.length > had) return new Uint8Array(fs.readFileSync(await downloads.at(-1).path()));
    return new Uint8Array(await page.evaluate((n) => Array.from(D.files[n] || []), name));
  };
  const shot = async (page, name) => {
    if (!process.env.SHOTS) return;
    await page.evaluate(() => Promise.all(document.getAnimations().map((a) => a.finished.catch(() => 0))));
    await page.screenshot({ path: `${process.env.SHOTS}/haslo-${name}-${ENGINE}-${VIEW}.png` });
  };
  // Wszystko, co strona trzyma na dysku, jako tekst (UTF-8, UTF-16) i sygnatury jawnego .xlsx. Nie wymienia baz z nazwy, więc obejmie też przyszłe.
  const leaks = (page, words) => page.evaluate(async (needles) => {
    const found = new Set();
    let looked = 0;
    const has = (bytes, pat) => { for (let i = bytes.indexOf(pat[0]); i >= 0; i = bytes.indexOf(pat[0], i + 1)) if (pat.every((x, k) => bytes[i + k] === x)) return true; return false; };
    const pats = needles.flatMap((n) => [[n, [...new TextEncoder().encode(n)]], [n, Array.from(n).flatMap((c) => [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8])]]);
    const bytes = (where, x, stored) => {
      looked++;
      pats.forEach(([n, p]) => { if (has(x, p)) found.add(`${where}: ${n.trim()}`); });
      if (stored && x[0] === 0x50 && x[1] === 0x4b) found.add(`${where}: jawny plik`);
    };
    const visit = async (where, v) => {
      if (v == null || typeof v === "function") return;
      if (v instanceof Blob) v = await v.arrayBuffer();
      if (v instanceof ArrayBuffer) bytes(where, new Uint8Array(v), true);
      else if (ArrayBuffer.isView(v)) bytes(where, new Uint8Array(v.buffer, v.byteOffset, v.byteLength), true);
      else if (typeof v !== "object") bytes(where, new TextEncoder().encode(String(v)), false);
      else if (v instanceof Map || v instanceof Set) for (const x of v) await visit(where, x);
      else for (const [k, x] of Object.entries(v)) { await visit(where, k); await visit(where, x); }
    };
    await visit("localStorage", { ...localStorage });
    await visit("sessionStorage", { ...sessionStorage });
    const p = (r) => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
    for (const { name } of await indexedDB.databases()) {
      const db = await p(indexedDB.open(name));
      for (const s of db.objectStoreNames) {
        const store = () => db.transaction(s).objectStore(s);
        await visit(`IndexedDB ${name}/${s}`, await p(store().getAllKeys()));
        await visit(`IndexedDB ${name}/${s}`, await p(store().getAll()));
      }
      db.close();
    }
    for (const c of await caches.keys()) {
      const cache = await caches.open(c);
      for (const q of await cache.keys()) { await visit(`Cache ${c}`, q.url); bytes(`Cache ${c}`, new Uint8Array(await (await cache.match(q)).arrayBuffer()), /share/.test(c)); }
    }
    return { found: [...found].sort(), looked: looked > 100 };
  }, words);

  const SECRETS = [TEXT, PASS.trim(), SHEET, RULE];
  let page = await start();
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload(); // od tej chwili stronę obsługuje service worker
  await page.waitForFunction(() => navigator.serviceWorker.controller && typeof swbDrafts !== "undefined");
  await page.evaluate(() => ensureXlsxLibs(true)); // biblioteki trafiają do pamięci podręcznej przy pierwszym użyciu

  // ── zwykły plik: klocek się nie ładuje, nikt o nic nie pyta ──
  ok("zwykły plik otwiera się bez pytania", [await open(page, OTHER, "zwykly.xlsx", { password: null }), await page.locator(".app-dialog").count()], [true, 0]);
  await page.evaluate(() => T.edit(5));
  ok("Anuluj przy haśle", [await (async () => { await page.evaluate((b) => { window.__pyta = confirmDiscardChanges; window.confirmDiscardChanges = async () => true; T.open(b, "tajne.xlsx"); }, b64(LOCKED)); await field(page).waitFor(); await shot(page, "okno"); await click(page, "Anuluj"); return page.evaluate(() => window.opening); })(), await isOpen(page), await page.evaluate(() => [swbFilePassword, T.toasts().includes("Nie udało")])], [false, ["zwykly.xlsx", "jawny", 5, true], [null, false]]);

  // ── uszkodzony plik nie rusza otwartego dokumentu ──
  ok("uszkodzony plik z hasłem: odmowa z powodem, otwarty dokument zostaje", [await open(page, broken, "zepsuty.xlsx"), await isOpen(page), await page.evaluate(() => T.toasts().includes("Plik jest uszkodzony"))], [false, ["zwykly.xlsx", "jawny", 5, true], true]);
  const plainSaved = await save(page, "zwykly.xlsx", { as: true });
  ok("zwykły plik zapisuje się jak dotąd, bez hasła", [plainSaved[0], plainSaved[1]], [0x50, 0x4b]);

  // jawna kopia zwykłego pliku na liście „Ostatnio otwierane” jest w porządku; dalej liczy się tylko plik z hasłem
  const clearRecent = () => new Promise((r) => { const q = indexedDB.open("swb-recent"); q.onsuccess = () => { const x = q.result.transaction(["meta", "bytes"], "readwrite"); x.objectStore("meta").clear(); x.objectStore("bytes").clear(); x.oncomplete = () => { q.result.close(); r(null); }; }; });
  await page.locator("#recentFiles").evaluate(clearRecent);

  // ── okno anonimizacji otwarte jeszcze przy zwykłym pliku ──
  await page.evaluate(() => { window.confirmDiscardChanges = async () => true; swbAnon.open({ scope: "sheet" }); });
  await open(page, LOCKED, "wczesniej.xlsx");
  await page.locator("#anonScanBtn").click();
  await page.locator("#anonModal .anon-rules summary").click();
  await page.locator("#anonModal textarea").first().fill(RULE);
  const profileAsked = async () => { // true = pojawiło się pytanie o nazwę profilu, czyli zapis szedłby dalej
    await page.locator("#anonProfileSave").click();
    await page.waitForTimeout(100);
    const asked = await page.locator(".app-dialog").count() > 0;
    if (asked) { await click(page, "Anuluj"); await closed(page); }
    return asked;
  };
  ok("reguły i profil: plik z hasłem otwarty pod oknem anonimizacji", [await profileAsked(), (await leaks(page, SECRETS)).found], [false, []]);
  await open(page, OTHER, "zwykly.xlsx", { password: null });
  await page.locator("#anonModal").getByText("Cały plik", { exact: true }).click(); // zapis ustawień okna już przy zwykłym pliku
  ok("…reguły z pliku z hasłem nie zapisują się też później, przy zwykłym pliku", [await profileAsked(), (await leaks(page, SECRETS)).found.filter((x) => !x.endsWith("jawny plik"))], [false, []]);
  await page.evaluate(() => { swbAnon.close(); T.edit(5); });
  await page.locator("#recentFiles").evaluate(clearRecent);

  // ── złe hasło i druga próba w tym samym oknie ──
  await page.evaluate((b) => T.open(b, "tajne.xlsx"), b64(LOCKED));
  await field(page).waitFor(); await landed(page);
  ok("pole hasła: ukryte znaki, cele dotykowe, bez powiększania na iOS", await page.evaluate((touch) => {
    const f = /** @type {HTMLInputElement} */ (document.querySelector(".app-dialog-password input"));
    const sizes = [f, ...document.querySelectorAll(".app-dialog-password .app-dialog-actions button")].map((e) => e.getBoundingClientRect());
    return [f.type, sizes.every((r) => r.height >= (touch ? 36 : 28) && r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight), !touch || parseFloat(getComputedStyle(f).fontSize) >= 16];
  }, VIEW !== "desktop"), ["password", true, true]);
  await click(page, "Otwórz");
  ok("puste hasło: prośba o wpisanie", await box(page).locator(".app-dialog-error").textContent(), "Wpisz hasło.");
  await field(page).fill(PASS.trim());
  await field(page).press("Enter");
  await page.waitForFunction(() => /Złe hasło/.test(document.querySelector(".app-dialog-error:not([hidden])")?.textContent || ""));
  await shot(page, "zle-haslo");
  ok("po złym haśle pole jest puste, ma fokus i jest powiązane z komunikatem", await page.evaluate(() => {
    const f = window.__field = /** @type {HTMLInputElement} */ (document.querySelector(".app-dialog-password input"));
    return [f.value, document.activeElement === f, document.getElementById(f.getAttribute("aria-describedby") || "")?.textContent.includes("Złe hasło")];
  }), ["", true, true]);
  const keyboard = (height, top) => page.evaluate(async ([h, y]) => { // klawiatura ekranowa; zmierzone w Safari na iOS 18: innerHeight maleje razem z nią (436 przy 390 widocznych z 659)
    const vv = window.visualViewport;
    if (h) { Object.defineProperty(vv, "height", { configurable: true, get: () => h }); Object.defineProperty(vv, "offsetTop", { configurable: true, get: () => y }); window.__inner ||= Object.getOwnPropertyDescriptor(window, "innerHeight"); Object.defineProperty(window, "innerHeight", { configurable: true, get: () => h + 46 }); } else { delete vv.height; delete vv.offsetTop; if (window.__inner) Object.defineProperty(window, "innerHeight", window.__inner); }
    for (let i = 0; i < 4; i++) await new Promise((r) => requestAnimationFrame(r));
    const box = document.querySelector(".app-dialog-password");
    const parts = ["input", ".app-dialog-error", ".btn[data-kind=primary]", ".btn[data-kind=secondary]"].map((q) => box.querySelector(q).getBoundingClientRect());
    return { visible: parts.every((x) => x.height > 0 && x.top >= y && x.bottom <= y + (h || innerHeight)), style: box.getAttribute("style") || "", close: box.querySelector(".modal-close").getBoundingClientRect().height };
  }, [height, top]);
  if (VIEW !== "desktop") {
    await landed(page);
    const flat = await keyboard(0, 0);
    ok("okno hasła nad klawiaturą ekranową: pole, komunikat i oba przyciski", [(await keyboard(size.height - 340, 0)).visible, (await keyboard(size.height - 340, 90)).visible], [true, true]);
    await shot(page, "klawiatura");
    ok("po schowaniu klawiatury okno wraca na miejsce, a ✕ ma co najmniej 36 px", [await keyboard(0, 0), flat.close >= 36], [flat, true]);
  }
  ok("złe hasło: to samo okno, dokument obok nietknięty", [await page.locator(".app-dialog").count(), (await isOpen(page))[0]], [1, "zwykly.xlsx"]);
  await field(page).fill(PASS);
  await field(page).press("Enter");
  ok("dobre hasło z polskimi znakami i spacją otwiera plik", [await page.evaluate(() => window.opening), await isOpen(page)], [true, ["tajne.xlsx", TEXT, 10, false]]);
  ok("hasło nie zostaje w polu zamkniętego okna", await page.evaluate(() => __field.value), "");
  await page.waitForFunction(() => baseRows.length > 0); await settled(page);

  // ── codzienna praca: szukanie, widok, Wpisywanie, Spisywanie, szkic ──
  await page.evaluate((text) => {
    rememberQsQuery(text);
    quickSearchEl.value = text; applyQuickSearch();
  }, TEXT);
  await settled(page);
  await page.evaluate(async () => { await swbSaveCurrentView(); quickSearchEl.value = ""; applyQuickSearch(); });
  await settled(page);
  const note = await page.evaluate(() => { openTranscribe(); const said = T.toasts(); trMarkAndNext(); trMarkAndNext(); return said.includes("postęp zostaje tylko do zamknięcia tej karty"); });
  ok("Spisywanie: mówi, że postęp jest do zamknięcia karty, i pamięta go w sesji", await page.evaluate((said) => {
    const done = trDone.size; closeTranscribe(); openTranscribe();
    const again = trDone.size; closeTranscribe();
    return [done, again, said];
  }, note), [2, 2, true]);
  ok("blokada kolumn i ręczne kolumny cyklu działają do zamknięcia karty", await page.evaluate(() => {
    setSheetFrozenCols(1); smartWriteOverride({ startIdx: "1" }); setFocusedCell("wide:1", 0); swbSessionResume.saveNow();
    freezeFirstColEl.checked = false; restoreSheetFreeze(currentSheetName);
    return [freezeFirstColEl.checked, smartReadOverride()?.startIdx];
  }), [true, "1"]);
  await page.evaluate(() => { smartClearOverride(); smartWriteOverride({ endIdx: "2" }); });
  await page.evaluate(() => swbEntry.open());
  await page.locator("#enTargetInput").fill(TEXT);
  await page.waitForTimeout(450); // zapis kartki po 300 ms
  await page.evaluate(() => swbEntry.close());
  await page.evaluate(async () => { swbAnon.open({ scope: "sheet" }); });
  await page.locator("#anonScanBtn").click();
  await page.locator("#anonModal .anon-rules").evaluate((d) => { /** @type {HTMLDetailsElement} */ (d).open = true; });
  await page.locator("#anonModal textarea").first().fill(TEXT); // „zawsze zasłaniaj” z nazwiskiem z pliku
  await page.evaluate(() => swbAnon.close());
  await page.evaluate(async () => { T.edit(99); swbDrafts.saveImmediately(); await swbDrafts._flush(); });
  const afterWork = await leaks(page, SECRETS);
  ok("„Kopia ustawień”: bez nazw arkuszy, haseł i reguł z pliku z hasłem", await page.evaluate((words) => words.filter((w) => JSON.stringify(swbBackupCollect()).includes(w)), SECRETS), []);
  ok("po pracy, z żywym szkicem: ani treści, ani hasła w pamięci przeglądarki", afterWork, { found: [], looked: true });
  ok("szkic jest, zaszyfrowany", await page.evaluate(async () => { const db = await new Promise((r) => { const q = indexedDB.open("swb-drafts"); q.onsuccess = () => r(q.result); }); const recs = await new Promise((r) => { const q = db.transaction("drafts").objectStore("drafts").getAll(); q.onsuccess = () => r(q.result); }); db.close(); return recs.map((x) => [x.fileName, Object.keys(x.data), x.locked[0]]); }), [["tajne.xlsx", ["changes"], 0xd0]]);

  // ── przeładowanie: szkic pyta o hasło ──
  await page.evaluate(() => { reloadConfirmed = true; });
  await page.reload();
  await page.locator(".draft-card").waitFor();
  await shot(page, "szkic");
  const restore = () => page.locator(".draft-card").getByRole("button", { name: "Przywróć" }).click();
  await restore();
  await field(page).fill("nie to");
  await click(page, "Otwórz");
  await page.waitForFunction(() => /Złe hasło/.test(document.querySelector(".app-dialog-error:not([hidden])")?.textContent || ""));
  await click(page, "Anuluj");
  await closed(page);
  ok("Przywróć: po złym haśle i Anuluj szkic zostaje", [await page.locator(".draft-card").count(), await page.evaluate(() => !workbook)], [1, true]);
  await restore();
  await field(page).fill(PASS);
  await click(page, "Otwórz");
  await page.waitForFunction(() => workbook && hasUnsavedChanges && baseRows.length > 0); await settled(page);
  ok("Przywróć: wraca zmiana, data i hasło", await page.evaluate(() => [workbook.Sheets.ZwolnieniaPoufne.B2.v, pendingEdits.ZwolnieniaPoufne.C2.v instanceof Date && pendingEdits.ZwolnieniaPoufne.C2.v.getHours(), typeof swbFilePassword]), [99, 6, "string"]);

  // ── zapis ──
  ok("zapis po przywróceniu: dalej z hasłem i ze zmianą", await inside(await save(page, "tajne.xlsx", { as: true })), ["z hasłem", 99]);
  await page.waitForTimeout(300);
  ok("po zapisie: pamięć przeglądarki czysta, szkicu nie ma", [await leaks(page, SECRETS), await page.evaluate(async () => (await swbRecent._list()).length > 0)], [{ found: [], looked: true }, true]);

  // ── „Ostatnio otwierane”: kopia jest zapisaną wersją i pyta o hasło ──
  await page.evaluate(() => { window.confirmDiscardChanges = async () => true; });
  await page.reload();
  const recent = page.locator("#recentFiles .recent-open", { hasText: "tajne" }).first();
  await recent.click();
  await field(page).fill(PASS);
  await click(page, "Otwórz");
  await page.waitForFunction(() => workbook && baseRows.length > 0); await settled(page);
  ok("„Ostatnio otwierane” pyta o hasło i otwiera zapisaną wersję", (await isOpen(page)).slice(1), [TEXT, 99, false]);

  // ── zapis w miejscu, wiersz + Cofnij, awarie ──
  await open(page, LOCKED, "umowa.xlsx", { handle: true });
  await page.evaluate(() => T.edit(7));
  ok("Zapisz w miejscu nadpisuje oryginał zaszyfrowanym plikiem", [await inside(await save(page, "umowa.xlsx")), await page.evaluate(() => hasUnsavedChanges)], [["z hasłem", 7], false]);
  await page.evaluate(async () => { sheetEditUi.setMode("edit"); setFocusedCell("wide:1", 0); await swbRowOpsUi.run("ins", "row", "before"); });
  await page.waitForFunction(() => workbook.Sheets.ZwolnieniaPoufne.B3?.v === 7 && !swbSheetOpsUi.isBusy()); await settled(page);
  ok("wstawiony wiersz: zapis dalej z hasłem", (await inside(await save(page, "umowa.xlsx")))[0], "z hasłem");
  await page.evaluate(() => undoLast());
  await page.waitForFunction(() => workbook.Sheets.ZwolnieniaPoufne.B2?.v === 7 && !swbSheetOpsUi.isBusy()); await settled(page);
  ok("Cofnij wstawienia i zapis: dalej z hasłem", await inside(await save(page, "umowa.xlsx")), ["z hasłem", 7]);

  const failSeal = (on) => page.evaluate((x) => { if (x) { window.__run = swbOfficeCrypt.run; swbOfficeCrypt.run = async (op, ...a) => { if (op === "encrypt") throw Object.assign(new Error("test"), { code: "failed" }); return window.__run(op, ...a); }; } else swbOfficeCrypt.run = window.__run; }, on);
  await page.evaluate(() => { T.edit(8); D.before = Array.from(D.files["umowa.xlsx"]); });
  await failSeal(true);
  let had = downloads.length;
  await save(page, "umowa.xlsx"); await save(page, "umowa.xlsx", { as: true });
  ok("błąd szyfrowania: nic zapisane, nic pobrane, zmiany zostają", [downloads.length - had, await page.evaluate(() => [JSON.stringify(D.before) === JSON.stringify(Array.from(D.files["umowa.xlsx"])), hasUnsavedChanges, workbook.Sheets.ZwolnieniaPoufne.B2.v, T.toasts().includes("nic nie zapisano")])], [0, [true, true, 8, true]]);
  await page.evaluate(() => { T.edit(8); swbDrafts.saveImmediately(); return swbDrafts._flush(); });
  ok("błąd szyfrowania: szkic też nie wychodzi jawnie", (await leaks(page, SECRETS)).found, []);
  // „Odśwież” → „Nie zapisuj”: obiecuje, że zmiany zostaną w szkicu
  const reload = async () => {
    await page.evaluate(() => { window.leave = confirmReloadWithUnsaved(); });
    await click(page, "Nie zapisuj");
    const how = await page.evaluate(() => Promise.race([window.leave.then((r) => (r ? "odświeża" : "zostaje")), new Promise((r) => { const i = setInterval(() => { if (/przepadną/.test(document.querySelector(".app-dialog-unsaved")?.textContent || "")) { clearInterval(i); r("pyta drugi raz"); } }, 50); })]));
    if (how === "pyta drugi raz") { await click(page, "Anuluj"); await page.evaluate(() => window.leave); }
    return [how, await page.evaluate(() => { const was = reloadConfirmed; reloadConfirmed = false; return was; })];
  };
  ok("odświeżenie, gdy szkicu nie da się zaszyfrować: ostrzega, że zmiany przepadną", await reload(), ["pyta drugi raz", false]);
  await failSeal(false);
  ok("odświeżenie z dobrym szkicem: bez drugiego pytania", await reload(), ["odświeża", true]);
  ok("następna próba zapisuje", await inside(await save(page, "umowa.xlsx")), ["z hasłem", 8]);
  // ── dwa zapisy naraz ──
  // Pierwszy zapis kończyłby się po drugim (wolne szyfrowanie albo dysk). Wynik: [niezapisane?, szkice, B2 na „dysku”, pobrania]
  const quickSaves = async (name, steps, { failSecond = false, lock = false } = {}) => {
    const before = downloads.length;
    const state = await page.evaluate(async ([list, fails, locked]) => {
      const run = swbOfficeCrypt.run;
      let n = 0;
      swbOfficeCrypt.run = async (op, ...a) => {
        if (op !== "encrypt") return run(op, ...a);
        const me = ++n;
        if (me === 1) await new Promise((r) => setTimeout(r, 500));
        if (fails && me === 2) throw Object.assign(new Error("test"), { code: "failed" });
        return run(op, ...a);
      };
      Object.assign(D, { writes: 0, slowFirst: swbFilePassword === null, lock: locked });
      const jobs = [];
      for (const [value, how] of list) {
        if (value) T.edit(value);
        jobs.push(how === "as" ? saveWorkbookAs() : saveWorkbook());
        await new Promise((r) => setTimeout(r, locked ? 0 : 120));
      }
      await Promise.all(jobs);
      Object.assign(D, { slowFirst: false, lock: false });
      swbOfficeCrypt.run = run;
      swbDrafts.saveImmediately(); await swbDrafts._flush();
      return [hasUnsavedChanges, await T.drafts()];
    }, [steps, failSecond, lock]);
    await page.waitForTimeout(150);
    const disk = Uint8Array.from(await page.evaluate((x) => Array.from(D.files[x]), name));
    const value = disk[0] === 0x50 ? XLSX.read(disk).Sheets.Dane.B2.v : (await inside(disk))[1];
    return [...state, value, downloads.length - before];
  };
  ok("dwa szybkie zapisy: na dysku zostaje nowsza zmiana", await quickSaves("umowa.xlsx", [[20], [21]]), [false, 0, 21, 0]);
  ok("dwa szybkie zapisy, drugi bez szyfrowania: nowsza zmiana jest niezapisana i ma szkic", await quickSaves("umowa.xlsx", [[22], [23]], { failSecond: true }), [true, 1, 22, 0]);
  ok("podwójne ⌘S: jeden zapis, bez kopii ratunkowej", [await quickSaves("umowa.xlsx", [[24], [0]], { lock: true }), await page.evaluate(() => D.writes)], [[false, 0, 24, 0], 1]);
  if (await page.evaluate(() => canFSA)) ok("Zapisz i zaraz Zapisz jako: wygrywa nowsza zmiana", await quickSaves("umowa.xlsx", [[25], [26, "as"]]), [false, 0, 26, 0]);
  ok("dwa zapisy szkicu naraz: czekanie obejmuje oba", await page.evaluate(async () => {
    const run = swbOfficeCrypt.run;
    let busy = 0, n = 0;
    swbOfficeCrypt.run = async (...a) => { busy++; try { await new Promise((r) => setTimeout(r, ++n === 1 ? 50 : 400)); return await run(...a); } finally { busy--; } };
    T.edit(27); swbDrafts.saveImmediately(); T.edit(28); swbDrafts.saveImmediately();
    while (n < 2 || busy > 1) await new Promise((r) => setTimeout(r, 10)); // pierwszy szkic gotowy, drugi jeszcze się szyfruje
    await new Promise((r) => setTimeout(r, 60));
    await swbDrafts._flush();
    const left = busy;
    swbOfficeCrypt.run = run;
    return left;
  }), 0);

  ok("edycja cofnięta w czasie szyfrowania szkicu nie wraca w szkicu", await page.evaluate(async () => {
    const run = swbOfficeCrypt.run;
    await swbDrafts._flush();
    swbOfficeCrypt.run = async (...a) => { await new Promise((r) => setTimeout(r, 300)); return run(...a); };
    T.edit(29); swbDrafts.saveImmediately();
    await new Promise((r) => setTimeout(r, 30));
    const kept = pendingEdits, over = swbSavedOver;
    pendingEdits = {}; swbSavedOver = false; // cofnięte do stanu z pliku
    swbDrafts.saveImmediately(); await swbDrafts._flush();
    swbOfficeCrypt.run = run;
    pendingEdits = kept; swbSavedOver = over;
    return T.drafts();
  }), 0);
  ok("„Usuń zapamiętane” w Spisywaniu czyści też pamięć karty, gdy localStorage jest zablokowany", await page.evaluate(() => {
    const real = Storage.prototype.removeItem;
    trSecret.take({ ["x" + trSecret.mark()]: 1 });
    const before = Object.keys(trSecret.join({})).length > 0;
    Storage.prototype.removeItem = () => { throw new Error("zablokowane"); };
    try { trClearAllScopes(); } finally { Storage.prototype.removeItem = real; }
    return [before, Object.keys(trSecret.join({})).length];
  }), [true, 0]);
  await page.evaluate(() => { // Worker, który milczy; zegar aplikacji przesuwa test
    window.__Worker = Worker;
    window.Worker = /** @type {any} */ (class { postMessage(m) { window.asked = m; } terminate() { window.ended = true; } });
    T.edit(30); D.before = Array.from(D.files["umowa.xlsx"]);
  });
  await page.evaluate(() => swbOfficeCrypt._drop());
  had = downloads.length;
  ok("Worker milczy: jasny komunikat, nic nie zapisane, zmiana zostaje", await page.evaluate(async () => {
    window.saving = saveWorkbook();
    while (!window.asked) await new Promise((r) => setTimeout(r, 20));
    tick(50); const early = !!window.ended; tick(20);
    await window.saving;
    return [early, window.ended, hasUnsavedChanges, JSON.stringify(D.before) === JSON.stringify(Array.from(D.files["umowa.xlsx"])), T.toasts().includes("nie odpowiada")];
  }), [false, true, true, true, true]);
  ok("duży plik dostaje więcej czasu", await page.evaluate(async () => {
    swbOfficeCrypt._drop();
    window.asked = window.ended = null;
    const job = swbOfficeCrypt.run("decrypt", new Uint8Array(30e6), "x").catch((e) => e.code);
    tick(180);
    const early = !!window.ended;
    tick(60);
    return [early, await job];
  }), [false, "timeout"]);
  await page.evaluate(() => { window.Worker = window.__Worker; swbOfficeCrypt._drop(); });
  ok("po przerwaniu następny zapis dostaje nowego Workera", [downloads.length - had, await inside(await save(page, "umowa.xlsx"))], [0, ["z hasłem", 30]]);

  await page.evaluate(() => { T.edit(9); D.failWrite = true; });
  had = downloads.length;
  const rescue = await save(page, "umowa.xlsx");
  ok("dysk odmówił: kopia ratunkowa jest z hasłem", [downloads.length - had, await inside(rescue)], [1, ["z hasłem", 9]]);
  await page.evaluate(() => { D.failWrite = false; T.edit(11); SWB_XLSX_WASM.patchXlsxAsync = async () => { throw new Error("test"); }; window.__zip = JSZip.loadAsync; JSZip.loadAsync = async () => { throw new Error("test"); }; });
  ok("zapis zastępczy (bez łatania pliku) też jest z hasłem", await inside(await save(page, "umowa_kopia.xlsx")), ["z hasłem", 11]); // okno proponuje kopię, żeby nie zgubić części pliku
  await page.evaluate(() => { JSZip.loadAsync = window.__zip; });

  // ── eksport: ostrzeżenie „kopia bez hasła” ──
  had = downloads.length;
  await page.evaluate(() => { runCsvExport(); });
  await box(page).waitFor(); await shot(page, "eksport");
  ok("CSV z pliku z hasłem ostrzega", await box(page).locator(".modal-title").textContent(), "Kopia bez hasła");
  await click(page, "Anuluj"); await closed(page); await page.waitForTimeout(200);
  ok("Anuluj: nic nie powstaje", downloads.length - had, 0);
  await page.evaluate(() => { runCsvExport(); });
  const csv = page.waitForEvent("download");
  await click(page, "Utwórz bez hasła");
  ok("po zgodzie CSV powstaje", /\.csv$/.test((await csv).suggestedFilename()));

  // ── druk przeglądarki (⌘P): z jego okna też powstaje PDF ──
  await page.evaluate(() => { window.printed = 0; window.print = () => { printed++; dispatchEvent(new Event("beforeprint")); dispatchEvent(new Event("afterprint")); }; });
  const pressPrint = () => page.evaluate(() => document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "p", metaKey: /Mac/.test(navigator.platform), ctrlKey: !/Mac/.test(navigator.platform), bubbles: true, cancelable: true })));
  ok("⌘P przy pliku z hasłem najpierw pyta", [await pressPrint(), await box(page).locator(".modal-title").textContent()], [false, "Kopia bez hasła"]);
  await click(page, "Anuluj"); await closed(page);
  await pressPrint(); await click(page, "Utwórz bez hasła"); await closed(page);
  await page.waitForFunction(() => printed > 0);
  ok("Anuluj nie drukuje, zgoda drukuje raz i bez drugiej uwagi", await page.evaluate(() => [printed, T.toasts().includes("bez hasła")]), [1, false]);
  await page.evaluate(() => window.print()); // Plik → Drukuj: okna aplikacji pokazać się nie da
  ok("druk z menu przeglądarki: uwaga, że wydruk i PDF są bez hasła", await page.evaluate(() => T.toasts().includes("bez hasła")));

  // ── stary format, dwie karty, następny plik ──
  ok("stary format Standard otwiera się", await open(page, STANDARD, "stary.xlsx", { password: "VelvetSweatshop" }));
  const old = await save(page, "stary.xlsx", { as: true });
  ok("…a zapisuje jako Agile", [old[0], Buffer.from(old).includes("http://schemas.microsoft.com/office/2006/encryption")], [0xd0, true]);
  const page2 = await start();
  await page2.evaluate(() => ensureXlsxLibs(true));
  await open(page2, OTHER, "zwykly2.xlsx", { password: null });
  const other = await save(page2, "zwykly2.xlsx", { as: true });
  ok("druga karta ze zwykłym plikiem nie dostaje hasła", [other[0], await page2.evaluate(() => swbFilePassword)], [0x50, null]);
  await page2.close();
  // tuż po podmianie pliku, zanim wczyta się arkusz, nazwa arkusza jest jeszcze stara
  await open(page, LOCKED, "tajne.xlsx");
  await page.evaluate(async (b) => { await handleFile(new File([T.bytes(b)], "zwykly3.xlsx")); swbSessionResume.saveNow(); setSheetFrozenCols(1); smartWriteOverride({ startIdx: "1" }); }, b64(OTHER));
  ok("zmiana pliku: stara nazwa arkusza nie trafia do pamięci pod zwykłym plikiem", (await leaks(page, SECRETS)).found.filter((x) => !x.endsWith("jawny plik")), []);
  await open(page, OTHER, "zwykly3.xlsx", { password: null });
  ok("zwykły plik: ⌘P jak dotąd należy do przeglądarki", await pressPrint());
  ok("zwykły plik po pliku z hasłem: bez hasła, eksport bez pytania", [(await save(page, "zwykly3.xlsx", { as: true }))[0], await page.evaluate(async () => [swbFilePassword, await swbConfirmPlainCopy()])], [0x50, [null, true]]);
  ok("skaner wycieków widzi zwykły plik (kontrola samego testu)", (await leaks(page, [TEXT])).found.some((x) => x.endsWith("jawny plik")));

  // ── inny plik otwarty w czasie pytania o hasło szkicu ──
  await open(page, OTHER, "zwykly4.xlsx", { password: null, handle: true });
  await save(page, "zwykly4.xlsx"); // pierwszy zapis w miejscu pyta o zgodę na nadpisanie
  ok("plik bez hasła, dwa szybkie zapisy: też zostaje nowsza zmiana", await quickSaves("zwykly4.xlsx", [[60], [61]]), [false, 0, 61, 0]);
  await open(page, LOCKED, "szkic.xlsx");
  await page.evaluate(async () => { T.edit(70); swbDrafts.saveImmediately(); await swbDrafts._flush(); reloadConfirmed = true; });
  await page.reload();
  await page.locator(".draft-card").getByRole("button", { name: "Przywróć" }).click();
  await field(page).waitFor();
  await page.evaluate(async (b) => { await T.open(b, "inny.xlsx"); await opening; T.edit(71); }, b64(OTHER));
  await field(page).fill(PASS);
  await click(page, "Otwórz");
  await page.locator(".app-dialog-unsaved").waitFor({ timeout: 3000 }).catch(() => {});
  const asked = await page.locator(".app-dialog-unsaved").count();
  if (asked) await click(page, "Anuluj");
  ok("„Przywróć” pyta, zanim podmieni plik otwarty w międzyczasie", [asked, (await isOpen(page)).slice(0, 3)], [1, ["inny.xlsx", "jawny", 71]]);

  // ── bez internetu ──
  await page.evaluate(() => setDirtyState(false));
  down = true;
  await page.reload();
  await page.waitForFunction(() => typeof swbDrafts !== "undefined" && document.readyState === "complete");
  ok("bez internetu: plik z hasłem się otwiera", [await open(page, LOCKED, "offline.xlsx"), (await isOpen(page))[1]], [true, TEXT]);
  await page.evaluate(() => T.edit(12));
  ok("bez internetu: zapis z hasłem", await inside(await save(page, "offline.xlsx", { as: true })), ["z hasłem", 12]);

  ok("bez błędów strony", errors, []);
  await browser.close();
  server.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} niezgodności` : `✅ ${LABEL}`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e.message); process.exit(1); });
