// background-resume-playwright.js — powrót z tła na iPhonie i Androidzie (item 130):
//   1. manifest.json: launch_handler focus-existing;
//   2. intro co 12 h (bez mignięcia i bez startu <video>), usunięcie <video> po odegraniu,
//      poprawne działanie po >= 12 h oraz przy zablokowanym localStorage;
//   3. ciche automatyczne wznowienie czystej kopii (arkusz, komórka, przewinięcie, info o kopii,
//      bez banera „Wróć do ...?”) oraz szkicu z niezapisanymi zmianami + tryb Wpisywanie;
//   4. starsza kopia z „ostatnich” NIGDY nie nadpisuje nowszego szkicu;
//   5. świadome „Wróć do plików” (#phBackBtn) NIE wraca samo po restarcie;
//   6. bezpiecznik anty-pętlowy (guard, brak/uszkodzona kopia, plik > 30 MB) — czysty start;
//   7. plik chroniony hasłem NIGDY nie zapisuje migawki sesji ani nie odsłania danych bez hasła;
//   8. zwalnianie bezczynnych workerów na hidden nie psuje formuł, zapisu ani zwykłego powrotu.
//
// Uruchomienie:
//   node scripts/background-resume-playwright.js
//   ENGINE=webkit node scripts/background-resume-playwright.js

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const path = require("path");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const settled = require("./table-settled");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const ENGINE = ENGINE_NAME === "webkit" ? webkit : chromium;
const FILE = path.join(__dirname, "stress-test-workbench.xlsx");
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const results = [];
const check = (name, ok, detail = "") => {
  results.push({ name, ok: !!ok, detail });
  console.log(`${ok ? "ok" : "✗ "} ${name}${!ok && detail ? ` (${detail})` : ""}`);
};

async function run() {
  const errors = [];

  // ── 1. manifest.json: launch_handler auto ──────────────────────────────────
  const manifest = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "manifest.json"), "utf8"));
  const cm = manifest.launch_handler?.client_mode;
  check(
    "1. manifest.json ma launch_handler auto",
    cm === "auto",
    JSON.stringify(manifest.launch_handler)
  );

  const browser = await ENGINE.launch({ headless: true });

  // ── 2. Intro 12 h: brak mignięcia, brak startu wideo, usunięcie <video> ────
  {
    const ctx = await browser.newContext({ viewport: { width: 390, height: 844 }, serviceWorkers: "block" });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(`intro1: ${e.message}`));
    await page.goto(APP_URL, { waitUntil: "domcontentloaded" });
    const firstCovers = await page.evaluate(() => ({
      skip: document.documentElement.getAttribute("data-skip-intro"),
      covered: document.elementFromPoint(195, 400)?.closest("#heroSplash") !== null,
    }));
    await page.waitForFunction(() => !document.getElementById("introVideo") && !document.body.classList.contains("splashing"), null, { timeout: 10000 });
    const afterFirst = await page.evaluate(() => ({
      videoGone: !document.getElementById("introVideo"),
      introAt: Number(localStorage.getItem("swb-intro-at-v1") || 0),
    }));
    check(
      "2a. pierwsze uruchomienie: intro gra, potem usuwa <video> z DOM i zapisuje czas",
      firstCovers.skip !== "1" && firstCovers.covered && afterFirst.videoGone && afterFirst.introAt > 0,
      JSON.stringify({ firstCovers, afterFirst })
    );
    await page.close();

    // Powrót w ciągu 12 h (nowa karta = pusty sessionStorage, jest localStorage swb-intro-at-v1)
    const page2 = await ctx.newPage();
    page2.on("pageerror", (e) => errors.push(`intro2: ${e.message}`));
    let mp4Requests = 0;
    await page2.route("**/*.mp4", (route) => { mp4Requests++; route.continue(); });
    await page2.addInitScript(() => {
      window.__videoPlayCalls = 0;
      const origPlay = HTMLMediaElement.prototype.play;
      HTMLMediaElement.prototype.play = function (...a) {
        window.__videoPlayCalls++;
        return origPlay.apply(this, a);
      };
    });
    await page2.goto(APP_URL, { waitUntil: "domcontentloaded" });
    const skipState = await page2.evaluate(() => ({
      skipAttr: document.documentElement.getAttribute("data-skip-intro"),
      splashDisplay: getComputedStyle(document.getElementById("heroSplash")).display,
      videoGone: !document.getElementById("introVideo"),
      playCalls: window.__videoPlayCalls,
    }));
    check(
      "2b. powrót < 12 h: data-skip-intro wcześnie, bez mignięcia, bez startu i pobrania <video>",
      skipState.skipAttr === "1" && skipState.splashDisplay === "none" && skipState.videoGone && skipState.playCalls === 0 && mp4Requests === 0,
      JSON.stringify({ skipState, mp4Requests })
    );

    await page2.close();

    // Po upływie >= 12 h intro znów gra normalnie i zwalnia <video>
    const page3 = await ctx.newPage();
    page3.on("pageerror", (e) => errors.push(`intro3: ${e.message}`));
    await page3.addInitScript(() => {
      sessionStorage.clear();
      localStorage.removeItem("introPlayed");
      localStorage.setItem("swb-intro-at-v1", String(Date.now() - 13 * 60 * 60 * 1000));
    });
    await page3.goto(APP_URL, { waitUntil: "domcontentloaded" });
    const after12hStart = await page3.evaluate(() => ({
      skip: document.documentElement.getAttribute("data-skip-intro"),
      covered: document.elementFromPoint(195, 400)?.closest("#heroSplash") !== null,
    }));
    await page3.waitForFunction(() => !document.getElementById("introVideo") && !document.body.classList.contains("splashing"), null, { timeout: 10000 });
    check(
      "2c. po >= 12 h: intro znów gra normalnie i usuwa <video> po zakończeniu",
      after12hStart.skip !== "1" && after12hStart.covered,
      JSON.stringify(after12hStart)
    );
    await ctx.close();
  }

  // 2d. Zablokowany localStorage: brak błędów, intro kończy się czysto
  {
    const ctx = await browser.newContext({ viewport: { width: 390, height: 844 }, serviceWorkers: "block" });
    const page = await ctx.newPage();
    const lsErrs = [];
    page.on("pageerror", (e) => lsErrs.push(e.message));
    await page.addInitScript(() => {
      for (const m of ["getItem", "setItem", "removeItem"]) {
        const orig = Storage.prototype[m];
        Storage.prototype[m] = function (...a) {
          if (this === localStorage) throw new DOMException(m, "SecurityError");
          return orig.apply(this, a);
        };
      }
    });
    await page.goto(APP_URL, { waitUntil: "domcontentloaded" });
    await page.waitForFunction(() => !document.body.classList.contains("splashing") && !document.getElementById("introVideo"), null, { timeout: 10000 });
    check("2d. brak localStorage: aplikacja działa normalnie bez błędów", lsErrs.length === 0, lsErrs.join(" | "));
    await ctx.close();
  }

  // ── 3–6. Ciche wznowienie (kopia, szkic + tryb Wpisywanie, priorytet szkicu, Wróć do plików) ─
  {
    const ctx = await browser.newContext({ viewport: { width: 390, height: 844 }, serviceWorkers: "block" });
    await ctx.addInitScript(() => { localStorage.setItem("swb-intro-at-v1", String(Date.now())); });
    const openCleanPage = async () => {
      const p = await ctx.newPage();
      p.on("pageerror", (e) => errors.push(`resume: ${e.message}`));
      await autoAnswerAppDialogs(p);
      await p.goto(APP_URL, { waitUntil: "load" });
      await p.waitForFunction(() => typeof swbSessionResume !== "undefined" && typeof swbRecent !== "undefined");
      return p;
    };

    // 3. Czysty plik: otwórz -> przełącz arkusz -> komórka + przewinięcie -> hidden -> ubij -> ciche wznowienie
    let page = await openCleanPage();
    await page.setInputFiles("#fileInput", FILE);
    await page.waitForFunction(() => !!workbook && currentFileName === "stress-test-workbench.xlsx", null, { timeout: 20000 });
    await page.evaluate(() => openDefaultSheet());
    await settled(page);
    await page.evaluate(async () => { await swbRecent._ready(); });

    const beforeClean = await page.evaluate(async () => {
      const sheets = workbook.SheetNames || [];
      const targetSheet = sheets.length > 1 ? sheets[1] : sheets[0];
      if (targetSheet !== currentSheetName && sheetSelect) {
        sheetSelect.value = targetSheet;
        loadBtn.click();
      }
      return { targetSheet };
    });
    await page.waitForFunction((s) => currentSheetName === s && !!currentDisplayModel && document.body.getAttribute("aria-busy") !== "true", beforeClean.targetSheet, { timeout: 15000 });
    await settled(page);

    const posBefore = await page.evaluate(() => {
      if (typeof sheetEditUi !== "undefined" && sheetEditUi.goToRef) sheetEditUi.goToRef("B15");
      if (tableWrapEl) tableWrapEl.scrollTop = 220;
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      const raw = localStorage.getItem("swb-active-session-v1");
      return { snap: raw ? JSON.parse(raw) : null, scrollTop: tableWrapEl ? Math.round(tableWrapEl.scrollTop) : 0 };
    });
    await page.close({ runBeforeUnload: false });

    page = await openCleanPage();
    await page.waitForFunction(() => !!workbook && currentFileName === "stress-test-workbench.xlsx" && !!currentDisplayModel && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 20000 });
    await settled(page);
    await sleep(300);
    const afterClean = await page.evaluate(() => {
      const a = typeof cfmtActiveCell === "function" ? cfmtActiveCell() : null;
      const toasts = [...document.querySelectorAll(".toast")].map((el) => el.textContent || "");
      return {
        file: currentFileName,
        sheet: currentSheetName,
        ref: a?.ref || "",
        scrollTop: tableWrapEl ? Math.round(tableWrapEl.scrollTop) : 0,
        guardCleared: localStorage.getItem("swb-resume-guard-v1") === null,
        hasResumeAskToast: toasts.some((s) => /Wrócić do miejsca/i.test(s)),
        hasCopyNoticeToast: toasts.some((s) => /Wznowiono kopię/i.test(s)),
      };
    });
    check(
      "3. ciche wznowienie czystej kopii: plik, arkusz, komórka, bez banera „Wróć do…”, z info o kopii",
      afterClean.file === "stress-test-workbench.xlsx"
        && afterClean.sheet === beforeClean.targetSheet
        && afterClean.ref === "B15"
        && afterClean.guardCleared
        && !afterClean.hasResumeAskToast
        && afterClean.hasCopyNoticeToast
        && (posBefore.scrollTop === 0 || afterClean.scrollTop > 0),
      JSON.stringify({ posBefore, afterClean })
    );

    // 4. Szkic z niezapisanymi zmianami + tryb Wpisywanie
    await page.evaluate(async () => {
      const row0 = currentDisplayModel.rows[1].rowIndex0;
      updateSheetCell(row0, 1, parseCellInput("AUTO-SZKIC-1", row0, 1));
      setDirtyState(true);
      await swbEntry.open();
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      await swbDrafts._flush();
    });
    await page.close({ runBeforeUnload: false });

    page = await openCleanPage();
    await page.waitForFunction(() => !!workbook && hasUnsavedChanges && typeof swbEntry !== "undefined" && swbEntry.ui?.open === true, null, { timeout: 20000 });
    await sleep(300);
    const afterDraft = await page.evaluate(() => {
      const hasVal = Object.values(workbook.Sheets[currentSheetName] || {}).some((c) => c && c.v === "AUTO-SZKIC-1");
      return {
        hasVal,
        dirty: hasUnsavedChanges,
        entryOpen: !!(swbEntry && swbEntry.ui && swbEntry.ui.open),
        guardCleared: localStorage.getItem("swb-resume-guard-v1") === null,
      };
    });
    check(
      "4. ciche wznowienie szkicu: niezapisana zmiana + aktywny tryb Wpisywanie bez klikania „Przywróć”",
      afterDraft.hasVal && afterDraft.dirty && afterDraft.entryOpen && afterDraft.guardCleared,
      JSON.stringify(afterDraft)
    );

    // 5. Stary porzucony szkic o tej samej nazwie pliku NIE wypiera nowszej zapisanej wersji
    await page.evaluate(async () => {
      swbEntry.close();
      // Zostaw w IndexedDB stary porzucony szkic o tej samej nazwie co otwarty plik
      await new Promise((resolve, reject) => {
        const req = indexedDB.open("swb-drafts", 1);
        req.onsuccess = () => {
          const d = req.result;
          const tr = d.transaction(["drafts", "bytes"], "readwrite");
          tr.objectStore("drafts").put({
            id: "s-stary-porzucony",
            fileName: "stress-test-workbench.xlsx",
            savedAt: Date.now() - 3600 * 1000,
            data: { edits: { [currentSheetName]: { B3: { t: "s", v: "STARY-PORZUCONY-SZKIC" } } }, sheet: currentSheetName, changes: 1 },
          });
          tr.objectStore("bytes").put(originalFileBytes, "s-stary-porzucony");
          tr.oncomplete = () => { d.close(); resolve(); };
          tr.onerror = () => reject(tr.error);
        };
        req.onerror = () => reject(req.error);
      });
      // Bieżący plik jest czysty (zapisany) -> migawka ma source: "recent" i pusty draftId
      pendingEdits = {};
      setDirtyState(false);
      await swbDrafts._flush();
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
    });
    await page.close({ runBeforeUnload: false });

    page = await openCleanPage();
    await page.waitForFunction((s) => !!workbook && currentSheetName === s && !!currentDisplayModel && document.body.getAttribute("aria-busy") !== "true", beforeClean.targetSheet, { timeout: 20000 });
    const noStaleOverride = await page.evaluate(() => ({
      dirty: hasUnsavedChanges,
      hasOld: Object.values(workbook.Sheets[currentSheetName] || {}).some((c) => c && c.v === "STARY-PORZUCONY-SZKIC"),
    }));
    check(
      "5. stary porzucony szkic o tej samej nazwie NIE wypiera nowszej czystej wersji",
      !noStaleOverride.dirty && !noStaleOverride.hasOld,
      JSON.stringify(noStaleOverride)
    );
    // Posprzątaj ręcznie wstawiony porzucony szkic przed dalszymi krokami
    await page.evaluate(() => new Promise((resolve) => {
      const req = indexedDB.open("swb-drafts", 1);
      req.onsuccess = () => {
        const d = req.result;
        const tr = d.transaction(["drafts", "bytes"], "readwrite");
        tr.objectStore("drafts").delete("s-stary-porzucony");
        tr.objectStore("bytes").delete("s-stary-porzucony");
        tr.oncomplete = () => { d.close(); resolve(); };
      };
      req.onerror = () => resolve();
    }));

    // 6. Świadome „Wróć do plików” (#phBackBtn) czyści znacznik sesji i NIE wznawia po restarcie
    await page.evaluate(() => { pendingEdits = {}; setDirtyState(false); });
    await sleep(200);
    await Promise.all([
      page.waitForNavigation({ waitUntil: "load" }),
      page.click("#phBackBtn"),
    ]);
    await sleep(700);
    const afterBack = await page.evaluate(() => ({
      hasWorkbook: !!workbook,
      activeKey: localStorage.getItem("swb-active-session-v1"),
    }));
    check(
      "6. świadome „Wróć do plików” nie wraca samo do pliku po przeładowaniu",
      !afterBack.hasWorkbook && afterBack.activeKey === null,
      JSON.stringify(afterBack)
    );

    // 7a. Bezpiecznik anty-pętlowy: zastany guard → czysty start, oba klucze skasowane
    await page.evaluate(() => {
      localStorage.setItem("swb-active-session-v1", JSON.stringify({ v: 1, at: Date.now(), source: "recent", recentId: "r-fake", fileName: "stress-test-workbench.xlsx", fileSize: 1000 }));
      localStorage.setItem("swb-resume-guard-v1", JSON.stringify({ at: Date.now(), source: "recent" }));
    });
    await page.reload({ waitUntil: "load" });
    await sleep(600);
    const afterGuard = await page.evaluate(() => ({
      hasWorkbook: !!workbook,
      guard: localStorage.getItem("swb-resume-guard-v1"),
      active: localStorage.getItem("swb-active-session-v1"),
    }));
    check(
      "7a. bezpiecznik anty-pętlowy po przerwaniu: czysty fallback na ekran startowy",
      !afterGuard.hasWorkbook && afterGuard.guard === null && afterGuard.active === null,
      JSON.stringify(afterGuard)
    );

    // 7b. Plik ponad limit (> 30 MB): pomijany czysto bez pętli
    await page.evaluate(() => {
      localStorage.setItem("swb-active-session-v1", JSON.stringify({ v: 1, at: Date.now(), source: "recent", recentId: "r-big", fileName: "duzy.xlsx", fileSize: 35 * 1024 * 1024 }));
    });
    await page.reload({ waitUntil: "load" });
    await sleep(600);
    const afterBig = await page.evaluate(() => ({
      hasWorkbook: !!workbook,
      active: localStorage.getItem("swb-active-session-v1"),
    }));
    check(
      "7b. plik ponad 30 MB: brak pętli, czysty fallback na ekran startowy",
      !afterBig.hasWorkbook && afterBig.active === null,
      JSON.stringify(afterBig)
    );

    // 7c. Uszkodzona / brakująca kopia w IndexedDB: czysty fallback, bez pętli
    await page.evaluate(() => {
      localStorage.setItem("swb-active-session-v1", JSON.stringify({ v: 1, at: Date.now(), source: "recent", recentId: "r-missing-999", fileName: "brak.xlsx", fileSize: 1000 }));
    });
    await page.reload({ waitUntil: "load" });
    await sleep(600);
    const afterMissing = await page.evaluate(() => ({
      hasWorkbook: !!workbook,
      guard: localStorage.getItem("swb-resume-guard-v1"),
      active: localStorage.getItem("swb-active-session-v1"),
    }));
    check(
      "7c. brakująca kopia w IndexedDB: czysty fallback na ekran startowy",
      !afterMissing.hasWorkbook && afterMissing.guard === null && afterMissing.active === null,
      JSON.stringify(afterMissing)
    );

    // 7d. Limit 30 MB także dla szkicu (source: "draft")
    await page.evaluate(() => {
      localStorage.setItem("swb-active-session-v1", JSON.stringify({ v: 1, at: Date.now(), source: "draft", draftId: "s-big", fileName: "duzy-szkic.xlsx", fileSize: 35 * 1024 * 1024 }));
    });
    await page.reload({ waitUntil: "load" });
    await sleep(600);
    const afterBigDraft = await page.evaluate(() => ({
      hasWorkbook: !!workbook,
      active: localStorage.getItem("swb-active-session-v1"),
    }));
    check(
      "7d. szkic ponad 30 MB: pomija ciche wznowienie, czysty fallback na ekran startowy",
      !afterBigDraft.hasWorkbook && afterBigDraft.active === null,
      JSON.stringify(afterBigDraft)
    );

    // 7e. Otwarcie przykładu po zwykłym pliku czyści migawkę (brak nieaktualnego recentId)
    await page.setInputFiles("#fileInput", FILE);
    await page.waitForFunction(() => !!workbook && currentFileName === "stress-test-workbench.xlsx", null, { timeout: 20000 });
    await page.evaluate(async () => { await swbRecent._ready(); });
    await page.evaluate(() => loadSampleFile());
    await page.waitForFunction(() => !!workbook && currentFileName !== "stress-test-workbench.xlsx", null, { timeout: 20000 });
    await sleep(250);
    const afterSample = await page.evaluate(() => localStorage.getItem("swb-active-session-v1"));
    check(
      "7e. otwarcie przykładu po zwykłym pliku czyści migawkę aktywnej sesji",
      afterSample === null,
      String(afterSample)
    );

    // 7f. Ręczne otwarcie Nowego zeszytu w trakcie auto-wznowienia ZAWSZE wygrywa (generacja userOpenGen)
    await page.evaluate(() => { fileInput.value = ""; });
    await page.setInputFiles("#fileInput", FILE);
    await page.waitForFunction(() => !!workbook && currentFileName === "stress-test-workbench.xlsx", null, { timeout: 20000 });
    await page.evaluate(async () => { await swbRecent._ready(); swbSessionResume.saveNow(true); });
    await page.close({ runBeforeUnload: false });
    page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(`race: ${e.message}`));
    await autoAnswerAppDialogs(page);
    await page.goto(APP_URL, { waitUntil: "domcontentloaded" });
    await page.waitForSelector("#emptyNewBtn", { timeout: 10000 });
    await page.click("#emptyNewBtn");
    await page.waitForFunction(() => !!workbook && /^Zeszyt/.test(currentFileName), null, { timeout: 15000 });
    await sleep(1200);
    const winner = await page.evaluate(() => currentFileName);
    check(
      "7f. ręczne otwarcie Nowego zeszytu podczas auto-wznowienia zawsze wygrywa",
      /^Zeszyt/.test(winner),
      winner
    );

    await ctx.close();
  }

  // ── 8. Plik z hasłem: NIGDY nie zapisuje migawki ani nie otwiera bez hasła ─
  {
    const ctx = await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: "block" });
    await ctx.addInitScript(() => { localStorage.setItem("swb-intro-at-v1", String(Date.now())); });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(`pass: ${e.message}`));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.setInputFiles("#fileInput", FILE);
    await page.waitForFunction(() => !!workbook, null, { timeout: 20000 });
    await page.evaluate(() => openDefaultSheet());
    await settled(page);

    const passState = await page.evaluate(() => {
      swbFilePassword = "tajne-haslo-test";
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      return {
        active: localStorage.getItem("swb-active-session-v1"),
        allLS: JSON.stringify(localStorage),
      };
    });
    check(
      "8. plik z hasłem: brak migawki aktywnej sesji i brak wycieku hasła w localStorage",
      passState.active === null && !passState.allLS.includes("tajne-haslo-test"),
      JSON.stringify({ active: passState.active })
    );
    await ctx.close();
  }

  // ── 9. Zwalnianie bezczynnych workerów na hidden + zwykły powrót z tła ─────
  {
    const ctx = await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: "block" });
    await ctx.addInitScript(() => { localStorage.setItem("swb-intro-at-v1", String(Date.now())); });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(`workers: ${e.message}`));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.setInputFiles("#fileInput", FILE);
    await page.waitForFunction(() => !!workbook, null, { timeout: 20000 });
    await page.evaluate(() => openDefaultSheet());
    await settled(page);

    // Upewnij się, że czytnik XLSX był użyty, dodaj formułę i przelicz, potem zejdź w tło
    const workerFlow = await page.evaluate(async () => {
      const row = currentDisplayModel.rows[1];
      const row0 = row.rowIndex0;
      const colIdx = 1;
      const ref = XLSX.utils.encode_cell({ r: row0, c: currentStartCol + colIdx });
      // Formuła wymagająca WASM (nie z 149 funkcji JS): np. ARABIC("XIV") = 14
      swbFormulaCommit(row, colIdx, '=ARABIC("XIV")', { silent: true });
      await swbFormulaWhenIdle(8000);
      const valBefore = workbook.Sheets[currentSheetName][ref]?.v;
      const activeBefore = {
        xlsx: !!window.SWB_XLSX_WASM?._hasReadWorker?.(),
        formula: !!swbFormulaBackendStats().active,
      };

      // Zejście w tło (hidden) — zwalnia bezczynne workery
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      const activeHidden = {
        xlsx: !!window.SWB_XLSX_WASM?._hasReadWorker?.(),
        formula: !!swbFormulaBackendStats().active,
      };

      // Zwykły powrót z tła (bez ubicia procesu)
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "visible" });
      document.dispatchEvent(new Event("visibilitychange"));

      // Kolejna edycja formuły WASM + zbudowanie pliku do zapisu
      swbFormulaCommit(row, colIdx, '=ARABIC("XXV")', { silent: true });
      await swbFormulaWhenIdle(8000);
      const valAfter = workbook.Sheets[currentSheetName][ref]?.v;
      const out = await buildPatchedXlsx(originalFileBytes, pendingEdits, buildSheetFormulaMaps());
      return {
        valBefore,
        valAfter,
        activeBefore,
        activeHidden,
        savedSize: out?.byteLength || 0,
      };
    });

    check(
      "9. zwalnianie bezczynnych workerów na hidden: workery zwalniane, a po powrocie formuły i zapis działają",
      workerFlow.valBefore === 14
        && !workerFlow.activeHidden.xlsx
        && !workerFlow.activeHidden.formula
        && workerFlow.valAfter === 25
        && workerFlow.savedSize > 0,
      JSON.stringify(workerFlow)
    );

    // 9b. LocalAI.releaseIdle() nie przerywa aktywnego generowania Chrome i cicho budzi się po uśpieniu
    const aiFlow = await page.evaluate(async () => {
      if (typeof LocalAI === "undefined") return { skip: true };
      let created = 0;
      let finishChunk;
      window.LanguageModel = {
        availability: async () => "available",
        create: async () => {
          created++;
          return {
            promptStreaming: async function* () {
              yield '{"ok":';
              await new Promise((r) => { finishChunk = r; });
              yield 'true}';
            },
            destroy: () => {},
          };
        },
      };
      await LocalAI.probe();
      // Uruchom ścieżkę Chrome przez okno lub bezpośrednio: wywołaj generate po otwarciu sesji
      localStorage.setItem("localAi.prefs.v1", JSON.stringify({ choice: "chrome" }));
      // Symulujemy gotowy stan przez start: użyjemy przycisku lub bezpośredniego wywołania przez mock
      // Najprościej otworzyć ustawienia i kliknąć Start (bez pobierania — Chrome mock)
      const pOpen = LocalAI.openSettings();
      await pOpen;
      const startBtn = document.querySelector(".lai-dialog .lai-btn.is-primary");
      if (startBtn) startBtn.click();
      await new Promise((r) => setTimeout(r, 150));
      document.querySelector(".lai-dialog")?.close?.();
      const readyBefore = LocalAI.isReady();
      // Start generowania + releaseIdle w trakcie -> musi zwrócić false!
      const genP = LocalAI.json({ user: "test" });
      await new Promise((r) => setTimeout(r, 50));
      const releasedDuring = LocalAI.releaseIdle();
      finishChunk();
      const genRes = await genP;
      // Teraz bezczynny -> releaseIdle usypia, ale isReady() i ensure() nadal zwracają true (bez okna zgody!)
      const releasedIdle = LocalAI.releaseIdle();
      const readyAfterSleep = LocalAI.isReady();
      const ensuredWithoutDialog = await LocalAI.ensure();
      const dialogOpen = !!document.querySelector(".lai-dialog[open]");
      delete window.LanguageModel;
      return { readyBefore, releasedDuring, okVal: genRes?.value?.ok === true, releasedIdle, readyAfterSleep, ensuredWithoutDialog, dialogOpen, created };
    });
    check(
      "9b. LocalAI.releaseIdle: nie przerywa aktywnego Chrome generate/json, a po uśpieniu ensure() działa bez okna zgody",
      aiFlow.readyBefore && !aiFlow.releasedDuring && aiFlow.okVal && aiFlow.releasedIdle && aiFlow.readyAfterSleep && aiFlow.ensuredWithoutDialog && !aiFlow.dialogOpen,
      JSON.stringify(aiFlow)
    );
    await ctx.close();
  }

  check("10. zero błędów JS na stronie", errors.length === 0, errors.slice(0, 3).join(" | "));

  await browser.close();
  const bad = results.filter((r) => !r.ok).length;
  console.log(bad ? `\n✗ background-resume [${ENGINE_NAME}]: ${bad} z ${results.length} nie przeszło` : `\n✅ background-resume [${ENGINE_NAME}]: ${results.length}/${results.length}`);
  process.exit(bad ? 1 : 0);
}

run().catch((e) => { console.error(`✗ background-resume [${ENGINE_NAME}]:`, e); process.exit(1); });
