// nf-and-syntax-hint-playwright.js — NumberFlow w głównych licznikach + podpowiedź składni przy edycji istniejącej formuły.
//
// Sprawdza:
//   1. <number-flow> działa w pasku statystyk (#cellStatsBar) i w oknie „Wyjaśnij formułę”,
//      zachowuje 100% wierne textContent, reużywa węzły przy zmianie zaznaczenia/wartości,
//      NIE trafia do komórek siatki (#dataTable td) i respektuje prefers-reduced-motion.
//   2. Kliknięcie i przesuwanie kursora w środku już wpisanej formuły (#formulaInput)
//      od razu pokazuje dymek składni z podświetlonym aktywnym argumentem (w tym zagnieżdżenia
//      =JEŻELI(SUMA(B2:B4)>10;"Tak";"Nie"), nazwy PL i EN), a Escape/blur/zwykły tekst go chowa.
//   3. Na telefonie 390×844 (MOBILE=1) dymek składni nie wystaje poza ekran ani nie zasłania pola formuły.

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const fs = require("fs");
const os = require("os");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE === "webkit" ? webkit : chromium;
const MOBILE = process.env.MOBILE === "1";
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));

async function run() {
  const browser = await ENGINE.launch({ headless: true });
  const viewport = MOBILE ? { width: 390, height: 844 } : { width: 1360, height: 900 };
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport,
    hasTouch: MOBILE,
    isMobile: MOBILE,
  });
  await context.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-lang", "pl");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(`pageerror: ${e.message}`));
  page.on("console", (m) => { if (m.type() === "error") errors.push(`console: ${m.text()}`); });
  const failures = [];
  const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "nf-syntax-"));

  try {
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
    await page.waitForFunction(() => typeof XLSX !== "undefined" && typeof FormulaEngine !== "undefined" && typeof SwbNumberFlow !== "undefined");

    // Zbuduj lekki skoroszyt z liczbami (w tym dwie kolumny o tej samej nazwie „Kwota”) i gotową zagnieżdżoną formułą
    const fixtureB64 = await page.evaluate(() => {
      const ws = XLSX.utils.aoa_to_sheet([
        ["Produkt", "Kwota", "Kwota", "Status", "Wynik"],
        ["A", 1250.5, 2, null, null],
        ["B", 3400.25, 5, null, null],
        ["C", 850, 3, null, null],
        ["D", 2100.75, 4, null, null],
      ]);
      ws.D2 = { t: "s", f: 'IF(SUM(B2:B4)>10,"Tak","Nie")', v: "Tak" };
      ws.E2 = { t: "n", f: "SUM(B2:B5)", v: 7601.5 };
      ws["!ref"] = "A1:E5";
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Dane");
      const u8 = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      let s = "";
      const b = new Uint8Array(u8);
      for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
      return btoa(s);
    });
    const fixture = path.join(tmp, "nf-syntax.xlsx");
    fs.writeFileSync(fixture, Buffer.from(fixtureB64, "base64"));

    await page.setInputFiles("#fileInput", fixture);
    await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 0, null, { timeout: 15000 });
    await sleep(150);
    await page.evaluate(() => {
      sheetSelect.value = "Dane";
      loadBtn.click();
    });
    await page.waitForFunction(() => currentSheetName === "Dane" && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 15000 });
    await sleep(300);
    await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });

    // Na telefonie domyślnie pasek sum jest zwinięty pod przyciskiem Σ — otwórz go do weryfikacji
    if (MOBILE) {
      const toggle = await page.$("#statsToggle");
      if (toggle && await toggle.isVisible()) {
        await toggle.click();
        await sleep(150);
      }
    }

    // ── 1. NumberFlow: brak w komórkach siatki, obecny w pasku statystyk ────
    const gridNfCount = await page.evaluate(() => document.querySelectorAll("#dataTable number-flow").length);
    ok("1. komórki tabeli NIE używają <number-flow>", gridNfCount === 0, gridNfCount);

    // Regresja: dwie kolumny liczbowe o tej samej nazwie („Kwota”) dostają osobne klucze po colIdx i obie się aktualizują
    const dupTotals = await page.evaluate(() => {
      const profiles = currentColumnProfiles;
      const p1 = profiles.find((p) => p.colIdx === 1);
      const p2 = profiles.find((p) => p.colIdx === 2);
      const origHeader = p2 ? p2.header : "";
      if (p1 && p2) p2.header = p1.header; // wymuś identyczne nazwy nagłówków w profilach
      updateCellStats();
      const first = [...document.querySelectorAll("#cellStatsBar .cell-stat")]
        .filter((c) => c.querySelector(".cell-stat-label")?.textContent === "Σ Kwota")
        .map((c) => ({ key: c.dataset.statKey || "", val: (c.querySelector(".cell-stat-value")?.textContent || "").replace(/\s/g, "") }));
      if (p2) p2.sum = 24;
      updateCellStats();
      const second = [...document.querySelectorAll("#cellStatsBar .cell-stat")]
        .filter((c) => c.querySelector(".cell-stat-label")?.textContent === "Σ Kwota")
        .map((c) => ({ key: c.dataset.statKey || "", val: (c.querySelector(".cell-stat-value")?.textContent || "").replace(/\s/g, "") }));
      if (p2) { p2.header = origHeader; p2.sum = 14; }
      updateCellStats();
      return { first, second };
    });
    ok("1. dwie kolumny o tej samej nazwie „Kwota” dają 2 osobne chipy z unikalnym kluczem", dupTotals.first.length === 2 && dupTotals.first[0].key !== dupTotals.first[1].key && dupTotals.first[0].val === "7601,5" && dupTotals.first[1].val === "14", dupTotals);
    ok("1. po aktualizacji 2. kolumny „Kwota” oba chipy zostają w DOM i 2. ma nową sumę (24)", dupTotals.second.length === 2 && dupTotals.second[0].val === "7601,5" && dupTotals.second[1].val === "24", dupTotals);

    // Zaznacz zakres B2:B4 (1250,5 + 3400,25 + 850 = 5500,75)
    await page.evaluate(() => {
      setFocusedCell("wide:1", 1, { scroll: true });
      setSelectedCell("wide:3", 1, { scroll: false });
    });
    await sleep(150);

    const stats1 = await page.evaluate(() => {
      const bar = document.getElementById("cellStatsBar");
      if (!bar) return null;
      const sumChip = bar.querySelector('[data-stat-key="sum"] .cell-stat-value');
      const avgChip = bar.querySelector('[data-stat-key="avg"] .cell-stat-value');
      const rangeChip = bar.querySelector('[data-stat-key="range"] .cell-stat-value');
      const sumNf = sumChip?.querySelector("number-flow") || null;
      if (sumNf) sumNf.dataset.testToken = "keep-me";
      return {
        visible: !bar.classList.contains("hidden"),
        hasSumNf: !!sumNf,
        hasAvgNf: !!avgChip?.querySelector("number-flow"),
        rangeHasNf: !!rangeChip?.querySelector("number-flow"),
        sumText: sumChip?.textContent || "",
        rangeText: rangeChip?.textContent || "",
      };
    });
    ok("1. pasek statystyk widoczny z <number-flow> w Suma/Średnia", stats1 && stats1.visible && stats1.hasSumNf && stats1.hasAvgNf, stats1);
    ok("1. Zakres (3×1) zostaje zwykłym tekstem bez <number-flow>", stats1 && !stats1.rangeHasNf && stats1.rangeText === "3×1", stats1);
    ok("1. verbatim textContent dla sumy B2:B4 (5500,75)", stats1 && stats1.sumText.replace(/\s/g, "") === "5500,75", stats1);

    // Rozszerz zaznaczenie do B2:B5 (suma = 7601,5) — ten sam węzeł <number-flow> ma zostać w DOM!
    await page.evaluate(() => {
      setSelectedCell("wide:4", 1, { scroll: false });
    });
    await sleep(120);
    const stats2 = await page.evaluate(() => {
      const sumChip = document.querySelector('#cellStatsBar [data-stat-key="sum"] .cell-stat-value');
      const sumNf = sumChip?.querySelector("number-flow");
      return {
        reusedNode: sumNf?.dataset?.testToken === "keep-me",
        sumText: sumChip?.textContent || "",
      };
    });
    ok("1. zmiana zaznaczenia reużywa <number-flow> w miejscu (płynna animacja)", stats2.reusedNode, stats2);
    ok("1. verbatim textContent po rozszerzeniu (7601,5)", stats2.sumText.replace(/\s/g, "") === "7601,5", stats2);

    // Sprawdź „Wyjaśnij formułę” dla E2 (=SUMA(B2:B5) = 7601,5)
    if (!MOBILE) {
      await page.evaluate(() => {
        swbOpenFormulaExplain({ formula: "=SUMA(B2:B5)", sheet: "Dane", r: 1, c: 4 });
      });
      await sleep(120);
      const explainInfo = await page.evaluate(() => {
        const res = document.querySelector(".fx-explain-dialog .fx-explain-result");
        return {
          text: res?.textContent || "",
          hasNf: !!res?.querySelector("number-flow"),
        };
      });
      ok("1. Wyjaśnij formułę używa <number-flow> z verbatim textContent", explainInfo.hasNf && explainInfo.text.includes("7601,5"), explainInfo);
      await page.evaluate(() => document.querySelector(".fx-explain-dialog")?.close());
      await sleep(80);
    }

    // ── 2. Podpowiedź składni przy kliknięciu i ruchu kursora w istniejącej formule ──
    await page.evaluate(() => {
      setFocusedCell("wide:1", 3, { scroll: true }); // D2 = =JEŻELI(SUMA(B2:B4)>10;"Tak";"Nie")
    });
    await sleep(150);

    const fxVal = await page.evaluate(() => document.getElementById("formulaInput")?.value || "");
    ok("2. pasek formuły ma istniejącą formułę D2", fxVal.startsWith("=") && fxVal.includes("SUMA("), fxVal);

    // Kliknij/ustaw kursor w środku SUMA(B2:B4) bez wpisywania czegokolwiek
    if (MOBILE) {
      // Na telefonie pasek formuły (#editBars) wysuwa się przy rozpoczęciu edycji komórki
      await page.evaluate(() => { openCellEditor(findCellElement(focusedCellState)); });
      await sleep(150);
    }
    await page.click("#formulaInput");
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      const idx = inp.value.indexOf("B2:B4") + 2;
      inp.focus();
      inp.setSelectionRange(idx, idx);
      inp.dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));
      inp.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    });
    await sleep(120);

    const hintSum = await page.evaluate(() => {
      const box = document.querySelector(".fx-suggest");
      const hint = box?.querySelector(".fx-suggest-hint");
      const act = hint?.querySelector(".fx-hint-arg.is-active");
      const boxR = box ? box.getBoundingClientRect() : null;
      const inpR = document.getElementById("formulaInput")?.getBoundingClientRect() || null;
      return {
        visible: !!box && !box.hidden,
        fn: hint?.dataset?.fn || "",
        argIdx: hint?.dataset?.argIndex || "",
        activeText: act?.textContent || "",
        hintText: hint?.textContent || "",
        boxLeft: boxR ? Math.round(boxR.left) : -1,
        boxRight: boxR ? Math.round(boxR.right) : -1,
        boxTop: boxR ? Math.round(boxR.top) : -1,
        inpBottom: inpR ? Math.round(inpR.bottom) : -1,
        vw: window.innerWidth,
      };
    });
    ok("2. klik w środku SUMA(B2:B4) pokazuje dymek składni SUM + aktywny arg", hintSum.visible && hintSum.fn === "SUM" && hintSum.argIdx === "0" && hintSum.activeText === "liczba1", hintSum);
    ok("2. dymek składni mieści się w szerokości ekranu", hintSum.boxLeft >= 0 && hintSum.boxRight <= hintSum.vw + 1, hintSum);
    if (MOBILE) {
      ok("2. mobile 390px: dymek nie zasłania paska formuły", hintSum.boxTop >= hintSum.inpBottom - 1, hintSum);
    }

    // Przesuń kursor strzałką w prawo do 2. argumentu JEŻELI ("Tak")
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      const idx = inp.value.indexOf("Tak") + 1;
      inp.setSelectionRange(idx, idx);
    });
    await page.keyboard.press("ArrowRight");
    await sleep(100);

    const hintIf2 = await page.evaluate(() => {
      const hint = document.querySelector(".fx-suggest:not([hidden]) .fx-suggest-hint");
      return {
        fn: hint?.dataset?.fn || "",
        argIdx: hint?.dataset?.argIndex || "",
        activeText: hint?.querySelector(".fx-hint-arg.is-active")?.textContent || "",
      };
    });
    ok("2. kursor wewnątrz \"Tak\" pokazuje IF + 2. argument ([jeśli_prawda])", hintIf2.fn === "IF" && hintIf2.argIdx === "1" && hintIf2.activeText.includes("jeśli_prawda"), hintIf2);

    // Przesuń kursor do 3. argumentu JEŻELI ("Nie")
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      const idx = inp.value.indexOf("Nie") + 1;
      inp.setSelectionRange(idx, idx);
    });
    await page.keyboard.press("ArrowRight");
    await sleep(100);

    const hintIf3 = await page.evaluate(() => {
      const hint = document.querySelector(".fx-suggest:not([hidden]) .fx-suggest-hint");
      return {
        fn: hint?.dataset?.fn || "",
        argIdx: hint?.dataset?.argIndex || "",
        activeText: hint?.querySelector(".fx-hint-arg.is-active")?.textContent || "",
      };
    });
    ok("2. kursor wewnątrz \"Nie\" pokazuje IF + 3. argument ([jeśli_fałsz])", hintIf3.fn === "IF" && hintIf3.argIdx === "2" && hintIf3.activeText.includes("jeśli_fałsz"), hintIf3);

    // Escape przy samym dymku składni chowa dymek I przepuszcza anulowanie edycji jednym naciśnięciem
    await page.keyboard.press("Escape");
    await sleep(100);
    const afterEsc = await page.evaluate(() => ({
      hidden: !!document.querySelector(".fx-suggest")?.hidden,
      stillFocused: document.activeElement === document.getElementById("formulaInput"),
    }));
    ok("2. Escape chowa dymek składni i nie blokuje anulowania edycji", afterEsc.hidden && !afterEsc.stillFocused, afterEsc);

    // Ponowne kliknięcie w środek formuły otwiera dymek, a blur go zamyka
    if (MOBILE) {
      await page.evaluate(() => { openCellEditor(findCellElement(focusedCellState)); });
      await sleep(120);
    }
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      const idx = inp.value.indexOf("B2:B4") + 1;
      inp.focus();
      inp.setSelectionRange(idx, idx);
      inp.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    });
    await sleep(80);
    const reopened = await page.evaluate(() => !document.querySelector(".fx-suggest")?.hidden);
    ok("2. klik po Escape znów otwiera dymek", reopened, reopened);

    await page.evaluate(() => document.getElementById("formulaInput")?.blur());
    await sleep(80);
    const hiddenAfterBlur = await page.evaluate(() => !!document.querySelector(".fx-suggest")?.hidden);
    ok("2. blur chowa dymek składni", hiddenAfterBlur, hiddenAfterBlur);

    // Angielska nazwa funkcji (z puli ~498 funkcji, np. XIRR) też działa w istniejącej formule
    if (MOBILE) {
      await page.evaluate(() => { openCellEditor(findCellElement(focusedCellState)); });
      await sleep(120);
    }
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      inp.focus();
      inp.value = "=XIRR(B2:B5;C2:C5)";
      const idx = inp.value.indexOf("C2:C5") + 1;
      inp.setSelectionRange(idx, idx);
      inp.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    });
    await sleep(100);
    const hintXirr = await page.evaluate(() => {
      const hint = document.querySelector(".fx-suggest:not([hidden]) .fx-suggest-hint");
      return { fn: hint?.dataset?.fn || "", argIdx: hint?.dataset?.argIndex || "", activeText: hint?.querySelector(".fx-hint-arg.is-active")?.textContent || "" };
    });
    ok("2. angielska funkcja XIRR pokazuje składnię + 2. arg (daty)", hintXirr.fn === "XIRR" && hintXirr.argIdx === "1" && hintXirr.activeText === "daty", hintXirr);

    // Nazwa arkusza w apostrofach ze znakami „(” i „;” (np. 'Dane (2);1'!A1) nie przesuwa indeksu argumentu
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      inp.focus();
      inp.value = "=JEŻELI('Dane (2);1'!A1>0;\"Tak\";\"Nie\")";
      const idx = inp.value.indexOf("Tak") + 1;
      inp.setSelectionRange(idx, idx);
      inp.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    });
    await sleep(100);
    const hintQuotedSheet = await page.evaluate(() => {
      const hint = document.querySelector(".fx-suggest:not([hidden]) .fx-suggest-hint");
      return { fn: hint?.dataset?.fn || "", argIdx: hint?.dataset?.argIndex || "", activeText: hint?.querySelector(".fx-hint-arg.is-active")?.textContent || "" };
    });
    ok("2. nazwa arkusza w apostrofach ('Dane (2);1'!A1) nie przesuwa aktywnego argumentu", hintQuotedSheet.fn === "IF" && hintQuotedSheet.argIdx === "1" && hintQuotedSheet.activeText.includes("jeśli_prawda"), hintQuotedSheet);

    // Zwykły tekst bez „=” chowa dymek
    await page.evaluate(() => {
      const inp = /** @type {HTMLInputElement} */ (document.getElementById("formulaInput"));
      inp.value = "Zwykły tekst";
      inp.setSelectionRange(3, 3);
      inp.dispatchEvent(new Event("input", { bubbles: true }));
    });
    await sleep(80);
    const hiddenPlain = await page.evaluate(() => !!document.querySelector(".fx-suggest")?.hidden);
    ok("2. zwykły tekst bez = chowa dymek", hiddenPlain, hiddenPlain);

    // „Wyjaśnij formułę”: tekst warunku z nową linią w środku (Alt+Enter) nie wywraca okna
    const twoLines = await page.evaluate(() => { try { return swbExplainFormula('=COUNTIF(A:A,"<>Jan\nNowak")').sentence; } catch (e) { return `błąd: ${e.message}`; } });
    ok("2. warunek z nową linią w środku też się wyjaśnia", /„Jan\nNowak”/.test(twoLines), twoLines);

    // ── 3. prefers-reduced-motion: reduce ──────────────────────────────────
    await page.emulateMedia({ reducedMotion: "reduce" });
    await page.evaluate(() => {
      setFocusedCell("wide:1", 1, { scroll: false });
      setSelectedCell("wide:2", 1, { scroll: false });
    });
    await sleep(100);
    const reducedCheck = await page.evaluate(() => {
      const sumChip = document.querySelector('#cellStatsBar [data-stat-key="sum"] .cell-stat-value');
      const nf = /** @type {any} */ (sumChip?.querySelector("number-flow"));
      return {
        text: sumChip?.textContent || "",
        canAnimate: nf ? nf._canAnimate() : null,
        animating: nf ? nf._animating : null,
      };
    });
    ok("3. prefers-reduced-motion wyłącza animację i zachowuje tekst (4650,75)", reducedCheck.canAnimate === false && reducedCheck.animating === false && reducedCheck.text.replace(/\s/g, "") === "4650,75", reducedCheck);

    ok("0 błędów konsoli i pageerror", errors.length === 0, errors);
  } finally {
    await browser.close();
    fs.rmSync(tmp, { recursive: true, force: true });
  }

  const tag = `${process.env.ENGINE || "chromium"}${MOBILE ? ":390px" : ""}`;
  if (failures.length) {
    console.error(`❌ nf-and-syntax-hint (${tag}):\n  - ${failures.join("\n  - ")}`);
    process.exit(1);
  }
  console.log(`✅ nf-and-syntax-hint (${tag}) — wszystkie sprawdzenia przeszły`);
}

run().catch((e) => { console.error(e); process.exit(1); });
