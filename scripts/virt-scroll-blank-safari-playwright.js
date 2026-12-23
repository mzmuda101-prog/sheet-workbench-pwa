// virt-scroll-blank-safari-playwright.js — regresja: brak białej/pustej siatki (.vr-spacer)
// i blokady głównego wątku podczas szybkiego przewijania 563-wierszowego, 33-kolumnowego arkusza
// w WebKit (Safari) i Chromium przy powiększeniu 100% i 110%.
//
// Odtwarza błąd z nagrania 2026-12-21:
//   1. `fixedHeightOf` w virt-rows.js nie mnożyło wysokości wierszy z Excela przez zoom (110%),
//      rozjeżdżając `st.prefix` o ~10% (>1000 px na 563 wierszach),
//   2. `place()` wywoływało synchroniczne `measure()` PRZED `setSpacer()` (podwójny pełny layout
//      tabeli w WebKit) oraz rosło do >200 wierszy × 33 kol. (VIRT_MAX_AHEAD = 4 bez limitu komórek),
//   3. `cell-spill.js` wołało `getComputedStyle(td)` setki razy (900+) w pętli z mutacją klas
//      przy każdym kroku przewijania na wąskich kolumnach dat,
//   4. `swbFormulaRecalcUncached()` w formula-calc.js (regresja PR #51) odpalało cały snapshot
//      i Workera IronCalc WASM dla całego wieloarkuszowego skoroszytu nawet gdy niepoliczona
//      komórka używała wyłącznie funkcji JS (powodując przebudowę tabeli w trakcie przewijania).

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const fs = require("fs");
const os = require("os");
const XLSX = require(path.join(__dirname, "..", "lib/xlsx.full.min.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const ENGINE = ENGINE_NAME === "webkit" ? webkit : chromium;

function makeFixture() {
  const wb = XLSX.utils.book_new();
  const rows = 563;

  // Arkusz 1: Dashboard z 1 zapisaną (cached) formułą IronCalc (LET) + 1 niepoliczoną formułą JS (SUM)
  const dash = { "!ref": "A1:F30" };
  dash["A1"] = { t: "s", v: "Dashboard" };
  for (let r = 2; r <= 20; r++) {
    dash[`A${r}`] = { t: "s", v: `Osoba ${String(r).padStart(3, "0")}` };
    dash[`B${r}`] = { t: "n", v: r * 2, f: `COUNTIF('2025-2026'!$B$3:$AG$${rows + 2}, A${r})` };
  }
  dash["E2"] = { t: "s", v: "OK", f: 'LET(x, B2+1, IF(x>0, "OK", "ERR"))' };
  dash["E3"] = { t: "z", f: "SUM(B2:B20)" }; // niepoliczona formuła czysto JS — ma się policzyć bez Workera WASM
  XLSX.utils.book_append_sheet(wb, dash, "Dashboard");

  // Arkusz 2: 2025-2026 — 563 wiersze × 33 kolumny, wiersz 1 scalony pre-header, wiersz 2 nagłówek, wysokości z pliku
  const ws = { "!ref": `A1:AG${rows + 2}` };
  ws["!merges"] = [];
  for (let cyc = 0; cyc < 8; cyc++) {
    const c0 = 1 + cyc * 4;
    ws["!merges"].push({ s: { r: 0, c: c0 }, e: { r: 0, c: c0 + 3 } });
    ws[XLSX.utils.encode_cell({ r: 0, c: c0 })] = { t: "s", v: `${cyc + 1} Cykl` };
  }
  ws["A2"] = { t: "s", v: "Nr." };
  for (let cyc = 0; cyc < 8; cyc++) {
    const suf = cyc === 0 ? "" : String(cyc + 1);
    const c0 = 1 + cyc * 4;
    ws[XLSX.utils.encode_cell({ r: 1, c: c0 })] = { t: "s", v: `Imię i Nazwisko${suf}` };
    ws[XLSX.utils.encode_cell({ r: 1, c: c0 + 1 })] = { t: "s", v: `od${suf}` };
    ws[XLSX.utils.encode_cell({ r: 1, c: c0 + 2 })] = { t: "s", v: `do${suf}` };
    ws[XLSX.utils.encode_cell({ r: 1, c: c0 + 3 })] = { t: "s", v: `Długość${suf}` };
  }
  ws["!rows"] = [{ hpt: 20 }, { hpt: 22 }];
  ws["!cols"] = [{ wch: 6 }];
  for (let cyc = 0; cyc < 8; cyc++) ws["!cols"].push({ wch: 15 }, { wch: 9 }, { wch: 9 }, { wch: 10 });
  for (let i = 0; i < rows; i++) {
    const r = i + 2;
    const r1 = r + 1;
    ws["!rows"][r] = { hpt: 18 };
    ws[XLSX.utils.encode_cell({ r, c: 0 })] = { t: "s", v: String(i + 1).padStart(3, "0") };
    for (let cyc = 0; cyc < 4; cyc++) {
      const c0 = 1 + cyc * 4;
      const colOd = XLSX.utils.encode_col(c0 + 1);
      const colDo = XLSX.utils.encode_col(c0 + 2);
      const d1 = 46000 + ((i + cyc * 17) % 120);
      const d2 = d1 + 25 + ((i * 3 + cyc) % 140);
      ws[XLSX.utils.encode_cell({ r, c: c0 })] = { t: "s", v: `Osoba ${String(((i + cyc * 13) % 80) + 1).padStart(3, "0")}` };
      ws[XLSX.utils.encode_cell({ r, c: c0 + 1 })] = { t: "n", v: d1, z: "d mmm yy", w: "10 maj 26" };
      ws[XLSX.utils.encode_cell({ r, c: c0 + 2 })] = { t: "n", v: d2, z: "d mmm yy", w: "23 wrz 26" };
      ws[XLSX.utils.encode_cell({ r, c: c0 + 3 })] = {
        t: "s",
        v: `${Math.floor((d2 - d1) / 30)}m ${(d2 - d1) % 30}d`,
        f: `IF(${colOd}${r1}="","",DATEDIF(${colOd}${r1},IF(${colDo}${r1}="",TODAY(),${colDo}${r1}),"m")&"m")`,
      };
    }
  }
  XLSX.utils.book_append_sheet(wb, ws, "2025-2026");

  const outPath = path.join(os.tmpdir(), `virt-scroll-blank-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`);
  fs.writeFileSync(outPath, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  return outPath;
}

async function run() {
  const file = makeFixture();
  const browser = await ENGINE.launch({ headless: true });
  const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1380, height: 860 } });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  const failures = [];
  const check = (name, ok, detail) => {
    console.log(`${ok ? "ok  " : "BŁĄD"} ${name}${detail ? " — " + JSON.stringify(detail) : ""}`);
    if (!ok) failures.push(`${name}: ${JSON.stringify(detail)}`);
  };

  try {
    await page.goto(APP_URL + "?virt=1", { waitUntil: "load" });
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
    await page.setInputFiles("#fileInput", file);
    await page.waitForFunction(() => typeof baseRows !== "undefined" && baseRows.length > 0, null, { timeout: 30000 });
    await page.waitForTimeout(300);

    // 1. Niepoliczona formuła czysto JS policzyła się bez uruchamiania Workera IronCalc
    const openState = await page.evaluate(() => ({
      e3: workbook.Sheets.Dashboard.E3 ? workbook.Sheets.Dashboard.E3.v : null,
      wasm: typeof swbFormulaBackendStats === "function" ? swbFormulaBackendStats() : null,
    }));
    // Suma 4 + 6 + ... + 40 = 418 (19 wierszy * średnio 22)
    check("1. niepoliczona formuła JS policzona na otwarciu", openState.e3 === 418, openState);
    check("1b. nie uruchamia Workera IronCalc przez niepoliczoną formułę JS", openState.wasm && openState.wasm.spawns === 0, openState.wasm);

    // Przełącz na 2025-2026 (563 wiersze × 33 kolumny)
    await page.evaluate(() => {
      sheetSelect.value = "2025-2026";
      headerRowEl.value = "2";
      loadBtn.click();
    });
    await page.waitForFunction(() => currentSheetName === "2025-2026" && baseRows.length >= 560 && document.querySelectorAll("#dataTable tbody tr[data-row-key]").length > 10, null, { timeout: 30000 });

    // Nadaj bogate style jak w realnym arkuszu + włącz tryb Excela
    await page.evaluate(() => {
      for (const row of baseRows) {
        row.cellStyles = row.values.map((_, c) => ({
          fill: c % 4 === 0 ? "#e8e8e8" : "#ffffff",
          color: c % 4 === 2 ? "#c00000" : c % 4 === 3 ? "#008000" : "#111111",
          bold: c % 4 === 1,
          horizontal: c % 4 === 1 ? "left" : "center",
          border: {
            bottom: { style: "thin", color: "#d0d0d0" },
            right: c % 4 === 0 ? { style: "medium", color: "#000000" } : { style: "thin", color: "#d0d0d0" },
          },
          hasBorder: true,
        }));
      }
      if (typeof setExcelLayoutEnabled === "function") setExcelLayoutEnabled(true);
      renderActiveTable();
    });
    await page.waitForTimeout(250);

    // Testuj zarówno zoom 100%, jak i 110%
    for (const zoom of [1, 1.1]) {
      await page.evaluate((z) => {
        zoomLevelEl.value = String(z);
        applyZoom();
        renderActiveTable();
        tableWrapEl.scrollTop = 0;
      }, zoom);
      await page.waitForTimeout(250);

      // Zainstaluj liczniki getComputedStyle, getBoundingClientRect (w scrollu), maxDomRows i pustych trafień
      await page.evaluate(() => {
        if (!window.__origGetCS) window.__origGetCS = window.getComputedStyle;
        if (!window.__origGBCR) window.__origGBCR = Element.prototype.getBoundingClientRect;
        window.__m = { csCalls: 0, scrollTrGbcr: 0, inScroll: false, maxDomRows: 0, maxAbsDrift: 0, spacerHits: 0, checks: 0 };
        window.getComputedStyle = function (...a) { window.__m.csCalls++; return window.__origGetCS.apply(this, a); };
        Element.prototype.getBoundingClientRect = function (...a) {
          if (window.__m.inScroll && this.tagName === "TR" && this.parentElement === tbodyEl) window.__m.scrollTrGbcr++;
          return window.__origGBCR.apply(this, a);
        };
        if (!window.__scrollProbeOn) {
          window.__scrollProbeOn = true;
          tableWrapEl.addEventListener("scroll", () => { if (window.__m) window.__m.inScroll = true; }, { capture: true, passive: true });
          tableWrapEl.addEventListener("scroll", () => {
            if (!window.__m) return;
            window.__m.inScroll = false;
            const rows = document.querySelectorAll("#dataTable tbody tr[data-row-key]");
            if (rows.length > window.__m.maxDomRows) window.__m.maxDomRows = rows.length;
            const r = swbVirt.renderedRange();
            if (r && Math.abs(r.drift) > window.__m.maxAbsDrift) window.__m.maxAbsDrift = Math.round(Math.abs(r.drift));
          }, { passive: true });
        }
      });

      const box = await page.evaluate(() => {
        const r = tableWrapEl.getBoundingClientRect();
        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
      });
      await page.mouse.move(box.x, box.y);

      // Dwa szybkie przewinięcia w dół (jak na nagraniu: start -> ~250 -> ~540) + sprawdzenie widoczności po każdym kroku
      for (const burst of [1, 2]) {
        for (const d of [300, 600, 900, 950, 800, 600, 400, 200]) {
          await page.mouse.wheel(0, d);
          await page.waitForTimeout(16);
        }
        await page.waitForTimeout(80);
        // Sprawdź czy w widocznym oknie są wiersze danych (nie .vr-spacer)
        const vis = await page.evaluate(() => {
          const wb = tableWrapEl.getBoundingClientRect();
          const head = theadEl.getBoundingClientRect();
          const topY = Math.max(wb.top, head.bottom) + 12;
          const botY = wb.bottom - 12;
          const x = wb.left + 120;
          let rowsHit = 0;
          let spacerHit = 0;
          for (let y = topY; y < botY; y += 30) {
            const el = document.elementFromPoint(x, y);
            if (el && el.closest && el.closest("tr[data-row-key]")) rowsHit++;
            else if (el && el.closest && el.closest("tr.vr-spacer")) spacerHit++;
          }
          return { rowsHit, spacerHit, st: Math.round(tableWrapEl.scrollTop), range: swbVirt.renderedRange() };
        });
        check(`zoom ${Math.round(zoom * 100)}% skok ${burst}: brak pustej siatki (.vr-spacer)`, vis.spacerHit === 0 && vis.rowsHit >= 10, vis);
      }

      const m = await page.evaluate(() => {
        window.getComputedStyle = window.__origGetCS;
        Element.prototype.getBoundingClientRect = window.__origGBCR;
        return { ...window.__m, virtActive: swbVirt.isActive() };
      });
      check(`zoom ${Math.round(zoom * 100)}%: brak synchronicznego layoutu (tr.getBoundingClientRect) przy scrollu w dół`, m.scrollTrGbcr === 0, m);
      check(`zoom ${Math.round(zoom * 100)}%: brak lawiny getComputedStyle w swbSpill (<= 40)`, m.csCalls <= 40, m);
      check(`zoom ${Math.round(zoom * 100)}%: okno DOM pod budżetem dla 33 kol. (<= 180 wierszy)`, m.maxDomRows <= 180, m);
      check(`zoom ${Math.round(zoom * 100)}%: drift wysokości wierszy przy zoomie <= 40 px`, m.maxAbsDrift <= 40, m);
    }

    // 2. Regresja hashStyleCache (--cell-font-scale i row-subheader):
    // Wąska kolumna dat (~72 px): normalna data (scale 1) mieści się bez ###, powiększona (scale 1.8) -> ###.
    // Sprawdzamy obie kolejności (duża pierwsza i normalna pierwsza), żeby wykryć zatrucie cache'u stylów.
    const hashScaleRes = await page.evaluate(async () => {
      zoomLevelEl.value = "1";
      applyZoom();
      tableWrapEl.scrollTop = 0;
      const prevNoReuse = window.__swbNoRowReuse;
      window.__swbNoRowReuse = true;
      // Ustaw szerokość kolumny 2 (od) na 72 px: "18 sty 26" (12.5px) mieści się, przy 1.8x (22.5px) daje ###
      manualColumnWidths[2] = 72;
      const runOrder = async (bigIdx) => {
        for (let r = 0; r < 4; r++) {
          const st = { ...(baseRows[r].cellStyles[2] || {}) };
          delete st.fontScale;
          st.bold = false;
          if (r === bigIdx) st.fontScale = 1.8;
          baseRows[r].cellStyles[2] = st;
          baseRows[r].display[2] = "18 sty 26";
        }
        renderActiveTable();
        await new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
        swbSpill.invalidate();
        swbSpill.flush();
        const rows = [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].slice(0, 4);
        return rows.map((tr) => {
          const td = tr.querySelector('td[data-col-index="2"]');
          return {
            row: tr.dataset.rowIndex,
            scale: td ? td.style.getPropertyValue("--cell-font-scale") : "",
            hasHash: !!(td && td.classList.contains("cell-hash")),
            hash: td ? (td.dataset.hash || "") : "",
          };
        });
      };
      const bigFirst = await runOrder(0);
      const normalFirst = await runOrder(2);

      // Sprawdź też podnagłówek (row-subheader, font-weight: 600 vs normal 400):
      // przy 3 wierszach w wąskiej kolumnie (0 = row-subheader, 1 = zwykły, 2 = zwykły)
      // po wyczyszczeniu cache muszą paść dokładnie 2 odczyty getComputedStyle na kolumnie 2
      // (osobny klucz dla row-subheader, a wiersz 2 trafia już w cache z wiersza 1).
      manualColumnWidths[2] = 66;
      for (let r = 0; r < 3; r++) {
        const st = { ...(baseRows[r].cellStyles[2] || {}) };
        delete st.fontScale;
        st.bold = false;
        baseRows[r].cellStyles[2] = st;
        baseRows[r].display[2] = "18 września 26";
      }
      baseRows[0].isSubheader = true;
      baseRows[1].isSubheader = false;
      baseRows[2].isSubheader = false;
      cellStyleShowSubheaders = true;
      renderActiveTable();
      await new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
      let col2CsCalls = 0;
      const origCS = window.getComputedStyle;
      window.getComputedStyle = function (el, ...rest) {
        if (el && el.tagName === "TD" && el.dataset && el.dataset.colIndex === "2") col2CsCalls++;
        return origCS.call(this, el, ...rest);
      };
      swbSpill.invalidate();
      swbSpill.flush();
      window.getComputedStyle = origCS;
      const subRes = {
        col2CsCalls,
        row0Sub: !!document.querySelector('#dataTable tbody tr[data-row-key]')?.classList.contains("row-subheader"),
      };
      baseRows[0].isSubheader = false;
      window.__swbNoRowReuse = prevNoReuse;

      // 3. Kolejka swbVirt.onIdle opróżnia się nawet jeśli wirtualizacja wyłączy się przed settle()
      tableWrapEl.scrollTop = 500;
      tableWrapEl.dispatchEvent(new Event("scroll"));
      let idleRanAfterUnmount = false;
      swbVirt.onIdle(() => { idleRanAfterUnmount = true; });
      swbVirt.unmount();
      await new Promise((res) => setTimeout(res, 60));

      return { bigFirst, normalFirst, subRes, idleRanAfterUnmount };
    });

    check(
      "2a. hashStyleCache (--cell-font-scale, duża pierwsza): wiersz 0 ma ###, wiersze 1-2 czytelne",
      hashScaleRes.bigFirst[0]?.hasHash === true
        && hashScaleRes.bigFirst[1]?.hasHash === false
        && hashScaleRes.bigFirst[2]?.hasHash === false,
      hashScaleRes.bigFirst,
    );
    check(
      "2b. hashStyleCache (--cell-font-scale, normalna pierwsza): wiersze 0-1 czytelne, wiersz 2 ma ###",
      hashScaleRes.normalFirst[0]?.hasHash === false
        && hashScaleRes.normalFirst[1]?.hasHash === false
        && hashScaleRes.normalFirst[2]?.hasHash === true,
      hashScaleRes.normalFirst,
    );
    check(
      "2c. hashStyleCache (row-subheader): podnagłówek ma osobny klucz w cache od zwykłych wierszy",
      hashScaleRes.subRes.row0Sub === true && hashScaleRes.subRes.col2CsCalls === 2,
      hashScaleRes.subRes,
    );
    check(
      "3. swbVirt.onIdle opróżnia kolejkę także po unmount() przed settle()",
      hashScaleRes.idleRanAfterUnmount === true,
      hashScaleRes.idleRanAfterUnmount,
    );

    // 4. Regresja #dataTable:has(> colgroup > col.ghost-col) w Blink:
    // Połączenie w tych samych wierszach wylewania tekstu (cell-spill) + wąskich dat (###) + kolumn ghost (.has-ghost-cols)
    // nie może powodować powrotu selektora :has() na #dataTable ani blokady przeliczania stylów podczas scrolla.
    // Krok 0 i 1 zakładają tabelę od zera: zdrowo na Linuksie z sąsiednim testem do ok. 400 ms, dalsze kroki do ok. 315 ms.
    const STOOD_LIMIT_MS = [600, 600, 400, 400, 400, 400, 400, 400, 400];
    const ghostSpillRes = await page.evaluate(async (limit) => {
      // Upewnij się, że jesteśmy w trybie Edycji z aktywnymi ghost-col
      document.documentElement.classList.remove("swb-view-mode");
      manualColumnWidths[2] = 48; // wąska kolumna dat -> ###
      manualColumnWidths[17] = 68; // kolumna z długim tekstem (obok pusta kol. 18) -> cell-spill
      for (let r = 0; r < baseRows.length; r++) {
        baseRows[r].values[17] = "Bardzo długi opis wylewający się na pustą komórkę obok";
        baseRows[r].display[17] = "Bardzo długi opis wylewający się na pustą komórkę obok";
        baseRows[r].values[18] = null;
        baseRows[r].display[18] = "";
        baseRows[r].display[2] = "18 września 2026";
        if (baseRows[r].cellStyles && baseRows[r].cellStyles[2]) {
          delete baseRows[r].cellStyles[2].fontScale;
          baseRows[r].cellStyles[2].bold = false;
        }
      }
      renderActiveTable();
      await new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
      swbSpill.invalidate();
      swbSpill.flush();

      // Sprawdź, że żaden załadowany arkusz CSS nie ma :has(...) na #dataTable
      let hasTableSelector = false;
      for (const sheet of Array.from(document.styleSheets)) {
        let rules;
        try { rules = sheet.cssRules; } catch { continue; }
        for (const rule of Array.from(rules || [])) {
          const sel = /** @type {any} */ (rule).selectorText;
          if (typeof sel === "string" && /#dataTable[^{]*:has\(/.test(sel)) hasTableSelector = true;
        }
      }

      const hasGhostClass = tableEl.classList.contains("has-ghost-cols");
      const ghostColCount = document.querySelectorAll("#dataTable > colgroup > col.ghost-col").length;

      // Świeżo narysowana tabela i 8 szybkich skoków scrolla przez 563 wiersze z jednoczesnym cell-spill + ### + ghost-col.
      // Mierzymy, ile w każdym kroku STAŁ wątek strony (suma przerw > 50 ms w zegarze co 4 ms), bo to jest zacięcie;
      // czas do klatki zależał od obciążenia serwera. Krok 0 = pierwsza klatka po narysowaniu, 1 = pierwsze przewinięcie.
      // Wada z kodu wraca w tym samym kroku w większości podejść, chwilowy brak procesora nie: liczy się mediana podejść.
      // Trzy podejścia, a gdy mediana jest za wysoka, zbieramy dalej (do 15, najwyżej 40 s) i liczymy ją ze wszystkich: fala tłoku trwa kilka podejść.
      let last = performance.now();
      let stood = 0;
      let onTick = () => {};
      const tick = setInterval(() => {
        const now = performance.now();
        if (now - last > 50) stood += now - last;
        last = now;
        onTick();
      }, 4);
      const nextTick = () => new Promise((/** @type {(v?: unknown) => void} */ res) => { onTick = res; });
      const frames = () => new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
      const rounds = [];
      const medians = () => rounds[0].map((_, i) => rounds.map((r) => r[i]).sort((x, y) => x - y)[rounds.length >> 1]);
      let spillCount = Infinity;
      let hashCount = Infinity;
      const start = performance.now();
      for (const upTo of [3, 9, 15]) {
        while (rounds.length < upTo && (rounds.length < 3 || performance.now() - start < 40000)) {
          const steps = [];
          tableWrapEl.scrollTop = 0;
          swbVirt.unmount(); // tabela zakładana od zera, inaczej pierwsze przewinięcie byłoby pierwsze tylko raz
          renderActiveTable();
          swbSpill.invalidate();
          last = performance.now(); // liczymy od razu: pierwsza klatka bywa przed najbliższym tyknięciem
          stood = 0;
          for (let step = 0; step <= 8; step++) {
            if (step) tableWrapEl.scrollTop = step * 1100;
            await frames();
            if (step === 8) { // wylany tekst i ### mają być od razu, nie „za chwilę”
              spillCount = Math.min(spillCount, document.querySelectorAll('#dataTable tbody tr[data-row-key] td[data-col-index="17"].cell-spill > span.spill-t').length);
              hashCount = Math.min(hashCount, document.querySelectorAll('#dataTable tbody tr[data-row-key] td[data-col-index="2"].cell-hash').length);
            }
            await nextTick(); // zatrzymanie w ostatniej klatce kroku też ma zostać policzone
            steps.push(Math.round(stood));
            stood = 0;
          }
          rounds.push(steps);
        }
        if (medians().every((ms, i) => ms < limit[i])) break;
      }
      clearInterval(tick);

      // Włączenie filtra ukrywa duchy-kolumny -> klasa has-ghost-cols musi zniknąć razem z col.ghost-col
      const prevView = viewRows;
      viewRows = baseRows.slice(0, 10);
      renderActiveTable();
      await new Promise((res) => requestAnimationFrame(res));
      const filteredHasGhost = tableEl.classList.contains("has-ghost-cols");
      const filteredGhostCols = document.querySelectorAll("#dataTable > colgroup > col.ghost-col").length;
      viewRows = prevView;
      renderActiveTable();

      return {
        hasTableSelector,
        hasGhostClass,
        ghostColCount,
        spillCount,
        hashCount,
        filteredHasGhost,
        filteredGhostCols,
        rounds: rounds.map((r) => r.join(" ")),
        stoodMs: medians(),
      };
    }, STOOD_LIMIT_MS);

    check(
      "4a. brak selektora #dataTable:has(...) w CSS",
      ghostSpillRes.hasTableSelector === false,
      ghostSpillRes,
    );
    check(
      "4b. kolumny ghost ustawiają #dataTable.has-ghost-cols i znikają przy filtrze",
      ghostSpillRes.hasGhostClass === true
        && ghostSpillRes.ghostColCount === 2
        && ghostSpillRes.filteredHasGhost === false
        && ghostSpillRes.filteredGhostCols === 0,
      ghostSpillRes,
    );
    check(
      "4c. jednoczesny cell-spill + ### + ghost-col działa podczas przewijania bez blokady",
      ghostSpillRes.spillCount > 10 && ghostSpillRes.hashCount > 10 && ghostSpillRes.stoodMs.every((ms, i) => ms < STOOD_LIMIT_MS[i]),
      ghostSpillRes,
    );

    check("brak błędów JS na stronie", errors.length === 0, errors);
  } finally {
    await browser.close();
    try { fs.unlinkSync(file); } catch {}
  }

  if (failures.length) {
    console.log(`\n❌ virt-scroll-blank-safari (${ENGINE_NAME}): ${failures.length} błędów\n  ✗ ${failures.join("\n  ✗ ")}`);
    process.exit(1);
  }
  console.log(`\n✅ virt-scroll-blank-safari (${ENGINE_NAME}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });
