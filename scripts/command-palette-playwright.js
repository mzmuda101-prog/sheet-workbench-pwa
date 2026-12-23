// command-palette-playwright.js — testy Palety poleceń (⌘K / Ctrl+K) w Chromium, WebKit i WebKit 390 px.
//
// Sprawdza:
//   1. Otwarcie przez ControlOrMeta+k (0 ms bez wiszących animacji), fokus w polu,
//      zamknięcie przez Escape z przywróceniem fokusu do poprzedniego elementu.
//   2. Wyszukiwanie po synonimach i bez polskich znaków:
//      „rodo” → Anonimizacja, „przypnij” → Zamroź, „powtorki” → Duplikaty,
//      widoczna ścieżka w menu oraz skrót klawiszowy.
//   3. Skok do zakładki arkusza z palety („Podsumowanie”).
//   4. Wyszukanie funkcji Excela („xirr” / „suma”) i wstawienie „=NAZWA(” do paska formuły z kursorem w nawiasie.
//   5. Zapis i wyświetlenie sekcji „Ostatnio używane” po kolejnym otwarciu palety.
//   6. Działanie przycisku otwarcia (#cmdPaletteBtn na desktopie, menu ⋯ → #cmdPaletteMenuItem na 390 px)
//      oraz brak obcinania i nakładania na telefonie 390×844.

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
    localStorage.removeItem("swb-cmd-palette-recent-v1");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(`pageerror: ${e.message}`));
  page.on("console", (m) => { if (m.type() === "error") errors.push(`console: ${m.text()}`); });
  const failures = [];
  const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "cmd-palette-"));

  try {
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
    await page.waitForFunction(() => typeof XLSX !== "undefined" && typeof FormulaEngine !== "undefined" && typeof SwbCommandPalette !== "undefined");

    // 2-arkuszowy skoroszyt testowy
    const fixtureB64 = await page.evaluate(() => {
      const ws1 = XLSX.utils.aoa_to_sheet([
        ["Produkt", "Kwota", "Status"],
        ["Alpha", 1200, "OK"],
        ["Beta", 3400, "OK"],
        ["Gamma", 850, "Nowy"],
      ]);
      const ws2 = XLSX.utils.aoa_to_sheet([
        ["Miesiąc", "Suma"],
        ["Styczeń", 5450],
        ["Luty", 6100],
      ]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws1, "Sprzedaż");
      XLSX.utils.book_append_sheet(wb, ws2, "Podsumowanie");
      const u8 = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      let s = "";
      const b = new Uint8Array(u8);
      for (let i = 0; i < b.length; i++) s += String.fromCharCode(b[i]);
      return btoa(s);
    });
    const fixture = path.join(tmp, "palette-test.xlsx");
    fs.writeFileSync(fixture, Buffer.from(fixtureB64, "base64"));

    await page.setInputFiles("#fileInput", fixture);
    await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length === 2, null, { timeout: 15000 });
    await sleep(150);
    await page.evaluate(() => {
      sheetSelect.value = "Sprzedaż";
      loadBtn.click();
    });
    await page.waitForFunction(() => currentSheetName === "Sprzedaż" && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 15000 });
    await sleep(250);
    await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });

    // ── 1. Przycisk otwierania w UI (desktop vs 390 px) ──
    if (MOBILE) {
      await page.click("#appMenuBtn");
      await sleep(100);
      const menuVisible = await page.isVisible("#cmdPaletteMenuItem");
      ok("390 px: przycisk Palety poleceń widoczny w menu ⋯", menuVisible, menuVisible);
      await page.click("#cmdPaletteMenuItem");
    } else {
      const btnVisible = await page.isVisible("#cmdPaletteBtn");
      ok("Desktop: przycisk ⌘K widoczny we wstążce", btnVisible, btnVisible);
      await page.click("#cmdPaletteBtn");
    }
    const openFromUi = await page.evaluate(() => {
      const bd = document.getElementById("cmdPaletteBackdrop");
      const dlg = bd?.querySelector(".cp-dialog");
      const anims = dlg && typeof dlg.getAnimations === "function" ? dlg.getAnimations().length : 0;
      const r = dlg?.getBoundingClientRect();
      return {
        visible: !!bd && !bd.hidden,
        focusedInput: document.activeElement?.id === "cmdPaletteInput",
        anims,
        fitsX: !!r && r.left >= 0 && r.right <= window.innerWidth + 1,
        fitsY: !!r && r.top >= 0 && r.bottom <= window.innerHeight + 1,
        overflowX: document.documentElement.scrollWidth > window.innerWidth + 1,
      };
    });
    ok("Otwarcie z UI: widoczna, 0 ms animacji, fokus w polu", openFromUi.visible && openFromUi.focusedInput && openFromUi.anims === 0, openFromUi);
    ok("Układ okna mieści się w viewporcie bez obcinania", openFromUi.fitsX && openFromUi.fitsY && !openFromUi.overflowX, openFromUi);

    // Zamknij przez Escape
    await page.keyboard.press("Escape");
    const closedAfterUi = await page.evaluate(() => document.getElementById("cmdPaletteBackdrop")?.hidden === true);
    ok("Escape zamyka paletę (0 ms)", closedAfterUi, closedAfterUi);

    // ── 2. Otwarcie przez ⌘K / Ctrl+K + przywrócenie fokusu po Escape ──
    await page.evaluate(() => document.getElementById("appMenuBtn")?.focus());
    await page.keyboard.press("ControlOrMeta+k");
    const kOpen = await page.evaluate(() => ({
      open: document.getElementById("cmdPaletteBackdrop")?.hidden === false,
      focused: document.activeElement?.id === "cmdPaletteInput",
      placeholder: document.getElementById("cmdPaletteInput")?.getAttribute("placeholder") || "",
    }));
    ok("ControlOrMeta+k otwiera paletę i fokusuje pole", kOpen.open && kOpen.focused, kOpen);
    ok("Placeholder jasno odróżnia paletę od szukania w arkuszu", /narzędzia/i.test(kOpen.placeholder), kOpen.placeholder);

    await page.keyboard.press("Escape");
    const restoredFocus = await page.evaluate(() => document.activeElement?.id);
    ok("Escape przywraca fokus do poprzedniego elementu", restoredFocus === "appMenuBtn", restoredFocus);

    // ── 3. Synonimy i brak polskich znaków ──
    await page.keyboard.press("ControlOrMeta+k");
    const queryCheck = async (q) => {
      await page.fill("#cmdPaletteInput", q);
      return page.evaluate(() => {
        const items = [...document.querySelectorAll("#cmdPaletteList .cp-item")];
        return items.slice(0, 4).map((el) => ({
          id: el.dataset.cpId,
          sec: el.dataset.cpSec,
          label: el.querySelector(".cp-item-label")?.textContent || "",
          sub: el.querySelector(".cp-item-sub")?.textContent || "",
          kbd: el.querySelector(".cp-kbd")?.textContent || "",
        }));
      });
    };

    const resRodo = await queryCheck("rodo");
    ok("Synonim „rodo” → Anonimizacja z lokalizacją w menu", resRodo[0]?.id === "anonymize" && resRodo[0]?.sub.length > 0, resRodo);

    const resPin = await queryCheck("przypnij");
    ok("Synonim „przypnij” → Zamroź nagłówki z lokalizacją Widok → Zamroź", resPin[0]?.id === "freeze-headers" && /Zamroź/i.test(resPin[0]?.sub || ""), resPin);

    const resDupes = await queryCheck("powtorki");
    ok("Synonim bez polskich znaków „powtorki” → Duplikaty", resDupes[0]?.id === "smart-filters-dupes", resDupes);

    const resTheme = await queryCheck("ciemny");
    ok("Synonim „ciemny” → Przełącz motyw ze skrótem", resTheme[0]?.id === "toggle-theme" && resTheme[0]?.kbd.length > 0, resTheme);

    // ── 4. Zapis i wyświetlenie „Ostatnio używane” ──
    await page.keyboard.press("Enter");
    await sleep(100);
    await page.keyboard.press("ControlOrMeta+k");
    const recentCheck = await page.evaluate(() => {
      const grp = document.querySelector('#cmdPaletteList .cp-group .cp-item[data-cp-sec="recent"]');
      return {
        hasRecent: !!grp,
        firstId: grp?.dataset.cpId || "",
        groupTitle: grp?.closest(".cp-group")?.querySelector(".cp-group-title")?.textContent || "",
      };
    });
    ok("Ostatnio używane zapisane i widoczne na górze przy pustym polu", recentCheck.hasRecent && recentCheck.firstId === "toggle-theme", recentCheck);

    // ── 5. Skok do zakładki arkusza z palety ──
    await page.fill("#cmdPaletteInput", "podsum");
    const sheetHit = await page.evaluate(() => {
      const el = document.querySelector('#cmdPaletteList .cp-item[data-cp-sec="sheets"]');
      return el ? { id: el.dataset.cpId, label: el.querySelector(".cp-item-label")?.textContent || "" } : null;
    });
    ok("Wyszukiwanie znajduje zakładkę „Podsumowanie”", sheetHit?.id === "sheet:Podsumowanie", sheetHit);
    await page.click('#cmdPaletteList .cp-item[data-cp-id="sheet:Podsumowanie"]');
    await page.waitForFunction(() => currentSheetName === "Podsumowanie", null, { timeout: 10000 });
    ok("Kliknięcie zakładki przełącza arkusz na „Podsumowanie”", true, "Podsumowanie");

    // ── 6. Sekcja Funkcje Excela i wstawienie =XIRR( do paska formuły ──
    await page.click('#dataTable tbody tr[data-row-key] td[data-col-index="0"]');
    await sleep(120);
    await page.keyboard.press("ControlOrMeta+k");
    await page.fill("#cmdPaletteInput", "xirr");
    const fnHit = await page.evaluate(() => {
      const el = document.querySelector('#cmdPaletteList .cp-item[data-cp-id="fn:XIRR"]');
      return el ? { label: el.querySelector(".cp-item-label")?.textContent || "", sub: el.querySelector(".cp-item-sub")?.textContent || "" } : null;
    });
    ok("Wyszukiwanie „xirr” pokazuje funkcję XIRR ze składnią", !!fnHit && /XIRR/i.test(fnHit.label), fnHit);
    await page.click('#cmdPaletteList .cp-item[data-cp-id="fn:XIRR"]');
    await sleep(120);
    const fxState = await page.evaluate(() => {
      const fx = /** @type {HTMLInputElement | null} */ (document.getElementById("formulaInput"));
      return {
        value: fx?.value || "",
        focused: document.activeElement === fx,
        caret: fx?.selectionStart ?? -1,
      };
    });
    ok("Kliknięcie funkcji wstawia =XIRR() do paska formuły z kursorem w środku", fxState.value.startsWith("=XIRR(") && fxState.focused && fxState.caret === 6, fxState);

    // ── 7. Nawigacja strzałkami, Escape po kliknięciu nagłówka grupy, granica słowa „tabela” i pozycja menu Wstaw ──
    await page.keyboard.press("Escape");
    await page.keyboard.press("ControlOrMeta+k");
    await page.keyboard.press("ArrowDown");
    const navState = await page.evaluate(() => {
      const sel = document.querySelector('#cmdPaletteList .cp-item[aria-selected="true"]');
      const h = sel ? sel.getBoundingClientRect().height : 0;
      return { id: sel?.id || "", height: Math.round(h) };
    });
    ok("Strzałka ↓ przesuwa aktywną pozycję", navState.id === "cpOpt-1", navState);
    if (MOBILE) {
      ok("390 px: wysokość pozycji palety ≥ 44 px", navState.height >= 44, navState.height);
    }

    // Słowo „tabela” nie powinno wypychać sekcji arkuszy (dawniej łapało podciąg „tab”)
    await page.fill("#cmdPaletteInput", "tabela");
    const tabelaSheets = await page.evaluate(() => document.querySelectorAll('#cmdPaletteList .cp-item[data-cp-sec="sheets"]').length);
    ok("Zapytanie „tabela” nie wypycha niepasujących zakładek arkuszy", tabelaSheets === 0, tabelaSheets);

    // Kliknięcie nieklikalnego nagłówka grupy (.cp-group-title) nie psuje zamykania przez Escape
    await page.click("#cmdPaletteList .cp-group-title");
    await page.keyboard.press("Escape");
    const closedAfterGroupClick = await page.evaluate(() => document.getElementById("cmdPaletteBackdrop")?.hidden === true);
    ok("Escape zamyka paletę także po kliknięciu w nagłówek grupy", closedAfterGroupClick, closedAfterGroupClick);

    if (!MOBILE) {
      // Desktop: na innej karcie wstążki (Widok) uruchomienie „Wstaw wiersz lub kolumnę” otwiera menu w widocznym miejscu, nie w rogu (8, 8)
      await page.click("#rbTab-view");
      await sleep(80);
      await page.keyboard.press("ControlOrMeta+k");
      await page.fill("#cmdPaletteInput", "wstaw wiersz");
      await page.click('#cmdPaletteList .cp-item[data-cp-id="insert-row-col"]');
      await sleep(120);
      const rowMenuPos = await page.evaluate(() => {
        const m = document.querySelector(".ro-menu:not([hidden])");
        if (!m) return null;
        const r = m.getBoundingClientRect();
        return { left: Math.round(r.left), top: Math.round(r.top), w: Math.round(r.width), h: Math.round(r.height) };
      });
      ok("Menu Wstaw wiersz z innej karty wstążki nie ląduje w rogu (8,8)", !!rowMenuPos && (rowMenuPos.left > 24 || rowMenuPos.top > 24) && rowMenuPos.w > 0, rowMenuPos);
      await page.keyboard.press("Escape");
    } else {
      // Telefon 390 px: w trybie Podgląd (tylko odczyt) wstawienie funkcji nie dodaje ph-editing
      await page.evaluate(() => {
        document.body.classList.remove("ph-editing");
        const viewItem = /** @type {HTMLElement | null} */ (document.querySelector('#rbModeMenu [data-rb-mode="view"]'));
        if (viewItem) viewItem.click();
      });
      await sleep(100);
      await page.keyboard.press("ControlOrMeta+k");
      await page.fill("#cmdPaletteInput", "xirr");
      await page.click('#cmdPaletteList .cp-item[data-cp-id="fn:XIRR"]');
      await sleep(100);
      const phEditingInView = await page.evaluate(() => document.body.classList.contains("ph-editing"));
      ok("390 px w trybie Podgląd: wstawienie funkcji nie włącza ph-editing", phEditingInView === false, phEditingInView);
    }

    ok("Brak błędów JS i konsoli", errors.length === 0, errors);
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
    await browser.close();
  }

  const label = `${process.env.ENGINE || "chromium"}${MOBILE ? " 390px" : ""}`;
  if (failures.length) {
    console.error(`❌ command-palette (${label}):\n  - ${failures.join("\n  - ")}`);
    process.exit(1);
  }
  console.log(`✅ command-palette OK (${label})`);
}

run().catch((e) => {
  console.error(e);
  process.exit(1);
});
