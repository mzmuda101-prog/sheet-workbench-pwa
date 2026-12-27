// row-ops-playwright.js — wstawianie i usuwanie wierszy/kolumn w interfejsie (audyt testerów nr 13,
// etap 2; rdzeń: app/row-ops.js + scripts/row-ops-test.js z wyrocznią Excela).
//
// Co musi być prawdą (próbka „Obieg zadań”, 300 wierszy; nagłówek w wierszu 5):
//   1. menu komórki → „Wstaw wiersz powyżej”: pusty wiersz WIDAĆ w tym miejscu, dane niżej, formuły
//      przesunięte (B2 = COUNTA(A6:A306), G9 liczy z wiersza 9), kursor w nowym wierszu, dymek z Cofnij;
//   2. Cofnij z dymku przywraca plik sprzed wstawienia;
//   3. wstążka „Wstaw ▾” → „Wstaw kolumnę z lewej” (kolumna C): pusta kolumna, „Status” w D, formuły
//      po nowemu; Ctrl/⌘+Z cofa;
//   4. numery wierszy 10–12 zaznaczone, prawy klik na numerze → „Usuń wiersze (3)” — znikają; Ctrl/⌘+Z;
//  4b. przy filtrze (tylko „Zamknięte”) usuwamy zaznaczone WIDOCZNE wiersze, ukryte zostają;
//   5. cały wiersz zaznaczony + Ctrl/⌘++ = wstawienie od razu, Ctrl/⌘+− = usunięcie od razu;
//   6. Ctrl/⌘++ na zwykłej komórce otwiera menu wyboru (4 pozycje), Esc zamyka;
//   7. usunięcie wszystkich wierszy danych tabeli (arkusz Zespół) — odmowa z komunikatem, dane bez zmian;
//   8. w Podglądzie pozycji wstaw/usuń nie ma (menu komórki, numer wiersza);
//   9. telefon 390 px: przytrzymanie numeru wiersza otwiera menu (3 pozycje, cele ≥ 44 px),
//      „Wstaw wiersz poniżej” działa.

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };

  async function open(viewport, extra = {}) {
    const context = await browser.newContext({ serviceWorkers: "block", viewport, ...extra });
    await context.addInitScript(() => { localStorage.clear(); localStorage.setItem("introPlayed", "true"); });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
    await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await sleep(500);
    return { context, page, errors };
  }
  // po operacji: plik wczytany od nowa, dymek z wynikiem
  const settle = async (page) => {
    await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy(), null, { timeout: 20000 });
    await sleep(700);
  };
  const rowsAt = (page) => page.evaluate(() => Object.fromEntries(currentDisplayModel.rows.slice(0, 12).map((r) => [r.rowIndex0 + 1, String(r.values[1] ?? "")])));
  const f = (page, ref, sheet) => page.evaluate(([ref, sheet]) => { const c = workbook.Sheets[sheet || currentSheetName][ref]; return c ? c.f || null : null; }, [ref, sheet]);
  const toasts = (page) => page.$$eval(".toast", (els) => els.map((e) => e.textContent.replace(/\s+/g, " ").trim()).join(" || "));
  const rowHead = (page, n) => page.locator(`#dataTable tbody tr[data-row-key] > td.row-head`).filter({ hasText: new RegExp(`^${n}$`) }).first();

  // ── komputer ────────────────────────────────────────────────────────────────
  {
    const { context, page, errors } = await open({ width: 1280, height: 860 });
    const before = await rowsAt(page);

    // 1. menu komórki → wstaw wiersz powyżej (wiersz 8 = „Zadanie C-03”)
    await page.locator("#dataTable tbody tr[data-row-key]").nth(2).locator("td[data-col-index='1']").click({ button: "right" });
    await page.click(".cell-menu-item.cmi-ins-row-above");
    await settle(page);
    const r1 = await rowsAt(page);
    const vis8 = await page.evaluate(() => currentDisplayModel.rows.some((r) => r.rowIndex0 === 7 && r.values.every((v) => v == null || v === "")));
    const focus1 = await page.evaluate(() => { const row = getRowByKey(focusedCellState.rowKey); return row && row.rowIndex0 + 1; });
    ok("1. pusty wiersz 8 widoczny, dane niżej", vis8 && r1[8] === "" && r1[9] === before[8] && r1[7] === before[7], { r1, before });
    ok("1. formuły przesunięte", (await f(page, "B2")) === "COUNTA(A6:A306)" && /E9<>""/.test((await f(page, "G9")) || ""), [await f(page, "B2"), await f(page, "G9")]);
    ok("1. kursor w nowym wierszu, dymek z Cofnij", focus1 === 8 && /Wstawiono wiersze: 1/.test(await toasts(page)) && (await page.locator(".toast button", { hasText: "Cofnij" }).count()) > 0, { focus1, t: await toasts(page) });

    // 2. Cofnij z dymku
    await page.locator(".toast button", { hasText: "Cofnij" }).first().click();
    await settle(page);
    const r2 = await rowsAt(page);
    ok("2. Cofnij z dymku: jak przed wstawieniem", r2[8] === before[8] && (await f(page, "B2")) === "COUNTA(A6:A305)", { r2, B2: await f(page, "B2") });

    // 3. wstążka „Wstaw ▾” → kolumna z lewej (kursor w kolumnie C = Status)
    await page.locator("#dataTable tbody tr[data-row-key]").nth(3).locator("td[data-col-index='2']").click();
    await page.locator('#ribbon [data-rb-act="rowOpsIns"]').first().click();
    await page.waitForSelector("#rowOpsMenu:not([hidden])", { timeout: 3000 });
    const items3 = await page.$$eval("#rowOpsMenu .ro-mi", (els) => els.map((e) => e.textContent.trim()));
    ok("3. Wstaw ▾: 4 pozycje (wiersze i kolumny)", items3.length === 4 && items3.includes("Wstaw kolumnę z lewej"), items3);
    await page.click("#rowOpsMenu .ro-ins-col-left");
    await settle(page);
    const h3 = await page.evaluate(() => currentDisplayModel.headers.slice(0, 5));
    ok("3. pusta kolumna C, „Status” w D, formuły po nowemu", h3[3] === "Status" && h3[2] !== "Status" && (await f(page, "H2")) === null && (await f(page, "I2")) === 'COUNTIF(D6:D305,"W trakcie")', { h3, I2: await f(page, "I2") });
    await page.keyboard.press("ControlOrMeta+z");
    await settle(page);
    ok("3. Ctrl/⌘+Z cofa kolumnę", (await page.evaluate(() => currentDisplayModel.headers[2])) === "Status" && (await f(page, "H2")) === 'COUNTIF(C6:C305,"W trakcie")', await page.evaluate(() => currentDisplayModel.headers.slice(0, 4)));

    // 4. numery wierszy 10–12 → prawy klik → Usuń wiersze (3)
    await rowHead(page, 10).click();
    await rowHead(page, 12).click({ modifiers: ["Shift"] });
    await rowHead(page, 11).click({ button: "right" });
    await page.waitForSelector("#rowOpsMenu:not([hidden])", { timeout: 3000 });
    const items4 = await page.$$eval("#rowOpsMenu .ro-mi", (els) => els.map((e) => e.textContent.trim()));
    ok("4. menu numeru wiersza: wstaw powyżej/poniżej, usuń (3)", items4.length === 3 && items4[2] === "Usuń wiersze (3)", items4);
    const b4 = await rowsAt(page);
    await page.click("#rowOpsMenu .ro-del-row");
    await settle(page);
    const r4 = await rowsAt(page);
    ok("4. wiersze 10–12 usunięte", r4[10] === b4[13] && r4[9] === b4[9], { r4, b4 });
    ok("4. formuły po usunięciu", (await f(page, "B2")) === "COUNTA(A6:A302)", await f(page, "B2"));
    await page.keyboard.press("ControlOrMeta+z");
    await settle(page);
    ok("4. Ctrl/⌘+Z przywraca wiersze", (await rowsAt(page))[11] === b4[11] && (await f(page, "B2")) === "COUNTA(A6:A305)", await rowsAt(page));

    // 4b. filtr (plan pkt 3): usuwamy tylko zaznaczone, WIDOCZNE wiersze — ukryte filtrem zostają
    await page.locator("#dataTable tbody tr[data-row-key]").nth(1).locator("td[data-col-index='2']").click({ button: "right" }); // „Zamknięte”
    await page.click(".cell-menu-item.cmi-show");
    await page.waitForFunction(() => currentDisplayModel && viewRows.length < baseRows.length, null, { timeout: 10000 });
    await sleep(400);
    const vis = await page.evaluate(() => viewRows.slice(0, 2).map((r) => r.rowIndex0 + 1));
    const sheetB = () => page.evaluate(() => { const ws = workbook.Sheets[currentSheetName]; return [7, 8, 9, 10].map((r) => (ws[`B${r}`] || {}).v); });
    const b4b = await sheetB();
    await rowHead(page, vis[0]).click();
    await rowHead(page, vis[1]).click({ modifiers: ["Shift"] });
    await page.keyboard.press("ControlOrMeta+Minus");
    await settle(page);
    const a4b = await sheetB();
    ok("4b. filtr: usunięte tylko 2 widoczne wiersze (7 i 9), ukryty 8 został", vis[0] === 7 && vis[1] === 9 && a4b[0] === b4b[1] && a4b[1] === b4b[3] && (await f(page, "B2")) === "COUNTA(A6:A303)", { vis, b4b, a4b, B2: await f(page, "B2") });
    await page.keyboard.press("ControlOrMeta+z");
    await settle(page);
    await page.evaluate(() => { if (typeof clearAllFilters === "function") clearAllFilters(); else document.getElementById("resetFiltersBtn")?.click(); });
    await sleep(500);
    ok("4b. Cofnij przywraca oba wiersze", JSON.stringify(await sheetB()) === JSON.stringify(b4b), await sheetB());

    // 5. cały wiersz 7 + Ctrl/⌘++ / Ctrl/⌘+−
    await rowHead(page, 7).click();
    const b5 = await rowsAt(page);
    await page.keyboard.press("ControlOrMeta+NumpadAdd");
    await settle(page);
    const r5 = await rowsAt(page);
    ok("5. Ctrl/⌘++ na całym wierszu: wstawiony od razu", r5[7] === "" && r5[8] === b5[7], { r5 });
    await page.keyboard.press("ControlOrMeta+Minus");
    await settle(page);
    ok("5. Ctrl/⌘+− na całym wierszu: usunięty od razu", (await rowsAt(page))[7] === b5[7], await rowsAt(page));

    // 6. Ctrl/⌘++ na zwykłej komórce → menu wyboru
    await page.locator("#dataTable tbody tr[data-row-key]").nth(4).locator("td[data-col-index='3']").click();
    await page.keyboard.press("ControlOrMeta+NumpadAdd");
    await sleep(200);
    const m6 = await page.$$eval("#rowOpsMenu:not([hidden]) .ro-mi", (els) => els.length);
    await page.keyboard.press("Escape");
    await sleep(150);
    ok("6. Ctrl/⌘++ na komórce: menu z 4 pozycjami, Esc zamyka", m6 === 4 && (await page.locator("#rowOpsMenu").isHidden()), m6);

    // 7. arkusz Zespół (tabela) — usunięcie wszystkich wierszy danych = odmowa
    await page.evaluate(() => { sheetSelect.value = "Zespół"; loadBtn.click(); });
    await page.waitForFunction(() => currentSheetName === "Zespół" && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 15000 });
    await sleep(500);
    const z = await page.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1));
    await rowHead(page, z[0]).click();
    await rowHead(page, z[z.length - 1]).click({ modifiers: ["Shift"] });
    await page.keyboard.press("ControlOrMeta+Minus");
    await sleep(1200);
    const z2 = await page.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1));
    ok("7. tabela: odmowa z komunikatem, dane bez zmian", /co najmniej jeden wiersz/.test(await toasts(page)) && z2.length === z.length, { t: await toasts(page), z, z2 });

    // 8. Podgląd: bez wstaw/usuń
    await page.evaluate(() => sheetEditUi.setMode("view"));
    await sleep(200);
    await page.locator("#dataTable tbody tr[data-row-key]").nth(1).locator("td[data-col-index='1']").click({ button: "right" });
    await sleep(200);
    const cm8 = await page.locator(".cell-menu-item.cmi-ins-row-above").count();
    await page.keyboard.press("Escape");
    await rowHead(page, z[1]).click({ button: "right" });
    await sleep(200);
    ok("8. Podgląd: brak wstaw/usuń w menu", cm8 === 0 && (await page.locator("#rowOpsMenu").isHidden()), { cm8 });

    ok("komputer: bez błędów strony", errors.length === 0, errors);
    await context.close();
  }

  // ── telefon ─────────────────────────────────────────────────────────────────
  {
    const { context, page, errors } = await open({ width: 390, height: 844 }, { hasTouch: true, isMobile: ENGINE === "chromium" });
    const before = await rowsAt(page);
    const head = rowHead(page, 7);
    await head.scrollIntoViewIfNeeded();
    const box = await head.boundingBox();
    await page.evaluate(({ x, y }) => {
      const el = document.elementFromPoint(x, y);
      const fake = (type, touches) => { const ev = new Event(type, { bubbles: true, cancelable: true }); Object.defineProperty(ev, "touches", { value: touches }); return ev; };
      el.dispatchEvent(fake("touchstart", [{ clientX: x, clientY: y }]));
      window.__lpEl = el; window.__lpFake = fake;
    }, { x: box.x + box.width / 2, y: box.y + box.height / 2 });
    await sleep(700);
    await page.evaluate(() => { window.__lpEl.dispatchEvent(window.__lpFake("touchend", [])); window.__lpEl.click(); });
    await sleep(200);
    const m9 = await page.$$eval("#rowOpsMenu:not([hidden]) .ro-mi", (els) => els.map((e) => ({ t: e.textContent.trim(), h: Math.round(e.getBoundingClientRect().height) })));
    ok("9. telefon: przytrzymanie numeru wiersza → menu (3 pozycje, ≥ 44 px)", m9.length === 3 && m9.every((x) => x.h >= 44), m9);
    await page.locator("#rowOpsMenu .ro-ins-row-below").tap();
    await settle(page);
    const r9 = await rowsAt(page);
    ok("9. telefon: „Wstaw wiersz poniżej” — pusty wiersz 8", r9[8] === "" && r9[7] === before[7] && r9[9] === before[8], { r9 });
    ok("telefon: bez błędów strony", errors.length === 0, errors);
    await context.close();
  }

  await browser.close();
  if (fails.length) { console.log(`❌ row-ops (${ENGINE}): ${fails.length} błędów`); fails.forEach((x) => console.log("  ✗", x)); process.exit(1); }
  console.log(`✅ row-ops (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });
