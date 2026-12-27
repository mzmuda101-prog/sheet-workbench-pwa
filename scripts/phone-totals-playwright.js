// phone-totals-playwright.js — telefon: sumy na dolnym pasku (Σ) zajmują cały pasek, a karty arkuszy znikają do zamknięcia.
//   node scripts/phone-totals-playwright.js     ENGINE=webkit …
// 390×844 (jasny i ciemny), obrót do 844×390, klawiatura, arkusz bez liczb; iPad i komputer bez Σ.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `sumy na telefonie (${ENGINE})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 150000).unref();

const SHEETS = ["Dane", "Styczeń 2026", "Luty 2026", "Marzec 2026", "Kwiecień 2026", "Maj 2026", "Podsumowanie roczne"];
function fixture() {
  const wb = XLSX.utils.book_new();
  const rows = [["Pozycja", "Kwota netto", "Kwota brutto", "Koszt transportu", "Rabat udzielony"]];
  for (let i = 1; i <= 20; i++) rows.push([`Towar ${i}`, i, i * 1000000, i * 123456789, i * 987654321]);
  for (const n of SHEETS) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), n);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Imię", "Miasto"], ["Ala", "Łódź"], ["Olek", "Gdynia"]]), "Bez liczb");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const errors = [];
  async function open(viewport, { touch = true, dark = false } = {}) {
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport, hasTouch: touch, isMobile: touch, colorScheme: dark ? "dark" : "light" });
    const page = await context.newPage();
    page.setDefaultTimeout(20000);
    page.on("pageerror", (e) => errors.push(e.message));
    await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    await page.goto(APP_URL);
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
    await page.addStyleTag({ content: ".toast-container { display: none !important; }" }); // „Wczytano…” na chwilę staje nad paskiem w poziomie
    await page.setInputFiles("#fileInput", { name: "sumy.xlsx", mimeType: "application/octet-stream", buffer: fixture() });
    await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
    await page.evaluate(() => setSidebarOpen(false));
    return page;
  }
  // co widać na dolnym pasku i gdzie
  const foot = (page) => page.evaluate(async () => {
    const moving = ["statsToggle", "cellStatsBar"].map((id) => document.getElementById(id));
    while (moving.some((el) => el.matches(":active") || el.getAnimations().length)) await new Promise((r) => requestAnimationFrame(r)); // wciśnięcie i wejście paska
    const box = (el) => { const r = el?.getBoundingClientRect(); return r?.width ? { x: Math.round(r.x), y: Math.round(r.y), w: Math.round(r.width), h: Math.round(r.height) } : null; };
    const f = document.getElementById("tableFoot"), b = document.getElementById("statsToggle"), s = document.getElementById("cellStatsBar");
    const bb = box(b);
    // pole dotyku 44×44 wokół środka przycisku: rogi i środek trafiają w przycisk, nie w tabelę ani rząd poleceń
    const r = b.getBoundingClientRect();
    const miss = !bb ? ["brak przycisku"] : [[0, 0], [-21, -21], [21, -21], [-21, 21], [21, 21]].filter(([dx, dy]) => !b.contains(document.elementFromPoint(r.x + r.width / 2 + dx, r.y + r.height / 2 + dy)));
    return {
      foot: box(f), sums: box(s), btn: bb, tabs: box(document.getElementById("sheetTabs")), list: box(document.getElementById("heroSheetBtn")),
      shown: [...f.children].filter((e) => box(e)).map((e) => e.id || e.className),
      name: b.getAttribute("aria-label"), expanded: b.getAttribute("aria-expanded"),
      miss, inView: !!bb && bb.x >= 0 && bb.x + bb.w <= innerWidth && bb.y + bb.h <= innerHeight,
      icon: [...b.children].filter((e) => box(e)).map((e) => e.getAttribute("class")).join(),
    };
  });
  // liczba na pasku (etykieta → wartość); czeka, aż pasek dojdzie do `want`
  const reaches = (page, label, want) => page.waitForFunction(([label, want]) => {
    const chip = [...document.querySelectorAll("#cellStatsBar .cell-stat")].find((e) => e.querySelector(".cell-stat-label").textContent === label);
    if (!chip || document.getElementById("cellStatsBar").getAttribute("aria-busy") === "true") return false;
    const text = chip.querySelector("number-flow")?.getAttribute("aria-label") || chip.querySelector(".cell-stat-value").textContent;
    return Number(text.replace(/[\s\u00a0\u202f]/g, "").replace(",", ".")) === want;
  }, [label, want], { timeout: 5000 }).then(() => true, () => false);
  const pick = (page, a, b = a) => page.evaluate(([a, b]) => {
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(a)); if (b !== a) setSelectedCell(...at(b));
  }, [a, b]);
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const checkOpen = (name, closed, f) => {
    ok(`${name}: na pasku tylko sumy i zamknięcie`, same([...f.shown].sort(), ["cellStatsBar", "statsToggle"]), f.shown);
    ok(`${name}: sumy zajmują cały pasek`, f.sums && f.sums.w >= f.foot.w - f.btn.w - 24, f);
    ok(`${name}: zamknięcie w miejscu Σ, nic nie skacze`, same(f.btn, closed.btn) && same(f.foot, closed.foot), { closed, f });
    ok(`${name}: cel dotykowy co najmniej 44 px, na ekranie, nieprzykryty`, f.miss.length === 0 && f.inView, f);
    ok(`${name}: krzyżyk i nazwa „Zamknij sumy”`, f.icon === "stats-x" && f.name === "Zamknij sumy" && f.expanded === "true", f);
  };
  const checkClosed = (name, f) => {
    ok(`${name}: sumy zamknięte, widać Σ`, !f.sums && f.icon === "stats-sigma" && f.name === "Pokaż sumy" && f.expanded === "false", f);
    ok(`${name}: Σ ma co najmniej 44 px`, f.miss.length === 0 && f.inView, f);
  };

  for (const dark of [false, true]) {
    const t = `telefon${dark ? " ciemny" : ""}`;
    const page = await open({ width: 390, height: 844 }, { dark });
    const closed = await foot(page);
    checkClosed(t, closed);
    ok(`${t}: karty arkuszy zajmują resztę paska`, closed.tabs?.w > closed.foot.w * 0.6, closed);
    await page.tap("#statsToggle");
    checkOpen(t, closed, await foot(page));
    if (dark) {
      const c = await page.evaluate(() => {
        const lum = (s) => { const [r, g, b] = s.match(/[\d.]+/g).map(Number).map((v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
        const bar = document.getElementById("cellStatsBar");
        const ctx = document.createElement("canvas").getContext("2d");
        const flat = (col) => { ctx.fillStyle = "#000"; ctx.fillRect(0, 0, 1, 1); ctx.fillStyle = col; ctx.fillRect(0, 0, 1, 1); return `${ctx.getImageData(0, 0, 1, 1).data.slice(0, 3)}`; };
        const bg = lum(flat(getComputedStyle(bar).backgroundColor));
        return [".cell-stat-label", ".cell-stat-value"].map((s) => { const l = lum(flat(getComputedStyle(bar.querySelector(s)).color)); return +((Math.max(l, bg) + 0.05) / (Math.min(l, bg) + 0.05)).toFixed(2); });
      });
      ok(`${t}: sumy czytelne (kontrast co najmniej 4,5)`, c.every((v) => v >= 4.5), c);
      await page.context().close();
      continue;
    }

    // zaznaczanie nie zamyka sum, a liczby idą za zaznaczeniem i za zmianą danych
    ok("suma kolumny po otwarciu", await reaches(page, "Σ Kwota netto", 210));
    await page.evaluate(() => { const s = document.getElementById("cellStatsBar"); s.scrollLeft = s.scrollWidth; });
    ok("długie sumy: ostatnia cała widoczna po przewinięciu", await page.evaluate(() => {
      const b = document.getElementById("cellStatsBar").getBoundingClientRect(), l = document.querySelector("#cellStatsBar .cell-stat:last-child").getBoundingClientRect();
      return document.getElementById("cellStatsBar").scrollLeft > 0 && l.left >= b.left && l.right <= b.right;
    }));
    await pick(page, "B2", "B5");
    ok("zaznaczony zakres: suma zakresu", await reaches(page, "Suma", 10));
    ok("nowe zaznaczenie czyta się od pierwszej liczby", await page.evaluate(() => document.getElementById("cellStatsBar").scrollLeft === 0));
    await pick(page, "B2", "B7");
    ok("większy zakres: nowa suma", await reaches(page, "Suma", 21));
    await page.evaluate(() => { sheetEditUi.setMode("edit"); writeCellFromInput(currentDisplayModel, getRowByKey("wide:1"), 1 - currentStartCol, "101"); setDirtyState(true); renderActiveTable(); });
    ok("zmiana danych: suma na bieżąco", await reaches(page, "Suma", 121));
    checkOpen("po zaznaczaniu i zmianie danych", closed, await foot(page));

    // obrót z otwartymi sumami i z powrotem
    await page.setViewportSize({ width: 844, height: 390 });
    await page.waitForFunction(() => document.body.classList.contains("rb-on"));
    await settled(page);
    const wide = await foot(page);
    await page.tap("#statsToggle");
    const wideClosed = await foot(page);
    checkClosed("poziomo", wideClosed);
    ok("poziomo: wraca przycisk arkuszy", !!wideClosed.list, wideClosed);
    checkOpen("poziomo", wideClosed, wide);
    await page.setViewportSize({ width: 390, height: 844 });
    await page.waitForFunction(() => document.body.classList.contains("ph-on"));
    await settled(page);

    // klawiatura: ten sam przycisk otwiera i zamyka, fokus zostaje, strzałki przewijają sumy, a nie tabelę
    await pick(page, "B2");
    ok("jedna komórka: znów sumy kolumn", await reaches(page, "Σ Kwota netto", 310));
    await page.focus("#statsToggle");
    await page.keyboard.press("Enter");
    checkOpen("klawiatura Enter", closed, await foot(page));
    ok("fokus zostaje na przycisku", await page.evaluate(() => document.activeElement?.id === "statsToggle"));
    const bar = page.getByRole("group", { name: "Sumy", exact: true });
    await bar.focus();
    const cellBefore = await page.evaluate(() => JSON.stringify(focusedCellState));
    await page.keyboard.press("ArrowRight");
    ok("strzałka przewija sumy, zaznaczenie stoi", await page.evaluate((c) => document.getElementById("cellStatsBar").scrollLeft > 0 && JSON.stringify(focusedCellState) === c, cellBefore));

    // arkusz bez liczb: komunikat zamiast pustego paska
    await page.evaluate(() => { sheetSelect.value = "Bez liczb"; loadBtn.click(); });
    await page.waitForFunction(() => currentSheetName === "Bez liczb" && document.getElementById("cellStatsBar").classList.contains("hidden"));
    await settled(page);
    ok("bez liczb: komunikat i zamknięcie", await page.getByText("Brak liczb do zsumowania").isVisible() && (await foot(page)).shown.length === 2, await foot(page));
    await page.focus("#statsToggle");
    await page.keyboard.press("Space");
    const back = await foot(page);
    checkClosed("klawiatura Spacja", back);
    ok("po zamknięciu karty wracają", !!back.tabs && !!back.list, back);
    await page.context().close();
  }

  // iPad i komputer: sumy obok kart jak dotąd, bez Σ — także z wyborem zapamiętanym na telefonie
  for (const [name, viewport, touch] of [["iPad pionowo", { width: 820, height: 1180 }, true], ["iPad poziomo", { width: 1180, height: 820 }, true], ["komputer", { width: 1440, height: 900 }, false]]) {
    const page = await open(viewport, { touch });
    await page.evaluate(() => document.body.classList.add("ph-stats-on"));
    const f = await foot(page);
    ok(`${name}: bez Σ, sumy i arkusze razem`, !f.btn && !!f.sums && !!f.list, f);
    await page.context().close();
  }

  ok("brak błędów strony", errors.length === 0, errors);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} porażek` : `${LABEL}: wszystko przeszło`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });
