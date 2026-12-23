// dark-sheet-playwright.js — CIEMNY MOTYW: ciemnieje interfejs, arkusz zostaje jak w jasnym (2026-12-22).
//   ENGINE=webkit, MOBILE=1 (390 px) node scripts/dark-sheet-playwright.js
//
// Pilnuje:
//   1. każda komórka ma w obu motywach te same style (tło, tekst, ramki, gradient, reguły, [Czerwony], siatka),
//      także zaznaczona, w zakresie, w edycji, w skupionym wierszu i przy wyróżnianiu wyników; zmiana bez przeładowania;
//   2. litery kolumn i numery wierszy są w ciemnym motywie ciemne i KRYJĄCE (pod nimi jest biały arkusz);
//   3. kolory z pliku są dokładne: czarna ramka czarna, granatowy tekst granatowy;
//   4. podpowiedź z listy pod edytowaną komórką jest czytelna w ciemnym motywie;
//   5. data pokazuje się cała, gdy kolumna ma ≥ 4 px zapasu, a ### dopiero w węższej (wyrocznia Excela, cell-spill.js).
//   6. między zamrożonymi kolumnami nie ma szpary, przez którą widać biały spód tabeli.
//   7. numer wiersza nagłówka nie odjeżdża przy przewijaniu w bok (zostawała jasna dziura w ciemnym pasie).
//   8. zamrożone kolumny i nagłówek bez wypełnienia są białe jak zwykłe komórki (były kremowe), wypełnienia zostają.
// Próbkę robi openpyxl z .venv (scripts/check.sh go przygotowuje).

const { execFileSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");
const playwright = require("playwright");
require("./evaluate-reply.cjs");
const tableSettled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = !!process.env.MOBILE;

const PY = `
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, Font, GradientFill, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
wb = Workbook(); ws = wb.active; ws.title = "Kolory"
ws.append(["Nr", "Osoba", "Status", "Kwota", "Data", "Uwagi"])
for n in range(1, 31):
    ws.append([n, f"Osoba {n}", ["Nowe", "W toku"][n % 2], (-1) ** n * n * 10, dt.datetime(2026, 9, 13), None])
    ws.cell(n + 1, 4).number_format = "0;[Red]-0"
    ws.cell(n + 1, 5).number_format = "yyyy-mm-dd hh:mm:ss"
    if n % 2: ws.cell(n + 1, 1).fill = PatternFill("solid", fgColor="FFD9D9D9")
ws["B3"].font = Font(color="FF1F3864")
ws["B4"].font = Font(color="FF000000"); ws["B4"].fill = PatternFill("solid", fgColor="FFFFFF00")
ws["B5"].fill = GradientFill(stop=("FFFFFFFF", "FF4472C4"))
black = Side(style="thick", color="FF000000"); auto = Side(style="thin")
ws["B6"].border = Border(left=black, right=black, top=auto, bottom=auto)
ws.conditional_formatting.add("D2:D31", CellIsRule(operator="greaterThan", formula=["200"], fill=PatternFill("solid", bgColor="FFF8CBAD"), font=Font(color="FF9C0006")))
dv = DataValidation(type="list", formula1='"Nowe,W toku"', allow_blank=True); dv.add("C2:C31"); ws.add_data_validation(dv)
wb.save(sys.argv[1])
`;

(async () => {
  const fails = [];
  const ok = (name, good, detail) => {
    console.log(`${good ? "✓" : "✗"} ${name}${good ? "" : ` — ${JSON.stringify(detail)}`}`);
    if (!good) fails.push(name);
  };
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "swb-dark-"));
  const file = path.join(dir, "kolory.xlsx");
  execFileSync(path.join(__dirname, "..", ".venv", "bin", "python"), ["-c", PY, file]);

  const browser = await playwright[ENGINE].launch();
  try {
    const ctx = await browser.newContext({ serviceWorkers: "block", reducedMotion: "reduce", colorScheme: "dark",
      ...(MOBILE ? { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true } : { viewport: { width: 1280, height: 820 } }) });
    await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    const p = await ctx.newPage();
    p.setDefaultTimeout(15000);
    const errors = [];
    p.on("pageerror", (e) => errors.push(e.message));
    await p.goto(APP_URL, { waitUntil: "load" });
    await p.evaluate(() => document.getElementById("heroSplash")?.remove());
    await p.setInputFiles("#fileInput", file);
    await p.waitForSelector("#dataTable tbody tr[data-row-index]");
    await tableSettled(p);
    await p.evaluate(() => sheetEditUi.setMode("edit"));

    // style komórek i nagłówków w podanym motywie, po zakończeniu przejść kolorów
    const read = (theme) => p.evaluate(async (theme) => {
      applyThemePref(theme, false);
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      tableWrapEl.getAnimations({ subtree: true }).forEach((a) => { if (a.effect.getComputedTiming().endTime !== Infinity) a.finish(); });
      const look = (el, pseudo) => { const s = getComputedStyle(el, pseudo); return [s.color, s.backgroundColor, s.backgroundImage, s.borderTop, s.borderRight, s.borderBottom, s.borderLeft, s.boxShadow, s.opacity].join(" | "); };
      const cells = [...document.querySelectorAll("#dataTable tbody td:not(.row-head, .ghost-head), #dataTable tr.header-row th:not(:first-child), #dataTable input, #tableWrap .fill-handle")];
      const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
      const heads = [...document.querySelectorAll("#dataTable .guide-row th, #dataTable tbody :is(.row-head, .ghost-head), #dataTable thead th:first-child")].map((el) => {
        const s = getComputedStyle(el);
        const layers = [s.backgroundColor, ...(s.backgroundImage.match(/(?:rgba?|color)\([^)]*\)/g) || [])];
        cx.clearRect(0, 0, 1, 1);
        for (const c of layers) { cx.fillStyle = c; cx.fillRect(0, 0, 1, 1); }
        const [r, , , a] = cx.getImageData(0, 0, 1, 1).data;
        cx.fillStyle = s.color;
        cx.fillRect(0, 0, 1, 1);
        return { cls: `${el.className} ${el.parentElement.className}`, r, a, opacity: +s.opacity, text: cx.getImageData(0, 0, 1, 1).data[0] };
      });
      return { cells: [getComputedStyle(tableWrapEl).backgroundColor].concat(cells.map((el) => `${el.className} ${look(el)} ${look(el, "::after")}`)), heads };
    }, theme);
    const compare = async (name) => {
      const light = await read("light");
      const dark = await read("dark");
      const at = light.cells.findIndex((v, i) => v !== dark.cells[i]);
      ok(`1. ${name}: komórki takie same w obu motywach (${light.cells.length})`, light.cells.length > 50 && light.cells.length === dark.cells.length && at < 0, [light.cells[at], dark.cells[at]]);
      const bad = dark.heads.filter((h) => h.r > 90 || h.a < 250 || h.opacity < 1 || h.text < h.r + 35);
      ok(`2. ${name}: litery i numery ciemne, kryjące i czytelne (${dark.heads.length})`, dark.heads.length > 10 && !bad.length, bad.slice(0, 3));
    };
    const select = (kind, r0, c0, r1, c1) => p.evaluate(([kind, r0, c0, r1, c1]) => {
      const key = (i) => getRowSelectionKey(viewRows[i]);
      setSelectionKind(kind, { repaint: false });
      setFocusedCell(key(r0), c0, { scroll: false });
      setSelectedCell(key(r1), c1, { scroll: false });
    }, [kind, r0, c0, r1, c1]);
    const present = async (sel) => ok(`   (stan „${sel}” jest na ekranie)`, await p.locator(sel).count() > 0, sel);

    await compare("arkusz");
    const exact = await p.evaluate(() => {
      const td = (r) => getComputedStyle(document.querySelector(`#dataTable tbody tr[data-row-index="${r - 1}"] td[data-col-index="1"]`));
      return [td(3).color, td(6).borderLeftColor, td(6).borderTopColor];
    });
    ok("3. kolory z pliku dokładne (granatowy tekst, czarne ramki)", exact.join() === "rgb(31, 56, 100),rgb(0, 0, 0),rgb(0, 0, 0)", exact);

    await select("cell", 1, 0, 5, 2);
    await tableSettled(p);
    await present("#dataTable td.cell-in-range");
    await compare("zakres");

    await p.keyboard.press("Escape");
    await p.evaluate(() => { setSelectionKind("row", { repaint: false }); setFocusedCell(getRowSelectionKey(viewRows[2]), 1, { scroll: false }); });
    await present("#dataTable tr.row-focused");
    await compare("skupiony wiersz");

    await p.evaluate(() => document.querySelectorAll(".toast").forEach((el) => el.remove()));
    await p.locator('#dataTable tbody tr[data-row-index="3"] td[data-col-index="2"]').dblclick();
    await p.waitForSelector("input.cell-editor");
    await p.waitForSelector(".cell-suggest-item-exact");
    await compare("edycja");
    const ratio = await p.evaluate(() => {
      const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
      const lum = (el, prop) => { cx.fillStyle = getComputedStyle(el)[prop]; cx.fillRect(0, 0, 1, 1); const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; const [r, g, b] = cx.getImageData(0, 0, 1, 1).data; return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
      const item = document.querySelector(".cell-suggest-item-exact");
      const [a, b] = [lum(item, "backgroundColor"), lum(item.querySelector(".cell-suggest-typed") || item, "color")];
      return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
    });
    ok("4. podpowiedź z listy czytelna w ciemnym motywie (≥ 4,5:1)", ratio >= 4.5, ratio);
    await p.keyboard.press("Escape");
    await p.keyboard.press("Escape");

    // ułamkowe szerokości: przez szparę między zamrożonymi kolumnami prześwitywał biały spód tabeli
    const gaps = await p.evaluate(async () => {
      [90.4, 100.4, 110.4].forEach((w, i) => { manualColumnWidths[i] = w; });
      for (const i of [3, 4, 5]) manualColumnWidths[i] = 400;
      setFrozenColCount(2);
      freezeFirstColEl.checked = true;
      applyFreezeFirstColumn();
      scheduleViewRefresh({ table: true, immediate: true });
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(r))));
      tableWrapEl.scrollLeft = 150;
      const boxes = [...document.querySelectorAll("#dataTable .guide-row th")].slice(0, 3).map((el) => el.getBoundingClientRect());
      const out = { frozen: getFrozenColCount(), widths: boxes.map((b) => b.width), gaps: boxes.slice(1).map((b, i) => b.left - boxes[i].right) };
      tableWrapEl.scrollLeft = 0;
      freezeFirstColEl.checked = false;
      setFrozenColCount(1);
      applyFreezeFirstColumn();
      return out;
    });
    ok("6. zamrożone kolumny stykają się bez szpary", gaps.frozen === 2 && gaps.widths.some((w) => w % 1 > 0.05) && gaps.gaps.every((g) => Math.abs(g) < 0.1), gaps);

    // 8. komórka bez wypełnienia jest po zamrożeniu tak samo biała jak sąsiednie, a wypełnienie z pliku zostaje
    for (const theme of ["light", "dark"]) {
      const c = await p.evaluate(async (theme) => {
        applyThemePref(theme, false);
        setFrozenColCount(2);
        freezeFirstColEl.checked = freezeHeadersEl.checked = true;
        applyFreezeFirstColumn(); applyFreezeHeaders();
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => requestAnimationFrame(r))));
        tableWrapEl.getAnimations({ subtree: true }).forEach((a) => { if (a.effect.getComputedTiming().endTime !== Infinity) a.finish(); });
        const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
        // kolor widoczny na ekranie: tła od arkusza do komórki, jedno na drugim
        const seen = (sel) => {
          const up = [];
          for (let el = document.querySelector(`#dataTable ${sel}`); el; el = el === tableWrapEl ? null : el.parentElement) up.unshift(getComputedStyle(el).backgroundColor);
          for (const x of up) { cx.fillStyle = x; cx.fillRect(0, 0, 1, 1); }
          return [...cx.getImageData(0, 0, 1, 1).data].slice(0, 3);
        };
        const at = (r, col) => `tbody tr[data-row-index="${r}"] td[data-col-index="${col}"]`;
        const out = { frozen: getFrozenColCount(), plain: seen(at(8, 5)), first: seen(at(8, 0)), second: seen(at(8, 1)), head: seen('tr.header-row th[data-col-index="1"]'), headFar: seen('tr.header-row th[data-col-index="4"]'), fillA: seen(at(9, 0)), fillB: seen(at(3, 1)) };
        freezeFirstColEl.checked = false;
        setFrozenColCount(1);
        applyFreezeFirstColumn();
        return out;
      }, theme);
      const same = (x) => x.every((v, i) => Math.abs(v - c.plain[i]) <= 1);
      ok(`8. ${theme}: zamrożone kolumny i nagłówek bez wypełnienia białe jak zwykłe komórki`, c.frozen === 2 && Math.min(...c.plain) >= 250 && [c.first, c.second, c.head, c.headFar].every(same), c);
      ok(`8. ${theme}: wypełnienia z pliku w zamrożonych kolumnach zostają`, c.fillA.join() === "217,217,217" && c.fillB.join() === "255,255,0", c);
    }

    const headNo = await p.evaluate(async () => {
      freezeHeadersEl.checked = false;
      applyFreezeHeaders();
      tableWrapEl.scrollLeft = 150;
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      const x = (sel) => document.querySelector(`#dataTable ${sel}`).getBoundingClientRect().left;
      const out = { scrolled: tableWrapEl.scrollLeft, header: x("tr.header-row th:first-child"), row: x("tbody td.row-head") };
      tableWrapEl.scrollLeft = 0;
      return out;
    });
    ok("7. po przewinięciu w bok numer wiersza nagłówka zostaje po lewej jak inne numery", headNo.scrolled > 100 && Math.abs(headNo.header - headNo.row) < 1, headNo);

    // zapas mierzony od szerokości tekstu, więc test nie zależy od czcionek systemu
    const spare = async (px) => {
      await p.evaluate((px) => {
        const td = document.querySelector('#dataTable tbody tr[data-row-index="3"] td[data-col-index="4"]');
        const cs = getComputedStyle(td);
        const cx = document.createElement("canvas").getContext("2d");
        cx.font = window.__dateFont = window.__dateFont || `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
        for (const i of [0, 1, 2, 3, 5]) manualColumnWidths[i] = 400; // tabela szersza niż okno — kolumny się nie rozciągają
        manualColumnWidths[4] = cx.measureText(td.textContent).width + px * parseFloat(cs.getPropertyValue("--table-zoom"));
        scheduleViewRefresh({ table: true, immediate: true });
        swbSpill.invalidate();
      }, px);
      await tableSettled(p);
      return p.evaluate(() => { const td = document.querySelector('#dataTable tbody tr[data-row-index="3"] td[data-col-index="4"]'); return { hash: td.classList.contains("cell-hash"), cut: td.scrollWidth > td.clientWidth, w: td.getBoundingClientRect().width }; });
    };
    const fits = await spare(5);
    ok("5. data z 5 px zapasu widoczna w całości", !fits.hash && !fits.cut, fits);
    const tight = await spare(2);
    ok("5. data z 2 px zapasu → ###", tight.hash, tight);

    await p.evaluate(() => {
      quickSearchActionEl.value = "highlight"; quickSearchActionEl.dispatchEvent(new Event("change", { bubbles: true }));
      const q = /** @type {HTMLInputElement} */ (document.getElementById("quickSearch")); q.value = "Osoba 7"; q.dispatchEvent(new Event("input", { bubbles: true }));
      document.getElementById("quickSearchBtn").click();
    });
    await p.waitForSelector("#dataTable tr.row-matched");
    await tableSettled(p);
    await present("#dataTable tr.row-unmatched");
    await compare("wyróżnione wyniki");
    ok("bez błędów strony", !errors.length, errors);
  } finally {
    await browser.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
  console.log(fails.length ? `\n✗ ${fails.length} błędów (${ENGINE}${MOBILE ? " 390" : ""})` : `\nOK (${ENGINE}${MOBILE ? " 390" : ""})`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${e.stack}`); process.exit(1); });
