// excel-parity-styles-playwright.js — kolory, zawijanie i daty jak w Excelu (scripts/fixtures/excel-parity-styles.xlsx).
//
// Zgłoszenie 2026-11-01 (plik „zadania i przywileje…”, runda 2 porównania z Excelem):
//   1. Wypełnienie gradientowe nie przesuwa kolorów dalszych komórek. SheetJS przy <gradientFill>
//      dokładał dwa puste wpisy do listy wypełnień — żółte FFFF99 wychodziło szare, C00000 znikało.
//   2. Kolor czcionki z palety (color indexed="2") jest czerwony. SheetJS psuł rgb na „ff00”.
//   3. „Zawijaj tekst” w wierszu nad nagłówkiem zawija (Wymiary z Excela).
//   4. Format „[$-415]d/mmm/yyyy;@” wygląda jak w polskim Excelu: „8.wrz.2026” (wyrocznia AppleScript).
// Runda 3 (zrzut użytkownika — scalone notatki pod grafikiem):
//   5. Scalona notatka z „Zawijaj tekst” zawija się, ma szare tło z palety (fgColor indexed=22 — SheetJS
//      go gubił) i ramki: górną z kotwicy, dolną z ostatniego wiersza scalenia (SheetJS nie czytał ramek).
//   6. Tabela Excela TableStyleMedium19: pierwszy wiersz danych D9D9D9, drugi bez; nagłówek w kolorze
//      akcentu 4 z białym pogrubionym tekstem (wyrocznia: display format, „Obieg terenów”).
//  10. Wspólna krawędź (dół B3 i góra B4, obie medium) rysowana raz — jak w Excelu.
//   8. Czcionka spoza systemu jak w Excelu na Macu (wyrocznia 2026-11-02): zwykła → Times, pogrubiona → Helvetica.
//   9. Tekst w skali Excela na Macu: 1 pt = 1 px (Calibri 11 → 11 px), „Zawijaj tekst” w zwykłej komórce działa.
//   7. Arkusz zapisany w 150% otwiera się w 150% (szerokości kolumn rosną razem z nim), powrót = 100%.
//
// Fixture generuje openpyxl: .venv/bin/python scripts/fixtures/make-excel-parity-styles.py
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/), np. `npm run serve:test`.

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE === "webkit" ? webkit : chromium;
const FILE = path.join(__dirname, "fixtures", "excel-parity-styles.xlsx");

async function run() {
  const browser = await ENGINE.launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 800 } });
  await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
  await page.setInputFiles("#fileInput", FILE);
  await page.waitForFunction(() => currentSheetName === "Style" && baseRows.length > 0, null, { timeout: 20000 });
  await page.waitForTimeout(600);

  const failures = [];
  const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

  const got = await page.evaluate(() => {
    const find = (t) => [...document.querySelectorAll("#dataTable td")].find((td) => td.textContent.trim() === t);
    const cs = (td) => (td ? getComputedStyle(td) : null);
    const pre = [...document.querySelectorAll("#dataTable thead tr.pre-row td.pre-cell")].find((td) => td.textContent.startsWith("Aktualizacja"));
    return {
      header: currentHeaderRow,
      yellow: cs(find("żółte"))?.backgroundColor,
      red: cs(find("czerwone"))?.backgroundColor,
      preColor: cs(pre)?.color,
      preWrap: cs(pre)?.whiteSpace,
      preLines: pre ? Math.round(pre.scrollHeight / parseFloat(cs(pre).lineHeight || "14")) : 0,
      dates: [...document.querySelectorAll('#dataTable tbody td[data-col-index="0"]')].map((td) => td.textContent.trim()).slice(0, 3),
    };
  });
  ok("nagłówek w wierszu 3 (wiersz 1 nad nim)", got.header === 3, got.header);
  ok("żółte FFFF99 po gradiencie", /255, 255, 153/.test(got.yellow || ""), got.yellow);
  ok("czerwone C00000 po gradiencie", /192, 0, 0/.test(got.red || ""), got.red);
  ok("kolor czcionki indexed=2 = czerwony", /255, 0, 0/.test(got.preColor || ""), got.preColor);
  ok("„Zawijaj tekst” nad nagłówkiem zawija", got.preWrap === "normal" && got.preLines >= 2, [got.preWrap, got.preLines]);
  ok("data jak polski Excel (8.wrz.2026)", got.dates[0] === "8.wrz.2026" && got.dates[1] === "15.wrz.2026" && got.dates[2] === "22.wrz.2026", got.dates);

  const note = await page.evaluate(() => {
    const td = [...document.querySelectorAll("#dataTable tbody td")].find((x) => x.textContent.startsWith("Obaj"));
    const c = td && getComputedStyle(td);
    return td && { ws: c.whiteSpace, bg: c.backgroundColor, bt: c.borderTopWidth, bb: c.borderBottomWidth, align: c.textAlign, fits: td.scrollHeight <= td.clientHeight + 2 };
  });
  ok("scalona notatka zawija się i mieści", note && note.ws === "normal" && note.fits && note.align === "center", note);
  ok("scalona notatka: szare tło z palety (indexed 22)", note && /192, 192, 192/.test(note.bg), note && note.bg);
  ok("scalona notatka: ramka górna gruba, dolna z ostatniego wiersza", note && note.bt === "2px" && note.bb === "1px", note);

  const fonts = await page.evaluate(() => {
    const ff = (t) => { const td = [...document.querySelectorAll("#dataTable tbody td")].find((x) => x.textContent.trim() === t); return td && getComputedStyle(td).fontFamily; };
    return { regular: ff("Osoba 001"), bold: ff("Osoba 002") };
  });
  ok("nieznana czcionka zwykła → szeryfowa (Times)", /Times/.test(fonts.regular || "") && !/Helvetica/.test(fonts.regular || ""), fonts);
  ok("nieznana czcionka pogrubiona → bezszeryfowa (Helvetica)", /Helvetica/.test(fonts.bold || ""), fonts);
  const scale = await page.evaluate(() => {
    const find = (t) => [...document.querySelectorAll("#dataTable tbody td")].find((x) => x.textContent.trim().startsWith(t));
    const plain = find("x1"), wrapped = find("opis zawijany");
    return { fs: plain && getComputedStyle(plain).fontSize, wrap: wrapped && getComputedStyle(wrapped).whiteSpace };
  });
  ok("tekst w skali Excela (11 pt = 11 px)", scale.fs === "11px", scale);
  ok("„Zawijaj tekst” z pliku w zwykłej komórce", scale.wrap === "normal", scale);
  const pill = await page.evaluate(() => { const b = document.getElementById("excelLayoutToggle"); return { text: b.textContent.trim(), pressed: b.getAttribute("aria-pressed") }; });
  ok("przełącznik „Układ jak w Excelu” bez „: ON”", pill.text === "Układ jak w Excelu" && pill.pressed === "true", pill);

  const widthAt100 = await page.evaluate(() => document.querySelector('#dataTable thead tr.header-row th[data-col-index="0"]').getBoundingClientRect().width);
  await page.evaluate(() => { sheetSelect.value = "Tabela"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Tabela" && baseRows.length > 0);
  await page.waitForTimeout(700);
  const tab = await page.evaluate(() => {
    const bg = (r) => getComputedStyle(document.querySelector(`#dataTable tbody tr[data-row-index="${r}"] td[data-col-index="1"]`)).backgroundColor;
    const cellB = (r) => document.querySelector(`#dataTable tbody tr[data-row-index="${r}"] td[data-col-index="1"]`);
    const th = document.querySelector('#dataTable thead tr.header-row th[data-col-index="1"]');
    return { head: th && [getComputedStyle(th).backgroundColor, getComputedStyle(th).color, getComputedStyle(th).fontWeight], accent4: swbThemeColors(workbook)[7],
      b3bottom: getComputedStyle(cellB(2)).borderBottomWidth, b4top: getComputedStyle(cellB(3)).borderTopWidth,
      zoom: zoomLevelEl.value, b2: bg(1), b3: bg(2), b4: bg(3), wB: document.querySelector('#dataTable thead tr.header-row th[data-col-index="1"]').getBoundingClientRect().width };
  });
  ok("tabela: pasek w 1. i 3. wierszu danych (D9D9D9)", /217, 217, 217/.test(tab.b2) && /217, 217, 217/.test(tab.b4), tab);
  ok("tabela: 2. wiersz danych bez paska", !/217, 217, 217/.test(tab.b3), tab);
  const hex = (rgb) => "#" + (rgb.match(/\d+/g) || []).slice(0, 3).map((v) => (+v).toString(16).padStart(2, "0")).join("").toUpperCase();
  ok("tabela: nagłówek w kolorze akcentu 4, biały pogrubiony", tab.head && hex(tab.head[0]) === String(tab.accent4).toUpperCase() && /255, 255, 255/.test(tab.head[1]) && tab.head[2] === "700", tab);
  ok("wspólna krawędź medium narysowana raz", tab.b3bottom === "2px" && tab.b4top === "0px", tab);
  ok("arkusz w 150% z pliku", tab.zoom === "1.5", tab.zoom);
  ok("szerokość kolumny rośnie z zoomem (20 znaków × 1,5)", tab.wB > 170, tab.wB);
  await page.evaluate(() => { sheetSelect.value = "Style"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Style" && baseRows.length > 0);
  await page.waitForTimeout(600);
  const back = await page.evaluate(() => [zoomLevelEl.value, document.querySelector('#dataTable thead tr.header-row th[data-col-index="0"]').getBoundingClientRect().width]);
  ok("powrót do arkusza w 100% oddaje zoom", back[0] === "1" && Math.abs(back[1] - widthAt100) < 2, [back, widthAt100]);

  const real = errors.filter((e) => !/favicon|Failed to load resource/.test(e));
  ok("brak błędów w konsoli", real.length === 0, real.slice(0, 5));
  await browser.close();
  if (failures.length) {
    console.log(`❌ excel-parity-styles (${process.env.ENGINE || "chromium"}): ${failures.length} błędów`);
    failures.forEach((f) => console.log("  ✗", f));
    process.exit(1);
  }
  console.log(`✅ excel-parity-styles (${process.env.ENGINE || "chromium"}): wszystko OK`);
}

run().catch((e) => { console.error(e); process.exit(1); });
