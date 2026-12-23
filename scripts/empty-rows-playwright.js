// empty-rows-playwright.js — PUSTE WIERSZE W ŚRODKU DANYCH ZAWSZE WIDOCZNE, jak w Excelu
// (decyzja Mateusza 2026-12-11). Pilnuje:
//   1. po otwarciu pliku puste wiersze 4 i 6–7 (między danymi) są w tabeli, z numerami jak w Excelu;
//   2. pusty wiersz za ostatnim z treścią (sam format) NIE wydłuża tabeli;
//   3. ścieżka przez wątek roboczy (build-rows-core.js) daje to samo co table.js;
//   4. sortowanie: puste na dole (rosnąco i malejąco);
//   5. raport i Spisywanie nie liczą pustych odstępów jako rekordów;
//   6. scalenie na cały arkusz nie dokłada miliona pustych wierszy;
//   7. telefon 390 px: pusty wiersz widoczny (MOBILE=1).
//   node scripts/empty-rows-playwright.js    ENGINE=webkit …    MOBILE=1 …

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const ctx = await browser.newContext({
    serviceWorkers: "block",
    viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 },
    ...(MOBILE && ENGINE !== "firefox" ? { hasTouch: true, isMobile: ENGINE === "chromium" } : {}),
  });
  await ctx.addInitScript(() => {
    if (sessionStorage.getItem("__erInit")) return;
    sessionStorage.setItem("__erInit", "1");
    localStorage.clear();
    localStorage.setItem("introPlayed", "true");
  });
  const p = await ctx.newPage();
  const errors = [];
  p.on("pageerror", (e) => errors.push(e.message));
  await p.goto(APP_URL, { waitUntil: "load" });

  // plik: nagłówek w 1, dane 2–3, pusty 4, dane 5, puste 6–7, dane 8; wiersz 9 tylko z formatem
  const load = (withWholeMerge) => p.evaluate(async (withWholeMerge) => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(true);
    const ws = XLSX.utils.aoa_to_sheet([
      ["Nazwa", "Ilość"],
      ["Beta", 2],
      ["Alfa", 5],
      [null, null],
      ["Gamma", 1],
      [null, null],
      [null, null],
      ["Delta", 4],
    ]);
    ws.A9 = { t: "z", s: { fill: { fgColor: { rgb: "FFFF00" } } } };
    ws["!ref"] = "A1:B9";
    if (withWholeMerge) { ws.D1 = { t: "s", v: "Uwagi" }; ws["!merges"] = [{ s: { r: 0, c: 3 }, e: { r: 1048575, c: 3 } }]; ws["!ref"] = "A1:D1048576"; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Lista");
    const buf = XLSX.write(wb, { type: "array", bookType: "xlsx" });
    const okLoad = await handleFile(new File([buf], withWholeMerge ? "scalenie.xlsx" : "odstepy.xlsx", { type: XLSX_MIME }));
    if (okLoad) openDefaultSheet();
  }, withWholeMerge);
  const rowNums = () => p.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1));
  const viewNums = () => p.evaluate(() => viewRows.map((r) => r.rowIndex0 + 1));

  await load(false);
  await p.waitForFunction(() => document.querySelectorAll("#dataTable tbody tr[data-row-key]").length >= 7, null, { timeout: 20000 });

  // 1–2
  const nums = await rowNums();
  ok("1. puste 4, 6, 7 widoczne; 2. bez wiersza 9", JSON.stringify(nums) === "[2,3,4,5,6,7,8]", nums);
  const heads = await p.$$eval("#dataTable tbody tr[data-row-key] > td.row-head", (els) => els.map((e) => e.textContent.trim()));
  ok("1. numery wierszy jak w Excelu", heads.slice(0, 7).join(",") === "2,3,4,5,6,7,8", heads);

  // 3. wątek roboczy = to samo
  const core = await p.evaluate(async () => {
    const ws = workbook.Sheets[currentSheetName];
    const res = typeof buildRowsViaWorker === "function" ? await buildRowsViaWorker(ws, currentHeaderRow, workbook) : null;
    return res ? res.rows.map((r) => r.rowIndex0 + 1) : "brak";
  });
  ok("3. wątek roboczy: te same wiersze", core === "brak" || JSON.stringify(core) === JSON.stringify(nums), core);

  // 4. sortowanie: puste na dole w obu kierunkach
  for (const dir of ["asc", "desc"]) {
    const v = await p.evaluate((dir) => {
      multiSortState = [{ col: currentHeaders[0], dir }];
      sortRows();
      return viewRows.map((r) => r.values[0] ?? "");
    }, dir);
    ok(`4. sort ${dir}: puste na dole`, v.slice(4).every((x) => x === "") && v.slice(0, 4).every((x) => x !== ""), v);
  }
  await p.evaluate(() => { multiSortState = []; });

  // 5. raport i Spisywanie liczą 4 rekordy
  const rec = await p.evaluate(() => ({
    report: rpScopeRows({ kind: "all" }).length,
    view: rpScopeRows({ kind: "view" }).length,
    tr: currentDisplayModel.rows.filter(swbRowHasData).length,
  }));
  ok("5. raport i Spisywanie: 4 rekordy", rec.report === 4 && rec.view === 4 && rec.tr === 4, rec);

  // 7. telefon: pusty wiersz 4 jest w DOM
  if (MOBILE) {
    const has4 = await p.$$eval("#dataTable tbody tr[data-row-key] > td.row-head", (els) => els.some((e) => e.textContent.trim() === "4"));
    ok("7. telefon: pusty wiersz 4 widoczny", has4, null);
  }

  // 6. scalenie na cały arkusz
  await load(true);
  await p.waitForFunction(() => currentDisplayModel && currentHeaders.includes("Uwagi"), null, { timeout: 20000 });
  const n6 = (await viewNums()).length;
  ok("6. scalenie na cały arkusz: bez miliona wierszy", n6 > 0 && n6 < 20, n6);

  ok("bez błędów strony", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`\n${fails.length} BŁĘDÓW:\n- ${fails.join("\n- ")}`); process.exit(1); }
  console.log(`\nempty-rows (${ENGINE}${MOBILE ? ", telefon" : ""}): wszystko OK`);
}

run().catch((e) => { console.error(e); process.exit(1); });
