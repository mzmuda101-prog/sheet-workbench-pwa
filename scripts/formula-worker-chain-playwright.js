// formula-worker-chain-playwright.js — formuły zależne od AGREGUJ i TEKST w skoroszycie liczonym w tle (Worker IronCalc).
// AGREGUJ i polski TEKST() liczy aplikacja, resztę Worker, który dostawał ich poprzedni wynik: formuły zależne zostawały
// ze starą wartością, na ekranie i w pliku. Pilnuje łańcucha kilku formuł, list, Cofnij, Ponów i wartości w zapisanym pliku.
//   ENGINE=webkit — Safari.
const pw = require("playwright");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

const FORMULAS = {
  B2: "=AGREGUJ(9;6;A2:A4)", B3: "=B2*2", B4: "=SUMA(B2:B3)", B5: "=AGREGUJ(4;6;B2:B4)", B6: "=B5+1", // na przemian: my, Worker, my
  B7: "=LET(x;B6;x*10)", B8: "=AGREGUJ(9;6;B7:B7)", B9: "=B8+1", // LET umie tylko Worker
  C2: '=TEKST(D2;"rrrr")', C3: '=C2&"/1"', C4: '=LET(x;C2;x&"!")',
  E2: "=FILTRUJ(A2:A4;A2:A4>=AGREGUJ(1;6;A2:A4))", F2: "=SUMA(E2:E4)", F3: "=LET(s;SUMA(E2:E4);s)",
};
// B2 = suma A2:A4, dalej z definicji formuł
const want = (a, year) => {
  const sum = a.reduce((x, y) => x + y), list = a.filter((x) => x >= sum / a.length), L = list.reduce((x, y) => x + y);
  return { B2: sum, B3: sum * 2, B4: sum * 3, B5: sum * 3, B6: sum * 3 + 1, B7: (sum * 3 + 1) * 10, B8: (sum * 3 + 1) * 10, B9: (sum * 3 + 1) * 10 + 1,
    C2: year, C3: `${year}/1`, C4: `${year}!`, E2: list[0], F2: L, F3: L };
};

setTimeout(() => { console.error(`❌ formula-worker-chain (${ENGINE}): przekroczony czas`); process.exit(1); }, 90000).unref();

(async () => {
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.setItem("excel-workbench-lang", "pl"); });
  const page = await ctx.newPage();
  const fails = [];
  page.on("pageerror", (e) => fails.push(`błąd strony: ${e.message}`));
  await page.goto(APP_URL);
  await page.waitForFunction(() => typeof handleFile === "function" && typeof SwbFormulaBackend !== "undefined");
  await page.evaluate(async () => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(true);
    const ws = XLSX.utils.aoa_to_sheet([["Kwota", "Łańcuch", "Tekst", "Data", "Lista", "Z listy"], [10, null, null, 45658], [20], [30], ...Array.from({ length: 5 }, (_, i) => [null, null, null, i])]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "lancuch.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
  });
  await page.waitForFunction(() => currentSheetName === "Dane" && document.querySelector('#dataTable tbody tr[data-row-key="wide:1"]'));

  const refs = Object.keys(FORMULAS);
  const read = () => page.evaluate(async (refs) => {
    if (!(await swbFormulaWhenIdle(20000))) throw new Error("przeliczenie się nie skończyło");
    return Object.fromEntries(refs.map((r) => [r, workbook.Sheets.Dane[r]?.v]));
  }, refs);
  const check = (name, got, exp) => {
    const bad = Object.keys(exp).filter((k) => got[k] !== exp[k]).map((k) => `${k} jest ${got[k]}, ma być ${exp[k]}`);
    console.log(`${bad.length ? "✗" : "✓"} ${name}${bad.length ? `: ${bad.join("; ")}` : ""}`);
    if (bad.length) fails.push(name);
  };
  const edit = (ref, value) => page.evaluate(([ref, value]) => { const p = XLSX.utils.decode_cell(ref); updateSheetCell(p.r, p.c, { type: "number", value }); }, [ref, value]);
  // wyniki prosto z XML zapisanego pliku
  const saved = () => page.evaluate(async (refs) => {
    const zip = await JSZip.loadAsync(await buildOutputBytes("xlsx"));
    const xml = (f) => zip.file(f)?.async("string").then((x) => new DOMParser().parseFromString(x, "application/xml"));
    const shared = [...((await xml("xl/sharedStrings.xml"))?.getElementsByTagName("si") || [])].map((x) => x.textContent);
    const cells = Object.fromEntries([...(await xml("xl/worksheets/sheet1.xml")).getElementsByTagName("c")].map((c) => [c.getAttribute("r"), c]));
    return Object.fromEntries(refs.map((r) => {
      const v = cells[r]?.getElementsByTagName("v")[0]?.textContent ?? null, t = cells[r]?.getAttribute("t");
      return [r, t === "s" ? shared[Number(v)] : t === "str" || v === null ? v : Number(v)];
    }));
  }, refs);

  await page.evaluate((list) => list.forEach(([ref, f]) => { const p = XLSX.utils.decode_cell(ref); swbFormulaCommitAt(p.r, p.c, f, { silent: true }); }), Object.entries(FORMULAS));
  const before = want([10, 20, 30], "2025"), after = want([100, 20, 30], "2026");
  check("po wpisaniu formuł", await read(), before);
  if (!(await page.evaluate(() => swbFormulaBackendStats().active))) fails.push("Worker nie działa: test nie sprawdza liczenia w tle");
  await edit("A2", 100);
  await edit("D2", 46023);
  check("po zmianie danych", await read(), after);
  check("w zapisanym pliku", await saved(), after);
  await page.evaluate(() => { undoLast(); undoLast(); });
  check("po Cofnij", await read(), before);
  check("w pliku zapisanym po Cofnij", await saved(), before);
  await page.evaluate(() => { redoLast(); redoLast(); });
  check("po Ponów", await read(), after);

  // LOS i odwołania w kółko nigdy się nie ustalą: edycja nie może liczyć skoroszytu 51 razy
  for (const [name, list] of Object.entries({
    LOS: [["F5", "=LOS()"], ["F6", "=AGREGUJ(9;6;F5:F5)"], ["F7", "=LET(x;F6;x*2)"]],
    "w kółko": [["F5", "=AGREGUJ(9;6;A2:A3;F7:F7)"], ["F6", "=F5+1"], ["F7", "=LET(x;F6;x+1)"]],
  })) {
    const rounds = await page.evaluate(async (list) => {
      const at = (ref) => XLSX.utils.decode_cell(ref);
      list.forEach(([ref, f]) => { const s = swbFormulaCommitAt(at(ref).r, at(ref).c, f, { silent: true }); if (s !== "ok") throw new Error(`${ref}: formuła nie weszła (${s})`); });
      await swbFormulaWhenIdle(20000);
      const v0 = fcWasmVersion;
      updateSheetCell(3, 0, { type: "number", value: 31 });
      await swbFormulaWhenIdle(20000);
      const n = fcWasmVersion - v0;
      undoLast();
      await swbFormulaWhenIdle(20000);
      return n;
    }, list);
    // sama kolumna B potrzebuje 3 rund (AGREGUJ, LET, AGREGUJ, Worker), kółko dokłada najwyżej kilka
    check(`${name}: mało rund (${rounds})`, { mało: rounds <= 10 }, { mało: true });
  }

  // saldo =B2+A3, =B3+A4… na 15 tys. wierszy: każda edycja zatrzymywała ekran na kilka sekund (kwadratowe szukanie zależnych)
  const N = 15000;
  const saldo = await page.evaluate(async (N) => {
    /** @type {any} */ const ws = { A1: { t: "s", v: "Kwota" }, B1: { t: "s", v: "Saldo" }, C1: { t: "s", v: "Tło" }, C2: { t: "n", v: 0, f: "LET(x,A2,x)" }, "!ref": `A1:C${N + 1}` };
    for (let i = 2; i <= N + 1; i++) { ws["A" + i] = { t: "n", v: 1 }; ws["B" + i] = { t: "n", v: 0, f: i === 2 ? "AGGREGATE(9,6,A2:A5)" : `B${i - 1}+A${i}` }; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Saldo");
    hasUnsavedChanges = false;
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "saldo.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
    swbFormulaRecalcAll();
    await swbFormulaWhenIdle(40000);
    const t0 = performance.now();
    updateSheetCell(1, 0, { type: "number", value: 101 });
    await swbFormulaWhenIdle(40000);
    return { ms: Math.round(performance.now() - t0), last: workbook.Sheets.Saldo["B" + (N + 1)].v };
  }, N);
  check(`saldo na ${N} wierszy`, saldo, { last: 104 + N - 1 });
  console.log(`  edycja: ${saldo.ms} ms`);
  if (saldo.ms > 3000) fails.push(`saldo na ${N} wierszy: edycja trwa ${saldo.ms} ms (limit 3000)`); // zwykle poniżej 0,5 s, przed poprawką 8 s

  await browser.close();
  if (fails.length) { console.error(`❌ formula-worker-chain (${ENGINE}): ${fails.join(", ")}`); process.exit(1); }
  console.log(`✅ formula-worker-chain (${ENGINE})`);
  process.exit(0);
})().catch((e) => { console.error(`❌ formula-worker-chain (${ENGINE}):`, e.message || e); process.exit(1); });
