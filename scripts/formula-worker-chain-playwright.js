// formula-worker-chain-playwright.js — formuły zależne od AGREGUJ i TEKST w skoroszycie liczonym w tle (Worker IronCalc).
// ADR.POŚR i PRZESUNIĘCIE nie mówią, co czytają, a Worker skleja liczby z tekstem po angielsku (1.5 zł).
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
  // liczba w tekście ma polski przecinek, także w funkcjach, które umie tylko Worker
  H2: '=A2/8&" zł"', H3: '=LET(x;A2;x/8&" zł")', H4: '=LET(x;H2;x&"!")', H5: "=LEWY(A2/8;3)", H6: '=LET(x;A2/8;TEKST(x;"# ##0,00 ""zł/szt.""")&" ok")',
  H7: '=LET(x;A2/8;ZŁĄCZ.TEKST("a";x;0,1+0,2;"b.c"))', H8: '=LET(x;A2/8;POŁĄCZ.TEKSTY("; ";PRAWDA;x;1/3))', H9: '=LET(x;A2:A3;ZŁĄCZ.TEKST(SUMA(x)/8;"!"))',
  // tekst z przecinkiem, który wraca do liczenia: Worker czyta „1,250” jako 1250
  G2: '=LET(x;A2/8;TEKST(x;"0,000"))', G3: "=G2*2", G4: "=LET(x;G3;x+1)", G5: '=LET(x;A2/8;TEKST(x;"0,000")*2)', G6: '=LICZ.JEŻELI(A2:A4;">"&A2/8)',
  G7: '=PODAJ.POZYCJĘ(A2/8&"k";G8:G8;0)', G8: '=LET(x;A2;x/8&"k")',
};
// B2 = suma A2:A4, dalej z definicji formuł
const wantChain = (a, year) => {
  const sum = a.reduce((x, y) => x + y), list = a.filter((x) => x >= sum / a.length), L = list.reduce((x, y) => x + y);
  const pl = (x) => String(x).replace(".", ",");
  return { B2: sum, B3: sum * 2, B4: sum * 3, B5: sum * 3, B6: sum * 3 + 1, B7: (sum * 3 + 1) * 10, B8: (sum * 3 + 1) * 10, B9: (sum * 3 + 1) * 10 + 1,
    C2: year, C3: `${year}/1`, C4: `${year}!`, E2: list[0], F2: L, F3: L,
    H2: `${pl(a[0] / 8)} zł`, H3: `${pl(a[0] / 8)} zł`, H4: `${pl(a[0] / 8)} zł!`, H5: pl(a[0] / 8).slice(0, 3), H6: `${(a[0] / 8).toFixed(2).replace(".", ",").replace(/(\d)(\d{3},)/, "$1\u00a0$2")} zł/szt. ok`,
    H7: `a${pl(a[0] / 8)}0,3b.c`, H8: `${pl(a[0] / 8)}; 0,333333333333333`, H9: `${pl((a[0] + a[1]) / 8)}!`,
    G2: (a[0] / 8).toFixed(3).replace(".", ","), G3: a[0] / 4, G4: a[0] / 4 + 1, G5: a[0] / 4, G6: a.filter((x) => x > a[0] / 8).length, G7: 1, G8: `${pl(a[0] / 8)}k` };
};

// Adres wychodzi dopiero z liczenia (albo siedzi w nazwie z formułą), więc nie widać go w zależnościach. Osobny skoroszyt:
// gdy AGREGUJ czyta wprost inna formuła Workera, Worker i tak liczy drugi raz i błąd się chowa.
const INDIRECT = {
  B2: "=AGREGUJ(9;6;A2:A4)", C2: '=TEKST(D2;"rrrr")', E2: '=ADR.POŚR("B2")', E3: "=PRZESUNIĘCIE(B1;1;0)*2", E4: "=E2+E3", E5: "=AGREGUJ(9;6;E4:E4)",
  F2: '=ADR.POŚR("E"&5)+1', F3: '=ADR.POŚR("C2")&"!"', F4: "=Podwojna+1",
};
const wantIndirect = (a, year) => {
  const sum = a.reduce((x, y) => x + y);
  return { B2: sum, C2: year, E2: sum, E3: sum * 2, E4: sum * 3, E5: sum * 3, F2: sum * 3 + 1, F3: `${year}!`, F4: sum * 2 + 1 };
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
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const open = async () => {
    await page.evaluate(async () => {
      await ensureXlsxLibs(true);
      const ws = XLSX.utils.aoa_to_sheet([["Kwota", "Łańcuch", "Tekst", "Data", "Lista", "Z listy", "Puste", "Z tekstem"], [10, null, null, 45658], [20], [30], ...Array.from({ length: 5 }, (_, i) => [null, null, null, i])]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Dane");
      wb.Workbook = { Names: [{ Name: "Podwojna", Ref: "Dane!$B$2*2" }] };
      hasUnsavedChanges = false;
      if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "lancuch.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
    });
    await page.waitForFunction(() => currentSheetName === "Dane" && document.querySelector('#dataTable tbody tr[data-row-key="wide:1"]'));
  };

  const read = (refs) => page.evaluate(async (refs) => {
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
  const saved = (refs) => page.evaluate(async (refs) => {
    const zip = await JSZip.loadAsync(await buildOutputBytes("xlsx"));
    const xml = (f) => zip.file(f)?.async("string").then((x) => new DOMParser().parseFromString(x, "application/xml"));
    const shared = [...((await xml("xl/sharedStrings.xml"))?.getElementsByTagName("si") || [])].map((x) => x.textContent);
    const cells = Object.fromEntries([...(await xml("xl/worksheets/sheet1.xml")).getElementsByTagName("c")].map((c) => [c.getAttribute("r"), c]));
    return Object.fromEntries(refs.map((r) => {
      const v = cells[r]?.getElementsByTagName("v")[0]?.textContent ?? null, t = cells[r]?.getAttribute("t");
      return [r, t === "s" ? shared[Number(v)] : t === "str" || v === null ? v : Number(v)];
    }));
  }, refs);

  for (const [name, formulas, want] of /** @type {const} */ ([["adres z liczenia", INDIRECT, wantIndirect], ["łańcuch", FORMULAS, wantChain]])) {
    const refs = Object.keys(formulas);
    await open();
    await page.evaluate((list) => list.forEach(([ref, f]) => { const p = XLSX.utils.decode_cell(ref); swbFormulaCommitAt(p.r, p.c, f, { silent: true }); }), Object.entries(formulas));
    const before = want([10, 20, 30], "2025"), after = want([10002, 20, 30], "2026");
    check(`${name}: po wpisaniu formuł`, await read(refs), before);
    if (!(await page.evaluate(() => swbFormulaBackendStats().active))) fails.push("Worker nie działa: test nie sprawdza liczenia w tle");
    await edit("A2", 10002);
    await edit("D2", 46023);
    check(`${name}: po zmianie danych`, await read(refs), after);
    check(`${name}: w zapisanym pliku`, await saved(refs), after);
    await page.evaluate(() => { undoLast(); undoLast(); });
    check(`${name}: po Cofnij`, await read(refs), before);
    check(`${name}: w pliku zapisanym po Cofnij`, await saved(refs), before);
    await page.evaluate(() => { redoLast(); redoLast(); });
    check(`${name}: po Ponów`, await read(refs), after);
  }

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

  // Pierwsza zmiana w świeżo otwartym pliku: AGREGUJ liczy się jeszcze przed pracą w tle i dobra liczba szła
  // do skoroszytu i pliku, a na ekranie zostawała stara.
  await page.evaluate(async () => {
    /** @type {any} */ const ws = {
      "!ref": "A1:D4", A1: { t: "s", v: "Kwota" }, B1: { t: "s", v: "Suma" }, C1: { t: "s", v: "Adres" }, D1: { t: "s", v: "Opis" }, A2: { t: "n", v: 10 }, A3: { t: "n", v: 20.5 }, A4: { t: "n", v: 30 },
      B2: { t: "n", v: 60.5, f: "AGGREGATE(9,6,A2:A4)" }, C2: { t: "n", v: 60.5, f: 'INDIRECT("B2")' }, D2: { t: "s", v: "Razem: 60,5 zł", f: '"Razem: "&B2&" zł"' },
    };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    hasUnsavedChanges = false;
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "ekran.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
  });
  const onScreen = () => page.evaluate(() => Object.fromEntries(["B2", "C2", "D2"].map((ref) => [ref, document.querySelector(`#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="${XLSX.utils.decode_cell(ref).c}"]`)?.textContent.trim()])));
  await page.waitForFunction(() => currentFileName === "ekran.xlsx" && document.querySelector('#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="1"]')?.textContent.trim() === "60,5");
  await edit("A2", 1000);
  const first = { B2: 1050.5, C2: 1050.5, D2: "Razem: 1050,5 zł" };
  check("pierwsza zmiana po otwarciu: skoroszyt", await read(Object.keys(first)), first);
  check("pierwsza zmiana po otwarciu: ekran", await onScreen(), { B2: "1050,5", C2: "1050,5", D2: "Razem: 1050,5 zł" });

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
