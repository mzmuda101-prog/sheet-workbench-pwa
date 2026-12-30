// formula-worker-chain-playwright.js — formuły zależne od AGREGUJ i TEKST w skoroszycie liczonym w tle (Worker IronCalc).
// AGREGUJ liczy aplikacja, resztę Worker, który dostawał jego poprzedni wynik: formuły zależne zostawały
// ze starą wartością, na ekranie i w pliku. Pilnuje łańcucha kilku formuł, list, Cofnij, Ponów i wartości w zapisanym pliku.
//   ENGINE=webkit — Safari.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

const FORMULAS = {
  B2: "=AGREGUJ(9;6;A2:A4)", B3: "=B2*2", B4: "=SUMA(B2:B3)", B5: "=AGREGUJ(4;6;B2:B4)", B6: "=B5+1", // na przemian: my, Worker, my
  B7: "=LET(x;B6;x*10)", B8: "=AGREGUJ(9;6;B7:B7)", B9: "=B8+1", // LET umie tylko Worker
  C2: '=TEKST(D2;"rrrr")', C3: '=C2&"/1"', C4: '=LET(x;C2;x&"!")',
  E2: "=FILTRUJ(A2:A4;A2:A4>=AGREGUJ(1;6;A2:A4))", F2: "=SUMA(E2:E4)", F3: "=LET(s;SUMA(E2:E4);s)",
};
// B2 = suma A2:A4, dalej z definicji formuł
const wantChain = (a, year) => {
  const sum = a.reduce((x, y) => x + y), list = a.filter((x) => x >= sum / a.length), L = list.reduce((x, y) => x + y);
  return { B2: sum, B3: sum * 2, B4: sum * 3, B5: sum * 3, B6: sum * 3 + 1, B7: (sum * 3 + 1) * 10, B8: (sum * 3 + 1) * 10, B9: (sum * 3 + 1) * 10 + 1,
    C2: year, C3: `${year}/1`, C4: `${year}!`, E2: list[0], F2: L, F3: L };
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

setTimeout(() => { console.error(`❌ formula-worker-chain (${ENGINE}): przekroczony czas`); process.exit(1); }, 120000).unref();

(async () => {
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.setItem("excel-workbench-lang", "pl"); });
  const page = await ctx.newPage();
  const fails = [];
  page.on("pageerror", (e) => fails.push(`błąd strony: ${e.message}`));
  /** @type {Set<string>} */ const engineUrls = new Set();
  ctx.on("request", (r) => { const u = new URL(r.url()); if (/formula-wasm-worker\.js$|sheet-formula\.wasm$/.test(u.pathname)) engineUrls.add(u.pathname.split("/").pop() + u.search); });
  await page.goto(APP_URL);
  await page.waitForFunction(() => typeof handleFile === "function" && typeof SwbFormulaBackend !== "undefined");
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const open = async () => {
    await page.evaluate(async () => {
      await ensureXlsxLibs(true);
      const ws = XLSX.utils.aoa_to_sheet([["Kwota", "Łańcuch", "Tekst", "Data", "Lista", "Z listy"], [10, null, null, 45658], [20], [30], ...Array.from({ length: 5 }, (_, i) => [null, null, null, i])]);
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
      return [r, t === "s" ? shared[Number(v)] : t === "str" || t === "e" || v === null ? v : Number(v)];
    }));
  }, refs);

  for (const [name, formulas, want] of /** @type {const} */ ([["adres z liczenia", INDIRECT, wantIndirect], ["łańcuch", FORMULAS, wantChain]])) {
    const refs = Object.keys(formulas);
    await open();
    await page.evaluate((list) => list.forEach(([ref, f]) => { const p = XLSX.utils.decode_cell(ref); swbFormulaCommitAt(p.r, p.c, f, { silent: true }); }), Object.entries(formulas));
    const before = want([10, 20, 30], "2025"), after = want([100, 20, 30], "2026");
    check(`${name}: po wpisaniu formuł`, await read(refs), before);
    if (!(await page.evaluate(() => swbFormulaBackendStats().active))) fails.push("Worker nie działa: test nie sprawdza liczenia w tle");
    await edit("A2", 100);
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
      "!ref": "A1:D4", A1: { t: "s", v: "Kwota" }, B1: { t: "s", v: "Suma" }, C1: { t: "s", v: "Adres" }, D1: { t: "s", v: "Opis" }, A2: { t: "n", v: 10 }, A3: { t: "n", v: 20 }, A4: { t: "n", v: 30 },
      B2: { t: "n", v: 60, f: "AGGREGATE(9,6,A2:A4)" }, C2: { t: "n", v: 60, f: 'INDIRECT("B2")' }, D2: { t: "s", v: "Razem: 60 zł", f: '"Razem: "&B2&" zł"' },
    };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    hasUnsavedChanges = false;
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "ekran.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
  });
  const onScreen = () => page.evaluate(() => Object.fromEntries(["B2", "C2", "D2"].map((ref) => [ref, document.querySelector(`#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="${XLSX.utils.decode_cell(ref).c}"]`)?.textContent.trim()])));
  await page.waitForFunction(() => currentFileName === "ekran.xlsx" && document.querySelector('#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="1"]')?.textContent.trim() === "60");
  await edit("A2", 1000);
  const first = { B2: 1050, C2: 1050, D2: "Razem: 1050 zł" };
  check("pierwsza zmiana po otwarciu: skoroszyt", await read(Object.keys(first)), first);
  check("pierwsza zmiana po otwarciu: ekran", await onScreen(), { B2: "1050", C2: "1050", D2: "Razem: 1050 zł" });

  // Liczba wycięta z tekstu, z której dalej liczy LET. Bez poprawki Worker czytał „1,125” jako 1125 (cena 1000 razy za duża),
  // a „2,5” jako błąd: tekst i liczba muszą iść tym samym, polskim przecinkiem (rust/sheet-formula/ironcalc-pl.patch).
  // Obok SUMA(1:1): odwołanie do całego wiersza też liczy się po zmianie, tu i w skoroszycie bez pracy w tle.
  const open2 = (/** @type {string} */ name, /** @type {any} */ cells, ref) => page.evaluate(async ([name, cells, ref]) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, { "!ref": ref, ...Object.fromEntries(Object.entries(cells).map(([k, x]) => [k, Array.isArray(x) ? { t: typeof x[1] === "string" ? "s" : "n", v: x[1] ?? 0, f: x[0] } : { t: typeof x === "string" ? "s" : "n", v: x }])) }, "Dane");
    hasUnsavedChanges = false;
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], name, { type: XLSX_MIME }))) openDefaultSheet();
  }, [name, cells, ref]);
  await open2("ceny.xlsx", { A1: "Cena", B1: "Etykieta", C1: "Z etykiety", D1: "Razem", E1: "Tekst", F1: "Adres", G1: "Warunek", H1: "Tekst()", I1: "Z Tekst()", A2: 7, A3: 7, ...Object.assign({}, ...[2, 3].map((r) => ({
    [`B${r}`]: [`A${r}&" zł/kg"`, "7 zł/kg"], [`C${r}`]: [`SUBSTITUTE(B${r}," zł/kg","")`, "7"], [`D${r}`]: [`LET(x,C${r},x*10)`, 70],
    [`E${r}`]: [`LET(x,A${r}&"",x*2)`, 14], [`F${r}`]: [`INDIRECT("C${r}")*2`, 14], [`G${r}`]: [`LET(k,">"&A${r},COUNTIF(A2:A3,k))`, 0],
    [`H${r}`]: [`TEXT(A${r},"0,000")`, "7,000"], [`I${r}`]: [`INDIRECT("H${r}")*2`, 14],
  }))) }, "A1:I3");
  await edit("A2", 1.125);
  await edit("A3", 2.5);
  const prices = { B2: "1,125 zł/kg", C3: "2,5", H2: "1,125", D2: 11.25, D3: 25, E2: 2.25, E3: 5, F2: 2.25, F3: 5, G2: 1, G3: 0, I2: 2.25, I3: 5 };
  check("liczba wycięta z tekstu", await read(Object.keys(prices)), prices);
  check("liczba wycięta z tekstu: w pliku", await saved(Object.keys(prices)), prices);
  for (const [name, extra] of /** @type {const} */ ([["bez pracy w tle", {}], ["z pracą w tle", { D2: ["LET(x,C2,x+1)"] }]])) {
    await open2("wiersz.xlsx", { A1: 1, B1: 2, A2: "a", C2: ["SUM(1:1)"], ...extra }, "A1:D2");
    await edit("A1", 10);
    const row = { C2: 12, ...("D2" in extra ? { D2: 13 } : {}) };
    check(`SUMA(1:1) po zmianie, ${name}`, await read(Object.keys(row)), row);
  }

  // Przecinek w tekście jak w polskim Excelu (wyrocznia 2026-12-30), a po angielsku kropka: w skoroszycie, na ekranie,
  // w pliku i po ponownym otwarciu. Obok pusta komórka, błąd, scalone komórki i drugi arkusz.
  const TEXTS = /** @type {const} */ ({
    pl: { zero: '"0,00"', date: '"dddd, d mmmm rrrr"', num: '"1,125"', half: '"2,5"',
      want: { C2: "Kwota: 1,125", C3: "1,125|2,5", C4: "1,125;;2,5", C5: 1.125, C6: 3.5, C7: 11.25, C8: 1, C9: "1,01", C10: "1,01", C11: "poniedziałek, 5 styczeń 2026", C12: "|", C13: "#DIV/0!", C15: "1,125!", C16: 2.25, C17: 1.13 } },
    en: { zero: '"0.00"', date: '"dddd, d mmmm yyyy"', num: '"1.125"', half: '"2.5"',
      want: { C2: "Kwota: 1.125", C3: "1.125|2.5", C4: "1.125;;2.5", C5: 1.125, C6: 3.5, C7: 11.25, C8: 1, C9: "1.00", C10: "1.00", C11: "Monday, 5 January 2026", C12: "|", C13: "#DIV/0!", C15: "1.125!", C16: 2.25, C17: 1.13 } },
  });
  const textCells = (/** @type {"pl" | "en"} */ lang) => {
    const L = TEXTS[lang], thousandth = L.zero.replace("00\"", "000\"");
    return { A1: "Kwota", B1: "Opis", C1: "Wynik", A2: 1, A4: 2.5, A5: "scalone", C2: ['"Kwota: "&A2', "x"], C3: ['CONCAT(A2,"|",A4)', "x"], C4: ['TEXTJOIN(";",FALSE,A2:A4)', "x"],
      C5: [`VALUE(${L.num})`, 0], C6: [`${L.half}+1`, 0], C7: [`LET(x,C15,VALUE(SUBSTITUTE(x,"!",""))*10)`, 0], C8: [`COUNTIF(A2:A4,${L.num})`, 0], C9: [`LET(x,TEXT(1.005,${L.zero}),x)`, "x"], C10: [`TEXT(1.005,${L.zero})`, "x"],
      C11: [`TEXT(46027,${L.date})`, "x"], C12: ['A3&"|"&B6', "x"], C13: ['"a"&1/0', "x"],
      C15: [`TEXT(A2,${thousandth})&"!"`, "x"], C16: ["LET(x,Drugi!A1,x*2)", 0], C17: [`VALUE(TEXT(A2+0.001,${L.zero}))`, 0] };
  };
  const openTexts = (/** @type {"pl" | "en"} */ lang) => page.evaluate(async (cells) => {
    /** @type {any} */ const ws = { "!ref": "A1:C17", "!merges": [XLSX.utils.decode_range("A5:B6")] };
    Object.entries(cells).forEach(([k, x]) => { ws[k] = Array.isArray(x) ? { t: typeof x[1] === "string" ? "s" : "n", v: x[1], f: x[0] } : { t: typeof x === "string" ? "s" : "n", v: x }; });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    XLSX.utils.book_append_sheet(wb, { "!ref": "A1:A1", A1: { t: "s", v: "x", f: 'SUBSTITUTE(Dane!A2&"","x","")' } }, "Drugi");
    hasUnsavedChanges = false;
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "tekst.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
  }, textCells(lang));
  const screen = (/** @type {string[]} */ refs) => page.evaluate((refs) => Object.fromEntries(refs.map((ref) => { const p = XLSX.utils.decode_cell(ref); return [ref, document.querySelector(`#dataTable tbody tr[data-row-key="wide:${p.r}"] td[data-col-index="${p.c}"]`)?.textContent.trim()]; })), refs);
  for (const lang of /** @type {const} */ (["pl", "en"])) {
    if (lang === "en") await page.evaluate(() => applyLanguage("en"));
    const want = TEXTS[lang].want, refs = Object.keys(want);
    await openTexts(lang);
    await edit("A2", 1.125);
    check(`tekst z liczbą (${lang}): skoroszyt`, await read(refs), want);
    if (!(await page.evaluate(() => swbFormulaBackendStats().active))) fails.push(`tekst z liczbą (${lang}): Worker nie działa`);
    const shown = { C2: want.C2, C9: want.C9, C11: want.C11, C15: want.C15 };
    check(`tekst z liczbą (${lang}): ekran`, await screen(Object.keys(shown)), shown);
    check(`tekst z liczbą (${lang}): w pliku`, await saved(refs), want);
    await page.evaluate(async () => {
      const bytes = await buildOutputBytes("xlsx");
      hasUnsavedChanges = false;
      if (await handleFile(new File([bytes], "ponownie.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
      swbFormulaRecalcAll();
    });
    check(`tekst z liczbą (${lang}): po ponownym otwarciu`, await read(refs), want);
  }
  // Zmiana języka w otwartym pliku: następne przeliczenie całe w nowym języku, bez mieszanki
  await page.evaluate(() => applyLanguage("pl"));
  await edit("A2", 2.25);
  check("zmiana języka w otwartym pliku", await read(["C2", "C3", "C4"]), { C2: "Kwota: 2,25", C3: "2,25|2,5", C4: "2,25;;2,5" });

  // TEKST() z listą w JEŻELI.BŁĄD i CZY.BŁĄD: błąd silnika nie może udawać braku danych. Kody, których Excel nie przyjmuje, zostają
  // błędem (wyrocznia: Excel PL). Ten sam plik kolejno pl, en i pl: nic, co policzono w jednym języku, nie może zostać w drugim.
  const list = 'TEXT(A2:A4,"0,00")', listEn = 'TEXT(A2:A4,"0.00")';
  await open2("listy.xlsx", { A1: "Kwota", B1: "Data", C1: "Wynik", A2: 1, A3: 0.5, A4: 2.5, B2: 45731, B3: 45732, B4: 45733,
    C2: [`IFERROR(TEXTJOIN(", ",TRUE,${list}),"brak")`, "x"], C3: [`IFERROR(CONCAT(${list}&" "),"brak")`, "x"],
    C4: ['IFERROR(TEXTJOIN(", ",TRUE,IF(A2:A4>1,TEXT(B2:B4,"dd.mm"),"")),"brak")', "x"], C5: [`IF(ISERROR(TEXTJOIN(", ",TRUE,${list})),"brak",A2)`, 0],
    C6: ['TEXT(A2,"General")', "x"], C7: ['TEXT(A2,"0 PLN")', "x"], C8: ['TEXT(-A2,"rrrr-mm-dd")', "x"], C9: [`TEXTJOIN(", ",TRUE,${listEn})`, "x"], C10: ['CONCAT(A2>1,TEXT(TRUE,"0"))', "x"], D2: ["LET(x,A2,x)", 0] }, "A1:D10"); // LET uruchamia Workera
  const listsPl = (/** @type {string} */ a, /** @type {number} */ v) => ({ C2: `${a}, 0,50, 2,50`, C3: `${a} 0,50 2,50 `, C4: "15.03, 17.03", C5: v, C6: "#VALUE!", C7: "#VALUE!", C8: "#VALUE!", C9: "#VALUE!", C10: "PRAWDAPRAWDA" });
  await edit("A2", 1.25);
  const pl1 = listsPl("1,25", 1.25);
  if (!(await page.evaluate(() => swbFormulaBackendStats().active))) fails.push("listy i błędne kody: Worker nie działa");
  check("listy i błędne kody (pl)", await read(Object.keys(pl1)), pl1);
  check("listy i błędne kody (pl): w pliku", await saved(Object.keys(pl1)), pl1);
  await page.evaluate(() => applyLanguage("en"));
  await edit("A2", 3.25);
  const en1 = { C5: 3.25, C6: "3.25", C7: "#VALUE!", C8: "#VALUE!", C9: "3.25, 0.50, 2.50", C10: "TRUETRUE" };
  check("listy i błędne kody po zmianie pl na en", await read(Object.keys(en1)), en1);
  await page.evaluate(() => applyLanguage("pl"));
  await edit("A2", 4.75);
  const pl2 = listsPl("4,75", 4.75);
  check("listy i błędne kody z powrotem po polsku", await read(Object.keys(pl2)), pl2);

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

  // Bez wersji w adresie po aktualizacji aplikacji przeglądarka oddawałaby stary silnik z pamięci
  const version = await page.evaluate(() => APP_BUILD_VERSION);
  check("wersja w adresach silnika", { adresy: [...engineUrls].sort().join(" ") }, { adresy: `formula-wasm-worker.js?v=${version} sheet-formula.wasm?v=${version}` });

  await browser.close();
  if (fails.length) { console.error(`❌ formula-worker-chain (${ENGINE}): ${fails.join(", ")}`); process.exit(1); }
  console.log(`✅ formula-worker-chain (${ENGINE})`);
  process.exit(0);
})().catch((e) => { console.error(`❌ formula-worker-chain (${ENGINE}):`, e.message || e); process.exit(1); });
