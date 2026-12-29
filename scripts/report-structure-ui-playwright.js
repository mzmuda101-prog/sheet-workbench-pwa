// report-structure-ui-playwright.js — pytanie o układ tabeli: pasek nad kartką, okno „Zmień”, pamięć odpowiedzi i notka w panelu.
// Liczby na całym zestawie tabel sprawdza report-structure-playwright.js. ENGINE=webkit, MOBILE=1 (390 px), SHOTS=folder na zrzuty.
const path = require("path");
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const KEY = "swb-table-structure";

let failed = 0;
function check(name, cond, got) {
  if (!cond) failed += 1;
  console.log(`${cond ? "✅" : "✗"} ${name}${cond ? "" : ` — dostałem: ${JSON.stringify(got)}`}`);
}

const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
const people = ["Kowalska Tajna", "Nowak Tajny", "Zielińska Tajna"];
// Faktura i jej dwie wpłaty: 6 × 100 = 600, wpłaty 6 × 60 i 6 × 40. „Kwota” to całość albo pierwsza z trzech.
const INVOICE = ["Klient Sekretny", "Data", "Kwota", "Data_1", "Kwota_1", "Data_2", "Kwota_2"];
const invoice = (head = INVOICE) => ({ head, rows: N(6, (i) => [people[i % 3], [2026, 1, 1 + i], 100, [2026, 2, 1 + i], 60, [2026, 3, 1 + i], 40]) });
// Tabela jak u Mateusza, na zmyślonych danych: 8 cykli pod scalonymi etykietami, 563 wiersze, dalsze prawie puste.
const CYCLE = ["Imię i Nazwisko", "od", "do", "Długość"];
const eight = () => ({
  head: ["Nr.", ...N(8, () => CYCLE).flat()],
  top: ["", ...N(8, (g) => [`${g + 1} Cykl`, "", "", ""]).flat()],
  merges: N(8, (g) => [1 + g * 4, 4 + g * 4]),
  rows: N(563, (i) => [i + 1, ...N(8, (g) => (g < 6 && i % 3 ** g === 0 ? [`Osoba ${(i + g) % 9}`, [2025 + (g > 3 ? 1 : 0), 1 + (g * 2) % 12, 1 + (i % 28)], i % 5 === 1 ? null : [2025 + (g > 3 ? 1 : 0), 2 + (g * 2) % 11, 1 + (i % 28)], i % 5 === 1 ? null : 31] : [null, null, null, null])).flat()]),
});

/** sheets: { nazwa: { head, rows, top?, merges? } } */
async function load(page, sheets, { file = "faktury.xlsx", open = Object.keys(sheets)[0] } = {}) {
  await page.evaluate(({ sheets, file, open }) => {
    if (window.__report.isOpen()) window.__report.close();
    const Sheets = Object.fromEntries(Object.entries(sheets).map(([name, s]) => {
      const cell = (v) => (Array.isArray(v) ? new Date(v[0], v[1] - 1, v[2]) : v);
      const ws = XLSX.utils.aoa_to_sheet([...(s.top ? [s.top] : []), s.head, ...s.rows.map((r) => r.map(cell))], { cellDates: true, dateNF: "d mmm yy" });
      ws["!merges"] = (s.merges || []).map(([a, b]) => ({ s: { r: 0, c: a }, e: { r: 0, c: b } }));
      return [name, ws];
    }));
    workbook = { SheetNames: Object.keys(Sheets), Sheets, Props: {} };
    currentFileName = file;
    sheetSelect.replaceChildren(...Object.keys(Sheets).map((n) => new Option(n, n)));
    sheetSelect.value = open;
    /** @type {any} */ (document.getElementById("autoHeaderRow")).checked = false;
    /** @type {any} */ (document.getElementById("headerRow")).value = sheets[open].top ? "2" : "1";
    window.__loaded = baseRows;
    document.getElementById("loadBtn").click();
  }, { sheets, file, open });
  await page.waitForFunction(({ n, open }) => baseRows !== window.__loaded && currentSheetName === open && baseRows.length === n && currentDisplayModel?.rows[0]?.values === baseRows[0].values, { n: sheets[open].rows.length, open });
}

const open = (page) => page.evaluate(() => { if (!window.__report.isOpen()) window.__report.open(); window.__report.setPreset("detailed"); });
const state = (page) => page.evaluate(() => {
  const bar = document.getElementById("rpStructBar");
  return {
    bar: getComputedStyle(bar).display !== "none",
    ask: document.getElementById("rpStructAsk")?.textContent || "",
    buttons: Array.from(bar.querySelectorAll("button")).map((b) => b.textContent),
    line: document.getElementById("rpStructLine").textContent,
    sums: Object.fromEntries(window.__report.data()?.numericCols.map((m) => [m.col.name, m.sum]) || []),
    note: document.querySelector("#rpPage .rp-struct-note")?.textContent || "",
  };
});
const answer = (page, k) => page.locator(`#rpStructBar [data-answer="${k}"]`).click();
const shot = (page, name) => (process.env.SHOTS ? page.screenshot({ path: path.join(process.env.SHOTS, `${name}.png`) }) : null);
const WHOLE = { Kwota: 600, "Kwota (2 kol.)": 600 };
const GROUPS = { "Kwota (3 kol.)": 1200 };
const eq = (a, b) => JSON.stringify(Object.entries(a).sort()) === JSON.stringify(Object.entries(b).sort());

async function bar(page) {
  await load(page, { Faktury: invoice() });
  await open(page);
  let s = await state(page);
  check("pasek pyta, a Raport jest otwarty i liczy każdą kwotę osobno", s.bar && eq(s.sums, { Kwota: 600, Kwota_1: 360, Kwota_2: 240 }), s);
  check("treść pytania i przyciski", s.ask === "Czym jest „Data, Kwota” obok „Data_1, Kwota_1, Data_2, Kwota_2”?" && s.buttons.join("|") === "Całość, a dalsze to jej części|Pierwsza z 3 grup|Inaczej…", [s.ask, s.buttons]);
  check("kartka mówi, co jest policzone osobno", s.note.startsWith("Kolumny policzone osobno: „Data, Kwota, Data_1, Kwota_1, Data_2, Kwota_2”"), s.note);
  const box = await page.evaluate(() => {
    const r = (id) => document.getElementById(id).getBoundingClientRect();
    const b = r("rpStructBar"), st = r("rpStage");
    const over = [...document.querySelectorAll("#rpStructBar button")].map((x) => x.getBoundingClientRect());
    return { barBottom: b.bottom, stageTop: st.top, stage: st.height, small: Math.min(...over.map((x) => x.height)), out: Math.max(b.right, ...over.map((x) => x.right)), width: innerWidth, bad: window.__report.marginViolations().length };
  });
  check("pasek niczego nie zasłania i mieści się na ekranie", box.barBottom <= box.stageTop + 0.5 && box.stage >= 300 && box.out <= box.width && box.small >= 36 && !box.bad, box);
  await shot(page, "pasek");

  // Druk: paska nie ma, a zdanie o kolumnach jest.
  await page.emulateMedia({ media: "print" });
  const print = await page.evaluate(() => { document.body.classList.add("rp-printing"); const hidden = getComputedStyle(document.getElementById("rpStructBar")).display === "none" && !!document.querySelector("#rpPage .rp-struct-note").offsetHeight; document.body.classList.remove("rp-printing"); return hidden; });
  await page.emulateMedia({ media: "screen" });
  check("na wydruku nie ma paska, jest zdanie", print);

  await page.evaluate(() => { document.getElementById("rpStage").scrollTop = 200; });
  await answer(page, 0);
  s = await state(page);
  check("po „Całość” pasek znika, liczby się łączą", !s.bar && !s.note && eq(s.sums, WHOLE), s);
  const kept = await page.evaluate(() => [document.getElementById("rpStage").scrollTop, document.activeElement?.id]);
  check("kartka zostaje w tym samym miejscu, a fokus nie ginie", kept[0] > 100 && kept[1] === "rpContentBtn", kept);
  check("linia wymienia kolumny liczone osobno", s.line === "Układ tabeli: 2 grupy (Data, Kwota) · Liczone osobno: Data, KwotaZmień", s.line);
  await page.evaluate(() => { window.__report.close(); window.__report.open(); });
  check("po ponownym otwarciu nie pyta", !(await state(page)).bar);

  // „Zmień”: „Data” i „Kwota” do grupy, potem rozpoznanie od nowa.
  await page.locator("#rpContentBtn").click();
  await shot(page, "zawartosc");
  await page.locator("#rpStructLine button").click();
  const rows = page.locator(".rp-struct-row");
  check("okno pokazuje każdą kolumnę z jej grupą", (await rows.count()) === 7 && (await rows.locator("select").evaluateAll((l) => l.filter((_, i) => i % 2 === 0).map((x) => /** @type {any} */ (x).value).join())) === "-1,-1,-1,0,0,1,1");
  await page.evaluate(() => Promise.all(document.querySelector(".rp-struct-dialog").getAnimations({ subtree: true }).map((a) => a.finished)));
  const small = await page.evaluate(() => { const b = document.querySelector(".rp-struct-dialog .app-dialog-box").getBoundingClientRect(); return { sel: Math.min(...[...document.querySelectorAll(".rp-struct-row select")].map((x) => x.getBoundingClientRect().height)), left: b.left, right: innerWidth - b.right, top: b.top, scroll: document.querySelector(".rp-struct-dialog .app-dialog-body").scrollWidth - document.querySelector(".rp-struct-dialog .app-dialog-body").clientWidth }; });
  check("okno mieści się na ekranie, listy mają co najmniej 36 px", small.sel >= 36 && small.left >= 0 && small.right >= 0 && small.top >= 0 && small.scroll <= 0, small);
  await shot(page, "okno");
  await rows.nth(1).locator("select").first().selectOption("2");
  await rows.nth(2).locator("select").first().selectOption("2");
  await page.locator(".rp-struct-dialog [data-kind=primary]").click();
  s = await state(page);
  check("po „Zmień” trzy grupy liczą się razem", eq(s.sums, GROUPS) && s.line.startsWith("Układ tabeli: 3 grupy (Data, Kwota)"), s);
  await page.locator("#rpStructLine button").click();
  await rows.nth(2).locator("select").nth(1).selectOption("text");
  await page.locator(".rp-struct-dialog .modal-close").click();
  check("zamknięcie okna niczego nie zmienia", eq((await state(page)).sums, GROUPS));
  await page.locator("#rpStructLine button").click();
  await rows.nth(1).locator("select").nth(1).selectOption("text");
  await rows.nth(3).locator("select").nth(1).selectOption("text");
  await rows.nth(5).locator("select").nth(1).selectOption("text");
  await page.locator(".rp-struct-dialog [data-kind=primary]").click();
  check("rodzaj „Tekst” wyłącza daty w Raporcie i panelu", await page.evaluate(() => !window.__report.data().date && !swbMonthDateCols(currentDisplayModel).cols.length));
  await page.locator("#rpStructLine button").click();
  await page.locator(".rp-struct-dialog button", { hasText: "Rozpoznaj od nowa" }).click();
  await page.evaluate(() => document.getElementById("rpContentPanel").classList.add("hidden"));
  check("„Rozpoznaj od nowa” wraca do pytania", (await state(page)).bar);
  await page.locator("#rpStructBar button", { hasText: "Inaczej…" }).click();
  check("„Inaczej…” otwiera to samo okno", (await rows.count()) === 7);
  await page.keyboard.press("Escape");
  check("Escape zamyka okno, a nie Raport", (await rows.count()) === 0 && await page.evaluate(() => window.__report.isOpen()));

  // Druk samej tabeli nie potrzebuje odpowiedzi.
  await page.evaluate(() => { window.__report.close(); window.__report.openTable(); });
  check("w druku tabeli nie ma paska", !(await page.evaluate(() => document.getElementById("rpStructBar").offsetHeight)));
}

async function memory(page) {
  const before = await page.evaluate((k) => Object.fromEntries(Object.entries(localStorage).filter(([key]) => key !== k)), KEY);
  const two = { Faktury: invoice(), Kopia: invoice() };
  const asks = async (sheets, opts) => { await load(page, sheets, opts); return page.evaluate(() => !!swbStructure().question); };
  await asks(two);
  await open(page);
  await answer(page, 1);
  const saved = await page.evaluate((k) => localStorage.getItem(k), KEY);
  check("w pamięci są same skróty i numery kolumn", /^\{"[a-z0-9]+":\{"g":\[\[[-\d,[\]]+\]\]\}\}$/.test(saved), saved);
  const all = await page.evaluate(() => JSON.stringify(Object.entries(localStorage)));
  const others = await page.evaluate((k) => Object.fromEntries(Object.entries(localStorage).filter(([key]) => key !== k)), KEY);
  check("żaden inny wpis nie dostał treści pliku", !/Tajn|Sekretn|Kwota_/.test(all) && Object.keys(others).every((k) => k in before || !/Tajn|Sekretn/.test(others[k])), Object.keys(others));
  check("ten sam plik: bez pytania", !(await asks(two)));
  check("drugi arkusz pyta osobno", await asks(two, { open: "Kopia" }));
  check("inny plik pyta osobno", await asks(two, { file: "inny.xlsx" }));
  check("zmieniony nagłówek pyta od nowa", await asks({ Faktury: invoice(INVOICE.map((h) => (h === "Klient Sekretny" ? "Płatnik" : h))) }));
  check("dołożona kolumna na początku pyta od nowa", await asks({ Faktury: { head: ["Lp.", ...INVOICE], rows: invoice().rows.map((r, i) => [i + 1, ...r]) } }));
  await page.reload({ waitUntil: "load" });
  await ready(page);
  check("po odświeżeniu strony pamięta", !(await asks(two)));
  await page.evaluate(() => { document.getElementById("panel-derived-columns").setAttribute("open", ""); /** @type {any} */ (document.getElementById("dcName")).value = "Podwójna"; /** @type {any} */ (document.getElementById("dcExpr")).value = "[Kwota]*2"; document.getElementById("dcAddBtn").click(); });
  await page.waitForFunction(() => currentHeaders.includes("Podwójna"));
  check("kolumna wyliczana nie kasuje odpowiedzi", await page.evaluate(() => !swbStructure().question && swbStructure().groups.length === 3));
  await page.evaluate(() => applyLanguage("en"));
  check("zmiana języka nie kasuje odpowiedzi", await page.evaluate(() => !swbStructure().question));
  await page.evaluate(() => { swbSaveStructure(null); window.__report.open(); });
  const en = await state(page);
  check("pasek po angielsku", en.ask.startsWith("What is „Data, Kwota” next to") || en.ask.startsWith("What is “Data, Kwota” next to"), en.ask);
  await page.evaluate(() => applyLanguage("pl"));

  // Uszkodzona pamięć: pytanie od nowa, Raport działa.
  for (const bad of ["{", "5", "null", "[]", '{"ID":5}', '{"ID":{"g":"x"}}', '{"ID":{"g":[[0,99]]}}', '{"ID":{"g":[[1,1],[2,3]]}}', '{"ID":{"g":[[1,2],[3]]}}', '{"ID":{"g":[[1,2],[3,4]],"k":"x"}}', '{"ID":{"g":[[1,2],[3,4]],"k":{"99":"date","2":"zzz"}}}']) {
    await page.evaluate(({ k, bad }) => { localStorage.setItem(k, bad.replace("ID", "ZLE")); }, { k: KEY, bad });
    const r = await page.evaluate(({ k, bad }) => {
      window.__report.close();
      localStorage.setItem(k, bad.replace("ID", swbStructureId()));
      try { window.__report.open(); } catch (e) { return String(e); }
      return window.__report.isOpen() && document.getElementById("rpPage").textContent.length > 200;
    }, { k: KEY, bad });
    check(`uszkodzona pamięć ${bad}: Raport się otwiera`, r === true, r);
  }
  await page.evaluate((k) => { localStorage.removeItem(k); window.__report.close(); }, KEY);
}

async function panel(page) {
  await load(page, { Faktury: invoice() });
  await page.evaluate(() => {
    /** @type {any} */ (document.getElementById("panel-monthly-summary")).open = true;
    monthlySummaryState = { dateCols: [5], metric: "occurrences", measureCols: null, months: 36, anchor: "data", split: true, gap: true }; // wybór sprzed odpowiedzi
    forcingAnalysisRender = true;
    try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
  });
  check("panel mówi, że układ wymaga odpowiedzi", await page.evaluate(() => document.getElementById("monthlyStructure")?.textContent === "Układ tabeli wymaga odpowiedzi"));
  await page.evaluate(() => document.getElementById("monthlyStructure").click());
  await page.waitForSelector(".rp-struct-dialog");
  check("okno z panelu pyta o to samo", (await page.locator(".rp-struct-dialog .app-dialog-msg").textContent()).startsWith("Czym jest „Data, Kwota”"));
  await shot(page, "panel");
  await page.locator(".rp-struct-dialog button", { hasText: "Pierwsza z 3 grup" }).click();
  await page.waitForFunction(() => !swbStructure().question);
  const r = await page.evaluate(() => {
    forcingAnalysisRender = true;
    try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
    const cols = monthlySummaryState.dateCols;
    window.__report.open();
    return { notice: !!document.getElementById("monthlyStructure"), cols, report: window.__report.data().date.cols.map((c) => c.c) };
  });
  check("po odpowiedzi panel i Raport liczą te same kolumny", !r.notice && r.cols.join() === "1,3,5" && r.report.join() === "1,3,5", r);

  // Filtr wybiera wiersze, ale nie zmienia budowy tabeli: tu po filtrze „Kwota” nie pokrywa już reszty.
  const mixed = { head: ["Klient", "Kwota", "Osoba", "Kwota 2", "Osoba 2"], rows: N(20, (i) => [`K${i}`, i < 17 ? 100 : 1, people[i % 3], 50, people[i % 3]]) };
  await load(page, { A: mixed });
  const kind = () => page.evaluate(() => swbStructure(currentDisplayModel).question?.kind || JSON.stringify(swbStructure().groups));
  const first = await kind();
  await page.evaluate(() => { viewRows = baseRows.slice(17); renderActiveTable(); });
  check("filtr nie zmienia budowy tabeli", (await kind()) === first && first === "whole", [first, await kind()]);
}

async function cycles(page) {
  await load(page, { Cykle: eight() });
  await open(page);
  const s = await state(page);
  check("8 cykli, 563 wiersze: bez pytania", !s.bar && !s.note, s);
  check("linia: 8 grup z nazwami pól", s.line === "Układ tabeli: 8 grup (Imię i Nazwisko, od, do, Długość)Zmień", s.line);
  const want = eight().rows.reduce((sum, r) => sum + r.filter((v, c) => c && c % 4 === 0 && typeof v === "number").length * 31, 0);
  // Dwa ostatnie cykle są puste, więc liczby są w sześciu kolumnach.
  check("suma długości ze wszystkich cykli", s.sums["Długość (6 kol.)"] === want, [s.sums, want]);
  const time = await page.evaluate(() => { const t = performance.now(); for (let i = 0; i < 5; i++) { sheetDataStamp += 1; swbSaveStructure(null); } return (performance.now() - t) / 5; });
  console.log(`   przeliczenie całego Raportu: ${Math.round(time)} ms`);
  check("przeliczenie całego Raportu trwa krótko", time < 1500, time);
  await shot(page, "cykle");
  // Tytuł nad pierwszą kolumną to nie etykieta grupy.
  await load(page, { A: { top: ["Grafik 2026"], head: ["Osoba", "od", "do", "Osoba", "od", "do"], rows: N(6, (i) => ["Ala", [2026, 1, 1 + i], [2026, 1, 9 + i], "Jan", [2026, 2, 1 + i], [2026, 2, 9 + i]]) } });
  check("tytuł nad tabelą nie wywołuje pytania", await page.evaluate(() => !swbStructure().question && swbStructure().groups.length === 2));
  // Dopisana kolumna z numerem grupy: gdy nie wchodzi do grup, linia ją wymienia, a jej suma jest na kartce.
  await load(page, { A: { head: ["Pokój", "Ekipa 1", "Koszt 1", "Ekipa 2", "Koszt 2", "Dopłata 2"], rows: N(6, (i) => [`P${i}`, "Ala", 100, "Jan", 200, 7]) } });
  await open(page);
  check("dopisana kolumna: pyta", (await state(page)).ask === "Do czego należy „Dopłata 2”?", await state(page));
  await answer(page, 1);
  const w = await state(page);
  check("„licz osobno”: kolumna jest w linii i ma sumę", w.line.includes("Liczone osobno: Dopłata 2") && w.sums["Dopłata 2"] === 42 && w.sums["Koszt (2 kol.)"] === 1800, w);
}

async function ready(page) {
  await page.waitForFunction(() => typeof buildRows === "function" && window.__report && typeof swbStructure === "function");
  await page.evaluate(() => ensureXlsxLibs(false));
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
}

// Początek i koniec cyklu poznaje się po nazwie pola bez numeru grupy, a Termin to termin w każdej grupie.
async function roles(page) {
  const d = (m) => (i) => [2026, m, 1 + i];
  const read = () => page.evaluate(() => { const { roles: r, state: s } = window.__report.data(); return { pairs: r.groups.map((g) => [g.start.name, g.end?.name, g.due?.name]), counts: s?.counts || null }; });
  const table = (head, cols) => ({ head: ["Region", ...head], rows: N(6, (i) => [["A", "B"][i % 2], ...cols.map((c) => c(i))]) });
  await load(page, { A: table(["C1_do", "C1_od", "C2_do", "C2_od"], [d(2), d(1), (i) => (i < 2 ? null : d(4)(i)), d(3)]) }, { file: "przedrostek.xlsx" });
  await open(page);
  let s = await read();
  check("C1_do przed C1_od: początkiem jest od, końcem do z tej samej grupy", JSON.stringify(s) === JSON.stringify({ pairs: [["C1_od", "C1_do", null], ["C2_od", "C2_do", null]], counts: { open: 2, closed: 4, other: 0 } }), s);
  await load(page, { A: table(["Termin 1", "do 1", "od 1", "Termin 2", "do 2", "od 2"], [d(3), d(2), d(1), d(6), d(5), d(4)]) }, { file: "terminy.xlsx" });
  await open(page);
  s = await read();
  check("Termin każdej grupy to jej termin", JSON.stringify(s.pairs) === '[["od 1","do 1","Termin 1"],["od 2","do 2","Termin 2"]]', s);
  await load(page, { A: table(["Termin 1", "do 1", "Termin 2", "do 2"], [d(3), d(2), d(6), d(5)]) }, { file: "bez-poczatku.xlsx" });
  await open(page);
  s = await read();
  check("bez kolumny początku Raport nie udaje, że Termin 2 nim jest", !s.pairs.length && !s.counts, s);
}

// Suma z panelu i z Raportu dla tego samego arkusza; panel zostaje taki, jaki był, bez zerowania wyboru kolumn.
const both = (page, metric = "sum") => page.evaluate((metric) => {
  /** @type {any} */ (document.getElementById("panel-monthly-summary")).open = true;
  Object.assign(monthlySummaryState, { metric, months: 36 });
  runAnalysis("monthly");
  if (!window.__report.isOpen()) window.__report.open();
  const number = (/** @type {Element} */ x) => Number(x.textContent.replace(/\s/g, "").replace(",", ".")) || 0;
  return {
    sum: Math.round([...monthlySummaryEl.querySelectorAll(".monthly-value")].reduce((all, x) => all + number(x), 0) * 100) / 100,
    dates: monthlySummaryState.dateCols?.join(),
    measures: monthlySummaryState.measureCols?.join(),
    chips: [...monthlySummaryEl.querySelectorAll("[data-monthly-measurecol]")].map((x) => /** @type {any} */ (x).dataset.monthlyMeasurecol).join(),
    report: Object.fromEntries(window.__report.data().numericCols.map((m) => [m.col.name, Math.round(m.sum * 100) / 100])),
    reportDates: window.__report.data().date?.cols.map((c) => c.c).join(),
  };
}, metric);
const editDialog = (page) => page.evaluate(() => { rpEditStructure(); });
const row = (page, name) => page.locator(".rp-struct-row").filter({ has: page.locator(".rp-struct-name", { hasText: new RegExp(`^${name}$`) }) }).locator("select");
const save = (page) => page.locator(".rp-struct-dialog [data-kind=primary]").click();

// Panel i Raport mają te same liczby po zmianie arkusza, nagłówka i rodzaju kolumny.
async function numbers(page) {
  await load(page, { Faktury: invoice(), Kopia: invoice() });
  await open(page);
  await answer(page, 1);
  let r = await both(page, "occurrences");
  check("po odpowiedzi panel liczy trzy grupy", r.dates === "1,3,5" && r.sum === 18, r);
  await page.evaluate(() => { window.__report.close(); sheetSelect.value = "Kopia"; window.__loaded = baseRows; document.getElementById("loadBtn").click(); });
  await page.waitForFunction(() => currentSheetName === "Kopia" && baseRows !== window.__loaded && currentDisplayModel?.rows[0]?.values === baseRows[0].values);
  r = await both(page, "occurrences");
  check("inny arkusz: panel nie zostaje przy starych kolumnach", r.dates === r.reportDates && r.dates === "1" && r.sum === 6, r);
  await load(page, { Faktury: invoice(), Kopia: invoice() });
  await both(page, "occurrences");
  await page.evaluate(() => { window.__report.close(); swbRenameColumn(0, "Płatnik"); });
  await page.waitForFunction(() => currentHeaders[0] === "Płatnik");
  r = await both(page, "occurrences");
  check("zmieniony nagłówek: panel i Raport wracają do pytania z tymi samymi kolumnami", r.dates === r.reportDates && r.dates === "1" && r.sum === 6, r);

  await load(page, { A: { head: ["Klient", "Data", "Kwota", "Koszt"], rows: N(5, (i) => [people[i % 3], [2026, 1, 1 + i], 100, 7]) } }, { file: "wiersz.xlsx" });
  await both(page);
  await page.evaluate(() => { window.__report.close(); monthlySummaryState.measureCols = [3]; workbook = { ...workbook }; }); // tak robi wstawienie wiersza
  r = await both(page);
  check("wstawienie wiersza nie kasuje wybranej miary", r.measures === "3" && r.sum === 35, r);

  await load(page, { A: { head: ["Klient", "Data", "Kwota", "Przecinki", "Mieszana", "Opis"], rows: N(5, (i) => [people[i % 3], [2026, 1 + (i % 2), 1 + i], 100, ["100,50", "1 200,25", "0", "0", "0"][i], [10, 20, 30, 40, "12,50"][i], i ? "Umowa 12" : "x"]) } }, { file: "rodzaje.xlsx" });
  await both(page);
  await page.evaluate(() => { window.__report.close(); monthlySummaryState.measureCols = [4]; });
  r = await both(page);
  check("„12,50” wśród liczb liczy się w panelu i w Raporcie", r.sum === 112.5 && r.report.Mieszana === 112.5, r);
  await editDialog(page);
  await row(page, "Kwota").nth(1).selectOption("text");
  await row(page, "Przecinki").nth(1).selectOption("number");
  await save(page);
  r = await both(page);
  check("„Tekst” wyłącza kolumnę w Raporcie i w panelu", !("Kwota" in r.report) && !r.chips.split(",").includes("2") && r.measures !== "2", r);
  check("„Liczba” czyta polskie przecinki w obu miejscach", r.measures === "3" && r.sum === 1300.75 && r.report.Przecinki === 1300.75, r);

  await load(page, { A: { head: ["Towar", "Data", "Magazyn 1", "Magazyn 2", "Magazyn 3"], rows: N(12, (i) => [`T${i}`, [2026, 1 + (i % 3), 1 + i], 10, 20, 5]) } }, { file: "magazyny.xlsx" });
  r = await both(page);
  check("seria przy jednej dacie: panel dodaje wszystkie kolumny, jak Raport", r.sum === 420 && r.report["Magazyn (3 kol.)"] === 420, r);
  let s = await state(page);
  check("linia mówi, że seria jest liczona razem", s.line === "Układ tabeli: bez powtarzających się grup · Liczone razem: Magazyn 1, Magazyn 2, Magazyn 3Zmień", s.line);
  await editDialog(page);
  check("okno pokazuje serię jako liczoną razem", (await row(page, "Magazyn 2").first().evaluate((x) => /** @type {any} */ (x).selectedOptions[0].textContent)) === "Razem");
  await shot(page, "seria");
  for (const n of [1, 2, 3]) await row(page, `Magazyn ${n}`).first().selectOption("-1");
  await save(page);
  s = await state(page);
  r = await both(page);
  check("serię da się rozdzielić, a Raport i panel liczą kolumny osobno", eq(s.sums, { "Magazyn 1": 120, "Magazyn 2": 240, "Magazyn 3": 60 }) && r.measures === "2" && r.sum === 120, [s.sums, r]);
  check("linia wymienia rozdzielone kolumny", s.line.includes("Liczone osobno: Magazyn 1, Magazyn 2, Magazyn 3"), s.line);
  await editDialog(page);
  await row(page, "Magazyn 1").first().selectOption("");
  await row(page, "Magazyn 3").first().selectOption("");
  await save(page);
  s = await state(page);
  check("dwie kolumny wracają do serii, trzecia zostaje osobno", eq(s.sums, { "Magazyn (2 kol.)": 180, "Magazyn 2": 240 }), s);

  await load(page, { A: { head: ["Nr", "Osoba", "Data", "Kwota", "Osoba2", "Data2", "Kwota2"], rows: N(6, (i) => [i, people[i % 3], [2026, 1, 1 + i], 10, people[(i + 1) % 3], [2026, 2, 1 + i], i < 3 ? "brak" : 7]) } }, { file: "braki.xlsx" });
  r = await both(page);
  check("„Kwota2” z tekstem „brak” dalej się liczy", r.sum === 81 && r.report["Kwota (2 kol.)"] === 81, r);

  await load(page, { A: { head: ["Klient", "Telefon 1", "Telefon 2", "Kwota"], rows: N(6, (i) => [people[i % 3], 500100200 + i * 7, 600100200 + i * 11, 10]) } }, { file: "telefony.xlsx" });
  await open(page);
  s = await state(page);
  check("telefony to nie seria liczona razem", s.line === "Układ tabeli: bez powtarzających się grupZmień" && eq(s.sums, { Kwota: 60 }), s);

  // Daty jako gołe numery Excela.
  const day = 46023;
  await load(page, { A: { head: ["Nr", ...N(3, (g) => [`Osoba ${g + 1}`, `od ${g + 1}`, `do ${g + 1}`]).flat()], rows: N(120, (i) => [i + 1, ...N(3, (g) => (i % (g + 1) ? [null, null, null] : [people[(i + g) % 3], day + g * 30 + (i % 20), g === 0 || i % 4 ? day + g * 30 + 25 : null])).flat()]) } }, { file: "numery.xlsx" });
  const serial = await page.evaluate(() => {
    window.__report.open();
    const d = window.__report.data();
    return { counts: d.state?.counts, starts: d.roles.groups.map((g) => g.start.name), sources: rpPeriodSources(d).map((x) => x.label) };
  });
  check("cykle z datami jako numery mają „Stan teraz”", serial.starts.join() === "od 1,od 2,od 3" && serial.counts?.open === 30 && serial.counts?.closed === 90, serial);
  check("porównanie okresów ma jedno źródło „od” i jedno „do”", serial.sources.length === 2 && /od 1, od 2, od 3/.test(serial.sources[0]) && /do 1, do 2, do 3/.test(serial.sources[1]), serial.sources);

  // Nikt jeszcze niczego nie oddał.
  await load(page, { A: { head: ["Osoba", "od", "do", "Osoba2", "od2", "do2"], rows: N(8, (i) => [people[i % 3], [2026, 1, 1 + i], null, ...(i < 5 ? [people[(i + 1) % 3], [2026, 2, 1 + i], null] : [null, null, null])]) } }, { file: "otwarte.xlsx" });
  await open(page);
  const openOnly = await page.evaluate(() => { const d = window.__report.data(); return { counts: d.state?.counts, ends: d.roles.groups.map((g) => g.end?.name) }; });
  check("puste kolumny „do”: wszystkie cykle są otwarte", openOnly.counts?.open === 8 && openOnly.ends.join() === "do,do2", openOnly);
}

// Pamięć: nieudany zapis i druga karta.
async function storage(page) {
  await load(page, { Faktury: invoice() });
  await open(page);
  await answer(page, 1);
  const r = await page.evaluate((k) => {
    const real = Storage.prototype.setItem;
    Storage.prototype.setItem = () => { throw new Error("pełna"); };
    const reset = [swbSaveStructure(null), !!swbStructure().question];
    const kept = [swbSaveStructure({ g: [[1, 2], [3, 4], [5, 6]] }), swbStructure().groups.length];
    Storage.prototype.setItem = real;
    // Druga karta w tym czasie dopisała swój wpis i skasowała nasz stary.
    localStorage.setItem(k, JSON.stringify({ inny: { g: [[0, 1], [2, 3]] } }));
    _structureAnswers.stary = { g: [[0], [1]] };
    const ok = swbSaveStructure({ g: [[1, 2], [3, 4], [5, 6]] });
    return { reset, kept, ok, keys: Object.keys(JSON.parse(localStorage.getItem(k))).filter((x) => x !== swbStructureId()) };
  }, KEY);
  check("nieudany zapis: skasowana odpowiedź nie wraca, a nowa działa w tej karcie", r.reset.join() === "false,true" && r.kept.join() === "false,3", r);
  check("zapis nie rusza wpisów drugiej karty", r.ok && r.keys.join() === "inny", r);
  const view = await page.evaluate(() => {
    window.__report.close();
    swbSaveStructure(null);
    const long = { ...currentDisplayModel, mode: "long", headers: ["A", "Data", "Kwota", "Data 2", "Kwota 2"], rows: currentDisplayModel.rows.map((x) => ({ ...x, isLongViewRow: true, values: x.values.slice(0, 5), display: x.display?.slice(0, 5) })) };
    const real = currentDisplayModel;
    const has = () => { runAnalysis("monthly"); return !!document.getElementById("monthlyStructure"); };
    /** @type {any} */ (document.getElementById("panel-monthly-summary")).open = true;
    const wide = has();
    currentDisplayModel = long;
    const own = !!swbStructure(long).question;
    const inLong = has();
    currentDisplayModel = real;
    return { wide, own, inLong };
  });
  check("notka w panelu tylko dla zwykłego widoku", view.wide && view.own && !view.inLong, view);
  await page.evaluate(() => { applyLanguage("en"); window.__report.open(); });
  const en = await state(page);
  check("angielskie cudzysłowy", en.ask.includes("“Data, Kwota”") && !en.ask.includes("„"), en.ask);
  await page.evaluate(() => applyLanguage("pl"));
  await load(page, { A: { head: ["Nr", "Osoba 1", "od 1", "Osoba 2", "od 2", "Osoba 4", "od 4", "Koszt 4"], rows: N(5, (i) => [i, "Ala", [2026, 1, 1 + i], "Jan", [2026, 2, 1 + i], "Ewa", [2026, 4, 1 + i], 7]) } }, { file: "luka.xlsx" });
  await open(page);
  check("przycisk mówi o prawdziwym numerze grupy", (await state(page)).buttons[0] === "Do grupy 4", await state(page));
}

// Fokus, cele dotykowe i stany przycisków.
async function focus(page) {
  const now = () => page.evaluate(() => { const a = /** @type {HTMLElement} */ (document.activeElement); return a.id || a.dataset.scope || (a.closest("#rpStructLine") ? "zmien" : a.closest("#panel-monthly-summary") ? "panel" : a.tagName); });
  await load(page, { Faktury: invoice() });
  await open(page);
  check("przyciski okna są opisane jako okno", await page.evaluate(() => [...document.querySelectorAll("#rpStructBar .ghost, #rpStructLine button")].every((b) => b.getAttribute("aria-haspopup") === "dialog")));
  await page.locator("#rpStructBar button", { hasText: "Inaczej…" }).click();
  await save(page);
  check("po zapisie z „Inaczej…” fokus zostaje w Raporcie", (await now()) === "rpContentBtn", await now());
  const look = () => page.evaluate(() => ["rpContentBtn", "rpLookBtn"].map((id) => getComputedStyle(document.getElementById(id)).backgroundColor));
  const shut = await look();
  const lit = (i) => page.waitForFunction(([id, was]) => getComputedStyle(document.getElementById(id)).backgroundColor !== was, [["rpContentBtn", "rpLookBtn"][i], shut[i]], { timeout: 5000 }).catch(() => {});
  // „Zawartość” i „Wygląd” zamykają się nawzajem (jeden panel naraz), więc każdy przycisk sprawdzamy przy jego otwartym panelu.
  const openNow = () => page.evaluate(() => ({ report: window.__report.isOpen(), content: !document.getElementById("rpContentPanel").classList.contains("hidden"), look: document.getElementById("reportOverlay").classList.contains("look-open") }));
  await page.locator("#rpContentBtn").click();
  await lit(0);
  await page.waitForTimeout(250);
  const opened = await look();
  check("otwarta „Zawartość” wygląda inaczej niż zamknięta", shut[0] !== opened[0], [shut, opened]);
  await shot(page, "otwarte");
  if (MOBILE) {
    const h = await page.evaluate(() => document.querySelector("#rpStructLine button").getBoundingClientRect().height);
    check("„Zmień” ma co najmniej 44 px na dotyku", h >= 44, h);
    await page.keyboard.press("Escape");
    const s1 = await openNow();
    check("Escape zamyka „Zawartość” przed Raportem i oddaje fokus", (await now()) === "rpContentBtn" && s1.report && !s1.content, [await now(), s1]);
    await page.locator("#rpContentBtn").click();
    await page.locator("#rpLookBtn").click();
    await lit(1);
    await page.waitForTimeout(250);
    const s2 = await openNow();
    const swapped = await look();
    check("otwarty „Wygląd” wygląda inaczej niż zamknięty i zamyka „Zawartość”", shut[1] !== swapped[1] && shut[0] === swapped[0] && s2.look && !s2.content, [shut, swapped, s2]);
    await page.keyboard.press("Escape");
    const s3 = await openNow();
    check("Escape zamyka „Wygląd” przed Raportem i oddaje fokus", (await now()) === "rpLookBtn" && s3.report && !s3.look, [await now(), s3]);
    await page.locator("#rpLookBtn").click();
    await page.evaluate(() => { window.__report.close(); window.__report.open(); });
    check("zamknięcie Raportu zamyka też „Wygląd”", await page.evaluate(() => document.getElementById("rpLookBtn").getAttribute("aria-expanded") === "false" && !document.getElementById("reportOverlay").classList.contains("look-open")));
    await page.locator("#rpContentBtn").click();
  }
  await page.locator("#rpStructLine button").click();
  await save(page);
  check("po zapisie z „Zmień” fokus wraca na „Zmień”", (await now()) === "zmien", await now());
  await page.locator("#rpStructLine button").click();
  await page.locator(".rp-struct-dialog button", { hasText: "Rozpoznaj od nowa" }).click();
  check("po „Rozpoznaj od nowa” też", (await now()) === "zmien", await now());

  const field = () => page.evaluate(() => [!document.getElementById("rpScopeQuery").classList.contains("hidden"), document.querySelector('[data-scope="custom"]').getAttribute("aria-expanded")].join());
  await page.evaluate(() => rpToggleContentPanel(false));
  const chip = page.locator('[data-scope="custom"]');
  await chip.click();
  check("„Własny…” otwiera pole", (await field()) === "true,true" && (await now()) === "rpScopeQuery", [await field(), await now()]);
  await chip.click();
  check("drugi klik zamyka pole", (await field()) === "false,false" && (await now()) === "custom", [await field(), await now()]);
  await chip.click();
  await page.keyboard.press("Escape");
  check("Escape zamyka pole, a nie Raport", (await field()) === "false,false" && (await now()) === "custom" && await page.evaluate(() => window.__report.isOpen()), [await field(), await now()]);
  await chip.click();
  await page.locator("#rpScopeQuery").fill("Kowalska");
  await page.keyboard.press("Enter");
  await chip.click();
  check("z włączonym filtrem pole zostaje", (await field()) === "true,true", await field());
  await page.evaluate(() => { rpSetScope({ kind: "view" }); window.__report.close(); });

  await page.evaluate(() => { swbRibbon.openPanel("panel-monthly-summary"); });
  await page.waitForFunction(() => document.getElementById("monthlyStructure")?.offsetParent, null, { timeout: 5000 });
  await page.waitForTimeout(500);
  if (MOBILE) check("notka w panelu ma co najmniej 44 px na dotyku", await page.evaluate(() => document.getElementById("monthlyStructure").getBoundingClientRect().height >= 44));
  await page.locator("#monthlyStructure").click();
  await page.locator(".rp-struct-dialog button", { hasText: "Pierwsza z 3 grup" }).click();
  await page.waitForFunction(() => !swbStructure().question);
  // Na telefonie dotknięcie okna zamyka szufladę, a ta oddaje fokus swojemu przyciskowi.
  check("po odpowiedzi z panelu fokus nie ginie", (await now()) === (MOBILE ? "panelToggle" : "panel"), await now());
}

(async () => {
  const browser = await (process.env.ENGINE === "webkit" ? webkit : chromium).launch();
  const errors = [];
  const run = (...parts) => Promise.all(parts.filter((p) => !process.env.PART || p.name === process.env.PART).map(async (part) => {
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...(MOBILE ? { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true } : { viewport: { width: 1280, height: 900 } }) });
    await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
    await page.goto(APP_URL, { waitUntil: "load" });
    await ready(page);
    await part(page);
    await context.close();
  }));
  await run(cycles); // sama, bo mierzy czas: obok siedmiu innych stron na małym serwerze mierzyłaby tłok, a nie Raport
  await run(bar, memory, panel, roles, numbers, storage, focus);
  check("bez błędów w konsoli", errors.length === 0, errors);
  await browser.close();
  console.log(failed ? `✗ report-structure-ui: ${failed} błędów` : "report-structure-ui: OK");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("✗", e); process.exit(1); });
