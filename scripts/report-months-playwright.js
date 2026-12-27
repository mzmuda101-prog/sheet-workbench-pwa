// report-months-playwright.js — Raport i panel „Podsumowanie miesięczne” liczą miesiące tak samo.
// Trzy niezależne wyniki muszą się zgadzać: Raport, panel i proste zliczenie z danych testu (bez kodu aplikacji).
// Najpierw przykłady policzone ręcznie, potem losowe arkusze. ENGINE=webkit, MOBILE=1 (390 px).
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const SEEDS = Number(process.env.SEEDS || 12);

// Data w danych testu: [rok, miesiąc, dzień]; { t: "…", m: "2026-05" } = data zapisana jako tekst, która liczy się w miesiącu m.
const isDate = (v) => Array.isArray(v);
const monthOf = (v) => (isDate(v) ? `${v[0]}-${String(v[1]).padStart(2, "0")}` : v && v.m) || null;

// Proste zliczenie: każda data w kolumnach `cols` = 1.
function count(rows, cols) {
  const out = {};
  rows.forEach((row) => cols.forEach((c) => {
    const m = monthOf(row[c]);
    if (m) out[m] = (out[m] || 0) + 1;
  }));
  return out;
}
const sorted = (o) => JSON.stringify(Object.entries(o).filter(([, n]) => n).sort());
const months = (from, to) => {
  const out = [];
  let [y, m] = from.split("-").map(Number);
  while (`${y}-${String(m).padStart(2, "0")}` <= to) { out.push(`${y}-${String(m).padStart(2, "0")}`); m += 1; if (m > 12) { m = 1; y += 1; } }
  return out;
};

let failed = 0;
function check(name, cond, got) {
  if (!cond) failed += 1;
  if (!cond || !name.startsWith("los")) console.log(`${cond ? "✅" : "✗"} ${name}${cond ? "" : ` — dostałem: ${JSON.stringify(got)}`}`);
}

let fileNo = 0;
// sheets: [{ top?, head, rows, merges?, fmt?: { kolumna: format liczby } }] — pierwszy jest wczytany, chyba że podano `open`.
async function load(page, sheets, open = 0) {
  const file = `miesiace-${++fileNo}.xlsx`;
  await page.evaluate(({ sheets, open, file }) => {
    const cell = (v) => (Array.isArray(v) ? new Date(v[0], v[1] - 1, v[2]) : v && typeof v === "object" ? v.t : v);
    const Sheets = {};
    const names = sheets.map((_, i) => `Arkusz${i + 1}`);
    sheets.forEach((s, i) => {
      const ws = XLSX.utils.aoa_to_sheet([...(s.top ? [s.top] : []), s.head, ...s.rows.map((r) => r.map(cell))], { cellDates: true, dateNF: "d mmm yy" });
      ws["!merges"] = (s.merges || []).map(([a, b]) => ({ s: { r: 0, c: a }, e: { r: 0, c: b } }));
      Object.entries(s.fmt || {}).forEach(([c, z]) => s.rows.forEach((_, r) => {
        const x = ws[XLSX.utils.encode_cell({ r: r + (s.top ? 2 : 1), c: Number(c) })];
        if (x && x.t === "n") { x.z = z; delete x.w; XLSX.utils.format_cell(x); }
      }));
      Sheets[names[i]] = ws;
    });
    workbook = { SheetNames: names, Sheets, Props: {} };
    currentFileName = file;
    sheetSelect.replaceChildren(...names.map((n) => new Option(n, n)));
    sheetSelect.value = names[open];
    /** @type {any} */ (document.getElementById("autoHeaderRow")).checked = false;
    /** @type {any} */ (document.getElementById("headerRow")).value = sheets[open].top ? "2" : "1";
    window.__loaded = baseRows;
    document.getElementById("loadBtn").click();
  }, { sheets, open, file });
  await page.waitForFunction(({ n, file, name }) => baseRows !== window.__loaded && baseRows.length === n && currentFileName === file && currentSheetName === name && currentDisplayModel?.rows.length === n
    && currentDisplayModel.rows[0].values === baseRows[0].values,
    { n: sheets[open].rows.length, file, name: `Arkusz${open + 1}` });
}

// To, co widać: słupki Raportu z kartki, wartości panelu z ekranu (okno 36 miesięcy), kolumny obu stron.
const read = (page, dateCols = null) => page.evaluate((dateCols) => {
  const panel = /** @type {any} */ (document.getElementById("panel-monthly-summary"));
  panel.open = true;
  monthlySummaryState = { dateCols, metric: "occurrences", measureCols: null, months: 36, anchor: "data", split: true, gap: true };
  forcingAnalysisRender = true;
  try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
  const inPanel = {};
  document.querySelectorAll("#monthlySummary .monthly-row").forEach((r) => {
    const [abbr, y] = r.querySelector(".monthly-label").textContent.split(" ");
    inPanel[`${y}-${String(MONTH_ABBR.pl.indexOf(abbr) + 1).padStart(2, "0")}`] = Number(r.querySelector(".monthly-value").textContent);
  });
  const R = window.__report;
  R.open();
  R.setPreset("detailed");
  const d = R.data();
  const names = Array.from({ length: 12 }, (_, i) => new Date(2026, i, 1).toLocaleDateString("pl-PL", { month: "long" }));
  const sec = document.querySelector('#rpPage [data-section="months"]');
  const bars = Array.from(sec ? sec.querySelectorAll(".rp-bar-row") : []).map((r) => {
    if (!r.querySelector(".rp-bar-label")) return [null, parseInt(r.textContent, 10)]; // „N miesięcy bez danych”
    const [name, y] = r.querySelector(".rp-bar-label").textContent.split(" ");
    return [`${y}-${String(names.indexOf(name) + 1).padStart(2, "0")}`, Number(r.querySelector(".rp-bar-value").textContent.split("·")[0].replace(/\s/g, ""))];
  });
  const out = {
    bars,
    all: d.date ? Object.fromEntries(d.date.months) : {},
    cols: d.date ? (d.date.cols || [d.date.col]).map((c) => c.c) : [],
    title: sec ? sec.querySelector("h2").textContent : "",
    note: sec ? sec.querySelector(".rp-note")?.textContent || "" : "",
    panel: inPanel,
    panelCols: monthlySummaryState.dateCols,
    tile: rpTiles(d).map((x) => `${x.label}: ${x.value}`).join(" | "),
    findings: R.findings(),
    nums: Object.fromEntries(d.numericCols.map((s) => [s.col.name, Math.round(s.sum)])),
    byGroup: d.aggs.filter((a) => a.type === "byGroup").map((a) => Object.fromEntries(a.entries.map((e) => [e.label, Math.round(e.sum)])))[0] || null,
    state: d.state && { mode: d.state.mode, ...d.state.counts, ages: d.state.ages.length },
    duration: d.aggs.filter((a) => a.type === "duration").map((a) => ({ title: a.title, e: Object.fromEntries(a.entries.map((e) => [e.label, [e.count, e.average]])) }))[0] || null,
    compare: d.compare && d.compare.groups.map((g) => [g.label, g.duration]),
    periods: d.periods && { src: d.periods.src, trend: d.periods.trend.map((x) => x.n), sources: d.periods.sources.map((s) => s.label) },
    suggest: rpScopeSuggestions().filter((s) => s.kind === "date").map((s) => [s.label, s.n]),
  };
  R.close();
  return out;
}, dateCols);

// Raport = panel = proste zliczenie; każdy miesiąc od pierwszego do ostatniego na kartce, także z zerem.
function same(name, got, want) {
  const known = Object.keys(want).sort();
  check(`${name}: Raport = proste zliczenie`, sorted(got.all) === sorted(want), [got.all, want]);
  const inWindow = Object.keys(got.panel);
  check(`${name}: panel = proste zliczenie`, inWindow.length === 36 && inWindow.every((m) => got.panel[m] === (want[m] || 0)), got.panel);
  check(`${name}: te same kolumny w obu`, JSON.stringify(got.cols) === JSON.stringify(got.panelCols), [got.cols, got.panelCols]);
  barsOk(name, got, want);
}

// Kartka: najnowsze miesiące z danymi, przerwy jako zera albo jeden wiersz „N miesięcy bez danych”, wszystko na jednej stronie.
function barsOk(name, { bars, note }, want) {
  const known = Object.keys(want).sort();
  const shown = bars.filter(([m, n]) => m && n).map(([m]) => m);
  const all = shown.length ? months(shown[0], known[known.length - 1]) : [];
  const empty = all.filter((m) => !want[m]).length;
  const skipped = note.includes(`pomija miesiące bez danych: ${empty}.`); // bardzo rzadkie dane: same miesiące z danymi i podpis
  let at = 0;
  const steps = bars.every(([m, n]) => {
    const part = all.slice(at, at + (m ? 1 : n));
    at += part.length;
    return m ? part[0] === m && n === (want[m] || 0) : part.length === n && n >= 2 && part.every((x) => !want[x]);
  });
  check(`${name}: na kartce miesiące po kolei, bez ukrytych`, (skipped ? empty > 6 && bars.length === shown.length && bars.every(([m, n]) => want[m] === n) : steps && at === all.length)
    && bars.length <= 24 && JSON.stringify(shown) === JSON.stringify(known.slice(-18)), [bars, note]);
}

const GROUP = ["Osoba", "od", "do"];
const numbered = (n) => Array.from({ length: n }, (_, i) => GROUP.map((h) => (i ? `${h}${i + 1}` : h))).flat();
const blocks = (n, label) => ({ top: ["", ...Array.from({ length: n }, (_, i) => [label(i), "", ""]).flat()], merges: Array.from({ length: n }, (_, i) => [1 + i * 3, 3 + i * 3]) });

async function handMade(page) {
  // Trzy grupy, numerowane nagłówki. Starty: sty 2, lut 1 | cze 1, lis 1 | gru 1. Przełom roku: koniec w styczniu 2027.
  const rows = [
    ["1", "Ala", [2026, 1, 5], [2026, 2, 4], "Ola", [2026, 6, 1], [2026, 6, 11], "Ewa", [2026, 12, 20], [2027, 1, 9]],
    ["2", "Jan", [2026, 1, 9], [2026, 1, 19], "Ala", [2026, 11, 2], null, null, null, null],
    ["3", "Ola", [2026, 2, 1], null, null, null, null, null, null, null],
  ];
  const hand = { "2026-01": 2, "2026-02": 1, "2026-06": 1, "2026-11": 1, "2026-12": 1 };
  await load(page, [{ head: ["Nr.", ...numbered(3)], rows }]);
  let r = await read(page);
  same("numerowane grupy", r, hand);
  check("numerowane grupy: 12 słupków, lipiec 0", r.bars.length === 12 && r.bars[6][0] === "2026-07" && r.bars[6][1] === 0, r.bars);
  check("tytuł i podpis mówią, co jest liczone", r.title === "Wystąpienia w miesiącach · od, od2, od3" && r.note.includes("6 w 3 wierszach"), [r.title, r.note]);
  check("kafelek z datami obejmuje dalsze grupy", /Daty · od, od2, od3: 5 sty( 2026)? – 20 gru 2026/.test(r.tile), r.tile);
  check("wniosek z datami obejmuje dalsze grupy", r.findings.some((f) => f.includes("od, od2, od3") && f.includes("20 gru 2026")), r.findings);
  check("końce osobno: panel na „do” ma styczeń 2027", (await read(page, [3, 6, 9])).panel["2027-01"] === 1);

  // Te same dane, identyczne nagłówki pod scalonymi etykietami (aplikacja dopisuje „(2)”).
  await load(page, [{ ...blocks(3, (i) => `${i + 1} Cykl`), head: ["Nr.", ...GROUP, ...GROUP, ...GROUP], rows }]);
  same("scalone nagłówki", await read(page), hand);

  // Inne nazwy grup i pól.
  await load(page, [{ ...blocks(3, (i) => ["Montaż", "Serwis", "Odbiór"][i]), head: ["Lp", ...Array(3).fill(["Ekipa", "Wyjazd", "Powrót"]).flat()], rows }]);
  same("grupy o innych nazwach", await read(page), hand);

  // Daty zapisane jako tekst liczą się tak jak w panelu; zwykły tekst i goła liczba nie.
  const T = (t, m) => ({ t, m });
  await load(page, [{ head: ["Nr.", "Data"], rows: [
    ["1", [2026, 3, 3]], ["2", T("5 maj 26", "2026-05")], ["3", T("06.05.2026", "2026-05")], ["4", T("2026-06-01", "2026-06")], ["5", [2026, 3, 9]],
    ["6", T("brak")], ["7", T("Maja Nowak 5")], ["8", 12], ["9", T("ul. Majowa 7, 2026")], ["10", [2026, 6, 30]], ["11", [2026, 7, 1]], ["12", [2026, 7, 2]],
    ["13", [2026, 7, 3]], ["14", [2026, 7, 4]], ["15", [2026, 7, 5]], ["16", [2026, 7, 6]], ["17", [2026, 7, 7]], ["18", [2026, 7, 8]], ["19", [2026, 7, 9]], ["20", [2026, 7, 10]],
  ] }]);
  r = await read(page);
  same("daty jako tekst", r, { "2026-03": 2, "2026-05": 2, "2026-06": 2, "2026-07": 10 });
  check("jedna kolumna daty: tytuł o wierszach, bez podpisu o wystąpieniach", r.title === "Wiersze w miesiącach · Data" && !r.note, [r.title, r.note]);

  // Zwykła tabela: „Data” i „Data (2)” to nie grupy, liczy się jedna kolumna (jak wcześniej).
  await load(page, [{ head: ["Klient", "Data", "Data", "Uwagi"], rows: [["A", [2026, 1, 1], [2026, 9, 1], "x"], ["B", [2026, 3, 1], [2026, 9, 2], "y"], ["C", [2026, 3, 2], null, "z"]] }]);
  r = await read(page);
  same("zwykła tabela", r, { "2026-01": 1, "2026-03": 2 });
  check("zwykła tabela: tylko pierwsza data", JSON.stringify(r.cols) === "[1]", r.cols);

  // Drugi arkusz liczy swoje dane, nie pierwszego.
  await load(page, [{ head: ["Nr.", ...numbered(3)], rows }, { head: ["Kto", "Start", "Koniec", "Start2", "Koniec2"], rows: [["A", [2025, 12, 31], null, [2026, 1, 1], null], ["B", [2025, 12, 30], null, null, null]] }], 1);
  same("drugi arkusz", await read(page), { "2025-12": 2, "2026-01": 1 });
}

async function otherSections(page) {
  // Grupy bez etykiet i bez numerów → „Stan” wg dat; czas trwania i porównanie ze wszystkich grup.
  // Biuro: 10, 20 i 30 dni (średnio 20); Teren: 10 dni. Otwarte: wiersze 2 i 4 (ostatnia grupa bez końca).
  const head = ["Typ", "Osoba", "od", "do", "Osoba", "od", "do"];
  const rows = [
    ["Biuro", "Ala", [2026, 1, 1], [2026, 1, 11], "Ola", [2026, 5, 1], [2026, 5, 21]],
    ["Biuro", "Jan", [2026, 2, 1], [2026, 3, 3], "Ewa", [2026, 6, 1], null],
    ["Biuro", "Iza", null, null, null, null, null],
    ["Teren", "Jan", [2026, 3, 1], [2026, 3, 11], "Ala", [2026, 6, 5], null],
    ["Teren", "Ula", null, null, null, null, null],
    ["Teren", "Ula", null, null, null, null, null],
  ];
  await load(page, [{ head, rows }]);
  const r = await read(page);
  same("grupy bez etykiet", r, { "2026-01": 1, "2026-02": 1, "2026-03": 1, "2026-05": 1, "2026-06": 2 });
  check("stan: 2 otwarte, 1 zamknięty", r.state && r.state.open === 2 && r.state.closed === 1 && r.state.ages === 2, r.state);
  check("czas trwania ze wszystkich grup", r.duration && JSON.stringify(r.duration.e) === JSON.stringify({ Biuro: [3, 20], Teren: [1, 10] }) && r.duration.title.includes("wszystkie grupy"), r.duration);
  const byLabel = Object.fromEntries((r.compare || []).map(([l, d]) => [l, d && [d.n, d.avg]]));
  check("porównanie grup: czas ze wszystkich grup", JSON.stringify([byLabel.Biuro, byLabel.Teren]) === "[[3,20],[1,10]]", r.compare);
  check("okresy: jedno źródło na pole, z dalszymi grupami", r.periods && JSON.stringify(r.periods.trend.slice(0, 5)) === "[1,1,1,0,1]" && r.periods.sources[0] === "„od, od (2)”", r.periods);

  // Panel, średnia „Długość”: trzecia grupa ma datę bez długości, więc jej miesiąc zostaje pusty, a nie bierze długości z drugiej.
  const long = Array.from({ length: 4 }, (_, i) => [String(i + 1), [2026, 1, 2 + i], 10, [2026, 2, 2 + i], 20, i ? null : [2026, 3, 1], null]);
  await load(page, [{ head: ["Nr.", "od", "Dni", "od2", "Dni2", "od3", "Dni3"], rows: long }]);
  const avg = await page.evaluate(() => {
    monthlySummaryState = { dateCols: null, metric: "avg", measureCols: null, months: 3, anchor: "data", split: true, gap: true };
    forcingAnalysisRender = true;
    try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
    return Array.from(document.querySelectorAll("#monthlySummary .monthly-value")).map((el) => el.textContent);
  });
  check("panel: średnia z tej samej grupy (10, 20, brak)", JSON.stringify(avg) === '["10","20","0"]', avg);

  // Podpowiedź „najnowszy miesiąc” widzi datę z dalszej grupy: grudzień mają trzy wiersze tylko w od2.
  const many = Array.from({ length: 8 }, (_, i) => [String(i + 1), `P${i}`, [2026, 1 + (i % 3), 2], [2026, 4, 2], i < 3 ? "Q" : null, i < 3 ? [2024, 12, 5 + i] : null, null]);
  many.forEach((row) => { if (row[5]) row[5] = [2026, 12, row[5][2]]; });
  await load(page, [{ head: ["Nr.", ...numbered(2)], rows: many }]);
  const s = (await read(page)).suggest;
  check("podpowiedź zakresu: grudzień 2026 z 3 wierszami", s.some(([label, n]) => label === "grudzień 2026" && n === 3), s);
}

// Przykłady z recenzji: tabele, w których podobna nazwa, liczba albo tekst udawały grupę lub datę.
async function lookAlikes(page) {
  const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  const eq = (name, got, want) => check(name, JSON.stringify(got) === JSON.stringify(want), got);
  const get = async (sheet) => { await load(page, [sheet]); return read(page); };
  const region = (i) => (i % 2 ? "A" : "B");
  let r;

  // 1. Łączenie kolumn po podobnej nazwie.
  r = await get({ head: ["Klient", "Region", "Data", "Marża", "Marża %"], rows: N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], 100, 20]) });
  eq("Marża i Marża % osobno", r.nums, { "Marża": 600, "Marża %": 120 });
  r = await get({ head: ["Klient", "Region", "Data", "Cena €", "Cena $"], rows: N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], 100.5, 110.5]) });
  eq("Cena € i Cena $ osobno", r.nums, { "Cena €": 603, "Cena $": 663 });
  r = await get({ head: ["Klient", "Region", "Kwota", "Kwota1", "Kwota2"], rows: N(6, (i) => [`K${i}`, region(i), 100 + i * 7, 60 + i * 7, 40]) });
  eq("Kwota = Kwota1 + Kwota2 liczona raz", [r.nums, r.byGroup], [{ "Kwota (2 kol.)": 705, Kwota: 705 }, { A: 363, B: 342 }]);
  r = await get({ head: ["Klient", "Region", "Data", "Kwota", "Kwota2"], rows: N(4, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], 100 * (i + 1), 123 * (i + 1)]) });
  eq("Kwota i Kwota2 osobno", r.nums, { Kwota: 1000, Kwota2: 1230 });
  r = await get({ head: ["Klient", "Region", "Data 1", "Data 2"], rows: N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], [2026, 1 + i, 13]]) });
  eq("Data 1 i Data 2: początek i koniec, 6 wierszy i 10 dni", [Object.values(r.all), r.cols, (r.compare || []).map(([, d]) => d && [d.n, d.avg])], [[1, 1, 1, 1, 1, 1], [2], [[3, 10], [3, 10]]]);
  check("Data 1 zostaje źródłem okresów", r.periods && r.periods.sources.includes("„Data 1”"), r.periods);
  r = await get({ head: ["Klient", "Region", "Start1", "Start2", "Koniec"], rows: N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 1], [2026, 1 + i, 11], [2026, 1 + i, 21]]) });
  eq("wspólny koniec liczy się raz: 20 dni", (r.compare || []).map(([, d]) => d && [d.n, d.avg]), [[3, 20], [3, 20]]);
  r = await get({ head: ["Region", "Klient", "Data od", "Kwota", "Data od2", "Kwota2", "Data do"], rows: N(6, (i) => [region(i), `K${i}`, [2026, 1 + i, 1], 5, [2026, 1 + i, 11], 5, [2026, 1 + i, 21]]) });
  eq("wspólny koniec obok prawdziwych grup też raz", [(r.compare || []).map(([, d]) => d && d.n), Object.values(r.all)], [[3, 3], [2, 2, 2, 2, 2, 2]]);

  // 2. Co jest datą.
  r = await get({ head: ["Klient", "Region", "Wyjazd", "Wyjazd2"], rows: N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], i < 3 ? 5 + i : null]) });
  same("liczby 5, 6, 7 obok dat", r, Object.fromEntries(N(6, (i) => [`2026-0${1 + i}`, 1])));
  const sparse = { head: ["Nr.", "Typ", "od", "do", "od2", "do2", "od3", "do3"], rows: [
    ["1", "A", [2026, 1, 5], null, [2026, 4, 1], null, 12, null], ["2", "B", [2026, 2, 5], null, [2026, 5, 1], null, [2026, 7, 1], null],
    ["3", "A", [2026, 3, 5], null, [2026, 5, 2], null, null, null], ["4", "A", [2026, 3, 6], null, null, null, null, null]] };
  same("goła liczba 12 w od3", await get(sparse), { "2026-01": 1, "2026-02": 1, "2026-03": 2, "2026-04": 1, "2026-05": 2, "2026-07": 1 });
  await page.evaluate(() => { viewRows = baseRows.filter((_, i) => i !== 1); renderActiveTable(); });
  same("goła liczba 12 w od3 po filtrze", await read(page), { "2026-01": 1, "2026-03": 2, "2026-04": 1, "2026-05": 1 });
  r = await get({ head: ["Data", "Klient", "Kwota"], rows: ["maj 2026", "cze 2026"].flatMap((m, k) => [[{ t: m }, null, null], ...N(8, (i) => [[2026, 5 + k, 2 + i], `K${i}`, 100 + i])]) });
  same("wiersze sekcji „maj 2026” nie są styczniem", r, { "2026-05": 8, "2026-06": 8 });
  r = await get({ head: ["Klient", "Miesiąc", "Kwota"], rows: N(12, (i) => [`K${i}`, ["sty 2026", "lut 2026", "maj 2026", "lis 2026"][i % 4], 100 + i * 3]) });
  eq("kolumna z samym „maj 2026”: brak osi dni w obu", [r.all, r.panel], [{}, {}]);
  r = await get({ head: ["Osoba", "Kod", "Wersja", "Data"], rows: N(4, (i) => [`Jan ${i + 1}`, `May ${i + 1}`, ["1.2.24", "1.2.25", "1.2.26", "2.1.26"][i], i < 3 ? [2026, 1 + i, 5] : null]) });
  same("„Jan 1”, „May 1” i wersje to nie daty", r, { "2026-01": 1, "2026-02": 1, "2026-03": 1 });
  r = await get({ head: ["Klient", "Kwota", "Ilość", "Data"], fmt: { 1: '#,##0 "zł"', 2: '0 "szt."' }, rows: N(4, (i) => [`K${i}`, 100 * (i + 1), 10 * (i + 1), i < 3 ? [2026, 1 + i, 5] : null]) });
  same("100 zł i 10 szt. to liczby", r, { "2026-01": 1, "2026-02": 1, "2026-03": 1 });
  eq("100 zł i 10 szt. mają sumy", r.nums, { Kwota: 1000, "Ilość": 100 });
  r = await get({ head: ["Produkt", "Kwota", "Ilość"], fmt: { 1: '#,##0 "zł"', 2: '0 "szt."' }, rows: N(3, (i) => [`P${i}`, 100 * (i + 1), 10 * (i + 1)]) });
  eq("tabela bez dat: brak osi w obu", [r.all, r.panel], [{}, {}]);
  // Liczba pokazana jako data (Excel trzyma daty jako liczby): 46027 = 5 stycznia 2026.
  eq("liczba jest datą, gdy tak ją widać", await page.evaluate(() => [[46027, "05.01.2026"], [46027, "5 sty 26"], [46027, "1/5/26"], [46027, "styczeń 2026"], [46027, "46027"], [46027, "46 027 zł"], [100, "100 marek"]]
    .map(([value, shown]) => !!swbDateIn({ values: [value], display: [shown] }, 0, false))), [true, true, true, true, false, false, false]);
  eq("tekst jest datą z dniem, miesiącem i rokiem", await page.evaluate(() => ["1 maj 26", "06.05.2026", "2026-05-06", "5.01.26", "maj 2026", "Jan 1", "12", "31.02.2026"]
    .map((shown) => !!swbDateIn({ values: [shown], display: [shown] }, 0))), [true, true, true, true, false, false, false, false]);

  // 3. Czas trwania wg osoby: osoba i czas z tej samej grupy. Układ: Nr., osiem razy Osoba, od, do, Długość.
  const names = ["Ala", "Jan", "Ola", "Marek"];
  const rows = N(563, (i) => [i + 1, region(i), ...N(8, (g) => {
    if (g > (i * 7) % 8) return [null, null, null, null]; // dalsze grupy coraz rzadsze
    const len = 10 + g * 5 + (i % 3);
    const end = new Date(2026, g, 1 + (i % 28) + len);
    return [names[(i + g * g) % 4], [2026, 1 + g, 1 + (i % 28)], [end.getFullYear(), end.getMonth() + 1, end.getDate()], len];
  }).flat()]);
  r = await get({ head: ["Nr.", "Region", ...N(8, (g) => ["Osoba", "od", "do", "Długość"].map((h) => (g ? `${h}${g + 1}` : h))).flat()], rows });
  same("563 wiersze i 8 grup", r, count(rows, N(8, (g) => 3 + g * 4)));
  const person = {};
  const place = {};
  rows.forEach((row) => N(8, (g) => {
    if (!row[2 + g * 4]) return;
    [[person, row[2 + g * 4]], [place, row[1]]].forEach(([o, k]) => { o[k] = o[k] || [0, 0]; o[k][0] += 1; o[k][1] += row[5 + g * 4]; });
  }));
  const avg = (o) => sorted(Object.fromEntries(Object.entries(o).map(([k, [n, sum]]) => [k, [n, Math.round((sum / n) * 1e6)]])));
  const round = (o) => sorted(Object.fromEntries(Object.entries(o || {}).map(([k, [n, a]]) => [k, [n, Math.round(a * 1e6)]])));
  const byWhat = await page.evaluate(() => {
    const R = window.__report;
    R.open();
    const out = {};
    ["Osoba", "Region"].forEach((name) => {
      const d = R.data();
      const cat = rpCategories(d.cols, d.rows).find((c) => c.col.name === name);
      rpSetCompareBy(`col:${name}`);
      const aggs = rpAutoAggregations({ ...d, category: cat });
      const of = (type, v) => Object.fromEntries(aggs.filter((a) => a.type === type).slice(0, 1).flatMap((a) => a.entries.map((e) => [e.label, v(e)])));
      out[name] = {
        duration: of("duration", (e) => [e.count, e.average]),
        sum: of("byGroup", (e) => e.sum),
        compare: Object.fromEntries(R.data().compare.groups.map((g) => [g.label, [g.duration.n, g.duration.avg]])),
      };
    });
    rpSetCompareBy("");
    R.close();
    return out;
  });
  [["Osoba", person], ["Region", place]].forEach(([name, want]) => {
    check(`czas trwania wg „${name}” = proste zliczenie`, round(byWhat[name].duration) === avg(want), [byWhat[name].duration, want]);
    check(`porównanie wg „${name}” = proste zliczenie`, round(byWhat[name].compare) === avg(want), [byWhat[name].compare, want]);
    check(`suma długości wg „${name}” = proste zliczenie`, sorted(byWhat[name].sum) === sorted(Object.fromEntries(Object.entries(want).map(([k, [, sum]]) => [k, sum]))), [byWhat[name].sum, want]);
  });

  // 4. Wykres miesięcy: literówka w roku nie chowa prawdziwych miesięcy, a całość mieści się na poziomym A4.
  r = await get({ head: ["Klient", "Region", "od"], rows: [...N(24, (i) => [`K${i}`, region(i), [2025 + Math.floor(i / 12), 1 + (i % 12), 3]]), ["X", "A", [2206, 5, 3]]] });
  check("rok 2206: 17 prawdziwych miesięcy zostaje na wykresie", r.bars.filter(([m, n]) => m && m < "2100" && n === 1).length === 17 && r.bars.length === 19 && r.bars[17][0] === null, r.bars);
  check("rok 2206: podpis mówi o 7 wcześniejszych datach", / 7\.$/.test(r.note), r.note);
  await get({ head: ["Klient", "od"], rows: [...N(40, (i) => [`K${i}`, [2024 + Math.floor((i + 1) / 12), 1 + ((i + 1) % 12), 3]]).filter((_, i) => i !== 21 && i !== 22 && i !== 25 && i !== 30 && i !== 34 && i !== 37), ["Y", [2031, 1, 1]]] });
  const bad = await page.evaluate(() => {
    const R = window.__report;
    R.open();
    R.setPreset("detailed");
    const out = { landscape: null, rows: 0 };
    rpPrefs.orient = "landscape";
    rpRender();
    out.landscape = rpPageMm().w > rpPageMm().h;
    out.rows = document.querySelectorAll('#rpPage [data-section="months"] .rp-bar-row').length;
    out.bad = ["normal", "large"].flatMap((size) => ["narrow", "normal", "wide"].flatMap((margin) => {
      rpPrefs.size = size;
      rpPrefs.margin = margin;
      rpRender();
      return R.marginViolations().map((x) => [size, margin, x]);
    }));
    rpPrefs.size = "normal";
    rpPrefs.margin = "normal";
    rpPrefs.orient = "auto";
    rpRender();
    R.close();
    return out;
  });
  check("miesiące mieszczą się na poziomym A4: każdy margines i wielkość tekstu", bad.landscape && bad.rows > 18 && bad.bad.length === 0, bad);
}

// Arkusz z grup podanych jako listy nagłówków (pola: Osoba, od, do, Długość; null = kolumna obca) + niezależne zliczenie.
// Grupa g (od 0): start w miesiącu g+1, 10 dni do końca, długość 10–14. 10 wierszy, osoby O0–O2.
function groupSheet(groups) {
  const head = ["Nr."];
  const rows = Array.from({ length: 10 }, (_, i) => [i + 1]);
  const want = { months: {}, days: {}, sum: {}, total: 0 };
  groups.forEach((fields, g) => {
    const has = (k) => fields.some(([f]) => f === k);
    rows.forEach((row, i) => {
      const v = { Osoba: `O${(i + g) % 3}`, od: [2026, 1 + g, 1 + i], do: [2026, 1 + g, 11 + i], "Długość": 10 + ((i * 7) % 5), Uwagi: "x" };
      fields.forEach(([f]) => row.push(v[f]));
      const who = has("Osoba") ? v.Osoba : "(puste)";
      const m = monthOf(v.od);
      if (has("od")) want.months[m] = (want.months[m] || 0) + 1;
      if (has("od") && has("do")) { want.days[who] = want.days[who] || [0, 10]; want.days[who][0] += 1; }
      if (has("Długość")) { want.sum[who] = (want.sum[who] || 0) + v["Długość"]; want.total += v["Długość"]; }
    });
    head.push(...fields.map(([, h]) => h));
  });
  return { sheet: { head, rows }, want };
}

// Grupy nierówne: brakuje pola, inny nagłówek, obca kolumna, ucięty koniec. Kolumny łączy pole i numer.
async function uneven(page) {
  const F = ["Osoba", "od", "do", "Długość"];
  const num = (n, edit = () => {}) => { const g = Array.from({ length: n }, (_, i) => F.map((f) => [f, i ? `${f}${i + 1}` : f])); edit(g); return g; };
  const bare = (n, edit) => num(n, edit).map((g) => g.map(([f, h]) => [f, h.replace(/\d+$/, "")]));
  const drop = (g, f) => g.filter(([x]) => x !== f);
  const cases = {
    "8 równych grup": num(8),
    "8 grup, Osoba5 zapisana „Osba5”": num(8, (g) => { g[4][0][1] = "Osba5"; }),
    "8 grup, Osoba5 zapisana „Osoba 5 (zast.)”": num(8, (g) => { g[4][0][1] = "Osoba 5 (zast.)"; }),
    "8 grup, Uwagi po 4. grupie": num(8, (g) => { g[3].push(["Uwagi", "Uwagi"]); }),
    "8 grup bez Długość3": num(8, (g) => { g[2] = drop(g[2], "Długość"); }),
    "3 grupy bez Długość2": num(3, (g) => { g[1] = drop(g[1], "Długość"); }),
    "3 grupy bez do2": num(3, (g) => { g[1] = drop(g[1], "do"); }),
    "3 grupy bez Osoba2": num(3, (g) => { g[1] = drop(g[1], "Osoba"); }),
    "ucięta ostatnia grupa: Osoba4, od4": num(4, (g) => { g[3] = g[3].slice(0, 2); }),
    "te same nagłówki, 8 grup": bare(8),
    "te same nagłówki, Uwagi po 2. grupie": bare(4, (g) => { g[1].push(["Uwagi", "Uwagi"]); }),
    "te same nagłówki, 2. grupa bez Długość": bare(3, (g) => { g[1] = drop(g[1], "Długość"); }),
    "te same nagłówki, 2. grupa bez Osoba": bare(3, (g) => { g[1] = drop(g[1], "Osoba"); }),
    "te same nagłówki, ucięta ostatnia: Osoba, od": bare(4, (g) => { g[3] = g[3].slice(0, 2); }),
  };
  for (const [name, groups] of Object.entries(cases)) {
    const { sheet, want } = groupSheet(groups);
    await load(page, [sheet]);
    const r = await read(page);
    same(name, r, want.months);
    check(`${name}: suma długości ${want.total}`, r.nums[Object.keys(r.nums)[0]] === want.total, r.nums);
    check(`${name}: długość wg osoby`, sorted(r.byGroup || {}) === sorted(want.sum), [r.byGroup, want.sum]);
    check(`${name}: czas wg osoby`, sorted((r.duration || {}).e || {}) === sorted(want.days), [r.duration, want.days]);
    // Panel, suma „Długość”: każda długość w miesiącu startu swojej grupy; grupa bez długości ma 0.
    const sums = await page.evaluate(() => {
      monthlySummaryState = { dateCols: null, metric: "sum", measureCols: null, months: 12, anchor: "data", split: true, gap: true };
      forcingAnalysisRender = true;
      try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
      return Array.from(document.querySelectorAll("#monthlySummary .monthly-value")).map((el) => Number(el.textContent.replace(/\s/g, ""))).filter((_, i, all) => i >= all.length - 8);
    });
    const byMonth = groups.map((g) => (g.some(([f]) => f === "Długość") ? 120 : 0));
    check(`${name}: panel, suma długości w miesiącu swojej grupy`, JSON.stringify(sums.slice(-groups.length)) === JSON.stringify(byMonth), [sums, byMonth]);
  }

  // Sumy „Kwota, Ilość” przed „Kwota1, Ilość1, Kwota2, Ilość2” nie są trzecią grupą; kolejne liczby 10, 11, 12 w rzadkiej grupie to nadal długości.
  const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  await load(page, [{ head: ["Klient", "Kwota", "Ilość", "Kwota1", "Ilość1", "Kwota2", "Ilość2"], rows: N(4, (i) => [`K${i}`, 30 + 5 * i, 3, 10 + 5 * i, 1, 20, 2]) }]);
  let x = await read(page);
  check("suma obok swoich części liczona raz", sorted(x.nums) === sorted({ Kwota: 150, "Kwota (2 kol.)": 150, "Ilość": 12, "Ilość (2 kol.)": 12 }), x.nums);
  await load(page, [{ head: ["Nr.", "Osoba", "od", "Długość", "Osoba2", "od2", "Długość2"], rows: N(9, (i) => [i + 1, `O${i % 3}`, [2026, 1, 1 + i], 20 + (i % 4), ...(i < 3 ? ["O0", [2026, 2, 1 + i], 10 + i] : [null, null, null])]) }]);
  x = await read(page);
  check("długości 10, 11, 12 w drugiej grupie nie znikają", x.nums["Długość (2 kol.)"] === 192 + 33, x.nums);

  // Neon, runda 2: brak kolumny Długość2 i bardzo rzadkie dane.
  await load(page, [{ head: ["Nr.", "od", "do", "Długość", "od2", "do2", "od3", "do3", "Długość3"], rows: [
    [1, [2026, 1, 5], [2026, 1, 15], 10, [2026, 2, 5], [2026, 2, 15], [2026, 3, 5], [2026, 3, 25], 20],
    [2, [2026, 1, 6], [2026, 1, 16], 10, [2026, 2, 6], [2026, 2, 16], [2026, 3, 6], [2026, 3, 26], 20],
    [3, [2026, 1, 7], [2026, 1, 17], 10, [2026, 2, 7], [2026, 2, 17], null, null, null]] }]);
  same("bez Długość2", await read(page), { "2026-01": 3, "2026-02": 3, "2026-03": 2 });

  // Neon, runda 2: 12 w od3 nie jest początkiem z 1900 roku. Biuro: 10, 9, 10, 10 dni; Teren: 10, 10.
  await load(page, [{ head: ["Nr.", "Typ", "od", "do", "od2", "do2", "od3", "do3"], rows: [
    [1, "Biuro", [2026, 1, 1], [2026, 1, 11], [2026, 2, 1], [2026, 2, 10], 12, [2026, 6, 1]],
    [2, "Biuro", [2026, 1, 2], [2026, 1, 12], [2026, 2, 2], [2026, 2, 12], null, null],
    [3, "Teren", [2026, 1, 3], [2026, 1, 13], null, null, null, null],
    [4, "Teren", [2026, 1, 4], [2026, 1, 14], null, null, null, null]] }]);
  const r = await read(page);
  check("czas trwania bez 12 z od3", r.duration && JSON.stringify(r.duration.e) === JSON.stringify({ Teren: [2, 10], Biuro: [4, 9.75] }) || JSON.stringify(r.duration?.e) === JSON.stringify({ Biuro: [4, 9.75], Teren: [2, 10] }), r.duration);
}

// Co jest datą: tekst, goły numer Excela, liczba w każdym formacie daty (jak z formuły) i prawdziwy plik.
async function formats(page) {
  const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  const p2 = (n) => String(n).padStart(2, "0");
  const sheet = (h, vals, fmt) => ({ head: ["Klient", "Region", h], rows: vals.map((v, i) => [`K${i}`, i % 2 ? "A" : "B", v]), ...(fmt ? { fmt: { 2: fmt } } : {}) });
  const four = { "2026-01": 2, "2026-02": 2, "2026-03": 2, "2026-04": 2 };
  const text = (f) => N(8, (i) => ({ t: f(3 + i, 1 + (i % 4)) }));
  const en = ["Jan", "Feb", "Mar", "Apr"];
  // 46023 = 1 stycznia 2026; co 15 dni: 1, 16, 31 sty, 15 lut, 2, 17 mar, 1, 16 kwi.
  const serial = N(8, (i) => 46023 + i * 15);
  const eight = { "2026-01": 3, "2026-02": 1, "2026-03": 2, "2026-04": 2 };
  const cases = [
    ["Termin „05.05.26”", sheet("Termin", text((d, m) => `${p2(d)}.${p2(m)}.26`)), four],
    ["Data „05-May-26”", sheet("Data", text((d, m) => `${p2(d)}-${en[m - 1]}-26`)), four],
    ["Data „5 maja 2026”", sheet("Data", text((d, m) => `${d} ${["stycznia", "lutego", "marca", "kwietnia"][m - 1]} 2026`)), four],
    ["Data ISO z godziną", sheet("Data", text((d, m) => `2026-${p2(m)}-${p2(d)}T10:30:00Z`)), four],
    ["Zwrot: 7 dat i 3 × „03.05.26”", sheet("Zwrot", [...N(7, (i) => [2026, 1 + (i % 3), 5]), { t: "03.05.26" }, { t: "04.05.26" }, { t: "05.05.26" }]), { "2026-01": 3, "2026-02": 2, "2026-03": 2, "2026-05": 3 }],
    ["gołe numery Excela w od", sheet("od", serial), eight],
    ["6 dat i 2 gołe numery w od", sheet("od", [...N(6, (i) => [2026, 1 + (i % 3), 5]), 46143, 46144]), { "2026-01": 2, "2026-02": 2, "2026-03": 2, "2026-05": 2 }],
    ["4 daty i małe liczby w od", sheet("od", [...N(8, (i) => [2026, 1 + (i % 4), 5]), 12, 7]), four],
    ...['dd.mm.yyyy "r."', "mm/dd/yyyy h:mm AM/PM", "ddd, dd.mm.yyyy", "dddd", "d mmm yy", "mmmm yyyy", "mm.yyyy", "dd.mm", "yyyy"]
      .map((z) => [`liczba w formacie ${z}`, sheet("od", serial.map((v) => v + (z.includes("h:") ? 0.6041667 : 0)), z), eight]),
  ];
  for (const [name, s, want] of cases) {
    await load(page, [s]);
    const r = await read(page);
    same(name, r, want);
    if (name.startsWith("liczba")) check(`${name}: to nie jest suma liczb`, Object.keys(r.nums).length === 0, r.nums);
  }

  // Teksty podobne do dat nie zabierają miejsca prawdziwej kolumnie dat, choć jest ich więcej.
  await load(page, [{ head: ["Osoba", "Kod", "Wersja", "Data"], rows: N(12, (i) => [`Jan ${1 + i}`, `May ${1 + i}`, `1.${1 + i}.24`, i < 9 ? [2026, 1 + (i % 3), 5] : null]) }]);
  same("„Jan 1”, „May 1”, „1.2.24” obok Daty", await read(page), { "2026-01": 3, "2026-02": 3, "2026-03": 3 });
  // Tekstowe numery w „Nr.” (po 10000 też) nie są datami.
  await load(page, [{ head: ["Nr.", "Data"], rows: N(12, (i) => [String(i < 6 ? 1 + i : 20000 + i), i < 9 ? [2026, 1 + (i % 3), 5] : null]) }]);
  same("tekstowe numery w Nr.", await read(page), { "2026-01": 3, "2026-02": 3, "2026-03": 3 });

  // Prawdziwy plik .xlsx wybrany z dysku: dwie grupy, w drugiej daty z formuł, format z „r.” i z godziną.
  const file = await page.evaluate(() => {
    const ws = XLSX.utils.aoa_to_sheet([["Klient", "od", "do", "od2", "do2"], ...Array.from({ length: 8 }, (_, i) => [`K${i}`, 46023 + i * 15, 46033 + i * 15, 46143 + i, 46153 + i])]);
    Object.keys(ws).filter((a) => /^[BCDE]\d+$/.test(a) && a.slice(1) !== "1").forEach((a) => {
      ws[a].z = { B: 'dd.mm.yyyy "r."', C: "dd.mm.yyyy hh:mm", D: "ddd, dd.mm.yyyy", E: "d mmm yy" }[a[0]];
      if (a[0] === "E") ws[a].f = `D${a.slice(1)}+10`;
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "A");
    return XLSX.write(wb, { type: "base64", bookType: "xlsx" });
  });
  await page.setInputFiles("#fileInput", { name: "prawdziwy.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(file, "base64") });
  await page.waitForFunction(() => currentFileName === "prawdziwy.xlsx" && baseRows.length === 8 && currentDisplayModel?.rows[0]?.values === baseRows[0].values);
  same("prawdziwy plik", await read(page), { ...eight, "2026-05": 8 });
}

// Runda 3 recenzji: suma obok części, numery wersji, kwoty z „do” i „od” w nazwie, data całego wiersza obok uciętej grupy.
async function roundThree(page) {
  const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  const get = async (head, rows, extra = {}) => { await load(page, [{ head, rows, ...extra }]); return read(page); };
  const has = (name, got, want) => check(name, Object.entries(want).every(([k, v]) => sorted({ x: got[k] }) === sorted({ x: v })), Object.fromEntries(Object.keys(want).map((k) => [k, got[k]])));
  const region = (i) => (i % 2 ? "A" : "B");
  const list = (o) => sorted(o || {});
  let r;

  // 1. „Netto” to pierwsza grupa tylko wtedy, gdy dalsze numery są jej ciągiem dalszym (2, 3…). 8 i 23, lata i 1, 2 to części sumy.
  // Netto 8: 100, 110, 120, 130 = 460; Netto 23: 4 × 50 = 200; razem 660. VAT: 4 × 8 + 4 × 12 = 80.
  const parts = (i) => [100 + 10 * i, 8, 50, 12];
  r = await get(["Faktura", "Region", "Netto", "VAT", "Netto 8", "VAT 8", "Netto 23", "VAT 23"], N(4, (i) => { const p = parts(i); return [`F${i}`, region(i), p[0] + p[2], p[1] + p[3], ...p]; }));
  check("rejestr VAT: suma nie dodaje się do części", list(r.nums) === list({ Netto: 660, "Netto (2 kol.)": 660, VAT: 80, "VAT (2 kol.)": 80 }), r.nums);
  check("rejestr VAT: netto wg regionu", list(r.byGroup) === list({ A: 340, B: 320 }), r.byGroup);
  for (const [name, order] of [["na początku", (t, p) => [...t, ...p]], ["na końcu", (t, p) => [...p, ...t]]]) {
    r = await get(["Produkt", "Region", ...order(["Sprzedaż", "Koszt"], ["Sprzedaż 2025", "Koszt 2025", "Sprzedaż 2026", "Koszt 2026"])],
      N(4, (i) => { const p = parts(i); return [`P${i}`, region(i), ...order([p[0] + p[2], p[1] + p[3]], p)]; }));
    check(`tabela roczna, razem ${name}`, list(r.nums) === list({ "Sprzedaż": 660, "Sprzedaż (2 kol.)": 660, Koszt: 80, "Koszt (2 kol.)": 80 }), r.nums);
  }
  // Obok stoi inna powtórzona kolumna z numerem 2: nie robi z „Netto” pierwszej grupy.
  r = await get(["Region", "Kw2_Plan", "Netto", "VAT", "Netto 8", "VAT 8", "Netto 23", "VAT 23", "Kw2_Plan"], N(4, (i) => { const p = parts(i); return [region(i), 1000 + 7 * i, p[0] + p[2], p[1] + p[3], ...p, 2000 + 9 * i]; }));
  check("rejestr VAT obok Kw2_Plan: suma liczona raz", r.nums.Netto === 660 && r.nums["Netto (2 kol.)"] === 660 && r.nums.VAT === 80, r.nums);
  // „Kwota1” i „Kwota” obok planu z lat nie robią z „Plan” pierwszej części, a „Data 2” z „Plan 2” nie łączy „Plan” z „Plan 1”.
  r = await get(["Region", "Plan", "Koszt", "Plan2025", "Koszt2025", "Plan2026", "Koszt2026", "Kwota1", "Uwagi", "Kwota"], N(4, (i) => { const p = parts(i); return [region(i), p[0] + p[2], p[1] + p[3], ...p, 1000 + 7 * i, "x", 5000 + 11 * i]; }));
  check("plan z lat obok Kwota1 i Kwota", r.nums.Plan === 660 && r.nums["Plan (2 kol.)"] === 660 && r.nums.Kwota1 === 4042 && r.nums.Kwota === 20066, r.nums);
  r = await get(["Typ", "Data", "Plan", "Koszt", "Plan1", "Koszt1", "Plan2", "Koszt2", "Data 2"], N(4, (i) => { const p = parts(i); return [region(i), [2026, 3, 1 + i], p[0] + p[2], p[1] + p[3], ...p, [2026, 5, 1 + i]]; }));
  check("Plan obok Plan1 i Plan2, a dalej Data 2", r.nums.Plan === 660 && r.nums["Plan (2 kol.)"] === 660, r.nums);
  check("Data i Data 2 obok sum to dwie osobne daty", list(r.all) === list({ "2026-03": 4 }), r.all);
  // Części planu są grupami, ale nie robią grup z dwóch dat „Koniec”, które stoją z dala od siebie.
  r = await get(["Typ", "Koniec", "Status", "Kwota1", "Plan", "Koszt", "Plan8", "Koszt8", "Plan23", "Koszt23", "Koniec", "Kwota1"], N(4, (i) => { const p = parts(i); return [region(i), [2026, 3, 1 + i], "x", 1000 + 7 * i, p[0] + p[2], p[1] + p[3], ...p, [2026, 5, 1 + i], 5000 + 11 * i]; }));
  check("dwie daty Koniec obok planu z części to nie grupy", r.nums.Kwota1 === 4042 && r.nums.Plan === 660 && list(r.all) === list({ "2026-03": 4 }), { nums: r.nums, all: r.all });
  r = await get(["Klient", "Region", "Kwota"], N(4, (i) => [`K${i}`, region(i), [100, 1905, 250, 400][i]]));
  check("kwota 1905 to nie data z 1905 roku", r.nums.Kwota === 2655, r.nums);
  // Cały projekt 100 dni, etap 1: 10 dni, etap 2: 20 dni. Czas trwania to 100 dni; miesiące jak w panelu z main (wszystkie starty).
  r = await get(["Projekt", "Region", "Start", "Koniec", "Start 1", "Koniec 1", "Start 2", "Koniec 2"],
    N(6, (i) => [`P${i}`, region(i), [2026, 1, 1 + i], [2026, 4, 11 + i], [2026, 1, 1 + i], [2026, 1, 11 + i], [2026, 2, 1 + i], [2026, 2, 21 + i]]));
  same("projekt i jego etapy", r, { "2026-01": 12, "2026-02": 6 });
  check("projekt i jego etapy: czas projektu, bez etapów", JSON.stringify((r.compare || []).map(([, d]) => d && [d.n, d.avg])) === "[[3,100],[3,100]]", r.compare);
  // Osoba przy częściach zostaje swoja: „Osoba 1” ma Długość 1, a nie „Osoba” z całości.
  r = await get(["Nr.", "Osoba", "Długość", "Osoba 1", "Długość 1", "Osoba 2", "Długość 2"], N(4, (i) => [i + 1, "Szef", 30 + 5 * i, "Ala", 10 + 5 * i, "Jan", 20]));
  check("części z osobami: długość razem i w częściach", list(r.nums) === list({ "Długość": 150, "Długość (2 kol.)": 150 }), r.nums);
  // Brakująca grupa w środku: od, od2, od4 (i od, od3, od4) to nadal jedno pole.
  for (const nos of [["", "2", "4"], ["", "3", "4"], ["", "3"]]) {
    const { sheet, want } = groupSheet(nos.map((no) => ["Osoba", "od", "do", "Długość"].map((f) => [f, f + no])));
    r = await get(sheet.head, sheet.rows);
    same(`grupy ${nos.map((x) => x || "1").join(", ")}`, r, want.months);
    check(`grupy ${nos.map((x) => x || "1").join(", ")}: suma, czas i osoby`, Object.values(r.nums)[0] === want.total && list(r.byGroup) === list(want.sum) && list(r.duration?.e) === list(want.days), [r.nums, r.byGroup, r.duration]);
  }

  // 2. Numery wersji nie są datą nigdzie w Raporcie.
  const T = (t) => ({ t });
  r = await get(["Typ", "Wersja", "Data"], [["A", "1.2.24", [2026, 1, 5]], ["A", "1.2.25", [2026, 2, 5]], ["A", "1.3.25", [2026, 3, 5]], ["B", "2.1.24", [2026, 1, 10]], ["B", "2.2.25", [2026, 2, 10]], ["B", "2.3.25", null]]);
  same("Wersja obok Daty", r, { "2026-01": 2, "2026-02": 2, "2026-03": 1 });
  check("Wersja obok Daty: stan wg Daty, bez czasu trwania", r.state?.mode === "activity" && !(r.compare || []).some(([, d]) => d) && !r.duration, [r.state, r.compare, r.duration]);
  for (const [name, h, v] of [["Wersja", "Wersja", ["1.2.24", "1.2.25", "2.1.26"]], ["Wersja z zerem", "Wersja", ["1.02.24", "1.2.25", "2.1.26"]], ["Kod", "Kod", ["10.01.12", "10.02.12", "11.01.13"]], ["Program", "Program", ["1.2.24", "1.2.25", "2.1.26"]]]) {
    r = await get(["Produkt", h, "Kwota"], N(3, (i) => [`P${i}`, v[i], 10 + 5 * i]));
    has(`${name}: tabela bez dat nie ma miesięcy ani stanu`, r, { all: {}, bars: [], state: null, periods: null });
  }
  r = await get(["Klient", "Program", "Wersja", "Program2", "Wersja2"], N(6, (i) => [`K${i}`, "X", `1.${i + 1}.24`, "Y", `2.${i + 1}.25`]));
  has("Wersja w grupach: brak miesięcy i stanu", r, { all: {}, state: null, periods: null });
  // Wersja stoi dopiero w drugim bloku kolumn: nie robi z niego cyklu.
  r = await get(["od", "Osoba", "Sprzedaż", "Koszt", "Sprzedaż 8", "Wersja", "Koszt 8", "Sprzedaż 23", "Koszt 23", "Typ"], N(8, (i) => { const p = parts(i); return [[2026, 1 + i, 3], `Osoba ${i % 3}`, p[0] + p[2], p[1] + p[3], p[0], `${1 + (i % 9)}.${1 + i}.24`, p[1], p[2], p[3], region(i)]; }));
  check("Wersja w drugim bloku: okresy tylko z kolumny od", list(r.periods?.sources) === list(["„od”"]) && r.state?.mode !== "records", [r.periods, r.state]);
  for (const h of ["Termin", "Zwrot"]) {
    same(`${h} „05.05.26” i „12.11.26”`, await get(["Klient", "Region", h], ["05.05.26", "12.11.26", "06.05.26", "13.11.26"].map((v, i) => [`K${i}`, region(i), T(v)])), { "2026-05": 2, "2026-11": 2 });
  }
  same("Montaż „05.05.26” i „12.11.26”", await get(["Klient", "Region", "Montaż"], ["05.05.26", "12.11.26", "06.05.26", "13.11.26"].map((v, i) => [`K${i}`, region(i), T(v)])), { "2026-05": 2, "2026-11": 2 });

  // 3. Kwoty 30000–45000 w kolumnach z „do” i „od” w nazwie to pieniądze: 30000 + 35000 + 40000 + 45000 = 150000.
  for (const h of ["Kwota do zapłaty", "Do zapłaty", "Dopłata od klienta", "Zaliczka od firmy", "Cena od", "Przebieg do", "Termin (zł)", "Zwrot", "Paid to date"]) {
    r = await get(["Klient", h, "Ilość"], N(4, (i) => [`K${i}`, 30000 + 5000 * i, 2]));
    has(`„${h}”: kwoty, nie oś czasu`, r, { all: {}, bars: [], state: null, periods: null });
    check(`„${h}”: suma 150000`, r.nums[h] === 150000, r.nums);
  }
  r = await get(["Klient", "Rata", "Do zapłaty", "Rata2", "Do zapłaty2"], N(4, (i) => [`K${i}`, 5, 30000 + 5000 * i, 7, 31000 + 5000 * i]));
  has("„Do zapłaty” w grupach: kwoty, nie oś czasu", r, { all: {}, periods: null });
  check("„Do zapłaty” w grupach: suma 304000", r.nums["Do zapłaty (2 kol.)"] === 304000, r.nums);
  r = await get(["Klient", "Region", "Dopłata od klienta", "Do zapłaty"], N(6, (i) => [`K${i}`, region(i), 30000 + 1000 * i, 40000 + 1000 * i]));
  has("„Dopłata od klienta” i „Do zapłaty” to nie początek i koniec", r, { all: {}, duration: null, state: null });
  r = await get(["Klient", "Region", "Data", "Do zapłaty"], N(6, (i) => [`K${i}`, region(i), [2026, 1 + i, 3], 40000 + 1000 * i]));
  // Gołe numery Excela w dalszej grupie: 46023 = 1 sty 2026, 46054 = 1 lut 2026; każda para trwa 10 dni.
  const serials = await get(["Nr.", "Typ", "od", "do", "C2_od", "C2_do", "od2", "do2"], N(4, (i) => [i + 1, region(i), [2026, 1, 1 + i], [2026, 1, 11 + i], null, null, 46054 + i, 46064 + i]));
  same("gołe numery w od2", serials, { "2026-01": 4, "2026-02": 4 });
  check("gołe numery w od2 i do2: czas 10 dni", list(serials.duration?.e) === list({ A: [4, 10], B: [4, 10] }), serials.duration);
  same("„Do zapłaty” obok Daty", r, Object.fromEntries(N(6, (i) => [`2026-0${1 + i}`, 1])));
  check("„Do zapłaty” obok Daty: bez stanu i czasu z kwot", r.state?.mode === "activity" && !(r.compare || []).some(([, d]) => d), [r.state, r.compare]);

  // 4. Data całego wiersza obok grupy bez „do” nie jest jej końcem. Grupy 1 i 2: po 10 dni, w ostatniej 2 otwarte.
  const row = (i, tail) => [i + 1, i < 3 ? "A" : "B", "Ala", [2026, 1, 1 + i], [2026, 1, 11 + i], "Jan", [2026, 2, 1 + i], [2026, 2, 11 + i], ...(i < 2 ? ["Ola", [2026, 5, 1]] : [null, null]), ...tail];
  const cut = { "2026-01": 6, "2026-02": 6, "2026-05": 2 };
  const ten = (name, d) => {
    same(name, d, cut);
    check(`${name}: czas 10 dni`, list(d.duration?.e) === list({ A: [6, 10], B: [6, 10] }), d.duration);
    check(`${name}: porównanie 10 dni`, JSON.stringify((d.compare || []).map(([, x]) => x && [x.n, x.avg])) === "[[6,10],[6,10]]", d.compare);
  };
  const G = (n) => ["Osoba", "od", "do"].map((h) => h + n);
  for (const h of ["Data wpisu", "Data aktualizacji", "Do kiedy", "Do zapłaty3"]) {
    ten(`„${h}” za uciętą grupą`, await get(["Nr.", "Typ", ...G(""), ...G("2"), "Osoba3", "od3", h], N(6, (i) => row(i, [h === "Do zapłaty3" ? 47000 : [2026, 12, 1]]))));
  }
  ten("te same nagłówki, „Data wpisu” za uciętą grupą", await get(["Nr.", "Typ", ...G(""), ...G(""), "Osoba", "od", "Data wpisu"], N(6, (i) => row(i, [[2026, 12, 1]]))));
  // To samo w środku tabeli: druga grupa bez do2, za nią „Data wpisu”.
  r = await get(["Nr.", "Typ", ...G(""), "Osoba2", "od2", "Data wpisu", ...G("3")], N(6, (i) => { const x = row(i, []); return [...x.slice(0, 5), "Ola", i < 2 ? [2026, 5, 1] : null, [2026, 12, 1], ...x.slice(5, 8)]; }));
  ten("„Data wpisu” w środku, po grupie bez do2", r);
  // Trzeci cykl nie ma jeszcze „do”, a po pierwszym stoi „Uwagi”: blok cyklu sięga poza tabelę, a Raport i tak się otwiera.
  for (const [name, of] of [["od2", (h, g) => h + (g || "")], ["od 1", (h, g) => `${h} ${g + 1}`], ["C1_od", (h, g) => `C${g + 1}_${h}`]]) {
    const first = name === "od2" ? (g) => (g ? g + 1 : 0) : (g) => g;
    const H = (g, n = 3) => ["Osoba", "od", "do"].slice(0, n).map((h) => of(h, first(g)));
    r = await get(["Lp.", ...H(0), "Uwagi", ...H(1), ...H(2, 2)], N(10, (i) => [i + 1, "Ala", [2026, 1, 1 + i], [2026, 1, 11 + i], "x", "Jan", [2026, 2, 1 + i], [2026, 2, 11 + i], "Ola", [2026, 3, 1 + i]]))
      .catch((e) => ({ error: e.message.split("\n")[0] }));
    check(`ucięty trzeci cykl i Uwagi, nagłówki ${name}: Raport się otwiera`, !r.error, r.error);
    if (!r.error) same(`ucięty trzeci cykl i Uwagi, nagłówki ${name}: 30 dat`, r, { "2026-01": 10, "2026-02": 10, "2026-03": 10 });
  }
  // Obca kwota z numerem grupy nie jest brakującą długością: 6 × 10 + 6 × 20 = 180, zaliczki 3000 osobno.
  r = await get(["Nr.", "Osoba", "od", "Długość", "Osoba2", "od2", "Długość2", "Osoba3", "od3", "Zaliczka3"], N(6, (i) => [i + 1, "Ala", [2026, 1, 1 + i], 10, "Jan", [2026, 2, 1 + i], 20, "Ola", [2026, 3, 1 + i], 500]));
  check("„Zaliczka3” to nie Długość3", list(r.nums) === list({ "Długość (2 kol.)": 180, Zaliczka3: 3000 }), r.nums);
}

// Rzadsze układy: numery „od, od_1, od_2”, skrót nazwy w jednej grupie („Prac. 6”) i daty tekstowe bez zer („12.11.25”).
// Wyniki policzone z danych testu, bez kodu aplikacji.
async function rareLayouts(page) {
  const N = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  const F = ["Osoba", "od", "do", "Długość"];
  const region = (i) => (i % 2 ? "A" : "B");
  const get = async (head, rows, extra = {}) => { await load(page, [{ head, rows, ...extra }]); return read(page); };
  const groupsOf = (suffixes, rename = {}) => suffixes.map((x, g) => F.map((f) => [f, rename[`${g}${f}`] || f + x]));
  const people = (name, r, want) => {
    same(name, r, want.months);
    check(`${name}: suma długości ${want.total}`, Object.keys(r.nums).length === 1 && Object.values(r.nums)[0] === want.total, r.nums);
    check(`${name}: długość wg osoby`, sorted(r.byGroup || {}) === sorted(want.sum), [r.byGroup, want.sum]);
    check(`${name}: czas wg osoby`, sorted(r.duration?.e || {}) === sorted(want.days), [r.duration, want.days]);
  };

  // 1. Trzy grupy po 10 wierszy: styczeń, luty i marzec po 10, razem 30 okresów po 10 dni.
  for (const sfx of [["", "_1", "_2"], ["", ".1", ".2"], ["", " 1", " 2"], ["", "1", "2"], ["", "_1"], ["_1", "_2", "_3"]]) {
    const { sheet, want } = groupSheet(groupsOf(sfx));
    people(`grupy od${sfx.join(", od")}`, await get(sheet.head, sheet.rows), want);
  }
  // Suma obok części i projekt obok etapów zostają osobno także przy „_1” i „_2”.
  let r = await get(["Klient", "Kwota", "Ilość", "Kwota_1", "Ilość_1", "Kwota_2", "Ilość_2"], N(4, (i) => [`K${i}`, 30 + 5 * i, 3, 10 + 5 * i, 1, 20, 2]));
  check("Kwota = Kwota_1 + Kwota_2 liczona raz", sorted(r.nums) === sorted({ Kwota: 150, "Kwota (2 kol.)": 150, "Ilość": 12, "Ilość (2 kol.)": 12 }), r.nums);
  r = await get(["Klient", "Kwota", "Ilość", "Kwota_1", "Ilość_1", "Kwota_2", "Ilość_2"], N(4, () => ["K", 100, 1, 70, 2, 50, 3]));
  check("Kwota, Kwota_1, Kwota_2 to trzy grupy, gdy pierwsza nie jest sumą", sorted(r.nums) === sorted({ "Kwota (3 kol.)": 880, "Ilość (3 kol.)": 24 }), r.nums);
  r = await get(["Projekt", "Region", "Start", "Koniec", "Start_1", "Koniec_1", "Start_2", "Koniec_2"],
    N(6, (i) => [`P${i}`, region(i), [2026, 1, 1 + i], [2026, 4, 11 + i], [2026, 1, 1 + i], [2026, 1, 11 + i], [2026, 2, 1 + i], [2026, 2, 21 + i]]));
  check("projekt i etapy _1, _2: czas projektu", JSON.stringify((r.compare || []).map(([, d]) => d && [d.n, d.avg])) === "[[3,100],[3,100]]", r.compare);

  r = await get(["Data", "Kwota", "Rok", "Data 1", "Kwota"], N(5, (i) => [[2026, 1 + i, 1], 100 + 7 * i, 2026, [2026, 6 + i, 1], 50 + 3 * i]));
  check("Data i Data 1 w zwykłej tabeli osobno, jak wcześniej", JSON.stringify(r.cols) === "[0]", r.cols);

  // 2. Kolumna osoby pod inną nazwą w jednej grupie.
  const six = ["", "2", "3", "4", "5", "6"];
  for (const [name, sfx, rename] of [["Prac. 6", six, { "5Osoba": "Prac. 6" }], ["Prac. 6 pod etykietą bez spacji", six, { "5Osoba": "Prac6" }], ["Kto 3", six, { "2Osoba": "Kto 3" }],
    ["dwie grupy, Prac. 2", ["", "2"], { "1Osoba": "Prac. 2" }], ["Dł. 3 na końcu", ["", "2", "3"], { "2Długość": "Dł. 3" }], ["Prac_2 obok od_1, od_2", ["", "_1", "_2"], { "2Osoba": "Prac_2" }], ["te same nagłówki, Prac.", ["", "", ""], { "1Osoba": "Prac." }]]) {
    const { sheet, want } = groupSheet(groupsOf(sfx, rename));
    people(name, await get(sheet.head, sheet.rows), want);
    // Tabela „Dane”: każda grupa ma swój wiersz pod wspólnymi nazwami pól, nic nie stoi obok cudzej grupy.
    const table = await page.evaluate(() => { const R = window.__report; R.open(); R.setPreset("detailed"); const g = rpLongGrid(); R.close(); return { names: g.names, rows: g.rows.map((x) => x.cells) }; });
    const flat = sheet.rows.flatMap((row) => sfx.map((_, g) => [row[0], ...[1, 4].map((k) => String(row[g * 4 + k]))].join("|")));
    check(`${name}: tabela „Dane” ma wiersz na grupę`, table.names.join() === "Nr.,Grupa,Osoba,od,do,Długość" && JSON.stringify(table.rows.map((x) => [x[0], x[2], x[5]].join("|"))) === JSON.stringify(flat), [table.names, table.rows.slice(0, 3)]);
  }

  // 3. „12.11.25” to 12 listopada 2025, tak jak w panelu; ta sama tabela z prawdziwymi datami daje ten sam Raport.
  const days = [[12, 11], [3, 11], [5, 12], [21, 12], [1, 12], [9, 10], [10, 11], [2, 12]];
  const nov = { "2025-10": 1, "2025-11": 3, "2025-12": 4 };
  for (const h of ["Wizyta", "Przegląd", "Szczepienie"]) {
    const text = await get(["Klient", "Region", h], days.map(([d, m], i) => [`K${i}`, region(i), { t: `${d}.${m}.25` }]));
    same(`${h} „12.11.25”`, text, nov);
    const real = await get(["Klient", "Region", h], days.map(([d, m], i) => [`K${i}`, region(i), [2025, m, d]]));
    const view = (/** @type {any} */ x) => JSON.stringify([x.bars, x.title, x.note, x.findings, x.state, x.periods, x.compare]);
    check(`${h}: tekst i prawdziwe daty dają ten sam Raport`, view(text) === view(real), [text.findings, real.findings]);
  }
  r = await get(["Klient", "Region", "Wizyta", "Koszt", "Wizyta2", "Koszt2"], days.map(([d, m], i) => [`K${i}`, region(i), { t: `${d}.${m}.25` }, 10, { t: `${d}.${m}.26` }, 20]));
  same("Wizyta i Wizyta2 „12.11.25”", r, { ...nov, "2026-10": 1, "2026-11": 3, "2026-12": 4 });
  for (const last of [21, 11]) {
    r = await get(["Klient", "Wizyta", "Data wpisu"], days.map(([d, m], i) => [`K${i}`, { t: `${d > 12 ? last : d}.${m}.25` }, i < 6 ? [2026, 1 + (i % 2), 5] : null]));
    same(`Wizyta (najdalszy dzień ${last}) obok prawdziwej Daty`, r, { "2026-01": 3, "2026-02": 3 });
  }
  r = await get(["Klient", "Przegląd", "Kwota"], days.map(([d, m], i) => [`K${i}`, { t: `${d}.${m}.25` }, 100 * (i + 1)]), { fmt: { 2: '#,##0 "zł"' } });
  same("Przegląd obok „100 zł”", r, nov);
  check("„100 zł” to nadal kwota, nie data", sorted(r.nums) === sorted({ Kwota: 3600 }), r.nums);
  for (const h of ["Punkt", "Program", "System"]) {
    r = await get(["Klient", h, "Kwota"], ["1.2.10", "1.2.11", "1.3.12", "2.1.13"].map((v, i) => [`K${i}`, { t: v }, 5]));
    check(`${h} „1.2.10” to numer, nie data`, Object.keys(r.all).length === 0 && !r.periods, r.all);
  }

  // 4. Codzienne sytuacje na „od, od_1, od_2”: filtr, sortowanie, puste wiersze, błąd formuły, scalone etykiety, drugi arkusz.
  const { sheet, want } = groupSheet(groupsOf(["", "_1", "_2"]));
  const gaps = [...sheet.rows.slice(0, 4), sheet.head.map(() => null), ...sheet.rows.slice(4)];
  await load(page, [{ head: ["Kto", "Kiedy"], rows: [["A", [2024, 1, 1]], ["B", [2024, 2, 1]]] }, { head: sheet.head, rows: gaps }], 1);
  people("drugi arkusz z pustymi wierszami", await read(page), want);
  await page.evaluate(() => { setPrimarySort("od_1", "desc"); applyFilters(); });
  people("po sortowaniu", await read(page), want);
  await page.evaluate(() => { setPrimarySort("od_1", "asc"); viewRows = baseRows.filter((row) => row.values[0] <= 5); renderActiveTable(); });
  same("po filtrze: 5 wierszy", await read(page), { "2026-01": 5, "2026-02": 5, "2026-03": 5 });
  const broken = sheet.rows.map((row) => row.slice());
  broken[0][2] = broken[0][3] = "#ARG!"; // pierwszy okres z błędem zamiast dat: zostaje 29 okresów
  broken[1][7] = "#N/D!"; // drugi wiersz bez końca w drugiej grupie: 29 początków, 28 okresów
  await load(page, [{ top: ["", "Etap A", "", "", "", "Etap B", "", "", "", "Etap C", "", "", ""], merges: [[1, 4], [5, 8], [9, 12]], head: sheet.head, rows: broken }]);
  r = await read(page);
  same("scalone etykiety i błędy formuł", r, { "2026-01": 9, "2026-02": 10, "2026-03": 10 });
  check("błąd formuły nie psuje reszty: 28 okresów po 10 dni", Object.values(r.duration.e).reduce((a, [n]) => a + n, 0) === 28 && Object.values(r.duration.e).every(([, a]) => a === 10), r.duration);
}

// Raport nigdy nie milczy: albo podgląd, albo komunikat z powodem. Kartka i PDF mieszczą się na każdej szerokości.
async function opening(page) {
  const click = (/** @type {() => void} */ before) => page.evaluate((code) => {
    document.querySelectorAll(".toast").forEach((x) => x.remove());
    const undo = new Function(`return (${code})()`)();
    try { /** @type {any} */ (document.getElementById("reportBtn")).click(); } finally { if (undo) undo(); }
    const el = document.querySelector(".toast");
    const out = { text: el?.querySelector(".toast-msg")?.textContent || "", open: window.__report.isOpen(), inert: !!document.querySelector(".app[inert]") };
    window.__report.close();
    return out;
  }, before.toString());
  const told = (name, r, words) => check(name, !r.open && !r.inert && words.every((w) => r.text.includes(w)), r);
  told("bez pliku", await click(() => {}), ["nie otworzył", "Najpierw otwórz plik"]);
  const { sheet, want } = groupSheet(["", "_1", "_2"].map((x) => ["Osoba", "od", "do", "Długość"].map((f) => [f, f + x])));
  await load(page, [sheet]);
  told("arkusz bez danych", await click(() => { const a = baseRows; const b = viewRows; baseRows = []; viewRows = []; return () => { baseRows = a; viewRows = b; }; }), ["nie otworzył", "„Arkusz1”", "nie ma danych"]);
  for (const fn of ["rpCollect", "rpRender"]) {
    const code = fn === "rpCollect" ? () => { const f = rpCollect; window.rpCollect = () => { throw new Error("próba"); }; return () => { window.rpCollect = f; }; }
      : () => { const f = rpRender; window.rpRender = () => { throw new Error("próba"); }; return () => { window.rpRender = f; }; };
    told(`błąd w ${fn}`, await click(code), ["nie otworzył", "„Arkusz1”"]);
  }
  check("po błędzie Raport otwiera się normalnie", (await click(() => {})).open);

  const size = page.viewportSize();
  for (const [width, height] of [[320, 640], [390, 844], [820, 1180], [1280, 900]]) {
    await page.setViewportSize({ width, height });
    const r = await page.evaluate(async () => {
      const R = window.__report;
      R.open();
      R.setPreset("detailed");
      const months = document.querySelector('#rpPage [data-section="months"]');
      const box = rpPageEl.getBoundingClientRect();
      const out = { months: R.data().date.total, text: !!months?.textContent.includes("30"), bad: R.marginViolations(), right: box.right, wide: document.documentElement.scrollWidth, pdf: null };
      if (innerWidth === 390) out.pdf = await R.downloadPdf({ deliver: false }).then(async (p) => ({ pages: p.pages, all: R.pageCount(), head: (await p.blob.text()).slice(0, 5), size: p.blob.size }));
      R.close();
      return out;
    });
    check(`szerokość ${width}: podgląd mieści się, 30 dat`, r.months === 30 && r.text && !r.bad.length && r.right <= width + 1 && r.wide <= width + 1, r);
    if (width === 390) check("PDF ma wszystkie strony", r.pdf.head === "%PDF-" && r.pdf.pages === r.pdf.all && r.pdf.size > 20000, r.pdf);
  }
  await page.setViewportSize(size);
  same("po zmianach szerokości", await read(page), want.months);
}

async function random(page) {
  for (let seed = 1; seed <= SEEDS; seed++) {
    let x = seed * 48271;
    const rnd = (n) => { x = (x * 48271) % 2147483647; return (x >>> 8) % n; };
    const groups = 1 + rnd(6);
    const style = rnd(3); // 0 = od2, 1 = scalone i powtórzone, 2 = inne nazwy
    const field = style === 2 ? ["Ekipa", "Wyjazd", "Powrót"] : GROUP;
    const filledGroups = 1 + rnd(groups);
    const dateOf = () => [2025 + rnd(2), 1 + rnd(12), 1 + rnd(28)];
    const text = (v) => (rnd(12) ? v : { t: `${v[2]}.${v[1]}.${v[0]}`, m: monthOf(v) });
    const rows = Array.from({ length: 8 + rnd(40) }, (_, i) => {
      const n = i < 2 ? 1 : 1 + rnd(filledGroups);
      return [String(i + 1), ...Array.from({ length: groups }, (_, g) => (g < n ? [`Osoba ${rnd(9)}`, text(dateOf()), rnd(3) ? dateOf() : null] : [null, null, null])).flat()];
    });
    const heads = style === 0 ? numbered(groups) : Array(groups).fill(field).flat();
    await load(page, [{ ...(style && groups > 1 ? blocks(groups, (g) => `Część ${"ABCDEF"[g]}`) : {}), head: ["Nr.", ...heads], rows }]);
    const starts = Array.from({ length: groups }, (_, g) => 2 + g * 3);
    same(`los ${seed} (grup ${groups}, styl ${style})`, await read(page), count(rows, starts));
    // Filtr tabeli: obie strony liczą tylko widoczne wiersze.
    const visible = await page.evaluate(() => { viewRows = baseRows.filter((_, i) => i % 3 !== 1); renderActiveTable(); return viewRows.length; });
    if (visible > 2) same(`los ${seed} po filtrze`, await read(page), count(rows.filter((_, i) => i % 3 !== 1), starts));
  }
  console.log(`${failed ? "✗" : "✅"} losowe arkusze: ${SEEDS} × (całość i po filtrze)`);
}

(async () => {
  const browser = await (process.env.ENGINE === "webkit" ? webkit : chromium).launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 900 } });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const errors = [];
  // Niezależne części na osobnych stronach, naraz.
  await Promise.all([handMade, otherSections, lookAlikes, uneven, formats, roundThree, rareLayouts, opening, random].filter((part) => !process.env.PART || part.name === process.env.PART).map(async (part) => {
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => ensureXlsxLibs(false));
    await page.waitForFunction(() => typeof buildRows === "function" && window.__report);
    await part(page);
    await page.close();
  }));
  check("bez błędów w konsoli", errors.length === 0, errors);
  await browser.close();
  console.log(failed ? `✗ report-months: ${failed} błędów` : "report-months: OK");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("✗", e); process.exit(1); });
