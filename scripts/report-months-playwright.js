// report-months-playwright.js — Raport i panel „Podsumowanie miesięczne” liczą miesiące tak samo.
// Trzy niezależne wyniki muszą się zgadzać: Raport, panel i proste zliczenie z danych testu (bez kodu aplikacji).
// Najpierw przykłady policzone ręcznie, potem losowe arkusze. ENGINE=webkit, MOBILE=1 (390 px).
const { chromium, webkit } = require("playwright");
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
// sheets: [{ top?, head, rows, merges? }] — pierwszy jest wczytany, chyba że podano `open`.
async function load(page, sheets, open = 0) {
  const file = `miesiace-${++fileNo}.xlsx`;
  await page.evaluate(({ sheets, open, file }) => {
    const cell = (v) => (Array.isArray(v) ? new Date(v[0], v[1] - 1, v[2]) : v && typeof v === "object" ? v.t : v);
    const Sheets = {};
    const names = sheets.map((_, i) => `Arkusz${i + 1}`);
    sheets.forEach((s, i) => {
      const ws = XLSX.utils.aoa_to_sheet([...(s.top ? [s.top] : []), s.head, ...s.rows.map((r) => r.map(cell))], { cellDates: true, dateNF: "d mmm yy" });
      ws["!merges"] = (s.merges || []).map(([a, b]) => ({ s: { r: 0, c: a }, e: { r: 0, c: b } }));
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
  const from = got.bars.length ? got.bars[0][0] : "";
  check(`${name}: na kartce kolejne miesiące, puste z zerem`, JSON.stringify(got.bars) === JSON.stringify(months(from, known[known.length - 1]).map((m) => [m, want[m] || 0]))
    && (known.length > 18 || from === known[0]), got.bars);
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
  await load(page, [{ head: ["Nr.", ...numbered(3)], rows }, { head: ["Kto", "Start", "Start2"], rows: [["A", [2025, 12, 31], [2026, 1, 1]], ["B", [2025, 12, 30], null]] }], 1);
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
  // Trzy niezależne części na osobnych stronach, naraz.
  await Promise.all([handMade, otherSections, random].map(async (part) => {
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
