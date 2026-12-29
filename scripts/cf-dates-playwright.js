// cf-dates-playwright.js — daty w regułach kolorów i „cały wiersz” kolorują to samo co Excel, w plikach z datami od 1900 i od 1904.
//   node scripts/cf-dates-playwright.js     ENGINE=webkit …
// TO NIE MOŻE SIĘ STAĆ:
// 1. reguła z Excela („dziś”, „w tym miesiącu”, data, numer dnia, wzór z DATE albo TODAY) koloruje inną komórkę niż Excel,
// 2. to samo z regułą, którą zapisał panel (app/cf-rules.js): „przed datą” nie może objąć pustych, a „po dacie” tekstów,
// 3. godzina zmienia dzień (29.12.2026 23:59 to dalej 29.12), a plik od 1904 przesuwa wszystko o 4 lata,
// 4. aplikacja zostawiona otwarta przez noc pokazuje wczorajsze „dziś”.
// 5. „cały wiersz” (każdy rodzaj warunku, kolumna A i AB, teksty z cudzysłowem, puste, błędy, dwa kawałki zakresu) trafia w inne wiersze niż w Excelu.
// 6. po północy tabela zostaje przy wczorajszych kolorach, bo filtr albo Raport zdążyły policzyć reguły na nowo,
// 7. w pliku od 1904 numer dnia zapisany jako 4.4923E4 albo +44923 działa inaczej niż 44923.
// Wyniki Excela: scripts/cf-dates-excel.json i cf-rows-excel.json (plik z cf-rows-fixture.js).
const pw = require("playwright");
require("./evaluate-reply.cjs");
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const C = require("../app/cf-rules.js");
const X = require("./cf-dates-excel.json");
const ROWS = require("./cf-rows-fixture.js");
const ROW_HITS = require("./cf-rows-excel.json").hits;
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `daty i cały wiersz w regułach kolorów (${ENGINE})`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 120000).unref();

const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const FIRST = 2, LAST = FIRST + X.values.length - 1;
// Rodzaje z panelu i wynik Excela dla dokładnie takiego samego wzoru.
const D = "2026-12-29", D2 = "2027-01-02";
const PANEL = [["before", [D], "x before"], ["after", [D], "x after"], ["on", [D], "x on"], ["dbetween", [D, D2], "x between"], ["past", [], "x past"], ...Object.keys(C.PERIODS).map((k) => [k, [], `tp:${k}`])];
const hits = (name) => X.rules.find((r) => r.name === name).hits;
const COLS = [...X.rules.map((r) => ({ name: `z Excela: ${r.name}`, hits: r.hits, rule: r })), ...PANEL.map(([kind, values, name]) => ({ name: `z panelu: ${kind}`, hits: hits(name), kind, values }))];

// Ten sam numer dnia innym zapisem (44923 = 29.12.2026 od 1904): wynik ma być jak dla zwykłego zapisu.
const SAME_1904 = [["lt serial", "4.4923E4"], ["gt serial", "+44923"], ["eq serial", "44923.0"], ["eq serial", " 449230E-1 "], ["x lt serial", "@<4.4923E4"], ["x lt serial", "@<+44923"], ["x lt serial", "@<(44923)"], ["x serial gt", "+44923<@"], ["x lt serial", "NOT(-(-44923)<=@)"]]
  .map(([name, f]) => { const r = X.rules.find((x) => x.name === name); return { name: `${name}: ${f}`, hits: r.hits, rule: { ...r, f: [f], f1904: null } }; });

async function book(old) {
  const shift = old ? 1462 : 0;
  const cell = (ref, v) => {
    if (!v) return "";
    if (v.d != null) return `<c r="${ref}" s="1"><v>${X.today + v.d - shift}</v></c>`;
    if (v.n != null) return `<c r="${ref}" s="1"><v>${v.n}</v></c>`;
    if (v.s) return `<c r="${ref}" t="inlineStr"><is><t>${v.s}</t></is></c>`;
    return v.b ? `<c r="${ref}" t="b"><v>1</v></c>` : v.e ? `<c r="${ref}" t="e"><v>${v.e}</v></c>` : `<c r="${ref}" t="str"><f>""</f><v></v></c>`;
  };
  const cols = old ? [...COLS, ...SAME_1904] : COLS;
  const row = (r, f) => `<row r="${r}">${cols.map((c, i) => f(`${O.colName(i + 1)}${r}`, c)).join("")}</row>`;
  const data = `<sheetData>${row(1, (ref, c) => `<c r="${ref}" t="inlineStr"><is><t>${esc(c.name)}</t></is></c>`)}${X.values.map((v, i) => row(FIRST + i, (ref) => cell(ref, v))).join("")}</sheetData>`;
  const tail = cols.map((c, i) => (c.rule ? `<conditionalFormatting sqref="${O.colName(i + 1)}${FIRST}:${O.colName(i + 1)}${LAST}"><cfRule ${c.rule.attrs} dxfId="0" priority="${i + 1}">${((old && c.rule.f1904) || c.rule.f).map((f) => `<formula>${esc(f.replace(/@/g, `${O.colName(i + 1)}${FIRST}`))}</formula>`).join("")}</cfRule></conditionalFormatting>` : "")).join("");
  const zip = await JSZip.loadAsync(await O.book([{ name: "Daty", tail, data }]));
  zip.file("xl/styles.xml", (await zip.file("xl/styles.xml").async("string")).replace(/<cellXfs[\s\S]*<\/cellXfs>/, '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'));
  if (old) zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml").async("string")).replace("<sheets>", '<workbookPr date1904="1"/><sheets>'));
  for (const [i, c] of COLS.entries()) if (c.kind) await C.apply(zip, { sheet: "Daty", add: { ranges: [{ s: { r: FIRST - 1, c: i }, e: { r: LAST - 1, c: i } }], kind: c.kind, values: c.values, style: C.STYLES.red } });
  return zip.generateAsync({ type: "nodebuffer" });
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } })).newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.clock.setFixedTime(new Date(2026, 11, 29, 12, 0, 0));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  const load = async (name, buffer) => {
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), name);
    await settled(page);
  };
  const colors = (sheet = "Daty", from = 0, cols = COLS.length, first = FIRST, last = LAST) => page.evaluate(([sheet, from, cols, first, last]) => {
    const map = getSheetCFMap(sheet);
    return Array.from({ length: cols }, (_, c) => { let s = ""; for (let r = first - 1; r < last; r++) s += map.at(r, from + c)?.fillColor ? "1" : "0"; return s; });
  }, [sheet, from, cols, first, last]);
  // „29.12.2026” jako tekst: aplikacja czyta go jako datę (polski zapis), a Excel z angielskimi ustawieniami nie. To różnica ustawień, nie reguły.
  const text = X.values.findIndex((v) => v?.s === "29.12.2026"), minus = X.values.findIndex((v) => v?.n === -5);
  for (const old of [false, true]) {
    const name = `daty-${old ? 1904 : 1900}.xlsx`;
    await load(name, await book(old));
    ok(`${name}: system dat wczytany`, (await page.evaluate(() => fcIs1904())) === old, null);
    const cols = old ? [...COLS, ...SAME_1904] : COLS;
    const got = await colors("Daty", 0, cols.length);
    // MIESIĄC(-5) w pliku od 1904 to w Excelu błąd, a u nas grudzień 1903: data sprzed początku kalendarza.
    const bad = cols.flatMap((c, i) => [...c.hits].map((h, k) => (k !== text && !(old && k === minus && c.name.endsWith("x month")) && h !== got[i][k] ? [c.name, X.values[k], `Excel ${h}`] : null)).filter(Boolean));
    ok(`${name}: ${cols.length} reguł × ${X.values.length} wartości jak w Excelu`, !bad.length, [bad.length, bad.slice(0, 8)]);
  }

  // ── po północy: ta sama karta, nowy dzień ──
  await page.clock.setFixedTime(new Date(2026, 11, 30, 0, 5, 0));
  await page.evaluate(() => document.dispatchEvent(new Event("visibilitychange")));
  await settled(page);
  const today = COLS.findIndex((c) => c.name === "z panelu: today"), yesterday = COLS.findIndex((c) => c.name === "z panelu: yesterday");
  const next = await colors();
  ok("po północy „dziś” to nowy dzień", [...COLS[today].hits].every((h, k) => k === text || next[yesterday][k] === h) && next[today] !== next[yesterday], [next[yesterday], COLS[today].hits]);

  // ── po północy, ale najpierw filtr albo Raport: liczy się to, co widać w tabeli ──
  {
    const day = (d) => 46385 + d; // 29.12.2026
    const text = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
    const data = `<sheetData><row r="1">${text("A1", "Klient")}${text("B1", "Termin")}</row>${[0, 1, 2, 3, 4].map((d) => `<row r="${d + 2}">${text(`A${d + 2}`, `Klient ${d}`)}<c r="B${d + 2}"><v>${day(d)}</v></c></row>`).join("")}</sheetData>`;
    const zip = await JSZip.loadAsync(await O.book([{ name: "Noc", tail: "", data }]));
    await C.apply(zip, { sheet: "Noc", add: { ranges: [{ s: { r: 1, c: 0 }, e: { r: 5, c: 1 } }], kind: "today", values: [], col: 1, style: C.STYLES.red } });
    await page.clock.setFixedTime(new Date(2026, 11, 29, 12, 0, 0));
    await load("noc.xlsx", await zip.generateAsync({ type: "nodebuffer" }));
    // dni (0 = 29.12) czerwonych wierszy prawdziwej tabeli
    const red = () => page.evaluate(() => [...document.querySelectorAll('#dataTable tbody tr[data-row-key^="wide:"]')].filter((tr) => getComputedStyle(tr.querySelector('td[data-col-index="0"]')).backgroundColor === "rgb(255, 199, 206)").map((tr) => Number(tr.dataset.rowKey.slice(5)) - 1).join());
    const focus = async () => { await page.evaluate(() => document.dispatchEvent(new Event("visibilitychange"))); await settled(page); };
    const midnight = (d) => page.clock.setFixedTime(new Date(2026, 11, 29 + d, 0, 5, 0));
    const filter = async (q) => { await page.evaluate((q) => { quickSearchEl.value = q; commitQuickSearch(); }, q); await settled(page); };
    ok("tabela: czerwony dzisiejszy wiersz", (await red()) === "0", await red());
    await midnight(1);
    await focus();
    ok("po północy: powrót do karty", (await red()) === "1", await red());
    await midnight(2);
    await filter("Klient");
    ok("po północy: filtr", (await red()) === "2", await red());
    await midnight(3);
    await page.evaluate(() => __report.openTable());
    await page.waitForFunction(() => __report.isOpen() && !!document.querySelector("#rpPage .rp-data table"));
    await page.evaluate(() => __report.close());
    await settled(page);
    ok("po północy: Raport otwarty i zamknięty", (await red()) === "3", await red());
    await midnight(4);
    await page.evaluate(() => { getSheetCFMap(currentSheetName); }); // kolory policzone bez rysowania tabeli
    await focus();
    ok("po północy: kolory policzone wcześniej nie uciszają powrotu do karty", (await red()) === "4", await red());
  }

  // ── cały wiersz ──
  await page.clock.setFixedTime(new Date(2026, 11, 29, 12, 0, 0));
  await load("wiersze.xlsx", await ROWS.book());
  await page.evaluate(() => { currentLang = "en"; }); // Excel wyroczni jest angielski: „12.5”, TRUE
  const lines = await colors("Wiersze", ROWS.FIRST_COL, ROWS.RULES.length, ROWS.FIRST, ROWS.LAST);
  const wrong = ROWS.RULES.flatMap((q, k) => [...ROW_HITS[k]].map((h, i) => (h !== lines[k][i] ? [q.kind, q.values, q.col ? ROWS.DATES[i] : ROWS.VALUES[i], `Excel ${h}`] : null)).filter(Boolean));
  ok(`cały wiersz: ${ROWS.RULES.length} reguł × ${ROWS.VALUES.length} wierszy jak w Excelu`, !wrong.length, [wrong.length, wrong.slice(0, 12)]);
  await page.evaluate(() => { currentLang = "pl"; });

  // ── „powtórzona” w całym wierszu na dużej tabeli liczb: 20 000 wierszy × 12 kolumn ──
  {
    const N = 20000, W = 12;
    const data = `<sheetData><row r="1">${Array.from({ length: W }, (_, c) => `<c r="${O.colName(c + 1)}1" t="inlineStr"><is><t>K${c + 1}</t></is></c>`).join("")}</row>${Array.from({ length: N }, (_, i) => `<row r="${i + 2}">${Array.from({ length: W }, (_, c) => `<c r="${O.colName(c + 1)}${i + 2}"><v>${c === 1 ? (i % 10 ? i + 0.5 : 7) : i * c}</v></c>`).join("")}</row>`).join("")}</sheetData>`;
    const zip = await JSZip.loadAsync(await O.book([{ name: "Duży", tail: "", data }]));
    await C.apply(zip, { sheet: "Duży", add: { ranges: [{ s: { r: 1, c: 0 }, e: { r: N, c: W - 1 } }], kind: "dup", values: [], col: 1, open: true, style: C.STYLES.red } });
    await load("duzy.xlsx", await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
    // 1000 wierszy = kilkanaście ekranów przewijania; dawniej ok. 10 s zablokowanego ekranu, teraz ułamek sekundy
    const big = await page.evaluate((w) => { bumpSheetDataStamp(); const t = performance.now(), map = getSheetCFMap("Duży"); let n = 0; for (let r = 1; r <= 1000; r++) for (let c = 0; c < w; c++) if (map.at(r, c)?.fillColor) n++; return { ms: Math.round(performance.now() - t), n }; }, W);
    ok(`powtórzona, 20 000 wierszy × 12 kolumn: ${big.ms} ms`, big.n === 100 * W && big.ms < 2000, big);
  }
  ok("bez błędów na stronie", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });
