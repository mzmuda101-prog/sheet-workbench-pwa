// cf-rules-test.js — liczenie reguł kolorów (app/conditional-formatting.js) bez przeglądarki.
//   node scripts/cf-rules-test.js
// 1. progi reguł: remisy, teksty, puste, liczby ujemne, kilka zakresów, kolejność reguł i „zatrzymaj”,
// 2. jeden obiekt kolorów przez zmianę danych: progi liczone od nowa, zmiana koloru narysowanej komórki wykryta,
// 3. 10 tys. komórek szybko (dawniej kilkanaście sekund: sortowanie dla każdej komórki),
// 4. 500 tys. komórek pokolorowanych w całości (dawniej kolory urywały się po 400 tys.),
// 6. LICZ.JEŻELI z pamięcią wyników i do końca arkusza (B2:B1048576) daje to samo co liczenie wprost,
// 5. reguły z panelu kolorują te same komórki co prawdziwy Excel: puste, teksty, błędy, PRAWDA, znaki * ? ~ (cf-rules-excel.json).
const fs = require("fs");
const path = require("path");
const vm = require("vm");

const colName = (c) => { let s = ""; for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
const cellAt = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return { r: Number(m[2]) - 1, c: n - 1 }; };
const range = (ref) => { const [a, b] = ref.split(":"); return { s: cellAt(a), e: cellAt(b || a) }; };
const app = vm.createContext({
  console, XLSX: { utils: { encode_cell: ({ r, c }) => colName(c) + (r + 1), decode_range: range } },
  currentDxfs: [{ fillColor: "#ff0000" }, { fontColor: "#0000ff" }, { fillColor: "#00ff00" }],
  currentCFRules: null, cfEvalCache: new Map(), currentTables: {}, sheetDataStamp: 0, workbook: null,
});
for (const file of ["number-format.js", "formula-engine.js", "conditional-formatting.js"]) vm.runInContext(fs.readFileSync(path.join(__dirname, "..", "app", file), "utf8"), app);

const fails = [];
const check = (name, ok, got) => { console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${JSON.stringify(got)}`}`); if (!ok) fails.push(name); };
const cell = (v) => (typeof v === "string" ? { t: "s", v } : { t: "n", v });
// blocks: [[zakresy, [reguły]], …]
function open(cells, ref, blocks) {
  const sheet = { "!ref": ref };
  for (const [k, v] of Object.entries(cells)) sheet[k] = cell(v);
  app.workbook = { Sheets: { A: sheet } };
  app.currentCFRules = new Map([["A", blocks.map(([sqref, rules]) => {
    const ranges = sqref.split(" ").map(range);
    return { ranges, anchor: { r: Math.min(...ranges.map((g) => g.s.r)), c: Math.min(...ranges.map((g) => g.s.c)) }, rules: rules.map((r) => ({ formulas: [], _ast: {}, dxfId: 0, priority: 1, ...r })) };
  })]]);
  app.sheetDataStamp++;
  return sheet;
}
const colors = () => app.getSheetCFMap("A");
const painted = (refs, key = "fillColor") => { const m = colors(); return refs.filter((x) => { const { r, c } = cellAt(x); const v = m.at(r, c); return v && v[key]; }).join(" "); };
const column = (list) => Object.fromEntries(list.map((v, i) => [`A${i + 1}`, v]).filter(([, v]) => v !== null));
const A = (n) => Array.from({ length: n }, (_, i) => `A${i + 1}`);

const f = (v) => (typeof v === "string" ? `"${v}"` : String(v).toUpperCase());
const RAW = (/** @type {string} */ xml) => ({ type: /type="(\w+)"/.exec(xml)[1], rank: Number(/rank="(\d+)"/.exec(xml)[1]), bottom: /bottom="1"/.test(xml) });
const ruleOf = ([kind, ...v]) => ({ dup: { type: "duplicateValues" }, uniq: { type: "uniqueValues" }, contains: { type: "containsText", text: v[0] }, notContains: { type: "notContainsText", text: v[0] },
  expr: { type: "expression", formulas: [String(v[0]).replace(/@/g, "A1")] } })[kind]
  || (kind === "raw" ? RAW(v[0]) : { type: "cellIs", operator: { gt: "greaterThan", lt: "lessThan", between: "between", eq: "equal" }[kind], formulas: v.map(f) });
const excelCell = (v) => (v.e ? { t: "e", v: v.e, w: v.e } : v.f != null ? { ...cell(v.v ?? ""), f: v.f || 'IF(1,"")' } : { ...cell(v), t: typeof v === "boolean" ? "b" : cell(v).t });
for (const X of require("./cf-rules-excel.json").sets) {
  app.currentLang = X.lang;
  X.rules.forEach((spec, i) => {
    const sheet = open({}, `A1:A${X.values.length}`, [[`A1:A${X.values.length}`, [ruleOf(spec)]]]);
    X.values.forEach((v, r) => { if (v !== null) sheet[`A${r + 1}`] = excelCell(v); });
    const got = X.values.map((_, r) => (colors().at(r, 0) ? 1 : 0)).join("");
    check(`jak Excel (${X.lang}): ${spec.join(" ")}`, got === X.excel[i], `${got} zamiast ${X.excel[i]}`);
  });
}
// reguła z cudzego pliku pełna gwiazdek nie może zawiesić aplikacji (wyrażenie regularne liczyło to latami)
{
  const t = performance.now();
  open({ A1: "a".repeat(32000) }, "A1:A1", [["A1:A1", [{ type: "containsText", text: `${"*a".repeat(16)}b` }, { type: "notContainsText", text: `${"?*a".repeat(16)}b`, dxfId: 1 }]]]);
  const hit = colors().at(0, 0), ms = performance.now() - t;
  check(`16 gwiazdek na 32 tys. znaków: ${ms.toFixed(1)} ms`, !hit.fillColor && hit.fontColor === "#0000ff" && ms < 500, { hit, ms });
}

const data = [5, 9, 9, -3, "tekst", null, 7, -3];
const top = (o) => { open(column(data), "A1:A8", [["A1:A8", [{ type: "top10", ...o }]]]); return painted(A(8)); };
check("2 najwyższe z remisem", top({ rank: 2 }) === "A2 A3", top({ rank: 2 }));
check("3 najwyższe", top({ rank: 3 }) === "A2 A3 A7", top({ rank: 3 }));
check("najniższa z remisem", top({ rank: 1, bottom: true }) === "A4 A8", top({ rank: 1, bottom: true }));
check("50% najwyższych (3 z 6 liczb)", top({ rank: 50, percent: true }) === "A2 A3 A7", top({ rank: 50, percent: true }));
check("więcej niż jest liczb: wszystkie liczby, bez tekstu i pustej", top({ rank: 100 }) === "A1 A2 A3 A4 A7 A8", top({ rank: 100 }));

const scale = { type: "colorScale", colorScale: { cfvos: [{ type: "min" }, { type: "percentile", val: "50" }, { type: "max" }], colors: ["#000000", "#808080", "#ffffff"] } };
open({ A1: -10, A2: 0, A3: 5, C1: 10, C2: "x" }, "A1:C3", [["A1:A3 C1:C2", [scale]]]);
const m = colors();
const fill = (r, c) => (m.at(r, c) || {}).fillColor;
check("skala: progi wspólne dla kilku zakresów", [fill(0, 0), fill(2, 0), fill(0, 2), fill(1, 2)].join() === "#000000,#808080,#ffffff,", [fill(0, 0), fill(2, 0), fill(0, 2), fill(1, 2)]);

const gt = (v, o) => ({ type: "cellIs", operator: "greaterThan", formulas: [String(v)], ...o });
open(column([1, 5, 9]), "A1:A3", [["A1:A3", [gt(0, { dxfId: 1, priority: 3 })]], ["A1:A3", [gt(6, { dxfId: 0, priority: 1, stopIfTrue: true }), gt(4, { dxfId: 2, priority: 2 })]]]);
check("„zatrzymaj” odcina dalsze reguły także z innego bloku", painted(A(3), "fontColor") === "A1 A2" && colors().at(2, 0).fillColor === "#ff0000" && colors().at(1, 0).fillColor === "#00ff00", painted(A(3), "fontColor"));

open({ A1: 60 }, "A1:C3", [["A1:A3", [gt(100, { priority: 1 }), gt(0, { dxfId: 2, priority: 3 })]], ["A1:C3", [gt(50, { priority: 2, stopIfTrue: true })]]]);
check("priorytety przeplatane między blokami: 2 przed 3", colors().at(0, 0).fillColor === "#ff0000", colors().at(0, 0));
open(column([10, 1]), "A1:A2", [["A1:A2", [gt(5, { dxfId: null, priority: 1, stopIfTrue: true }), gt(0, { priority: 2 })]]]);
check("„zatrzymaj” w regule bez stylu: brak koloru", painted(A(2)) === "A2", painted(A(2)));

// 2. zmiana danych
const sheet = open(column([1, 2, 3, 4]), "A1:A4", [["A1:A9", [{ type: "top10", rank: 1 }]]]);
const live = colors();
const drawnRow = (cf, r, cols) => { const tr = {}; for (let c = 0; c < cols; c++) cf.draw(tr, r, c); return tr; };
const onScreen = [drawnRow(live, 0, 1), drawnRow(live, 3, 1)]; // na ekranie wiersze 1 i 4
sheet.A2 = cell(3.5); app.sheetDataStamp++;
check("zmiana bez wpływu na narysowane komórki: bez rysowania", live.drawnChanged(onScreen) === false && live.current() && colors() === live);
sheet.A2 = cell(50); app.sheetDataStamp++;
check("wiersz dorysowany po zmianie ma nowy kolor", !!live.at(1, 0));
check("narysowana komórka straciła kolor: trzeba rysować, choć inną odświeżono wcześniej", !live.current() && live.drawnChanged(onScreen) === true && live.at(3, 0) === null);
sheet.A5 = cell(99); sheet["!ref"] = "A1:A5"; app.sheetDataStamp++;
check("dopisany wiersz liczy się w progu", painted(A(5)) === "A5", painted(A(5)));

// 3. i 4. duże tabele
const time = (fn) => { const t = performance.now(); fn(); return performance.now() - t; };
const BIG = 10000;
const LIMIT = 1000; // lokalnie kilkanaście ms; zapas na zajęty serwer, a sortowanie dla każdej komórki i tak trwa kilkanaście sekund
for (const [name, rule] of [["skala kolorów", scale], ["10 najwyższych", { type: "top10", rank: 10 }]]) {
  open(column(Array.from({ length: BIG }, (_, i) => Math.sin(i) * 1e4)), `A1:A${BIG}`, [[`A1:A${BIG}`, [rule]]]);
  let n = 0;
  const ms = time(() => { const x = colors(); for (let r = 0; r < BIG; r++) if (x.at(r, 0)) n++; });
  check(`${name}, ${BIG} komórek: ${ms.toFixed(0)} ms`, ms < LIMIT && n === (rule === scale ? BIG : 10), { ms, n });
}
const wide = { "!ref": "A1:J50000" };
for (let r = 1; r <= 50000; r++) for (const c of "ABCDEFGHIJ") wide[c + r] = { t: "n", v: 5000 + r };
open({}, "A1:J50000", [["A1:J50000", [gt(1000), scale]]]);
app.workbook.Sheets.A = wide;
let n = 0;
const ms = time(() => { const x = colors(); for (let r = 0; r < 50000; r++) for (let c = 0; c < 10; c++) if (x.at(r, c)) n++; });
check(`500 tys. komórek pokolorowane w całości: ${ms.toFixed(0)} ms`, n === 500000, n);

// 5. wpis po przewinięciu całej tabeli: porównujemy tylko wiersze w tabeli, nie całą historię (dawniej ok. 2 s)
open({}, "A1:J50000", [["A1:J50000", [gt(500)]]]);
app.workbook.Sheets.A = { ...wide, J50000: cell(100) };
const cf = colors();
const screen = [];
for (let r = 0; r < 50000; r++) { screen.push(drawnRow(cf, r, 10)); if (screen.length > 120) screen.shift(); }
app.workbook.Sheets.A.J50000 = cell(600); app.sheetDataStamp++;
let changed = false;
const editMs = time(() => { changed = cf.drawnChanged(screen); });
check(`wpis w ostatnim wierszu po przewinięciu 500 tys. komórek: ${editMs.toFixed(1)} ms`, changed && editMs < 50, { changed, editMs });
// liczymy tylko to, czego reguły potrzebują
const parts = (rule) => { const st = app.cfBlockStats({ A1: cell(1), A2: cell(2) }, { ranges: [range("A1:A2")], rules: [rule] }, null); return [!!st.sorted, !!st.counts].join(); };
check("skala i „najwyższe” bez liczenia powtórzeń, powtórzenia bez sortowania", [scale, { type: "top10" }, { type: "duplicateValues" }, { type: "aboveAverage" }].map(parts).join(" ") === "true,false true,false false,true false,false");
// 6. LICZ.JEŻELI: skróty (mapa liczb i tekstów, puste wiersze pod danymi) kontra liczenie komórka po komórce
{
  const FE = vm.runInContext("FormulaEngine", app);
  const POOL = [0, 1, 5, -3, 0.1, 12.5, 1e6, "5", "5%", "12,5", "0", "abc", "ABC", "a*", "", null, null, true, false, "1e6", " 5"];
  const CRITS = [...POOL, 0.05, "=5", ">1", "<>5", "<>", "=", "a?c", "<>abc", 7];
  let seed = 5;
  const rnd = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor((seed / 2147483648) * n); };
  const wrong = [];
  for (let k = 0; k < 300; k++) {
    const data = Array.from({ length: 12 }, () => POOL[rnd(POOL.length)]), crit = CRITS[rnd(CRITS.length)];
    const r1 = rnd(15), r2 = [r1 + rnd(12), 1048575][rnd(2)];
    const count = (ref, ctx) => FE.evaluate(FE.parse(`COUNTIF(${ref},$D$1)`), { sheet: "A", sheetName: "A", row: 0, col: 9, r: 0, c: 9, bounds: () => ({ r2: 11, c2: 3 }), get: (s, r, c) => (c === 1 ? data[r] ?? null : c === 3 && r === 0 ? crit : null), ...ctx });
    // wprost: po jednej komórce, a wszystkie puste pod danymi mają ten sam wynik
    let want = 0;
    for (let r = r1; r <= Math.min(r2, 30); r++) want += count(`$B$${r + 1}`, {});
    if (r2 > 30) want += count("$B$31", {}) * (r2 - 30);
    for (const ctx of [{}, { matrixCache: FE.makeMatrixCache() }]) { const got = count(`$B$${r1 + 1}:$B$${r2 + 1}`, ctx); if (got !== want) wrong.push([data, crit, r1, r2, got, want]); }
  }
  check("LICZ.JEŻELI: 300 losowych kolumn i kryteriów jak liczone po jednej komórce", !wrong.length, wrong.slice(0, 3));
}
app.currentCFRules = new Map();
check("arkusz bez reguł zwalnia pamięć poprzedniego", colors() === null && app.cfEvalCache.size === 0);

if (fails.length) { console.error(`✗ cf-rules: ${fails.length} nie przeszło`); process.exit(1); }
console.log("✓ cf-rules");
