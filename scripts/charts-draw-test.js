// charts-draw-test.js — dane i rysunek wykresu (app/charts-draw.js) bez przeglądarki.   node scripts/charts-draw-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. pusta komórka, tekst, PRAWDA, #DZIEL/0!, #N/D albo liczba ujemna rysuje się inaczej niż w Excelu,
// 2. zmiana komórki nie zmienia wykresu, a ukryty wiersz w nim zostaje,
// 3. zaznaczenie daje złe serie: nagłówek jako liczba, tekst jako seria, kolumna „Lp.” jako dane, pusty ogon jako punkty,
// 4. w rysunku jest NaN, Infinity albo nieuciekający tekst z komórki; etykieta wychodzi poza 390 px,
// 5. bardzo dużo wierszy zawiesza rysowanie.
// Wyrocznia Excela (Mac 16, 2026-12-28; pamięć wykresu zapisana przez Excela): 10, „tekst”, pusta, =1/0, =NA(), -8, „12,5” (tekst), PRAWDA, 12
//   → 10, 0, brak punktu, 0, #N/A, -8, 0, 1, 12.
const D = require("../app/charts-draw.js");
const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got.slice(0, 600) : JSON.stringify(got)}`}`); };
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

// arkusz z tablicy: liczba, tekst, null, true, { e: "#N/A" }, { d: numer daty }
function book(sheets, hidden = new Set(), names = {}) {
  return {
    size: (s) => (sheets[s] ? { rows: sheets[s].length, cols: sheets[s].reduce((n, r) => Math.max(n, r.length), 0) } : null),
    hidden: (s, r) => hidden.has(r), name: (n) => names[n] || null,
    cell: (s, r, c) => {
      const v = sheets[s]?.[r]?.[c];
      if (v == null) return null;
      if (typeof v === "number") return { kind: "n", num: v, text: String(v).replace(".", ",") };
      if (typeof v === "boolean") return { kind: "b", num: v ? 1 : 0, text: v ? "PRAWDA" : "FAŁSZ" };
      if (typeof v === "object") return "e" in v ? { kind: "e", num: 0, text: v.e } : { kind: "d", num: v.d, text: `d${v.d}`, z: "d.mm.yyyy" };
      return { kind: "s", num: 0, text: v };
    },
  };
}
const HEAD = ["Miesiąc", "Sprzedaż", "Koszt"];
const ORACLE = [HEAD, ["Sty", 10, 5], ["Lut", "tekst", 6], ["Mar", null, 7], ["Kwi", { e: "#DIV/0!" }, 4], ["Maj", { e: "#N/A" }, 3], ["Cze", -8, 2], ["Lip", "12,5", 9], ["Sie", true, 3], ["Wrz", 12, 4]];
const rect = (r1, c1, r2, c2) => ({ sheet: "Dane", r1, c1, r2, c2 });
const make = (kind, area, b, more = {}) => D.suggest({ kind, stack: "", ...more }, area, b);
const chartOf = (s, kind, more = {}) => ({ kind, stack: "", title: null, legend: true, blanks: "gap", ...more, series: s.series });
const OPTS = { width: 340, height: 220, theme: { accent1: "#156082", accent2: "#E97132" }, surface: "#ffffff", ink: "#111111", muted: "#555555", grid: "#dddddd", dark: false };
const draw = (chart, b, o = {}) => D.draw(D.resolve(chart, b), { ...OPTS, ...o });
const clean = (svg) => !/NaN|Infinity|undefined|null/.test(svg);

// ── 1. wartości jak w Excelu ──
let b = book({ Dane: ORACLE });
let s = make("line", rect(0, 0, 9, 2), b);
let m = D.resolve(chartOf(s, "line"), b);
check("puste, tekst, błędy i PRAWDA jak w Excelu", same(m.series[0].vals, [10, 0, null, 0, "#N/A", -8, 0, 1, 12]), m.series[0].vals);
check("nazwy serii i etykiety z nagłówka i pierwszej kolumny", same([m.series.map((x) => x.name), m.cats.slice(0, 3)], [["Sprzedaż", "Koszt"], ["Sty", "Lut", "Mar"]]), [m.series, m.cats]);
check("formuły zakresów", same(s.series[0], { name: { f: "Dane!$B$1", pts: ["Sprzedaż"] }, cat: { f: "Dane!$A$2:$A$10", pts: ["Sty", "Lut", "Mar", "Kwi", "Maj", "Cze", "Lip", "Sie", "Wrz"] }, val: { f: "Dane!$B$2:$B$10", pts: [10, 0, null, 0, "#N/A", -8, 0, 1, 12] }, line: true, marker: true }), s.series[0]);
check("koło: ujemna jako dodatnia, bez pustych", (() => { const p = draw(chartOf(make("pie", rect(0, 0, 9, 1), b), "pie"), b); return p.count === 9 && same(p.shares.map((x) => Math.round(x * 100)), [32, 0, 0, 0, 0, 26, 0, 3, 39]); })(), draw(chartOf(make("pie", rect(0, 0, 9, 1), b), "pie"), b).shares);

// ── 2. na żywo ──
const live = book({ Dane: ORACLE.map((r) => [...r]) });
const before = draw(chartOf(s, "col"), live).svg;
ORACLE[1][1] = 11;
check("zmiana komórki zmienia rysunek", draw(chartOf(s, "col"), book({ Dane: ORACLE })).svg !== before);
ORACLE[1][1] = 10;
check("ukryte wiersze znikają z danych i etykiet", same(D.resolve(chartOf(s, "col"), book({ Dane: ORACLE }, new Set([2, 3, 4, 5]))).cats, ["Sty", "Cze", "Lip", "Sie", "Wrz"]));
check("wykres „pokaż także ukryte” zostawia je", D.resolve(chartOf(s, "col", { visibleOnly: false }), book({ Dane: ORACLE }, new Set([2]))).cats.length === 9);
const gone = { ...s, series: [{ ...s.series[0], val: { f: "'[inny.xlsx]Dane'!$B$2:$B$4", pts: [1, null, 3] } }] };
check("dane z innego pliku: wartości zapisane w wykresie", same(D.resolve(chartOf(gone, "col"), b).series[0].vals, [1, null, 3]));
check("nazwany zakres", same(D.resolve(chartOf({ series: [{ ...s.series[1], val: { f: "plik.xlsx!Koszty", pts: [] } }] }, "col"), book({ Dane: ORACLE }, new Set(), { Koszty: "Dane!$C$2:$C$3" })).series[0].vals, [5, 6]));
for (const [f, want] of [["Dane!$B$2:$B$3", [[1, 1, 2, 1]]], ["'Moje ''dane'''!A1", [[0, 0, 0, 0]]], ["(Dane!$B$2,Dane!$B$5:$B$6)", [[1, 1, 1, 1], [4, 1, 5, 1]]], ["Dane!$B:$B", [[0, 1, 1048575, 1]]], ["Dane!$2:$2", [[1, 0, 1, 16383]]], ["#REF!", null], ["[1]Dane!$A$1", null], ["SUM(A1)", null]]) {
  const got = D.parseRef(f);
  check(`odwołanie ${f}`, same(got && got.map((a) => [a.r1, a.c1, a.r2, a.c2]), want), got);
}

// ── 3. zaznaczenie → serie ──
const names = (x) => x.why || x.series.map((q) => `${q.name ? q.name.pts[0] : "-"}|${q.cat ? q.cat.f : "-"}|${q.val.f}`);
const T = (rows) => book({ Dane: rows });
check("nagłówek nad zaznaczeniem daje nazwy", same(names(make("col", rect(1, 0, 3, 1), b, { headerRow: 0 })), ["Sprzedaż|Dane!$A$2:$A$4|Dane!$B$2:$B$4"]), names(make("col", rect(1, 0, 3, 1), b, { headerRow: 0 })));
check("same liczby bez nagłówka", same(names(make("col", rect(5, 1, 9, 1), T(ORACLE))), ["-|-|Dane!$B$6:$B$10"]), names(make("col", rect(5, 1, 9, 1), T(ORACLE))));
check("pusty ogon odpada", same(names(make("col", rect(0, 0, 40, 6), b)), ["Sprzedaż|Dane!$A$2:$A$10|Dane!$B$2:$B$10", "Koszt|Dane!$A$2:$A$10|Dane!$C$2:$C$10"]), names(make("col", rect(0, 0, 40, 6), b)));
const lp = T([["Lp.", "Nazwa", "Uwagi", "Kwota"], [1, "a", "x", 5], [2, "b", "y", 6], [3, "c", "z", 7]]);
check("Lp. i kolumny tekstowe nie są seriami", same(names(make("col", rect(0, 0, 3, 3), lp)), ["Kwota|Dane!$B$2:$B$4|Dane!$D$2:$D$4"]), names(make("col", rect(0, 0, 3, 3), lp)));
const years = T([["Rok", "Zysk"], [2021, 5], [2022, 6], [2023, 7]]);
check("kolejne lata to etykiety", same(names(make("col", rect(0, 0, 3, 1), years)), ["Zysk|Dane!$A$2:$A$4|Dane!$B$2:$B$4"]), names(make("col", rect(0, 0, 3, 1), years)));
const wide = T([["", "Sty", "Lut", "Mar", "Kwi"], ["A", 1, 2, 3, 4], ["B", 5, 6, 7, 8]]);
check("więcej kolumn niż wierszy: serie z wierszy, jak Excel", same(names(make("line", rect(0, 0, 2, 4), wide)), ["A|Dane!$B$1:$E$1|Dane!$B$2:$E$2", "B|Dane!$B$1:$E$1|Dane!$B$3:$E$3"]), names(make("line", rect(0, 0, 2, 4), wide)));
const head = T([["", 2021, 2022], ["A", 1, 2], ["B", 3, 4], ["C", 5, 6]]);
check("pusty róg: lata u góry to nagłówek", same(names(make("col", rect(0, 0, 3, 2), head)), ["2021|Dane!$A$2:$A$4|Dane!$B$2:$B$4", "2022|Dane!$A$2:$A$4|Dane!$C$2:$C$4"]), names(make("col", rect(0, 0, 3, 2), head)));
const xy = T([["Osoba", "Wzrost", "Waga"], ["a", 170, 60], ["b", 180, 80]]);
check("punktowy: pierwsza kolumna liczb to X", same(names(make("scatter", rect(0, 0, 2, 2), xy)), ["Waga|Dane!$B$2:$B$3|Dane!$C$2:$C$3"]), names(make("scatter", rect(0, 0, 2, 2), xy)));
check("kołowy bierze jedną serię", make("pie", rect(0, 0, 9, 2), b).series.length === 1);
check("daty zostają liczbą z formatem", (() => { const q = make("line", rect(0, 0, 2, 1), T([["Data", "Ile"], [{ d: 46000 }, 1], [{ d: 46001 }, 2]])).series[0].cat; return same(q.pts, [46000, 46001]) && q.fmt === "d.mm.yyyy"; })());
check("sam tekst: powód zamiast wykresu", make("col", rect(0, 0, 0, 2), b).why === "chNoNumbers", make("col", rect(0, 0, 0, 2), b));
for (const [text, want] of [["b2:c10", ["Dane", 1, 1, 9, 2]], ["$B$2", ["Dane", 1, 1, 1, 1]], ["Drugi!A1:B2", ["Drugi", 0, 0, 1, 1]], ["C10:B2", ["Dane", 1, 1, 9, 2]], ["A0:B2", null], ["ala", null], ["ZZZZ1", null], ["Brak!A1:B2", null], ["A1:B2;C1", null]]) {
  const a = D.parseArea(text, "Dane", ["Dane", "Drugi"]);
  check(`wpisany zakres „${text}”`, same(a && [a.sheet, a.r1, a.c1, a.r2, a.c2], want), a);
}

// ── 4. rysunek ──
const nasty = T([["<b>&\"'", "Bardzo długa nazwa serii, która nie zmieści się na telefonie & <script>"], ...Array.from({ length: 24 }, (_, i) => [`Bardzo długa nazwa kategorii numer ${i} <i>`, (i - 12) * 1234567.891])]);
const only = (rows) => T([["K", "W"], ...rows]);
const cases = {
  oracle: [b, rect(0, 0, 9, 2)], długie: [nasty, rect(0, 0, 24, 1)], "jeden punkt": [only([["a", 5]]), rect(0, 0, 1, 1)], "same zera": [only([["a", 0], ["b", 0]]), rect(0, 0, 2, 1)],
  "same ujemne": [only([["a", -5], ["b", -1]]), rect(0, 0, 2, 1)], "bardzo małe i duże": [only([["a", 1e-9], ["b", 9e14]]), rect(0, 0, 2, 1)], "prawie równe": [only([["a", 1000000.1], ["b", 1000000.2]]), rect(0, 0, 2, 1)],
};
for (const [name, [bk, area]] of Object.entries(cases)) for (const [kind, stack] of [["col", ""], ["bar", ""], ["col", "stacked"], ["bar", "stacked"], ["col", "percent"], ["line", ""], ["pie", ""], ["scatter", ""]]) {
  const sug = make(kind, area, bk, { stack });
  if (sug.why) { check(`${name}, ${kind}: ${sug.why}`, false, sug); continue; }
  const out = draw(chartOf(sug, kind, { stack }), bk);
  const tags = out.svg.match(/<(\/?)(\w+)[^<>]*?>/g) || [];
  const boxed = [...out.svg.matchAll(/ (?:x|x1|x2|cx)="(-?[\d.]+)"/g)].every((q) => Number(q[1]) >= -1 && Number(q[1]) <= 341);
  if (!clean(out.svg) || !boxed || /<(?:b|i|script)>/.test(out.svg) || !tags.length) check(`${name}, ${kind} ${stack}: rysunek bez NaN i w ramach`, false, out.svg);
}
check("rysunki wszystkich typów: bez NaN, w ramach, tekst z komórek zabezpieczony", !fails.some((f) => f.includes("rysunek")));
const wait = draw(chartOf(make("col", rect(0, 0, 24, 1), nasty), "col"), nasty);
check("odczyt: pełna etykieta i wartość z komórki", wait.say(0).label === "Bardzo długa nazwa kategorii numer 0 <i>" && wait.say(0).items[0].text === String(-12 * 1234567.891).replace(".", ","), wait.say(0));
check("trafienie: środek pierwszej i ostatniej kolumny", wait.hit(wait.spot(0).x, 50) === 0 && wait.hit(wait.spot(23).x, 50) === 23);
const flip = draw(chartOf(make("bar", rect(0, 0, 9, 1), b), "bar"), b);
check("słupki poziome od dołu, jak w Excelu", flip.spot(0).y > flip.spot(8).y, [flip.spot(0), flip.spot(8)]);
check("bez liczb: pusty wykres zamiast błędu", draw(chartOf({ series: [{ ...s.series[0], val: { f: null, pts: [null, "#N/A"] } }] }, "col"), b).empty === true);
check("oś: okrągłe liczby i zero", same(D.scale(0, 97, 5), { lo: 0, hi: 100, step: 20 }) && same(D.scale(-8, 12, 5), { lo: -10, hi: 15, step: 5 }), [D.scale(0, 97, 5), D.scale(-8, 12, 5)]);
const lum = (h) => { const f = (i) => { const v = parseInt(h.slice(i, i + 2), 16) / 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; return 0.2126 * f(1) + 0.7152 * f(3) + 0.0722 * f(5); };
const night = draw(chartOf(s, "col"), b, { dark: true, surface: "#141a16" });
check("ciemny motyw: kolory serii widać na tle (3:1)", night.say(0).items.every((x) => (lum(x.color) + 0.05) / (lum("#141a16") + 0.05) >= 3), night.say(0).items);

// ── 5. dużo danych ──
const N = 200000;
const big = T([["K", "A", "B"], ...Array.from({ length: N }, (_, i) => [`w${i}`, Math.sin(i / 999) * 100, i % 97])]);
for (const kind of ["col", "bar", "line", "scatter", "pie"]) {
  const t0 = Date.now();
  const out = draw(chartOf(make(kind, rect(0, 0, N, 2), big), kind), big);
  check(`200 tys. wierszy, ${kind}: szybko i lekko`, Date.now() - t0 < 4000 && out.svg.length < 600000 && clean(out.svg), [Date.now() - t0, out.svg.length]);
}

console.log(fails.length ? `\n✗ ${fails.length} z listy nie przeszło` : "\nok dane i rysunek wykresu");
process.exit(fails.length ? 1 : 0);
