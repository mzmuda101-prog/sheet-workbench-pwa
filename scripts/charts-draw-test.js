// charts-draw-test.js — dane i rysunek wykresu (app/charts-draw.js) bez przeglądarki.   node scripts/charts-draw-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. pusta komórka, tekst, PRAWDA, #DZIEL/0!, #N/D albo liczba ujemna rysuje się inaczej niż w Excelu,
// 2. zmiana komórki nie zmienia wykresu, a ukryty wiersz w nim zostaje,
// 3. zaznaczenie daje złe serie: nagłówek jako liczba, tekst jako seria, kolumna „Lp.” jako dane, pusty ogon jako punkty,
// 4. w rysunku jest NaN, Infinity albo nieuciekający tekst z komórki; etykieta wychodzi poza 390 px,
// 5. bardzo dużo wierszy albo zakres sięgający daleko za dane zawiesza rysowanie,
// 6. gęsta linia znika (ścieżka bez „M”) albo rysuje się przez przerwę w danych,
// 7. oś dat pokazuje „46 tys.”, a oś procentów „0,5” zamiast „50%”,
// 8. zakres z kawałków bierze wiersze spomiędzy nich albo jest dłuższy, niż Excel umie odczytać,
// 9. punktowy z odwróconą osią X rysuje się od lewej, a jego podpisy albo trafienie palcem idą w drugą stronę niż punkty.
// 10. tytuł osi, wartość na wykresie albo kolor z pliku wstrzykuje kod do SVG (trafia też do Raportu i PDF),
// 11. wykres po usunięciu arkusza rysuje stare liczby; styl „Oszczędny” Raportu zostawia kolory; napisy wartości nachodzą na siebie.
// 12. format liczby z pliku (0"<img>") wstrzykuje kod przez wartość na wykresie; nazwa wskazująca #REF! rysuje dawne liczby;
// 13. wykres „pokaż ukryte” w przefiltrowanym Raporcie rysuje wiersze spoza jego zakresu.
// Wyrocznia Excela (Mac 16, 2026-12-28; pamięć wykresu zapisana przez Excela): 10, „tekst”, pusta, =1/0, =NA(), -8, „12,5” (tekst), PRAWDA, 12
//   → 10, 0, brak punktu, 0, #N/A, -8, 0, 1, 12.
// Wyrocznia Excela (2026-12-29): zakres z kawałków do 7281 znaków czyta cały; przy 8321 po cichu zostawia jeden punkt ={"="}.
const D = require("../app/charts-draw.js");
const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got.slice(0, 600) : JSON.stringify(got)}`}`); };
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

// arkusz z tablicy: liczba, tekst, null, true, { e: "#N/A" }, { d: numer daty }
function book(sheets, hidden = new Set(), names = {}) {
  return {
    size: (s) => (sheets[s] ? { rows: sheets[s].length, cols: sheets[s].reduce((n, r) => Math.max(n, r.length), 0) } : null),
    hidden: (s, r) => hidden.has(r), name: (n, sheet) => names[`${sheet}!${n}`] || names[n] || null,
    cell: (s, r, c) => {
      const v = sheets[s]?.[r]?.[c];
      if (v == null) return null;
      if (typeof v === "number") return { kind: "n", num: v, text: String(v).replace(".", ",") };
      if (typeof v === "boolean") return { kind: "b", num: v ? 1 : 0, text: v ? "PRAWDA" : "FAŁSZ" };
      if (typeof v === "object" && "n" in v) return { kind: "n", num: v.n, text: String(v.n), z: v.z };
      if (typeof v === "object") return "e" in v ? { kind: "e", num: 0, text: v.e } : { kind: "d", num: v.d, text: `d${v.d}`, z: v.z || "d.mm.yyyy" };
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
const scoped = book({ Dane: ORACLE, Arkusz2: [[7], [8]] }, new Set(), { "Dane!Moje": "Dane!$C$2:$C$3", "Arkusz2!Moje": "Arkusz2!$A$1:$A$2" });
const byName = (f) => D.resolve(chartOf({ series: [{ ...s.series[1], val: { f, pts: [] } }] }, "col"), scoped).series[0]?.vals;
check("nazwa z zakresem arkusza: ta z arkusza w formule", same([byName("Arkusz2!Moje"), byName("'Dane'!Moje")], [[7, 8], [5, 6]]), [byName("Arkusz2!Moje"), byName("'Dane'!Moje")]);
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

// kawałki: zaznaczenie w posortowanym widoku, wiersze pliku 2, 4, 5 i 9
const runs = { ...rect(1, 0, 8, 1), runs: [[1, 1], [3, 4], [8, 8]] };
const split = make("col", runs, b, { headerRow: 0 });
check("zakres z kawałków: tylko zaznaczone wiersze", same(names(split), ["Sprzedaż|(Dane!$A$2,Dane!$A$4:$A$5,Dane!$A$9)|(Dane!$B$2,Dane!$B$4:$B$5,Dane!$B$9)"]) && same(split.series[0].val.pts, [10, null, 0, 1]), split);
check("zakres z kawałków: podgląd ma te same punkty", same(D.resolve(chartOf(split, "col"), b).series[0].vals, [10, null, 0, 1]) && same(D.resolve(chartOf(split, "col"), b).cats, ["Sty", "Mar", "Kwi", "Sie"]), D.resolve(chartOf(split, "col"), b).cats);
check("zakres z kawałków: nagłówek w pierwszym kawałku", same(names(make("col", { ...rect(0, 0, 9, 1), runs: [[0, 1], [9, 9]] }, b)), ["Sprzedaż|(Dane!$A$2,Dane!$A$10)|(Dane!$B$2,Dane!$B$10)"]), names(make("col", { ...rect(0, 0, 9, 1), runs: [[0, 1], [9, 9]] }, b)));
check("zakres z kawałków: Lp. dalej jest etykietą", same(names(make("col", { ...rect(1, 0, 3, 3), runs: [[1, 1], [3, 3]] }, lp, { headerRow: 0 })), ["Kwota|(Dane!$B$2,Dane!$B$4)|(Dane!$D$2,Dane!$D$4)"]), names(make("col", { ...rect(1, 0, 3, 3), runs: [[1, 1], [3, 3]] }, lp, { headerRow: 0 })));
check("zakres z kawałków tam i z powrotem jako tekst", D.areaText(runs) === "A2:B2,A4:B5,A9:B9" && same(D.parseArea("A9:B9; a2:b2,A4:B5", "Dane", ["Dane"]), runs) && same(D.parseArea("A2:B3,A4:B5", "Dane", ["Dane"]), rect(1, 0, 4, 1)), [D.areaText(runs), D.parseArea("A9:B9; a2:b2,A4:B5", "Dane", ["Dane"])]);
check("kawałki w różnych kolumnach: nie rozumiem zakresu", D.parseArea("A2:B2,C4:D4", "Dane", ["Dane"]) === null);
const tall = T([["K", "A"], ...Array.from({ length: 4000 }, (_, i) => [`w${i}`, i])]);
const many = make("col", { ...rect(1, 0, 3999, 1), runs: Array.from({ length: 2000 }, (_, i) => [1 + 2 * i, 1 + 2 * i]) }, tall);
check("za dużo kawałków dla Excela: cały zakres i znacznik dla komunikatu", many.spread === true && many.series[0].val.f === "Dane!$B$2:$B$4000", [many.spread, many.series[0]?.val.f.slice(0, 80)]);
const some = make("col", { ...rect(1, 0, 799, 1), runs: Array.from({ length: 400 }, (_, i) => [1 + 2 * i, 1 + 2 * i]) }, tall);
check("400 kawałków mieści się w limicie Excela", !some.spread && some.series[0].val.f.length < 7281 && some.series[0].val.pts.length === 400, [some.spread, some.series[0]?.val.f.length]);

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
{
  const chart = chartOf(make("scatter", rect(0, 0, 2, 2), xy), "scatter", { legend: false });
  const plain = draw(chart, xy), back = draw({ ...chart, flipCat: true }, xy);
  const labels = (out) => [...out.svg.matchAll(/<text x="([\d.]+)"[^>]*text-anchor="middle"[^>]*>([^<]*)</g)].map((q) => [Number(q[1]), Number(q[2].replace(/\s/g, "").replace(",", "."))]).sort((p, q) => p[0] - q[0]).map((q) => q[1]);
  const up = labels(plain), down = labels(back);
  check("punktowy z odwróconą osią X: punkty i podpisy od prawej", plain.spot(0).x < plain.spot(1).x && back.spot(0).x > back.spot(1).x && up.length > 1 && same(down, [...up].reverse()), [back.spot(0), back.spot(1), up, down]);
  check("punktowy z odwróconą osią X: trafienie w ten sam punkt", [0, 1].every((k) => back.hit(back.spot(k).x, back.spot(k).y) === k) && back.say(0).label === plain.say(0).label);
}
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

// zakres daleko za danymi: 26 i 702 kolumny do przedostatniego wiersza Excela
const tiny = T([["K", "A", "B"], ["a", 1, 2], ["b", 3, 4], ["c", 5, 6], ["d", 7, 8]]);
for (const end of ["Z", "ZZ"]) {
  const t0 = Date.now();
  const wideRef = { f: `Dane!$A$2:$${end}$1048575`, pts: [] };
  const m = D.resolve({ kind: "col", stack: "", title: null, legend: true, series: [{ name: null, cat: wideRef, val: wideRef, line: false }] }, tiny);
  check(`zakres A2:${end}1048575 na małym arkuszu: od razu`, Date.now() - t0 < 1000 && m.cats.length <= 12, [Date.now() - t0, m.cats.length]);
}
{
  const t0 = Date.now(), puffed = { ...tiny, size: () => ({ rows: 1000, cols: 16384 }) };
  const got = make("col", rect(0, 0, 999, 16383), puffed);
  check("arkusz z rozdętym rozmiarem A1:XFD1000: od razu", Date.now() - t0 < 2500 && got.series.length === 2, [Date.now() - t0, got.series.length]);
}

// ── 6. gęsta linia ──
const paths = (svg) => [...svg.matchAll(/<path d="([^"]*)"[^>]*fill="none"/g)].map((q) => q[1]);
const dense = (at) => T([["K", "W"], ...Array.from({ length: 3000 }, (_, i) => [`w${i}`, at(i)])]);
const wave = (i) => (i === 0 ? 50 : i === 1 ? 0 : i === 2 ? 100 : 40 + (i % 7));
let d = paths(draw(chartOf(make("line", rect(0, 0, 3000, 1), dense(wave)), "line"), dense(wave)).svg)[0];
check("3000 punktów: ścieżka zaczyna się od M i jest jedna", /^M/.test(d) && d.match(/M/g).length === 1, d.slice(0, 60));
// przerwa w środku; pierwszy punkt po niej nie jest skrajny w swoim pikselu
const hole = (i) => (i >= 1400 && i < 1600 ? null : i === 1600 ? 50 : i === 1601 ? 0 : i === 1602 ? 100 : wave(i));
d = paths(draw(chartOf(make("line", rect(0, 0, 3000, 1), dense(hole)), "line"), dense(hole)).svg)[0];
const jumps = d.split("M").slice(1).map((part) => part.split("L").map((q) => Number(q.split(" ")[0]))).flatMap((xs) => xs.slice(1).map((x, i) => x - xs[i]));
check("3000 punktów z przerwą: dwa odcinki, nic nie łączy ich nad przerwą", d.match(/M/g).length === 2 && Math.max(...jumps) < 5, [d.match(/M/g).length, Math.max(...jumps)]);
{
  const comb = T([["K", "W"], ...Array.from({ length: N }, (_, i) => [`w${i}`, i % 2 ? null : Math.sin(i / 999) * 100])]);
  const t0 = Date.now(), out = draw(chartOf(make("line", rect(0, 0, N, 1), comb), "line"), comb);
  check("200 tys. wierszy co drugi pusty, liniowy: szybko i lekko", Date.now() - t0 < 4000 && out.svg.length < 1200000 && clean(out.svg), [Date.now() - t0, out.svg.length]);
}

// ── 7. podpisy osi, gdy pełny format się nie mieści ──
const day = (v, o) => new Date(Date.UTC(1899, 11, 30) + v * 864e5).toLocaleDateString("pl-PL", { timeZone: "UTC", ...o });
const asked = new Set();
const num = (v, f) => {
  asked.add(f);
  if (f === "d mmmm yyyy") return day(v, { day: "numeric", month: "long", year: "numeric" });
  if (f === "m/d/yy") return day(v, { day: "numeric", month: "2-digit", year: "numeric" });
  const p = /^0(?:\.(0+))?%$/.exec(f);
  return p ? `${(v * 100).toFixed(p[1]?.length || 0).replace(".", ",")}%` : f ? `?${f}?` : String(v).replace(".", ",");
};
const ticks = (svg) => [...svg.matchAll(/<text [^>]*>([^<]*)</g)].map((q) => q[1]);
const dated = T([["Data", "Ile"], ...Array.from({ length: 9 }, (_, i) => [{ d: 46023 + i * 40, z: "d mmmm yyyy" }, i + 1])]);
let seen = ticks(draw(chartOf(make("scatter", rect(0, 0, 9, 1), dated), "scatter", { legend: false }), dated, { num }).svg);
check("długie daty na osi: krótka data, nie „46 tys.”", !seen.some((x) => /tys\.|mln/.test(x)) && seen.filter((x) => /^\d+\.\d\d\.20\d\d$/.test(x)).length >= 2, seen);
for (const [z, vals, want] of [["0.000000%", [0.1, 0.5, 0.95], "50%"], ["0.000000%", [0.001, 0.004], "0,4%"]]) {
  const pct = T([["K", "W"], ...vals.map((n, i) => [`k${i}`, { n, z }])]);
  seen = ticks(draw(chartOf(make("col", rect(0, 0, vals.length, 1), pct), "col", { legend: false }), pct, { num, width: 240 }).svg);
  check(`szerokie procenty na osi: zostaje znak % (${want})`, seen.some((x) => x.replace(/,0+%$/, "%") === want || x === want) && seen.filter((x) => /^[\d,]+$/.test(x)).length === 0, seen);
}

{
// ── 8. tytuły osi, wartości, szarość, zepsute dane ──
const EVIL = '"><script>alert(1)</script><x y="&';
const odd = T([["Miesiąc", EVIL], ["Sty", 10], [EVIL, -20.5], ["Mar", 30]]);
for (const kind of ["col", "bar", "line", "pie", "scatter"]) for (const stack of kind === "col" || kind === "bar" ? ["", "stacked", "percent"] : [""]) {
  const got = make(kind, rect(0, 0, 3, 1), odd);
  const c = { ...chartOf(got, kind, { stack, catTitle: { text: EVIL }, valTitle: { text: "Złote" } }), series: got.series.map((q) => ({ ...q, labels: true, color: { hex: '000"/><script>' }, points: { 0: { hex: "</svg>" } } })) };
  const { svg } = draw(c, odd, { font: 'Arial" onload="x' });
  check(`${kind} ${stack}: napisy i kolory nie wstrzykują kodu`, clean(svg) && !/<script|<x |onload="|<\/svg>./.test(svg.slice(0, -1)) && (svg.match(/<svg/g) || []).length === 1, svg);
  check(`${kind} ${stack}: tytuły osi ${kind === "pie" ? "nie przy kole" : "są"}`, svg.includes(">Złote<") === (kind !== "pie"), svg);
  check(`${kind} ${stack}: wartości na wykresie`, /-20,5|30</.test(svg), ticks(svg));
}
const year = T([["M", "A", "B"], ...Array.from({ length: 60 }, (_, i) => [`m${i}`, 1000 + i, 1010 + i])]);
const line60 = make("line", rect(0, 0, 60, 2), year);
const crowd = draw({ ...chartOf(line60, "line"), series: line60.series.map((q) => ({ ...q, labels: true })) }, year).svg;
const spots = [...crowd.matchAll(/<text x="([\d.]+)" y="([\d.]+)"[^>]*>(1[\d ]*\d{3})</g)].map((q) => [+q[1], +q[2], q[3].length * 6.4]);
check("gęsta linia: wartości nie leżą na sobie", clean(crowd) && spots.length > 3 && !spots.some((a, i) => spots.some((c, k) => k > i && a[1] === c[1] && Math.abs(a[0] - c[0]) < Math.min(a[2], c[2]) * 0.5)), spots.slice(0, 20));
// tekst komórki z formatem liczby: wartości, osie i legenda
const worded = { ...book({ Dane: [["M", "A"], ["x", 1], ["y", 2], ["z", 3]] }) }, cellOf = worded.cell;
const FORMAT = '0"<img src=x onerror=alert(1)>&"';
worded.cell = (sh, r, c) => { const x = cellOf(sh, r, c); return x?.kind === "n" ? { ...x, z: FORMAT, text: `${x.num}<img src=x>&` } : x; };
for (const kind of ["col", "bar", "line", "pie", "scatter"]) {
  const got = make(kind, rect(0, 0, 3, 1), worded);
  const { svg } = draw({ ...chartOf(got, kind), series: got.series.map((q) => ({ ...q, labels: true })) }, worded, { num: (v) => `${v}<img src=x>&`, width: 700, height: 400 });
  check(`${kind}: format liczby z HTML zostaje tekstem`, !/<img|&(?!amp;|lt;|gt;|quot;|#)/.test(svg) && svg.includes("&lt;img"), svg);
}
const plain = make("col", rect(0, 0, 9, 2), b);
const gray = draw({ ...chartOf(plain, "col"), series: plain.series.map((q) => ({ ...q, color: { hex: "#FF0000" } })) }, b, { gray: true }).svg;
check("styl oszczędny: same szarości", [...gray.matchAll(/#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/gi)].every((q) => q[1] === q[2] && q[2] === q[3]), gray);
const lost = { ...chartOf(plain, "col"), series: [{ name: { f: "#REF!", pts: ["#REF!"] }, cat: { f: "#REF!", pts: ["x"] }, val: { f: "#REF!", pts: [1] } }] };
check("dane z usuniętego arkusza: pusto, bez starych liczb", D.resolve(lost, b).lost && draw(lost, b).empty, D.resolve(lost, b));
for (const [f, ref] of [["plik.xlsx!Kwoty", "#REF!"], ["Kwoty", "#REF!$B$2:$B$5"], ["'Mój plik.xlsx'!Kwoty", "OFFSET(#REF!,0,0,3,1)"]]) {
  const broken = book({ Dane: ORACLE }, new Set(), { Kwoty: ref });
  const c = { ...lost, series: [{ ...lost.series[0], val: { f, pts: [111, 222] } }] };
  check(`nazwa ${f} → ${ref}: pusto i „lost”`, D.isLost(f, broken) && D.resolve(c, broken).lost === 1 && draw(c, broken).empty, D.resolve(c, broken));
}
check("nazwa nieznana albo cała: nie „lost”", !D.isLost("plik.xlsx!Kwoty", b) && !D.isLost("Kwoty", book({ Dane: ORACLE }, new Set(), { Kwoty: "Dane!$B$2:$B$5" })) && !D.isLost("Dane!$B$2", b));
for (const visibleOnly of [true, false]) {
  const scoped2 = { ...book({ Dane: ORACLE }, new Set([1])), dropped: (sh, r) => r >= 4 };
  const got = D.resolve(chartOf(plain, "col", { visibleOnly }), scoped2);
  check(`zakres Raportu przy „pokaż ukryte: ${!visibleOnly}”`, same(got.cats, visibleOnly ? ["Lut", "Mar"] : ["Sty", "Lut", "Mar"]) && got.series.every((q) => q.vals.length === got.cats.length), got.cats);
}
check("część serii usunięta: reszta się rysuje", !draw({ ...lost, series: [...lost.series, plain.series[0]] }, b).empty);
}

console.log(fails.length ? `\n✗ ${fails.length} z listy nie przeszło` : "\nok dane i rysunek wykresu");
process.exit(fails.length ? 1 : 0);
