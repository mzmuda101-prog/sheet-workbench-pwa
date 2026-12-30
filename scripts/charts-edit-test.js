// charts-edit-test.js — edycja wykresu w pliku oraz zmiana nazwy i usunięcie arkusza z danymi wykresu (bez przeglądarki).   node scripts/charts-edit-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. edycja jednego wykresu rusza choć bajt poza jego częścią (inny wykres, obrazek, notatka, chartEx),
// 2. edycja gubi to, czego nie zmieniamy: linię trendu, kolory, punkt z własnym kolorem, czcionkę tytułu, extLst wykresu,
// 3. po zmianie dowolnego typu na dowolny inny plik nie przechodzi schematu albo wykres wraca inny, także w pliku bez przedrostków c: i a:,
// 4. zmiana „na to samo” zmienia bajty,
// 5. nowa nazwa arkusza ze spacją, apostrofem, &, <, $ psuje XML albo zostawia wykres przy starej nazwie (także na innym arkuszu),
// 6. po usunięciu arkusza wykres pokazuje stare liczby, wskazuje cudze komórki albo plik jest uszkodzony.
// 7. po zmianie na skumulowany zostaje dLblPos="outEnd" (Excel nie otwiera takiego pliku, walidator Office tego nie widzi),
// 8. pusty <c:title/> albo <c:dLbls/>, albo <c:delete val="0"/> w etykietach daje niepoprawny XML,
// 9. wykres na nazwie zdefiniowanej po usunięciu jej arkusza rysuje dawne liczby; tytuł osi po zmianie słupkowy → punktowy stoi pionowo.
// 10. wyłączenie wartości zabiera etykietom kategorie i wygląd; zmiana rodzaju gubi linię trendu; arkusz o nazwie „#REF!” liczy się jako usunięty.
// Wyrocznia Excela (2026-12-30): po usunięciu arkusza z danymi <c:f>#REF!</c:f>, w pamięci jeden punkt: 1 (liczby) i #REF! (nazwa);
// po zmianie nazwy na Zł $& 'moje' d'Arc: 'Zł $&amp; ''moje'' d''Arc'!$B$1, pamięć bez zmian.
const fs = require("fs");
const os = require("os");
const path = require("path");
const JSZip = require("../lib/jszip.min.js");
global.FormulaEngine = require("../app/formula-engine.js");
const C = require("../app/charts-file.js");
const S = require("../app/sheet-ops.js");
const D = require("../app/charts-draw.js");
const V = require("./ooxml-validate.js");
const F = require("./charts-fixtures.js");

const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got : JSON.stringify(got)}`}`); };
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const partsOf = async (bytes) => { const zip = await JSZip.loadAsync(bytes), out = {}; for (const p of Object.keys(zip.files)) if (!zip.files[p].dir) out[p] = (await zip.file(p).async("nodebuffer")).toString("utf8"); return out; };
const pack = (zip) => zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
const change = async (bytes, ch) => { const zip = await JSZip.loadAsync(bytes); await C.apply(zip, { sheet: "Dane", ...ch }); return pack(zip); };
const read = async (bytes, sheet = "Dane") => C.read(await JSZip.loadAsync(bytes), sheet);
const files = []; // [nazwa, przed, po] dla walidatora Office
const slim = (c) => ({ kind: c.kind, stack: c.stack, title: c.title?.text ?? null, cat: c.catTitle?.text ?? null, val: c.valTitle?.text ?? null, legend: c.legend, series: c.series.map((s) => [s.name?.f, s.cat?.f, s.val.f, s.labels]) });
const D1 = '<drawing r:id="rId1"/>';
const one = (xml) => F.book({ tail: D1, charts: [xml], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1)) });
const KINDS = [["col"], ["bar"], ["col", "stacked"], ["bar", "percent"], ["line"], ["pie"], ["scatter"]];

(async () => {
  // ── 1 i 2: tylko wskazana część, a w niej tylko to, o co proszono ──
  const EXTRA = '<c:spPr><a:solidFill><a:srgbClr val="AA1122"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr></c:dPt><c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>';
  const TITLE = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="2000"/></a:pPr><a:r><a:rPr lang="pl-PL" sz="2000" i="1"/><a:t>Stary </a:t></a:r><a:r><a:rPr b="1"/><a:t>tytuł</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>';
  const EXT = '<c:extLst><c:ext uri="{00000000-1111-2222-3333-444444444444}"/></c:extLst>';
  const rich = F.space(F.plot(F.bars("col", F.ser(0, "B", EXTRA), 1, 2) + F.axes(1, 2))).replace("<c:chart>", `<c:chart>${TITLE}`).replace('autoTitleDeleted val="1"', 'autoTitleDeleted val="0"').replace("</c:chartSpace>", `${EXT}</c:chartSpace>`);
  const many = await F.book({ ...F.NOTE, tail: `${D1}${F.NOTE_TAIL}`, charts: [rich, F.COLUMN, ...Object.values(F.COMPLEX)], ex: true, image: true, draw: F.drawing("xdr:", [0, 1, 2, 3, 4, 5].map((i) => F.frame("xdr:", i + 2, `rId${i + 1}`, i * 14)).join("") + F.frameEx(9, "rId7", 90) + F.picture("xdr:", 11, "rId8")) });
  const before = await partsOf(many);
  const FULL = { path: "xl/charts/chart1.xml", lang: "pl", title: "Nowy <b> & \"x\"", legend: true, labels: true, catTitle: "Miesiące", valTitle: "Zł & gr", series: F.chart("col").series };
  const edited = await change(many, { edit: FULL }), after = await partsOf(edited);
  files.push(["wszystkie pola naraz", many, edited]);
  check("edycja zmienia tylko część tego wykresu", same(Object.keys(before).filter((p) => before[p] !== after[p]), [FULL.path]) && same(Object.keys(before), Object.keys(after)), Object.keys(before).filter((p) => before[p] !== after[p]));
  const x = after[FULL.path];
  check("kolor, punkt, linia trendu, extLst i czcionka tytułu zostają", ["AA1122", "<c:dPt>", "<c:trendline>", EXT, 'sz="2000" i="1"'].every((s) => x.includes(s)), x);
  const now = (await read(edited))[0];
  check("wszystkie zmienione pola wracają z pliku", same(slim(now), { kind: "col", stack: "", title: FULL.title, cat: "Miesiące", val: "Zł & gr", legend: true, series: FULL.series.map((s) => [s.name.f, s.cat.f, s.val.f, true]) }), slim(now));
  for (const [what, ch] of [["tytuł", { title: "Inny" }], ["legenda", { legend: true }], ["etykiety", { labels: true }], ["oś", { catTitle: "Oś" }], ["typ słupkowy", { kind: "bar", stack: "" }]]) {
    const xml = (await partsOf(await change(many, { edit: { path: FULL.path, ...ch } })))[FULL.path];
    check(`sam ${what}: reszta wyglądu zostaje`, xml !== rich && ["AA1122", "<c:dPt>", "<c:trendline>", EXT].every((s) => xml.includes(s)), xml);
  }
  for (const n of [3, 4, 5, 6]) {
    const err = await change(many, { edit: { path: `xl/charts/chart${n}.xml`, title: "x" } }).then(() => "", (e) => e.message);
    check(`wykres spoza szóstki (${n}) nie daje się edytować`, err === "chartGone", err);
  }

  // ── 3 i 4: każdy typ na każdy ──
  // tak zapisuje openpyxl: domyślna przestrzeń nazw zamiast c:
  const bare = (xml) => xml.replace(/<(\/?)c:/g, "<$1").replace("xmlns:c=", "xmlns=");
  const own = {};
  for (const k of KINDS) { const b = await change(await F.book(), { add: F.chart(...k) }); own[k.join(" ")] = (await partsOf(b))["xl/charts/chart1.xml"]; }
  for (const from of KINDS) for (const plain of [false, true]) {
    const src = await one(plain ? bare(own[from.join(" ")]) : own[from.join(" ")]);
    const was = slim((await read(src))[0]);
    for (const [kind, stack = ""] of KINDS) {
      const out = await change(src, { edit: { path: "xl/charts/chart1.xml", kind, stack } });
      const name = `${from.join(" ")} → ${kind} ${stack}${plain ? " (bez przedrostków)" : ""}`;
      const got = slim((await read(out))[0]);
      check(`${name}: ten sam wykres w nowym typie`, same(got, { ...was, kind, stack }), { got, was });
      if (from[0] === kind && (from[1] || "") === stack) check(`${name}: to samo = te same bajty`, (await partsOf(out))["xl/charts/chart1.xml"] === (await partsOf(src))["xl/charts/chart1.xml"], null);
      files.push([name, src, out]);
      const all = await change(out, { edit: { path: "xl/charts/chart1.xml", lang: "pl", title: "T", labels: true, legend: false, ...(kind === "pie" ? {} : { catTitle: "X", valTitle: "Y" }) } });
      const g = slim((await read(all))[0]);
      check(`${name}: potem tytuły, wartości i legenda`, g.title === "T" && !g.legend && g.series.every((s) => s[3]) && (kind === "pie" || (g.cat === "X" && g.val === "Y")), g);
      files.push([`${name} + opisy`, src, all]);
      const off = await change(all, { edit: { path: "xl/charts/chart1.xml", title: "", labels: false, legend: true, ...(kind === "pie" ? {} : { catTitle: "", valTitle: "" }) } });
      const h = slim((await read(off))[0]);
      check(`${name}: wyłączone znikają`, !h.title && h.legend && h.series.every((s) => !s[3]) && !h.cat && !h.val, h);
      files.push([`${name} - opisy`, src, off]);
    }
  }
  // ── 7 i 8: etykiety „za słupkiem”, puste i wyłączone elementy ──
  const PATH = "xl/charts/chart1.xml";
  const xmlOf = async (bytes) => (await partsOf(bytes))[PATH];
  const FLAGS = '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';
  const OUT = `<c:dLblPos val="outEnd"/>${FLAGS}`;
  for (const dir of ["col", "bar"]) {
    const point = `<c:dLbls><c:dLbl><c:idx val="1"/>${OUT}</c:dLbl><c:dLbl><c:idx val="2"/>${OUT.replace("outEnd", "ctr")}</c:dLbl>${OUT}</c:dLbls>`;
    const src = await one(F.space(F.plot(F.bars(dir, F.ser(0, "B", point) + F.ser(1, "C") + `<c:dLbls>${OUT}</c:dLbls>`, 1, 2) + F.axes(1, 2))));
    for (const kind of ["col", "bar"]) for (const stack of ["stacked", "percent"]) {
      const out = await change(src, { edit: { path: PATH, kind, stack } }), xml = await xmlOf(out);
      check(`outEnd, ${dir} → ${kind} ${stack}: znika z serii, grupy i punktu, reszta etykiet zostaje`, !xml.includes("outEnd") && xml.includes('<c:dLblPos val="ctr"/>') && xml.match(/<c:showVal val="1"/g).length === 4, xml);
      files.push([`outEnd ${dir} → ${kind} ${stack}`, src, out]);
      if (process.env.SAVE) fs.writeFileSync(`${process.env.SAVE}/outend-${dir}-${kind}-${stack}.xlsx`, out);
    }
    const flat = await change(src, { edit: { path: PATH, kind: dir === "col" ? "bar" : "col", stack: "" } });
    check(`outEnd, ${dir} obrócony bez skumulowania: zostaje`, (await xmlOf(flat)).match(/outEnd/g).length === 3);
  }
  const holed = (label) => F.space(F.plot(F.bars("col", F.ser(0, "B", label), 1, 2) + F.axes(1, 2).replace(/(<c:axPos[^>]*>)/g, "$1<c:title/>"))).replace("<c:chart>", "<c:chart><c:title/>");
  for (const [name, label] of [["pusty <c:dLbls/>", "<c:dLbls/>"], ["delete=0", '<c:dLbls><c:delete val="0"/></c:dLbls>'], ["delete=1", '<c:dLbls><c:delete val="1"/></c:dLbls>']]) for (const plain of [false, true]) {
    const src = await one(plain ? bare(holed(label)) : holed(label));
    const out = await change(src, { edit: { path: PATH, lang: "pl", title: "Tytuł", catTitle: "X", valTitle: "Y", labels: true } });
    const g = slim((await read(out))[0]);
    check(`${name}${plain ? " (bez przedrostków)" : ""} i puste <c:title/>: wszystko w środku elementów`, g.title === "Tytuł" && g.cat === "X" && g.val === "Y" && g.series[0][3] && !/<(?:c:)?title\/>|delete/.test((await xmlOf(out)).replace(/<c:delete val="0"\/>(?=<c:axPos)/g, "").replace(/<delete val="0"\/>(?=<axPos)/g, "")), await xmlOf(out));
    files.push([`${name}${plain ? " (bez przedrostków)" : ""}`, src, out]);
  }
  const turned = await one(F.space(F.plot(F.bars("bar", F.ser(0, "B"), 1, 2) + F.axes(1, 2).replace(/(<c:axPos[^>]*>)/g, '$1<c:title><c:tx><c:rich><a:bodyPr rot="-5400000" vert="horz"/><a:p><a:r><a:t>Oś</a:t></a:r></a:p></c:rich></c:tx></c:title>'))));
  for (const kind of ["scatter", "col", "line"]) {
    const xml = await xmlOf(await change(turned, { edit: { path: PATH, kind } }));
    check(`bar → ${kind}: tytuły osi bez stałego obrotu`, xml.match(/>Oś</g).length === 2 && !/rot=|vert=/.test(xml), xml);
  }

  // ── 10: wyłączone wartości, linia trendu, arkusz „#REF!” ──
  const TREND = '<c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>';
  const both1 = FLAGS.replace('showCatName val="0"', 'showCatName val="1"');
  const rows1 = await one(F.space(F.plot(F.bars("col", F.ser(0, "B", `<c:dLbls><c:dLbl><c:idx val="1"/>${both1}</c:dLbl><c:numFmt formatCode="0.0" sourceLinked="0"/>${both1}</c:dLbls>${TREND}`) + `<c:dLbls>${both1}</c:dLbls>`, 1, 2) + F.axes(1, 2))));
  const quiet = await change(rows1, { edit: { path: PATH, labels: false } }), loud = await change(quiet, { edit: { path: PATH, labels: true } });
  const qx = await xmlOf(quiet), was1 = await xmlOf(rows1);
  check("wartości wyłączone: zmienia się tylko showVal, kategorie i format zostają", qx === was1.replace(/showVal val="1"/g, 'showVal val="0"') && !slim((await read(quiet))[0]).series[0][3], qx);
  check("wartości włączone z powrotem: seria i jej punkty", slim((await read(loud))[0]).series[0][3] && (await xmlOf(loud)).match(/showVal val="1"/g).length === 2, await xmlOf(loud));
  files.push(["wartości wyłączone", rows1, quiet], ["wartości włączone", rows1, loud]);
  for (const [kind, stack = "", stays] of [["line", "", true], ["scatter", "", true], ["bar", "", true], ["pie", "", false]]) {
    const out = await change(rows1, { edit: { path: PATH, kind, stack } });
    check(`linia trendu, col → ${kind}: ${stays ? "zostaje" : "znika, bo koło jej nie ma"}`, (await xmlOf(out)).includes("<c:trendline>") === stays, await xmlOf(out));
    files.push([`linia trendu col → ${kind}`, rows1, out]);
    if (process.env.SAVE) fs.writeFileSync(`${process.env.SAVE}/trend-${kind}.xlsx`, out);
  }
  if (process.env.SAVE) fs.writeFileSync(`${process.env.SAVE}/trend-stacked.xlsx`, await change(rows1, { edit: { path: PATH, kind: "col", stack: "stacked" } }));
  const refZip = await JSZip.loadAsync(await change(await F.book(), { add: F.chart("col") }));
  await S.renameSheet(refZip, { from: "Dane", to: "#REF!" });
  await S.renameSheet(refZip, { from: "Drugi", to: "Inny" });
  const refSer = (await C.read(refZip, "#REF!"))[0].series[0];
  check("arkusz o nazwie „#REF!”: dane i pamięć wykresu zostają", refSer.val.f === "'#REF!'!$B$2:$B$5" && same(refSer.val.pts, [10, 20.5, -8, 12]) && !D.isLost(refSer.val.f, { name: () => null }), refSer);

  // więcej i mniej serii
  const [b2, c2] = F.chart("col").series;
  const third = { ...c2, val: { ...c2.val, f: "Drugi!$C$2:$C$5" } };
  const three = await change(await one(own.col), { edit: { path: "xl/charts/chart1.xml", series: [b2, c2, third] } });
  check("doszła trzecia seria, z drugiego arkusza", same((await read(three))[0].series.map((s) => s.val.f), ["Dane!$B$2:$B$5", "Dane!$C$2:$C$5", "Drugi!$C$2:$C$5"]), (await read(three))[0].series.map((s) => s.val.f));
  const alone = await change(three, { edit: { path: "xl/charts/chart1.xml", series: [{ ...third, name: null, cat: null }] } });
  const lone = (await read(alone))[0].series;
  check("została jedna seria, bez nazwy i etykiet", lone.length === 1 && !lone[0].name && !lone[0].cat && lone[0].val.f === "Drugi!$C$2:$C$5", lone);
  files.push(["trzy serie", await one(own.col), three], ["jedna seria", await one(own.col), alone]);
  const gone = await change(await one(own.col), { edit: { path: "xl/charts/chart9.xml", title: "x" } }).then(() => "", (e) => e.message);
  check("wykres, którego już nie ma: odmowa", gone === "chartGone", gone);

  // ── 5 i 6: nazwa i usunięcie arkusza ──
  // wykres na „Dane” z danych „Dane”, drugi na „Drugi” z danych „Dane”, a do tego przestawny
  let both = await change(await one(F.COMPLEX.pivot), { add: F.chart("line") });
  both = await change(both, { sheet: "Drugi", add: F.chart("col") });
  for (const name of ["Nowa nazwa", "Żółć", F.ODD, "d'Arc", "Koszt $1", "A$& $` $'x b", "2025"]) {
    const zip = await JSZip.loadAsync(both);
    await S.renameSheet(zip, { from: "Dane", to: name });
    const out = await pack(zip), p = await partsOf(out), q = S.quoteName(name);
    const a = (await read(out, name)).find((c) => c.kind === "line"), b = (await read(out, "Drugi"))[0];
    check(`„${name}”: wykres na tym arkuszu i na drugim czyta nową nazwę`, a.series[1].val.f === `${q}!$C$2:$C$5` && b.series[0].val.f === `${q}!$B$2:$B$5` && b.series[0].cat.f === `${q}!$A$2:$A$5` && same(b.series[0].val.pts, [10, 20.5, -8, 12]), [a.series[1].val.f, b.series[0].val]);
    check(`„${name}”: nazwa wraca z odwołania`, D.parseRef(b.series[0].val.f)?.[0].sheet === name, D.parseRef(b.series[0].val.f));
    const pivot = Object.values(p).find((v) => v.includes("pivotSource"));
    const said = /<c:name>\[plik\.xlsx\](.*)!Przestawna1<\/c:name>/.exec(pivot)?.[1].replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
    check(`„${name}”: źródło wykresu przestawnego`, said === name || said === q, said);
    files.push([`nazwa ${name}`, both, out]);
  }
  const zip = await JSZip.loadAsync(both);
  await S.deleteSheet(zip, { name: "Dane" });
  const left = await pack(zip), lost = (await read(left, "Drugi"))[0];
  check("po usunięciu arkusza wykres zostaje, z #REF! i pamięcią jak w Excelu", lost.series.every((s) => s.val.f === "#REF!" && same(s.val.pts, [1]) && s.name.f === "#REF!" && same(s.name.pts, ["#REF!"])), lost.series);
  const model = D.resolve(lost, { cell: () => { throw new Error("czyta komórki"); }, hidden: () => false, sheets: ["Drugi"] });
  check("wykres bez arkusza nie rysuje starych liczb", model.lost && !/NaN|undefined/.test(JSON.stringify(model.lost)), model);
  files.push(["usunięty arkusz", both, left]);
  // wykres na nazwie zdefiniowanej: w pliku wykresu nie ma nazwy arkusza, tylko nazwa → #REF! w skoroszycie
  const namedZip = await JSZip.loadAsync(await change(await F.book(), { sheet: "Drugi", add: F.chart("col") }));
  const cp = "xl/charts/chart1.xml", cx = await namedZip.file(cp).async("string"), wx = await namedZip.file("xl/workbook.xml").async("string");
  namedZip.file(cp, cx.replace(/Dane!\$B\$2:\$B\$5/g, "plik.xlsx!Kwoty"));
  namedZip.file("xl/workbook.xml", wx.replace("</sheets>", '</sheets><definedNames><definedName name="Kwoty">Dane!$B$2:$B$5</definedName></definedNames>'));
  await S.deleteSheet(namedZip, { name: "Dane" });
  const ref = /<definedName name="Kwoty">([^<]*)</.exec(await namedZip.file("xl/workbook.xml").async("string"))?.[1];
  const byName = (await C.read(namedZip, "Drugi"))[0];
  const nm = D.resolve({ ...byName, series: byName.series.slice(0, 1) }, { cell: () => null, size: () => null, hidden: () => false, name: (n) => (n === "Kwoty" ? ref : null) });
  check("nazwa zdefiniowana po usunięciu arkusza: „lost”, bez dawnych liczb", /#REF!/.test(ref) && byName.series[0].val.f === "plik.xlsx!Kwoty" && nm.lost === 1 && !nm.series.length, [ref, byName.series[0].val, nm]);

  const revived = await JSZip.loadAsync(left);
  await C.apply(revived, { sheet: "Drugi", edit: { path: (await C.read(revived, "Drugi"))[0].path, series: [third] } });
  const again = (await read(await pack(revived), "Drugi"))[0];
  check("wykres bez danych da się naprawić nowym zakresem", same(again.series.map((s) => s.val.f), ["Drugi!$C$2:$C$5"]), again.series);

  // ── walidator Office ──
  if (V.available()) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "swb-charts-"));
    const save = (b, i, k) => { const p = path.join(tmp, `${i}-${k}.xlsx`); fs.writeFileSync(p, b); return p; };
    const res = V.validate(files.flatMap(([, a, b], i) => [save(a, i, "przed"), save(b, i, "po")]));
    files.forEach(([name], i) => { const bad = res[2 * i + 1].error ? [res[2 * i + 1].error] : V.newErrors(res[2 * i], res[2 * i + 1]).map(V.short); check(`walidator Office: ${name}`, !bad.length, bad.slice(0, 5)); });
    fs.rmSync(tmp, { recursive: true });
  } else console.log("UWAGA: brak .NET, walidator Office pominięty");

  console.log(fails.length ? `\n✗ ${fails.length} z listy nie przeszło` : "\nok edycja wykresów i arkusze z wykresami");
  process.exit(fails.length ? 1 : 0);
})();
