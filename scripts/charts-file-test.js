// charts-file-test.js — wykresy w pliku .xlsx (app/charts-file.js) bez przeglądarki.   node scripts/charts-file-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. arkusz z obrazkiem, wykresem, notatką VML, tabelą albo regułami dostaje drugi <drawing>, <drawing> w złym miejscu,
//    powtórzony rId albo cNvPr id (kolejność i typy sprawdza też walidator Office, gdy jest .NET),
// 2. zmienia się choć bajt w wykresie 3D, kombo, przestawnym albo chartEx, także po dodaniu i usunięciu innego obok,
// 3. któryś z typów wraca z pliku inny, niż był dodany; paczka JSZip i WasmZipProxy dają różne części,
// 4. usunięcie zabiera cudzy obiekt albo zostawia sieroty (części, relacje, typy); dodanie i usunięcie nie wraca do punktu wyjścia,
// 5. tytuł albo nazwa arkusza z &, <, ", ' psuje plik,
// 6. seria z samych #N/D albo pustych daje <c:val> z tekstem (schemat dopuszcza tylko liczby),
// 7. usunięcie kasuje część, z której korzysta coś innego (tło arkusza), także przy innej wielkości liter w ścieżce,
// 8. komentarz albo instrukcja XML po </worksheet> psuje arkusz; tytuł zostaje drugi raz poza wykresem (opis w rysunku),
// 9. po usunięciu jednej z dwóch ramek tego samego wykresu (ten sam rId) druga zostaje bez wykresu.
// Wyrocznia Excela (2026-12-29): <c:scatterStyle> marker, line i lineMarker dają ten sam wykres z liniami i punktami, decyduje wygląd serii.
const fs = require("fs");
const os = require("os");
const path = require("path");
const JSZip = require("../lib/jszip.min.js");
global.FormulaEngine = require("../app/formula-engine.js");
const C = require("../app/charts-file.js");
const wasm = require("../app/xlsx-wasm.js");
const V = require("./ooxml-validate.js");
const F = require("./charts-fixtures.js");

const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got : JSON.stringify(got)}`}`); };
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const partsOf = async (bytes) => {
  const zip = await JSZip.loadAsync(bytes);
  const out = {};
  for (const p of Object.keys(zip.files)) if (!zip.files[p].dir) out[p] = (await zip.file(p).async("nodebuffer")).toString("latin1");
  return out;
};
const pack = (zip) => zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
const edit = async (bytes, change) => { const zip = await JSZip.loadAsync(bytes); await C.apply(zip, change); return pack(zip); };
const read = async (bytes, sheet = "Dane") => C.read(await JSZip.loadAsync(bytes), sheet);

// niezmienniki paczki po każdej zmianie
function broken(parts) {
  const bad = [];
  const dir = (p) => p.slice(0, p.lastIndexOf("/"));
  const abs = (base, t) => { const s = t.startsWith("/") ? [] : base.split("/").filter(Boolean); t.replace(/^\//, "").split("/").forEach((x) => (x === ".." ? s.pop() : s.push(x))); return s.join("/"); };
  const used = new Set();
  for (const [p, xml] of Object.entries(parts)) {
    if (/^xl\/worksheets\/[^/]+\.xml$/.test(p) && (xml.match(/<(?:\w+:)?drawing\b/g) || []).length > 1) bad.push(`${p}: dwa <drawing>`);
    if (/^xl\/drawings\/drawing\d*\.xml$/i.test(p)) {
      const ids = [...xml.matchAll(/<(?:\w+:)?cNvPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1]);
      if (new Set(ids).size !== ids.length) bad.push(`${p}: powtórzone cNvPr ${ids}`);
    }
    if (p.endsWith(".rels")) {
      const src = p.replace("_rels/", "").replace(/\.rels$/, "");
      const ids = [...xml.matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]);
      if (new Set(ids).size !== ids.length) bad.push(`${p}: powtórzone rId ${ids}`);
      if (src && !(src in parts)) bad.push(`${p}: relacje bez części`);
      for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
        if (/TargetMode="External"/.test(m[0])) continue;
        const t = abs(dir(src), /Target="([^"]+)"/.exec(m[0])[1]);
        used.add(t);
        if (!(t in parts)) bad.push(`${p}: cel ${t} nie istnieje`);
      }
      if (/drawings|worksheets/.test(src)) for (const m of parts[src].matchAll(/\br:(?:id|embed)="([^"]+)"/g)) if (!ids.includes(m[1])) bad.push(`${src}: brak relacji ${m[1]}`);
    }
  }
  const ct = [...parts["[Content_Types].xml"].matchAll(/PartName="\/([^"]+)"/g)].map((m) => m[1]);
  if (new Set(ct).size !== ct.length) bad.push("powtórzone typy części");
  ct.forEach((p) => { if (!(p in parts)) bad.push(`typ bez części: ${p}`); });
  Object.keys(parts).forEach((p) => { if (/^xl\/(charts|drawings)\/[^/]+\.xml$/.test(p) && (!used.has(p) || !ct.includes(p))) bad.push(`sierota: ${p}`); });
  return bad;
}
// <drawing> stoi po wszystkim, co schemat każe przed nim, i przed resztą
const ORDER = ["sheetData", "mergeCells", "conditionalFormatting", "dataValidations", "hyperlinks", "pageMargins", "pageSetup", "headerFooter", "drawing", "legacyDrawing", "picture", "tableParts", "extLst"];
const order = (xml) => { const at = ORDER.map((n) => xml.search(new RegExp(`<(?:\\w+:)?${n}\\b`))).filter((i) => i >= 0); return at.every((v, i) => !i || v > at[i - 1]); };

(async () => {
  await wasm.initWasm();
  const files = []; // do walidatora Office: [nazwa, przed, po]
  const books = await F.books();

  // ── 1 i 4: każdy rodzaj arkusza × dodanie i usunięcie ──
  for (const [name, bytes] of Object.entries(books)) {
    if (name === "dziwna nazwa arkusza") continue; // niżej
    const before = await partsOf(bytes);
    const had = (await read(bytes)).length;
    const added = await edit(bytes, { sheet: "Dane", add: F.chart("col") });
    const after = await partsOf(added);
    const sheet = after["xl/worksheets/sheet1.xml"];
    check(`${name}: po dodaniu paczka jest spójna`, !broken(after).length, broken(after));
    check(`${name}: jeden <drawing> we właściwym miejscu`, (sheet.match(/<(?:\w+:)?drawing\b/g) || []).length === 1 && order(sheet), sheet.slice(sheet.indexOf("</")));
    const list = await read(added);
    check(`${name}: stare obiekty zostają, nowy jest ostatni`, list.length === had + 1 && list[had].kind === "col", list.map((c) => c.kind || c.other));
    const changed = Object.keys(before).filter((p) => before[p] !== after[p]);
    const allowed = /^(\[Content_Types\]\.xml|xl\/worksheets\/sheet1\.xml|xl\/worksheets\/_rels\/sheet1\.xml\.rels|xl\/drawings\/(_rels\/)?drawing1\.xml(\.rels)?)$/;
    check(`${name}: zmienia się tylko to, co musi`, changed.every((p) => allowed.test(p)), changed);
    const old = before["xl/drawings/drawing1.xml"];
    if (old) check(`${name}: dawne obiekty rysunku co do znaku`, after["xl/drawings/drawing1.xml"].startsWith(old.replace(/<\/(\w+:)?wsDr>\s*$/, "").replace(/\s*\/>\s*$/, "")), after["xl/drawings/drawing1.xml"].slice(0, 300));
    const back = await partsOf(await edit(added, { sheet: "Dane", remove: { path: list[had].path } }));
    const norm = (x) => x.replace(/ xmlns:r="[^"]*"/, "");
    const diff = [...new Set([...Object.keys(before), ...Object.keys(back)])].filter((p) => norm(before[p] || "") !== norm(back[p] || ""));
    check(`${name}: dodanie i usunięcie wraca do punktu wyjścia`, name === "pusty rysunek" ? !broken(back).length : !diff.length, diff);
    files.push([name, bytes, added]);

    // ta sama zmiana przez WasmZipProxy
    const proxy = await wasm.createWasmZipProxy(bytes);
    await C.apply(proxy, { sheet: "Dane", add: F.chart("col") });
    const viaWasm = await partsOf(await proxy.commit());
    await proxy.close();
    check(`${name}: WasmZipProxy i JSZip dają te same części`, same(Object.keys(viaWasm).sort(), Object.keys(after).sort()) && Object.keys(after).every((p) => after[p] === viaWasm[p]), Object.keys(after).filter((p) => after[p] !== viaWasm[p]));
  }

  // ── 2: złożone wykresy z Excela ──
  const complex = await partsOf(books["złożone wykresy"]);
  const others = (await read(books["złożone wykresy"]));
  check("3D, kombo, przestawny i chartEx rozpoznane jako nieruszane", same(others.map((c) => c.other || c.kind), ["3d", "combo", "pivot", "area", "chartEx"]), others.map((c) => c.other || c.kind));
  check("nieruszanych nie da się usunąć", others.every((c) => !c.canDelete), others.map((c) => c.canDelete));
  let bytes = books["złożone wykresy"];
  for (const kind of ["col", "pie", "scatter"]) bytes = await edit(bytes, { sheet: "Dane", add: F.chart(kind) });
  bytes = await edit(bytes, { sheet: "Dane", remove: { path: (await read(bytes))[6].path } });
  const mixed = await partsOf(bytes);
  check("złożone wykresy co do bajtu po trzech dodaniach i usunięciu", Object.keys(complex).filter((p) => /charts\//.test(p)).every((p) => complex[p] === mixed[p]) && !broken(mixed).length, broken(mixed));
  check("usunięty jest dokładnie wskazany", same((await read(bytes)).map((c) => c.other || c.kind), ["3d", "combo", "pivot", "area", "chartEx", "col", "scatter"]), (await read(bytes)).map((c) => c.other || c.kind));
  for (const p of [others[1].path, "xl/charts/nie-ma.xml"]) {
    const err = await edit(bytes, { sheet: "Dane", remove: { path: p } }).then(() => null, (e) => e.message);
    check(`usunięcie „${p}” odrzucone`, err === "chartGone", err);
  }

  // ── 3 i 5: typy tam i z powrotem ──
  let all = books["czysty"];
  const kinds = ["col", "bar", "line", "pie", "scatter", ["col", "stacked"], ["bar", "stacked"]];
  for (const k of kinds) all = await edit(all, { sheet: "Dane", add: F.chart(...[].concat(k)) });
  const got = await read(all);
  kinds.forEach((k, i) => {
    const want = F.chart(...[].concat(k));
    const g = got[i];
    const slim = (/** @type {any} */ c) => ({ kind: c.kind, stack: c.stack, title: c.title && c.title.text, legend: c.legend, series: c.series.map((s) => ({ name: s.name && s.name.f, cat: s.cat && s.cat.f, val: s.val.f, pts: s.val.pts, cats: s.cat && s.cat.pts, line: s.line })) });
    check(`typ ${[].concat(k).join(" ")}: wraca taki sam`, same(slim(g), slim(want)), { g: slim(g), want: slim(want) });
  });
  check("siedem wykresów nie nachodzi na siebie", got.every((c, i) => !i || c.at.r1 > got[i - 1].at.r2), got.map((c) => c.at));
  check("siedem wykresów: paczka spójna", !broken(await partsOf(all)).length, broken(await partsOf(all)));
  files.push(["wszystkie typy", books["czysty"], all]);
  const odd = "Zysk & \"strata\" <2026> 'a'";
  const named = await edit(books["dziwna nazwa arkusza"], { sheet: F.ODD, add: { ...F.chart("line", "", F.ODD), title: { text: odd } } });
  const n = (await read(named, F.ODD))[0];
  check("tytuł i nazwa arkusza ze znakami specjalnymi", n.title.text === odd && n.series[0].val.f === F.chart("line", "", F.ODD).series[0].val.f && !broken(await partsOf(named)).length, n);
  files.push(["znaki specjalne", books["dziwna nazwa arkusza"], named]);
  check("drugi arkusz: wykres tylko na swoim", (await read(await edit(books["czysty"], { sheet: "Drugi", add: F.chart("col") }), "Dane")).length === 0);
  const none = await edit(all, { sheet: "Nie ma", add: F.chart("col") }).then(() => null, (e) => e.message);
  check("nieistniejący arkusz odrzucony", !!none, none);

  // ── 6: serie bez liczb ──
  for (const pts of [["#N/A", "#N/A"], [null, null], ["#N/A", null], [NaN, Infinity]]) {
    let zipped = books["czysty"];
    for (const kind of ["col", "bar", "line", "pie", "scatter"]) {
      const c = F.chart(kind);
      const empty = { f: "Dane!$C$2:$C$3", pts };
      zipped = await edit(zipped, { sheet: "Dane", add: { ...c, series: [c.series[0], { ...c.series[0], name: null, cat: kind === "scatter" ? empty : c.series[0].cat, val: empty }] } });
    }
    const p = await partsOf(zipped), xml = Object.keys(p).filter((k) => /charts\/chart/.test(k)).map((k) => p[k]).join("");
    const label = JSON.stringify(pts.map(String));
    check(`seria ${label}: wartości zawsze jako liczby`, xml.match(/<c:(?:val|yVal)>/g).length === 10 && xml.match(/<c:(?:val|yVal)><c:numRef>/g).length === 10 && !/NaN|Infinity/.test(xml), xml.match(/<c:(?:val|yVal)>.{0,80}/g));
    files.push([`seria ${label}`, books["czysty"], zipped]);
  }

  // ── 7: część używana także gdzie indziej ──
  const shared = await F.sharedImage();
  for (const [how, bytes] of Object.entries(shared)) for (const via of ["JSZip", "WASM"]) {
    let out;
    const target = (await read(bytes))[0].path;
    if (via === "JSZip") out = await edit(bytes, { sheet: "Dane", remove: { path: target } });
    else { const proxy = await wasm.createWasmZipProxy(bytes); await C.apply(proxy, { sheet: "Dane", remove: { path: target } }); out = await proxy.commit(); await proxy.close(); }
    const left = await partsOf(out);
    check(`usunięcie, ${how} (${via}): obrazek zostaje, wykres znika`, Object.keys(left).some((p) => /^xl\/media\/image1\.png$/i.test(p)) && !Object.keys(left).some((p) => /xl\/charts\//.test(p)) && !(how.includes("litery") ? [] : broken(left)).length, [Object.keys(left), broken(left)]);
    if (!how.includes("litery")) files.push([`usunięcie, ${how} (${via})`, bytes, out]);
  }
  const lone = await partsOf(await edit(await F.ownImage(), { sheet: "Dane", remove: { path: "xl/charts/chart1.xml" } }));
  check("obrazek używany tylko przez wykres znika razem z nim", !Object.keys(lone).some((p) => /media|charts/.test(p)) && !broken(lone).length, [Object.keys(lone), broken(lone)]);

  // ── usuwanie przez WasmZipProxy ──
  for (const name of ["czysty", "wykres, obrazek, notatka i tabela", "złożone wykresy"]) {
    const with1 = await edit(books[name], { sheet: "Dane", add: F.chart("line") });
    const target = (await read(with1)).at(-1).path;
    const viaZip = await partsOf(await edit(with1, { sheet: "Dane", remove: { path: target } }));
    const proxy = await wasm.createWasmZipProxy(with1);
    await C.apply(proxy, { sheet: "Dane", remove: { path: target } });
    const viaWasm = await partsOf(await proxy.commit());
    await proxy.close();
    check(`${name}: usunięcie przez WasmZipProxy i JSZip daje te same części`, same(Object.keys(viaWasm).sort(), Object.keys(viaZip).sort()) && Object.keys(viaZip).every((p) => viaZip[p] === viaWasm[p]) && !broken(viaWasm).length, broken(viaWasm));
  }

  // ── 8: koniec arkusza i opis w rysunku ──
  for (const tail of ["<!-- exported -->", "\n<?koniec arkusza?>\n<!-- a --><!-- b -->\n"]) {
    const zip = await JSZip.loadAsync(books["czysty"]);
    zip.file("xl/worksheets/sheet1.xml", `${await zip.file("xl/worksheets/sheet1.xml").async("string")}${tail}`);
    const odd = await pack(zip);
    const out = await edit(odd, { sheet: "Dane", add: F.chart("col") });
    const p = await partsOf(out), xml = p["xl/worksheets/sheet1.xml"];
    check(`po </worksheet> stoi „${tail.trim().slice(0, 20)}”: <drawing> w arkuszu`, /<drawing [^>]*\/><\/worksheet>/.test(xml) && xml.endsWith(tail) && !broken(p).length, xml.slice(-200));
    files.push([`dopisek ${tail.trim().slice(0, 12)}`, odd, out]);
  }
  const cutOff = await JSZip.loadAsync(books["czysty"]);
  cutOff.file("xl/worksheets/sheet1.xml", (await cutOff.file("xl/worksheets/sheet1.xml").async("string")).replace("</worksheet>", ""));
  check("arkusz bez zakończenia: odmowa zamiast zapisu w złe miejsce", !!(await C.apply(cutOff, { sheet: "Dane", add: F.chart("col") }).then(() => null, (e) => e.message)));
  const titled = await partsOf(await edit(books["czysty"], { sheet: "Dane", add: { ...F.chart("col"), title: { text: "Wyniki Jan Kowalski" } } }));
  check("tytuł stoi tylko w części wykresu", same(Object.keys(titled).filter((p) => titled[p].includes("Kowalski")), ["xl/charts/chart1.xml"]), Object.keys(titled).filter((p) => titled[p].includes("Kowalski")));

  // ── 9: dwie ramki, jeden wykres ──
  const twins = await F.book({ tail: '<drawing r:id="rId1"/>', charts: [F.COLUMN], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1) + F.frame("xdr:", 3, "rId1", 20)) });
  const removeOne = { sheet: "Dane", remove: { path: "xl/charts/chart1.xml" } };
  for (const via of ["JSZip", "WASM"]) {
    let one;
    if (via === "JSZip") one = await edit(twins, removeOne);
    else { const proxy = await wasm.createWasmZipProxy(twins); await C.apply(proxy, removeOne); one = await proxy.commit(); await proxy.close(); }
    const p = await partsOf(one), list = await read(one);
    check(`dwie ramki tego samego wykresu (${via}): druga dalej go pokazuje`, list.length === 1 && list[0].kind === "col" && list[0].at.r1 === 20 && !broken(p).length, [list, broken(p)]);
    files.push([`dwie ramki (${via})`, twins, one]);
    const zero = await partsOf(await edit(one, removeOne));
    check(`dwie ramki tego samego wykresu (${via}): po drugiej nie zostaje nic`, !Object.keys(zero).some((k) => /charts|drawings/.test(k)) && !broken(zero).length, [Object.keys(zero), broken(zero)]);
  }

  // ── odczyt: brak <c:ptCount>, brak części ──
  const noCount = C._describe(F.space(F.plot(F.bars("col", F.ser(0, "B").replace("$B$5</c:f>", "$B$5</c:f><c:numCache><c:pt idx=\"0\"><c:v>4</c:v></c:pt><c:pt idx=\"2\"><c:v>6</c:v></c:pt></c:numCache>"), 1, 2) + F.axes(1, 2))));
  check("pamięć wykresu bez ptCount: punkty zostają", same(noCount.series[0].val.pts, [4, null, 6]), noCount.series[0].val);
  const lost = await JSZip.loadAsync(books["wykres, obrazek, notatka i tabela"]);
  lost.remove("xl/charts/chart1.xml");
  check("brak części wykresu: „inny rodzaj”, nie „nowy rodzaj z Excela”", (await C.read(lost, "Dane"))[0].other === "unknown", await C.read(lost, "Dane"));

  // ── wstawiony wiersz i kolumna przesuwają dane i miejsce nowego wykresu ──
  const R = require("../app/row-ops.js");
  const moved = await JSZip.loadAsync(await edit(books["czysty"], { sheet: "Dane", add: F.chart("line") }));
  for (const axis of ["row", "col"]) check(`wstawienie (${axis}) przyjęte`, (await R.apply(moved, { sheet: "Dane", axis, kind: "ins", at: 1, count: 1 })).ok !== false);
  const m = (await C.read(moved, "Dane"))[0];
  check("po wstawieniu wiersza i kolumny wykres czyta te same dane", m.series[0].val.f === "Dane!$C$3:$C$6" && m.series[0].cat.f === "Dane!$B$3:$B$6" && m.at.r1 === 1 && m.at.c1 === 5, [m.series[0], m.at]);

  const c0 = F.chart("line"), cut = await JSZip.loadAsync(await edit(books["czysty"], { sheet: "Dane", add: { ...c0, series: [{ ...c0.series[0], cat: null, val: { f: "(Dane!$B$2,Dane!$B$4:$B$5)", pts: [10, -8, 12] } }] } }));
  await R.apply(cut, { sheet: "Dane", axis: "row", kind: "ins", at: 3, count: 1 });
  check("zakres z kawałków przesuwa się po wstawieniu wiersza", (await C.read(cut, "Dane"))[0].series[0].val.f === "(Dane!$B$2,Dane!$B$5:$B$6)", (await C.read(cut, "Dane"))[0].series[0].val.f);

  // ── walidator Office ──
  if (V.available()) {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "swb-charts-"));
    const save = (x, i, k) => { const p = path.join(tmp, `${i}-${k}.xlsx`); fs.writeFileSync(p, x); return p; };
    const res = V.validate(files.flatMap(([, a, b], i) => [save(a, i, "przed"), save(b, i, "po")]));
    files.forEach(([name], i) => { const bad = res[2 * i + 1].error ? [res[2 * i + 1].error] : V.newErrors(res[2 * i], res[2 * i + 1]).map(V.short); check(`walidator Office: ${name}`, !bad.length, bad.slice(0, 5)); });
    fs.rmSync(tmp, { recursive: true });
  } else console.log("UWAGA: brak .NET, walidator Office pominięty");

  console.log(fails.length ? `\n✗ ${fails.length} z listy nie przeszło` : "\nok wykresy w pliku");
  process.exit(fails.length ? 1 : 0);
})();
