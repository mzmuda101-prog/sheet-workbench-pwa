// charts-file-test.js — wykresy w pliku .xlsx (app/charts-file.js) bez przeglądarki.   node scripts/charts-file-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. arkusz z obrazkiem, wykresem, notatką VML, tabelą albo regułami dostaje drugi <drawing>, <drawing> w złym miejscu,
//    powtórzony rId albo cNvPr id (kolejność i typy sprawdza też walidator Office, gdy jest .NET),
// 2. zmienia się choć bajt w wykresie 3D, kombo, przestawnym albo chartEx, także po dodaniu i usunięciu innego obok,
// 3. któryś z typów wraca z pliku inny, niż był dodany; paczka JSZip i WasmZipProxy dają różne części,
// 4. usunięcie zabiera cudzy obiekt albo zostawia sieroty (części, relacje, typy); dodanie i usunięcie nie wraca do punktu wyjścia,
// 5. tytuł albo nazwa arkusza z &, <, ", ' psuje plik.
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

  // ── wstawiony wiersz i kolumna przesuwają dane i miejsce nowego wykresu ──
  const R = require("../app/row-ops.js");
  const JSZip = require("../lib/jszip.min.js");
  const moved = await JSZip.loadAsync(await edit(books["czysty"], { sheet: "Dane", add: F.chart("line") }));
  for (const axis of ["row", "col"]) check(`wstawienie (${axis}) przyjęte`, (await R.apply(moved, { sheet: "Dane", axis, kind: "ins", at: 1, count: 1 })).ok !== false);
  const m = (await C.read(moved, "Dane"))[0];
  check("po wstawieniu wiersza i kolumny wykres czyta te same dane", m.series[0].val.f === "Dane!$C$3:$C$6" && m.series[0].cat.f === "Dane!$B$3:$B$6" && m.at.r1 === 1 && m.at.c1 === 5, [m.series[0], m.at]);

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
