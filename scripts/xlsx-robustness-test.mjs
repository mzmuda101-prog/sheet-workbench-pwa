// xlsx-robustness-test.mjs — odczyt trudnych, uszkodzonych i złośliwych plików .xlsx. Szybki test Node, bez przeglądarki.
// Każdy plik idzie dwiema drogami: Rust/WASM i zapasową (JSZip + SheetJS), przez prawdziwe readWorkbookFile z ui-controls.js.
// Wymaganie: albo dobre dane, albo „uszkodzony”. Nigdy cicha utrata tekstów, zawieszenie ani zepsuty czytnik dla następnego pliku.
// Przypadki pkg-* i val-* wg pomysłów ze Spreadsheet-Accuracy-Suite (MIT, © 2026 Sebastian Whincop); pliki składamy tutaj.
import fs from "node:fs";
import vm from "node:vm";
import zlib from "node:zlib";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");
const WASM = require("../app/xlsx-wasm.js");

// ── minimalny zapis ZIP: pozwala kłamać o sumie i rozmiarze, czego biblioteki nie robią ──
function zip(parts) {
  const body = [], dir = [];
  let off = 0;
  for (const { name, data, crc, size, raw } of parts) {
    const buf = Buffer.from(data), z = raw || zlib.deflateRawSync(buf, { level: 9 }), n = Buffer.from(name);
    const sizes = [(crc ?? zlib.crc32(buf)) >>> 0, z.length, (size ?? buf.length) >>> 0];
    const h = Buffer.alloc(30), c = Buffer.alloc(46);
    h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(8, 8); h.writeUInt16LE(n.length, 26);
    c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(8, 10); c.writeUInt16LE(n.length, 28); c.writeUInt32LE(off, 42);
    sizes.forEach((v, i) => { h.writeUInt32LE(v, 14 + i * 4); c.writeUInt32LE(v, 16 + i * 4); });
    body.push(h, n, z); dir.push(c, n);
    off += 30 + n.length + z.length;
  }
  const cd = Buffer.concat(dir), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(parts.length, 8); end.writeUInt16LE(parts.length, 10); end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(off, 16);
  return new Uint8Array(Buffer.concat([...body, cd, end]));
}

const M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", P = "http://schemas.openxmlformats.org/package/2006";
const CELLS = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>5</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" s="1"><v>1.5</v></c></row>';
const sheetXml = (rows) => `<worksheet xmlns="${M}"><sheetData>${rows}</sheetData></worksheet>`;
const SST = `<sst xmlns="${M}"><si><t>Jan</t></si><si><t>Ola</t></si></sst>`;
const STYLES = `<styleSheet xmlns="${M}"><numFmts count="1"><numFmt numFmtId="170" formatCode="0.000"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>`;
/** @param {{ sheet?: string, sst?: string | null, sstPath?: string, sstTarget?: string, styles?: string, stylesPath?: string, name?: string, extra?: object[], tweak?: Record<string, object> }} [o] */
function book({ sheet = sheetXml(CELLS), sst = SST, sstPath = "xl/sharedStrings.xml", sstTarget = "sharedStrings.xml", styles = STYLES, stylesPath = "xl/styles.xml", name = "S", extra = [], tweak = {} } = {}) {
  const S = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const parts = [
    ["[Content_Types].xml", `<Types xmlns="${P}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${S}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${S}.worksheet+xml"/><Override PartName="/${stylesPath}" ContentType="${S}.styles+xml"/><Override PartName="/${sstPath}" ContentType="${S}.sharedStrings+xml"/></Types>`],
    ["_rels/.rels", `<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ["xl/workbook.xml", `<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ["xl/_rels/workbook.xml.rels", `<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="/${stylesPath}"/><Relationship Id="rId3" Type="${R}/sharedStrings" Target="${sstTarget}"/></Relationships>`],
    ["xl/worksheets/sheet1.xml", sheet], [stylesPath, styles],
    ...(sst === null ? [] : [[sstPath, sst]]),
  ].map(([n, data]) => ({ name: n, data, ...(tweak[n] || {}) }));
  return zip([...parts, ...extra]);
}

// ── readWorkbookFile wycięte z aplikacji (nie ma eksportu), z atrapą DOMParser ──
const cut = (file, from, to) => {
  const src = fs.readFileSync(new URL(`../app/${file}`, import.meta.url), "utf8"), a = src.indexOf(from), b = src.indexOf(to, a);
  if (a < 0 || b < 0) throw new Error(`nie znaleziono „${from}” w ${file}`);
  return src.slice(a, b);
};
class DOMParserStub {
  parseFromString(xml) {
    return { getElementsByTagNameNS: (_n, tag) => [...xml.matchAll(new RegExp(`<(?:[\\w-]+:)?${tag}\\b([^>]*?)/?>`, "g"))].map((m) => {
      const at = new Map([...m[1].matchAll(/([\w:.-]+)="([^"]*)"/g)].map((x) => [x[1], x[2]]));
      return { getAttribute: (k) => at.get(k) ?? null, getAttributeNS: (_x, k) => at.get(k) ?? [...at].find(([n]) => n.endsWith(`:${k}`))?.[1] ?? null };
    }) };
  }
}
const ctx = vm.createContext({ XLSX, JSZip, DOMParser: DOMParserStub, console, Uint8Array, Error, Object });
vm.runInContext(`globalThis.OOXML_REL_NS = "${R}";${cut("xlsx-patch.js", "async function resolveSheetPaths", "// Wycina <sheetData>")}${cut("ui-controls.js", '/** @param {"notExcel" | "damaged"} kind', "async function handleFile(")};globalThis.read = readWorkbookFile;`, ctx);

const fails = [];
let done = 0;
const ok = (name, good, detail = "") => { done += 1; if (!good) { fails.push(name); console.log(`✗ ${name}${detail ? `: ${String(detail).slice(0, 200)}` : ""}`); } };
async function read(bytes) {
  const t0 = performance.now();
  let out;
  try { const { wb } = await ctx.read(bytes, "plik.xlsx", false); out = { wb }; } catch (e) { out = { err: e.swbLoad || `WYJĄTEK ${e.message}` }; }
  const ms = performance.now() - t0;
  if (ms > 8000) ok("czas odczytu", false, `${ms.toFixed(0)} ms`);
  return out;
}
const values = (r, refs = ["A1", "B1", "A2", "B2"], sheet = "S") => (r.err ? r.err : refs.map((x) => r.wb.Sheets[sheet]?.[x]?.v ?? "").join("|"));

await WASM.initWasm();
const FULL = "Jan|5|Ola|1.5";
for (const way of ["wasm", "zapas"]) {
  ctx.SWB_XLSX_WASM = way === "wasm" ? WASM : undefined;
  const is = async (name, bytes, want, refs, sheet) => { const got = values(await read(bytes), refs, sheet); ok(`${way}: ${name}`, [want].flat().includes(got), got); };
  await is("zwykły plik", book(), FULL);

  // części pod innymi nazwami (inne programy tak zapisują)
  await is("teksty pod inną ścieżką względną", book({ sstPath: "xl/teksty/a.xml", sstTarget: "teksty/a.xml" }), FULL);
  await is("teksty pod ścieżką bezwzględną", book({ sstPath: "dane/a.xml", sstTarget: "/dane/a.xml" }), FULL);
  await is("teksty przez ../", book({ sstPath: "dane/a.xml", sstTarget: "../dane/a.xml" }), FULL);
  const elsewhere = await read(book({ stylesPath: "xl/wyglad.xml" }));
  ok(`${way}: style pod inną nazwą`, elsewhere.wb?.Sheets.S.B2.z === "0.000", elsewhere.err || elsewhere.wb?.Sheets.S.B2.z);

  // uszkodzenia
  const cutXml = (x) => x.slice(0, Math.floor(x.length * 0.6));
  await is("zła suma arkusza", book({ tweak: { "xl/worksheets/sheet1.xml": { crc: 1 } } }), "damaged");
  await is("zepsuta kompresja", book({ tweak: { "xl/worksheets/sheet1.xml": { raw: Buffer.from([0xff, 0xff, 0xff, 0xff, 0xff]) } } }), "damaged");
  await is("ucięty plik", book().slice(0, 900), "damaged");
  if (way === "wasm") {
    await is("brak wskazanej tabeli tekstów", book({ sst: null }), "damaged");
    await is("ucięty arkusz", book({ sheet: cutXml(sheetXml(CELLS)) }), "damaged");
    await is("ucięte teksty", book({ sst: cutXml(SST) }), "damaged");
    await is("ucięte style", book({ styles: cutXml(STYLES) }), "damaged");
    await is("bomba zip 200 MB w pliku 200 KB", book({ sheet: sheetXml(CELLS + " ".repeat(2e8)) }), "damaged");
    await is("tekst z zapisem wymowy (furigana)", book({ sheet: sheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></is></c></row>') }), "東京", ["A1"]);
  }

  // złośliwe wartości
  await is("kłamstwo o rozmiarze 4 GB", book({ tweak: { "xl/worksheets/sheet1.xml": { size: 0xfffffff0 } } }), [FULL, "damaged"]);
  await is("kłamstwo o rozmiarze 1 B", book({ tweak: { "xl/worksheets/sheet1.xml": { size: 1 } } }), [FULL, "damaged"]);
  await is("część ../../ spoza paczki", book({ extra: [{ name: "../../../etc/passwd", data: "x" }, { name: "__proto__", data: "x" }, { name: "__proto__/toString", data: "x" }] }), FULL);
  for (const name of ["__proto__", "constructor", "toString", "hasOwnProperty"]) {
    const r = await read(book({ name }));
    const ws = r.wb && Object.hasOwn(r.wb.Sheets, name) ? r.wb.Sheets[name] : null;
    // znane ograniczenie: arkusz „__proto__” jest pusty (skoroszyt to zwykły obiekt), ale plik przy zapisie zostaje cały
    if (name !== "__proto__") ok(`${way}: arkusz „${name}”`, r.err === "damaged" || (ws && ws.A1?.v === "Jan"), r.err || "brak danych arkusza");
    ok(`${way}: arkusz „${name}” nie psuje obiektów strony`, !("A1" in {}) && {}.toString() === "[object Object]");
  }
  const odd = (ref) => sheetXml(`${CELLS}<row r="3"><c r="${ref}"><v>7</v></c></row>`);
  for (const ref of ["XFE1", "A1048577", "A99999999999999999999", "ZZZZZZZZZZZZ1", "", "A0", "1A", "A-5", "__proto__"]) await is(`adres komórki „${ref}”`, book({ sheet: odd(ref) }), [FULL, "damaged"]);
  await is("wiersz 99999999999", book({ sheet: sheetXml(`${CELLS}<row r="99999999999"><c><v>7</v></c></row>`) }), [FULL, "damaged"]);
  await is("numer tekstu spoza tabeli", book({ sheet: sheetXml(CELLS.replace("<v>1</v>", "<v>999999999999</v>")) }), ["Jan|5||1.5", "damaged"]);
  await is("numer stylu spoza tabeli", book({ sheet: sheetXml(CELLS.replace('s="1"', 's="4294967295"')) }), [FULL, "damaged"]);
  await is("bomba encji XML", book({ sst: `<!DOCTYPE x [<!ENTITY a "aaaaaaaaaa">${"bcdefghi".split("").map((c, i) => `<!ENTITY ${c} "${`&${"abcdefgh"[i]};`.repeat(10)}">`).join("")}]>${SST}` }), [FULL, "damaged"]);
  await is("zagnieżdżenie 100 000 znaczników", book({ sheet: sheetXml(CELLS + "<x>".repeat(1e5) + "</x>".repeat(1e5)) }), [FULL, "damaged"]);

  // przypadkowe zmiany bajtów, zawsze te same (powtarzalny generator)
  let seed = Number(process.env.SEED || 12345);
  const rnd = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed % n; };
  const good = book();
  for (let i = 0; i < 300; i++) {
    const b = good.slice(0, i % 5 === 0 ? 1 + rnd(good.length) : good.length);
    for (let k = 0; k <= i % 4; k++) b[rnd(b.length)] = rnd(256);
    const r = await read(b);
    if (r.err && !/^(damaged|notExcel)$/.test(r.err)) ok(`${way}: przypadkowe zmiany nr ${i}`, false, r.err);
  }
  await is("czytnik po tym wszystkim dalej działa", book(), FULL);
}

console.log(fails.length ? `✗ odporność odczytu: ${fails.length} niezgodności` : `✅ odporność odczytu: ${done} sprawdzeń, dwie drogi`);
process.exit(fails.length ? 1 : 0);
