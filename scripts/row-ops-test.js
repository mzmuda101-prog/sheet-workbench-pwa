// row-ops-test.js — wstawianie i usuwanie wierszy/kolumn w środku arkusza (app/row-ops.js).
//   node scripts/row-ops-test.js            (wymaga .venv z openpyxl do zrzutów)
//   EXCEL_DIR=/private/tmp/swb-excel-check node scripts/row-ops-test.js   (+ kopie dla excel-real-check)
//
// WYROCZNIA EXCELA (Mac, PL, 16.x, 2026-12-11): scripts/row-ops-oracle/
//   fixture.xlsx — plik testowy (gen_fixture.py + formuły wspólne dopisane przez Excela „wypełnij w dół”),
//   excel/<operacja>.txt — zrzut (scripts/py/rowops_dump.py) pliku, który prawdziwy Excel zapisał po tej
//   samej operacji (excel-ops.sh: insert into range / delete range na całych wierszach/kolumnach).
// Tu ta sama operacja idzie przez row-ops.js, a zrzut wyniku musi być identyczny z zrzutem Excela:
// komórki i formuły, scalenia, formatowanie warunkowe (z podziałem reguł), listy wyboru (też x14),
// tabela, autofiltr, nazwy, obszar wydruku, hiperłącza, notatki, wysokości/ukrycia, szerokości,
// zablokowane okienka, wymiar arkusza. Plus: bez NOWYCH błędów schematu (Open XML SDK).
//
// Odmowy jak w Excelu: rozcięcie formuły tablicowej (ins-r14, del-r14), wiersz z nagłówkiem tabeli
// (del-r1, del-r1x13). Celowo INACZEJ niż Excel: usunięcie wszystkich wierszy danych tabeli
// (del-r2x12) — Excel zostawia jeden wiersz arkusza i czyści w nim tylko tabelę; u nas odmowa.
// Filtr (punkt 3 planu): Excel sterowany skryptem odmawia KAŻDEGO usuwania wierszy przy włączonym
// filtrze, wstawia normalnie (nowy wiersz widoczny) — decyzja dla interfejsu, nie dla rdzenia.

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");
const JSZip = require(path.join(__dirname, "..", "lib", "jszip.min.js"));
global.FormulaEngine = require("../app/formula-engine.js");
global.swbSheetOps = require("../app/sheet-ops.js");
const R = require("../app/row-ops.js");
let ooxml = null;
try { ooxml = require("./ooxml-validate"); } catch { ooxml = null; }
const PY = path.join(__dirname, "..", ".venv", "bin", "python");
const DIR = path.join(__dirname, "row-ops-oracle");
const FIX = path.join(DIR, "fixture.xlsx");

const fails = [];
const check = (name, ok, got) => { console.log(`${ok ? "✅" : "❌"} ${name}`); if (!ok) fails.push(`${name}${got !== undefined ? ` — ${typeof got === "string" ? got : JSON.stringify(got)}` : ""}`); };

// ── 1. tekst formuły ─────────────────────────────────────────────────────────
function textCases() {
  const rw = (f, own, axis, kind, at, n = 1) => R.rewrite(f, own, "Dane", axis, kind, at, n);
  const cases = [
    // [formuła, arkusz formuły, oś, rodzaj, od, ile, oczekiwane]
    ["SUM(C2:C12)", "Dane", "row", "ins", 5, 2, "SUM(C2:C14)"],
    ["SUM(C5:C5)", "Dane", "row", "ins", 5, 2, "SUM(C7:C7)"],
    ["SUM(C2:C4)", "Dane", "row", "ins", 5, 2, "SUM(C2:C4)"],
    ["SUM(C:C)", "Dane", "row", "ins", 5, 2, "SUM(C:C)"],
    ["LOG10(C5)+DEC2BIN(C7)", "Dane", "row", "ins", 5, 1, "LOG10(C6)+DEC2BIN(C8)"],
    ['"C5"&C5', "Dane", "row", "ins", 5, 1, '"C5"&C6'],
    ["Tabela1[[#This Row],[Ile]]*C5", "Dane", "row", "ins", 5, 1, "Tabela1[[#This Row],[Ile]]*C6"],
    ["[@Ile]*C5", "Dane", "row", "ins", 5, 1, "[@Ile]*C6"],
    ["[1]Dane!C5+Dane!C5", "Inne", "row", "ins", 5, 1, "[1]Dane!C5+Dane!C6"],
    ["'[Inny.xlsx]Dane'!C5", "Inne", "row", "ins", 5, 1, "'[Inny.xlsx]Dane'!C5"],
    ["SUM(Dane:Inne!C5)", "Inne", "row", "ins", 5, 1, "SUM(Dane:Inne!C5)"],
    ["C5", "Inne", "row", "ins", 5, 1, "C5"],
    ["'dane'!C5", "Inne", "row", "ins", 5, 1, "'dane'!C6"],
    ["1E+5+C9", "Dane", "row", "ins", 5, 1, "1E+5+C10"],
    ["C5#", "Dane", "row", "ins", 5, 1, "C6#"],
    ["C5", "Dane", "row", "del", 5, 2, "#REF!"],
    ["Dane!C5", "Inne", "row", "del", 5, 2, "Dane!#REF!"],
    ["COUNTA(B5:B6)", "Dane", "row", "del", 5, 2, "COUNTA(#REF!)"],
    ["SUM(Dane!C4:C5)", "Inne", "row", "del", 5, 2, "SUM(Dane!C4:C4)"],
    ["SUM(Dane!5:6)", "Inne", "row", "del", 5, 2, "SUM(Dane!#REF!)"],
    ["SUM(A1:A1048576)", "Dane", "row", "del", 5, 2, "SUM(A1:A1048576)"],
    // „powtórzona” w całym wierszu (cf-rules.js) liczy do końca arkusza; wyrocznia Excela 2026-12-29
    ["COUNTIF($B$2:$B$1048576,$B2)", "Dane", "row", "ins", 3, 1, "COUNTIF($B$2:$B$1048576,$B2)"],
    ["COUNTIF($B$2:$B$1048576,$B2)", "Dane", "row", "del", 3, 2, "COUNTIF($B$2:$B$1048576,$B2)"],
    ["COUNTIF($B$2:$B$1048576,5)", "Dane", "row", "ins", 2, 1, "COUNTIF($B$3:$B$1048576,5)"],
    // zakres do ostatniego wiersza/kolumny dalej tam sięga, pojedyncza komórka jedzie (Excel, 2026-12-29)
    ["COUNT($B$5:$B$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$3:$B$1048576)"],
    ["COUNT($B$3:$B$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$3:$B$1048576)"],
    ["COUNT($B$4:$B$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$3:$B$1048576)"],
    ["COUNT($B$1048575:$B$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$1048573:$B$1048576)"],
    ["COUNT($B$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$1048574)"],
    ["COUNT($B$1048576:$C$1048576)", "Dane", "row", "del", 3, 2, "COUNT($B$1048574:$C$1048576)"],
    ["COUNT($B$2:$B$1048575)", "Dane", "row", "del", 3, 2, "COUNT($B$2:$B$1048573)"],
    ["COUNT(5:1048576)", "Dane", "row", "del", 3, 2, "COUNT(3:1048576)"],
    ["COUNT($B$2:$B$1048576)", "Dane", "row", "del", 1048575, 2, "COUNT($B$2:$B$1048576)"],
    ["COUNT($B$1048575:$B$1048576)", "Dane", "row", "del", 1048575, 2, "COUNT(#REF!)"],
    ["COUNT($E$2:$XFD$2)", "Dane", "col", "del", 3, 2, "COUNT($C$2:$XFD$2)"],
    ["COUNT(E:XFD)", "Dane", "col", "del", 3, 2, "COUNT(C:XFD)"],
    ["COUNT($XFD$2)", "Dane", "col", "del", 3, 2, "COUNT($XFB$2)"],
    ["COUNT($XFD$2:$XFD$9)", "Dane", "col", "del", 3, 2, "COUNT($XFB$2:$XFD$9)"],
    ["$D5+SUM(A1:I1)", "Dane", "col", "ins", 3, 1, "$E5+SUM(A1:J1)"],
    ["SUM(4:6)", "Dane", "col", "ins", 3, 1, "SUM(4:6)"],
    ["C2*2", "Dane", "col", "del", 3, 1, "#REF!*2"],
  ];
  for (const [f, own, axis, kind, at, n, want] of cases) {
    const got = rw(f, own, axis, kind, at, n);
    check(`formuła ${kind} ${axis} ${at}×${n} w ${own}: ${f}`, got === want, got);
  }
  check("przesunięcie względne: C$4+C2 o 3 wiersze", R.shiftRel("C$4+C2", 3, 0) === "C$4+C5", R.shiftRel("C$4+C2", 3, 0));
}

// ── 2. pliki vs Excel ────────────────────────────────────────────────────────
const OPS = [
  // nazwa zrzutu Excela, arkusz, oś, rodzaj, od, ile [, oczekiwana odmowa]
  ["ins-r5x2", "Dane", "row", "ins", 5, 2],
  ["del-r5x2", "Dane", "row", "del", 5, 2],
  ["del-r2", "Dane", "row", "del", 2, 1],
  ["ins-r2", "Dane", "row", "ins", 2, 1],
  ["ins-r13", "Dane", "row", "ins", 13, 1],
  ["del-r12", "Dane", "row", "del", 12, 1],
  ["del-r9", "Dane", "row", "del", 9, 1],
  ["del-r7", "Dane", "row", "del", 7, 1],
  ["del-r3x12", "Dane", "row", "del", 3, 12],
  ["ins-r8", "Dane", "row", "ins", 8, 1],
  ["ins-r10", "Dane", "row", "ins", 10, 1],
  ["ins-r1", "Dane", "row", "ins", 1, 1],
  ["ins-rInne", "Inne", "row", "ins", 3, 1],
  ["del-r1-inne", "Inne", "row", "del", 1, 1],
  ["ins-cC", "Dane", "col", "ins", 3, 1],
  ["del-cC", "Dane", "col", "del", 3, 1],
  ["del-cK", "Dane", "col", "del", 11, 1],
  ["ins-cL", "Dane", "col", "ins", 12, 1],
  ["del-cKM", "Dane", "col", "del", 11, 3],
  ["ins-cA", "Dane", "col", "ins", 1, 1],
  ["del-cA", "Dane", "col", "del", 1, 1],
  ["del-cG", "Dane", "col", "del", 7, 1],
  ["ins-cF", "Dane", "col", "ins", 6, 1],
  ["ins-r14", "Dane", "row", "ins", 14, 1, "arraySplit"],
  ["del-r14", "Dane", "row", "del", 14, 2, "arraySplit"],
  ["del-r1", "Dane", "row", "del", 1, 1, "tableHeader"],
  ["del-r1x13", "Dane", "row", "del", 1, 13, "tableHeader"],
  ["del-r2x12", "Dane", "row", "del", 2, 11, "tableAllRows"],
];

function dump(file) {
  return execFileSync(PY, ["-I", path.join(__dirname, "py", "rowops_dump.py"), file], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim().split("\n");
}

async function fileCases() {
  if (!fs.existsSync(PY)) { console.log("⚠️  brak .venv — porównanie z Excelem pominięte"); return; }
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "row-ops-"));
  const src = fs.readFileSync(FIX);
  const baseErr = ooxml && ooxml.available() ? (ooxml.validate([FIX])[FIX] || []) : null;
  const before = dump(FIX);
  for (const [name, sheet, axis, kind, at, count, refusal] of OPS) {
    const zip = await JSZip.loadAsync(src);
    const res = await R.apply(zip, { sheet, axis, kind, at, count });
    if (refusal) {
      const file = path.join(tmp, `${name}.xlsx`);
      fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
      check(`${name}: odmowa „${refusal}”, plik bez zmian`, !res.ok && res.reason === refusal && dump(file).join("\n") === before.join("\n"), res);
      continue;
    }
    check(`${name}: wykonane`, res.ok, res);
    const file = path.join(tmp, `${name}.xlsx`);
    fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
    if (process.env.EXCEL_DIR) { fs.mkdirSync(process.env.EXCEL_DIR, { recursive: true }); fs.copyFileSync(file, path.join(process.env.EXCEL_DIR, `row-ops-${name}.xlsx`)); }
    const ours = dump(file);
    const excel = fs.readFileSync(path.join(DIR, "excel", `${name}.txt`), "utf8").trim().split("\n");
    const missing = excel.filter((l) => !ours.includes(l));
    const extra = ours.filter((l) => !excel.includes(l));
    check(`${name}: jak Excel`, !missing.length && !extra.length, { brakuje: missing.slice(0, 6), nadmiar: extra.slice(0, 6) });
    if (baseErr) {
      const e = ooxml.validate([file])[file] || [];
      const nw = ooxml.newErrors(baseErr, e);
      check(`${name}: bez nowych błędów schematu`, nw.length === 0, nw.slice(0, 3));
    }
  }
}

// ── 3. bez wyroczni: kolumna wyliczana, brak miejsca, czytnik aplikacji ─────────
async function extraCases() {
  const src = fs.readFileSync(FIX);
  // kolumna wyliczana tabeli: nowe wiersze w środku tabeli dostają jej formułę (Excel w oknie)
  {
    const zip = await JSZip.loadAsync(src);
    const t = await zip.file("xl/tables/table1.xml").async("string");
    zip.file("xl/tables/table1.xml", t.replace(/(<tableColumn\b[^>]*name="Razy")\/>/, "$1><calculatedColumnFormula>Tabela1[[#This Row],[Ile]]*2</calculatedColumnFormula></tableColumn>"));
    const res = await R.apply(zip, { sheet: "Dane", axis: "row", kind: "ins", at: 5, count: 2 });
    const xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
    const f = (ref) => (xml.match(new RegExp(`<c r="${ref}"[^>]*>(?:(?!</c>).)*?<f>([^<]*)</f>`)) || [])[1];
    check("kolumna wyliczana: nowe wiersze tabeli z formułą", res.ok && f("M5") === "Tabela1[[#This Row],[Ile]]*2" && f("M6") === "Tabela1[[#This Row],[Ile]]*2", [f("M5"), f("M6")]);
    check("kolumna wyliczana: poza tabelą bez formuły", !f("L5") && !f("N5"));
  }
  // brak miejsca: komórka w ostatnim wierszu arkusza — wstawianie odmówione, plik bez zmian
  {
    const zip = await JSZip.loadAsync(src);
    const p = "xl/worksheets/sheet2.xml";
    const xml = (await zip.file(p).async("string")).replace("</sheetData>", '<row r="1048576"><c r="A1048576"><v>1</v></c></row></sheetData>');
    zip.file(p, xml);
    const res = await R.apply(zip, { sheet: "Inne", axis: "row", kind: "ins", at: 3, count: 1 });
    check("brak miejsca na dole arkusza: odmowa „noRoom”", !res.ok && res.reason === "noRoom" && (await zip.file(p).async("string")) === xml, res);
  }
  // nieznany arkusz / złe argumenty
  {
    const zip = await JSZip.loadAsync(src);
    check("nieznany arkusz: odmowa", (await R.apply(zip, { sheet: "Brak", axis: "row", kind: "ins", at: 2 })).reason === "noSheet");
    check("złe argumenty: odmowa", (await R.apply(zip, { sheet: "Dane", axis: "row", kind: "del", at: 0 })).reason === "badArgs");
  }
  // czytnik aplikacji (SheetJS) widzi przesunięte dane i formuły
  try {
    const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));
    const zip = await JSZip.loadAsync(src);
    await R.apply(zip, { sheet: "Dane", axis: "row", kind: "ins", at: 5, count: 2 });
    const wb = XLSX.read(await zip.generateAsync({ type: "nodebuffer" }), { type: "buffer", cellFormula: true, sheetStubs: true }); // formuły bez wyniku = puste komórki z formułą (jak czytnik apki)
    const ws = wb.Sheets.Dane;
    check("SheetJS: dane przesunięte, formuły po nowemu", ws.A7.v === 4 && !ws.A5 && ws.F2.f === "SUM(C2:C14)" && wb.Sheets.Inne.B2.f === "Dane!C10", { A7: ws.A7 && ws.A7.v, F2: ws.F2 && ws.F2.f });
  } catch (e) { check("SheetJS czyta wynik", false, e.message); }
}

// ── 4. wykres na arkuszu (kotwica w rysunku + zakresy danych) vs Excel ────────
async function drawingCases() {
  const src = fs.readFileSync(path.join(DIR, "drawing-fixture.xlsx"));
  const want = JSON.parse(fs.readFileSync(path.join(DIR, "excel", "drawing.json"), "utf8"));
  const anc = (x) => (x.match(/<xdr:(?:twoCellAnchor|oneCellAnchor)[^>]*>|<xdr:from>.*?<\/xdr:from>|<xdr:to>.*?<\/xdr:to>/g) || []).join("").replace(/<xdr:(col|row)Off>[^<]*<\/xdr:\1Off>/g, "").replace(/xdr:/g, "");
  for (const [name, w] of Object.entries(want)) {
    const [axis, kind, at, count] = w.op;
    const zip = await JSZip.loadAsync(src);
    const res = await R.apply(zip, { sheet: "Dane", axis, kind, at, count });
    const a = anc(await zip.file("xl/drawings/drawing1.xml").async("string"));
    const c = ((await zip.file("xl/charts/chart1.xml").async("string")).match(/<c:f>[^<]*<\/c:f>/g) || []).join(" ");
    check(`wykres ${name}: kotwica i dane jak Excel`, res.ok && a === w.anchors && c === w.chart, { a, c });
  }
}

(async () => {
  textCases();
  await fileCases();
  await extraCases();
  await drawingCases();
  if (fails.length) { console.log(`\n❌ row-ops: ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log("\n✅ row-ops: wszystko przeszło");
})().catch((e) => { console.error(e); process.exit(1); });
