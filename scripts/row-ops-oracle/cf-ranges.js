// cf-ranges.js — reguły z kilkoma zakresami: plik testowy i lista operacji (wspólne dla wyroczni Excela
// i scripts/cf-rules-move-test.js). Każdy arkusz „<zestaw>-<operacja>” to jeden przypadek, więc Excel robi
// wszystkie operacje w jednym otwartym skoroszycie.
//   node scripts/row-ops-oracle/cf-ranges.js plik.xlsx      zapisuje plik testowy
//   node scripts/row-ops-oracle/cf-ranges.js --script plik.xlsx   polecenia AppleScript dla Excela
//   node scripts/row-ops-oracle/cf-ranges.js --dump plik    reguły z pliku zapisanego przez Excela (cf-ranges.json)
const fs = require("fs");
const path = require("path");
const JSZip = require(path.join(__dirname, "..", "..", "lib", "jszip.min.js"));

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const XM = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const expr = (f, pri, dxf = 0) => `<cfRule type="expression" dxfId="${dxf}" priority="${pri}"><formula>${esc(f)}</formula></cfRule>`;
const cf = (sqref, ...rules) => `<conditionalFormatting sqref="${sqref}">${rules.join("")}</conditionalFormatting>`;
const x14cf = (sqref, f, pri, id) => `<x14:conditionalFormatting ${XM}><x14:cfRule type="expression" priority="${pri}" id="{${id}}"><xm:f>${esc(f)}</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF92D050"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
const ext = (x) => `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings>${x}</x14:conditionalFormattings></ext></extLst>`;
const dv = (sqref, f) => `<dataValidations count="1"><dataValidation type="custom" allowBlank="1" showErrorMessage="1" sqref="${sqref}"><formula1>${esc(f)}</formula1></dataValidation></dataValidations>`;
const scale = (pri) => `<cfRule type="colorScale" priority="${pri}"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>`;
const ID = (n) => `0000000${n}-1111-4222-8333-444444444444`;

// zestaw → końcówka arkusza (po sheetData)
const SETS = {
  kilka: cf("V6:V25 P6:P31", expr('P6="x"', 1)),
  dolar: cf("V6:V25 P6:P31", expr('$P6="x"', 1)),
  rog: cf("H2:H4 E5:E8", expr('E2="x"', 1)), // róg całego obszaru (E2) nie leży w żadnym zakresie
  lewo: cf("H6:H9 D10:D14", expr('C5="x"', 1)),
  brzeg: cf("A1:A10", expr('A1048576="x"', 1)), // „wiersz wyżej” zapisane od pierwszego wiersza
  obok: cf("V6:V25 P6:P31", expr('P6="x"', 1, 0)) + cf("P6:V31", expr('$A6="x"', 2, 1)), // kolejność dwóch reguł
  razem: cf("H6:H20 D6:D20", expr('D6="x"', 1), scale(2)), // jeden element, dwie reguły
  x14: ext(x14cf("V6:V25 P6:P31", "P6=Inne!$A$1", 1, ID(1))),
  x14wzgl: ext(x14cf("H6:H20 D6:D20", "D6=Inne!A1", 1, ID(2))),
  lista: dv("V6:V25 P6:P31", 'P6<>"x"'),
  // całe kolumny i całe wiersze: zakres zostaje cały, a przesuwają się jego komórki
  kolumna: cf("A1:A1048576", expr('$B1="x"', 1)),
  kolumny: cf("D1:D1048576 A1:A1048576", expr('$B1="x"', 1)),
  wiersz: cf("A1:XFD1", expr('A2="x"', 1)),
  kwyzej: cf("A1:A1048576", expr('A1048576="x"', 1)), // „wiersz wyżej”
  knizej: cf("A1:A1048576", expr('A2="x"', 1)), // „wiersz niżej”
  kx14: ext(x14cf("A1:A1048576", "B1=Inne!$A$1", 1, ID(3))),
  klista: dv("A1:A1048576", 'COUNTIF($A$1:$A$30,A1)=1'),
  koniec: cf("A1", expr('XFD1="x"', 1)) + cf("A3", expr('A1048576="x"', 2, 1)), // prawdziwa komórka na końcu arkusza
};
const OPS = {
  ic3: ["col", "ins", 3, 1], ic17: ["col", "ins", 17, 1], ic18: ["col", "ins", 18, 2], ic22: ["col", "ins", 22, 1], dc16: ["col", "del", 16, 1], dc18: ["col", "del", 18, 1],
  ic4: ["col", "ins", 4, 1], ir2: ["row", "ins", 2, 1], ic5: ["col", "ins", 5, 1], ic6: ["col", "ins", 6, 1], dc3: ["col", "del", 3, 1], dc5: ["col", "del", 5, 1], dc4: ["col", "del", 4, 1],
  ir6: ["row", "ins", 6, 1], ir10: ["row", "ins", 10, 1], ir28: ["row", "ins", 28, 1], dr6: ["row", "del", 6, 1], dr27: ["row", "del", 27, 1], dr3: ["row", "del", 3, 1], ir3: ["row", "ins", 3, 1],
  ir5: ["row", "ins", 5, 2], dr5: ["row", "del", 5, 1], ir1: ["row", "ins", 1, 1], dr1: ["row", "del", 1, 1], ic1: ["col", "ins", 1, 1], dc1: ["col", "del", 1, 1], ic2: ["col", "ins", 2, 1], dc2: ["col", "del", 2, 1], dr2: ["row", "del", 2, 1],
};
const PV = ["ic3", "ic17", "ic18", "ic22", "dc16", "dc18", "ir6", "ir10", "ir28", "dr6", "dr27"];
const PLAN = {
  kilka: PV, dolar: PV, x14: PV, lista: PV, obok: ["ic18", "ic17", "dc18"],
  rog: ["ic5", "ic6", "dc5", "ir3", "dr3", "ir6"], lewo: ["ic3", "ic5", "dc3", "dc4", "ir10", "ir6", "dr6"],
  brzeg: ["ir6", "ir3", "dr3", "ic3"], razem: ["ic6", "ic5", "ir10", "dc5"], x14wzgl: ["ic6", "ic5", "ir10", "dc5"],
  kolumna: ["ir5", "dr5", "ir1", "dr1", "ic2", "dc1"], kolumny: ["ir5", "dr5", "ic2", "dc1", "ic4"], wiersz: ["ic3", "dc3", "ic1", "dc1", "ir2"],
  kwyzej: ["ir5", "dr5", "ir1", "dr1"], knizej: ["ir5", "dr5"], kx14: ["ir5", "dr5"], klista: ["ir5", "dr5"], koniec: ["dc2", "dr2"],
};
const CASES = Object.entries(PLAN).flatMap(([set, ops]) => ops.map((op) => ({ name: `${set}-${op}`, set, op, axis: OPS[op][0], kind: OPS[op][1], at: OPS[op][2], count: OPS[op][3] })));

const colName = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
// „x” co kilka komórek, liczby gdzie indziej (skala kolorów)
const isX = (r, c) => (r * 7 + c * 5 + ((r * c) % 3)) % 4 === 0;
const cells = () => `<sheetData>${Array.from({ length: 34 }, (_, i) => i + 1).map((r) => `<row r="${r}">${Array.from({ length: 26 }, (_, i) => i + 1).map((c) => (isX(r, c) ? `<c r="${colName(c)}${r}" t="inlineStr"><is><t>x</t></is></c>` : `<c r="${colName(c)}${r}"><v>${r * 100 + c}</v></c>`)).join("")}</row>`).join("")}</sheetData>`;

// sheets: [{ name, tail }] → Buffer pliku .xlsx (dopisany arkusz „Inne” z A1 = „x”)
async function book(sheets) {
  const z = new JSZip();
  const all = [...sheets, { name: "Inne", tail: "", data: '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row></sheetData>' }];
  const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  z.file("[Content_Types].xml", `${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/>${all.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${ct}.worksheet+xml"/>`).join("")}</Types>`);
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  z.file("_rels/.rels", `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file("xl/workbook.xml", `${H}<workbook ${NS}><sheets>${all.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets></workbook>`);
  z.file("xl/_rels/workbook.xml.rels", `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${all.length + 1}" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  const dxf = (rgb) => `<dxf><fill><patternFill><bgColor rgb="${rgb}"/></patternFill></fill></dxf>`;
  z.file("xl/styles.xml", `${H}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="3">${dxf("FF92D050")}${dxf("FFFFC000")}${dxf("FF00B0F0")}</dxfs></styleSheet>`);
  all.forEach((s, i) => z.file(`xl/worksheets/sheet${i + 1}.xml`, `${H}<worksheet ${NS}>${s.data || cells()}${s.tail}</worksheet>`));
  return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
const fixture = (cases = CASES) => book(cases.map((c) => ({ name: c.name, tail: SETS[c.set] })));

function script(file, cases = CASES) {
  return cases.map((c) => {
    const a = c.axis === "row" ? `${c.at}:${c.at + c.count - 1}` : `${colName(c.at)}:${colName(c.at + c.count - 1)}`;
    const cmd = c.kind === "ins" ? `insert into range rg shift shift ${c.axis === "row" ? "down" : "to right"}` : `delete range rg shift shift ${c.axis === "row" ? "up" : "to left"}`;
    return `set rg to range "${a}" of worksheet "${c.name}" of workbook "${file}"\n${cmd}`;
  }).join("\n");
}
const tailOf = (xml) => xml.replace(/^[\s\S]*(?:<\/sheetData>|<sheetData\/>)/, "").replace(/<(?:pageMargins|pageSetup)\b[^>]*\/>|<\/worksheet>/g, "");
async function dump(file) {
  const z = await JSZip.loadAsync(fs.readFileSync(file));
  const wb = await z.file("xl/workbook.xml").async("string"), rels = await z.file("xl/_rels/workbook.xml.rels").async("string");
  const out = {};
  for (const m of wb.matchAll(/<sheet\b[^>]*\bname="([^"]*)"[^>]*\br:id="([^"]*)"/g)) {
    if (m[1] === "Inne") continue;
    const rel = rels.match(new RegExp(`<Relationship\\b[^>]*\\bId="${m[2]}"[^>]*>`))[0];
    out[m[1]] = tailOf(await z.file(`xl/${rel.match(/Target="([^"]*)"/)[1]}`).async("string"));
  }
  return out;
}

module.exports = { SETS, OPS, CASES, book, fixture, script, dump, cells, isX, colName, tailOf };
if (require.main === module) {
  const [a, b] = process.argv.slice(2);
  if (a === "--script") console.log(script(b));
  else if (a === "--dump") dump(b).then((d) => console.log(JSON.stringify(d, null, 1)));
  else fixture().then((buf) => fs.writeFileSync(a, buf));
}
