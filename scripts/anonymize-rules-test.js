// anonymize-rules-test.js — nazwiska w regułach kolorów, listach wyboru i filtrach po anonimizacji (app/anonymize-zip.js), bez przeglądarki.
//   node scripts/anonymize-rules-test.js          OUT=plik.xlsx zapisuje wynik (do otwarcia w Excelu)
// TO NIE MOŻE SIĘ STAĆ:
// 1. nazwisko zostaje gdziekolwiek w pliku (szukamy w każdej części, niezależnie od wbudowanej kontroli śladów),
// 2. kontrola śladów mówi „czysto”, choć nazwisko zostało w regule, filtrze albo opisie nazwy,
// 3. reguła przestaje wskazywać tę samą osobę co komórki,
// 4. zmienia się reguła bez danych osobowych,
// 5. podpowiedź albo komunikat listy przekracza limit Excela (plik nie do otwarcia).
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const root = path.join(__dirname, "..");
const JSZip = require(path.join(root, "lib", "jszip.min.js"));
const SwbAnon = require("../app/anonymize-core.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const { DOMParser } = require("./mini-dom.js");

const cell = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { r: +m[2] - 1, c: [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 }; };
const app = vm.createContext({ console, JSZip, DOMParser, TextEncoder, TextDecoder, Uint8Array, XLSX: { utils: { decode_cell: cell, encode_cell: ({ r, c }) => O.colName(c + 1) + (r + 1) } } });
for (const f of ["xlsx-patch.js", "anonymize-zip.js"]) vm.runInContext(fs.readFileSync(path.join(root, "app", f), "utf8"), app);

const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${JSON.stringify(got)}`}`); };
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const un = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");

const JAN = "Jan Kowalski", EWA = "Ewa Mazur", FIRMA = "Remontex Hurt";
const NAMES = /kowalsk|mazur|remontex/i;
const X14NS = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"', XMNS = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const rule = (attrs, ...f) => `<cfRule ${attrs}>${f.map((x) => `<formula>${esc(x)}</formula>`).join("")}</cfRule>`;
const PLAIN = `<conditionalFormatting sqref="B2:B5 D2:D9">${rule('type="expression" dxfId="0" priority="20"', 'B2="Zamknięte, pilne"')}${rule('type="cellIs" dxfId="1" priority="21" operator="between"', "1", "$B$2")}</conditionalFormatting>`;
const TAIL = `<autoFilter ref="A1:C5"><filterColumn colId="0"><filters><filter val="${JAN}"/><filter val="${EWA}"/><filter val="Razem"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter val="*Kowalski*"/></customFilters></filterColumn></autoFilter>`
  + `<conditionalFormatting sqref="A2:A5">${rule('type="cellIs" dxfId="0" priority="1" operator="equal"', `"${JAN}"`)}${rule('type="containsText" dxfId="1" priority="2" operator="containsText" text="Ewa Mazur"', `NOT(ISERROR(SEARCH("${EWA}",A2)))`)}${rule('type="beginsWith" dxfId="2" priority="3" operator="beginsWith" text="Jan Kowalski"', `LEFT(A2,12)="${JAN}"`)}${rule('type="beginsWith" dxfId="2" priority="4" operator="beginsWith" text="Ewa Mazur"', `LEFT(A2,LEN("${EWA}"))="${EWA}"`)}${rule('type="expression" dxfId="0" priority="5"', `OR($A2="KOWALSKI",$A2="Kowalski, Jan",C2="${FIRMA}")`)}</conditionalFormatting>`
  + PLAIN
  + `<dataValidations count="3"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Zapytaj: ${JAN}" error="Tylko ${JAN} albo ${EWA}" promptTitle="${EWA}" prompt="Pytania: ${JAN}" sqref="A2:A5"><formula1>"${JAN},${EWA},Inny"</formula1></dataValidation><dataValidation type="custom" sqref="B2:B5"><formula1>COUNTIF(A2,"${JAN}")=0</formula1></dataValidation><dataValidation type="list" sqref="C2:C5"><formula1>"Tak,Nie"</formula1></dataValidation></dataValidations>`
  + `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`
  + `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14NS}><x14:conditionalFormattings><x14:conditionalFormatting ${XMNS}><x14:cfRule type="containsText" priority="6" operator="containsText" text="Kowalski" id="{0000000D-1111-4222-8333-444444444444}"><xm:f>NOT(ISERROR(SEARCH("Kowalski",A2)))</xm:f><xm:f>"Kowalski"</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF92D050"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>A2:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>`
  + `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${X14NS}><x14:dataValidations count="1" ${XMNS}><x14:dataValidation type="custom" showInputMessage="1" promptTitle="Osoba" prompt="${EWA}"><x14:formula1><xm:f>Inne!A1&lt;&gt;"${EWA}"</xm:f></x14:formula1><xm:sqref>D2:D5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
const TABLE = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Tabela1" displayName="Tabela1" ref="F1:G4" totalsRowShown="0"><autoFilter ref="F1:G4"><filterColumn colId="0"><filters><filter val="${EWA}"/></filters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="Osoba"/><tableColumn id="2" name="Czy"><calculatedColumnFormula>IF(F2="${JAN}",1,0)</calculatedColumnFormula></tableColumn></tableColumns></table>`;

async function buildFile(tail = TAIL, person = [JAN, EWA, JAN, "Razem"]) {
  const s = (ref, t) => `<c r="${ref}" t="inlineStr"><is><t>${esc(t)}</t></is></c>`;
  const data = `<sheetData><row r="1">${s("A1", "Kto")}${s("B1", "Stan")}${s("C1", "Firma")}${s("F1", "Osoba")}${s("G1", "Czy")}</row>${person.map((p, i) => `<row r="${i + 2}">${s(`A${i + 2}`, p)}${s(`C${i + 2}`, "inna")}${i < 3 ? s(`F${i + 2}`, EWA) + `<c r="G${i + 2}"><f>IF(F${i + 2}="${JAN}",1,0)</f><v>0</v></c>` : ""}</row>`).join("")}</sheetData>`;
  const z = await JSZip.loadAsync(await O.book([{ name: "Dane", tail, data }]));
  z.file("xl/worksheets/_rels/sheet1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>');
  z.file("xl/tables/table1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${TABLE}`);
  const ct = await z.file("[Content_Types].xml").async("string");
  z.file("[Content_Types].xml", ct.replace("</Types>", '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'));
  const wb = await z.file("xl/workbook.xml").async("string");
  z.file("xl/workbook.xml", wb.replace("</sheets>", `</sheets><definedNames><definedName name="lista" comment="Ustalił ${JAN}">Dane!$A$2:$A$5</definedName></definedNames>`));
  return z;
}
function session() {
  const s = SwbAnon.createSession({ seed: 5, methods: { person: "pseudo" } });
  for (const n of [JAN, EWA]) { s.learnPerson(n); s.remember(n, s.replaceText("person", n, "pseudo")); }
  s.remember(FIRMA, "[FIRMA]");
  s.leakTerms.add(FIRMA);
  s.freezeKnown();
  return s;
}
// jak w aplikacji: komórki zamienia zapis, resztę pliku swbAnonCleanZip
async function anonymize(z, opts = {}) {
  const s = session();
  const p = "xl/worksheets/sheet1.xml", xml = await z.file(p).async("string");
  z.file(p, xml.replace(/(<is><t>)([^<]*)/g, (m, a, t) => a + esc(s.rewriteString(un(t)))));
  const out = await app.swbAnonCleanZip(await z.generateAsync({ type: "uint8array" }), s, opts, { personMethod: "pseudo" });
  const zip = await JSZip.loadAsync(out.bytes), parts = {};
  for (const f of Object.keys(zip.files)) if (!zip.files[f].dir) parts[f] = await zip.file(f).async("string");
  return { s, parts, sheet: parts[p], report: out.report, bytes: out.bytes };
}

(async () => {
  const r = await anonymize(await buildFile());
  if (process.env.OUT) fs.writeFileSync(process.env.OUT, r.bytes);
  const jan = r.s.rewriteString(JAN), ewa = r.s.rewriteString(EWA), sheet = un(r.sheet);
  const left = Object.entries(r.parts).filter(([, x]) => NAMES.test(un(x))).map(([p, x]) => `${p}: ${un(x).match(new RegExp(`.{0,40}(?:${NAMES.source}).{0,20}`, "i"))[0]}`);
  check("żadna część pliku nie zawiera nazwiska ani firmy", !left.length, left);
  check("kontrola śladów: czysto", !r.report.leaks.length, r.report.leaks);
  check("raport liczy reguły i filtry", r.report.cleaned.rules >= 12 && r.report.cleaned.filters >= 4 && r.report.cleaned.formulaConstants >= 1, r.report.cleaned);
  check("reguła „równe” wskazuje osobę z komórek", sheet.includes(`<formula>"${jan}"</formula>`) && sheet.includes(`<c r="A2" t="inlineStr"><is><t>${jan}<`), sheet.match(/<formula>[^<]*/g));
  check("„zawiera tekst”: formuła i text=… mówią to samo", sheet.includes(`text="${ewa}"><formula>NOT(ISERROR(SEARCH("${ewa}",A2)))`), sheet.match(/text="[^>]*/g));
  check("„zaczyna się od”: długość idzie za nowym tekstem", sheet.includes(`LEFT(A2,${jan.length})="${jan}"`) && sheet.includes(`LEFT(A2,LEN("${ewa}"))="${ewa}"`), sheet.match(/LEFT[^<]*/g));
  check("lista wyboru: osoby jak w komórkach, reszta bez zmian", sheet.includes(`<formula1>"${jan},${ewa},Inny"</formula1>`) && sheet.includes('<formula1>"Tak,Nie"</formula1>'), sheet.match(/<formula1>[^<]*/g));
  check("filtry jak komórki", sheet.includes(`<filter val="${jan}"/><filter val="${ewa}"/><filter val="Razem"/>`) && r.parts["xl/tables/table1.xml"].includes(`<filter val="${ewa}"/>`), sheet.match(/<filter [^>]*/g));
  check("reguła bez danych osobowych co do znaku", r.sheet.includes(PLAIN), r.sheet);

  const off = await anonymize(await buildFile(), { links: false });
  const kinds = off.report.leaks.map((e) => e.label || e.kind);
  check("kontrola śladów łapie regułę, filtr tabeli i opis nazwy", ["sheetOther", "xl/tables/table1.xml", "definedNameValue"].every((k) => kinds.includes(k)), off.report.leaks);
  const only = await anonymize(await buildFile(`<conditionalFormatting sqref="A2:A5">${rule('type="containsText" dxfId="1" priority="2" operator="containsText" text="Mazur"', "TRUE")}</conditionalFormatting>`), { links: false });
  check("kontrola śladów łapie samo text=…", only.report.leaks.some((e) => e.kind === "sheetOther" && e.items.some((i) => /mazur/i.test(i.term))), only.report.leaks);

  const long = un((await anonymize(await buildFile(`<dataValidations count="1"><dataValidation type="list" errorTitle="${"x".repeat(22)} ${EWA}" error="${"x".repeat(215)} ${EWA}" promptTitle="${"x".repeat(22)} ${EWA}" prompt="${"x".repeat(245)} ${EWA}" sqref="A2:A5"><formula1>"a"</formula1></dataValidation></dataValidations>`))).sheet);
  const size = (name) => long.match(new RegExp(` ${name}="([^"]*)`))[1].length;
  check("podpowiedzi i komunikaty mieszczą się w limitach Excela", size("errorTitle") <= 32 && size("promptTitle") <= 32 && size("error") <= 225 && size("prompt") <= 255 && !NAMES.test(long), long.match(/<dataValidation [^>]*/));

  if (fails.length) { console.error(`✗ anonymize-rules: ${fails.length} nie przeszło`); process.exit(1); }
  console.log("✓ anonymize-rules");
})();
