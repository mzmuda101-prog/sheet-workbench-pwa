// anonymize-rules-test.js — nazwiska w regułach kolorów, listach wyboru i filtrach po anonimizacji (app/anonymize-zip.js), bez przeglądarki.
//   node scripts/anonymize-rules-test.js          OUT=folder zapisuje wyniki wszystkich metod (do otwarcia w Excelu)
// TO NIE MOŻE SIĘ STAĆ:
// 1. nazwisko zostaje gdziekolwiek w pliku (szukamy w każdej części, niezależnie od wbudowanej kontroli śladów),
// 2. kontrola śladów mówi „czysto”, choć nazwisko zostało w regule, filtrze albo opisie nazwy,
// 3. reguła przestaje wskazywać tę samą osobę co komórki,
// 4. zmienia się reguła bez danych osobowych,
// 5. podpowiedź, komunikat albo lista wyboru przekracza limit Excela, a raport o skróconej liście milczy,
// 6. przy którejkolwiek metodzie (także „Usuń”) reguła koloruje inne komórki niż przed anonimizacją,
// 7. arkusz nazwany nazwiskiem ukrywa przed kontrolą ślad w filtrze, regule albo opisie nazwy.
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
const FE = require("../app/formula-engine.js");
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
const FILTER = `<autoFilter ref="A1:C5"><filterColumn colId="0"><filters><filter val="${JAN}"/><filter val="${EWA}"/><filter val="Razem"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter val="*Kowalski*"/></customFilters></filterColumn></autoFilter>`;
const RULES = `<conditionalFormatting sqref="A2:A5">${rule('type="cellIs" dxfId="0" priority="1" operator="equal"', `"${JAN}"`)}${rule('type="containsText" dxfId="1" priority="2" operator="containsText" text="Ewa Mazur"', `NOT(ISERROR(SEARCH("${EWA}",A2)))`)}${rule('type="beginsWith" dxfId="2" priority="3" operator="beginsWith" text="Jan Kowalski"', `LEFT(A2,12)="${JAN}"`)}${rule('type="beginsWith" dxfId="2" priority="4" operator="beginsWith" text="Ewa Mazur"', `LEFT(A2,LEN("${EWA}"))="${EWA}"`)}${rule('type="expression" dxfId="0" priority="5"', `OR($A2="KOWALSKI",$A2="Kowalski, Jan",C2="${FIRMA}")`)}</conditionalFormatting>`;
const LISTS = `<dataValidations count="3"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Zapytaj: ${JAN}" error="Tylko ${JAN} albo ${EWA}" promptTitle="${EWA}" prompt="Pytania: ${JAN}" sqref="A2:A5"><formula1>"${JAN},${EWA},Inny"</formula1></dataValidation><dataValidation type="custom" sqref="B2:B5"><formula1>COUNTIF(A2,"${JAN}")=0</formula1></dataValidation><dataValidation type="list" sqref="C2:C5"><formula1>"Tak,Nie"</formula1></dataValidation></dataValidations><tableParts count="1"><tablePart r:id="rId1"/></tableParts>`;
const X14RULE = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14NS}><x14:conditionalFormattings><x14:conditionalFormatting ${XMNS}><x14:cfRule type="containsText" priority="6" operator="containsText" text="Kowalski" id="{0000000D-1111-4222-8333-444444444444}"><xm:f>NOT(ISERROR(SEARCH("Kowalski",A2)))</xm:f><xm:f>"Kowalski"</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF92D050"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>A2:A5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>`;
const X14LIST = `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${X14NS}><x14:dataValidations count="1" ${XMNS}><x14:dataValidation type="custom" showInputMessage="1" promptTitle="Osoba" prompt="${EWA}"><x14:formula1><xm:f>Inne!A1&lt;&gt;"${EWA}"</xm:f></x14:formula1><xm:sqref>D2:D5</xm:sqref></x14:dataValidation></x14:dataValidations></ext>`;
const TAIL = `${FILTER}${RULES}${PLAIN}${LISTS}<extLst>${X14RULE}${X14LIST}</extLst>`;
const TABLE = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Tabela1" displayName="Tabela1" ref="F1:G4" totalsRowShown="0"><autoFilter ref="F1:G4"><filterColumn colId="0"><filters><filter val="${EWA}"/></filters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="Osoba"/><tableColumn id="2" name="Czy"><calculatedColumnFormula>IF(F2="${JAN}",1,0)</calculatedColumnFormula></tableColumn></tableColumns></table>`;

async function buildFile(tail = TAIL, person = [JAN, EWA, JAN, "Razem"], { table = TABLE, names = `<definedName name="lista" comment="Ustalił ${JAN}">Dane!$A$2:$A$5</definedName>`, views = "", sheetName = "Dane", foot = "", asks = JAN } = {}) {
  const s = (ref, t) => `<c r="${ref}" t="inlineStr"><is><t>${esc(t)}</t></is></c>`;
  const data = `<sheetData><row r="1">${s("A1", "Kto")}${s("B1", "Stan")}${s("C1", "Firma")}${s("F1", "Osoba")}${s("G1", "Czy")}</row>${person.map((p, i) => `<row r="${i + 2}">${s(`A${i + 2}`, p)}${s(`C${i + 2}`, "inna")}${i < 3 ? s(`F${i + 2}`, EWA) + `<c r="G${i + 2}"><f>IF(F${i + 2}="${asks}",1,0)</f><v>0</v></c>` : ""}</row>`).join("")}${foot && `<row r="${person.length + 2}">${s(`F${person.length + 2}`, foot)}</row>`}</sheetData>`;
  const z = await JSZip.loadAsync(await O.book([{ name: sheetName, tail, data }]));
  z.file("xl/worksheets/_rels/sheet1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>');
  z.file("xl/tables/table1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${table}`);
  const ct = await z.file("[Content_Types].xml").async("string");
  z.file("[Content_Types].xml", ct.replace("</Types>", '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'));
  const wb = await z.file("xl/workbook.xml").async("string");
  z.file("xl/workbook.xml", wb.replace("</sheets>", `</sheets><definedNames>${names}</definedNames>${views}`));
  return z;
}
// jak w aplikacji (app/anonymize-ui.js): sesja zna wartości komórek, także usunięte
function session(method = "pseudo", people = [JAN, EWA]) {
  const s = SwbAnon.createSession({ seed: 5, methods: { person: method }, labels: { person: "Osoba" } });
  for (const n of people) s.learnPerson(n);
  for (const n of people) s.remember(n, s.replaceWholeCell("person", n, method).value ?? "");
  s.remember(FIRMA, "[FIRMA]");
  s.leakTerms.add(FIRMA);
  s.freezeKnown();
  return s;
}
// jak w aplikacji: komórki zamienia zapis, resztę pliku swbAnonCleanZip
async function anonymize(z, opts = {}, method = "pseudo", people = undefined) {
  const s = session(method, people);
  const p = "xl/worksheets/sheet1.xml", xml = await z.file(p).async("string");
  z.file(p, xml.replace(/<c r="([A-Z]+\d+)" t="inlineStr"><is><t>([^<]*)<\/t><\/is><\/c>/g, (m, ref, t) => { const v = s.rewriteString(un(t)); return v ? `<c r="${ref}" t="inlineStr"><is><t>${esc(v)}</t></is></c>` : `<c r="${ref}"/>`; }));
  const out = await app.swbAnonCleanZip(await z.generateAsync({ type: "uint8array" }), s, opts, { personMethod: method });
  const zip = await JSZip.loadAsync(out.bytes), parts = {};
  for (const f of Object.keys(zip.files)) if (!zip.files[f].dir) parts[f] = await zip.file(f).async("string");
  return { s, parts, sheet: parts[p], report: out.report, bytes: out.bytes };
}
const leftIn = (parts, re = NAMES) => Object.entries(parts).filter(([, x]) => re.test(un(x))).map(([p, x]) => `${p}: ${un(x).match(new RegExp(`.{0,40}(?:${re.source}).{0,20}`, "iu"))[0]}`);

// ── kolory liczone jak w Excelu, czyli z formuł zapisanych w pliku (nie z text="…") ─────────
// Zwraca { priorytet reguły: Set(komórki) }.
function coloredBy(xml) {
  const vals = new Map([...xml.matchAll(/<c r="([A-Z]+\d+)" t="inlineStr"><is><t>([^<]*)</g)].map((m) => [m[1], un(m[2])]));
  const get = (sh, r, c) => vals.get(O.colName(c + 1) + (r + 1)) ?? null;
  const out = {};
  for (const m of xml.matchAll(/<(x14:)?conditionalFormatting\b([^>]*)>([\s\S]*?)<\/\1?conditionalFormatting>/g)) {
    const sq = (m[2].match(/sqref="([^"]*)"/) || m[3].match(/<xm:sqref>([^<]*)/))[1];
    if (sq !== "A2:A12") continue;
    const [from, to] = sq.split(":").map(cell);
    for (const b of m[3].match(/<(?:x14:)?cfRule[\s\S]*?<\/(?:x14:)?cfRule>/g)) {
      const pri = b.match(/priority="(\d+)"/)[1], hit = out[pri] = new Set();
      const ast = FE.parse(un(b.match(/<(?:formula|xm:f)(?:\s[^>]*)?>([^<]*)/)[1]), { lang: "en" });
      for (let r = from.r; r <= to.r; r++) for (let c = from.c; c <= to.c; c++) {
        const v = FE.evaluate(FE.shift(ast, r - from.r, c - from.c, true), { get, bounds: () => ({ r2: 40, c2: 10 }), sheet: "Dane", sheetName: "Dane", r, c, row: r, col: c });
        const on = /type="cellIs"/.test(b) ? get("", r, c) !== null && String(get("", r, c)).toLowerCase() === String(v).toLowerCase() : v === true;
        if (on) hit.add(O.colName(c + 1) + (r + 1));
      }
    }
  }
  return out;
}

const METHODS = SwbAnon.METHODS.filter((m) => !["keep", "shift"].includes(m));
// reguły każdego rodzaju, w których Excel zapisuje tekst; ostatnie dwie: krótkie imiona w środku tekstu i LEFT wewnątrz AND
const KINDS = [
  ['type="cellIs" operator="equal"', `"${JAN}"`],
  [`type="containsText" operator="containsText" text="${JAN}"`, `NOT(ISERROR(SEARCH("${JAN}",A2)))`],
  [`type="notContainsText" operator="notContains" text="${JAN}"`, `ISERROR(SEARCH("${JAN}",A2))`],
  [`type="beginsWith" operator="beginsWith" text="${EWA}"`, `LEFT(A2,LEN("${EWA}"))="${EWA}"`],
  [`type="beginsWith" operator="beginsWith" text="${JAN}"`, `LEFT(A2,12)="${JAN}"`],
  [`type="endsWith" operator="endsWith" text="${EWA}"`, `RIGHT(A2,9)="${EWA}"`],
  ['type="expression"', `COUNTIF($A2,"*${JAN}*")>0`],
  ['type="expression"', `AND(LEFT($A2, 12) = "${JAN}",$B2="")`],
  ['type="expression"', 'ISNUMBER(SEARCH(","&$A2&",",",Jan,Ewa Mazur,Iga,"))'],
  ['type="expression"', `OR($A2="Iga",$A2="${EWA}")`],
];
async function allMethods() {
  const people = [JAN, EWA, "Adam Nowak", "Jan", "Iga"], rows = [...people, "Razem", "Zamknięte", "Joanna Kot", ""];
  const x14rule = X14RULE.replace(/Kowalski/g, EWA).replace('priority="6"', 'priority="99"').replace(`<xm:f>"${EWA}"</xm:f>`, "").replace("A2:A5", "A2:A12");
  const tail = `${FILTER}<conditionalFormatting sqref="A2:A12">${KINDS.map(([a, f], i) => rule(`${a} dxfId="0" priority="${i + 1}"`, f)).join("")}</conditionalFormatting>${PLAIN}${LISTS}<extLst>${x14rule}${X14LIST}</extLst>`;
  for (const method of METHODS) {
    const z = await buildFile(tail, rows);
    const before = coloredBy(await z.file("xl/worksheets/sheet1.xml").async("string"));
    const r = await anonymize(z, {}, method, people), after = coloredBy(r.sheet);
    if (process.env.OUT) fs.writeFileSync(path.join(process.env.OUT, `anonim-${method}.xlsx`), r.bytes);
    const now = (i) => r.s.rewriteString(rows[i] || "");
    const bad = [];
    for (const [pri, was] of Object.entries(before)) {
      for (let i = 0; i <= 10; i++) {
        const ref = `A${i + 2}`, on = after[pri].has(ref);
        // metody, po których dwie osoby wyglądają tak samo (skrót „Osoba”), mogą pokolorować obie: porównujemy z każdą taką
        const twins = rows.map((_, k) => k).filter((k) => now(k) === now(i)).map((k) => was.has(`A${k + 2}`));
        const emptied = rows[i] && !now(i);
        const ok = emptied ? on === (pri === "3") : twins.includes(on) || (i >= rows.length && on === was.has(ref));
        if (!ok) bad.push(`reguła ${pri} ${ref} „${rows[i]}” → „${now(i)}”: ${was.has(ref)} → ${on}`);
      }
    }
    const left = leftIn(r.parts, /kowalsk|mazur|remontex|\bIga\b|\bJan\b/iu);
    const texts = un(r.sheet);
    check(`metoda „${method}”: bez nazwisk, kontrola czysta, kolory przy tych samych komórkach`, !left.length && !r.report.leaks.length && !bad.length, { left, leaks: r.report.leaks, bad });
    if (method === "remove") check("„Usuń” nie zostawia warunku, który pasuje do wszystkiego", !/SEARCH\("",|text=""|LEN\(""\)|val=""|val="\*+"|=""<|<formula1>""/.test(texts.replace(',$B2="")', ")")), texts.match(/.{30}(?:SEARCH\("",|text=""|LEN\(""\)|val=""|val="\*+"|=""<|<formula1>"").{20}/));
  }
}

// ── pojedyncze miejsca z recenzji ────────────────────────────────────────────
async function places() {
  const dv = (f, attrs = "") => `<dataValidations count="1"><dataValidation type="list" sqref="C2:C5"${attrs}>${f}</dataValidation></dataValidations>`;
  const V = 'xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
  let files = 0;
  const one = async (tail, o, ...rest) => { const r = await anonymize(await buildFile(tail, undefined, o), ...rest); if (process.env.OUT) fs.writeFileSync(path.join(process.env.OUT, `miejsce-${++files}.xlsx`), r.bytes); return { ...r, text: un(r.sheet), left: leftIn(r.parts) }; };
  const jan = session().rewriteString(JAN), ewa = session().rewriteString(EWA);
  const x14f = await one(`<autoFilter ref="A1:C5"><filterColumn colId="0"><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14" ${X14NS}><x14:customFilters><x14:customFilter val="${JAN}"/></x14:customFilters></mc:Choice></mc:AlternateContent></filterColumn></autoFilter>`);
  check("filtr x14:customFilter", !x14f.left.length && x14f.text.includes(`<x14:customFilter val="${jan}"/>`), x14f.left);
  const spaced = await one(dv(`<formula1 xml:space="preserve">" ${JAN}, ${EWA}"</formula1>`));
  check("formuła z atrybutem", !spaced.left.length && spaced.text.includes(`" ${jan}, ${ewa}"`), spaced.left);
  const cfvo = await one(`<conditionalFormatting sqref="B2:B5"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="formula" val="COUNTIF($A$1:$A$10,&quot;${JAN}&quot;)"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>`);
  check("próg skali kolorów (cfvo val)", !cfvo.left.length && cfvo.text.includes(`COUNTIF($A$1:$A$10,"${jan}")`), cfvo.left);
  const other = await one(`<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${V}><v:dataValidations count="1" xmlns:q="http://schemas.microsoft.com/office/excel/2006/main"><v:dataValidation type="list"><v:formula1><q:f>"${JAN},Inny"</q:f></v:formula1><q:sqref>D2:D5</q:sqref></v:dataValidation></v:dataValidations><v:conditionalFormattings><v:conditionalFormatting xmlns:q="http://schemas.microsoft.com/office/excel/2006/main"><v:cfRule type="containsText" priority="1" text="${EWA}"><q:f>NOT(ISERROR(SEARCH("${EWA}",A2)))</q:f></v:cfRule><q:sqref>A2:A5</q:sqref></v:conditionalFormatting></v:conditionalFormattings></ext></extLst>`);
  check("reguły i listy pod innym prefiksem niż x14", !other.left.length && other.text.includes(`"${jan},Inny"`) && other.text.includes(`text="${ewa}"`), other.left);

  const total = TABLE.replace('totalsRowShown="0"', 'totalsRowCount="1"').replace('ref="F1:G4" t', 'ref="F1:G6" t').replace('name="Osoba"/>', `name="Osoba" totalsRowLabel="${JAN}"/>`).replace("</table>", `<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" ${X14NS}><x14:table altText="Tabela: ${EWA}" altTextSummary="${JAN}"/></ext></extLst></table>`);
  for (const method of ["pseudo", "remove"]) {
    const t = await one("<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>", { table: total, foot: JAN }, {}, method);
    const label = (t.parts["xl/tables/table1.xml"].match(/totalsRowLabel="([^"]*)"/) || [])[1], shown = (t.sheet.match(/<c r="F6"[^>]*><is><t>([^<]*)/) || [])[1];
    check(`podpis wiersza sumy jak w komórce, opis tabeli bez nazwisk (${method})`, !t.left.length && !t.report.leaks.length && label === shown && (method === "remove") === (label === undefined), [t.left, label, shown]);
  }
  const rare = await one(`<conditionalFormatting sqref="A2:A5">${rule('type="cellIs" dxfId="0" priority="1" operator="equal"', '"Ola"')}</conditionalFormatting>` + dv(`<formula1>"Żur Qwertowicz,Inny"</formula1>`), {}, {}, "remove", [JAN, EWA, "Żur Qwertowicz", "Ola"]);
  check("„Usuń”: znika też nazwisko spoza słownika i krótkie imię", !/Qwert|"Ola"/.test(rare.text) && rare.text.includes('<formula1>"Inny"</formula1>'), rare.text.match(/<formula1?>[^<]*/g));
  const rareOff = await one(`<conditionalFormatting sqref="A2:A5">${rule('type="cellIs" dxfId="0" priority="1" operator="equal"', '"Żur Qwertowicz"')}</conditionalFormatting>`, {}, { links: false }, "remove", [JAN, "Żur Qwertowicz"]);
  check("„Usuń”: kontrola śladów szuka też usuniętych", rareOff.report.leaks.some((e) => e.kind === "sheetOther"), rareOff.report.leaks);
  // gwiazdki z maskowania („j***@…”) są w SZUKAJ i LICZ.JEŻELI symbolem „dowolny tekst”: reguła łapałaby też „joanna.nowak@firma.pl”
  const mail = await one(`<autoFilter ref="A1:C5"><filterColumn colId="0"><customFilters><customFilter val="*jan@firma.pl*"/></customFilters></filterColumn></autoFilter><conditionalFormatting sqref="A2:A5">${rule('type="expression" dxfId="0" priority="1"', 'OR(COUNTIF(A2,"jan@firma.pl")>0,A2="jan@firma.pl")')}</conditionalFormatting>`);
  check("maska z gwiazdkami nie staje się symbolem wieloznacznym", mail.text.includes('OR(COUNTIF(A2,"j~*~*~*@firma.pl")>0,A2="j***@firma.pl")') && mail.text.includes('val="*j~*~*~*@firma.pl*"'), mail.text.match(/<formula>[^<]*|customFilter val="[^"]*/g));
  const line = await one(dv("<formula1>\"a\"</formula1>", ` prompt="Pyta&#10;${JAN}"`));
  check("nowa linia w podpowiedzi zostaje nową linią", line.sheet.includes(`prompt="Pyta&#10;${jan}"`), line.sheet.match(/prompt="[^"]*"/));

  // lista ponad 255 znaków: tylko pełne pozycje, bez powtórzeń, raport o tym mówi
  const many = Array.from({ length: 28 }, (_, i) => `${["Jan", "Ewa", "Ola", "Iga"][i % 4]} ${["Lis", "Bąk", "Kos", "Żak", "Sak", "Kot", "Dąb"][i >> 2]}`);
  const cut = await one(dv(`<formula1>"${many.join(",")}"</formula1>`), {}, {}, "pseudo", many);
  const items = cut.text.match(/<formula1>"([^"]*)"/)[1].split(","), full = many.map((n) => cut.s.rewriteString(n));
  check("lista ponad 255 znaków: pełne pozycje i wpis w raporcie", items.join(",").length <= 255 && items.length > 15 && items.every((x, i) => x === full[i]) && (cut.report.cutLists || []).join() === "Dane", [items.join(",").length, cut.report.cutLists]);
  const fits = await one(dv(`<formula1>"${JAN},${EWA}"</formula1>`));
  check("krótka lista: raport nic nie dopisuje", !fits.report.cutLists);

  // arkusz nazwany nazwiskiem; łącza wyłączone, więc ślady zostają i kontrola ma je pokazać
  const DESC = `<definedName name="lista" comment="Kowalski">Kowalski!$A$2</definedName><definedName name="b" description="${EWA}" help="${JAN}">1</definedName>`;
  const VIEW = `<customWorkbookViews><customWorkbookView name="${JAN} — widok" guid="{0000000E-1111-4222-8333-444444444444}" windowWidth="1" windowHeight="1" activeSheetId="1"/><customWorkbookView name="${EWA} — widok" guid="{0000000F-1111-4222-8333-444444444444}" windowWidth="1" windowHeight="1" activeSheetId="1"/></customWorkbookViews>`;
  const table = TABLE.replace(EWA, "Kowalski").replace(`IF(F2="${JAN}",1,0)`, "COUNTA(Kowalski!A1)");
  const o = { sheetName: "Kowalski", names: DESC, views: VIEW, table };
  const off = await one(`<conditionalFormatting sqref="A2:A5">${rule('type="cellIs" dxfId="0" priority="1" operator="equal"', '"Kowalski"')}</conditionalFormatting><tableParts count="1"><tablePart r:id="rId1"/></tableParts>`, o, { links: false });
  const at = (label) => off.report.leaks.filter((e) => (e.label || e.kind) === label).flatMap((e) => e.items.map((i) => i.term));
  check("arkusz „Kowalski” nie ukrywa śladu w filtrze tabeli, regule i opisach nazw", at("xl/tables/table1.xml").includes("Kowalski") && at("sheetOther").includes("Kowalski") && ["Kowalski", EWA, JAN].every((x) => at("definedNameValue").includes(x)) && at("customView").length === 2, off.report.leaks);
  const names = await one(`<conditionalFormatting sqref="A2:A5">${rule('type="expression" dxfId="0" priority="1"', "A2=Kowalski!$B$1")}</conditionalFormatting>`, { ...o, names: '<definedName name="lista">Kowalski!$A$2</definedName>', views: "", asks: "x", table: TABLE.replace(EWA, "x").replace(`IF(F2="${JAN}",1,0)`, "COUNTA(Kowalski!A1)") }, { links: false });
  check("sama nazwa arkusza w formule to nie ślad danych", !names.report.leaks.length, names.report.leaks);
  for (const method of ["pseudo", "redact", "remove"]) {
    const on = await one("", { names: DESC.replace(/ comment="Kowalski"/, "").replace("Kowalski!", "Dane!"), views: VIEW, table: TABLE }, {}, method);
    const views = [...un(on.parts["xl/workbook.xml"]).matchAll(/<customWorkbookView name="([^"]*)"/g)].map((m) => m[1]);
    check(`opisy nazw i widoki niestandardowe bez nazwisk, nazwy widoków różne (${method})`, !on.left.length && !on.report.leaks.length && new Set(views).size === 2 && views.every(Boolean), [on.left, views]);
  }
}

(async () => {
  const r = await anonymize(await buildFile());
  if (process.env.OUT) fs.writeFileSync(path.join(process.env.OUT, "anonim-wszystko.xlsx"), r.bytes);
  const jan = r.s.rewriteString(JAN), ewa = r.s.rewriteString(EWA), sheet = un(r.sheet);
  const left = leftIn(r.parts);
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

  await allMethods();
  await places();
  if (fails.length) { console.error(`✗ anonymize-rules: ${fails.length} nie przeszło`); process.exit(1); }
  console.log("✓ anonymize-rules");
})();
