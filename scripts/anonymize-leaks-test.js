// anonymize-leaks-test.js — kontrola śladów po anonimizacji (app/anonymize-zip.js), miejsce po miejscu, bez przeglądarki.
//   node scripts/anonymize-leaks-test.js
// TO NIE MOŻE SIĘ STAĆ: kontrola mówi „czysto”, a nazwisko, numer albo data dalej jest w pliku. Miejsca (każde ma test niżej):
//  1. komórki: tekst, tekst w kawałkach, liczba (także zapis 4.4E10), komórka bez adresu, inny zapis XML (apostrofy, CDATA, komentarz),
//  2. formuły komórek: stała, stała sklejana &, odwołanie do innego pliku; formuła zwykła i tablicowa,
//  3. tabela napisów: tekst bez komórki (także gdy to samo nazwisko jest w nagłówku), zapis fonetyczny,
//  4. arkusz poza komórkami: nagłówek i stopka (także rozcięte kodem &B), hiperłącze, lista wyboru, reguła, filtr, scenariusz,
//  5. tekst w kawałkach: notatka, rysunek, kształt, wykres, VML; komentarz wątkowy i autorzy,
//  6. właściwości: core, app (firma, menedżer), custom, core pod inną nazwą (.psmdcp), miniatura strony,
//  7. skoroszyt: ścieżka pliku, „zarezerwował”, treść i opisy nazw, widoki,
//  8. nazwy arkuszy, zakresów, tabel i kolumn: zostają, ale raport je wymienia (także „JanKowalski2”),
//  9. relacje i łącza: mailto, ścieżka z %C5%84, łącza do innych plików, nazwy części i komentarz archiwum,
// 10. pamięć przestawna (tekst, liczba, data), filtry i formuły tabel, historia zmian,
// 11. części, których nie da się czytać wprost: UTF-16, osadzony plik Office, Power Query, ustawienia drukarki; nieczytelne dają uwagę,
// 12. inny zapis tej samej danej: 600-123-456, +48600123456, PL + NIP, NFD, twarda spacja, miękki łącznik,
// 13. dana usunięta metodą „Usuń” (liczba, data) albo ukryta w dłuższej komórce nie trafia na listę szukanych.
// Dla każdego miejsca sprawdzamy też to samo z niewinnym słowem: kontrola nie może wtedy nic zgłosić.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const root = path.join(__dirname, "..");
const JSZip = require(path.join(root, "lib", "jszip.min.js"));
const SwbAnon = require("../app/anonymize-core.js");
const { DOMParser } = require("./mini-dom.js");

const colName = (c) => { let s = ""; for (let n = c + 1; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const cellOf = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { r: +m[2] - 1, c: [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 }; };
const app = vm.createContext({ console, JSZip, DOMParser, TextEncoder, TextDecoder, Uint8Array, atob, XLSX: { utils: { decode_cell: cellOf, encode_cell: ({ r, c }) => colName(c) + (r + 1) } } });
for (const f of ["xlsx-patch.js", "anonymize-zip.js"]) vm.runInContext(fs.readFileSync(path.join(root, "app", f), "utf8"), app);

const fails = [];
let count = 0;
const check = (name, ok, got) => { count++; if (!ok) { fails.push(name); console.log(`✗ ${name} — ${JSON.stringify(got)}`); } else if (process.env.VERBOSE) console.log(`✓ ${name}`); };

// ── plik bazowy ──────────────────────────────────────────────────────────────
const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const rels = (...list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.join("")}</Relationships>`;
const rel = (id, type, target, mode = "") => `<Relationship Id="${id}" Type="${RNS}/${type}" Target="${target}"${mode}/>`;
const sheet = (rows, tail = "") => `${HEAD}<worksheet xmlns="${NS}" xmlns:r="${RNS}"><sheetData>${rows}</sheetData>${tail}</worksheet>`;
const workbook = (inner = "", name = "Dane", before = "") => `${HEAD}<workbook xmlns="${NS}" xmlns:r="${RNS}">${before}<sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets>${inner}</workbook>`;
const ROWS = '<row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>12</v></c></row>';
const sst = (...si) => `${HEAD}<sst xmlns="${NS}">${["<t>Osoba</t>", "<t>Osoba 001</t>", ...si].map((x) => `<si>${x}</si>`).join("")}</sst>`;
const BASE = {
  "[Content_Types].xml": `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
  "_rels/.rels": rels(rel("rId1", "officeDocument", "xl/workbook.xml")),
  "xl/workbook.xml": workbook(),
  "xl/_rels/workbook.xml.rels": rels(rel("rId1", "worksheet", "worksheets/sheet1.xml"), rel("rId2", "sharedStrings", "sharedStrings.xml")),
  "xl/worksheets/sheet1.xml": sheet(ROWS),
  "xl/sharedStrings.xml": sst(),
};
const S1 = "xl/worksheets/sheet1.xml", SST = "xl/sharedStrings.xml", WB = "xl/workbook.xml";
// Czyszczenie wyłączone: ślad na pewno zostaje, więc o wyniku decyduje sama kontrola.
const OFF = { metadata: false, notes: "keep", headersFooters: "keep", formulaCache: false, charts: false, pivots: false, links: false, sharedStrings: false };

function session(values = [["person", "Jan Kowalski"]], method = "redact") {
  const s = SwbAnon.createSession({ seed: 5, methods: { person: "pseudo" } });
  for (const [type, v] of values) s.replaceWholeCell(type, v, method);
  s.freezeKnown();
  return s;
}
async function zipOf(files) {
  const z = new JSZip();
  for (const [p, x] of Object.entries({ ...BASE, ...files })) if (x !== null) z.file(p, x);
  return z;
}
async function report(files, { s = session(), opts = OFF, ctx = {}, comment } = {}) {
  const z = await zipOf(files);
  const bytes = await z.generateAsync({ type: "uint8array", comment });
  const out = await app.swbAnonCleanZip(bytes, s, opts, { personMethod: "pseudo", ...ctx });
  return { ...out.report, bytes: out.bytes };
}
const termsOf = (list) => list.flatMap((e) => e.items.map((i) => i.term));

// place(nazwa, (n) => części pliku): z nazwiskiem kontrola ma je znaleźć (jako dane), z obojętnym słowem milczeć.
async function place(name, make, o = {}) {
  const hit = await report(await make("Kowalski"), o), miss = await report(await make("Zielonka"), o);
  const list = o.structural ? hit.structural : hit.leaks;
  check(`${name}: ślad znaleziony`, termsOf(list).some((t) => /^(jan[\s._-]+)?kowalski$/i.test(t)) && (!o.where || list.some(o.where)), { leaks: hit.leaks, structural: hit.structural });
  if (o.structural) check(`${name}: to nazwa, nie dane`, !hit.leaks.length, hit.leaks);
  check(`${name}: bez fałszywego alarmu`, !miss.leaks.length && !miss.structural.length, [miss.leaks, miss.structural]);
}
const cut = (n) => [n.slice(0, 4), n.slice(4)];
const runs = (n, p = "") => cut(n).map((x) => `<${p}r><${p}rPr><${p}b/></${p}rPr><${p}t>${x}</${p}t></${p}r>`).join("");
const row3 = (c) => sheet(`${ROWS}<row r="3">${c}</row>`);
const at = (ref) => (e) => e.kind === "cells" && e.items.some((i) => i.refs.some((r) => r.ref === ref));
const utf16 = (s) => { const b = new Uint8Array(2 + s.length * 2); b.set([0xff, 0xfe]); for (let i = 0; i < s.length; i++) { b[2 + 2 * i] = s.charCodeAt(i) & 255; b[3 + 2 * i] = s.charCodeAt(i) >> 8; } return b; };

async function cells() {
  await place("komórka: tekst z tabeli napisów", (n) => ({ [S1]: row3('<c r="A3" t="s"><v>2</v></c>'), [SST]: sst(`<t>Pan ${n}</t>`) }), { where: at("A3") });
  await place("komórka: napis w kawałkach", (n) => ({ [S1]: row3('<c r="A3" t="s"><v>2</v></c>'), [SST]: sst(runs(n)) }), { where: at("A3") });
  await place("komórka: tekst wpisany wprost, w kawałkach", (n) => ({ [S1]: row3(`<c r="A3" t="inlineStr"><is>${runs(n)}</is></c>`) }), { where: at("A3") });
  await place("komórka: tekst wprost z zapisem fonetycznym", (n) => ({ [S1]: row3(`<c r="A3" t="inlineStr"><is><t>${n}</t><rPh sb="0" eb="1"><t>ABC</t></rPh></is></c>`) }), { where: at("A3") });
  await place("komórka: wynik formuły", (n) => ({ [S1]: row3(`<c r="A3" t="str"><f>A2</f><v>${n}</v></c>`) }), { where: at("A3") });
  await place("komórka bez adresu", (n) => ({ [S1]: sheet(`${ROWS}<row><c t="inlineStr"><is><t>x</t></is></c><c t="inlineStr"><is><t>${n}</t></is></c></row>`) }), { where: at("B3") });
  await place("komórka: apostrofy w XML", (n) => ({ [S1]: row3("<c r='A3' t='s'><v>2</v></c>"), [SST]: sst(`<t>${n}</t>`) }), { where: at("A3") });
  await place("komórka: CDATA", (n) => ({ [S1]: row3(`<c r="A3" t="inlineStr"><is><t><![CDATA[${n}]]></t></is></c>`) }), { where: at("A3") });
  await place("komórka: tekst przecięty komentarzem XML", (n) => ({ [S1]: row3(`<c r="A3" t="inlineStr"><is><t>${cut(n).join("<!-- x -->")}</t></is></c>`) }), { where: at("A3") });
  await place("komentarz XML", (n) => ({ [S1]: `${sheet(ROWS)}<!-- ${n} -->` }));
  await place("komórka: znaki zapisane kodem", (n) => ({ [S1]: row3(`<c r="A3" t="inlineStr"><is><t>&#x${n.charCodeAt(0).toString(16)};${n.slice(1)}</t></is></c>`) }), { where: at("A3") });
  await place("arkusz z prefiksem i obcą przestrzenią domyślną", (n) => ({ [S1]: `${HEAD}<x:worksheet xmlns:x="${NS}" xmlns="urn:inne"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>${n}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>` }));

  await place("formuła: stała tekstowa", (n) => ({ [S1]: row3(`<c r="A3"><f>IF(A2="Jan ${n}",1,0)</f><v>0</v></c>`) }), { where: at("A3") });
  await place("formuła: stała sklejana &", (n) => ({ [S1]: row3(`<c r="A3"><f>"${cut(n).join('"&amp;"')}"</f><v>0</v></c>`) }), { where: at("A3") });
  await place("formuła tablicowa z atrybutami", (n) => ({ [S1]: row3(`<c r="A3"><f t="array" ref="A3:A3" aca="1">SUM(--(A1:A2="${n}"))</f><v>0</v></c>`) }), { where: at("A3") });
  await place("formuła: arkusz z innego pliku", (n) => ({ [S1]: row3(`<c r="A3"><f>[1]${n}!A1</f><v>0</v></c>`) }), { where: at("A3") });
  const own = { [WB]: workbook("", "Raport Kowalski"), [S1]: row3("<c r=\"A3\"><f>'Raport Kowalski'!A1</f><v>0</v></c>") };
  const ownRep = await report(own);
  check("formuła: nazwa własnego arkusza to nie dane, ale raport wymienia ją przy nazwach", !ownRep.leaks.length && termsOf(ownRep.structural).includes("Kowalski"), ownRep);

  await place("tabela napisów: tekst bez komórki", (n) => ({ [SST]: sst(`<t>${n}</t>`) }));
  await place("tabela napisów: tekst bez komórki, w kawałkach", (n) => ({ [SST]: sst(runs(n)) }));
  await place("tabela napisów: zapis fonetyczny", (n) => ({ [S1]: row3('<c r="A3" t="s"><v>2</v></c>'), [SST]: sst(`<t>ok</t><rPh sb="0" eb="1"><t>${n}</t></rPh>`) }));
  const head = await report({ [S1]: row3('<c r="A3" t="s"><v>2</v></c>'), [SST]: sst("<t>Kowalski</t>", "<t>stare: Kowalski</t>") }, { ctx: { headerCells: new Set(["Dane!A3"]) } });
  check("nagłówek z nazwiskiem nie zasłania starego napisu bez komórki", head.leaks.some((e) => /sharedStrings/.test(e.label)) && termsOf(head.structural).includes("Kowalski"), head);
}

async function sheetParts() {
  const tail = (t) => ({ [S1]: sheet(ROWS, t) });
  const hf = (x) => tail(`<headerFooter><oddHeader>${x}</oddHeader></headerFooter>`);
  await place("nagłówek wydruku", (n) => hf(`&amp;L&amp;B${n}&amp;R&amp;P`));
  await place("nagłówek wydruku rozcięty kodem formatu", (n) => hf(`&amp;L${cut(n).join("&amp;B")}`));
  await place("nagłówek wydruku rozcięty czcionką", (n) => hf(`&amp;C${cut(n).join('&amp;"Arial,Bold"&amp;12')}`));
  await place("hiperłącze: podpis", (n) => tail(`<hyperlinks><hyperlink ref="A1" location="Dane!A1" tooltip="${n}"/></hyperlinks>`));
  await place("lista wyboru", (n) => tail(`<dataValidations><dataValidation type="list" sqref="A2"><formula1>"${n},Inny"</formula1></dataValidation></dataValidations>`));
  await place("reguła kolorów", (n) => tail(`<conditionalFormatting sqref="A2"><cfRule type="expression" priority="1"><formula>A2="${n}"</formula></cfRule></conditionalFormatting>`));
  await place("filtr arkusza", (n) => tail(`<autoFilter ref="A1:A2"><filterColumn colId="0"><filters><filter val="${n}"/></filters></filterColumn></autoFilter>`));
  await place("scenariusz", (n) => tail(`<scenarios><scenario name="plan" user="${n}"><inputCells r="A1" val="1"/></scenario></scenarios>`));
  await place("apostrofy w atrybucie", (n) => tail(`<autoFilter ref='A1:A2'><filterColumn colId='0'><filters><filter val='${n}'/></filters></filterColumn></autoFilter>`));
}

async function split() {
  const C1 = "xl/comments1.xml";
  const note = (t) => ({ [C1]: `${HEAD}<comments xmlns="${NS}"><authors><author>x</author></authors><commentList><comment ref="A1" authorId="0"><text>${t}</text></comment></commentList></comments>` });
  await place("notatka", (n) => note(`<r><t>${n}</t></r>`));
  await place("notatka w kawałkach", (n) => note(runs(n)));
  await place("notatka: spacja w osobnym kawałku", (n) => note(["Jan", " ", n].map((x) => `<r><t xml:space="preserve">${x}</t></r>`).join("")));
  await place("notatka w kawałkach, XML z wcięciami", (n) => note(`\n  ${cut(n).map((x) => `<r>\n    <rPr>\n      <b/>\n    </rPr>\n    <t>${x}</t>\n  </r>`).join("\n  ")}\n`));
  const short = await report(note(["Ewa", " ", "Lis"].map((x) => `<r><t xml:space="preserve">${x}</t></r>`).join("")), { s: session([["person", "Ewa Lis"]]) });
  check("notatka: krótkie nazwisko w kawałkach", termsOf(short.leaks).includes("Ewa Lis"), short.leaks);
  const phone = await report(note(["600 1", "23 456"].map((x) => `<r><t>${x}</t></r>`).join("")), { s: session([["phone", "600 123 456"]]) });
  check("notatka: telefon w kawałkach", termsOf(phone.leaks).length > 0, phone.leaks);
  await place("autor notatki", (n) => ({ [C1]: `${HEAD}<comments xmlns="${NS}"><authors><author>${n}</author></authors><commentList/></comments>` }));
  await place("komentarz wątkowy", (n) => ({ "xl/threadedComments/threadedComment1.xml": `${HEAD}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1"><text>${n}</text></threadedComment></ThreadedComments>` }));
  await place("osoby w komentarzach", (n) => ({ "xl/persons/person.xml": `${HEAD}<personList><person displayName="${n}" id="{1}"/></personList>` }));
  const para = (n) => `<a:p><a:pPr algn="l"/>${runs(n, "a:")}<a:endParaRPr lang="pl"/></a:p>`;
  await place("rysunek: kształt z tekstem w kawałkach", (n) => ({ "xl/drawings/drawing1.xml": `${HEAD}<xdr:wsDr xmlns:xdr="urn:x" ${A_NS}><xdr:sp><xdr:txBody><a:p><a:r><a:t>Tytuł</a:t></a:r></a:p>${para(n)}<a:p><a:r><a:t>Koniec</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:wsDr>` }));
  await place("rysunek: opis obrazka", (n) => ({ "xl/drawings/drawing1.xml": `${HEAD}<xdr:wsDr xmlns:xdr="urn:x"><xdr:cNvPr id="2" name="Obraz 1" descr="${n}"/></xdr:wsDr>` }));
  await place("wykres: tytuł w kawałkach", (n) => ({ "xl/charts/chart1.xml": `${HEAD}<c:chartSpace xmlns:c="urn:c" ${A_NS}><c:chart><c:title><c:tx><c:rich>${para(n)}</c:rich></c:tx></c:title></c:chart></c:chartSpace>` }));
  await place("wykres: pamięć etykiet", (n) => ({ "xl/charts/chart1.xml": `${HEAD}<c:chartSpace xmlns:c="urn:c"><c:strCache><c:pt idx="0"><c:v>${n}</c:v></c:pt></c:strCache></c:chartSpace>` }));
  await place("pole tekstowe VML w kawałkach", (n) => ({ "xl/drawings/vmlDrawing1.vml": `<xml xmlns:v="urn:v"><v:shape><v:textbox><div style='text-align:left'><font face="Arial">${cut(n).join('</font><font face="Arial" color="red">')}</font></div></v:textbox></v:shape></xml>` }));
  await place("SmartArt w kawałkach", (n) => ({ "xl/diagrams/data1.xml": `${HEAD}<dgm:dataModel xmlns:dgm="urn:d" ${A_NS}><dgm:t>${para(n)}</dgm:t></dgm:dataModel>` }));
  const apart = await report({ "xl/drawings/drawing1.xml": `${HEAD}<x ${A_NS}><a:p><a:r><a:t>Kowal</a:t></a:r></a:p><a:p><a:r><a:t>ski stok</a:t></a:r></a:p></x>` });
  check("osobne akapity nie sklejają się w nazwisko", !apart.leaks.length, apart.leaks);
}

async function props() {
  const CORE = (n) => `${HEAD}<cp:coreProperties xmlns:cp="urn:cp" xmlns:dc="urn:dc"><dc:creator>${n}</dc:creator><cp:lastModifiedBy>${n}</cp:lastModifiedBy></cp:coreProperties>`;
  const APP = (x) => `${HEAD}<Properties xmlns="urn:p"><Application>Microsoft Excel</Application><TitlesOfParts><vt:vector xmlns:vt="urn:v"><vt:lpstr>Dane</vt:lpstr></vt:vector></TitlesOfParts>${x}</Properties>`;
  await place("właściwości: autor", (n) => ({ "docProps/core.xml": CORE(n) }));
  await place("właściwości: firma", (n) => ({ "docProps/app.xml": APP(`<Company>${n} sp. z o.o.</Company>`) }));
  await place("właściwości: menedżer", (n) => ({ "docProps/app.xml": APP(`<Manager>Jan ${n}</Manager>`) }));
  await place("właściwości: lista nazw arkuszy", (n) => ({ "docProps/app.xml": APP("").replace("<vt:lpstr>Dane<", `<vt:lpstr>${n}<`) }), { structural: true });
  await place("właściwości własne", (n) => ({ "docProps/custom.xml": `${HEAD}<Properties><property name="Opiekun"><vt:lpwstr xmlns:vt="urn:v">${n}</vt:lpwstr></property></Properties>` }));
  await place("właściwości pod nazwą .psmdcp", (n) => ({ "package/services/metadata/core-properties/a1.psmdcp": CORE(n) }));
  const P = "package/services/metadata/core-properties/a1.psmdcp";
  const cleaned = await report({ [P]: CORE("Zenon Obcy"), "docProps/thumbnail.jpeg": new Uint8Array([255, 216, 255, 224, 0, 16]), "_rels/.rels": rels(rel("rId1", "officeDocument", "xl/workbook.xml"), rel("rId2", "metadata/thumbnail", "docProps/thumbnail.jpeg")) }, { opts: {} });
  const z = await JSZip.loadAsync(cleaned.bytes);
  check("czyszczenie właściwości obejmuje .psmdcp i miniaturę pierwszej strony", !/Obcy/.test(await z.file(P).async("string")) && !z.file("docProps/thumbnail.jpeg") && !/thumbnail/.test(await z.file("_rels/.rels").async("string")), Object.keys(z.files));
  const thumb = await report({ "docProps/thumbnail.jpeg": new Uint8Array([255, 216, 255, 224, 0, 16]) });
  check("miniatura strony, która zostaje, daje uwagę o obrazach", thumb.warnings.includes("images"), thumb.warnings);
}

async function book() {
  await place("skoroszyt: ścieżka pliku", (n) => ({ [WB]: workbook("", "Dane", `<x15ac:absPath xmlns:x15ac="urn:x" url="C:\\Users\\${n}\\Dokumenty\\"/>`) }));
  await place("skoroszyt: „zarezerwował”", (n) => ({ [WB]: workbook("", "Dane", `<fileSharing readOnlyRecommended="1" userName="${n}"/>`) }));
  await place("skoroszyt: rozszerzenia", (n) => ({ [WB]: workbook(`<extLst><ext uri="{1}"><x:y xmlns:x="urn:x" opis="${n}"/></ext></extLst>`) }));
  await place("treść nazwy", (n) => ({ [WB]: workbook(`<definedNames><definedName name="kto">"${n}"</definedName></definedNames>`) }));
  await place("opis nazwy", (n) => ({ [WB]: workbook(`<definedNames><definedName name="kto" comment="${n}">Dane!$A$1</definedName></definedNames>`) }));
  await place("widok niestandardowy", (n) => ({ [WB]: workbook(`<customWorkbookViews><customWorkbookView name="${n}" guid="{1}"/></customWorkbookViews>`) }));
  await place("nazwa arkusza", (n) => ({ [WB]: workbook("", `Karta ${n}`) }), { structural: true });
  await place("nazwa arkusza bez odstępów, z numerem", (n) => ({ [WB]: workbook("", `Jan${n}2`) }), { structural: true });
  await place("nazwa zakresu", (n) => ({ [WB]: workbook(`<definedNames><definedName name="lista_${n}">Dane!$A$1</definedName></definedNames>`) }), { structural: true });
  const table = (name, col, more = "") => ({ "xl/tables/table1.xml": `${HEAD}<table xmlns="${NS}" id="1" name="T1" displayName="${name}" ref="A1:A2">${more}<tableColumns count="1"><tableColumn id="1" name="${col}"/></tableColumns></table>` });
  await place("nazwa tabeli", (n) => table(`Tabela${n}`, "Osoba"), { structural: true });
  await place("nazwa kolumny tabeli", (n) => table("T1", n), { structural: true });
  await place("filtr tabeli", (n) => table("T1", "Osoba", `<autoFilter ref="A1:A2"><filterColumn colId="0"><filters><filter val="${n}"/></filters></filterColumn></autoFilter>`));
}

async function linksAndCaches() {
  const R1 = "xl/worksheets/_rels/sheet1.xml.rels", EXT = ' TargetMode="External"';
  await place("relacje: mailto", (n) => ({ [R1]: rels(rel("rId1", "hyperlink", `mailto:jan.${n.toLowerCase()}@firma.pl`, EXT)) }));
  await place("relacje: ścieżka pliku bez odstępów", (n) => ({ [R1]: rels(rel("rId1", "hyperlink", `file:///C:/Umowa${n}2024.xlsx`, EXT)) }));
  const pct = await report({ [R1]: rels(rel("rId1", "hyperlink", "https://x.pl/?q=Kami%C5%84ski", EXT)) }, { s: session([["person", "Adam Kamiński"]]) });
  check("relacje: polskie litery zapisane procentami", termsOf(pct.leaks).includes("Kamiński"), pct.leaks);
  await place("łącze do innego pliku", (n) => ({ "xl/externalLinks/externalLink1.xml": `${HEAD}<externalLink><externalBook><sheetNames><sheetName val="${n}"/></sheetNames></externalBook></externalLink>` }));
  await place("nazwa części w archiwum", (n) => ({ [`xl/media/Jan ${n}.png`]: new Uint8Array([137, 80, 78, 71, 0]) }));
  const zc = await report({}, { comment: "przygotował Jan Kowalski" });
  check("komentarz archiwum", termsOf(zc.leaks).includes("Jan Kowalski"), zc.leaks);
  await place("pamięć przestawna: tekst", (n) => ({ "xl/pivotCache/pivotCacheRecords1.xml": `${HEAD}<pivotCacheRecords><r><s v="${n}"/></r></pivotCacheRecords>` }));
  await place("pamięć przestawna: kto odświeżył", (n) => ({ "xl/pivotCache/pivotCacheDefinition1.xml": `${HEAD}<pivotCacheDefinition refreshedBy="${n}"/>` }));
  await place("historia zmian", (n) => ({ "xl/revisions/revisionLog1.xml": `${HEAD}<revisions><rcc><oc r="A1" t="inlineStr"><is>${runs(n)}</is></oc></rcc></revisions>` }));
  await place("rozszerzenie sieciowe z zapisem \\uXXXX", (n) => ({ "xl/webextensions/webextension1.xml": `${HEAD}<we><property name="d" value="{&quot;k&quot;:&quot;\\u00${n.charCodeAt(0).toString(16)}${n.slice(1)}&quot;}"/></we>` }));
}

async function opaque() {
  await place("część w UTF-16", (n) => ({ "customXml/item1.xml": utf16(`<?xml version="1.0" encoding="utf-16"?><a>${n}</a>`) }));
  const inner = async (n) => (await zipOf({ [S1]: row3(`<c r="A3" t="inlineStr"><is>${runs(n)}</is></c>`) })).generateAsync({ type: "uint8array", compression: "DEFLATE" });
  await place("osadzony skoroszyt", async (n) => ({ "xl/embeddings/Microsoft_Excel_Sheet1.xlsx": await inner(n) }));
  const mashup = async (n) => {
    const z = new JSZip();
    z.file("Formulas/Section1.m", `let a = File.Contents("C:\\Users\\${n}\\a.xlsx") in a`);
    const pkg = await z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    const all = Buffer.concat([Buffer.from([0, 0, 0, 0]), Buffer.from(Uint32Array.of(pkg.length).buffer), Buffer.from(pkg), Buffer.from([4, 0, 0, 0, 1, 2, 3, 4])]);
    return { "customXml/item1.xml": utf16(`<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">${all.toString("base64")}</DataMashup>`) };
  };
  await place("zapytanie Power Query", mashup);
  await place("ustawienia drukarki", (n) => ({ "xl/printerSettings/printerSettings1.bin": new Uint8Array([1, 4, 0, 6, ...utf16(`\\\\PC-${n}\\HP`).slice(2), 0, 0]) }));
  const bin = await report({ "xl/model/item.data": new Uint8Array([1, 0, 2, 0, 3]) });
  check("część nie do odczytania daje uwagę", bin.warnings.includes("embedded"), bin.warnings);
  const printer = await report({ "xl/printerSettings/printerSettings1.bin": new Uint8Array([1, 0, 2, 0, 3]) });
  check("zwykłe ustawienia drukarki uwagi nie dają", !printer.warnings.length && !printer.leaks.length, printer);
  await place("część z błędnym kodem znaku", (n) => ({ "customXml/item2.xml": `<a>&#99999999; ${n}</a>` }));
  const lost = await report({ "xl/_rels/workbook.xml.rels": rels() });
  check("arkusz, którego nie da się znaleźć, daje uwagę", lost.warnings.includes("unresolvedSheets"), lost.warnings);
}

async function forms() {
  const cellText = (t, type = "inlineStr") => ({ [S1]: row3(type === "n" ? `<c r="A3"><v>${t}</v></c>` : `<c r="A3" t="inlineStr"><is><t>${t}</t></is></c>`) });
  const found = async (name, value, text, type) => {
    const r = await report(cellText(text, type), { s: session([value]) });
    check(`inny zapis: ${name}`, r.leaks.some(at("A3")), [r.leaks, text]);
  };
  await found("telefon z kreskami", ["phone", "600 123 456"], "600-123-456");
  await found("telefon z numerem kraju", ["phone", "600 123 456"], "tel. +48600123456");
  await found("telefon bez numeru kraju", ["phone", "+48 600 123 456"], "600123456");
  await found("NIP z PL", ["nip", "526-104-08-28"], "PL5261040828");
  await found("konto bez odstępów i PL", ["iban", "PL61 1090 1014 0000 0712 1981 2874"], "61109010140000071219812874");
  await found("PESEL jako liczba w zapisie naukowym", ["pesel", "44051401359"], "4.4051401359E10", "n");
  await found("nazwisko w NFD", ["person", "Adam Kamiński"], "Kamiński".normalize("NFD"));
  await found("twarda spacja", ["person", "Ewa Lis"], "Ewa\u00a0Lis");
  await found("miękki łącznik w środku", ["person", "Jan Kowalski"], "Kowal\u00adski");
  await found("nowa linia zapisana _x000a_", ["person", "Ewa Lis"], "Ewa_x000a_Lis");
  await found("nazwisko dwuczłonowe ze spacją", ["person", "Anna Kowalska-Nowak"], "Kowalska Nowak");
  const quiet = async (name, value, text, type) => { const r = await report(cellText(text, type), { s: session([value]) }); check(`bez alarmu: ${name}`, !r.leaks.length, r.leaks); };
  await quiet("dłuższy numer zawierający telefon", ["phone", "600 123 456"], "9600123456789");
  await quiet("nazwisko w środku innego słowa", ["person", "Jan Nowak"], "Nowakowski");

  // dane usunięte: kontrola musi wiedzieć, czego szukać
  const gone = async (name, value, method, text, type) => { const r = await report(cellText(text, type), { s: session([value], method) }); check(`szukane po „${method}”: ${name}`, r.leaks.some(at("A3")), r.leaks); };
  await gone("PESEL wpisany liczbą", ["pesel", 44051401359], "remove", "44051401359");
  await gone("NIP wpisany liczbą", ["nip", 5261040828], "remove", "526-104-08-28");
  const born = new Date(1985, 2, 12);
  for (const m of ["remove", "shift", "generalize", "fake"]) {
    const r = await report({ "xl/pivotCache/pivotCacheRecords1.xml": `${HEAD}<pivotCacheRecords><r><d v="1985-03-12T00:00:00"/></r></pivotCacheRecords>` }, { s: session([["dob", born]], m) });
    check(`data urodzenia w pamięci przestawnej (${m})`, r.leaks.length === 1, r.leaks);
  }
  await gone("data zapisana tekstem", ["dob", born], "shift", "ur. 12.03.1985");
  await gone("nazwisko z dłuższej komórki", ["person", "Jan Kowalski, brygada 2, zmiana nocna"], "pseudo", "Kowalski");
}

(async () => {
  const clean = await report({});
  check("czysty plik: czysto, bez uwag", !clean.leaks.length && !clean.structural.length && !clean.warnings.length && clean.partsChecked === 6, clean);
  // numery stylów, wierszy i napisów to nie dane
  const nums = await report({ [S1]: sheet('<row r="123" spans="1:3"><c r="A123" s="123" t="s"><v>1</v></c><c r="B123"><f t="shared" ref="B123:B124" si="123">A1</f><v>1</v></c></row>') }, { s: session([["custom", "123"]]) });
  check("numer wiersza, stylu i formuły to nie ślad", !nums.leaks.length, nums.leaks);
  await cells();
  await sheetParts();
  await split();
  await props();
  await book();
  await linksAndCaches();
  await opaque();
  await forms();
  if (fails.length) { console.error(`✗ anonymize-leaks: ${fails.length} z ${count} nie przeszło`); process.exit(1); }
  console.log(`✓ anonymize-leaks: ${count} sprawdzeń`);
})();
