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
// 14. plik po czyszczeniu (opcje domyślne) jest cały: każda część to poprawny XML, żaden używany napis nie znika, nazwy kolumn zostają,
//     także gdy plik ma inny zapis XML (apostrofy, <a></a>, UTF-16, prefiksy); autor, firma, podpis cyfrowy i miniatura naprawdę znikają.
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

// Czy XML jest domknięty: każdy znacznik ma parę, a poza znacznikami nie ma gołych < i &.
function broken(xml) {
  const stack = [];
  const rest = xml.replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>/g, "").replace(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/g, (m, close, name, a, single) => {
    if (close) { if (stack.pop() !== name) stack.push(`!${name}`); } else if (!single) stack.push(name);
    return "";
  });
  return stack.length ? stack.join(">") : /[<]|&(?!(?:#\d+|#x[\da-f]+|\w+);)/i.test(rest) ? rest.slice(0, 80) : "";
}
// Zapis z domyślnym czyszczeniem: raport, tekst części po czyszczeniu i sprawdzenie, że każda część jest poprawna.
async function saved(name, files, o = {}) {
  const r = await report(files, { opts: {}, ...o });
  const z = await JSZip.loadAsync(r.bytes);
  const text = {};
  for (const p of Object.keys(z.files)) if (/\.(?:xml|rels|psmdcp|vml)$/i.test(p) && !/^customXml/.test(p)) text[p] = await z.file(p).async("string");
  const bad = Object.entries(text).map(([p, x]) => [p, broken(x)]).filter((x) => x[1]);
  check(`${name}: plik po czyszczeniu to poprawny XML`, !bad.length, bad);
  return { ...r, z, text };
}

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

  await place("formuła: CONCATENATE z kawałków", (n) => ({ [S1]: row3(`<c r="A3"><f>CONCATENATE("${cut(n).join('","')}")</f><v>0</v></c>`) }), { where: at("A3") });
  await place("formuła: _xlfn.CONCAT z kawałków obok adresu", (n) => ({ [S1]: row3(`<c r="A3"><f>_xlfn.CONCAT(A1,"${cut(n).join('", "')}",B1)</f><v>0</v></c>`) }), { where: at("A3") });
  const near = await report({ [WB]: workbook("", "Raport Kowalski"), [S1]: row3("<c r=\"A3\"><f>IF('Raport Kowalski'!A1=\"a\"&amp;\"b\",1,0)</f><v>0</v></c>") });
  check("formuła: sklejanie napisów nie robi danych z nazwy własnego arkusza", !near.leaks.length, near.leaks);
  // arkusz nazywa się tak samo jak folder w ścieżce innego pliku
  for (const f of ["'[C:\\Users\\Kowalski\\tajne.xlsx]Arkusz1'!A1", "'C:\\Users\\Kowalski\\[tajne.xlsx]Arkusz1'!A1", "[Kowalski.xlsx]Arkusz1!A1", "[1]Kowalski!A1", "'[C:\\Users\\JanKowalski\\a.xlsx]Arkusz1'!A1"]) {
    const r = await report({ [WB]: workbook("", "Kowalski"), [S1]: row3(`<c r="A3"><f>${f}</f><v>0</v></c>`) });
    check(`formuła: nazwa własnego arkusza nie zasłania ścieżki ${f}`, r.leaks.some(at("A3")), r.leaks);
  }
  const plainCell = await report({ [S1]: row3('<c r="A3" t="inlineStr"><is><t>Kowalski</t></is>\n  </c><c r="B3" t="inlineStr"><is><t>x</t><rPh sb="0" eb="1"><t>Kowalski</t></rPh></is></c>') });
  check("komórka bez formuły nie ma dopisku o formule", plainCell.leaks.length === 1 && plainCell.leaks[0].items[0].refs.length === 2 && plainCell.leaks[0].items[0].refs.every((r) => !r.formula && !r.inFormula), plainCell.leaks);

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
  for (const color of ["&amp;K01+049", "&amp;K05-040", "&amp;KFF0000"]) {
    await place(`nagłówek wydruku z kolorem ${color}`, (n) => hf(`&amp;L${color}${n}`));
    const c = await saved(`nagłówek wydruku z kolorem ${color}`, hf(`&amp;L${color}Jan Kowalski`));
    check(`nagłówek wydruku z kolorem ${color}: czyszczenie zmienia nazwisko, a kolor zostaje`, !/Kowalski/.test(c.text[S1]) && c.text[S1].includes(`&amp;L${color}`) && !c.leaks.length, c.text[S1]);
  }
  await place("rozszerzenie arkusza z prefiksem c:", (n) => tail(`<extLst><ext uri="{1}"><c:item xmlns:c="urn:c" val="${n}"/></ext></extLst>`));
  await place("znak > w atrybucie", (n) => tail(`<dataValidations><dataValidation prompt="a > b ${n}" sqref="A2"/></dataValidations>`));
  const cf = await report({ [WB]: workbook("", "Raport Kowalski"), ...tail("<conditionalFormatting sqref=\"A2\"><cfRule type=\"expression\" priority=\"1\"><formula>'Raport Kowalski'!A1=1</formula></cfRule></conditionalFormatting>") });
  check("reguła z nazwą własnego arkusza: nazwa, nie dane", !cf.leaks.length && cf.structural.some((e) => e.kind === "sheetOther"), [cf.leaks, cf.structural]);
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
  // czyszczenie, nie tylko kontrola: opis i tytuł obiektu (tekst alternatywny) w rysunku, także z innym przedrostkiem i w apostrofach
  for (const p of ["xdr:", "", "x.1:"]) {
    const r = await saved(`rysunek „${p}”: opis i tytuł obiektu`, { "xl/drawings/drawing1.xml": `${HEAD}<${p}wsDr xmlns${p ? `:${p.slice(0, -1)}` : ""}="urn:x"><${p}cNvPr id="2" name="Wykres 1" descr="Wyniki Jan Kowalski &amp; reszta" title='Jan Kowalski'/><${p}cNvPr id="3" name="Obraz 2" descr="Zielonka"/></${p}wsDr>` });
    const xml = r.text["xl/drawings/drawing1.xml"];
    check(`rysunek „${p}”: nazwisko znika z opisu i tytułu, reszta zostaje`, !Object.values(r.text).some((x) => x.includes("Kowalski")) && !r.leaks.length && /descr="Wyniki [^"]+ &amp; reszta"/.test(xml) && /name="Wykres 1"/.test(xml) && /descr="Zielonka"/.test(xml), [xml, r.leaks]);
  }
  {
    global.FormulaEngine = require("../app/formula-engine.js"); // charts-file.js w Node bierze go z globalnych
    const F = require("./charts-fixtures.js");
    const z = await JSZip.loadAsync((await F.books()).czysty);
    await require("../app/charts-file.js").apply(z, { sheet: "Dane", add: { ...F.chart("col"), title: { text: "Wyniki Jan Kowalski" } } });
    const out = await app.swbAnonCleanZip(await z.generateAsync({ type: "uint8array" }), session(), {}, { personMethod: "pseudo" });
    const back = await JSZip.loadAsync(out.bytes), left = [];
    for (const p of Object.keys(back.files)) if (!back.files[p].dir && (await back.file(p).async("string")).includes("Kowalski")) left.push(p);
    check("wykres dodany w aplikacji z nazwiskiem w tytule: po czyszczeniu 0 śladów w paczce", !left.length && !out.report.leaks.length && /<a:t>Wyniki /.test(await back.file("xl/charts/chart1.xml").async("string")), [left, out.report.leaks]);
  }
  await place("wykres: tytuł w kawałkach", (n) => ({ "xl/charts/chart1.xml": `${HEAD}<c:chartSpace xmlns:c="urn:c" ${A_NS}><c:chart><c:title><c:tx><c:rich>${para(n)}</c:rich></c:tx></c:title></c:chart></c:chartSpace>` }));
  await place("wykres: pamięć etykiet", (n) => ({ "xl/charts/chart1.xml": `${HEAD}<c:chartSpace xmlns:c="urn:c"><c:strCache><c:pt idx="0"><c:v>${n}</c:v></c:pt></c:strCache></c:chartSpace>` }));
  await place("pole tekstowe VML w kawałkach", (n) => ({ "xl/drawings/vmlDrawing1.vml": `<xml xmlns:v="urn:v"><v:shape><v:textbox><div style='text-align:left'><font face="Arial">${cut(n).join('</font><font face="Arial" color="red">')}</font></div></v:textbox></v:shape></xml>` }));
  const vml = (x) => ({ "xl/drawings/vmlDrawing1.vml": `<xml xmlns:v="urn:v"><v:shape><v:textbox><div>${x}</div></v:textbox></v:shape></xml>` });
  await place("pole tekstowe VML pogrubione w środku, bez <font>", (n) => vml(cut(n).join("<b>") + "</b>"));
  for (const [value, x] of [[["person", "Ewa Lis"], "<font>Ewa&nbsp;Lis</font>"], [["phone", "600 123 456"], "600&nbsp;123&nbsp;456"], [["person", "Jan Kowalski"], "Kowal&shy;ski"], [["person", "Adam Wójcik"], "W&oacute;jcik"]]) {
    const r = await report(vml(x), { s: session([value]) });
    check(`pole tekstowe VML z zapisem HTML: ${x}`, r.leaks.length === 1, r.leaks);
  }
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
  // System.IO.Packaging pisze pola bez prefiksu, inne programy z własnym
  const MS = `${HEAD}<coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="urn:dc"><dc:creator>Zenon Obcy</dc:creator><lastModifiedBy>Zenon Obcy</lastModifiedBy><keywords>Obcy</keywords><category>Obcy</category><revision>3</revision></coreProperties>`;
  const AP = `${HEAD}<ap:Properties xmlns:ap="urn:p"><ap:Application>Excel</ap:Application><ap:Company>Obcy SA</ap:Company><ap:Manager>Zenon Obcy</ap:Manager><ap:HyperlinkBase>C:\\Obcy</ap:HyperlinkBase></ap:Properties>`;
  const ms = await saved("właściwości bez prefiksu i z ap:", { [P]: MS, "docProps/core.xml": MS, "docProps/app.xml": AP });
  check("właściwości bez prefiksu i z ap: pola są puste", [P, "docProps/core.xml", "docProps/app.xml"].every((p) => !/Obcy/.test(ms.text[p])) && /<revision>3</.test(ms.text[P]) && /<ap:Application>Excel</.test(ms.text["docProps/app.xml"]), [ms.text[P], ms.text["docProps/app.xml"]]);
  const JPG = new Uint8Array([255, 216, 255, 224, 0, 16]);
  const OPEN = (id, type, target) => rel(id, type, target).replace("/>", "></Relationship>");
  for (const [name, part, rl] of [
    ["długi zapis relacji", "docProps/thumbnail.jpeg", OPEN("rId2", "metadata/thumbnail", "docProps/thumbnail.jpeg")],
    ["inna wielkość liter i ukośnik", "docProps/thumbnail.jpeg", rel("rId2", "metadata/thumbnail", "/docProps/Thumbnail.JPEG")],
    ["kropka w ścieżce", "docProps/thumbnail.jpeg", rel("rId2", "metadata/thumbnail", "./docProps/thumbnail.jpeg")],
    ["LibreOffice", "Thumbnails/thumbnail.png", rel("rId2", "metadata/thumbnail", "Thumbnails/thumbnail.png")],
    ["własne właściwości pod inną nazwą", "docProps/moje.xml", OPEN("rId2", "custom-properties", "docProps/moje.xml")],
  ]) {
    const c = await saved(`usuwana część (${name})`, { [part]: /xml$/.test(part) ? `${HEAD}<Properties>Obcy</Properties>` : JPG, "_rels/.rels": rels(rel("rId1", "officeDocument", "xl/workbook.xml"), rl), "[Content_Types].xml": BASE["[Content_Types].xml"].replace("</Types>", `<Override PartName="/${part}" ContentType="x/y"></Override></Types>`) });
    check(`usuwana część (${name}): znika z pliku, relacji i spisu typów`, !c.z.file(part) && !/rId2/.test(c.text["_rels/.rels"]) && /rId1/.test(c.text["_rels/.rels"]) && !/x\/y/.test(c.text["[Content_Types].xml"]) && !c.warnings.length, [Object.keys(c.z.files), c.text["_rels/.rels"], c.text["[Content_Types].xml"], c.warnings]);
  }
  // podpis cyfrowy: certyfikat w base64 ma nazwisko podpisującego
  const cert = Buffer.concat([Buffer.from([0x30, 0x82, 3, 0]), Buffer.alloc(200, 7), Buffer.from("Jan Kowalski"), Buffer.alloc(200, 9)]).toString("base64");
  const signed = { "_xmlsignatures/origin.sigs": "", "_xmlsignatures/_rels/origin.sigs.rels": rels(rel("rId1", "digital-signature/signature", "sig1.xml")), "_xmlsignatures/sig1.xml": `${HEAD}<Signature><X509Certificate>${cert}</X509Certificate></Signature>`, "_rels/.rels": rels(rel("rId1", "officeDocument", "xl/workbook.xml"), rel("rId9", "digital-signature/origin", "_xmlsignatures/origin.sigs")) };
  const sigOff = await report(signed);
  check("podpis cyfrowy, który zostaje, daje uwagę", sigOff.warnings.includes("signature"), sigOff.warnings);
  const sigOn = await saved("podpis cyfrowy", signed);
  check("czyszczenie usuwa podpis cyfrowy z relacją", !Object.keys(sigOn.z.files).some((p) => /_xmlsignatures/.test(p)) && !/rId9/.test(sigOn.text["_rels/.rels"]) && !sigOn.warnings.length, [Object.keys(sigOn.z.files), sigOn.warnings]);
  const zc = await saved("komentarz archiwum", {}, { comment: "przygotował Jan Kowalski" });
  check("czyszczenie usuwa komentarz archiwum", !zc.leaks.length && !zc.z.comment, zc.leaks);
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
  await place("nazwa kolumny tabeli bez odstępów", (n) => table("T1", `Telefon${n}`), { structural: true });
  await place("wielowyrazowe nazwy tabeli i kolumny", (n) => table(`Tabela ${n}`, `Klient ${n}`), { structural: true });
  await place("treść nazwy: własny arkusz", (n) => ({ [WB]: workbook(`<definedNames><definedName name="zakres">'Raport ${n}'!$A$1</definedName></definedNames>`, `Raport ${n}`) }), { structural: true });
  await place("skoroszyt: ścieżka pliku bez odstępów", (n) => ({ [WB]: workbook("", "Dane", `<x15ac:absPath xmlns:x15ac="urn:x" url="C:\\Users\\Jan${n}\\Dokumenty\\"/>`) }));
  const prefixed = await report({ [WB]: `${HEAD}<x:workbook xmlns:x="${NS}" xmlns:r="${RNS}" xmlns="urn:inne"><x:sheets><x:sheet name="Dane" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`, "xl/_rels/workbook.xml.rels": rels() });
  check("skoroszyt z prefiksem i bez relacji: uwaga o nieodczytanych arkuszach", prefixed.warnings.includes("unresolvedSheets"), prefixed.warnings);
  await place("filtr tabeli", (n) => table("T1", "Osoba", `<autoFilter ref="A1:A2"><filterColumn colId="0"><filters><filter val="${n}"/></filters></filterColumn></autoFilter>`));
}

// Tabela ma dwie nazwy (name i displayName) i bywają różne: obie są nazwami i obie wymienia raport.
async function tableNames() {
  for (const [n, d] of [["TabKowalski", "T1"], ["T1", "TabKowalski"]]) {
    const r = await report({ "xl/tables/table1.xml": `${HEAD}<table xmlns="${NS}" id="1" name="${n}" displayName="${d}" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="Osoba"/></tableColumns></table>`, [S1]: row3('<c r="A3"><f>ROWS(TabKowalski)</f><v>1</v></c>') });
    check(`tabela name=${n}, displayName=${d}: odwołanie w formule to nazwa, nie dane`, !r.leaks.length && termsOf(r.structural).includes("Kowalski"), [r.leaks, r.structural]);
  }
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
  await place("połączenie: ścieżka bez odstępów", (n) => ({ "xl/connections.xml": `${HEAD}<connections><connection id="1" name="k"><dbPr connection="Data Source=C:\\Users\\Jan${n}\\baza.accdb;"/></connection></connections>` }));
  for (const d of ["1985-03-12T08:30:00", "1985-03-12T08:30:00Z", "1985-03-12T00:00:00"]) {
    const r = await report({ "xl/pivotCache/pivotCacheRecords1.xml": `${HEAD}<pivotCacheRecords><r><d v="${d}"/></r></pivotCacheRecords>` }, { s: session([["dob", new Date(1985, 2, 12)]], "shift") });
    check(`pamięć przestawna: data z godziną ${d}`, r.leaks.length === 1, r.leaks);
  }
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
  // pełny układ MS-QDEFF: pakiet z zapytaniami, uprawnienia, opis z DRUGIM archiwum w środku, powiązania
  const zipBytes = async (files) => { const z = new JSZip(); for (const [p, x] of Object.entries(files)) z.file(p, x); return Buffer.from(await z.generateAsync({ type: "uint8array", compression: "DEFLATE" })); };
  const sized = (b) => Buffer.concat([Buffer.from(Uint32Array.of(b.length).buffer), b]);
  const qdeff = async ({ m = "", perm = "<PermissionList/>", meta = "<LocalPackageMetadataFile/>", inner = "" }, cutAt) => {
    const metadata = Buffer.concat([Buffer.alloc(4), sized(Buffer.from(meta)), sized(await zipBytes({ "opis.txt": inner || "x" }))]);
    const all = Buffer.concat([Buffer.alloc(4), sized(await zipBytes({ "Formulas/Section1.m": m || "x", "Config/Package.xml": "<Package/>" })), sized(Buffer.isBuffer(perm) ? perm : Buffer.from(perm)), sized(metadata), sized(Buffer.from([1, 0, 0, 0, 208, 140, 157, 223, 1, 21]))]);
    return { "customXml/item1.xml": utf16(`<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">${all.subarray(0, cutAt).toString("base64")}</DataMashup>`) };
  };
  await place("Power Query: zapytanie, gdy w opisie jest drugie archiwum", (n) => qdeff({ m: `let a = File.Contents("C:\\Users\\${n}\\a.xlsx") in a` }));
  await place("Power Query: folder bez odstępów", (n) => qdeff({ m: `let a = File.Contents("C:\\Users\\Jan${n}\\a.xlsx") in a` }));
  await place("Power Query: uprawnienia w UTF-16", (n) => qdeff({ perm: Buffer.from(utf16(`<a>C:\\Users\\${n}\\a.xlsx</a>`).slice(2)) }));
  await place("Power Query: opis", (n) => qdeff({ meta: `<ItemPath>Section1/${n}</ItemPath>` }));
  await place("Power Query: archiwum w opisie", (n) => qdeff({ inner: n }));
  const pq = await report(await qdeff({ m: "let a = 1 in a" }));
  check("zwykłe Power Query: bez śladów i bez uwag", !pq.leaks.length && !pq.warnings.length, [pq.leaks, pq.warnings]);
  const torn = await report(await qdeff({ perm: "<a>Kowalski</a>" }, -30));
  check("Power Query z uszkodzonym układem daje uwagę i nie gubi tego, co widać", torn.warnings.includes("embedded") && termsOf(torn.leaks).includes("Kowalski"), torn);
  await place("dane w base64 poza Power Query", (n) => ({ "customXml/item3.xml": `<a><b>${Buffer.from(`<x>${"nic ".repeat(60)}${n}</x>`).toString("base64")}</b></a>` }));

  for (const [name, bytes] of [["PDF bez zera na początku", Buffer.concat([Buffer.from(`%PDF-1.7\n${"% ".repeat(3000)}`), Buffer.from([0, 1, 2])])], ["PDF z samych liter", Buffer.from(`%PDF-1.7\n${"% ".repeat(3000)}`)], ["bajty 0x91", Buffer.alloc(5000, 0x91)], ["znaki sterujące", Buffer.from("abc\x02\x03 def")]]) {
    const r = await report({ "xl/model/item.data": bytes });
    check(`część nie do odczytania (${name}) daje uwagę`, r.warnings.includes("embedded"), r.warnings);
  }
  await place("arkusz z jednym błędnym bajtem", (n) => ({ [S1]: Buffer.concat([Buffer.from(row3(`<c r="A3" t="inlineStr"><is><t>${n}</t></is></c>`).replace("</worksheet>", "")), Buffer.from("<x>"), Buffer.from([0xb3]), Buffer.from("</x></worksheet>")]) }), { where: at("A3") });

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
  // niewidoczny znak albo zapis z procentem jest w samej danej (skopiowanej ze strony), nie tylko w przeszukiwanym tekście
  for (const [type, dirty, plain] of [["phone", "600 123 456\u200b", "600123456"], ["phone", "\u202a+48 600 123 456\u202c", "600 123 456"], ["email", "\u200bjan.k@firma.pl", "jan.k@firma.pl"], ["person", "Ewa\u200b Lis", "Ewa Lis"], ["custom", "Projekt\u00adowy", "Projektowy"], ["custom", "AB%20C1", "AB C1"], ["custom", "\u2067Tajne\u2069", "Tajne"], ["custom", "\u200eTajne\u200f", "Tajne"]]) {
    await found(`${JSON.stringify(dirty)} w tym samym zapisie`, [type, dirty], dirty);
    await found(`${JSON.stringify(dirty)} bez tych znaków`, [type, dirty], plain);
    await found(`${JSON.stringify(plain)} z tymi znakami w pliku`, [type, plain], dirty);
  }
  // dana w dłuższej komórce, zamienionej w całości
  await found("telefon z dopiskiem", ["phone", "kom. 600 123 456"], "600123456");
  await found("dwa telefony w komórce: pierwszy", ["phone", "600 123 456, 601 234 567"], "600 123 456");
  await found("dwa telefony w komórce: drugi", ["phone", "600 123 456, 601 234 567"], "601234567");
  await found("e-mail z dopiskiem", ["email", "praca: jan.k@firma.pl"], "jan.k@firma.pl");
  await found("PESEL z dopiskiem", ["pesel", "PESEL 44051401359"], "44051401359");
  await found("PESEL z błędną cyfrą i dopiskiem", ["pesel", "PESEL 44051401358"], "44051401358");
  await found("telefon w komórce osoby", ["person", "Jan Kowalski 600 123 456"], "600123456");
  await found("telefon z 0048", ["phone", "0048 600 123 456"], "600123456");
  await found("NIP sklejony z podpisem", ["nip", "526-104-08-28"], "NIP5261040828");
  const label = await report(cellText("tel. 600123456"), { s: session([["phone", "600 123 456"]]) });
  check("raport pokazuje sam numer, bez słowa obok", termsOf(label.leaks).join() === "600123456", label.leaks);
  await found("krótkie nazwisko na początku", ["person", "Ewa Lis"], "Lis Ewa");
  await found("PESEL z zerem na początku", ["pesel", 2270803624], "02270803624");
  const quiet = async (name, value, text, type) => { const r = await report(cellText(text, type), { s: session([value]) }); check(`bez alarmu: ${name}`, !r.leaks.length, r.leaks); };
  await quiet("dłuższy numer zawierający telefon", ["phone", "600 123 456"], "9600123456789");
  await quiet("goła liczba o cyfrach daty bez zer", ["dob", "12.3.1985"], "1231985", "n");
  await quiet("kod pocztowy z zamienionego adresu", ["address", "Długa 5, 00-950 Warszawa"], "00-950");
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
  await gone("data bez zer", ["dob", born], "shift", "ur. 12.3.1985");
  // data urodzenia wpisana tekstem: przesunięta w tym samym zapisie, a stara szukana w obu zapisach
  for (const [was, re] of [["12.03.1985", /^\d\d\.\d\d\.\d{4}$/], ["1985-03-12", /^\d{4}-\d\d-\d\d$/], ["12.3.1985", /^\d{1,2}\.\d{1,2}\.\d{4}$/], ["12/03/1985", /^\d\d\/\d\d\/\d{4}$/]]) {
    for (const m of ["shift", "redact", "generalize", "remove"]) {
      const s = session([], m), out = s.replaceWholeCell("dob", was, m);
      if (m === "shift") {
        const real = s.replaceWholeCell("dob", born, m).value, [d, mo, y] = [real.getDate(), real.getMonth() + 1, real.getFullYear()];
        check(`data tekstem ${was}: przesunięta tak samo jak data w komórce z datą`, out && re.test(out.value) && [...out.value.matchAll(/\d+/g)].map(Number).sort((a, b) => a - b).join() === [d, mo, y].sort((a, b) => a - b).join(), [out, real]);
      }
      const only = SwbAnon.createSession({ seed: 5 });
      only.replaceWholeCell("dob", was, m);
      const r = await report({ [S1]: row3(`<c r="A3" t="inlineStr"><is><t>ur. ${was}</t></is></c>`), "xl/pivotCache/pivotCacheRecords1.xml": `${HEAD}<pivotCacheRecords><r><d v="1985-03-12T00:00:00"/></r></pivotCacheRecords>` }, { s: only });
      check(`data tekstem ${was} (${m}): szukana w komórkach i pamięci przestawnej`, r.leaks.length === 2, r.leaks);
    }
  }
  // data letnia przesunięta na zimową (zmiana czasu): dalej północ i ten sam dzień co w dacie tekstem
  const dst = SwbAnon.createSession({ seed: 5, dateShiftDays: 200 }), moved = dst.replaceWholeCell("dob", new Date(1985, 6, 12), "shift").value;
  check("przesunięcie daty przez zmianę czasu", moved.getHours() === 0 && dst.replaceWholeCell("dob", "12.07.1985", "shift").value === `${moved.getDate()}.${String(moved.getMonth() + 1).padStart(2, "0")}.${moved.getFullYear()}`, moved);
  const words = session([], "shift");
  check("data słownie zostaje, ale kontrola ją zgłasza", words.replaceWholeCell("dob", "12 marca 1985", "shift") === null && (await report(cellText("12 marca 1985"), { s: words })).leaks.length === 1, [...words.leakTerms]);
  const none = session([], "shift");
  none.replaceWholeCell("dob", "nie podano", "shift");
  check("opis zamiast daty nie trafia na listę szukanych", !(await report(cellText("nie podano"), { s: none })).leaks.length, [...none.leakTerms]);
  // krótkie liczby: w motywie, stylach i adresach XML są zawsze, więc szukamy ich tylko w pamięci tabel przestawnych i wykresów
  const THEME = { "xl/theme/theme1.xml": `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:lumMod val="50000"/></a:theme>`, "xl/styles.xml": `${HEAD}<styleSheet xmlns="${NS}"><numFmts><numFmt numFmtId="164"/></numFmts></styleSheet>` };
  for (const m of ["remove", "generalize"]) {
    const s = () => session([["other", 50000], ["other", 52345], ["other", 164], ["other", 2006]], m);
    const short = await report(THEME, { s: s() });
    check(`krótkie liczby (${m}): bez alarmu w motywie i stylach`, !short.leaks.length, short.leaks);
    const pivot = await report({ ...THEME, "xl/pivotCache/pivotCacheRecords1.xml": `${HEAD}<pivotCacheRecords><r><n v="52345"/><x v="164"/></r></pivotCacheRecords>`, "xl/charts/chart1.xml": `${HEAD}<c:chartSpace xmlns:c="urn:c"><c:numCache><c:pt idx="164"><c:v>52345</c:v></c:pt></c:numCache></c:chartSpace>` }, { s: s() });
    check(`krótkie liczby (${m}): ślad w pamięci przestawnej i w wykresie`, pivot.leaks.length === 2 && termsOf(pivot.leaks).every((t) => t === "52345"), pivot.leaks);
  }
  await gone("nazwisko z dłuższej komórki", ["person", "Jan Kowalski, brygada 2, zmiana nocna"], "pseudo", "Kowalski");
}

// Plik po czyszczeniu z opcjami domyślnymi: nic poza starymi tekstami nie może zniknąć.
async function whole() {
  const TABLE = { "xl/worksheets/_rels/sheet1.xml.rels": rels(rel("rId1", "table", "../tables/table1.xml")), "xl/tables/table1.xml": `${HEAD}<table xmlns="${NS}" id="1" name="T1" displayName="T1" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="Osoba"/></tableColumns></table>` };
  const FILE = { ...TABLE, [S1]: sheet(`${ROWS}<row r="3"><c r="A3"><f>SUM(T1[Osoba])</f><v>1</v></c></row>`, '<headerFooter><oddHeader>&amp;LJan Kowalski</oddHeader></headerFooter>'), [SST]: sst("<t>Jan Kowalski</t>"), "docProps/core.xml": `${HEAD}<cp:coreProperties xmlns:cp="urn:cp" xmlns:dc="urn:dc"><dc:creator>Zenon Obcy</dc:creator></cp:coreProperties>` };
  const quote = (x) => x.replace(/<\w(?:[^<>"]|"[^"]*")*>/g, (t) => t.replace(/="([^"]*)"/g, "='$1'"));
  const open = (x) => x.replace(/<(Relationship|Override|Default|tableColumn)\b([^>]*)\/>/g, "<$1$2></$1>");
  const all = (fn) => Object.fromEntries(Object.entries({ ...BASE, ...FILE }).map(([p, x]) => [p, fn(x, p)]));
  const variants = {
    "zwykły zapis": all((x) => x),
    "apostrofy": all(quote),
    "apostrofy tylko w arkuszu": all((x, p) => (p === S1 ? quote(x) : x)),
    "apostrofy i spacje przy =": all((x) => quote(x).replace(/ (r|t|name|ref|Target|Id|Type)='/g, " $1 = '")),
    "znaczniki otwarte i zamknięte osobno": all(open),
    "spacja przed końcem znacznika": all((x) => x.replace(/<(v|si|t|c [^>]*[^/])>/g, "<$1 >").replace(/<\/(v|si|t|c)>/g, "</$1 >")),
    "atrybuty przy si, t i v": all((x) => x.replace(/<si>/g, '<si xml:space="preserve">').replace(/<v>/g, '<v xml:space="preserve">')),
    "komentarze XML": all((x) => x.replace(/<si>/, "<!-- <si><t>x</t></si> --><si>").replace(/<c r="A1"/, '<!-- <c r="A9" t="s"><v>9</v></c> --><c r="A1"')),
    "UTF-16": all((x, p) => (/^xl\/(worksheets|sharedStrings|tables)/.test(p) ? utf16(x.replace("UTF-8", "UTF-16")) : x)),
    "prefiks x:": all((x, p) => (/^xl\/(worksheets\/s|sharedStrings|tables)/.test(p) ? x.replace(/<(\/?)(?=[a-zA-Z])/g, "<$1x:").replace(`xmlns="${NS}"`, `xmlns:x="${NS}"`) : x)),
  };
  for (const [name, files] of Object.entries(variants)) {
    const c = await saved(name, files);
    const strings = [...c.text[SST].replace(/<!--[\s\S]*?-->/g, "").matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)].map((m) => (m[1] || "").replace(/<[^>]*>/g, ""));
    check(`${name}: używane napisy zostają, a stary znika`, strings.join("|") === "Osoba|Osoba 001|", strings);
    check(`${name}: nazwa kolumny tabeli i odwołanie bez zmian`, /\bname="Osoba"/.test(c.text["xl/tables/table1.xml"].replace(/'/g, '"')) && /T1\[Osoba\]/.test(c.text[S1]), [c.text["xl/tables/table1.xml"], c.text[S1]]);
    check(`${name}: nagłówek wydruku i autor wyczyszczone`, !/Kowalski/.test(c.text[S1]) && !/Obcy/.test(c.text["docProps/core.xml"]), c.text[S1]);
    check(`${name}: czysto, bez uwag`, !c.leaks.length && !c.warnings.length, [c.leaks, c.warnings]);
  }
  const lost = await saved("arkusz, którego nie da się znaleźć", { "xl/_rels/workbook.xml.rels": rels(rel("rId2", "sharedStrings", "sharedStrings.xml")) });
  check("nieodczytany arkusz: jego napisy zostają", /<t>Osoba 001<\/t>/.test(lost.text[SST]), lost.text[SST]);
  // Arkusz z prefiksem, którego nie da się zdjąć, bo domyślna przestrzeń jest inna (cała część albo sam dodatek w extLst).
  const px = (x) => x.replace(/<(\/?)(?=[a-z])/g, "<$1x:");
  const foreignNs = (rows, root = ' xmlns="urn:inne"', tail = "") => `${HEAD}<x:worksheet xmlns:x="${NS}"${root}><x:sheetData>${px(rows)}</x:sheetData>${tail}</x:worksheet>`;
  const kept = (r) => [...r.text[SST].matchAll(/<si>(.*?)<\/si>/g)].map((m) => m[1].replace(/<[^>]*>/g, "")).join("|");
  const FOREIGN = {
    "obca przestrzeń domyślna": foreignNs(ROWS),
    "obca przestrzeń w dodatku": foreignNs(ROWS, "", '<x:extLst><x:ext uri="{1}"><dane xmlns="urn:inne"/></x:ext></x:extLst>'),
    "prefiks z kropką": foreignNs(ROWS).replace(/(<\/?|xmlns:)x\b/g, "$1x.1"),
  };
  for (const [name, xml] of Object.entries(FOREIGN)) {
    const r = await saved(name, { ...TABLE, [S1]: xml, [SST]: sst("<t>Jan Kowalski</t>") });
    check(`${name}: używane napisy zostają, a stary znika`, kept(r) === "Osoba|Osoba 001|" && !r.leaks.length, [r.text[SST], r.leaks]);
    check(`${name}: arkusz bez zmian`, r.text[S1] === xml, r.text[S1]);
    const head = await saved(`${name}, zmieniony nagłówek`, { ...TABLE, [S1]: xml, [SST]: sst().replace("Osoba<", "Pracownik<") });
    check(`${name}: nazwa kolumny tabeli idzie za nagłówkiem`, /<tableColumn id="1" name="Pracownik"/.test(head.text["xl/tables/table1.xml"]), head.text["xl/tables/table1.xml"]);
    const leak = await report({ [S1]: xml, [SST]: sst().replace("Osoba 001", "Jan Kowalski") }, { opts: {} });
    check(`${name}: ślad w komórce ma adres`, leak.leaks.some(at("A2")), leak.leaks);
  }
  // Komórka, której nie da się odczytać do końca: napisy zostają wszystkie.
  const UNSURE = {
    "numer napisu z innym prefiksem": `${HEAD}<worksheet xmlns="${NS}" xmlns:y="${NS}"><sheetData>${ROWS.replace(/<(\/?)v>/g, "<$1y:v>")}</sheetData><extLst><ext uri="{1}"><dane xmlns="urn:inne"/></ext></extLst></worksheet>`,
    "komórki z innym prefiksem niż arkusz": `${HEAD}<worksheet xmlns="${NS}" xmlns:y="${NS}"><sheetData>${ROWS.replace(/<(\/?)(row|c|v)(?=[ >])/g, "<$1y:$2")}</sheetData><extLst><ext uri="{1}"><dane xmlns="urn:inne"/></ext></extLst></worksheet>`,
    "komórki poza pierwszym sheetData": `${HEAD}<worksheet xmlns="${NS}"><sheetData></sheetData><sheetData>${ROWS}</sheetData></worksheet>`,
  };
  for (const [name, xml] of Object.entries(UNSURE)) check(`${name}: napisy zostają`, kept(await saved(name, { [S1]: xml, [SST]: sst("<t>Stary</t>") })) === "Osoba|Osoba 001|Stary", name);
  // Deklaracja kodowania po zapisie w UTF-8 musi mówić UTF-8, inaczej Excel czyta krzaki albo nie otwiera pliku.
  const latin2 = (x) => Uint8Array.from(x, (ch) => ({ "ł": 0xb3, "Ł": 0xa3 })[ch] || ch.charCodeAt(0));
  const bom = (x) => new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode(x)]);
  const declared = (e) => sst("<t>Łódź</t>".replace("ódź", "ał")).replace('encoding="UTF-8"', e);
  const ENC = {
    'UTF-16 i encoding = "utf-16"': utf16(declared('encoding = "utf-16"')),
    "UTF-16 i encoding = 'UTF-16'": utf16(declared("encoding = 'UTF-16'")),
    'ISO-8859-2 i encoding = "…"': latin2(declared('encoding = "ISO-8859-2"')),
    'znacznik BOM i encoding="ISO-8859-2"': bom(declared('encoding="ISO-8859-2"')),
    'UTF-8 podpisane encoding="utf-16"': new TextEncoder().encode(declared('encoding="utf-16"')),
  };
  const three = sheet(`${ROWS}<row r="3"><c r="A3" t="s"><v>2</v></c></row>`);
  for (const [name, bytes] of Object.entries(ENC)) {
    const r = await saved(name, { [S1]: three, [SST]: bytes });
    check(`${name}: po zapisie UTF-8, treść bez zmian, bez uwag`, /^<\?xml version="1\.0" encoding\s*=\s*"UTF-8"/.test(r.text[SST]) && /<t>Łał<\/t>/.test(r.text[SST]) && !r.warnings.length, [r.text[SST], r.warnings]);
  }
  await place("UTF-8 podpisane utf-16", (n) => ({ [S1]: three, [SST]: new TextEncoder().encode(sst(`<t>${n}</t>`).replace("UTF-8", "utf-16")) }), { where: at("A3") });
  // prefiks z kropką nie może pasować do innego prefiksu (x.1 i x21)
  const dot = await saved("prefiksy x.1 i x21", { [S1]: `${HEAD}<x.1:worksheet xmlns:x.1="${NS}" xmlns:x21="urn:inne">${`<sheetData>${ROWS}</sheetData>`.replace(/<(\/?)(?=[a-z])/g, "<$1x.1:")}<x21:dane/></x.1:worksheet>` });
  check("prefiksy x.1 i x21: obcy znacznik zostaje", /<x21:dane\/>/.test(dot.text[S1]) && /<sheetData>/.test(dot.text[S1]), dot.text[S1]);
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
  await tableNames();
  await linksAndCaches();
  await opaque();
  await forms();
  await whole();
  const mix = await report({ "a.psmdcp": "<a/>", "xl/printerSettings/printerSettings1.bin": new Uint8Array([1, 0, 2, 0, 3]), "xl/embeddings/a.xlsx": await (await zipOf({})).generateAsync({ type: "uint8array" }) });
  check("licznik sprawdzonych części liczy wszystkie przeczytane, także w środku osadzonego pliku", mix.partsChecked === 14, mix.partsChecked);
  if (fails.length) { console.error(`✗ anonymize-leaks: ${fails.length} z ${count} nie przeszło`); process.exit(1); }
  console.log(`✓ anonymize-leaks: ${count} sprawdzeń`);
})();
