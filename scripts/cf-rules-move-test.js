// cf-rules-move-test.js — reguły kolorów i listy wyboru z pliku po wstawieniu/usunięciu wierszy i kolumn (app/row-ops.js).
//   node scripts/cf-rules-move-test.js          SEED=7 RUNS=2000 node scripts/cf-rules-move-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. reguła z kilkoma zakresami patrzy po operacji na inne komórki niż w Excelu (wyrocznia: row-ops-oracle/cf-ranges.json),
// 2. zmienia się choć znak w regule, której operacja nie dotyczy,
// 3. giną albo rozdzielają się paski, ikony, skale kolorów i reguły x14,
// 4. podzielona reguła zmienia kolejność reguł, czyli kolory,
// 5. zostaje pusty pojemnik x14 (Excel nie otwiera takiego pliku),
// 6. kolory po operacjach i ponownym otwarciu różnią się od niezależnego wzorca (losowe reguły, także na całych kolumnach
//    i wierszach, do czterech operacji pod rząd),
// 7. reguła tabeli przestawnej ma po podziale inny numer w arkuszu niż w tabeli przestawnej,
// 8. odwołanie za krawędź arkusza zawiesza kartę albo gubi prawdziwą komórkę na końcu arkusza,
// 9. formuła albo próg reguły x14 przesuwa się dwa razy, gdy w tym samym bloku stoją inne reguły.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const root = path.join(__dirname, "..");
const JSZip = require(path.join(root, "lib", "jszip.min.js"));
global.FormulaEngine = require("../app/formula-engine.js");
global.swbSheetOps = require("../app/sheet-ops.js");
const R = require("../app/row-ops.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const EXCEL = require("./row-ops-oracle/cf-ranges.json");
const { DOMParser } = require("./mini-dom.js");

const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got : JSON.stringify(got)}`}`); };
const MAX_R = 1048576, MAX_C = 16384;
const colNum = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const un = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");
const wrap = (v, max) => ((v - 1) % max + max) % max + 1;
const rectsOf = (sq) => sq.split(" ").map((r) => { const m = r.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/); return { r1: +m[2], c1: colNum(m[1]), r2: +(m[4] || m[2]), c2: colNum(m[3] || m[1]) }; });
const has = (q, r, c) => r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2;
const REF = /(\$?)([A-Z]{1,3})(\$?)(\d+)/g;
// Własne czytanie reguł (nie z row-ops.js): [{ rects, r, c (róg całego obszaru), f, pri, dxf, type }]
function rulesOf(xml) {
  const out = [];
  for (const m of xml.matchAll(/<(x14:)?(conditionalFormatting|dataValidation)\b([^>]*)>([\s\S]*?)<\/\1?\2>/g)) {
    const rects = rectsOf((m[3].match(/sqref="([^"]*)"/) || m[4].match(/<xm:sqref>([^<]*)/))[1]);
    for (const b of m[4].match(/<(?:x14:)?cfRule[\s\S]*?<\/(?:x14:)?cfRule>/g) || [m[4]]) {
      out.push({ rects, r: Math.min(...rects.map((q) => q.r1)), c: Math.min(...rects.map((q) => q.c1)), f: un((b.match(/<(?:formula1?|xm:f)>([^<]*)/) || ["", ""])[1]), pri: +(b.match(/priority="(\d+)"/) || [0, 0])[1], dxf: +(b.match(/dxfId="(\d+)"/) || [0, 0])[1], type: (b.match(/\btype="(\w+)"/) || [])[1] });
    }
  }
  return out;
}
const formulaAt = (rule, r, c) => rule.f.replace(REF, (m, ac, col, ar, row) => `${ac}${O.colName(ac ? colNum(col) : wrap(colNum(col) + c - rule.c, MAX_C))}${ar}${ar ? row : wrap(+row + r - rule.r, MAX_R)}`);
// z całych kolumn i wierszy: początek i trzy ostatnie
const some = (a, b, max) => Array.from({ length: Math.min(b, 60) - a + 1 }, (_, i) => a + i).concat([max - 2, max - 1, max].filter((v) => v > 60 && v >= a && v <= b));
const perCell = (xml) => {
  const out = {};
  for (const x of rulesOf(xml)) for (const q of x.rects) for (const r of some(q.r1, q.r2, MAX_R)) for (const c of some(q.c1, q.c2, MAX_C)) (out[O.colName(c) + r] ||= []).push(formulaAt(x, r, c));
  for (const k in out) out[k] = out[k].sort().join(" | ");
  return out;
};
// op: jedna operacja albo lista operacji pod rząd
async function run(tail, op, { sheet = "a", own = "a", data } = {}) {
  const zip = await JSZip.loadAsync(await O.book([{ name: own, tail, data }]));
  let res;
  for (const [axis, kind, at, count = 1] of Array.isArray(op[0]) ? op : [op]) res = await R.apply(zip, { sheet, axis, kind, at, count });
  const saved = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer", compression: "STORE" })); // zapis i ponowne otwarcie
  return { ok: res.ok, tail: O.tailOf(await saved.file("xl/worksheets/sheet1.xml").async("string")), xml: await saved.file("xl/worksheets/sheet1.xml").async("string") };
}

// ── 1. Excel ─────────────────────────────────────────────────────────────────
// Tu Excel (16, Mac) dzieli regułę niedokładnie: część komórek patrzy po operacji na inną komórkę niż przed nią albo
// dostaje #REF!, choć jej komórka istnieje. U nas każda patrzy dalej na tę samą.
// Wstawienie przed pierwszym wierszem przy regule na całej kolumnie (kolumna-ir1, wiersz-ic1): Excel nie przesuwa komórek
// reguły, a formułę tak, więc kolory przeskakują o wiersz.
const EXCEL_LOSES = new Set(["lewo-ir10", "lewo-ir6", "lewo-dr6", "brzeg-ir6", "brzeg-ir3", "brzeg-dr3", "x14wzgl-ic6", "x14wzgl-ic5", "kolumna-ir1", "wiersz-ic1", "kwyzej-ir5", "kwyzej-dr5"]);
// prawdziwe dane w ostatniej kolumnie i ostatnim wierszu (reguły „koniec”)
const FAR = O.cells().replace("</row>", '<c r="XFD1" t="inlineStr"><is><t>x</t></is></c></row>').replace("</sheetData>", '<row r="1048576"><c r="A1048576" t="inlineStr"><is><t>x</t></is></c></row></sheetData>');
async function excelCases() {
  const bad = [], agreeing = [];
  for (const c of O.CASES) {
    const { tail } = await run(O.SETS[c.set], [c.axis, c.kind, c.at, c.count], { data: c.set === "koniec" ? FAR : undefined });
    const ours = perCell(tail), xl = perCell(EXCEL[c.name]);
    const diff = [...new Set([...Object.keys(ours), ...Object.keys(xl)])].filter((k) => ours[k] !== xl[k]);
    if (EXCEL_LOSES.has(c.name)) { if (!diff.length) agreeing.push(c.name); } else if (diff.length) bad.push(`${c.name} ${diff[0]}: ${ours[diff[0]]} zamiast ${xl[diff[0]]}`);
  }
  check(`jak Excel, komórka po komórce: ${O.CASES.length - EXCEL_LOSES.size} operacji`, !bad.length, bad.slice(0, 5));
  check("lista różnic z Excelem aktualna", !agreeing.length, agreeing);
  const { tail } = await run(O.SETS.kilka, ["col", "ins", 18]);
  check("V6:V25 P6:P31 z P6=\"x\": jedna reguła, bez J6", tail.includes('sqref="W6:W25 P6:P31"') && (tail.match(/<formula>/g) || []).length === 1 && tail.includes('<formula>P6="x"</formula>'), tail);
  const whole = async (set, ...op) => (await run(O.SETS[set], op)).tail;
  check("cała kolumna zostaje jedną regułą na całej kolumnie", [await whole("kolumna", "row", "ins", 5, 2), await whole("kolumna", "row", "del", 5), await whole("kolumna", "row", "ins", 1), await whole("kolumny", "row", "del", 5), await whole("wiersz", "col", "ins", 3), await whole("kx14", "row", "ins", 5)]
    .every((t, i) => t === O.SETS[["kolumna", "kolumna", "kolumna", "kolumny", "wiersz", "kx14"][i]]), [await whole("kolumna", "row", "ins", 5, 2), await whole("kolumna", "row", "del", 5), await whole("kx14", "row", "ins", 5)]);
  const edge = perCell((await run(O.SETS.brzeg, ["row", "ins", 6])).tail);
  check("„wiersz wyżej” od pierwszego wiersza zostaje regułą", [edge.A1, edge.A2, edge.A5, edge.A8, edge.A11].join() === 'A1048576="x",A1="x",A4="x",A7="x",A10="x"', edge);
}

// ── 2–5. nietknięte reguły, paski, kolejność, puste pojemniki ────────────────
const cf = (sq, ...rules) => `<conditionalFormatting sqref="${sq}">${rules.join("")}</conditionalFormatting>`;
const expr = (f, pri, dxf = 0) => `<cfRule type="expression" dxfId="${dxf}" priority="${pri}"><formula>${f}</formula></cfRule>`;
const X14NS = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const BAR_ID = "{0000000A-1111-4222-8333-444444444444}";
const bar = (pri) => `<cfRule type="dataBar" priority="${pri}"><dataBar><cfvo type="min"/><cfvo type="num" val="$A$1"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ${X14NS}><x14:id>${BAR_ID}</x14:id></ext></extLst></cfRule>`;
const icons = (pri) => `<cfRule type="iconSet" priority="${pri}"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>`;
const scale = (pri) => `<cfRule type="colorScale" priority="${pri}"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule>`;
const ext = (x) => `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14NS}><x14:conditionalFormattings>${x}</x14:conditionalFormattings></ext></extLst>`;
const x14 = (sq, rule) => `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${rule}<xm:sqref>${sq}</xm:sqref></x14:conditionalFormatting>`;
const x14bar = `<x14:cfRule type="dataBar" id="${BAR_ID}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="num"><xm:f>$A$1</xm:f></x14:cfvo><x14:negativeFillColor rgb="FFFF0000"/></x14:dataBar></x14:cfRule>`;
const x14auto = x14bar.replace('type="num"><xm:f>$A$1</xm:f></x14:cfvo>', 'type="autoMax"/>'); // domyślny pasek: progi bez osobnego zamknięcia
const x14icons = (pri, f = "33") => `<x14:cfRule type="iconSet" priority="${pri}" id="{0000000D-1111-4222-8333-444444444444}"><x14:iconSet iconSet="3Stars">${["0", f, "67"].map((v) => `<x14:cfvo type="${/\D/.test(v) ? "num" : "percent"}"><xm:f>${v}</xm:f></x14:cfvo>`).join("")}</x14:iconSet></x14:cfRule>`;
const x14expr = (f, pri) => `<x14:cfRule type="expression" priority="${pri}" id="{0000000B-1111-4222-8333-444444444444}"><xm:f>${f}</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF92D050"/></patternFill></fill></x14:dxf></x14:cfRule>`;
// zapis, którego sami byśmy nie zrobili: &quot;, „>” bez zamiany, małe litery, dziury w numerach, sąsiednie zakresy, pivot
const ODD = cf("D2:D4 B5:B8", expr("b2=&quot;x&quot;", 9), expr("AND(B2>1,$B2<>\"a  b\")", 4, 1)) + cf("A1:A3 A4:A6", scale(12))
  + `<conditionalFormatting pivot="1" sqref="C2:C9">${bar(20)}${icons(21)}</conditionalFormatting>` + cf("E2:E9", '<cfRule type="containsText" dxfId="2" priority="30" operator="containsText" text="Zieli&#324;ska"><formula>NOT(ISERROR(SEARCH("Zieli&#324;ska",E2)))</formula></cfRule>')
  + '<dataValidations count="2"><dataValidation type="list" allowBlank="1" sqref="F2:F9 F12"><formula1>"Tak,Nie"</formula1></dataValidation><dataValidation type="custom" sqref="G5 F20:F22"><formula1>f5&gt;1</formula1></dataValidation></dataValidations>'
  + ext(x14("C2:C9", x14bar) + x14("D2:D9 B2:B9", x14expr("B2=Inne!A1", 40)));
async function untouched() {
  for (const [name, op, o] of [["kolumna daleko za regułami", ["col", "ins", 30]], ["usunięta kolumna za regułami", ["col", "del", 25, 3]], ["wiersze pod regułami", ["row", "ins", 200, 5]], ["operacja w innym arkuszu", ["col", "ins", 4], { sheet: "Inne" }]]) {
    const { ok, tail } = await run(ODD, op, o);
    check(`bez zmian co do znaku: ${name}`, ok && tail === ODD, tail);
  }
  const near = (await run(cf("D2:D4 B5:B8", expr("b2=&quot;x&quot;", 9)) + cf("T2:T5", expr("t2=&quot;x&quot;", 3)), ["col", "ins", 10])).tail;
  check("reguła z lewej bez zmian, gdy przesuwa się ta z prawej", near === cf("D2:D4 B5:B8", expr("b2=&quot;x&quot;", 9)) + cf("U2:U5", expr('U2="x"', 3)), near);

  const moved = (await run(ODD, ["col", "ins", 2])).tail;
  check("paski, ikony, skala, x14 i lista jadą z kolumną, reszta zapisu bez zmian", moved === ODD
    .replace('sqref="D2:D4 B5:B8"', 'sqref="E2:E4 C5:C8"').replace("b2=&quot;x&quot;", 'C2="x"').replace('AND(B2>1,$B2<>"a  b")', 'AND(C2&gt;1,$C2&lt;&gt;"a  b")').replace('sqref="A1:A3 A4:A6"', 'sqref="A1:B3 A4:B6"')
    .replace('pivot="1" sqref="C2:C9"', 'pivot="1" sqref="D2:D9"').replace('sqref="E2:E9"', 'sqref="F2:F9"').replace('NOT(ISERROR(SEARCH("Zieli&#324;ska",E2)))', 'NOT(ISERROR(SEARCH("Zielińska",F2)))')
    .replace('sqref="F2:F9 F12"', 'sqref="G2:G9 G12"').replace('sqref="G5 F20:F22"', 'sqref="H5 G20:G22"').replace("f5&gt;1", "G5&gt;1")
    .replace("<xm:sqref>C2:C9<", "<xm:sqref>D2:D9<").replace("<xm:sqref>D2:D9 B2:B9<", "<xm:sqref>E2:E9 C2:C9<").replace("B2=Inne!A1", "C2=Inne!A1"), moved);

  // formuła dzieli swoją regułę, skala i pasek z tego samego bloku zostają całe
  const mix = (await run(cf("H6:H9 D10:D14", expr('C5="x"', 1), scale(2), bar(3)) + ext(x14("H6:H9 D10:D14", x14bar)), ["row", "ins", 10])).tail;
  check("skala i pasek nie dzielą się razem z formułą", (mix.match(/<colorScale>/g) || []).length === 1 && (mix.match(/<dataBar>/g) || []).length === 1 && (mix.match(/<x14:dataBar\b/g) || []).length === 1
    && /sqref="H6:H10 D11:D15">(?:(?!<\/conditionalFormatting>).)*<colorScale>/.test(mix), mix);

  // próg paska x14 zapisany względnie: pasek w arkuszu i jego część x14 mówią to samo i żadna się nie dzieli
  const bars = (await run(cf("B2:B10", bar(3).replace('val="$A$1"', 'val="B1"')) + ext(x14("B2:B10", x14bar.replace("$A$1", "B1"))), ["row", "ins", 5])).tail;
  check("pasek x14 z progiem względnym zostaje jeden", bars === cf("B2:B11", bar(3).replace('val="$A$1"', 'val="B1"')) + ext(x14("B2:B11", x14bar.replace("$A$1", "B1"))), bars);
  // reguła z rozszerzeniem dzieli się jak każda, a nie zostaje w całości z formułą dla złego rogu
  const extRule = (await run(cf("D10:D14 H6:H9", expr('C5="x"', 1).replace("</cfRule>", '<extLst><ext uri="{INNY}"/></extLst></cfRule>')), ["row", "ins", 10])).tail;
  const at = perCell(extRule);
  check("reguła z rozszerzeniem: każda komórka patrzy na tę samą co przed wstawieniem", [at.H6, at.H9, at.D11, at.D12, at.D15].join() === 'G5="x",G8="x",C9="x",C11="x",C14="x"' && (extRule.match(/<extLst>/g) || []).length === 1, extRule);
  const spaced = '<conditionalFormatting sqref="A1:A3">\n ' + expr("$A$1=1", 1) + "\n " + expr("$A$1=2", 2) + "\n</conditionalFormatting>";
  check("odstępy między regułami zostają, gdy nic się nie zmienia", (await run(spaced, ["col", "ins", 30])).tail === spaced);
  const kept1 = cf("B2:B5", expr("B1=1", 1).replace("<formula>", '<formula xml:space="preserve">'));
  check("formuła z atrybutem też się przesuwa", (await run(kept1, ["row", "ins", 1])).tail === kept1.replace("B2:B5", "B3:B6").replace("B1=1", "B2=1"));

  const empty = cf("B2:B5", '<cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula xml:space="preserve"/><formula>B1</formula></cfRule>');
  const filled = (await run(empty, ["row", "ins", 1])).tail;
  check("pusta formuła z atrybutem nie wciąga następnej", filled === empty.replace("B2:B5", "B3:B6").replace(">B1<", ">B2<"), filled);

  // kolejność: część podzielonej reguły zostaje przed dalszymi regułami, numery się nie powtarzają
  const order = rulesOf((await run(cf("A2:A10", expr('A1="x"', 1, 0), expr('$C2="x"', 2, 1)) + cf("A2:B10", expr('$D2="x"', 7, 2)), ["row", "ins", 6])).tail);
  const pri = order.map((x) => x.pri), of = (dxf) => order.filter((x) => x.dxf === dxf).map((x) => x.pri);
  check("podział nie zmienia kolejności reguł", order.length === 4 && new Set(pri).size === 4 && Math.max(...of(0)) < Math.min(...of(1)) && Math.max(...of(1)) < Math.min(...of(2)) && of(2)[0] === 7, order);

  const x14split = (await run(ext(x14("H6:H20 D6:D20", x14expr("D6=Inne!A1", 1))), ["col", "del", 5])).tail;
  check("reguła x14 dzieli się poprawnie", [perCell(x14split).G6, perCell(x14split).D7].join() === "G6=Inne!E1,D7=Inne!A2", x14split);
  const gone = (await run(cf("B2:B9", expr("B2>1", 1)) + ext(x14("C2:C9", x14bar)) , ["col", "del", 2, 2])).tail;
  check("po usunięciu kolumn z regułami nie zostają puste pojemniki", gone === "", gone);
  const kept = (await run(ext(x14("C2:C9", x14bar)) .replace("</extLst>", '<ext uri="{INNY}"><x14:cos a="1"/></ext></extLst>'), ["col", "del", 3])).tail;
  check("inne rozszerzenia arkusza zostają", kept === '<extLst><ext uri="{INNY}"><x14:cos a="1"/></ext></extLst>', kept);
  // Excel zapisuje w grupie wykresów przebiegu także kolory: bez wykresów grupa musi zniknąć w całości
  const sparks = (...cells) => `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ${X14NS}><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${cells.map((c) => `<x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"/><x14:colorNegative rgb="FFD00000"/><x14:sparklines><x14:sparkline><xm:f>a!A1:B1</xm:f><xm:sqref>${c}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`).join("")}</x14:sparklineGroups></ext></extLst>`;
  const spark = (await run(sparks("C1"), ["col", "del", 3])).tail, two = (await run(sparks("C1", "E1"), ["col", "del", 3])).tail;
  check("usunięty wykres przebiegu nie zostawia grupy z samymi kolorami", spark === "" && two === sparks("D1"), [spark, two]);
}

// ── 9. kilka reguł x14 w jednym bloku ────────────────────────────────────────
// Excel sam łączy w jeden blok reguły o tym samym zakresie. Domyślny pasek ma progi <x14:cfvo type="autoMin"/>,
// więc szukanie końca progu nie może sięgnąć do następnej reguły.
const orders = (list) => (list.length < 2 ? [list] : list.flatMap((x, i) => orders(list.filter((_, k) => k !== i)).map((rest) => [x, ...rest])));
async function sharedBlock() {
  const block = (order, sq, f, limit) => ext(x14(sq, order.map((k) => [x14auto, x14expr(f, 2), x14icons(3, limit)][k]).join("")));
  for (const [name, op, sheet, ...want] of [
    ["wstawiony wiersz", ["row", "ins", 5], "a", "B13:B19", "$C13=Inne!$B$3", "$D$10"], ["wstawione trzy wiersze", ["row", "ins", 5, 3], "a", "B15:B21", "$C15=Inne!$B$3", "$D$12"],
    ["usunięte wiersze", ["row", "del", 5, 2], "a", "B10:B16", "$C10=Inne!$B$3", "$D$7"],
    ["wstawiona kolumna", ["col", "ins", 2], "a", "C12:C18", "$D12=Inne!$B$3", "$E$9"], ["usunięta kolumna", ["col", "del", 1], "a", "A12:A18", "$B12=Inne!$B$3", "$C$9"],
    ["wiersz wstawiony w drugim arkuszu", ["row", "ins", 1], "Inne", "B12:B18", "$C12=Inne!$B$4", "$D$9"], ["wiersz usunięty w drugim arkuszu", ["row", "del", 1], "Inne", "B12:B18", "$C12=Inne!$B$2", "$D$9"],
    ["kolumna wstawiona w drugim arkuszu", ["col", "ins", 1], "Inne", "B12:B18", "$C12=Inne!$C$3", "$D$9"], ["kolumna usunięta w drugim arkuszu", ["col", "del", 1], "Inne", "B12:B18", "$C12=Inne!$A$3", "$D$9"],
  ]) {
    const bad = [];
    for (const order of orders([0, 1, 2])) {
      const { tail } = await run(block(order, "B12:B18", "$C12=Inne!$B$3", "$D$9"), op, { sheet });
      if (tail !== block(order, ...want)) bad.push(`${order.join("")}: ${[...tail.matchAll(/<xm:(?:f|sqref)>([^<]*)/g)].map((m) => m[1]).join(" ")}`);
    }
    check(`pasek, formuła i ikony w jednym bloku x14, każda kolejność: ${name}`, !bad.length, bad);
  }
}

// ── 7. tabela przestawna wskazuje regułę numerem ─────────────────────────────
async function pivotNumbers() {
  const tail = cf("A2:A10", expr('A1="x"', 1)) + cf("H4:H9", '<cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThan"><formula>5</formula></cfRule>').replace("<conditionalFormatting", '<conditionalFormatting pivot="1"') + cf("K2:K9", expr("K2=1", 3));
  const zip = await JSZip.loadAsync(await O.book([{ name: "a", tail }]));
  zip.file("xl/worksheets/_rels/sheet1.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>');
  zip.file("xl/pivotTables/pivotTable1.xml", '<pivotTableDefinition><location ref="G3:H9"/><conditionalFormats count="1"><conditionalFormat priority="2"><pivotAreas/></conditionalFormat></conditionalFormats></pivotTableDefinition>');
  await R.apply(zip, { sheet: "a", axis: "row", kind: "ins", at: 6 });
  const inSheet = ((await zip.file("xl/worksheets/sheet1.xml").async("string")).match(/pivot="1"[\s\S]*?priority="(\d+)"/) || [])[1];
  const xml = await zip.file("xl/pivotTables/pivotTable1.xml").async("string"), inPivot = (xml.match(/<conditionalFormat priority="(\d+)"/) || [])[1];
  check("numer reguły tabeli przestawnej ten sam w arkuszu i w tabeli", inSheet === inPivot && inSheet === "3" && xml.includes('ref="G3:H10"'), [inSheet, inPivot, xml]);
}

// ── 6. losowo: niezależny wzorzec i czytnik aplikacji ────────────────────────
const FE = global.FormulaEngine;
const cellAt = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { r: +m[2] - 1, c: colNum(m[1]) - 1 }; };
const app = vm.createContext({
  console, XLSX: { utils: { encode_cell: ({ r, c }) => { app.onRead?.(); return O.colName(c + 1) + (r + 1); }, decode_range: (ref) => { const [a, b] = ref.split(":"); return { s: cellAt(a), e: cellAt(b || a) }; } } },
  DOMParser, FormulaEngine: FE, fcBaseCtx: null,
  currentDxfs: ["#c0", "#c1", "#c2"].map((fillColor) => ({ fillColor })), currentCFRules: null, cfEvalCache: new Map(), currentTables: {}, sheetDataStamp: 0, workbook: null,
});
vm.runInContext(`${fs.readFileSync(path.join(root, "app", "conditional-formatting.js"), "utf8")}
function fcContext(sheet, r, c) { fcBaseCtx = fcBaseCtx || { get: (sh, rr, cc) => { const x = workbook.Sheets[sh || sheet][XLSX.utils.encode_cell({ r: rr, c: cc })]; return x ? x.v : null; }, bounds: () => ({ r2: 60, c2: 40 }) }; return { ...fcBaseCtx, sheet, r, c }; }`, app);
function readerColors(xml) {
  const sheet = { "!ref": "A1:AN60" };
  for (const m of xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*>(?:<is><t>([^<]*)<\/t><\/is>|<v>([^<]*)<\/v>)<\/c>/g)) sheet[m[1]] = m[2] != null ? { t: "s", v: m[2] } : { t: "n", v: +m[3] };
  app.workbook = { Sheets: { a: sheet } };
  app.currentCFRules = new Map([["a", app.parseSheetCF(O.tailOf(xml) ? `<w>${O.tailOf(xml)}</w>` : "<w></w>", null)]]);
  app.fcBaseCtx = null;
  app.sheetDataStamp++;
  const m = app.getSheetCFMap("a");
  return (r, c) => { const v = m.at(r - 1, c - 1); return v ? +v.fillColor.slice(2) : null; };
}
let seed = +(process.env.SEED || 20261227);
const rnd = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor(seed / 65536) % n; };
const pick = (list) => list[rnd(list.length)];

// ── 8. krawędź arkusza ───────────────────────────────────────────────────────
// Wyrocznia Excela (2026-12-28, B1:B10, „x” w A6): zakres „dwa wiersze wyżej” w drugim wierszu zawija się do prawie całej
// kolumny, więc COUNTIF widzi „x” i koloruje B2 (oprócz B7 i B8).
async function edges() {
  const x = (ref) => `<c r="${ref}" t="inlineStr"><is><t>x</t></is></c>`;
  const page = (rows, tail) => `<sheetData>${rows}</sheetData>${tail}`;
  let reads = 0;
  const count = (xml, cells) => {
    const at = readerColors(xml);
    reads = 0;
    app.onRead = () => { if (++reads > 2e5) throw new Error("za dużo odczytów"); };
    try { return cells.map((c) => at(...c)); } finally { app.onRead = null; }
  };
  const two = count(page(`<row r="6">${x("A6")}</row>`, cf("B1:B10", expr('COUNTIF(A1048575:A1048576,"x")&gt;0', 1))), Array.from({ length: 10 }, (_, i) => [i + 1, 2]));
  check("zakres zawinięty za krawędź liczy się jak w Excelu", two.map((v, i) => (v === null ? "" : `B${i + 1} `)).join("") === "B2 B7 B8 ", two);
  const big = count(page(`<row r="6">${x("A6")}</row>`, cf("A1:C3", expr('COUNTIF(XFC1048574:XFD1048576,"x")&gt;0', 1))), [[1, 1], [2, 2], [3, 3]]);
  check("ogromny zawinięty zakres nie czyta miliardów komórek (pełny silnik)", reads < 2e5 && big[1] === 0, [reads, big]);
  app.FormulaEngine = undefined;
  const mini = count(page(`<row r="6">${x("A6")}</row>`, cf("A1:C3", expr("SUM(XFC1048574:XFD1048576)&gt;=0", 1))), [[1, 1], [2, 2], [3, 3]]);
  app.FormulaEngine = FE;
  check("ogromny zawinięty zakres nie czyta miliardów komórek (mini-silnik)", reads < 2e5 && mini[1] === 0, [reads, mini]);

  // „x” naprawdę stoi w ostatniej kolumnie / ostatnim wierszu: reguła idzie za nim (jak Excel: XFC1, A1048575)
  const f = async (op, data) => (await run(O.SETS.koniec, op, { data })).tail;
  const col = await f(["col", "del", 2], FAR), row = await f(["row", "del", 2], FAR), none = await f(["col", "del", 2]);
  check("odwołanie do prawdziwej komórki na końcu arkusza idzie za nią", col.includes('XFC1="x"') && row.includes('A1048575="x"') && none.includes('XFD1="x"'), [col, row, none]);

  // zakres reguły i listy do ostatniego wiersza/kolumny dalej tam sięga, przesuwa się tylko początek (Excel, 2026-12-29)
  const toEnd = cf("B2:B1048576", expr("$A2=1", 1)) + cf("C6:C1048576", expr("$A6=2", 2)) + cf("H2:XFD2", expr("H$1=3", 3)) + '<dataValidations count="1"><dataValidation type="custom" sqref="D2:D1048576"><formula1>D2=1</formula1></dataValidation></dataValidations>';
  const ends = async (op) => { const { tail } = await run(toEnd, op); return rulesOf(tail).map((q) => `${q.rects.map((g) => `${O.colName(g.c1)}${g.r1}:${O.colName(g.c2)}${g.r2}`)} ${q.f}`).join(" | "); };
  for (const [op, want] of [
    [["row", "del", 3, 2], "B2:B1048576 $A2=1 | C4:C1048576 $A4=2 | H2:XFD2 H$1=3 | D2:D1048576 D2=1"],
    [["row", "del", 5], "B2:B1048576 $A2=1 | C5:C1048576 $A5=2 | H2:XFD2 H$1=3 | D2:D1048576 D2=1"],
    [["row", "del", 1048575, 2], "B2:B1048576 $A2=1 | C6:C1048576 $A6=2 | H2:XFD2 H$1=3 | D2:D1048576 D2=1"],
    [["col", "del", 3, 2], "B2:B1048576 $A2=1 | F2:XFD2 F$1=3"],
  ]) { const got = await ends(op); check(`zakres do końca arkusza po ${op.join(" ")} jak w Excelu`, got === want, got); }
}

// Wzorzec: komórka po operacjach ma kolor jak przed nimi, a warunek z usuniętą komórką przestaje działać.
function randomCase() {
  const rules = [];
  for (let i = 0; i < 1 + rnd(3); i++) {
    const rects = [];
    for (let k = 0; k < 1 + rnd(3); k++) {
      const r1 = 1 + rnd(16), c1 = 1 + rnd(14), kind = rnd(5); // 0: całe kolumny, 1: całe wiersze
      const q = { r1: kind ? r1 : 1, c1: kind === 1 ? 1 : c1, r2: kind ? r1 + rnd(9) : MAX_R, c2: kind === 1 ? MAX_C : c1 + rnd(4) };
      if (!rects.some((p) => p.r1 <= q.r2 && q.r1 <= p.r2 && p.c1 <= q.c2 && q.c1 <= p.c2)) rects.push(q);
    }
    const r = Math.min(...rects.map((q) => q.r1)), c = Math.min(...rects.map((q) => q.c1));
    const ref = () => ({ ar: rnd(3) === 0, ac: rnd(3) === 0, dr: rnd(5) - 2, dc: rnd(5) - 2, r: 1 + rnd(24), c: 1 + rnd(18) });
    rules.push({ rects, r, c, refs: rnd(3) === 0 ? [ref(), ref()] : [ref()], neg: rnd(4) === 0, dxf: i % 3, pri: (i + 1) * (1 + rnd(3)) + i * 3, x14: rnd(5) === 0 });
  }
  // co druga reguła x14 dostaje drugą na tym samym zakresie, czyli w tym samym bloku
  for (const x of rules.filter((y) => y.x14 && rnd(2))) rules.push({ ...x, refs: x.refs.map((q) => ({ ...q, dr: rnd(5) - 2, dc: rnd(5) - 2 })), neg: !x.neg, dxf: (x.dxf + 1) % 3 });
  rules.sort((a, b) => a.pri - b.pri).forEach((x, i, all) => { if (i && x.pri <= all[i - 1].pri) x.pri = all[i - 1].pri + 1; });
  // współrzędne odwołania z komórki (r, c); poza arkuszem = pusta komórka na przeciwnym brzegu
  const target = (q, r, c) => ({ r: q.ar ? q.r : r + q.dr, c: q.ac ? q.c : c + q.dc });
  const text = (x) => {
    const one = (q) => { const t = target(q, x.r, x.c); return `${q.ac ? "$" : ""}${O.colName(wrap(t.c, MAX_C))}${q.ar ? "$" : ""}${wrap(t.r, MAX_R)}${x.neg ? "<>" : "="}"x"`; };
    return x.refs.length > 1 ? `AND(${x.refs.map(one).join(",")})` : one(x.refs[0]);
  };
  const sq = (x) => x.rects.map((q) => `${O.colName(q.c1)}${q.r1}${q.r1 === q.r2 && q.c1 === q.c2 ? "" : `:${O.colName(q.c2)}${q.r2}`}`).join(" ");
  const escF = (f) => f.replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const main = rules.filter((x) => !x.x14).map((x) => cf(sq(x), expr(escF(text(x)), x.pri, x.dxf))).join("");
  // bloki x14: reguły o tym samym zakresie razem, w losowej kolejności, z domyślnym paskiem, paskiem z progiem i ikonami
  const blocks = new Map(), limits = [];
  for (const x of rules.filter((y) => y.x14)) {
    if (!blocks.has(x.rects)) blocks.set(x.rects, []);
    blocks.get(x.rects).push(`<x14:cfRule type="expression" dxfId="${x.dxf}" priority="${x.pri}" id="{0000000C-1111-4222-8333-444444444444}"><xm:f>${escF(text(x))}</xm:f></x14:cfRule>`);
  }
  for (const [rects, list] of blocks) {
    const limit = () => { const q = { rects, r: 1 + rnd(24), c: 1 + rnd(18) }; limits.push(q); return `$${O.colName(q.c)}$${q.r}`; };
    for (const make of [() => x14auto, () => x14bar.replace("$A$1", () => limit()), () => x14icons(900 + limits.length, limit())]) if (rnd(2)) list.splice(rnd(list.length + 1), 0, make());
  }
  const more = [...blocks].map(([rects, list]) => x14(sq({ rects }), list.join(""))).join("");
  const ops = Array.from({ length: 1 + rnd(4) }, () => [pick(["row", "col"]), pick(["ins", "del"]), 1 + rnd(22), 1 + rnd(3)]);
  // miejsce komórki po wszystkich operacjach albo null, gdy któraś ją usunęła
  const place = (r, c) => {
    for (const [axis, kind, at, n] of ops) {
      const v = axis === "row" ? r : c;
      if (kind === "del" && v >= at && v < at + n) return null;
      const d = v < at ? 0 : kind === "ins" ? n : -n;
      if (axis === "row") r += v < 1 ? 0 : d; else c += v < 1 ? 0 : d; // za krawędzią (v < 1) nic się nie usuwa
    }
    return [r, c];
  };
  // Odwołanie za krawędź (puste) może po wstawieniu trafić w nowy pusty wiersz, a gdy potem ten wiersz zniknie, dostaje #REF!.
  // To jedyny przypadek bez jednej dobrej odpowiedzi, więc takiej komórki nie sprawdzamy.
  const unsure = ops.some(([axis, kind], i) => kind === "ins" && ops.slice(i + 1).some(([a, k]) => a === axis && k === "del"));
  const color = (r, c) => {
    for (const x of rules) {
      if (!x.rects.some((q) => has(q, r, c))) continue;
      const on = x.refs.map((q) => target(q, r, c));
      if (unsure && x.neg && on.some((t) => t.r < 1 || t.c < 1)) return undefined;
      if (on.every((t) => place(t.r, t.c) && (t.r >= 1 && t.c >= 1 && t.r <= 34 && t.c <= 26 && O.isX(t.r, t.c)) !== x.neg)) return x.dxf;
    }
    return null;
  };
  // progi pasków i ikon w pliku po operacjach; reguła znika razem z ostatnią komórką swojego zakresu
  const alive = (q) => some(q.r1, q.r2, MAX_R).some((r) => some(q.c1, q.c2, MAX_C).some((c) => place(r, c)));
  const wantLimits = limits.filter((x) => x.rects.some(alive)).map((x) => { const to = place(x.r, x.c); return to ? `$${O.colName(to[1])}$${to[0]}` : "#REF!"; }).sort().join(" ");
  return { tail: main + (more ? ext(more) : ""), op: ops, place, color, wantLimits, shared: [...blocks.values()].some((list) => list.length > 1) };
}
// kolor z zapisanego pliku liczony tu od nowa: reguły z rulesOf, wartości z arkusza
function fileColors(xml) {
  const vals = new Map([...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*><is><t>([^<]*)</g)].map((m) => [m[1], m[2]]));
  const rules = rulesOf(O.tailOf(xml)).filter((x) => x.type === "expression").sort((a, b) => a.pri - b.pri);
  const all = rules.map((x) => x.pri);
  if (new Set(all).size !== all.length) return null;
  return (r, c) => {
    for (const x of rules) {
      if (!x.rects.some((q) => has(q, r, c))) continue;
      const f = formulaAt(x, r, c);
      if (!f.includes("#REF!") && [...f.matchAll(/\$?([A-Z]+)\$?(\d+)(=|<>)"x"/g)].every((m) => (vals.get(m[1] + m[2]) === "x") === (m[3] === "="))) return x.dxf;
    }
    return null;
  };
}
async function randomCases(runs) {
  const bad = [];
  let compared = 0, colored = 0, whole = 0, shared = 0;
  for (let n = 0; n < runs && bad.length < 5; n++) {
    const k = randomCase();
    const { ok, xml, tail } = await run(k.tail, k.op);
    const file = fileColors(xml), reader = readerColors(xml);
    if (!ok || !file) { bad.push(`${k.op.join(" ")}: powtórzone numery kolejności: ${tail}`); continue; }
    if (k.shared) shared++;
    const limits = [...tail.matchAll(/<x14:cfvo type="num"><xm:f>([^<]*)/g)].map((m) => m[1]).sort().join(" ");
    if (limits !== k.wantLimits) { bad.push(`${k.op.join(" ")}: progi ${limits}, mają być ${k.wantLimits}\n   przed: ${k.tail}\n   po: ${tail}`); continue; }
    for (let r = 1; r <= 30; r++) for (let c = 1; c <= 24; c++) {
      const to = k.place(r, c), want = to && k.color(r, c);
      if (!to || want === undefined) continue;
      const [nr, nc] = to, got = file(nr, nc), app1 = reader(nr, nc);
      compared++;
      if (want !== null) colored++;
      if (k.tail.includes(String(MAX_R)) || k.tail.includes("XFD")) whole++;
      if (got !== want || app1 !== want) { bad.push(`${k.op.join(" ")} ${O.colName(c)}${r}: ma być ${want}, w pliku ${got}, w aplikacji ${app1}\n   przed: ${k.tail}\n   po: ${tail}`); r = 99; break; }
    }
  }
  check(`losowo: ${runs} plików, ${compared} komórek (${colored} kolorowych, ${whole} przy całych kolumnach i wierszach albo krawędzi, ${shared} plików z kilkoma regułami x14 w bloku), plik i aplikacja jak wzorzec`, !bad.length, bad.join("\n"));
}

(async () => {
  await excelCases();
  await untouched();
  await sharedBlock();
  await pivotNumbers();
  await edges();
  await randomCases(+(process.env.RUNS || 400));
  if (fails.length) { console.error(`✗ cf-rules-move: ${fails.length} nie przeszło`); process.exit(1); }
  console.log("✓ cf-rules-move");
})();
