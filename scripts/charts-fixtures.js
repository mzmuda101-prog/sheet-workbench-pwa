// charts-fixtures.js — skoroszyty z danymi i gotowymi obiektami (wykresy, obrazek, notatka, tabela) do testów wykresów.
const O = require("./row-ops-oracle/cf-ranges.js");
const JSZip = require("../lib/jszip.min.js");

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const ODD = "Zł & 'moje' <x>";
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
const DATA = [["Sty", 10, 5], ["Lut", 20.5, 6], ["Mar", -8, 7], ["Kwi", 12, 4]];
const rowsXml = `<row r="1">${txt("A1", "Miesiąc")}${txt("B1", "Sprzedaż")}${txt("C1", "Koszt")}</row>${DATA.map((d, i) => `<row r="${i + 2}">${txt(`A${i + 2}`, d[0])}<c r="B${i + 2}"><v>${d[1]}</v></c><c r="C${i + 2}"><v>${d[2]}</v></c></row>`).join("")}`;
const data = `<sheetData>${rowsXml}</sheetData>`;

// opis wykresu taki, jaki panel daje do zapisu
function chart(kind, stack = "", sheet = "Dane") {
  const q = /^\w+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
  const src = (col, a, b, pts) => ({ f: `${q}!$${col}$${a}${b > a ? `:$${col}$${b}` : ""}`, pts });
  const xy = kind === "scatter";
  const ser = (col, name, i) => ({
    name: src(col, 1, 1, [name]), cat: xy ? src("B", 2, 5, DATA.map((d) => d[1])) : src("A", 2, 5, DATA.map((d) => d[0])),
    val: src(col, 2, 5, DATA.map((d) => d[i])), line: kind === "line",
  });
  return { kind, stack, title: { text: "Wyniki" }, legend: true, lang: "pl", fromCol: 4, fromRow: 0, series: kind === "pie" ? [ser("B", "Sprzedaż", 1)] : xy ? [ser("C", "Koszt", 2)] : [ser("B", "Sprzedaż", 1), ser("C", "Koszt", 2)] };
}

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CH = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const num = (col) => `<c:numRef><c:f>Dane!$${col}$2:$${col}$5</c:f></c:numRef>`;
const ser = (i, col, extra = "") => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Dane!$${col}$1</c:f></c:strRef></c:tx>${extra}<c:cat><c:strRef><c:f>Dane!$A$2:$A$5</c:f></c:strRef></c:cat><c:val>${num(col)}</c:val></c:ser>`;
const axes = (a, b) => `<c:catAx><c:axId val="${a}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="${b}"/></c:catAx><c:valAx><c:axId val="${b}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="${a}"/></c:valAx>`;
const ids = (a, b) => `<c:axId val="${a}"/><c:axId val="${b}"/>`;
const space = (plot, head = "") => `${X}<c:chartSpace xmlns:c="${CH}" xmlns:a="${A}" xmlns:r="${NS_REL}">${head}<c:chart><c:autoTitleDeleted val="1"/>${plot}<c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
const plot = (s) => `<c:plotArea><c:layout/>${s}</c:plotArea>`;
const bars = (dir, sers, a, b, group = "clustered") => `<c:barChart><c:barDir val="${dir}"/><c:grouping val="${group}"/><c:varyColors val="0"/>${sers}${ids(a, b)}</c:barChart>`;
const COLUMN = space(plot(bars("col", ser(0, "B"), 1, 2) + axes(1, 2)));
const COMPLEX = {
  "3d": space(`<c:view3D><c:rotX val="15"/><c:rotY val="20"/></c:view3D>${plot(`<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser(0, "B")}${ids(1, 2)}<c:axId val="0"/></c:bar3DChart>${axes(1, 2)}`)}`),
  combo: space(plot(`${bars("col", ser(0, "B"), 1, 2)}<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser(1, "C")}${ids(1, 2)}</c:lineChart>${axes(1, 2)}`)),
  pivot: space(plot(bars("col", ser(0, "B"), 1, 2) + axes(1, 2)), '<c:pivotSource><c:name>[plik.xlsx]Dane!Przestawna1</c:name><c:fmtId val="0"/></c:pivotSource>'),
  area: space(plot(`<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser(0, "B")}${ids(1, 2)}</c:areaChart>${axes(1, 2)}`)),
};
// Uwaga: przechodzi walidator Open XML SDK, ale Excel odrzuca go już bez nas (2026-12-29); sprawdza tylko, że bajty zostają. 3D, kombinowany,
// warstwowy i przestawny Excel otwiera, także z wykresem dodanym obok.
const CHARTEX = `${X}<cx:chartSpace xmlns:a="${A}" xmlns:r="${NS_REL}" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Dane!$A$2:$A$5</cx:f></cx:strDim><cx:numDim type="val"><cx:f>Dane!$B$2:$B$5</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall" uniqueId="{00000000-1111-4222-8333-444444444444}"><cx:dataId val="0"/><cx:layoutPr><cx:subtotals/></cx:layoutPr></cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>`;
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64");

const pos = (p, r, h = 12) => `<${p}from><${p}col>5</${p}col><${p}colOff>0</${p}colOff><${p}row>${r}</${p}row><${p}rowOff>0</${p}rowOff></${p}from><${p}to><${p}col>11</${p}col><${p}colOff>0</${p}colOff><${p}row>${r + h}</${p}row><${p}rowOff>0</${p}rowOff></${p}to>`;
const frame = (p, id, rid, r) => `<${p}twoCellAnchor>${pos(p, r)}<${p}graphicFrame macro=""><${p}nvGraphicFramePr><${p}cNvPr id="${id}" name="Wykres ${id}"/><${p}cNvGraphicFramePr/></${p}nvGraphicFramePr><${p}xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></${p}xfrm><a:graphic><a:graphicData uri="${CH}"><c:chart xmlns:c="${CH}" r:id="${rid}"/></a:graphicData></a:graphic></${p}graphicFrame><${p}clientData/></${p}twoCellAnchor>`;
const picture = (p, id, rid) => `<${p}oneCellAnchor><${p}from><${p}col>0</${p}col><${p}colOff>0</${p}colOff><${p}row>8</${p}row><${p}rowOff>0</${p}rowOff></${p}from><${p}ext cx="95250" cy="95250"/><${p}pic><${p}nvPicPr><${p}cNvPr id="${id}" name="Obraz ${id}"/><${p}cNvPicPr/></${p}nvPicPr><${p}blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></${p}blipFill><${p}spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></${p}spPr></${p}pic><${p}clientData/></${p}oneCellAnchor>`;
// jak zapisuje Excel: <mc:AlternateContent> w środku kotwicy, z zastępczym kształtem dla starszych wersji
const frameEx = (id, rid, r) => `<xdr:twoCellAnchor>${pos("xdr:", r)}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Wykres ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`;
const drawing = (p, body) => `${X}<${p}wsDr xmlns${p ? `:${p.slice(0, -1)}` : ""}="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A}" xmlns:r="${NS_REL}">${body}</${p}wsDr>`;

// charts: { nazwaPliku: xml }, body(drawing) z rId w kolejności: wykresy, potem obrazek; rels: dodatkowe relacje arkusza
async function book({ tail = "", sheet = "Dane", draw = null, charts = [], image = false, ex = false, extra = {}, types = "", sheetRels = [] } = {}) {
  const buf = await O.book([{ name: "Dane", tail, data }, { name: "Drugi", tail: "", data }]);
  const zip = await JSZip.loadAsync(buf);
  const put = async (p, fn) => zip.file(p, fn(await zip.file(p).async("string")));
  const ct = [types];
  const rels = [...sheetRels];
  if (draw != null) {
    rels.push(`<Relationship Id="rId1" Type="${NS_REL}/drawing" Target="../drawings/drawing1.xml"/>`);
    zip.file("xl/drawings/drawing1.xml", draw);
    ct.push('<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>');
    const dr = charts.map((xml, i) => {
      zip.file(`xl/charts/chart${i + 1}.xml`, xml);
      ct.push(`<Override PartName="/xl/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      return `<Relationship Id="rId${i + 1}" Type="${NS_REL}/chart" Target="../charts/chart${i + 1}.xml"/>`;
    });
    if (ex) {
      zip.file("xl/charts/chartEx1.xml", CHARTEX);
      ct.push('<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/>');
      dr.push(`<Relationship Id="rId${dr.length + 1}" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="../charts/chartEx1.xml"/>`);
    }
    if (image) {
      zip.file("xl/media/image1.png", PNG);
      ct.push('<Default Extension="png" ContentType="image/png"/>');
      dr.push(`<Relationship Id="rId${dr.length + 1}" Type="${NS_REL}/image" Target="../media/image1.png"/>`);
    }
    if (dr.length) zip.file("xl/drawings/_rels/drawing1.xml.rels", `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${dr.join("")}</Relationships>`);
  }
  for (const [p, xml] of Object.entries(extra)) zip.file(p, xml);
  if (rels.length) zip.file("xl/worksheets/_rels/sheet1.xml.rels", `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`);
  if (rels.length) await put("xl/worksheets/sheet1.xml", (s) => (/xmlns:r=/.test(s) ? s : s.replace(/<worksheet\b/, `<worksheet xmlns:r="${NS_REL}"`)));
  await put("[Content_Types].xml", (s) => s.replace(/<\/Types>/, `${ct.join("")}</Types>`).replace(/(<Types[^>]*>)([\s\S]*?)(<Default Extension="png"[^>]*>)/, "$1$3$2"));
  if (sheet !== "Dane") await put("xl/workbook.xml", (s) => s.replace('name="Dane"', `name="${sheet.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")}"`));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

const D = '<drawing r:id="rId1"/>';
const CF = '<conditionalFormatting sqref="B2:B5"><cfRule type="duplicateValues" dxfId="0" priority="1"/></conditionalFormatting>';
const VML = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>';
const NOTE = {
  extra: {
    "xl/comments1.xml": `${X}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ja</author></authors><commentList><comment ref="B2" authorId="0"><text><t>Uwaga</t></text></comment></commentList></comments>`,
    "xl/drawings/vmlDrawing1.vml": VML,
    "xl/tables/table1.xml": `${X}<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Tabela1" displayName="Tabela1" ref="A1:C5"><autoFilter ref="A1:C5"/><tableColumns count="3"><tableColumn id="1" name="Miesiąc"/><tableColumn id="2" name="Sprzedaż"/><tableColumn id="3" name="Koszt"/></tableColumns></table>`,
  },
  types: '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
  sheetRels: [`<Relationship Id="rId2" Type="${NS_REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>`, `<Relationship Id="rId3" Type="${NS_REL}/comments" Target="../comments1.xml"/>`, `<Relationship Id="rId4" Type="${NS_REL}/table" Target="../tables/table1.xml"/>`],
};
const NOTE_TAIL = '<legacyDrawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId4"/></tableParts>';
const books = async () => ({
  czysty: await book(),
  "reguły i marginesy": await book({ tail: `${CF}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><extLst><ext uri="{00000000-0000-0000-0000-000000000001}"/></extLst>` }),
  "notatka i tabela": await book({ ...NOTE, tail: `${CF}${NOTE_TAIL}` }),
  "wykres, obrazek, notatka i tabela": await book({ ...NOTE, tail: `${CF}${D}${NOTE_TAIL}`, charts: [COLUMN], image: true, draw: drawing("xdr:", frame("xdr:", 2, "rId1", 1) + picture("xdr:", 7, "rId2")) }),
  "obrazek, rysunek bez przedrostka": await book({ tail: D, image: true, draw: drawing("", picture("", 1, "rId1")) }),
  "pusty rysunek": await book({ tail: D, draw: drawing("xdr:", "").replace("></xdr:wsDr>", "/>") }),
  "złożone wykresy": await book({ tail: D, charts: Object.values(COMPLEX), ex: true, draw: drawing("xdr:", Object.keys(COMPLEX).map((k, i) => frame("xdr:", i + 2, `rId${i + 1}`, i * 14)).join("") + frameEx(9, "rId5", 60)) }),
  "dziwna nazwa arkusza": await book({ sheet: ODD }),
});
// wykres wypełniony obrazkiem; ten sam plik obrazka jest (albo nie) tłem drugiego arkusza
async function withImage(background, target = "../media/image1.png") {
  const filled = COLUMN.replace("<c:cat>", '<c:spPr><a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr><c:invertIfNegative val="0"/><c:cat>');
  const rels = (type, to) => `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${NS_REL}/${type}" Target="${to}"/></Relationships>`;
  const zip = await JSZip.loadAsync(await book({ tail: D, charts: [filled], draw: drawing("xdr:", frame("xdr:", 2, "rId1", 1)), types: '<Default Extension="png" ContentType="image/png"/>', extra: { "xl/media/image1.png": PNG, "xl/charts/_rels/chart1.xml.rels": rels("image", "../media/image1.png") } }));
  if (background) {
    zip.file("xl/worksheets/_rels/sheet2.xml.rels", rels("image", target));
    zip.file("xl/worksheets/sheet2.xml", (await zip.file("xl/worksheets/sheet2.xml").async("string")).replace("</worksheet>", '<picture r:id="rId1"/></worksheet>').replace(/<worksheet\b(?![^>]*xmlns:r=)/, `<worksheet xmlns:r="${NS_REL}"`));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
const ownImage = () => withImage(false);
const sharedImage = async () => ({ "obrazek jest też tłem arkusza": await withImage(true), "obrazek jest też tłem arkusza (inne litery w ścieżce)": await withImage(true, "../Media/Image1.png") });
module.exports = { NOTE, NOTE_TAIL, frameEx, ownImage, sharedImage, books, book, chart, ODD, COLUMN, COMPLEX, DATA, drawing, frame, picture, space, plot, bars, axes, ser };
