// @ts-check
// charts-file.js — wykresy w pliku .xlsx: odczyt, dodanie i usunięcie.
//
// Działa na paczce ZIP tekstowo, jak cf-rules.js (JSZip albo WasmZipProxy; test w Node: scripts/charts-file-test.js).
// Rysowanie: charts-draw.js, panel: charts-ui.js. Zasady zapisu:
//   • arkusz ma najwyżej jeden <drawing>: nowy wykres dopisujemy do rysunku, który już jest, a reszty XML nie ruszamy;
//   • istniejących wykresów nigdy nie przepisujemy. Rodzaje spoza szóstki (3D, kombo, przestawne, chartEx…) tylko wymieniamy
//     z nazwy ({ other }) i nie dajemy ich usunąć, więc zostają w pliku co do bajtu;
//   • wykres wskazuje ścieżka jego części w paczce (`path`).

const swbChartsFile = (() => {
  const { workbookInfo, util } = typeof swbSheetOps !== "undefined" ? swbSheetOps : require("./sheet-ops.js");
  const { read: readPart, write, relsPathOf, dirOf, resolveTarget, escText } = util;
  const { xml: X, _sheetTree: sheetTree } = typeof swbCfRules !== "undefined" ? swbCfRules : require("./cf-rules.js");
  const { parse, all, attr, splice, textOf } = X;
  /** @typedef {{ local: string, prefix: string, tag: string, start: number, openEnd: number, closeStart: number, end: number, kids: Node[] }} Node */
  /** @typedef {{ id: string, type: string, target: string, external: boolean, start: number, end: number }} Rel */

  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const OD = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const NS_RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
  const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
  const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
  // elementy arkusza, które w schemacie stoją za <drawing>
  const AFTER_DRAWING = ["legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst", "AlternateContent"];

  /** @param {Node | undefined} node @param {string} local @returns {Node | undefined} */
  const kid = (node, local) => node?.kids.find((n) => n.local === local);
  /** @param {Node | undefined} node @param {string} local @returns {string | null} */
  const val = (node, local) => { const n = kid(node, local); return n ? attr(n.tag, "val") : null; };
  /** Wartość logiczna: sam znacznik bez val znaczy „tak”. @param {Node | undefined} node @param {string} local @param {boolean} missing */
  const flag = (node, local, missing) => { const n = kid(node, local); return n ? !/^(?:0|false)$/.test(attr(n.tag, "val") ?? "1") : missing; };
  /** @param {string | null} s */
  const numOrNull = (s) => (s == null || s === "" || !Number.isFinite(Number(s)) ? null : Number(s));

  // ── relacje i typy części ────────────────────────────────────────────────────
  /** @param {string | null} xml @returns {Rel[]} */
  const relsOf = (xml) => (xml ? all(parse(xml), "Relationship") : []).map((/** @type {Node} */ n) => ({
    id: attr(n.tag, "Id") || "", type: attr(n.tag, "Type") || "", target: attr(n.tag, "Target") || "", external: attr(n.tag, "TargetMode") === "External", start: n.start, end: n.end,
  }));
  /** Relacje części: { xml, list } @param {any} zip @param {string} part */
  async function relsFor(zip, part) {
    const xml = await readPart(zip, relsPathOf(part));
    return { xml, list: relsOf(xml) };
  }
  /** Dopisek przed końcem korzenia, także gdy ten jest pusty (<Root/>). @param {string} xml @param {string} local @param {(prefix: string) => string} text */
  function append(xml, local, text) {
    const root = parse(xml).find((/** @type {Node} */ n) => n.local === local);
    if (!root) throw new Error(`brak <${local}>`);
    return root.closeStart === root.end // samozamknięty
      ? splice(xml, [{ start: root.start, end: root.end, text: `${root.tag.replace(/\s*\/>$/, ">")}${text(root.prefix)}</${root.prefix}${local}>` }])
      : splice(xml, [{ start: root.closeStart, end: root.closeStart, text: text(root.prefix) }]);
  }
  /** @param {any} zip @param {string} part @param {string} type @param {string} target @returns {Promise<string>} rId nowej relacji */
  async function addRel(zip, part, type, target) {
    const { xml, list } = await relsFor(zip, part);
    let n = 1;
    while (list.some((r) => r.id === `rId${n}`)) n++;
    write(zip, relsPathOf(part), append(xml || `${HEAD}<Relationships xmlns="${NS_RELS}"></Relationships>`, "Relationships", (p) => `<${p}Relationship Id="rId${n}" Type="${OD}/${type}" Target="${target}"/>`));
    return `rId${n}`;
  }
  /** @param {any} zip @param {string} part @param {string} id */
  async function dropRel(zip, part, id) {
    const { xml, list } = await relsFor(zip, part);
    const left = list.filter((r) => r.id !== id);
    if (!left.length) zip.remove(relsPathOf(part));
    else write(zip, relsPathOf(part), splice(xml, list.filter((r) => r.id === id).map((r) => ({ start: r.start, end: r.end, text: "" }))));
  }
  /** @param {any} zip @param {string} part @param {string} type */
  async function addType(zip, part, type) {
    write(zip, "[Content_Types].xml", append(await readPart(zip, "[Content_Types].xml"), "Types", (p) => `<${p}Override PartName="/${part}" ContentType="${type}"/>`));
  }
  /** Usuwa część razem z jej relacjami i wpisem o typie. @param {any} zip @param {string} part */
  async function dropPart(zip, part) {
    zip.remove(part);
    if (zip.file(relsPathOf(part))) zip.remove(relsPathOf(part));
    const ct = await readPart(zip, "[Content_Types].xml");
    const gone = all(parse(ct), "Override").filter((/** @type {Node} */ n) => (attr(n.tag, "PartName") || "").toLowerCase() === `/${part}`.toLowerCase());
    if (gone.length) write(zip, "[Content_Types].xml", splice(ct, gone.map((/** @type {Node} */ n) => ({ start: n.start, end: n.end, text: "" }))));
  }
  /** @param {any} zip @param {string} dir @param {string} base */
  function freePart(zip, dir, base) {
    const taken = new Set(Object.keys(zip.files).map((p) => p.toLowerCase())); // nazwy części nie rozróżniają wielkości liter
    let n = 1;
    while (taken.has(`${dir}/${base}${n}.xml`)) n++;
    return `${dir}/${base}${n}.xml`;
  }

  // ── arkusz i jego rysunek ────────────────────────────────────────────────────
  /** @param {any} zip @param {string} sheet */
  async function sheetDrawing(zip, sheet) {
    const info = await workbookInfo(zip);
    const path = info.sheets.find((/** @type {any} */ s) => s.name === sheet)?.path;
    const xml = path && await readPart(zip, path);
    if (!xml) throw new Error("brak arkusza");
    const tree = sheetTree(xml);
    /** @type {Node | undefined} */
    const node = tree.kids.find((/** @type {Node} */ n) => n.local === "drawing");
    const { list } = await relsFor(zip, path);
    const rel = node && list.find((r) => r.id === relId(node.tag));
    const part = rel && !rel.external ? resolveTarget(dirOf(path), rel.target) : null;
    const drawing = part && await readPart(zip, part);
    return { info, path, xml, tree, node, rel, part, drawing };
  }
  /** r:id bez względu na przedrostek przestrzeni nazw @param {string} tag */
  const relId = (tag) => /\s[\w.-]+:id\s*=\s*["']([^"']*)["']/.exec(tag)?.[1] || "";
  /** @param {string} xml */
  const anchorsOf = (xml) => (parse(xml).find((/** @type {Node} */ n) => n.local === "wsDr")?.kids || []).filter((/** @type {Node} */ n) => /Anchor$|^AlternateContent$/.test(n.local));
  /** @param {string} xml @param {Node} anchor */
  function placeOf(xml, anchor) {
    /** @param {string} end @param {string} what */
    const at = (end, what) => { const n = all(all([anchor], end).slice(0, 1), what)[0]; return n ? Number(textOf(xml, n)) || 0 : 0; };
    const r1 = at("from", "row"), c1 = at("from", "col");
    const cy = Number(attr(all([anchor], "ext")[0]?.tag || "", "cy")) || 0; // oneCellAnchor: rozmiar w EMU, wiersz to zwykle 190500
    return { r1, c1, r2: Math.max(at("to", "row"), r1 + Math.ceil(cy / 190500)), c2: Math.max(at("to", "col"), c1) };
  }

  // ── odczyt ───────────────────────────────────────────────────────────────────
  /** Źródło wartości albo etykiet: formuła + zapisane przy niej wartości. @param {string} xml @param {Node | undefined} node @returns {SwbChartSource | null} */
  function sourceOf(xml, node) {
    if (!node) return null;
    const ref = node.kids.find((n) => /Ref$|Lit$/.test(n.local));
    if (!ref) { const v = kid(node, "v"); return v ? { f: null, pts: [textOf(xml, v)] } : null; }
    const cache = /Lit$/.test(ref.local) ? ref : ref.kids.find((n) => /Cache$/.test(n.local));
    const f = kid(ref, "f");
    const isNum = /^num/.test(ref.local);
    let count = Number(val(cache, "ptCount")) || 0; // element nieobowiązkowy: bez niego liczy się ostatni punkt
    for (const n of all(cache ? [cache] : [], "pt")) count = Math.max(count, (Number(attr(n.tag, "idx")) || 0) + 1);
    count = Math.min(count, 1048576);
    /** @type {(string | number | null)[]} */
    const pts = new Array(count).fill(null);
    for (const box of kid(cache, "lvl") ? [.../** @type {Node} */ (cache).kids].reverse() : [cache]) { // etykiety kilkupoziomowe: od poziomu najbardziej z zewnątrz
      let last = "";
      const seen = new Map((box?.kids || []).filter((n) => n.local === "pt").map((n) => [Number(attr(n.tag, "idx")), textOf(xml, /** @type {Node} */ (kid(n, "v") || n))]));
      if (box !== cache && !seen.size) continue;
      for (let i = 0; i < count; i++) {
        const text = seen.get(i);
        if (box === cache) { if (text != null) pts[i] = isNum && numOrNull(text) != null ? Number(text) : text; continue; }
        if (text != null) last = text;
        if (last) pts[i] = pts[i] ? `${pts[i]} · ${last}` : last;
      }
    }
    const code = kid(cache, "formatCode");
    return { f: f ? textOf(xml, f).trim() : null, pts, ...(code ? { fmt: textOf(xml, code) } : {}) };
  }
  /** Kolor z <a:solidFill>. @param {Node | undefined} box @returns {SwbChartColor | null} */
  function colorOf(box) {
    const c = kid(box, "solidFill")?.kids[0];
    const v = c && attr(c.tag, "val");
    if (!c || !v) return null;
    if (c.local === "srgbClr") return { hex: `#${v}` };
    if (c.local !== "schemeClr") return null;
    const off = Number(val(c, "lumOff") || 0) / 100000, mod = Number(val(c, "lumMod") || 100000) / 100000;
    return { scheme: v, tint: off || mod - 1 };
  }
  /** @type {Record<string, string>} */
  const OTHER = { areaChart: "area", doughnutChart: "doughnut", radarChart: "radar", stockChart: "stock", bubbleChart: "bubble", ofPieChart: "ofPie", surfaceChart: "surface" };
  /** @param {string} xml @returns {{ other: string } | Omit<SwbChart, "path">} */
  function describe(xml) {
    /** @type {Node | undefined} */
    const space = parse(xml).find((/** @type {Node} */ n) => n.local === "chartSpace");
    const chart = kid(space, "chart"), plot = kid(chart, "plotArea");
    if (kid(space, "pivotSource")) return { other: "pivot" };
    const groups = (plot?.kids || []).filter((n) => /Chart$/.test(n.local));
    if (groups.some((n) => /3DChart$/.test(n.local)) || kid(chart, "view3D")) return { other: "3d" };
    if (groups.length > 1) return { other: "combo" };
    const g = groups[0];
    if (!g || !plot) return { other: "unknown" };
    const grouping = val(g, "grouping") || "";
    /** @type {SwbChart["stack"]} */
    const stack = g.local === "barChart" ? (grouping === "stacked" ? "stacked" : grouping === "percentStacked" ? "percent" : "") : "";
    /** @type {SwbChart["kind"] | null} */
    const kind = g.local === "barChart" ? (val(g, "barDir") === "bar" ? "bar" : "col")
      : g.local === "lineChart" && (!grouping || grouping === "standard") ? "line" : g.local === "pieChart" ? "pie" : g.local === "scatterChart" ? "scatter" : null;
    if (!kind) return { other: OTHER[g.local] || (g.local === "lineChart" ? "stackedLine" : "unknown") };
    const axisOf = (/** @type {number} */ i) => { const id = g.kids.filter((n) => n.local === "axId")[i]; return id && plot.kids.find((n) => /Ax$/.test(n.local) && val(n, "axId") === attr(id.tag, "val")); };
    const catAx = axisOf(0), valAx = axisOf(1);
    const scale = kid(valAx, "scaling"), catScale = kid(catAx, "scaling");
    if (kid(scale, "logBase") || kid(catScale, "logBase")) return { other: "log" };
    const fmt = kid(valAx, "numFmt");
    const lineOf = (/** @type {Node | undefined} */ sp) => kid(sp, "ln");
    const series = g.kids.filter((n) => n.local === "ser").map((s, i) => {
      const sp = kid(s, "spPr"), mark = kid(s, "marker");
      const src = sourceOf(xml, kid(s, kind === "scatter" ? "yVal" : "val")) || { f: null, pts: [] };
      const stroke = kind === "line" || kind === "scatter";
      /** @type {Record<number, SwbChartColor>} */
      const points = {};
      for (const d of s.kids.filter((n) => n.local === "dPt")) { const c = colorOf(kid(d, "spPr")); if (c) points[Number(val(d, "idx"))] = c; }
      return {
        order: Number(val(s, "order") ?? i), idx: Number(val(s, "idx") ?? i),
        name: sourceOf(xml, kid(s, "tx")), cat: sourceOf(xml, kid(s, kind === "scatter" ? "xVal" : "cat")), val: src,
        // <c:scatterStyle> pomijamy celowo: Excel też (wyrocznia w charts-file-test.js), o linii i punktach decyduje wygląd serii
        line: stroke && !kid(lineOf(sp), "noFill"), marker: stroke && val(mark, "symbol") !== "none" && (kind === "scatter" || !!mark || flag(g, "marker", false)),
        color: stroke ? colorOf(lineOf(sp)) || colorOf(kid(mark, "spPr")) : colorOf(sp), points,
      };
    }).sort((a, b) => a.order - b.order);
    const title = kid(chart, "title"), tx = kid(title, "tx"), rich = kid(tx, "rich");
    const linked = rich ? null : sourceOf(xml, tx);
    const text = rich ? rich.kids.filter((n) => n.local === "p").map((p) => all(p.kids, "t").map((/** @type {Node} */ t) => textOf(xml, t)).join("")).join(" ").trim() : String(linked?.pts[0] ?? "");
    // tytuł bez treści to w Excelu nazwa jedynej serii
    const auto = !tx && series.length === 1 && !flag(chart, "autoTitleDeleted", false) ? series[0].name : null;
    return {
      kind, stack, series, legend: !!kid(chart, "legend"), vary: flag(g, "varyColors", kind === "pie"),
      title: auto ? { text: String(auto.pts[0] ?? ""), ...(auto.f ? { f: auto.f } : {}) } : tx ? { text, ...(linked?.f ? { f: linked.f } : {}) } : null,
      min: numOrNull(val(scale, "min")), max: numOrNull(val(scale, "max")), xMin: numOrNull(val(catScale, "min")), xMax: numOrNull(val(catScale, "max")),
      flipCat: val(catScale, "orientation") === "maxMin", flipVal: val(scale, "orientation") === "maxMin",
      ...(fmt && !/^(?:1|true)$/.test(attr(fmt.tag, "sourceLinked") || "") ? { axisFmt: attr(fmt.tag, "formatCode") || "" } : {}),
      blanks: val(chart, "dispBlanksAs") || "zero", naGap: all([chart], "dispNaAsBlank").some((/** @type {Node} */ n) => /^(?:1|true)$/.test(attr(n.tag, "val") || "1")),
      visibleOnly: flag(chart, "plotVisOnly", true),
    };
  }
  /** Wykresy arkusza w kolejności rysunku. @param {any} zip @param {string} sheet @returns {Promise<(SwbChart | SwbChartOther)[]>} */
  async function read(zip, sheet) {
    const { part, drawing } = await sheetDrawing(zip, sheet);
    if (!part || !drawing) return [];
    const { list } = await relsFor(zip, part);
    /** @type {(SwbChart | SwbChartOther)[]} */
    const out = [];
    for (const anchor of anchorsOf(drawing)) {
      const at = placeOf(drawing, anchor);
      for (const node of all([anchor], "chart")) {
        const rel = list.find((r) => r.id === relId(node.tag));
        if (!rel || rel.external) continue;
        const path = resolveTarget(dirOf(part), rel.target);
        const name = attr(all([anchor], "cNvPr")[0]?.tag || "", "name") || "";
        const xml = /\/chart$/.test(rel.type) ? await readPart(zip, path) : null;
        const d = xml ? describe(xml) : { other: /\/chart$/.test(rel.type) ? "unknown" : "chartEx" };
        if ("other" in d) out.push({ other: d.other, path, name, at, canDelete: false });
        // wykres w grupie kształtów albo w dwóch wersjach (AlternateContent) zostaje: usunięcie zabrałoby też sąsiadów
        else out.push({ ...d, path, name, at, canDelete: !!kid(anchor, "graphicFrame") });
      }
    }
    return out;
  }

  // ── zapis nowego wykresu ─────────────────────────────────────────────────────
  /** @param {string} f @param {string} box @param {string} body */
  const refXml = (f, box, body) => `<c:${box}Ref><c:f>${escText(f)}</c:f><c:${box}Cache>${body}</c:${box}Cache></c:${box}Ref>`;
  /**
   * mode: „str” nazwa serii, „num” wartości (schemat dopuszcza tam tylko liczby, także gdy cała seria to #N/D albo puste), „auto” etykiety: zależnie od treści.
   * @param {SwbChartSource} src @param {"auto" | "str" | "num"} [mode]
   */
  function sourceXml(src, mode = "auto") {
    const isErr = (/** @type {string | number | null} */ p) => typeof p === "string" && p[0] === "#";
    const isNum = mode === "num" || (mode === "auto" && src.pts.some((p) => typeof p === "number") && src.pts.every((p) => p == null || typeof p === "number" || isErr(p)));
    const skip = (/** @type {string | number | null} */ p) => p == null || p === "" || (typeof p === "number" ? !Number.isFinite(p) : isNum && !isErr(p));
    const pts = src.pts.map((p, i) => (skip(p) ? "" : `<c:pt idx="${i}"><c:v>${escText(cleanText(String(p)))}</c:v></c:pt>`)).join("");
    return refXml(src.f || "", isNum ? "num" : "str", `${isNum ? `<c:formatCode>${escText(src.fmt || "General")}</c:formatCode>` : ""}<c:ptCount val="${src.pts.length}"/>${pts}`);
  }
  // znaki, których XML nie przyjmuje (Excel odmówiłby otwarcia pliku)
  const cleanText = (/** @type {string} */ s) => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
  /** @param {number} i */
  const accent = (i) => `<a:schemeClr val="accent${(i % 6) + 1}">${i < 6 ? "" : `<a:lumMod val="60000"/>${i < 12 ? "" : '<a:lumOff val="40000"/>'}`}</a:schemeClr>`;
  /** @param {SwbChart & { lang?: string }} chart @param {boolean} date1904 */
  function chartXml(chart, date1904) {
    const { kind, stack, series, lang } = chart;
    const xy = kind === "scatter", lines = kind === "line";
    const ser = series.map((s, i) => {
      const fill = `<a:solidFill>${accent(i)}</a:solidFill>`;
      const marker = (/** @type {number} */ size) => `<c:marker><c:symbol val="circle"/><c:size val="${size}"/><c:spPr>${fill}<a:ln w="9525">${fill}</a:ln></c:spPr></c:marker>`;
      const look = lines ? `<c:spPr><a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln></c:spPr>${marker(5)}`
        : xy ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>${marker(6)}`
        : kind === "pie" ? "" : `<c:spPr>${fill}</c:spPr><c:invertIfNegative val="0"/>`;
      const cat = s.cat ? `<c:${xy ? "xVal" : "cat"}>${sourceXml(s.cat)}</c:${xy ? "xVal" : "cat"}>` : "";
      const v = xy ? "yVal" : "val";
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${s.name ? `<c:tx>${sourceXml(s.name, "str")}</c:tx>` : ""}${look}${cat}<c:${v}>${sourceXml(s.val, "num")}</c:${v}>${lines || xy ? '<c:smooth val="0"/>' : ""}</c:ser>`;
    }).join("");
    const ids = '<c:axId val="111111111"/><c:axId val="222222222"/>';
    const group = kind === "pie" ? `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`
      : lines ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ids}</c:lineChart>`
      : xy ? `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${ids}</c:scatterChart>`
      : `<c:barChart><c:barDir val="${kind}"/><c:grouping val="${stack === "percent" ? "percentStacked" : stack || "clustered"}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${stack ? 60 : 80}"/>${stack ? '<c:overlap val="100"/>' : ""}${ids}</c:barChart>`;
    const soft = '<c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr>';
    const axis = (/** @type {"cat" | "val"} */ type, /** @type {number} */ id, /** @type {number} */ other, /** @type {string} */ pos) =>
      `<c:${type}Ax><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${type === "val" && id === 222222222 ? `<c:majorGridlines>${soft}</c:majorGridlines>` : ""}`
      + `<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${soft}<c:crossAx val="${other}"/><c:crosses val="autoZero"/>`
      // auto=0: daty jako zwykłe etykiety, w kolejności z arkusza, tak samo jak w podglądzie
      + `${type === "cat" ? '<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/>' : `<c:crossBetween val="${xy ? "midCat" : "between"}"/>`}</c:${type}Ax>`;
    const flat = kind === "bar";
    const axes = kind === "pie" ? "" : axis(xy ? "val" : "cat", 111111111, 222222222, flat ? "l" : "b") + axis("val", 222222222, 111111111, flat ? "b" : "l");
    const text = chart.title && cleanText(chart.title.text).trim();
    const title = text ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="${lang === "en" ? "en-US" : "pl-PL"}" sz="1400" b="0"/><a:t>${escText(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
    return `${HEAD}<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${OD}"><c:date1904 val="${date1904 ? 1 : 0}"/><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${title ? 0 : 1}"/><c:plotArea><c:layout/>${group}${axes}</c:plotArea>`
      + `${chart.legend ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ""}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
  }
  const SIZE = { cols: 8, rows: 18 };
  /** @param {any} zip @param {any} at rysunek arkusza (sheetDrawing) @param {any} add */
  async function addChart(zip, at, add) {
    if (/purl\.oclc\.org/.test(at.info.wb)) throw new Error("chartStrict"); // plik „Strict Open XML” ma inne przestrzenie nazw
    const chartPart = freePart(zip, "xl/charts", "chart");
    write(zip, chartPart, chartXml(add, /<(?:[\w-]+:)?workbookPr\b[^>]*\sdate1904=["'](?:1|true)["']/.test(at.info.wb)));
    await addType(zip, chartPart, CT_CHART);
    let part = at.part, xml = at.drawing;
    if (!part || !xml) {
      part = freePart(zip, "xl/drawings", "drawing");
      xml = `${HEAD}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"></xdr:wsDr>`;
      await addType(zip, part, CT_DRAWING);
      if (at.rel) await dropRel(zip, at.path, at.rel.id); // relacja do rysunku, którego nie ma w paczce
      const id = await addRel(zip, at.path, "drawing", `${dirOf(at.path) === "xl/worksheets" ? "../drawings" : "/xl/drawings"}/${part.slice(part.lastIndexOf("/") + 1)}`);
      const next = at.tree.kids.find((/** @type {Node} */ n) => AFTER_DRAWING.includes(n.local));
      // koniec arkusza szukany od ostatniego elementu: za </worksheet> mogą jeszcze stać komentarze
      const end = next ? next.start : at.xml.indexOf(`</${at.tree.prefix}worksheet`, at.tree.kids.at(-1)?.end ?? at.tree.dataEnd);
      if (end < 0) throw new Error("arkusz bez zakończenia");
      const tag = `<${at.tree.prefix}drawing xmlns:r="${OD}" r:id="${id}"/>`;
      write(zip, at.path, splice(at.xml, [at.node ? { start: at.node.start, end: at.node.end, text: tag } : { start: end, end, text: tag }]));
    }
    // obok danych, pod tym, co już tam stoi
    const c = Math.min(Math.max(0, add.fromCol), 16383 - SIZE.cols);
    const busy = anchorsOf(xml).map((/** @type {Node} */ n) => placeOf(xml, n)).filter((/** @type {any} */ p) => p.c2 >= c && p.c1 <= c + SIZE.cols);
    const r = Math.min(Math.max(add.fromRow, ...busy.map((/** @type {any} */ p) => p.r2 + 2)), 1048575 - SIZE.rows);
    const id = Math.max(1, ...all(parse(xml), "cNvPr").map((/** @type {Node} */ n) => Number(attr(n.tag, "id")) || 0)) + 1;
    const rid = await addRel(zip, part, "chart", `${dirOf(part) === "xl/drawings" ? "../charts" : "/xl/charts"}/${chartPart.slice(chartPart.lastIndexOf("/") + 1)}`);
    const name = `${add.lang === "en" ? "Chart" : "Wykres"} ${id - 1}`;
    write(zip, part, append(xml, "wsDr", (p) => {
      const spot = (/** @type {string} */ end, /** @type {number} */ col, /** @type {number} */ row) => `<${p}${end}><${p}col>${col}</${p}col><${p}colOff>0</${p}colOff><${p}row>${row}</${p}row><${p}rowOff>0</${p}rowOff></${p}${end}>`;
      return `<${p}twoCellAnchor>${spot("from", c, r)}${spot("to", c + SIZE.cols, r + SIZE.rows)}<${p}graphicFrame macro=""><${p}nvGraphicFramePr><${p}cNvPr id="${id}" name="${name}"/><${p}cNvGraphicFramePr/></${p}nvGraphicFramePr>`
        + `<${p}xfrm><a:off xmlns:a="${NS_A}" x="0" y="0"/><a:ext xmlns:a="${NS_A}" cx="0" cy="0"/></${p}xfrm><a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${OD}" r:id="${rid}"/></a:graphicData></a:graphic></${p}graphicFrame><${p}clientData/></${p}twoCellAnchor>`;
    }));
  }

  // ── usunięcie ────────────────────────────────────────────────────────────────
  /** Części, do których prowadzi jakakolwiek relacja w paczce (małymi literami), bez relacji części `except`. @param {any} zip @param {string} except */
  async function linked(zip, except) {
    /** @type {Set<string>} */
    const out = new Set();
    for (const p of Object.keys(zip.files)) {
      if (!/(?:^|\/)_rels\/[^/]*\.rels$/i.test(p) || p.toLowerCase() === relsPathOf(except).toLowerCase()) continue;
      const dir = p.replace(/\/?_rels\/[^/]+$/i, "");
      for (const r of relsOf(await readPart(zip, p))) if (!r.external) out.add(resolveTarget(dir, r.target).toLowerCase());
    }
    return out;
  }
  /** @param {any} zip @param {any} at @param {string} path */
  async function removeChart(zip, at, path) {
    /** @type {Rel[]} */
    const list = at.part ? (await relsFor(zip, at.part)).list : [];
    const rel = list.find((r) => !r.external && /\/chart$/.test(r.type) && resolveTarget(dirOf(at.part), r.target) === path);
    const anchor = rel && anchorsOf(at.drawing).find((/** @type {Node} */ n) => kid(n, "graphicFrame") && all([n], "chart").some((/** @type {Node} */ c) => relId(c.tag) === rel.id));
    const xml = rel && await readPart(zip, path);
    if (!rel || !anchor || !xml || "other" in describe(xml)) throw new Error("chartGone");
    const left = splice(at.drawing, [{ start: anchor.start, end: anchor.end, text: "" }]);
    if (anchorsOf(left).length) {
      write(zip, at.part, left);
      // skopiowana ramka bywa zapisana z tym samym rId: wtedy relacja i wykres należą dalej do niej
      if (!all(parse(left), "chart").some((/** @type {Node} */ c) => relId(c.tag) === rel.id)) await dropRel(zip, at.part, rel.id);
    } else { // ostatni obiekt: Excel też nie zostawia pustego rysunku
      write(zip, at.path, splice(at.xml, [{ start: at.node.start, end: at.node.end, text: "" }]));
      await dropRel(zip, at.path, at.rel.id);
      if (!(await linked(zip, "")).has(at.part.toLowerCase())) await dropPart(zip, at.part);
    }
    // część wykresu i to, co należy tylko do niej (style, kolory, osadzony skoroszyt)
    const others = await linked(zip, path);
    if (others.has(path.toLowerCase())) return;
    const own = (await relsFor(zip, path)).list.filter((r) => !r.external).map((r) => resolveTarget(dirOf(path), r.target));
    for (const p of [path, ...own]) if (!others.has(p.toLowerCase()) && zip.file(p)) await dropPart(zip, p);
  }

  /**
   * Jedna zmiana w paczce ZIP. Zwraca nazwę arkusza.
   * add: opis wykresu (SwbChart) + { lang, fromCol, fromRow }: lewy górny róg, od zera; remove: { path }
   * @param {any} zip @param {{ sheet: string, add?: any, remove?: { path: string } }} change
   */
  async function apply(zip, { sheet, add, remove }) {
    const at = await sheetDrawing(zip, sheet);
    if (add) await addChart(zip, at, add);
    if (remove) await removeChart(zip, at, remove.path);
    return sheet;
  }

  return { read, apply, _describe: describe };
})();

if (typeof module !== "undefined" && module.exports) module.exports = swbChartsFile;
