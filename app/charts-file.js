// @ts-check
// charts-file.js — wykresy w pliku .xlsx: odczyt, dodanie, edycja i usunięcie.
//
// Działa na paczce ZIP tekstowo, jak cf-rules.js (JSZip albo WasmZipProxy; test w Node: scripts/charts-file-test.js).
// Rysowanie: charts-draw.js, panel: charts-ui.js. Zasady zapisu:
//   • arkusz ma najwyżej jeden <drawing>: nowy wykres dopisujemy do rysunku, który już jest, a reszty XML nie ruszamy;
//   • edycja rusza tylko to, co człowiek zmienił (editChart): kolory, osie, czcionki, linie trendu i części nieznane aplikacji zostają,
//     a pozostałe wykresy są w pliku co do bajtu. Rodzaje spoza szóstki (3D, kombo, przestawne, chartEx…) tylko wymieniamy
//     z nazwy ({ other }) i nie dajemy ich zmienić ani usunąć;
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
  /** Czy etykiety danych pokazują wartości. @param {Node | undefined} box */
  const showsValues = (box) => !!box && !flag(box, "delete", false) && flag(box, "showVal", false);
  /** @type {Record<string, string>} */
  const OTHER = { areaChart: "area", doughnutChart: "doughnut", radarChart: "radar", stockChart: "stock", bubbleChart: "bubble", ofPieChart: "ofPie", surfaceChart: "surface" };
  /** Treść <c:title>; null = nie ma albo Excel ustala ją sam. @param {string} xml @param {Node | undefined} title @returns {SwbChart["title"]} */
  function titleOf(xml, title) {
    const tx = kid(title, "tx"), rich = kid(tx, "rich");
    if (!tx) return null;
    const linked = rich ? null : sourceOf(xml, tx);
    const text = rich ? rich.kids.filter((n) => n.local === "p").map((p) => all(p.kids, "t").map((/** @type {Node} */ t) => textOf(xml, t)).join("")).join(" ").trim() : String(linked?.pts[0] ?? "");
    return { text, ...(linked?.f ? { f: linked.f } : {}) };
  }
  /** Części wykresu, które zmienia edycja. @param {string} xml */
  function locate(xml) {
    /** @type {Node | undefined} */
    const space = parse(xml).find((/** @type {Node} */ n) => n.local === "chartSpace");
    const chart = kid(space, "chart"), plot = kid(chart, "plotArea");
    const groups = (plot?.kids || []).filter((n) => /Chart$/.test(n.local)), g = groups[0];
    const axisOf = (/** @type {number} */ i) => { const id = g?.kids.filter((n) => n.local === "axId")[i]; return id && plot?.kids.find((n) => /Ax$/.test(n.local) && val(n, "axId") === attr(id.tag, "val")); };
    return { space, chart, plot, groups, g, catAx: axisOf(0), valAx: axisOf(1) };
  }
  /** @param {string} xml @returns {{ other: string } | Omit<SwbChart, "path">} */
  function describe(xml) {
    const { space, chart, plot, groups, g, catAx, valAx } = locate(xml);
    if (kid(space, "pivotSource")) return { other: "pivot" };
    if (groups.some((n) => /3DChart$/.test(n.local)) || kid(chart, "view3D")) return { other: "3d" };
    if (groups.length > 1) return { other: "combo" };
    if (!g || !plot) return { other: "unknown" };
    const grouping = val(g, "grouping") || "";
    /** @type {SwbChart["stack"]} */
    const stack = g.local === "barChart" ? (grouping === "stacked" ? "stacked" : grouping === "percentStacked" ? "percent" : "") : "";
    /** @type {SwbChart["kind"] | null} */
    const kind = g.local === "barChart" ? (val(g, "barDir") === "bar" ? "bar" : "col")
      : g.local === "lineChart" && (!grouping || grouping === "standard") ? "line" : g.local === "pieChart" ? "pie" : g.local === "scatterChart" ? "scatter" : null;
    if (!kind) return { other: OTHER[g.local] || (g.local === "lineChart" ? "stackedLine" : "unknown") };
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
        labels: showsValues(kid(s, "dLbls") || kid(g, "dLbls")),
        color: stroke ? colorOf(lineOf(sp)) || colorOf(kid(mark, "spPr")) : colorOf(sp), points,
      };
    }).sort((a, b) => a.order - b.order);
    const title = titleOf(xml, kid(chart, "title"));
    // tytuł bez treści to w Excelu nazwa jedynej serii
    const auto = !title && series.length === 1 && !flag(chart, "autoTitleDeleted", false) ? series[0].name : null;
    return {
      kind, stack, series, legend: !!kid(chart, "legend"), vary: flag(g, "varyColors", kind === "pie"),
      title: auto ? { text: String(auto.pts[0] ?? ""), ...(auto.f ? { f: auto.f } : {}) } : title,
      catTitle: titleOf(xml, kid(catAx, "title")), valTitle: titleOf(xml, kid(valAx, "title")),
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
  const LABELS = '<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
  /** Seria z gotowych kawałków XML. fill: wypełnienie, cat i v: środek <c:cat> i <c:val>. @param {SwbChart["kind"]} kind @param {{ idx: number, order: number, tx: string, cat: string, v: string, fill: string, labels?: boolean, trend?: string }} s trend: gotowe <c:trendline> */
  function serXml(kind, { idx, order, tx, cat, v, fill, labels, trend = "" }) {
    const xy = kind === "scatter", lines = kind === "line";
    const marker = (/** @type {number} */ size) => `<c:marker><c:symbol val="circle"/><c:size val="${size}"/><c:spPr>${fill}<a:ln w="9525">${fill}</a:ln></c:spPr></c:marker>`;
    const look = lines ? `<c:spPr><a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln></c:spPr>${marker(5)}`
      : xy ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>${marker(6)}`
      : kind === "pie" ? "" : `<c:spPr>${fill}</c:spPr><c:invertIfNegative val="0"/>`;
    const [c, n] = xy ? ["xVal", "yVal"] : ["cat", "val"];
    return `<c:ser><c:idx val="${idx}"/><c:order val="${order}"/>${tx ? `<c:tx>${tx}</c:tx>` : ""}${look}${labels ? LABELS : ""}${trend}${cat ? `<c:${c}>${cat}</c:${c}>` : ""}<c:${n}>${v}</c:${n}>${lines || xy ? '<c:smooth val="0"/>' : ""}</c:ser>`;
  }
  /** @param {number} i */
  const accentFill = (i) => `<a:solidFill>${accent(i)}</a:solidFill>`;
  /** @param {SwbChartSeries} s @param {number} i @param {number} [idx] @param {number} [order] */
  const serParts = (s, i, idx = i, order = i) => ({ idx, order, tx: s.name ? sourceXml(s.name, "str") : "", cat: s.cat ? sourceXml(s.cat) : "", v: sourceXml(s.val, "num"), fill: accentFill(idx), labels: s.labels });
  /** Grupa wykresu (<c:barChart>…) z gotowych serii. @param {SwbChart["kind"]} kind @param {SwbChart["stack"]} stack @param {string} ser @param {string[]} [axes] numery osi */
  function groupXml(kind, stack, ser, axes = ["111111111", "222222222"]) {
    const ids = axes.map((id) => `<c:axId val="${id}"/>`).join("");
    return kind === "pie" ? `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`
      : kind === "line" ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ids}</c:lineChart>`
      : kind === "scatter" ? `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${ids}</c:scatterChart>`
      : `<c:barChart><c:barDir val="${kind}"/><c:grouping val="${groupingOf(stack)}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${stack ? 60 : 80}"/>${stack ? '<c:overlap val="100"/>' : ""}${ids}</c:barChart>`;
  }
  /** @param {SwbChart["stack"]} stack */
  const groupingOf = (stack) => (stack === "percent" ? "percentStacked" : stack || "clustered");
  /** @param {string} text @param {string | undefined} lang @param {number} size setne części punktu */
  const richXml = (text, lang, size) => `<c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0"/></a:pPr><a:r><a:rPr lang="${lang === "en" ? "en-US" : "pl-PL"}" sz="${size}" b="0"/><a:t>${escText(text)}</a:t></a:r></a:p></c:rich></c:tx>`;
  /** @param {string | null | undefined} raw @param {string | undefined} lang @param {number} size */
  const titleXml = (raw, lang, size) => { const text = cleanText(raw || "").trim(); return text ? `<c:title>${richXml(text, lang, size)}<c:overlay val="0"/></c:title>` : ""; };
  /** Osie: etykiet i wartości, w tej kolejności. @param {SwbChart["kind"]} kind @param {string[]} titles */
  function axesXml(kind, titles) {
    if (kind === "pie") return "";
    const xy = kind === "scatter", flat = kind === "bar";
    const soft = '<c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></c:spPr>';
    const axis = (/** @type {"cat" | "val"} */ type, /** @type {number} */ id, /** @type {number} */ other, /** @type {string} */ pos, /** @type {string} */ title) =>
      `<c:${type}Ax><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${type === "val" && id === 222222222 ? `<c:majorGridlines>${soft}</c:majorGridlines>` : ""}${title}`
      + `<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${soft}<c:crossAx val="${other}"/><c:crosses val="autoZero"/>`
      // auto=0: daty jako zwykłe etykiety, w kolejności z arkusza, tak samo jak w podglądzie
      + `${type === "cat" ? '<c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/>' : `<c:crossBetween val="${xy ? "midCat" : "between"}"/>`}</c:${type}Ax>`;
    return axis(xy ? "val" : "cat", 111111111, 222222222, flat ? "l" : "b", titles[0]) + axis("val", 222222222, 111111111, flat ? "b" : "l", titles[1]);
  }
  /** @param {SwbChart & { lang?: string }} chart @param {boolean} date1904 */
  function chartXml(chart, date1904) {
    const { kind, stack, series, lang } = chart;
    const group = groupXml(kind, stack, series.map((s, i) => serXml(kind, serParts(s, i))).join(""));
    const axes = axesXml(kind, [chart.catTitle, chart.valTitle].map((x) => titleXml(x?.text, lang, 1000)));
    const title = titleXml(chart.title?.text, lang, 1400);
    return `${HEAD}<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${OD}"><c:date1904 val="${date1904 ? 1 : 0}"/><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${title ? 0 : 1}"/><c:plotArea><c:layout/>${group}${axes}</c:plotArea>`
      + `${chart.legend ? LEGEND : ""}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
  }
  const LEGEND = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>';

  // ── edycja istniejącego wykresu ──────────────────────────────────────────────
  /** @typedef {{ start: number, end: number, text: string }} Edit */
  // co w schemacie stoi ZA wstawianym elementem
  const AFTER = {
    title: ["autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea"],
    autoTitle: ["pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea"],
    legend: ["plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"],
    axisTitle: ["numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"],
    series: ["dLbls", "gapWidth", "overlap", "serLines", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "firstSliceAng", "axId", "extLst"],
    grouping: ["varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"],
    overlap: ["serLines", "axId", "extLst"],
    tx: ["spPr", "invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "smooth", "shape", "extLst"],
    labels: ["trendline", "errBars", "cat", "val", "xVal", "yVal", "smooth", "shape", "extLst"],
    val: ["smooth", "shape", "extLst"],
    showVal: ["showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst"],
  };
  /** Miejsce wstawienia: przed pierwszym z `names` albo na końcu. @param {Node} parent @param {string[]} names */
  const spotIn = (parent, names) => parent.kids.find((n) => names.includes(n.local))?.start ?? parent.closeStart;
  /** Wstaw, zamień albo (text = "") usuń element. @param {Node} parent @param {string} local @param {string[]} names @param {string} text @returns {Edit[]} */
  function put(parent, local, names, text) {
    const old = kid(parent, local), at = spotIn(parent, names);
    if (!old && text && /\/>$/.test(parent.tag)) return [{ start: parent.start, end: parent.end, text: `${parent.tag.replace(/\s*\/>$/, ">")}${text}</${parent.prefix}${parent.local}>` }]; // <c:title/> nie ma środka
    return old ? [{ start: old.start, end: old.end, text }] : text ? [{ start: at, end: at, text }] : [];
  }
  /**
   * Nasze znaczniki mają przedrostki c: i a:, a plik mógł ich nie zadeklarować albo nazwać inaczej: brakującą deklarację dostaje sam wstawiany element.
   * Tak samo przeniesiony kawałek, którego przedrostek był zadeklarowany głębiej niż w korzeniu.
   * @param {string} xml @param {string} text jeden element
   */
  function fit(xml, text) {
    const root = locate(xml).space, own = /^<[^>]*>/.exec(text)?.[0] || "";
    /** @type {Record<string, string>} */
    const known = { c: NS_C, a: NS_A, r: OD };
    const used = new Set([...text.matchAll(/<([\w.-]+):|\s([\w.-]+):[\w.-]+\s*=/g)].map((m) => m[1] || m[2]).filter((p) => !/^xml(?:ns)?$/.test(p)));
    const missing = [...used].filter((p) => !new RegExp(`\\sxmlns:${p}\\s*=`).test(own)).map((p) => {
      const uri = known[p] || new RegExp(`\\sxmlns:${p}\\s*=\\s*["']([^"']*)`).exec(xml)?.[1];
      return !uri || attr(root?.tag || "", `xmlns:${p}`) === uri ? "" : ` xmlns:${p}="${uri}"`;
    }).join("");
    return missing ? text.replace(/^<[^\s/>]+/, (m) => m + missing) : text;
  }
  /** @param {string} xml @param {Node | undefined} n */
  const inner = (xml, n) => (n ? xml.slice(n.openEnd, n.closeStart) : "");
  /** Serie w kolejności z wykresu. @param {Node} g */
  const seriesIn = (g) => g.kids.filter((n) => n.local === "ser").map((n, i) => ({ n, i, order: Number(val(n, "order") ?? i) })).sort((a, b) => a.order - b.order).map((x) => x.n);
  /** @param {string} kind */
  const hasBars = (kind) => kind === "col" || kind === "bar";
  /** Element bez stałego obrotu tekstu: tytuł osi, która zmieniła bok. @param {string} xml @param {Node} n */
  const unturned = (xml, n) => xml.slice(n.start, n.end).replace(/<(?:[\w.-]+:)?bodyPr\b[^>]*>/g, (tag) => tag.replace(/\s(?:rot|vert)\s*=\s*(?:"[^"]*"|'[^']*')/g, ""));
  /** @param {string} xml @param {SwbChart["kind"]} kind @param {SwbChart["stack"]} stack */
  function setKind(xml, kind, stack) {
    const { plot, g, catAx, valAx } = locate(xml);
    const was = describe(xml);
    if (!plot || !g || "other" in was) throw new Error("chartGone");
    if (kind === was.kind && stack === was.stack) return xml;
    const same = hasBars(was.kind) && hasBars(kind); // ten sam element wykresu: serie zostają nietknięte
    const kept = same || (!/pie|scatter/.test(was.kind + kind) && !!catAx && !!valAx); // te same osie: etykiety i wartości
    /** @type {Edit[]} */
    const edits = [];
    if (same) {
      edits.push(...put(g, "barDir", ["grouping", ...AFTER.grouping], fit(xml, `<c:barDir val="${kind}"/>`)));
      if (stack !== was.stack) edits.push(...put(g, "grouping", AFTER.grouping, fit(xml, `<c:grouping val="${groupingOf(stack)}"/>`)), ...put(g, "overlap", AFTER.overlap, stack ? fit(xml, '<c:overlap val="100"/>') : ""));
      // wartość „za słupkiem” jest tylko w grupowanych; ze skumulowanymi Excel nie otwiera pliku (2026-12-30), a walidator tego nie widzi
      if (stack) edits.push(...all([g], "dLblPos").filter((/** @type {Node} */ n) => attr(n.tag, "val") === "outEnd").map((/** @type {Node} */ n) => ({ start: n.start, end: n.end, text: "" })));
    } else {
      const ser = seriesIn(g).map((n, i) => {
        const sp = kid(n, "spPr"), fill = [kid(sp, "solidFill"), kid(kid(sp, "ln"), "solidFill"), kid(kid(kid(n, "marker"), "spPr"), "solidFill")].find((x) => x?.prefix);
        const idx = Number(val(n, "idx") ?? i);
        return serXml(kind, {
          idx, order: Number(val(n, "order") ?? i), tx: inner(xml, kid(n, "tx")), cat: inner(xml, kid(n, "cat") || kid(n, "xVal")), v: inner(xml, kid(n, "val") || kid(n, "yVal")),
          fill: fill ? xml.slice(fill.start, fill.end) : accentFill(idx), labels: was.series[i]?.labels,
          // dPt i extLst opisują słupek, linię albo wycinek dawnego rodzaju, więc zostają tylko linie trendu
          trend: kind === "pie" || stack ? "" : n.kids.filter((x) => x.local === "trendline").map((x) => xml.slice(x.start, x.end)).join(""),
        });
      }).join("");
      const ids = kept ? g.kids.filter((n) => n.local === "axId").map((n) => attr(n.tag, "val") || "") : undefined;
      edits.push({ start: g.start, end: g.end, text: fit(xml, groupXml(kind, stack, ser, ids)) });
    }
    const turned = (kind === "bar") !== (was.kind === "bar");
    if (kept && turned) { // osie zamieniają się bokami, a ich tytuły tracą stały obrót
      /** @type {Record<string, string>} */
      const turn = { b: "l", l: "b", t: "r", r: "t" };
      for (const ax of [catAx, valAx]) {
        const pos = kid(ax, "axPos"), side = val(ax, "axPos");
        if (pos && side) edits.push({ start: pos.start, end: pos.openEnd, text: pos.tag.replace(/(\sval\s*=\s*["'])[^"']*/, (m, a) => a + (turn[side] || side)) });
        const title = kid(ax, "title");
        if (title) edits.push({ start: title.start, end: title.end, text: unturned(xml, title) });
      }
    }
    if (!kept) {
      const titles = [catAx, valAx].map((ax) => { const n = kid(ax, "title"); return !n ? "" : turned ? unturned(xml, n) : xml.slice(n.start, n.end); });
      const axes = axesXml(kind, titles).split(/(?<=<\/c:(?:cat|val)Ax>)/).filter(Boolean).map((x) => fit(xml, x)).join("");
      edits[0].text += axes;
      for (const n of plot.kids) if (/Ax$/.test(n.local) || (n.local === "dTable" && /pie|scatter/.test(kind))) edits.push({ start: n.start, end: n.end, text: "" });
    }
    return splice(xml, edits);
  }
  /** Nowe dane w istniejących seriach: wygląd serii zostaje, zbędne znikają, brakujące dochodzą. @param {string} xml @param {SwbChartSeries[]} list */
  function setSeries(xml, list) {
    const { g } = locate(xml), was = describe(xml);
    if (!g || "other" in was) throw new Error("chartGone");
    const old = seriesIn(g), xy = was.kind === "scatter";
    const [c, v] = xy ? ["xVal", "yVal"] : ["cat", "val"];
    const top = (/** @type {string} */ what) => Math.max(-1, ...old.map((n, i) => Number(val(n, what) ?? i)));
    /** @type {Edit[]} */
    const edits = old.slice(list.length).map((n) => ({ start: n.start, end: n.end, text: "" }));
    let more = "";
    list.forEach((s, i) => {
      const n = old[i];
      if (!n) { more += fit(xml, serXml(was.kind, { ...serParts(s, i, top("idx") + 1 + i - old.length, top("order") + 1 + i - old.length), labels: was.series.some((x) => x.labels) })); return; }
      const box = (/** @type {string} */ tag, /** @type {string} */ text) => (text ? fit(xml, `<c:${tag}>${text}</c:${tag}>`) : "");
      const p = serParts(s, i);
      // dopiski Excela z odwołaniami do dawnych danych (ukryte serie, etykiety z zakresu) nie mogą zostać przy nowych
      const ext = kid(n, "extLst");
      // od końca serii: dwa wstawienia w tym samym miejscu splice układa odwrotnie
      edits.push(...put(n, v, AFTER.val, box(v, p.v)), ...put(n, c, [v, ...AFTER.val], box(c, p.cat)), ...put(n, "tx", AFTER.tx, box("tx", p.tx)), ...(ext && /formulaRef|filtered|datalabelsRange/.test(xml.slice(ext.start, ext.end)) ? [{ start: ext.start, end: ext.end, text: "" }] : []));
    });
    const last = old.length ? Math.max(...old.map((n) => n.end)) : spotIn(g, AFTER.series);
    // dopisek po ostatniej serii osobno, żeby nie zderzył się z jej zmianami
    return splice(more ? splice(xml, [{ start: last, end: last, text: more }]) : xml, edits);
  }
  /** @param {string} xml @param {boolean} on */
  function setLabels(xml, on) {
    const { g } = locate(xml);
    if (!g) return xml;
    /** @type {Edit[]} */
    const edits = [];
    const show = (/** @type {Node[]} */ boxes, /** @type {number} */ v) => boxes.flatMap((box) => all(box.kids, "showVal")).map((/** @type {Node} */ x) => ({ start: x.start, end: x.end, text: fit(xml, `<c:showVal val="${v}"/>`) }));
    // wyłączone: gasną same wartości, a kategorie, nazwy i wygląd etykiet zostają
    if (!on) return splice(xml, show(all([g], "dLbls"), 0));
    for (const n of seriesIn(g)) {
      const box = kid(n, "dLbls");
      // <c:delete> wyklucza showVal nawet z val="0", a pusty element nie ma nic do zachowania: oba zamieniamy w całości
      if (box?.kids.length && !kid(box, "delete")) edits.push(...show([box], 1), ...(kid(box, "showVal") ? [] : put(box, "showVal", AFTER.showVal, fit(xml, '<c:showVal val="1"/>'))));
      else edits.push(...put(n, "dLbls", AFTER.labels, fit(xml, LABELS)));
    }
    return splice(xml, edits);
  }
  /** Tytuł wykresu albo osi; zostaje jego dotychczasowa czcionka i miejsce. @param {string} xml @param {Node | undefined} parent @param {string[]} names @param {string} raw @param {string | undefined} lang @param {number} size @returns {Edit[]} */
  function titleEdits(xml, parent, names, raw, lang, size) {
    if (!parent) return [];
    const text = cleanText(raw).trim(), old = kid(parent, "title");
    if (!old || !text) return put(parent, "title", names, text ? fit(xml, titleXml(text, lang, size)) : "");
    const tx = kid(old, "tx"), ps = (kid(tx, "rich")?.kids || []).filter((n) => n.local === "p");
    if (!ps.length) return put(old, "tx", ["layout", "overlay", "spPr", "txPr", "extLst"], fit(xml, richXml(text, lang, size)));
    const look = (/** @type {Node | undefined} */ n) => (n ? xml.slice(n.start, n.end) : "");
    const a = ps[0].prefix, run = all(ps, "r")[0];
    return [{ start: ps[0].start, end: ps[0].end, text: `${ps[0].tag.replace(/\s*\/>$/, ">")}${look(kid(ps[0], "pPr"))}<${a}r>${look(kid(run, "rPr"))}<${a}t>${escText(text)}</${a}t></${a}r></${a}p>` },
      ...ps.slice(1).map((n) => ({ start: n.start, end: n.end, text: "" }))];
  }
  /**
   * Zmiana wykresu; pól, których nie ma w `ch`, nie ruszamy.
   * @param {string} xml @param {SwbChartChange} ch
   */
  function editChart(xml, ch) {
    if (ch.kind) xml = setKind(xml, ch.kind, ch.stack || "");
    if (ch.series) xml = setSeries(xml, ch.series);
    if (ch.labels != null) xml = setLabels(xml, ch.labels);
    for (const [key, axis] of /** @type {["catTitle" | "valTitle", "catAx" | "valAx"][]} */ ([["catTitle", "catAx"], ["valTitle", "valAx"]])) {
      const text = ch[key];
      if (text != null) xml = splice(xml, titleEdits(xml, locate(xml)[axis], AFTER.axisTitle, text, ch.lang, 1000));
    }
    if (ch.title != null) {
      xml = splice(xml, titleEdits(xml, locate(xml).chart, AFTER.title, ch.title, ch.lang, 1400));
      const { chart } = locate(xml);
      if (chart) xml = splice(xml, put(chart, "autoTitleDeleted", AFTER.autoTitle, fit(xml, `<c:autoTitleDeleted val="${kid(chart, "title") ? 0 : 1}"/>`)));
    }
    const { chart } = locate(xml);
    if (ch.legend != null && chart && !!kid(chart, "legend") !== ch.legend) xml = splice(xml, put(chart, "legend", AFTER.legend, ch.legend ? fit(xml, LEGEND) : ""));
    return xml;
  }
  /** @param {any} zip @param {any} at @param {SwbChartChange & { path: string }} change */
  async function changeChart(zip, at, change) {
    const { xml } = await chartAt(zip, at, change.path);
    if (/purl\.oclc\.org/.test(xml)) throw new Error("chartStrict");
    const next = editChart(xml, change);
    if ("other" in describe(next)) throw new Error("chartGone"); // wynik, którego sami nie umiemy przeczytać, nie trafia do pliku
    write(zip, change.path, next);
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
  /** Wykres z rysunku tego arkusza, który umiemy zmieniać. @param {any} zip @param {any} at @param {string} path @returns {Promise<{ rel: Rel, xml: string }>} */
  async function chartAt(zip, at, path) {
    /** @type {Rel[]} */
    const list = at.part ? (await relsFor(zip, at.part)).list : [];
    const rel = list.find((r) => !r.external && /\/chart$/.test(r.type) && resolveTarget(dirOf(at.part), r.target) === path);
    const xml = rel && await readPart(zip, path);
    if (!rel || !xml || "other" in describe(xml)) throw new Error("chartGone");
    return { rel, xml };
  }
  /** @param {any} zip @param {any} at @param {string} path */
  async function removeChart(zip, at, path) {
    const { rel } = await chartAt(zip, at, path);
    const anchor = anchorsOf(at.drawing).find((/** @type {Node} */ n) => kid(n, "graphicFrame") && all([n], "chart").some((/** @type {Node} */ c) => relId(c.tag) === rel.id));
    if (!anchor) throw new Error("chartGone");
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
   * add: opis wykresu (SwbChart) + { lang, fromCol, fromRow }: lewy górny róg, od zera; edit: { path } + to, co się zmienia; remove: { path }
   * @param {any} zip @param {{ sheet: string, add?: any, edit?: SwbChartChange & { path: string }, remove?: { path: string } }} change
   */
  async function apply(zip, { sheet, add, edit, remove }) {
    const at = await sheetDrawing(zip, sheet);
    if (add) await addChart(zip, at, add);
    if (edit) await changeChart(zip, at, edit);
    if (remove) await removeChart(zip, at, remove.path);
    return sheet;
  }

  return { read, apply, _describe: describe };
})();

if (typeof module !== "undefined" && module.exports) module.exports = swbChartsFile;
