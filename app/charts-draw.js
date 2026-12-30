// @ts-check
// charts-draw.js — wykres jako SVG: zaznaczenie → serie, serie → bieżące wartości z komórek, wartości → rysunek.
//
// Bez DOM i bez stanu (test w Node: scripts/charts-draw-test.js). Komórki czyta przez `book` (charts-ui.js), a kolory i rozmiar
// dostaje wprost, więc ten sam rysunek nada się do Raportu i PDF.
// Wartości jak w Excelu (wyrocznia w teście): tekst i zwykły błąd to 0, pusta komórka to brak punktu, #N/D linia omija.

const swbChartsDraw = (() => {
  /** @typedef {{ kind: string, num: number, text: string, z?: string }} Cell kind: n liczba, d data, s tekst, b PRAWDA/FAŁSZ, e błąd */
  /** @typedef {{ sheet: string, r1: number, c1: number, r2: number, c2: number, runs?: [number, number][] }} Area runs: tylko te kawałki wierszy, gdy wybrane nie stoją w pliku obok siebie */
  /** @typedef {{ cell: (sheet: string, r: number, c: number) => Cell | null, size: (sheet: string) => { rows: number, cols: number } | null, hidden: (sheet: string, r: number, c: number) => boolean, name: (name: string, sheet: string) => string | null, dropped?: (sheet: string, r: number) => boolean }} Book dropped: wiersz spoza zakresu Raportu, pomijany także w wykresie „pokaż ukryte” */
  /** @typedef {(sheet: string, r: number, c: number) => boolean} Skip */
  /** @typedef {{ name: string, vals: (number | string | null)[], texts: (string | null)[], xs: (number | null)[], src: SwbChartSeries }} Line */
  /** @typedef {{ chart: SwbChart, cats: string[], ordinal: boolean, series: Line[], fmt: string, xFmt: string, catTitle: string, valTitle: string, lost: number }} Model lost: ile serii wskazywało usunięty arkusz */
  /** @typedef {{ width: number, height: number, theme: Record<string, string>, surface: string, ink: string, muted: string, grid: string, dark: boolean, num?: (v: number, fmt: string) => string, measure?: (text: string) => number, seriesName?: (i: number) => string, units?: string[], gray?: boolean, font?: string }} Opts */

  const MAX_R = 1048575, MAX_C = 16383;
  // Dłuższe odwołanie Excel po cichu zamienia w jeden punkt (7281 znaków czyta, 8321 już nie); zapas na wstawione wiersze i dłuższą nazwę arkusza.
  const MAX_REF = 6000;
  /** @param {string} s */
  const colOf = (s) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  /** @param {number} c */
  const colName = (c) => { let s = ""; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  /** @param {string} name */
  const quote = (name) => (typeof swbSheetOps !== "undefined" ? swbSheetOps.quoteName(name) : /^[A-Za-z_]\w*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
  /** @param {Area} a @returns {Area[]} */
  const partsOf = ({ runs, ...a }) => (runs ? runs.map(([r1, r2]) => ({ ...a, r1, r2 })) : [a]);
  /** @param {Area} a @returns {string} */
  const refOf = (a) => a.runs ? `(${partsOf(a).map(refOf).join(",")})` : `${quote(a.sheet)}!$${colName(a.c1)}$${a.r1 + 1}${a.r1 === a.r2 && a.c1 === a.c2 ? "" : `:$${colName(a.c2)}$${a.r2 + 1}`}`;
  /** @param {Area} a @returns {string} */
  const areaText = (a) => a.runs ? partsOf(a).map(areaText).join(",") : `${colName(a.c1)}${a.r1 + 1}${a.r1 === a.r2 && a.c1 === a.c2 ? "" : `:${colName(a.c2)}${a.r2 + 1}`}`;

  /** Zakres z kawałków wierszy; stykające się łączy, a jeden kawałek to zwykły zakres. @param {string} sheet @param {[number, number][]} list @param {number} c1 @param {number} c2 @returns {Area} */
  function areaOf(sheet, list, c1, c2) {
    /** @type {[number, number][]} */
    const runs = [];
    for (const [a, b] of [...list].sort((x, y) => x[0] - y[0])) { const p = runs[runs.length - 1]; if (p && a <= p[1] + 1) p[1] = Math.max(p[1], b); else runs.push([a, b]); }
    return { sheet, r1: runs[0][0], c1, r2: runs[runs.length - 1][1], c2, ...(runs.length > 1 ? { runs } : {}) };
  }

  // ── odwołania ────────────────────────────────────────────────────────────────
  const COMMA = /[,;](?=(?:[^']*'[^']*')*[^']*$)/; // poza nazwą arkusza w apostrofach
  const PIECE = /^(?:'((?:[^']|'')+)'|([^'!,()[\]]+))!\$?([A-Z]{1,3})?\$?(\d+)?(?::\$?([A-Z]{1,3})?\$?(\d+)?)?$/i;
  /** Formuła zakresu z wykresu, także w kilku kawałkach; null = nie umiemy (inny plik, nazwa, funkcja). @param {string | null} f @returns {Area[] | null} */
  function parseRef(f) {
    const body = String(f || "").trim().replace(/^=/, "").replace(/^\(([\s\S]*)\)$/, "$1");
    /** @type {Area[]} */
    const out = [];
    for (const piece of body.split(COMMA)) {
      const m = PIECE.exec(piece.trim());
      if (!m || /\[/.test(m[1] || "") || (!m[3] && !m[4]) || (!m[5] && !m[6] && (!m[3] || !m[4]))) return null;
      const ranged = !!(m[5] || m[6]);
      const c1 = m[3] ? colOf(m[3]) : 0, c2 = ranged ? (m[5] ? colOf(m[5]) : MAX_C) : c1;
      const r1 = m[4] ? Number(m[4]) - 1 : 0, r2 = ranged ? (m[6] ? Number(m[6]) - 1 : MAX_R) : r1;
      if (r1 < 0 || r2 < 0 || Math.max(r1, r2) > MAX_R || Math.max(c1, c2) > MAX_C) return null;
      out.push({ sheet: m[1] ? m[1].replace(/''/g, "'") : m[2], r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
    }
    return out.length ? out : null;
  }
  /** Zakres wpisany ręcznie: „b2:c10”, „Arkusz2!A1:B5”, „A3:B3,A5:B7” (kawałki tych samych kolumn). @param {string} text @param {string} sheet @param {string[]} sheets @returns {Area | null} */
  function parseArea(text, sheet, sheets) {
    const pieces = text.split(COMMA);
    if (pieces.length > 1) {
      const list = pieces.map((p) => parseArea(p, sheet, sheets)), a = list[0];
      if (!a || list.some((p) => !p || p.sheet !== a.sheet || p.c1 !== a.c1 || p.c2 !== a.c2)) return null;
      return areaOf(a.sheet, /** @type {Area[]} */ (list).map((p) => [p.r1, p.r2]), a.c1, a.c2);
    }
    const own = /!/.test(text) ? text.trim() : `'${sheet.replace(/'/g, "''")}'!${text.trim()}`;
    const m = /!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/i.test(own) ? parseRef(own) : null;
    const name = m && m.length === 1 ? sheets.find((s) => s.toLowerCase() === m[0].sheet.toLowerCase()) : null;
    return m && name ? { ...m[0], sheet: name } : null;
  }

  // ── wartości ─────────────────────────────────────────────────────────────────
  /** @param {Cell | null} x @returns {number | string | null} */
  const plotted = (x) => (!x ? null : x.kind === "e" ? (x.text === "#N/A" || x.text === "#N/D" ? "#N/A" : 0) : x.num);
  /** Na co wskazuje nazwa z formuły; ta sama może w innym arkuszu znaczyć inny zakres. @param {string} f @param {Book} book */
  function named(f, book) {
    const m = parseRef(f) ? null : /^=?(?:(?:'((?:[^']|'')+)'|([^!]*))!)?(.+)$/.exec(f);
    return m && book.name(m[3], m[1]?.replace(/''/g, "'") ?? m[2] ?? "");
  }
  /** #REF! poza apostrofami, bo w nich może to być nazwa arkusza. @param {string} f */
  const hasRef = (f) => f.replace(/'(?:[^']|'')*'/g, "").includes("#REF!");
  /** Czy arkusz albo komórki źródła usunięto, wprost albo pod nazwą. @param {string | null | undefined} f @param {Book} book */
  const isLost = (f, book) => !!f && (hasRef(f) || hasRef(named(f, book) || ""));
  /** Komórki źródła, po kolei. @param {SwbChartSource} src @param {Book} book @param {Skip} [skip] @returns {(Cell | null)[] | null} */
  function cellsOf(src, book, skip) {
    if (isLost(src.f, book)) return []; // dawne liczby z pliku byłyby nieprawdą
    const areas = parseRef(src.f) || (src.f ? parseRef(named(src.f, book)) : null);
    if (!areas) return null;
    /** @type {(Cell | null)[]} */
    const out = [];
    for (const a of areas) {
      const size = book.size(a.sheet);
      if (!size) return null;
      const r2 = Math.min(a.r2, size.rows - 1), c2 = Math.min(a.c2, size.cols - 1); // zakres bywa zapisany „z zapasem”, prawie do końca arkusza
      for (let r = a.r1; r <= r2; r++) for (let c = a.c1; c <= c2; c++) if (!skip?.(a.sheet, r, c)) out.push(book.cell(a.sheet, r, c));
    }
    return out;
  }
  /** Etykiety kilkupoziomowe (kilka kolumn albo wierszy): „2026 · Sty”. @param {SwbChartSource} src @param {Book} book @param {Skip} skip @param {number} count */
  function labelsOf(src, book, skip, count) {
    const areas = parseRef(src.f);
    const a = areas && areas.length === 1 ? areas[0] : null, size = a && book.size(a.sheet);
    if (!a || !size) return null;
    const wide = Math.min(a.c2, size.cols - 1) - a.c1 + 1, tall = Math.min(a.r2, size.rows - 1) - a.r1 + 1;
    if (wide < 2 || tall < 2) return null;
    const down = Math.abs(tall - count) <= Math.abs(wide - count); // poziomy obok siebie, punkty w dół
    /** @type {Cell[]} */
    const out = [];
    const last = new Array(down ? wide : tall).fill("");
    for (let i = 0; i < (down ? tall : wide); i++) {
      if (skip(a.sheet, down ? a.r1 + i : a.r1, down ? a.c1 : a.c1 + i)) continue;
      const text = last.map((prev, k) => (last[k] = book.cell(a.sheet, a.r1 + (down ? i : k), a.c1 + (down ? k : i))?.text || prev)).filter(Boolean).join(" · ");
      out.push({ kind: "s", num: 0, text });
    }
    return out;
  }
  /** Bieżące wartości wykresu. Czego nie da się odczytać z komórek (inny plik), to z zapisanych w wykresie. @param {SwbChart} chart @param {Book} book @returns {Model} */
  function resolve(chart, book) {
    const only = chart.visibleOnly !== false;
    /** @type {Skip} */
    const skip = (sheet, r, c) => (only && book.hidden(sheet, r, c)) || !!book.dropped?.(sheet, r);
    let fmt = "", xFmt = "";
    const cache = new Map(); // wszystkie serie mają zwykle te same etykiety
    /** @param {SwbChartSource | null} src @param {number} [count] */
    const read = (src, count = 0) => {
      if (!src) return null;
      const key = `${src.f}|${count}`;
      if (!src.f || !cache.has(key)) cache.set(key, (count && labelsOf(src, book, skip, count)) || cellsOf(src, book, skip) || src.pts.map((p) => (p == null ? null : typeof p === "number" ? { kind: "n", num: p, text: "", z: src.fmt } : p[0] === "#" ? { kind: "e", num: 0, text: p } : { kind: "s", num: 0, text: p })));
      return /** @type {(Cell | null)[]} */ (cache.get(key));
    };
    /** @type {(Cell | null)[]} */
    let labels = [];
    const series = chart.series.map((src) => {
      const cells = read(src.val) || [];
      const cat = read(src.cat, cells.length);
      if (cat && cat.length > labels.length) labels = cat;
      fmt ||= cells.find((x) => x?.z && x.z !== "General")?.z || (src.val.fmt !== "General" && src.val.fmt) || "";
      const words = chart.kind === "scatter" && cat?.some((x) => x && x.kind !== "n" && x.kind !== "d"); // tekst w X: Excel liczy 1, 2, 3…
      if (cat && !words) xFmt ||= cat.find((x) => x?.z && x.z !== "General")?.z || "";
      return {
        src, name: read(src.name)?.map((x) => x?.text ?? "").join(" ") || "",
        vals: cells.map(plotted), texts: cells.map((x) => (x ? x.text || null : null)),
        xs: chart.kind !== "scatter" ? [] : cells.map((_, i) => (!cat || words ? i + 1 : cat[i] ? /** @type {Cell} */ (cat[i]).num : null)),
      };
    }).filter((s) => s.vals.length); // cała seria w ukrytej kolumnie znika, jak w Excelu
    const count = Math.max(0, ...series.map((s) => s.vals.length));
    const axisTitle = (/** @type {SwbChart["title"] | undefined} */ x) => (x?.f && cellsOf({ f: x.f, pts: [] }, book)?.[0]?.text) || x?.text || "";
    return {
      catTitle: axisTitle(chart.catTitle), valTitle: axisTitle(chart.valTitle), lost: chart.series.filter((x) => isLost(x.val.f, book)).length,
      chart, series, fmt: chart.axisFmt && chart.axisFmt !== "General" ? chart.axisFmt : fmt, xFmt,
      cats: Array.from({ length: count }, (_, i) => labels[i]?.text || (labels[i]?.kind === "n" ? String(labels[i]?.num) : labels.length ? "" : String(i + 1))),
      ordinal: !labels.length || labels.every((x) => !x || x.kind === "n" || x.kind === "d"),
    };
  }

  // ── zaznaczenie → serie ──────────────────────────────────────────────────────
  /**
   * Podział zakresu jak w Excelu: pierwszy wiersz z tekstem nad liczbami to nazwy, pierwsza kolumna bez liczb to etykiety,
   * a gdy kolumn jest więcej niż wierszy, serie idą wierszami. Ponad Excela: nazwy z nagłówka tabeli tuż nad zaznaczeniem (`headerRow`)
   * i kolumna kolejnych liczb („Lp.”, lata) jako etykiety zamiast danych.
   * spread: kawałków jest za dużo dla Excela, więc serie obejmują wszystkie wiersze od pierwszego do ostatniego.
   * @param {{ kind: SwbChart["kind"], stack?: string, headerRow?: number }} want @param {Area} area @param {Book} book @returns {{ series: SwbChartSeries[], why?: string, spread?: boolean }}
   */
  function suggest(want, area, book) {
    const got = seriesOf(want, area, book);
    if (!got.series.some((s) => [s.cat, s.val].some((x) => (x?.f?.length || 0) > MAX_REF))) return got;
    return { ...seriesOf(want, { ...area, runs: undefined }, book), spread: true };
  }
  /** @param {{ kind: SwbChart["kind"], headerRow?: number }} want @param {Area} area @param {Book} book @returns {{ series: SwbChartSeries[], why?: string }} */
  function seriesOf({ kind, headerRow = -1 }, area, book) {
    /** @param {string} why */
    const no = (why) => ({ series: [], why });
    const size = book.size(area.sheet);
    if (!size) return no("chBadRange");
    const { r1, c1 } = area;
    let { c2 } = area;
    const at = (/** @type {number} */ r, /** @type {number} */ c) => { const x = book.cell(area.sheet, r, c); return x && (x.kind !== "s" || x.text.trim()) ? x : null; };
    c2 = Math.min(c2, size.cols - 1);
    const span = (/** @type {number} */ a, /** @type {number} */ b) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
    const rows = partsOf(area).flatMap((a) => span(a.r1, Math.min(a.r2, size.rows - 1)));
    const bareRow = (/** @type {number} */ r) => { for (let c = c1; c <= c2; c++) if (at(r, c)) return false; return true; };
    const bareCol = (/** @type {number} */ c) => { for (const r of rows) if (at(r, c)) return false; return true; };
    while (rows.length && bareRow(rows[rows.length - 1])) rows.pop();
    while (c2 >= c1 && bareCol(c2)) c2--;
    const below = rows.slice(1);
    const isNum = (/** @type {Cell | null} */ x) => !!x && x.kind === "n";
    // nagłówek w zakresie: nad liczbami stoi tekst albo nic, i choć jeden tekst; albo pusty róg nad kolumną tekstu
    const under = (/** @type {number} */ c) => below.some((r) => isNum(at(r, c)));
    const corner = !at(r1, c1) && c2 > c1 && below.length && !!at(r1, c1 + 1) && !under(c1);
    const inside = below.length && (corner || (span(c1, c2).every((c) => !isNum(at(r1, c)) || !under(c)) && span(c1, c2).some((c) => at(r1, c)?.kind === "s") && span(c1, c2).some(under)));
    const head = inside ? r1 : headerRow >= 0 && headerRow < r1 && span(c1, c2).some((c) => at(headerRow, c)) ? headerRow : -1;
    const body = inside ? below : rows;
    const numeric = span(c1, c2).filter((c) => body.some((r) => isNum(at(r, c))));
    if (!numeric.length) return no("chNoNumbers");
    const isLabel = (/** @type {number} */ c) => !numeric.includes(c) && body.some((r) => at(r, c));
    // „Lp.”, lata: kolejne liczby całkowite w pierwszej kolumnie, a obok są prawdziwe dane
    const counts = numeric.length > 1 && numeric[0] === c1 && body.length > 1 && head >= 0 && body.every((r) => { const x = at(r, c1), y = at(body[0], c1); return isNum(x) && Number.isInteger(x?.num) && x?.num === (y ? y.num : 0) + r - body[0]; });
    const xy = kind === "scatter";
    const values = counts && !xy ? numeric.slice(1) : numeric;
    const labels = span(c1, values[0] - 1).filter(isLabel);
    let cat = labels.length ? labels[0] : counts ? c1 : -1;

    const down = areaOf(area.sheet, body.map((r) => [r, r]), 0, 0);
    /** @param {Area} a @param {"value" | "label"} as @returns {SwbChartSource} */
    const src = (a, as) => {
      /** @type {(Cell | null)[]} */
      const cells = [];
      for (const p of partsOf(a)) for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) cells.push(book.cell(a.sheet, r, c));
      const plain = as === "value" || (cells.some(Boolean) && cells.every((x) => !x || x.kind === "n" || x.kind === "d"));
      const fmt = plain ? cells.find((x) => x?.z && x.z !== "General")?.z : "";
      return { f: refOf(a), pts: cells.map((x) => (as === "value" ? plotted(x) : !x ? null : plain ? x.num : x.text)), ...(fmt ? { fmt } : {}) };
    };
    const inCol = (/** @type {number} */ c, /** @type {"value" | "label"} */ as) => src({ ...down, c1: c, c2: c }, as);
    const inRow = (/** @type {number} */ r, /** @type {number} */ from, /** @type {number} */ to, /** @type {"value" | "label"} */ as) => src({ sheet: area.sheet, r1: r, c1: from, r2: r, c2: to }, as);
    /** @param {number} r @param {number} c */
    const nameAt = (r, c) => { const x = r >= 0 && c >= 0 ? at(r, c) : null; return x ? { f: refOf({ sheet: area.sheet, r1: r, c1: c, r2: r, c2: c }), pts: [x.text] } : null; };
    const look = kind === "line" ? { line: true, marker: true } : { line: false, ...(xy ? { marker: true } : {}) };
    /** @type {SwbChartSeries[]} */
    let series;
    if (xy) {
      // X to pierwsza kolumna liczb albo dat, reszta to Y
      const dated = span(c1, c2).find((c) => body.some((r) => { const k = at(r, c)?.kind; return k === "n" || k === "d"; })) ?? numeric[0];
      const ys = numeric.filter((c) => c !== dated);
      cat = ys.length ? dated : -1;
      series = (ys.length ? ys : numeric).map((c) => ({ name: nameAt(head, c), cat: cat < 0 ? null : inCol(cat, "value"), val: inCol(c, "value"), ...look }));
    } else {
      const first = values[0], last = values[values.length - 1];
      const across = values.length > body.length && last - first + 1 === values.length; // więcej kolumn niż wierszy
      series = across
        ? body.filter((r) => values.some((c) => at(r, c))).map((r) => ({ name: nameAt(r, cat), cat: head >= 0 ? inRow(head, first, last, "label") : null, val: inRow(r, first, last, "value"), ...look }))
        : values.map((c) => ({ name: nameAt(head, c), cat: cat < 0 ? null : inCol(cat, "label"), val: inCol(c, "value"), ...look }));
    }
    if (series.length > 255) return no("chTooMany"); // tyle serii mieści wykres Excela
    return { series: kind === "pie" ? series.slice(0, 1) : series };
  }

  // ── kolory ───────────────────────────────────────────────────────────────────
  /** @param {string} hex @param {number} t */
  const tinted = (hex, t) => (t && typeof applyColorTint === "function" ? applyColorTint(hex, t) : hex);
  /** @param {string} hex */
  const lum = (hex) => { const [r, g, b] = [1, 3, 5].map((i) => { const v = parseInt(hex.slice(i, i + 2), 16) / 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };
  /** @param {string} a @param {string} b */
  const contrast = (a, b) => { const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };
  const GRAYS = ["#3a3a3a", "#8c8c8c", "#c4c4c4", "#5f5f5f", "#a8a8a8", "#1a1a1a"]; // wydruk czarno-biały: sąsiednie różnią się jasnością
  /** Kolor z pliku albo kolejny akcent motywu; w ciemnym motywie rozjaśniony, aż go widać na tle. @param {SwbChartColor | null | undefined} color @param {number} i @param {Opts} o */
  function hexOf(color, i, o) {
    if (o.gray) return GRAYS[i % GRAYS.length];
    const alias = { tx1: "dk1", tx2: "dk2", bg1: "lt1", bg2: "lt2" };
    let hex = color?.hex || (color?.scheme && o.theme[alias[/** @type {"tx1"} */ (color.scheme)] || color.scheme]) || "";
    if (/^#[0-9a-f]{6}$/i.test(hex)) hex = tinted(hex, color?.tint || 0);
    else hex = tinted(o.theme[`accent${(i % 6) + 1}`] || "#4472C4", i < 6 ? 0 : i < 12 ? -0.4 : 0.4);
    if (!/^#[0-9a-f]{6}$/i.test(hex)) hex = "#4472C4"; // kolor z pliku trafia do SVG: nic poza #rrggbb
    for (let k = 0; o.dark && k < 12 && contrast(hex, o.surface) < 3; k++) {
      hex = `#${[1, 3, 5].map((at) => { const v = parseInt(hex.slice(at, at + 2), 16); return Math.round(v + (255 - v) * 0.15).toString(16).padStart(2, "0"); }).join("")}`;
    }
    return hex;
  }

  // ── oś ───────────────────────────────────────────────────────────────────────
  /** Okrągłe podziałki. @param {number} min @param {number} max @param {number} count @param {number | null} [fixLo] @param {number | null} [fixHi] */
  function scale(min, max, count, fixLo = null, fixHi = null) {
    let lo = fixLo ?? min, hi = fixHi ?? max;
    if (!(hi > lo)) hi = lo + (Math.abs(lo) || 1);
    const raw = (hi - lo) / Math.max(1, count);
    const pow = 10 ** Math.floor(Math.log10(raw));
    const step = [1, 2, 2.5, 5, 10].map((k) => k * pow).find((s) => s >= raw * 0.999) || 10 * pow;
    const tidy = (/** @type {number} */ v) => Number(v.toPrecision(12));
    if (fixLo == null) lo = tidy(Math.floor(tidy(lo / step)) * step);
    if (fixHi == null) hi = tidy(Math.ceil(tidy(hi / step)) * step);
    return { lo, hi: hi > lo ? hi : lo + step, step: tidy(step) };
  }
  /** @param {{ lo: number, hi: number, step: number }} s */
  const ticksOf = (s) => { const out = []; for (let i = 0; i <= 200; i++) { const v = Number((s.lo + i * s.step).toPrecision(12)); if (v > s.hi + s.step * 1e-6) break; out.push(v); } return out; };
  /** Zakres osi: słupki od zera; linia i punkty jak w Excelu, od zera, chyba że wartości leżą blisko siebie. @param {number[]} vals @param {boolean} fromZero */
  function domain(vals, fromZero) {
    let min = Infinity, max = -Infinity;
    for (const v of vals) { if (v < min) min = v; if (v > max) max = v; }
    if (min > max) return [0, 1];
    const near = !fromZero && max !== min && (max - min) / Math.max(Math.abs(max), Math.abs(min)) < 1 / 6;
    if (min >= 0) min = near ? min - (max - min) / 2 : 0;
    else if (max <= 0) max = near ? max + (max - min) / 2 : 0;
    return [min, max];
  }

  // ── rysunek ──────────────────────────────────────────────────────────────────
  /** @param {string} s */
  const esc = (s) => s.replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[ch] || "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
  /** @param {number} v */
  const px = (v) => String(Math.round(v * 10) / 10);
  const FONT = 12;
  /** Krótsze formaty na podpisy osi, gdy pełne się nie mieszczą: data zostaje datą, procent procentem. @param {string} f @param {number} step @returns {string[]} */
  function shorter(f, step) {
    const bare = f.replace(/"[^"]*"|\\.|[_*]./g, "").replace(/\[(?![hms]+\])[^\]]*\]/gi, "");
    if (/%/.test(bare)) {
      let digits = 0;
      while (digits < 6 && Math.abs(step * 10 ** (digits + 2) - Math.round(step * 10 ** (digits + 2))) > 1e-6) digits++;
      return [`0${digits ? `.${"0".repeat(digits)}` : ""}%`];
    }
    if (/[dy]/i.test(bare)) return step < 1 ? ["d mmm h:mm", "h:mm"] : ["m/d/yy", step < 365 ? "d mmm" : "yyyy"];
    if (/[hs]/i.test(bare)) return [/\[/.test(bare) ? "[h]:mm" : "h:mm"];
    return /m/i.test(bare) ? ["mmm"] : [];
  }

  /**
   * @param {Model} model @param {Opts} o
   * @returns {{ svg: string, width: number, height: number, empty: boolean, count: number, shares: number[], hit: (x: number, y: number) => number, spot: (i: number) => { x: number, y: number, w: number, h: number }, say: (i: number) => { label: string, items: { name: string, text: string, color: string }[] } }}
   */
  function draw(model, o) {
    const { chart, cats, series } = model;
    const { kind, stack } = chart;
    const measure = o.measure || ((/** @type {string} */ s) => s.length * 6.4);
    const num = o.num || ((/** @type {number} */ v) => String(v));
    /** @param {string} s @param {number} max */
    const cut = (s, max) => {
      if (measure(s) <= max) return s;
      let n = Math.max(1, Math.floor((s.length * max) / measure(s)));
      while (n > 1 && measure(`${s.slice(0, n)}…`) > max) n--;
      return `${s.slice(0, n).trimEnd()}…`;
    };
    const nameOf = (/** @type {number} */ i) => series[i].name || (o.seriesName ? o.seriesName(i) : `${i + 1}`);
    const W = o.width;
    /** @type {string[]} */
    const out = [];
    /** @param {number} x @param {number} y @param {string} s @param {"start" | "middle" | "end"} [anchor] @param {string} [extra] */
    const text = (x, y, s, anchor = "start", extra = "") => out.push(`<text x="${px(x)}" y="${px(y)}" text-anchor="${anchor}" fill="${o.muted}" font-size="${FONT}"${extra}>${esc(s)}</text>`);
    /** @param {number} x1 @param {number} y1 @param {number} x2 @param {number} y2 @param {string} color */
    const line = (x1, y1, x2, y2, color) => out.push(`<line x1="${px(x1)}" y1="${px(y1)}" x2="${px(x2)}" y2="${px(y2)}" stroke="${color}" stroke-width="1"/>`);

    const one = series.length === 1;
    const pie = kind === "pie";
    const byPoint = pie || (!!chart.vary && one && (kind === "col" || kind === "bar"));
    const colors = series.map((s, i) => hexOf(s.src.color, s.src.idx ?? i, o));
    const colorAt = (/** @type {number} */ si, /** @type {number} */ i) => {
      const own = series[si].src.points?.[i];
      return own ? hexOf(own, i, o) : byPoint ? hexOf(null, i, o) : colors[si];
    };
    const shown = pie ? series.slice(0, 1) : series;
    const empty = !shown.some((s) => s.vals.some((v) => typeof v === "number" && (!pie || v !== 0)));

    // legenda na dole, zawijana; nadmiar wpisów jako „+n”
    let legendH = 0;
    /** @type {(() => void) | null} */
    let drawLegend = null;
    if (chart.legend && !empty) {
      const total = byPoint ? cats.length : series.length;
      const maxW = Math.min(200, W / 2 - 23), deep = pie ? 7 : 3; // dwa wpisy w rzędzie nawet w wąskim panelu
      /** @type {{ x: number, row: number, label: string, color: string }[]} */
      const items = [];
      let x = 0, row = 0, i = 0;
      for (; i < total; i++) {
        const label = cut(byPoint ? cats[i] || String(i + 1) : nameOf(i), maxW);
        const w = 16 + measure(label) + 14;
        if (x && x + w - 14 > W) { x = 0; row++; }
        if (row > deep) break;
        items.push({ x, row, label, color: byPoint ? colorAt(0, i) : colors[i] });
        x += w;
      }
      const more = total - i;
      const lines = Math.min(row, deep) + 1;
      legendH = lines * 20 + (more ? 20 : 0) + 6;
      drawLegend = () => {
        for (const it of items) {
          const y = o.height - legendH + 6 + it.row * 20;
          out.push(`<rect x="${px(it.x)}" y="${px(y + 3)}" width="10" height="10" rx="${kind === "scatter" ? 5 : 2}" fill="${it.color}"/>`);
          text(it.x + 16, y + 12, it.label);
        }
        if (more) text(0, o.height - legendH + 6 + lines * 20 + 12, `+${more}`);
      };
    }
    // tytuły osi: poziomy pod podziałką, pionowy z lewej, obrócony
    const [titleX, titleY] = pie || empty ? ["", ""] : kind === "bar" ? [model.valTitle, model.catTitle] : [model.catTitle, model.valTitle];
    const padL = titleY ? 18 : 0;
    const H = o.height - legendH - (titleX ? 18 : 0); // miejsce na sam wykres
    // wartości na wykresie: tylko tam, gdzie się mieszczą i nie zachodzą na siebie
    const labelled = shown.filter((s) => s.src.labels).length > 0 && shown.reduce((n, s) => n + s.vals.length, 0) <= 600;
    const valueText = (/** @type {number} */ si, /** @type {number} */ i) => { const v = series[si].vals[i]; return typeof v === "number" ? series[si].texts[i] || num(v, model.fmt) : ""; };
    /** @type {{ x1: number, y1: number, x2: number, y2: number }[]} */
    const taken = [];
    /** @type {string[]} */
    const labels = [];
    /** @param {number} x środek @param {number} y linia pisma @param {string} s @param {string} fill */
    const label = (x, y, s, fill) => {
      const w = measure(s), b = { x1: x - w / 2, y1: y - 10, x2: x + w / 2, y2: y + 3 };
      if (!s || b.x1 < 0 || b.x2 > W || b.y1 < 0 || b.y2 > H || taken.some((q) => b.x1 < q.x2 + 2 && b.x2 > q.x1 - 2 && b.y1 < q.y2 && b.y2 > q.y1)) return;
      taken.push(b);
      labels.push(`<text x="${px(x)}" y="${px(y)}" text-anchor="middle" fill="${fill}" font-size="${FONT}">${esc(s)}</text>`);
    };
    /** Napis na kolorowym polu. @param {string} fill */
    const onFill = (fill) => (contrast(fill, "#ffffff") >= 3.4 ? "#ffffff" : "#111111");
    const none = { x: 0, y: 0, w: 0, h: 0 };
    /** @type {(x: number, y: number) => number} */
    let hit = () => -1;
    /** @type {(i: number) => { x: number, y: number, w: number, h: number }} */
    let spot = () => none;
    /** @type {number[]} */
    let shares = [];

    if (empty) { /* sam pusty rysunek: powód mówi panel */ }
    else if (pie) {
      const vals = shown[0].vals.map((v) => (typeof v === "number" ? Math.abs(v) : 0)); // ujemna jak w Excelu: jako dodatnia
      const sum = vals.reduce((a, b) => a + b, 0);
      shares = vals.map((v) => v / sum);
      const R = Math.max(20, Math.min(W, H) / 2 - 4), cx = W / 2, cy = H / 2;
      const point = (/** @type {number} */ a, /** @type {number} */ r) => `${px(cx + r * Math.sin(a))} ${px(cy - r * Math.cos(a))}`;
      /** @type {number[]} */
      const ends = [];
      let a = 0;
      // cienizny poniżej pół piksela łączą się w jeden wycinek, żeby tysiące wierszy nie robiły tysięcy ścieżek
      let from = 0;
      vals.forEach((v, i) => {
        a += (v / sum) * 2 * Math.PI;
        ends.push(a);
        if ((a - from) * R < 0.5 && i < vals.length - 1) return;
        const gap = vals.length > 1 && (a - from) * R > 4 ? ` stroke="${o.surface}" stroke-width="2"` : "";
        out.push(a - from > 2 * Math.PI - 1e-6 ? `<circle cx="${px(cx)}" cy="${px(cy)}" r="${px(R)}" fill="${colorAt(0, i)}"/>`
          : `<path d="M${px(cx)} ${px(cy)}L${point(from, R)}A${px(R)} ${px(R)} 0 ${a - from > Math.PI ? 1 : 0} 1 ${point(a, R)}Z" fill="${colorAt(0, i)}"${gap}/>`);
        if (shares[i] >= 0.07 && R > 50) {
          const mid = a - (v / sum) * Math.PI, fill = colorAt(0, i);
          const pct = labelled ? cut(valueText(0, i), R * 0.8) : `${Math.round(shares[i] * 100)}%`;
          const at = shares[i] > 0.99 ? [cx, cy] : [cx + R * 0.68 * Math.sin(mid), cy - R * 0.68 * Math.cos(mid)];
          out.push(`<text x="${px(at[0])}" y="${px(at[1] + 4)}" text-anchor="middle" fill="${onFill(fill)}" font-size="${FONT}" font-weight="600">${esc(pct)}</text>`);
        }
        from = a;
      });
      hit = (x, y) => {
        if (Math.hypot(x - cx, y - cy) > R + 6) return -1;
        const ang = (Math.atan2(x - cx, cy - y) + 2 * Math.PI) % (2 * Math.PI);
        return ends.findIndex((e) => ang <= e);
      };
      spot = (i) => { const mid = ((ends[i - 1] || 0) + ends[i]) / 2; return { x: cx + R * 0.86 * Math.sin(mid), y: cy - R * 0.86 * Math.cos(mid), w: 0, h: 0 }; };
    } else {
      const flat = kind === "bar", bars = kind === "col" || flat, xy = kind === "scatter";
      const n = cats.length;
      // skumulowane: dodatnie w górę, ujemne w dół
      /** @type {{ a: number, b: number }[][]} */
      const stacks = [];
      if (stack) {
        const up = new Array(n).fill(0), down = new Array(n).fill(0);
        const total = stack === "percent" ? cats.map((_, i) => series.reduce((s, q) => s + Math.abs(typeof q.vals[i] === "number" ? /** @type {number} */ (q.vals[i]) : 0), 0) || 1) : null;
        for (const s of series) stacks.push(cats.map((_, i) => {
          const v = (typeof s.vals[i] === "number" ? /** @type {number} */ (s.vals[i]) : 0) / (total ? total[i] : 1);
          const box = v < 0 ? down : up;
          const from = box[i];
          box[i] += v;
          return { a: from, b: box[i] };
        }));
      }
      const zeroGaps = chart.blanks === "zero" && kind === "line";
      /** @type {number[]} */
      const all = [];
      if (stack) for (const s of stacks) for (const q of s) all.push(q.a, q.b);
      else for (const s of series) for (const v of s.vals) if (typeof v === "number") all.push(v); else if (v == null && zeroGaps) all.push(0);
      const [min, max] = domain(all, bars);
      const fmt = stack === "percent" ? "0%" : model.fmt;
      const compact = (/** @type {number} */ v) => { const abs = Math.abs(v), k = abs >= 1e9 ? 1e9 : abs >= 1e6 ? 1e6 : abs >= 1e4 ? 1e3 : 1; return k === 1 ? num(v, "") : `${num(Number((v / k).toPrecision(4)), "")} ${(o.units || ["tys.", "mln", "mld"])[k === 1e9 ? 2 : k === 1e6 ? 1 : 0]}`; };
      /** Podpisy podziałki; za szerokie w skrócie („1,2 mln”). @param {{ lo: number, hi: number, step: number }} s @param {string} f @param {number} room */
      const tickText = (s, f, room) => {
        const list = ticksOf(s);
        const all = [f, ...shorter(f, s.step)].map((x) => list.map((v) => num(v, x)));
        const fits = all.find((texts) => Math.max(...texts.map(measure)) <= room);
        return { list, texts: fits || (all.length > 1 ? all[all.length - 1] : list.map(compact)).map((x) => cut(x, room)) };
      };
      const labelMax = Math.max(0, ...(n > 400 ? cats.filter((_, i) => i % Math.ceil(n / 400) === 0) : cats).map(measure));

      let left, right = 8, bottom = 22;
      const top = labelled && !flat && !stack ? 20 : 8; // miejsce na wartość nad najwyższym punktem
      const val = scale(min, max, flat ? Math.max(2, Math.floor(W / 90)) : Math.max(2, Math.floor((H - 40) / 38)), chart.min, chart.max);
      const vt = tickText(val, fmt, flat ? 84 : Math.max(44, W * 0.2));
      const vtW = Math.max(...vt.texts.map(measure));
      const xs = xy ? series.flatMap((s) => s.xs.filter((v, i) => v != null && typeof s.vals[i] === "number")) : [];
      const xd = xy ? domain(/** @type {number[]} */ (xs), false) : [0, 1];
      const xScale = scale(xd[0], xd[1], Math.max(2, Math.floor(W / 90)), chart.xMin, chart.xMax);
      const xt = xy ? tickText(xScale, model.xFmt, 84) : { list: [], texts: [] };
      let slant = 0, every = 1;
      if (flat) {
        left = padL + Math.min(labelMax, W * 0.36) + 8;
        right = Math.max(8, measure(vt.texts[vt.texts.length - 1]) / 2 + 2, labelled && !stack ? Math.min(W * 0.2, Math.max(0, ...series.flatMap((s, si) => (s.src.labels ? s.vals.map((_, i) => measure(valueText(si, i))) : [])))) + 8 : 0);
        every = Math.ceil(16 / Math.max(0.001, (H - top - bottom) / n));
      } else {
        left = padL + vtW + 8;
        if (xy) right = Math.max(8, measure(xt.texts[chart.flipCat ? 0 : xt.texts.length - 1]) / 2 + 2);
        else {
          const step = (W - left - right) / n;
          if (labelMax + 8 > step) {
            if (model.ordinal) every = Math.ceil((labelMax + 12) / step);
            else {
              every = Math.ceil(16 / step);
              slant = Math.min(labelMax, 104, (H * 0.36) / 0.71);
              bottom = slant * 0.71 + 16;
              left = Math.max(left, padL + slant * 0.71 - step / 2 + 6);
            }
          }
        }
      }
      const pw = Math.max(10, W - left - right), ph = Math.max(10, H - top - bottom);
      const flipV = !!chart.flipVal;
      const frac = (/** @type {number} */ v) => { const t = Math.min(1, Math.max(0, (v - val.lo) / (val.hi - val.lo))); return flipV ? 1 - t : t; };
      const vy = (/** @type {number} */ v) => top + ph * (1 - frac(v));
      const vx = (/** @type {number} */ v) => left + pw * frac(v);
      const step = (flat ? ph : pw) / n;
      // poziome słupki Excel układa od dołu, chyba że oś jest odwrócona
      const backwards = flat ? !chart.flipCat : !!chart.flipCat;
      const mid = (/** @type {number} */ i) => (flat ? top : left) + step * ((backwards ? n - 1 - i : i) + 0.5);
      const base = Math.min(val.hi, Math.max(val.lo, 0));

      // siatka i podziałka
      vt.list.forEach((v, i) => {
        const strong = v === 0 && val.lo < 0;
        if (flat) { line(vx(v), top, vx(v), top + ph, strong ? o.muted : o.grid); text(vx(v), top + ph + 16, vt.texts[i], "middle"); }
        else { line(left, vy(v), left + pw, vy(v), strong ? o.muted : o.grid); text(left - 6, vy(v) + 4, vt.texts[i], "end"); }
      });
      const xx = (/** @type {number} */ v) => { const t = Math.min(1, Math.max(0, (v - xScale.lo) / (xScale.hi - xScale.lo))); return left + pw * (chart.flipCat ? 1 - t : t); };
      if (xy) xt.list.forEach((v, i) => text(Math.max(measure(xt.texts[i]) / 2, xx(v)), top + ph + 16, xt.texts[i], "middle"));
      else for (let i = 0; i < n; i += every) {
        if (!cats[i]) continue;
        if (flat) text(left - 6, mid(i) + 4, cut(cats[i], left - padL - 8), "end");
        else if (slant) text(mid(i) + 4, top + ph + 14, cut(cats[i], slant), "end", ` transform="rotate(-45 ${px(mid(i) + 4)} ${px(top + ph + 14)})"`);
        else { const half = measure(cats[i]) / 2; text(Math.min(Math.max(mid(i), padL + half), W - half), top + ph + 16, cats[i], "middle"); }
      }

      if (titleX) text(left + pw / 2, H + 12, cut(titleX, pw), "middle");
      if (titleY) text(12, top + ph / 2, cut(titleY, ph), "middle", ` transform="rotate(-90 12 ${px(top + ph / 2)})"`);

      if (bars) {
        const groups = stack ? 1 : series.length;
        const thick = Math.min((step * 0.74) / groups, 56);
        const gap = thick > 6 && groups > 1 ? 2 : 0;
        // gęściej niż piksel na kategorię: z każdego piksela zostaje najdłuższy słupek
        const skip = step < 1 ? Math.ceil(1 / step) : 1;
        series.forEach((s, si) => {
          /** @type {Map<string, string[]>} */
          const paths = new Map();
          for (let i = 0; i < n; i += skip) {
            let k = i;
            const size = (/** @type {number} */ j) => (stack ? Math.abs(stacks[stacks.length - 1][j].b) : typeof s.vals[j] === "number" ? Math.abs(/** @type {number} */ (s.vals[j])) : -1);
            for (let j = i + 1; j < Math.min(n, i + skip); j++) if (size(j) > size(k)) k = j;
            const v = s.vals[k];
            const from = stack ? stacks[si][k].a : base, to = stack ? stacks[si][k].b : v;
            if (typeof to !== "number" || typeof v !== "number" || to === from) continue;
            const w = Math.max(skip > 1 ? 1 : 0.8, thick - gap);
            const at = mid(k) - (thick * groups) / 2 + (stack ? 0 : (backwards ? groups - 1 - si : si) * thick) + gap / 2;
            const color = colorAt(si, k);
            if (labelled && s.src.labels) {
              const a = flat ? vx(from) : vy(from), b = flat ? vx(to) : vy(to), side = at + w / 2, words = valueText(si, k);
              if (stack) { if (Math.abs(b - a) >= (flat ? measure(words) + 4 : 15) && w >= (flat ? 14 : measure(words))) label(flat ? (a + b) / 2 : side, flat ? side + 4 : (a + b) / 2 + 4, words, onFill(color)); }
              else if (flat) label(b + (b >= a ? 1 : -1) * (measure(words) / 2 + 5), side + 4, words, o.ink);
              else label(side, b <= a ? b - 5 : b + 14, words, o.ink);
            }
            if (!paths.has(color)) paths.set(color, []);
            const p0 = flat ? vx(from) : vy(from), p1 = flat ? vx(to) : vy(to);
            const len = Math.abs(p1 - p0), dir = Math.sign(p1 - p0) || 1;
            // zaokrąglony koniec od strony wartości; w stosie tylko cienka przerwa między częściami
            const r = stack || w < 8 ? 0 : Math.min(4, len, w / 2);
            const trim = stack && len > 4 ? 1.5 * dir : 0;
            const e = p1 - trim, b = e - r * dir;
            const pt = (/** @type {number} */ along, /** @type {number} */ side) => (flat ? `${px(along)} ${px(side)}` : `${px(side)} ${px(along)}`);
            paths.get(color)?.push(r
              ? `M${pt(p0, at)}L${pt(b, at)}Q${pt(e, at)} ${pt(e, at + r)}L${pt(e, at + w - r)}Q${pt(e, at + w)} ${pt(b, at + w)}L${pt(p0, at + w)}Z`
              : `M${pt(p0, at)}L${pt(e, at)}L${pt(e, at + w)}L${pt(p0, at + w)}Z`);
          }
          for (const [color, d] of paths) out.push(`<path d="${d.join("")}" fill="${color}"/>`);
        });
        if (flat) line(vx(base), top, vx(base), top + ph, o.muted); else line(left, vy(base), left + pw, vy(base), o.muted);
      } else series.forEach((s, si) => {
        const color = colors[si];
        const wants = s.src.line, marks = s.src.marker !== false;
        /** @type {{ x: number, y: number, cut: boolean, i: number }[]} */
        let pts = [];
        let broken = true;
        s.vals.forEach((v, i) => {
          if (v == null && zeroGaps) v = 0;
          const x = xy ? s.xs[i] : 0;
          if (typeof v !== "number" || x == null) { if (v == null ? chart.blanks !== "span" : !!chart.naGap) broken = true; return; }
          pts.push({ x: xy ? xx(x) : mid(i), y: vy(v), cut: broken, i });
          broken = false;
        });
        if (pts.length > 2 * pw) { // z każdego piksela zostają skrajne punkty
          if (xy && !wants) { const seen = new Set(); pts = pts.filter((p) => { const key = `${Math.round(p.x / 4)}|${Math.round(p.y / 4)}`; return !seen.has(key) && !!seen.add(key); }); }
          else {
            // każdy odcinek między przerwami osobno: inaczej ginie jego początek i linia przechodzi nad przerwą
            const seen = new Set();
            /** @type {(typeof pts)[]} */
            const parts = [];
            for (const p of pts) if (p.cut || !parts.length) parts.push([p]); else parts[parts.length - 1].push(p);
            pts = parts.flatMap((part) => {
              /** @type {Map<number, typeof pts>} */
              const cols = new Map();
              for (const p of part) { const key = Math.round(p.x); const box = cols.get(key); if (box) box.push(p); else cols.set(key, [p]); }
              const left = [...cols.values()].flatMap((box) => { const lo = box.reduce((a, b) => (b.y < a.y ? b : a)), hi = box.reduce((a, b) => (b.y > a.y ? b : a)); return lo === hi ? [lo] : lo.i < hi.i ? [lo, hi] : [hi, lo]; });
              // odcinki węższe niż piksel bywają tysiącami: w jednym miejscu wystarczy jeden
              if (cols.size === 1 && left.map((p) => `${Math.round(p.x / 4)}|${Math.round(p.y / 4)}`).filter((key) => !seen.has(key) && seen.add(key)).length === 0) return [];
              return left.map((p, k) => ({ ...p, cut: !k }));
            });
          }
        }
        if (wants) out.push(`<path d="${pts.map((p, k) => `${!k || p.cut ? "M" : "L"}${px(p.x)} ${px(p.y)}`).join("")}" fill="none" stroke="${color}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`);
        const roomy = xy || (marks && step >= 10);
        const dots = pts.filter((p, i) => roomy || (p.cut && (i === pts.length - 1 || pts[i + 1].cut))); // samotny punkt między przerwami zawsze widać
        for (const p of marks || !wants ? dots : dots.filter((q) => q.cut)) out.push(`<circle cx="${px(p.x)}" cy="${px(p.y)}" r="${xy ? 4 : 3.5}" fill="${color}" stroke="${o.surface}" stroke-width="1.5"/>`);
        if (labelled && s.src.labels) for (const p of pts) label(p.x, p.y - 8 < 10 ? p.y + 17 : p.y - 8, valueText(si, p.i), o.ink);
      });

      if (xy) {
        const spots = series.flatMap((s, si) => s.vals.map((v, i) => ({ v, i, si, x: s.xs[i] }))).filter((p) => typeof p.v === "number" && p.x != null);
        hit = (x, y) => {
          let best = -1, dist = 40 * 40;
          spots.forEach((p, k) => { const d = (xx(/** @type {number} */ (p.x)) - x) ** 2 + (vy(/** @type {number} */ (p.v)) - y) ** 2; if (d < dist) { dist = d; best = k; } });
          return best;
        };
        spot = (k) => ({ x: xx(/** @type {number} */ (spots[k].x)), y: vy(/** @type {number} */ (spots[k].v)), w: 0, h: 0 });
        const say = (/** @type {number} */ k) => {
          const p = spots[k], s = series[p.si];
          return { label: `${num(/** @type {number} */ (p.x), model.xFmt)}`, items: [{ name: nameOf(p.si), text: s.texts[p.i] || num(/** @type {number} */ (p.v), model.fmt), color: colors[p.si] }] };
        };
        if (drawLegend) drawLegend();
        out.push(...labels);
        return { svg: wrap(out), width: W, height: o.height, empty, count: spots.length, shares, hit, spot, say };
      }
      hit = (x, y) => {
        if (x < left - 4 || x > left + pw + 8 || y < 0 || y > H) return -1;
        const i = Math.min(n - 1, Math.max(0, Math.floor(((flat ? y - top : x - left)) / step)));
        return backwards ? n - 1 - i : i;
      };
      spot = (i) => (flat ? { x: left + pw / 2, y: mid(i), w: pw, h: step } : { x: mid(i), y: top + ph / 2, w: step, h: ph });
    }
    if (drawLegend) drawLegend();
    out.push(...labels);
    const say = (/** @type {number} */ i) => ({
      label: cats[i] || String(i + 1),
      items: shown.map((s, si) => ({ name: pie && one ? "" : nameOf(si), color: colorAt(si, i), v: s.vals[i], t: s.texts[i] }))
        .map(({ name, color, v, t }) => ({ name, color, text: `${v == null ? "–" : t || (typeof v === "number" ? num(v, model.fmt) : v)}${pie && shares[i] ? ` (${Math.round(shares[i] * 100)}%)` : ""}` })),
    });
    return { svg: wrap(out), width: W, height: o.height, empty, count: cats.length, shares, hit, spot, say };

    /** @param {string[]} parts */
    function wrap(parts) {
      return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${px(W)} ${px(o.height)}" width="${px(W)}" height="${px(o.height)}"${o.font ? ` font-family="${esc(o.font)}"` : ""}>${parts.join("")}</svg>`;
    }
  }

  return { parseRef, parseArea, areaText, areaOf, suggest, isLost, resolve, draw, scale };
})();

if (typeof module !== "undefined" && module.exports) module.exports = swbChartsDraw;
