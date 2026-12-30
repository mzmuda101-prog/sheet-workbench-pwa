// @ts-check
// charts-ui.js — panel „Wykresy” (karta Wstaw): wykresy z pliku, nowy wykres z zaznaczenia, edycja, usuwanie. Daje też wykresy Raportowi (paper).
//
// Plik czyta i zmienia app/charts-file.js, rysunek robi app/charts-draw.js. Zapis, Cofnij i szkic idą drogą „Reguł kolorów”
// (sheet-ops-ui.js apply). Wartości czytamy z otwartego arkusza, więc wykres zmienia się razem z komórką i formułą.

const swbChartsUi = (() => {
  const body = document.getElementById("chartsBody");
  const panel = /** @type {HTMLDetailsElement | null} */ (document.getElementById("panel-charts"));
  /** @typedef {{ sheet: string, r1: number, c1: number, r2: number, c2: number, runs?: [number, number][] }} Area */
  /** @typedef {{ chart: SwbChart, plot: HTMLElement, read: HTMLElement, height?: number, out?: any, rename?: () => void }} View */
  const TYPES = ["col", "bar", "stacked", "line", "pie", "scatter"];
  /** @type {Record<string, string>} */
  const SVG = {
    col: '<path d="M4 20V10M8 20V5M14 20v-7M18 20V8" stroke-width="3"/>',
    bar: '<path d="M4 5h12M4 9h7M4 15h15M4 19h9" stroke-width="3"/>',
    stacked: '<path d="M6 20v-6M12 20v-9M18 20v-5" stroke-width="4"/><path d="M6 11V8M12 8V4M18 12V9" stroke-width="4" opacity=".45"/>',
    line: '<path d="m3 17 5-6 5 3 8-9"/><path d="M3 21h18" opacity=".45"/>',
    pie: '<circle cx="12" cy="12" r="9"/><path d="M12 3v9l7 5.5"/>',
    scatter: '<path d="M3 3v18h18" opacity=".45"/><path d="M8 16h.01M11 10h.01M15 13h.01M18 6h.01" stroke-width="3.5"/>',
    edit: '<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/>',
    trash: '<path d="M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>',
    full: '<path d="M8 3H3v5M16 3h5v5M21 16v5h-5M3 16v5h5"/>',
    other: '<path d="M3 3v18h18M7 16v-5M12 16V8M17 16v-8"/>',
  };
  // co człowiek ustawił w formularzu; range = null, dopóki zakres idzie za zaznaczeniem, a w edycji: dopóki dane zostają te same
  // edit: poprawiany wykres (ścieżka części), from: ustawienia, od których zaczęła się edycja
  const fresh = () => ({ open: false, type: "col", flat: false, title: "", catTitle: "", valTitle: "", legend: /** @type {boolean | null} */ (null), labels: false, range: /** @type {string | null} */ (null), edit: "", from: /** @type {any} */ (null) });
  let form = fresh();
  /** @type {(SwbChart | SwbChartOther)[] | null} */
  let charts = null; // null = jeszcze nieprzeczytane
  let failed = false;
  /** @type {View[]} */
  let views = [];
  /** @type {View | null} */
  let preview = null;
  /** @type {{ series: SwbChartSeries[] } | null} */
  let ready = null; // to, co doda przycisk
  let shownFor = "", shownArea = "", drawnFor = "";
  /** @type {any} */
  let shownBytes = null;
  let queued = false;

  /** @param {string} tag @param {Record<string, any>} [props] @param {...(Node | string)} kids @returns {any} */
  const el = (tag, props = {}, ...kids) => { const n = Object.assign(document.createElement(tag), props); n.append(...kids); return n; };
  /** @param {string} name @param {number} [size] */
  const icon = (name, size = 16) => el("span", { innerHTML: `<svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${SVG[name]}</svg>` }).firstChild;
  const byId = (/** @type {string} */ id) => /** @type {any} */ (document.getElementById(id));
  const isDark = () => document.documentElement.dataset.theme === "dark";
  // przy wstążce szyna pokazuje jeden panel, a pozostałe zostają „open”
  const isVisible = () => !!panel?.open && isSidebarOpen() && (!document.documentElement.classList.contains("rb-pane") || panel.classList.contains("rb-pane-on"));

  // ── komórki ──────────────────────────────────────────────────────────────────
  /** Komórki otwartego skoroszytu tak, jak widać je w tabeli. */
  /** @param {Set<number> | null} [only] Raport: zamiast filtra tabeli wiersze bieżącego arkusza, które ma w zakresie; null = wszystkie */
  function book(only) {
    const enc = XLSX.utils;
    /** @type {string[]} */
    const cols = [];
    const letters = (/** @type {number} */ c) => (cols[c] ||= enc.encode_col(c));
    const filter = typeof fcFilter !== "undefined" && fcFilter.wb === workbook ? fcFilter.rows : null;
    const listed = only ? new Set(baseRows.map((/** @type {any} */ r) => r?.rowIndex0)) : null; // wiersze nad tabelą nie podlegają filtrowi
    const cut = (/** @type {string} */ sheet, /** @type {number} */ r) => (only === undefined || sheet !== currentSheetName) && filter?.get(sheet)?.has(r);
    const shift = fcIs1904() ? 1462 : 0;
    /** Nazwa z formuły jak w pliku: Excel nie rozróżnia w niej wielkości liter. @type {Map<string, string>} */
    const real = new Map((workbook?.SheetNames || []).map((/** @type {string} */ s) => [s.toLowerCase(), s]));
    const sheetOf = (/** @type {string} */ s) => (workbook?.Sheets[s] ? s : real.get(s.toLowerCase()) ?? s);
    return {
      cell: (/** @type {string} */ sheet, /** @type {number} */ r, /** @type {number} */ c) => {
        const x = workbook?.Sheets[sheetOf(sheet)]?.[letters(c) + (r + 1)];
        if (!x || x.v == null || x.v === "") return null;
        const date = x.v instanceof Date;
        const num = date ? swbSerialFromDate(x.v) - shift : typeof x.v === "number" ? x.v : x.v === true ? 1 : 0;
        const kind = x.t === "e" ? "e" : date || (typeof x.v === "number" && swbIsDateFormat(x.z)) ? "d" : typeof x.v === "number" ? "n" : typeof x.v === "boolean" ? "b" : "s";
        const z = date && (!x.z || x.z === "General") ? "m/d/yy" : x.z;
        // leniwie: tekst jest potrzebny tylko etykietom i odczytowi, a liczb bywa setki tysięcy
        return { kind, num, z, get text() {
          if (x.w != null || kind === "e") return swbLocalizeCellText(String(x.w ?? x.v), x, currentLang);
          return kind === "s" ? String(x.v) : (z && cfmtFormatValue(x.v, z)) || swbGeneralText(x.v); // już po polsku: drugi raz „1,234” stałoby się „1 234”
        } };
      },
      size: (/** @type {string} */ sheet) => {
        const ws = workbook?.Sheets[sheetOf(sheet)];
        if (!ws) return null;
        const g = enc.decode_range(ws["!ref"] || "A1");
        return { rows: g.e.r + 1, cols: g.e.c + 1 };
      },
      hidden: (/** @type {string} */ sheet, /** @type {number} */ r, /** @type {number} */ c) => {
        const ws = workbook?.Sheets[sheetOf(sheet)];
        return !!(ws?.["!rows"]?.[r]?.hidden || ws?.["!cols"]?.[c]?.hidden || cut(sheetOf(sheet), r));
      },
      dropped: (/** @type {string} */ sheet, /** @type {number} */ r) => !!only && sheetOf(sheet) === currentSheetName && !!listed?.has(r) && !only.has(r),
      name: (/** @type {string} */ name, /** @type {string} */ sheet) => {
        const same = (workbook?.Workbook?.Names || []).filter((/** @type {any} */ n) => String(n.Name).toLowerCase() === name.toLowerCase());
        const at = workbook?.SheetNames.findIndex((/** @type {string} */ s) => s.toLowerCase() === sheet.toLowerCase()); // -1: przed „!” stoi nazwa pliku
        return (same.find((/** @type {any} */ n) => n.Sheet === at) || same.find((/** @type {any} */ n) => n.Sheet == null))?.Ref || null;
      },
    };
  }
  /** Zaznaczenie; jedna komórka oznacza całą tabelę, jak w Excelu. @returns {Area | null} */
  function selected() {
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide") return null;
    const last = currentStartCol + swbRealHeaderCount() - 1;
    const tg = swbRowOpsUi.target({ quiet: true });
    const [c1, c2] = tg && !tg.derived && !tg.wholeRows ? [tg.c0, tg.c1] : [currentStartCol, last];
    if (tg && !tg.derived && (tg.rows.length > 1 || c1 !== c2)) {
      const [r1, r2] = [tg.rows[0], tg.rows[tg.rows.length - 1]];
      // po sortowaniu sąsiednie wiersze widoku nie stoją obok siebie w pliku: bierzemy same zaznaczone, bez tych pomiędzy
      return swbChartsDraw.areaOf(currentSheetName, sortState.col ? tg.rows.map((/** @type {number} */ r) => [r, r]) : [[r1, r2]], c1, c2);
    }
    let r1 = Infinity, r2 = -1;
    for (const row of baseRows) if (Number.isFinite(row?.rowIndex0)) { r1 = Math.min(r1, row.rowIndex0); r2 = Math.max(r2, row.rowIndex0); }
    return r2 < 0 || last < currentStartCol ? null : { sheet: currentSheetName, r1, c1: currentStartCol, r2, c2: last };
  }

  // ── rysunek ──────────────────────────────────────────────────────────────────
  /** @param {() => string} font */
  function ruler(font) {
    /** @type {CanvasRenderingContext2D | null} */
    let pen = null;
    const widths = new Map();
    return (/** @type {string} */ s) => {
      if (!pen) { pen = document.createElement("canvas").getContext("2d"); if (pen) pen.font = `12px ${font()}`; }
      let w = widths.get(s);
      if (w == null) { if (widths.size > 5000) widths.clear(); widths.set(s, (w = pen ? pen.measureText(s).width : s.length * 6.4)); }
      return w;
    };
  }
  const measure = ruler(() => getComputedStyle(document.body).fontFamily);
  // na kartce Raportu: „Pobierz PDF” zamienia SVG w obrazek, a w nim nie ma czcionki aplikacji
  const PAPER_FONT = "Arial, sans-serif";
  const measurePaper = ruler(() => PAPER_FONT);
  function colors(dark = isDark()) {
    const pal = swbThemeColors(workbook);
    /** @type {Record<string, string>} */
    const theme = { lt1: pal[0], dk1: pal[1], lt2: pal[2], dk2: pal[3] };
    for (let i = 1; i <= 6; i++) theme[`accent${i}`] = pal[3 + i];
    return dark ? { theme, dark: true, surface: "#161d18", ink: "#e5ece3", muted: "#a9b7a5", grid: "#2c3830" } : { theme, dark: false, surface: "#ffffff", ink: "#1a1d19", muted: "#4f5549", grid: "#e3e1d8" };
  }
  /** Długa legenda wykresu kołowego nie zjada koła. @param {ReturnType<typeof swbChartsDraw.resolve>} model */
  const namesHeight = ({ chart, cats }) => (chart.kind === "pie" && chart.legend ? Math.min(7, Math.ceil(cats.length / 2)) * 20 : 0);
  const words = () => ({
    units: currentLang === "en" ? ["K", "M", "B"] : undefined,
    // liczba z pliku 1904 → numer dnia, na którym liczy format; czas trwania ([h]:mm) nie ma początku kalendarza
    num: (/** @type {number} */ n, /** @type {string} */ fmt) => (fmt && cfmtFormatValue(fcIs1904() && swbIsDateFormat(fmt) ? n + 1462 - fcDurationShift(fmt) : n, fmt)) || swbGeneralText(n),
    seriesName: (/** @type {number} */ i) => t("chSeries", { n: i + 1 }),
  });
  /** Wykres na kartkę Raportu: zawsze jasny. rows: wiersze z zakresu Raportu (null = wszystkie); gray: styl „Oszczędny”. @param {SwbChart} chart @param {{ width: number, gray: boolean, rows: Set<number> | null }} o */
  function paper(chart, { width, gray, rows }) {
    const model = swbChartsDraw.resolve(chart, book(rows));
    const out = swbChartsDraw.draw(model, { ...colors(false), ...(gray ? { ink: "#111111", muted: "#555555", grid: "#d8d8d8" } : {}), ...words(), gray, font: PAPER_FONT, measure: measurePaper, width, height: Math.round(Math.min(340, width * 0.52)) + namesHeight(model) });
    return { svg: out.svg, problem: out.empty ? t(model.lost ? "chLost" : "chNoNumbers") : "" };
  }
  /** Wykresy bieżącego arkusza, prosto z pliku. */
  async function list() {
    const sheet = currentSheetName; // zanim plik się rozpakuje, można już być w innym arkuszu
    return workbook && isXlsx() ? swbChartsFile.read(await getSharedWorkbookZip(originalFileBytes), sheet) : [];
  }
  /** @param {View} v */
  function draw(v) {
    const width = Math.floor(v.plot.clientWidth);
    if (width < 40) return;
    const model = swbChartsDraw.resolve(v.chart, book());
    const height = v.height || Math.round(Math.min(300, Math.max(210, width * 0.68))) + namesHeight(model);
    v.out = swbChartsDraw.draw(model, { ...colors(), ...words(), width, height, measure });
    const box = el("div", { innerHTML: v.out.svg });
    box.firstChild.setAttribute("aria-hidden", "true");
    v.plot.replaceChildren(v.out.empty ? el("p", { className: "ch-empty", textContent: t(model.lost ? "chLost" : "chNoNumbers") }) : box.firstChild, el("span", { className: "ch-mark", hidden: true }));
    point(v, -1);
  }
  /** Odczyt wartości pod palcem, myszką albo strzałkami. @param {View} v @param {number} i */
  function point(v, i) {
    const out = v.out, mark = /** @type {HTMLElement} */ (v.plot.lastChild);
    v.plot.dataset.at = String(i);
    mark.hidden = i < 0;
    if (i < 0) { v.read.textContent = out.empty ? "" : t("chReadHint"); v.read.classList.remove("is-on"); return; }
    const at = out.spot(i);
    mark.classList.toggle("is-dot", !at.w);
    Object.assign(mark.style, { left: `${at.x}px`, top: `${at.y}px`, width: at.w ? `${at.w}px` : "", height: at.w ? `${at.h}px` : "" });
    const said = out.say(i);
    v.read.classList.add("is-on");
    v.read.replaceChildren(el("b", { textContent: said.label }), ...said.items.map((/** @type {any} */ x) => {
      const dot = el("i");
      dot.style.background = x.color;
      return el("span", {}, dot, `${x.name ? `${x.name}: ` : ""}${x.text}`);
    }));
  }
  /** @param {SwbChart} chart @param {string} name @returns {View} */
  function view(chart, name) {
    const plot = el("div", { className: "ch-plot", tabIndex: 0 });
    plot.setAttribute("role", "img");
    plot.setAttribute("aria-label", plotLabel(chart, name));
    const read = el("p", { className: "ch-read" });
    read.setAttribute("aria-live", "polite");
    /** @type {View} */
    const v = { chart, plot, read };
    const aim = (/** @type {PointerEvent} */ e) => {
      if (!v.out || v.out.empty) return;
      const box = plot.getBoundingClientRect();
      const i = v.out.hit(e.clientX - box.left, e.clientY - box.top);
      if (String(i) !== plot.dataset.at) point(v, i);
    };
    plot.addEventListener("pointermove", aim);
    plot.addEventListener("pointerdown", aim);
    plot.addEventListener("pointerleave", (/** @type {PointerEvent} */ e) => { if (e.pointerType === "mouse" && v.out) point(v, -1); }); // po dotyku odczyt zostaje
    plot.addEventListener("keydown", (/** @type {KeyboardEvent} */ e) => {
      const step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[e.key];
      if (!step || !v.out?.count || swbMod(e)) return;
      e.preventDefault();
      e.stopPropagation();
      point(v, (Math.max(Number(plot.dataset.at), step > 0 ? -1 : 0) + step + v.out.count) % v.out.count);
    });
    sizes.observe(plot);
    return v;
  }
  const sizes = new ResizeObserver((list) => {
    for (const { target } of list) {
      const v = [...views, ...(preview ? [preview] : []), ...(full ? [full] : [])].find((x) => x.plot === target);
      if (v && Math.floor(v.plot.clientWidth) !== v.out?.width) requestAnimationFrame(() => draw(v));
    }
  });

  // ── nazwy ────────────────────────────────────────────────────────────────────
  const kindName = (/** @type {SwbChart} */ c) => t(c.stack ? `chKind_${c.kind}_${c.stack}` : `chKind_${c.kind}`);
  const plotLabel = (/** @type {SwbChart} */ c, /** @type {string} */ name) => `${name}. ${kindName(c)}. ${t("chKeys")}`;
  /** @param {SwbChart | SwbChartOther} c */
  function chartName(c) {
    return ("other" in c ? "" : titleNow(c.title)) || c.name || t("rbChart");
  }
  /** Tytuł z komórki zmienia się razem z nią. @param {SwbChart["title"] | undefined} title */
  function titleNow(title) {
    const from = title?.f && swbChartsDraw.parseRef(title.f)?.[0];
    return (from && book().cell(from.sheet, from.r1, from.c1)?.text) || title?.text || "";
  }

  // ── zapis ────────────────────────────────────────────────────────────────────
  async function run(/** @type {any} */ change, /** @type {string} */ what) {
    if (swbSheetOpsUi.isBusy()) return false;
    const sheet = currentSheetName;
    return swbSheetOpsUi.apply((/** @type {any} */ zip) => swbChartsFile.apply(zip, { sheet, ...change }).catch((/** @type {any} */ err) => {
      if (/^chart[A-Z]/.test(err.message)) err.i18nKey = err.message;
      throw err;
    }), () => t(`chDone${what}`), { undo: t(`chStep${what}`), undoKey: "roUndone", redoKey: "roRedone", failKey: "chFailed", stay: true, toast: () => swbRowOpsUi.undoToast() });
  }
  async function add() {
    sync.flush(); // zakres i podgląd z tej chwili, nie sprzed klatki
    if (!ready) { byId("chRange").focus(); return; }
    const { kind, stack } = pickedKind();
    const g = XLSX.utils.decode_range(workbook?.Sheets[currentSheetName]?.["!ref"] || "A1");
    const text = form.title.trim();
    const chart = { kind, stack, title: text ? { text } : null, legend: hasLegend(), ...axisTitles(), series: ready.series.map((s) => ({ ...s, labels: form.labels })), lang: currentLang, fromCol: g.e.c + 2, fromRow: Math.max(0, currentHeaderRow - 1) };
    if (!(await run({ add: chart }, "Add"))) return;
    form = fresh();
    await load();
    rpForgetChart(charts?.[charts.length - 1]?.path || "");
    byId("chList")?.lastElementChild?.scrollIntoView({ block: "nearest" });
  }
  /** Do pliku idzie tylko to, co się zmieniło: reszta wyglądu wykresu zostaje taka, jaką ustawił Excel. @param {SwbChart} c */
  async function saveEdit(c) {
    sync.flush();
    if (!ready) { byId("chRange").focus(); return; }
    const { kind, stack } = pickedKind(), was = form.from;
    /** @type {SwbChartChange} */
    const change = {};
    if (kind !== c.kind || stack !== c.stack) Object.assign(change, { kind, stack });
    if (form.range != null) change.series = ready.series;
    if (hasLegend() !== was.legend) change.legend = hasLegend();
    if (form.labels !== was.labels) change.labels = form.labels;
    for (const key of /** @type {("title" | "catTitle" | "valTitle")[]} */ (["title", "catTitle", "valTitle"])) if (form[key].trim() !== was[key].trim() && (key === "title" || kind !== "pie")) change[key] = form[key];
    if (Object.keys(change).length && !(await run({ edit: { path: c.path, lang: currentLang, ...change } }, "Edit"))) return;
    form = fresh();
    if (Object.keys(change).length) await load(); else build();
    focusEdit(c.path);
  }
  /** @param {string | undefined} path */
  const focusEdit = (path) => /** @type {HTMLElement | undefined} */ ([...(body?.querySelectorAll("[data-chart]") || [])].find((x) => /** @type {HTMLElement} */ (x).dataset.chart === path)?.querySelector(".cf-edit"))?.focus({ preventScroll: true });
  async function remove(/** @type {SwbChart} */ c) {
    if (!(await run({ remove: { path: c.path } }, "Del"))) return;
    rpForgetChart(c.path || "");
    sync();
    if (document.activeElement === document.body) (byId("chNew") || byId("chRange"))?.focus({ preventScroll: true });
  }

  // ── formularz: nowy wykres albo edycja ───────────────────────────────────────
  const editing = () => /** @type {SwbChart | undefined} */ (form.edit ? charts?.find((c) => c.path === form.edit && !("other" in c)) : undefined);
  const axisTitles = () => (form.type === "pie" ? {} : { catTitle: form.catTitle.trim() ? { text: form.catTitle.trim() } : null, valTitle: form.valTitle.trim() ? { text: form.valTitle.trim() } : null });
  /** Zakres jak do wpisania ręcznie, z nazwą arkusza, gdy jest inny niż bieżący. @param {{ sheet: string, r1: number, c1: number, r2: number, c2: number, runs?: [number, number][] }} a */
  const rangeText = (a) => swbChartsDraw.areaText(a).split(",").map((/** @type {string} */ x) => (a.sheet === currentSheetName ? x : `${swbSheetOps.quoteName(a.sheet)}!${x}`)).join(",");
  /** Jeden zakres, z którego wychodzą dokładnie te serie, albo "" (np. kolumny nie obok siebie). @param {SwbChart} c */
  function rangeOf(c) {
    const refs = c.series.flatMap((s) => [s.name, s.cat, s.val]).filter((x) => x?.f).map((x) => swbChartsDraw.parseRef(/** @type {SwbChartSource} */ (x).f));
    const real = refs.flatMap((x) => x || []);
    if (!real.length || refs.some((x) => !x) || real.some((a) => a.sheet.toLowerCase() !== real[0].sheet.toLowerCase())) return "";
    const sheet = workbook?.SheetNames.find((/** @type {string} */ s) => s.toLowerCase() === real[0].sheet.toLowerCase());
    if (!sheet) return "";
    const area = swbChartsDraw.areaOf(sheet, real.map((a) => [a.r1, a.r2]), Math.min(...real.map((a) => a.c1)), Math.max(...real.map((a) => a.c2)));
    const plain = (/** @type {SwbChartSeries[]} */ list) => JSON.stringify(list.map((s) => [s.name, s.cat, s.val].map((x) => (x?.f ? swbChartsDraw.parseRef(x.f)?.map((/** @type {Area} */ a) => ({ ...a, sheet: "" })) : null))));
    return plain(swbChartsDraw.suggest({ kind: c.kind, stack: c.stack }, area, book()).series) === plain(c.series) ? rangeText(area) : "";
  }
  /** @param {SwbChart} c */
  function startEdit(c) {
    const now = { type: c.stack ? "stacked" : c.kind, flat: c.kind === "bar", title: titleNow(c.title), catTitle: titleNow(c.catTitle), valTitle: titleNow(c.valTitle), legend: c.legend, labels: c.series.some((s) => s.labels) };
    form = { ...fresh(), ...now, open: true, edit: c.path || "", from: { ...now, stack: c.stack || "stacked", range: rangeOf(c), chart: JSON.stringify(c) } };
    build();
    byId("chForm")?.scrollIntoView({ block: "start" });
    /** @type {HTMLElement | null | undefined} */ (body?.querySelector("#chForm input:checked"))?.focus({ preventScroll: true });
  }
  /** Poprawiany wykres tak, jak będzie wyglądał po zapisaniu (charts-file.js, editChart). @param {SwbChart} c @param {SwbChartSeries[]} list @returns {SwbChart} */
  function edited(c, list) {
    const { kind, stack } = pickedKind();
    const bars = (/** @type {string} */ k) => k === "col" || k === "bar", axes = (/** @type {string} */ k) => k !== "pie" && k !== "scatter";
    const same = kind === c.kind || (bars(kind) && bars(c.kind)), look = kind === "line" ? { line: true, marker: true } : { line: false, marker: true };
    return {
      ...c, ...(same ? {} : { vary: kind === "pie" }), ...(same || (axes(kind) && axes(c.kind)) ? {} : { min: null, max: null, xMin: null, xMax: null, flipCat: false, flipVal: false, axisFmt: "" }),
      kind, stack, title: null, legend: hasLegend(), ...axisTitles(),
      series: list.map((s, i) => { const o = c.series[i]; return { ...s, ...(same ? { line: o?.line ?? look.line, marker: o?.marker ?? look.marker } : look), color: o?.color, points: same ? o?.points : undefined, idx: o?.idx ?? i, labels: o && form.labels === form.from.labels ? o.labels : form.labels }; }),
    };
  }
  /** @returns {{ kind: SwbChart["kind"], stack: SwbChart["stack"] }} */
  const pickedKind = () => (form.type === "stacked" ? { kind: form.flat ? "bar" : "col", stack: form.from?.stack || "stacked" } : { kind: /** @type {SwbChart["kind"]} */ (form.type), stack: "" });
  // jedna seria nie potrzebuje legendy: jej nazwa stoi w tytule albo w nagłówku
  const hasLegend = () => form.legend ?? (form.type === "pie" || (ready?.series.length || 0) > 1);
  /** @param {string} name @param {string} value @param {boolean} checked @param {...(Node | string)} face */
  const radio = (name, value, checked, ...face) => el("label", { className: name === "chType" ? "cf-pill ch-type" : "cf-pill" }, el("input", { type: "radio", name, value, checked }), el("span", {}, ...face));
  /** @param {string} id @param {boolean} checked @param {string} text */
  const check = (id, checked, text) => el("label", { className: "ch-check" }, el("input", { id, type: "checkbox", checked }), el("span", { textContent: text }));
  /** @param {string} id @param {string} value @param {string} name */
  const line = (id, value, name, placeholder = "") => el("label", { className: "field" }, el("span", { id: `${id}Name`, textContent: name }), el("input", { id, type: "text", autocomplete: "off", enterKeyHint: "done", maxLength: 255, value, placeholder }));
  function buildForm() {
    const c = editing();
    const types = el("div", { className: "ch-types" }, ...TYPES.map((k) => radio("chType", k, form.type === k, icon(k, 22), t(`chType_${k}`))));
    types.setAttribute("role", "radiogroup");
    types.setAttribute("aria-label", t("chTypeLabel"));
    const turn = el("div", { className: "cf-scope", id: "chTurn" }, radio("chFlat", "", !form.flat, t("chTurnCol")), radio("chFlat", "1", form.flat, t("chTurnBar")));
    turn.setAttribute("role", "radiogroup");
    turn.setAttribute("aria-label", t("chTurnLabel"));
    const range = el("input", { id: "chRange", type: "text", autocomplete: "off", spellcheck: false, autocapitalize: "characters", enterKeyHint: "done", value: form.range || form.from?.range || "", placeholder: c ? t("chKeepData") : "" });
    range.setAttribute("aria-describedby", "chWhy");
    const legend = check("chLegend", false, t("chLegend")), labels = check("chLabels", form.labels, t("chLabels"));
    const plot = view({ kind: "col", stack: "", title: null, legend: true, series: [] }, t("chPreview"));
    preview = plot;
    const card = el("div", { className: "ch-card" }, plot.plot, plot.read);
    const close = () => setTimeout(() => { const path = form.edit; form = fresh(); build(); if (path) focusEdit(path); else byId("chNew")?.focus({ preventScroll: true }); });
    const follow = () => {
      const area = c && selected(), text = area ? rangeText(area) : "";
      form.range = text && text !== form.from.range ? text : null; // bez zaznaczenia albo z tym samym: dane bez zmian
      if (c) range.value = text || form.from.range;
      shownArea = "";
      sync();
    };
    const node = el("form", { id: "chForm", className: `stack${c ? " is-edit" : ""}`, noValidate: true },
      el("div", { className: "field-subtitle", textContent: c ? t("chEditTitle", { name: chartName(c) }) : t("chNewTitle") }),
      ...(c ? [card] : []), // w edycji wykres stoi nad ustawieniami, żeby było widać każdą zmianę
      types, turn,
      el("div", { className: "field" }, el("label", { htmlFor: "chRange", textContent: t("chRange") }),
        el("div", { className: "ch-range" }, range, el("button", { type: "button", className: "btn ghost", id: "chFollow", textContent: t("chFollow"), onclick: follow }))),
      el("p", { id: "chWhy", className: "cf-where", role: "status" }),
      line("chTitle", form.title, t("chTitleLabel"), t("chTitleHint")),
      el("div", { className: "ch-axes", id: "chAxes" }, line("chCatTitle", form.catTitle, ""), line("chValTitle", form.valTitle, "")),
      el("div", {}, legend, labels),
      ...(c ? [] : [card]),
      el("div", { className: "cf-actions" }, el("button", { className: "btn", type: "submit", id: "chAdd", textContent: t(c ? "chSave" : "chAdd") }),
        ...(c || charts?.length ? [el("button", { className: "btn ghost", type: "button", id: "chCancel", textContent: t("cfCancel"), onclick: close })] : [])));
    types.addEventListener("change", (/** @type {any} */ e) => { form.type = e.target.value; });
    turn.addEventListener("change", (/** @type {any} */ e) => { form.flat = !!e.target.value; });
    range.addEventListener("input", () => { form.range = c && range.value.trim() === form.from.range ? null : range.value; });
    legend.addEventListener("change", (/** @type {any} */ e) => { form.legend = e.target.checked; });
    labels.addEventListener("change", (/** @type {any} */ e) => { form.labels = e.target.checked; });
    node.addEventListener("input", (/** @type {any} */ e) => {
      const key = /** @type {Record<string, "title" | "catTitle" | "valTitle">} */ ({ chTitle: "title", chCatTitle: "catTitle", chValTitle: "valTitle" })[e.target.id];
      if (key) form[key] = e.target.value;
    });
    for (const type of ["input", "change"]) node.addEventListener(type, sync);
    node.addEventListener("submit", (/** @type {Event} */ e) => { e.preventDefault(); if (c) saveEdit(c); else add(); });
    return node;
  }
  function syncForm() {
    if (!byId("chForm") || !preview) return;
    const c = editing(), kept = !!c && form.range == null;
    const area = kept ? null : form.range == null ? selected() : swbChartsDraw.parseArea(form.range, currentSheetName, workbook?.SheetNames || []);
    const key = JSON.stringify([area, drawnFor, { ...form, title: "", from: null }]); // tytuł nie zmienia podglądu, a pisze się go po literze
    if (key === shownArea) return;
    shownArea = key;
    const { kind, stack } = pickedKind();
    const got = kept ? { series: c.series, why: "", spread: false } : area ? swbChartsDraw.suggest({ kind, stack, headerRow: area.sheet === currentSheetName ? currentHeaderRow - 1 : -1 }, area, book()) : { series: [], why: form.range == null ? "chPick" : "chBadRange", spread: false };
    ready = got.why ? null : { series: got.series };
    byId("chTurn").classList.toggle("hidden", form.type !== "stacked");
    byId("chFollow").classList.toggle("hidden", !c && form.range == null);
    byId("chAxes").classList.toggle("hidden", form.type === "pie");
    [byId("chCatTitleName").textContent, byId("chValTitleName").textContent] = (form.type === "scatter" || pickedKind().kind !== "bar" ? ["chAxisX", "chAxisY"] : ["chAxisY", "chAxisX"]).map((k) => t(k));
    if (!c && form.range == null) byId("chRange").value = area ? swbChartsDraw.areaText(area) : "";
    byId("chLegend").checked = hasLegend();
    byId("chAdd").disabled = !ready;
    const why = byId("chWhy");
    const lost = kept && c.series.some(isLost);
    why.textContent = got.why ? t(got.why) : lost ? t("chLost") : t(got.series.length === 1 ? "chOne" : "chMany", { n: got.series.length, names: got.series.slice(0, 3).map((/** @type {SwbChartSeries} */ s, /** @type {number} */ i) => s.name?.pts[0] || t("chSeries", { n: i + 1 })).join(", ") + (got.series.length > 3 ? "…" : "") });
    if (area && got.spread) why.textContent += ` ${t("chSpread", { from: area.r1 + 1, to: area.r2 + 1 })}`;
    why.classList.toggle("is-off", !!got.why || lost);
    if (got.why && form.range != null) byId("chRange").setAttribute("aria-invalid", "true"); else byId("chRange").removeAttribute("aria-invalid");
    preview.chart = c ? edited(c, got.series) : { kind, stack, title: null, legend: hasLegend(), ...axisTitles(), series: got.series.map((/** @type {SwbChartSeries} */ s) => ({ ...s, labels: form.labels })) };
    preview.plot.parentElement?.classList.toggle("hidden", !ready);
    if (ready) draw(preview);
  }

  // ── wykresy z pliku ──────────────────────────────────────────────────────────
  /** @param {string} name @param {string} key @param {string} what @param {() => void} onclick */
  function button(name, key, what, onclick) {
    const b = el("button", { type: "button", className: `cf-act cf-${name}`, onclick }, icon(name));
    b.setAttribute("aria-label", t(key, { name: what }));
    b.dataset.hint = "";
    b.dataset.hintPl = b.dataset.hintEn = t(`${key}Short`);
    return b;
  }
  /** Dane serii były w usuniętym arkuszu albo usuniętych komórkach. @param {SwbChartSeries} s */
  const isLost = (s) => swbChartsDraw.isLost(s.val.f, book());
  /** @param {SwbChart | SwbChartOther} c */
  function card(c) {
    if (form.edit && c.path === form.edit) return el("li", {}, buildForm());
    const name = chartName(c);
    const where = t("chAt", { cell: `${XLSX.utils.encode_cell({ r: c.at?.r1 || 0, c: c.at?.c1 || 0 })}` });
    if ("other" in c) {
      const chip = el("span", { className: "cf-chip" }, icon("other"));
      return el("li", { className: "ch-other" }, chip, el("span", { className: "cf-text" }, el("span", { className: "cf-name", textContent: name }),
        el("span", { className: "cf-range", textContent: `${t(`chOther_${c.other}`)} · ${t("chKept")}` })));
    }
    const v = view(c, name);
    const title = el("span", { className: "cf-name", textContent: name });
    const full = button("full", "chFull", name, () => openFull(c)), edit = button("edit", "chEdit", name, () => setTimeout(() => startEdit(c))), trash = c.canDelete ? button("trash", "chDel", name, () => remove(c)) : null;
    v.rename = () => { // tytuł z komórki zmienia się razem z nią
      const now = chartName(c);
      if (now === title.textContent) return;
      title.textContent = now;
      v.plot.setAttribute("aria-label", plotLabel(c, now));
      full.setAttribute("aria-label", t("chFull", { name: now }));
      edit.setAttribute("aria-label", t("chEdit", { name: now }));
      trash?.setAttribute("aria-label", t("chDel", { name: now }));
    };
    views.push(v);
    const li = el("li", { className: "ch-card" },
      el("div", { className: "ch-head" }, el("span", { className: "cf-text" }, title, el("span", { className: "cf-range", textContent: `${kindName(c)} · ${where}` })), full, edit, ...(trash ? [trash] : [])),
      ...(c.series.some(isLost) && !c.series.every(isLost) ? [el("p", { className: "cf-where is-off", textContent: t("chLostSome") })] : []),
      v.plot, v.read);
    li.dataset.chart = c.path;
    return li;
  }
  /** @type {View | null} */
  let full = null;
  async function openFull(/** @type {SwbChart} */ c) {
    const v = full = view(c, chartName(c));
    const fit = () => (v.height = Math.max(200, Math.min(innerHeight - 210, 720))); // nagłówek okna i odczyt pod wykresem
    const turn = () => { fit(); draw(v); };
    fit();
    addEventListener("resize", turn);
    await appDialog({ title: chartName(c), content: el("div", {}, v.plot, v.read), className: "ch-dialog", actions: [] });
    removeEventListener("resize", turn);
    sizes.unobserve(v.plot);
    full = null;
  }

  // ── całość ───────────────────────────────────────────────────────────────────
  // .ods, .xlsb i .numbers to też ZIP, ale bez arkuszy w XML-u Excela
  const isXlsx = () => !!originalFileBytes && originalFileBytes[0] === 0x50 && originalFileBytes[1] === 0x4b && !/^(?:ods|xlsb|numbers)$/i.test(workbook?.bookType || currentFileName.split(".").pop() || "");
  function build() {
    if (!body) return;
    sizes.disconnect();
    views = [];
    preview = null;
    ready = null;
    shownArea = drawnFor = "";
    if (!workbook || !isXlsx()) {
      body.replaceChildren(el("p", { className: "cf-note", id: "chNoFile", textContent: t(workbook ? "chNotXlsx" : "cfNoFile") }));
      return;
    }
    const cards = (charts || []).map(card);
    const scroller = body.closest(".sidebar-scroll"), top = scroller?.scrollTop || 0;
    const asking = !failed && !form.edit && (form.open || (charts && !charts.length)); // nie wiadomo, co jest w arkuszu: nic nie dopisujemy
    body.replaceChildren(
      ...(failed ? [el("p", { className: "cf-note", id: "chReadFail", textContent: t("chReadFail") })] : []),
      ...(asking ? [buildForm()] : charts && !failed ? [el("button", { type: "button", className: "btn", id: "chNew", textContent: t("chNewTitle"), onclick: () => setTimeout(() => { form.open = true; build(); byId("chForm")?.scrollIntoView({ block: "nearest" }); /** @type {HTMLElement | null} */ (body.querySelector("input:checked"))?.focus({ preventScroll: true }); }) })] : []),
      el("div", { className: "field-subtitle", id: "chListTitle", textContent: !charts ? t("chLoading") : charts.length ? t("chListTitle", { n: charts.length }) : "" }),
      el("p", { className: "cf-note hidden", id: "chNote" }),
      el("ul", { className: "cf-list ch-list", id: "chList" }, ...cards));
    redraw();
    if (scroller) scroller.scrollTop = top; // przed narysowaniem lista była krótsza i przewinięcie się cofało
  }
  function redraw() {
    if (!body?.querySelector("#chList")) return;
    const hiddenRows = typeof fcFilter !== "undefined" && fcFilter.wb === workbook ? fcFilter.rows.get(currentSheetName)?.size || 0 : 0;
    const sorted = !!sortState.col;
    const key = JSON.stringify([sheetDataStamp, [...(typeof fcFilter !== "undefined" ? fcFilter.rows.values() : [])].map((s) => [...s].reduce((/** @type {number} */ h, /** @type {number} */ r) => (h * 31 + r) | 0, s.size)), isDark(), sorted, views.length]);
    if (key !== drawnFor) {
      drawnFor = key;
      const note = byId("chNote");
      note.textContent = [hiddenRows ? t("chFiltered") : "", sorted ? t("chSorted") : ""].filter(Boolean).join(" ");
      note.classList.toggle("hidden", !note.textContent);
      for (const v of views) { v.rename?.(); draw(v); }
      if (full) draw(full);
    }
    syncForm();
  }
  async function load() {
    const bytes = originalFileBytes, sheet = currentSheetName;
    /** @type {(SwbChart | SwbChartOther)[]} */
    let found = [];
    let broken = false;
    try { found = await list(); }
    catch (err) { broken = true; log(`Wykresy: nie udało się odczytać (${/** @type {any} */ (err)?.message || err})`, "error"); }
    if (bytes !== originalFileBytes || sheet !== currentSheetName) return; // w międzyczasie inny plik albo arkusz
    charts = found;
    const c = editing();
    if (form.edit && (!c || JSON.stringify(c) !== form.from.chart)) form = fresh(); // Cofnij albo inna zmiana ruszyła poprawiany wykres
    failed = broken;
    build();
  }
  function syncNow() {
    queued = false;
    if (!isVisible()) return;
    const key = [swbFileId, currentSheetName, currentLang, !!workbook].join("\u0000");
    if (key !== shownFor || shownBytes !== originalFileBytes) {
      if (key.split("\u0000").slice(0, 2).join() !== shownFor.split("\u0000").slice(0, 2).join()) { form = fresh(); charts = null; }
      shownFor = key;
      shownBytes = originalFileBytes;
      if (!charts) build();
      load();
      return;
    }
    redraw();
  }
  /** Komórki, zaznaczenie, filtr, arkusz albo język się zmieniły; zamknięty panel nic nie liczy. */
  function sync() {
    if (queued || !isVisible()) return;
    queued = true;
    requestAnimationFrame(syncNow);
  }
  sync.flush = () => { shownArea = ""; syncForm(); };
  if (panel) {
    panel.addEventListener("toggle", sync);
    new MutationObserver(sync).observe(document.documentElement, { attributes: true, attributeFilter: ["class", "data-theme"] });
  }
  return { sync, list, paper, nameOf: chartName };
})();
