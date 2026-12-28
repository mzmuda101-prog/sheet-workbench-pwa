// @ts-check
// Sheet/workbook insights and analytical helpers.

// ===========================================================================
// Leniwe renderowanie paneli analiz (perf)
// ---------------------------------------------------------------------------
// Każde szybkie szukanie / filtrowanie odpalało PEŁNĄ kaskadę renderów analiz
// (agregacje, czas trwania, profile kolumn…), nawet gdy ich panel <details> był
// zwinięty i niewidoczny. Na słabszym rdzeniu (np. iPad) to dawało odczuwalne
// zacięcie. Tu: gdy panel jest zwinięty, pomijamy ciężki render i oznaczamy go
// „brudnym". Brudne panele dorenderowują się:
//   1) leniwie w bezczynności (requestIdleCallback) — „bezpieczna nadwyżka",
//      żeby ktoś szybko przewijający otworzył panel już gotowy,
//   2) natychmiast w momencie rozwinięcia panelu (gwarancja świeżości).
// Render WIDOCZNEJ tabeli (renderActiveTable) nie jest odraczany.
const ANALYSIS_PANELS = {
  insights:    { panelId: "panel-workbench-analysis",   fn: () => renderInsights(),              dirty: true },
  inspector:   { panelId: "panel-sheet-inspector",      fn: () => renderSheetInspectorSummary(), dirty: true },
  sections:    { panelId: "panel-sheet-inspector",      fn: () => renderSections(),              dirty: true },
  columns:     { panelId: "panel-sheet-inspector",      fn: () => renderColumnProfiles(),        dirty: true },
  repeating:   { panelId: "panel-sheet-inspector",      fn: () => renderRepeatingBlocks(),       dirty: true },
  duration:    { panelId: "panel-sheet-inspector",      fn: () => renderDurationAnalysis(),      dirty: true, heavy: true },
  aggregation: { panelId: "panel-aggregation-workbench", fn: () => renderAggregationWorkbench(),  dirty: true, heavy: true },
  monthly:     { panelId: "panel-monthly-summary",      fn: () => renderMonthlySummary(),        dirty: true },
  validation:  { panelId: "panel-validation",           fn: () => renderValidation(),            dirty: true, heavy: true },
  kpi:         { panelId: "panel-kpi-extractor",        fn: () => renderKpiExtractor(),          dirty: true, heavy: true },
  formulas:    { panelId: "panel-formula-workbench",    fn: () => renderFormulaWorkbench(),      dirty: true, heavy: true },
};
// Pola dopisywane w trakcie: seen / rows = z jakich danych (sheetDataStamp) i wierszy (viewRows) jest treść panelu,
// failed = ostatnie rysowanie się nie udało (treść jest stara, więc zostaje przygaszona), cost = ile ms trwało ostatnie rysowanie, kept = wybór człowieka, którego chwilowo nie da się pokazać.
let forcingAnalysisRender = false; // true = renderuj mimo zwiniętego panelu (prewarm / rozwinięcie)
let analysisPrewarmHandle = null;

function analysisPanelIsOpen(panelId) {
  const el = /** @type {HTMLDetailsElement | null} */ (document.getElementById(panelId));
  if (!el) return true; // brak panelu (nietypowy layout) → renderuj normalnie
  return el.open && (isSidebarOpen() || !el.closest(".sidebar")); // rozwinięty w schowanej szufladzie = niewidoczny
}

// Zwraca true = render odroczony (panel zwinięty) i należy przerwać funkcję.
function deferAnalysis(key) {
  const meta = ANALYSIS_PANELS[key];
  if (!meta) return false;
  if (forcingAnalysisRender || analysisPanelIsOpen(meta.panelId)) {
    meta.dirty = false;
    meta.failed = false;
    meta.draws = (meta.draws || 0) + 1;
    meta.seen = sheetDataStamp;
    meta.rows = viewRows;
    return false;
  }
  meta.dirty = true;
  scheduleAnalysisPrewarm();
  return true;
}

function runAnalysisPrewarm(deadline) {
  if (!isSidebarOpen()) return; // schowana szuflada: nic nie liczymy na zapas, ruszy po jej otwarciu (setSidebarOpen)
  forcingAnalysisRender = true;
  try {
    for (const key of Object.keys(ANALYSIS_PANELS)) {
      const meta = ANALYSIS_PANELS[key];
      if (!meta.dirty) continue;
      // Ciężkich analiz (duration/aggregation) NIE liczymy w tle dla zwiniętych paneli:
      // potrafią same w sobie zająć >1s (duration robi inference z wielokrotnym buildRows),
      // tworząc długie zadanie tuż po wczytaniu pliku — to dominował koszt startu na mobile.
      // Zostają „dirty" i policzą się leniwie przy pierwszym otwarciu panelu
      // (renderDirtyAnalysesForPanel), gdzie użytkownik świadomie czeka na ten widok.
      if (meta.heavy) continue;
      // Budżet czasu bezczynności: jeśli się kończy, dokończ w następnej turze,
      // żeby nie konkurować z przewijaniem/dotykiem na słabszym urządzeniu.
      if (deadline && typeof deadline.timeRemaining === "function" && deadline.timeRemaining() < 4) {
        scheduleAnalysisPrewarm();
        break;
      }
      runAnalysis(key);
    }
  } finally {
    forcingAnalysisRender = false;
  }
}

function scheduleAnalysisPrewarm() {
  if (analysisPrewarmHandle != null) return;
  const lowPower = typeof IS_LOW_POWER !== "undefined" && IS_LOW_POWER;
  const ric = window.requestIdleCallback;
  const start = () => {
    analysisPrewarmHandle = null;
    if (ric) ric((dl) => runAnalysisPrewarm(dl), { timeout: 2000 });
    else runAnalysisPrewarm(null);
  };
  // Na słabszych urządzeniach odczekaj dłużej, by nie wchodzić w drogę interakcji.
  analysisPrewarmHandle = window.setTimeout(start, lowPower ? 600 : 120);
}

// Rozwinięcie panelu — dorenderuj TYLKO te analizy, które są „brudne" (pominięte gdy
// panel był zwinięty albo nieaktualne po filtrze/edycji). Bez sprawdzania `dirty` ciężkie
// analizy (duration ~1,9s) przeliczały się przy KAŻDYM otwarciu, blokując animację
// rozsuwania panelu. Zwraca true, jeśli faktycznie coś policzono (są brudne panele) —
// wołający może wtedy odroczyć render, by nie zacinać animacji otwarcia.
function panelHasDirtyAnalyses(panelId) {
  for (const key of Object.keys(ANALYSIS_PANELS)) {
    const meta = ANALYSIS_PANELS[key];
    if (meta.panelId === panelId && meta.dirty) return true;
  }
  return false;
}

// Natychmiastowy placeholder „Liczę…" dla ciężkich, brudnych analiz danego panelu.
// Wołany SYNCHRONICZNIE przy otwarciu (przed odroczonym liczeniem), żeby panel nie był
// pusty przez ~1–2s i nie wyglądał jakby się „nie otworzył" (zwłaszcza panel agregacji,
// który ma wyłącznie własną treść). Pokazujemy tylko gdy kontener jest pusty — nie
// nadpisujemy istniejącego wyniku przy ponownym liczeniu po zmianie danych.
function showHeavyComputingHint(panelId) {
  document.getElementById(panelId)?.setAttribute("aria-busy", "true"); // treść sprzed zmiany danych — przygaszona do przeliczenia
  for (const key of Object.keys(ANALYSIS_PANELS)) {
    const meta = ANALYSIS_PANELS[key];
    if (meta.panelId !== panelId || !meta.heavy || !meta.dirty) continue;
    const el = key === "aggregation" ? aggregationWorkbenchSummaryEl
      : key === "duration" ? durationAnalysisSummaryEl
      : null;
    if (el && !el.children.length) {
      try { el.appendChild(createEmptyInsight(t("analysisComputing"))); } catch (_) {}
    }
  }
}

function renderDirtyAnalysesForPanel(panelId) {
  for (const key of Object.keys(ANALYSIS_PANELS)) {
    if (ANALYSIS_PANELS[key].panelId === panelId && ANALYSIS_PANELS[key].dirty) runAnalysis(key);
  }
  if (!analysisFailed(panelId)) document.getElementById(panelId)?.removeAttribute("aria-busy");
}

// Panel właśnie się pokazał (rozwinięty albo otwarta szuflada): policz to, co pominięto, gdy był niewidoczny.
// Najpierw „Liczę…” i klatka rysowania, potem liczenie — ciężka analiza nie zacina animacji otwarcia.
function renderShownAnalyses(panelId) {
  if (!analysisPanelIsOpen(panelId) || !panelHasDirtyAnalyses(panelId)) return;
  showHeavyComputingHint(panelId);
  requestAnimationFrame(() => requestAnimationFrame(() => {
    if (analysisPanelIsOpen(panelId)) renderDirtyAnalysesForPanel(panelId);
  }));
}

// Nieudane rysowanie: kolejna próba po następnej zmianie danych albo po ponownym otwarciu panelu.
function markAnalysisFailed(key) {
  const meta = ANALYSIS_PANELS[key];
  meta.failed = meta.dirty = true;
  if (analysisPanelIsOpen(meta.panelId)) document.getElementById(meta.panelId)?.setAttribute("aria-busy", "true");
}
const analysisFailed = (panelId) => Object.values(ANALYSIS_PANELS).some((m) => m.panelId === panelId && m.failed);

// ── Panele po zmianie danych ─────────────────────────────────────────────────
// Ta sama zasada co przy sumach w pasku (scheduleColumnProfiles): wpis tylko oznacza otwarte panele jako nieaktualne
// (aria-busy, stare liczby przygaszone), a liczenie rusza po przerwie w pracy, jeden panel na zadanie. Im droższy panel,
// tym dłuższa przerwa, żeby pisanie wiersz za wierszem na nie nie czekało. Zwinięte policzą się przy otwarciu.
const STALE_WAIT_MAX_MS = 2500;
let staleTimer = 0;
let staleSince = 0;  // ostatnia zmiana danych
let handsAt = 0;     // ostatni klawisz albo dotyk
for (const type of ["keydown", "input", "pointerdown"]) {
  document.addEventListener(type, (e) => {
    handsAt = performance.now();
    if (type === "input" && e.target instanceof HTMLInputElement && e.target.closest(".panel")) typedInPanel.add(e.target);
  }, { capture: true, passive: true });
}
/** @type {WeakSet<Element>} pola paneli z tekstem, którego panel może jeszcze nie znać (np. szukajka wyników przed Enterem) */
const typedInPanel = new WeakSet();

const analysisIsStale = (meta) => meta.seen !== undefined && meta.seen !== sheetDataStamp;

function scheduleAnalyses() {
  staleSince = performance.now();
  if (staleTimer) return;
  for (const meta of Object.values(ANALYSIS_PANELS)) {
    if (!analysisIsStale(meta)) continue;
    if (analysisPanelIsOpen(meta.panelId)) document.getElementById(meta.panelId)?.setAttribute("aria-busy", "true");
    else meta.dirty = true;
  }
  staleTimer = window.setTimeout(runStaleAnalyses, COLUMN_PROFILES_DELAY_MS);
}

function runStaleAnalyses() {
  staleTimer = 0;
  const stale = [];
  const busy = new Set();
  for (const [key, meta] of Object.entries(ANALYSIS_PANELS)) {
    if (!analysisIsStale(meta)) continue;
    if (!analysisPanelIsOpen(meta.panelId)) { meta.dirty = true; continue; }
    stale.push(key);
    busy.add(meta.panelId);
  }
  for (const { panelId } of Object.values(ANALYSIS_PANELS)) if (!busy.has(panelId) && !analysisFailed(panelId)) document.getElementById(panelId)?.removeAttribute("aria-busy");
  if (!stale.length) return;
  busy.forEach((id) => document.getElementById(id)?.setAttribute("aria-busy", "true")); // także otwarte przed chwilą
  // profile kolumn liczą się osobno, po kawałku — te dwa rysunki tylko je pokazują
  const ready = stale.filter((key) => !(columnProfilesTimer && (key === "inspector" || key === "columns"))
    && panelInHand(ANALYSIS_PANELS[key].panelId) !== Infinity); // panel trzymany w ręku nie wstrzymuje pozostałych
  const key = ready.sort((a, b) => (ANALYSIS_PANELS[a].cost || 0) - (ANALYSIS_PANELS[b].cost || 0))[0];
  let wait = 50;
  if (key) {
    const { panelId } = ANALYSIS_PANELS[key];
    // ostatni koszt bywa zaniżony (panel narysowany z gotowych danych), więc duży arkusz zawsze czeka dłużej
    const cost = Math.max(ANALYSIS_PANELS[key].cost || 0, baseRows.length * currentHeaders.length / 1000);
    const calm = performance.now() - Math.max(staleSince, handsAt);
    wait = Math.max(COLUMN_PROFILES_DELAY_MS, Math.min(STALE_WAIT_MAX_MS, cost * 3), panelInHand(panelId)) - calm;
    if (wait <= 0 && !(typeof swbVirt !== "undefined" && swbVirt.isScrolling && swbVirt.isScrolling())) {
      runAnalysis(key);
      wait = 0;
    } else wait = Math.min(300, Math.max(50, wait));
  }
  staleTimer = window.setTimeout(runStaleAnalyses, wait);
}

// Ile ms spokoju potrzebuje panel, w którym człowiek właśnie coś robi (przerysowanie zabrałoby mu to spod palca).
function panelInHand(panelId) {
  const panel = document.getElementById(panelId);
  const el = document.activeElement;
  if (panel?.matches(":active")) return Infinity;
  if (!panel || !el || !panel.contains(el)) return 0;
  if (el instanceof HTMLSelectElement) {
    try { return el.matches(":open") ? Infinity : 0; } catch { return 8000; } // starsza przeglądarka nie mówi, czy lista jest rozwinięta
  }
  return el instanceof HTMLInputElement && !el.readOnly ? 1500 : 0;
}

// Odświeżenie całego widoku (filtr, sortowanie, język, wynik formuły): te same wiersze ze zmienionymi danymi idą kolejką wyżej.
function refreshAnalysis(key) {
  const meta = ANALYSIS_PANELS[key];
  if (!analysisPanelIsOpen(meta.panelId)) meta.fn(); // sam oznaczy się jako brudny (deferAnalysis)
  else if (analysisIsStale(meta) && meta.rows === viewRows) scheduleAnalyses();
  else runAnalysis(key);
}

// Rysuje panel, nie zabierając człowiekowi tego, co w nim ustawił, wpisał i przewinął.
function runAnalysis(key) {
  const meta = ANALYSIS_PANELS[key];
  const restore = rememberPanel(document.getElementById(meta.panelId));
  const settings = rememberAnalysisSettings(key);
  const was = forcingAnalysisRender;
  const t0 = performance.now();
  const draws = meta.draws || 0;
  forcingAnalysisRender = true;
  try { meta.fn(); } catch (err) {
    // Wyjęcie pola z niezatwierdzoną liczbą zatwierdza ją i rysuje panel jeszcze raz w środku tego rysowania.
    // Zewnętrzne wtedy pada, ale panel jest już kompletny i świeży.
    if ((meta.draws || 0) <= draws + 1) {
      console.error(`Panel ${key}`, err); // jeden panel nie psuje pozostałych
      markAnalysisFailed(key);
    }
  } finally { forcingAnalysisRender = was; }
  meta.cost = performance.now() - t0;
  settings();
  restore();
}

// Kolumna wybrana w panelu bywa na chwilę nie do użycia (wyczyszczone daty, filtr) i panel bierze wtedy domyślną.
// Wybór człowieka czeka w meta.kept i wraca, gdy kolumna znów się nadaje — chyba że sam w tym czasie coś zmienił.
const ANALYSIS_CHOICES = {
  aggregation: { state: () => aggregationWorkbenchState, fields: ["groupBy", "groupBy2", "groupBy3", "measures", "aggregation", "sourceMode"] },
  monthly: { state: () => monthlySummaryState, fields: ["dateCols", "measureCols"] },
};
function rememberAnalysisSettings(key) {
  const choice = ANALYSIS_CHOICES[key];
  if (!choice) return () => {};
  if (key === "monthly") forgetOldMonthlyCols();
  const meta = ANALYSIS_PANELS[key];
  const read = () => JSON.stringify(choice.fields.map((f) => choice.state()[f]));
  const place = [currentSheetName, currentHeaderRow, ...currentHeaders].join("\u001f");
  const { kept } = meta;
  if (kept && kept.wb === workbook && kept.place === place && kept.got === read()) {
    JSON.parse(kept.wanted).forEach((v, i) => { choice.state()[choice.fields[i]] = v; });
  }
  const wanted = read();
  return () => { meta.kept = read() === wanted ? null : { wb: workbook, place, wanted, got: read() }; };
}

function rememberPanel(panel) {
  if (!panel) return () => {};
  // karty wyników mają takie same kontrolki, więc rozróżnia je tytuł karty
  const idOf = (el) => `${el.tagName}|${el.className}|${JSON.stringify({ ...el.dataset })}|${el.closest(".aggregation-item")?.querySelector(".duration-person-title")?.textContent ?? ""}`;
  const find = (id) => [...panel.querySelectorAll("input, select, button, summary")].find((el) => idOf(el) === id);
  const scrolled = [document.querySelector(".sidebar-scroll") || document.querySelector(".sidebar"), ...panel.querySelectorAll(".panel-body, .panel-body > div")]
    .filter((el) => el && el.scrollTop > 0).map((el) => /** @type {[Element, number]} */ ([/** @type {Element} */ (el), /** @type {Element} */ (el).scrollTop]));
  const active = panel.contains(document.activeElement) ? /** @type {any} */ (document.activeElement) : null;
  const activeId = active && idOf(active);
  const caret = active instanceof HTMLInputElement && active.type === "text" ? [active.selectionStart, active.selectionEnd] : null;
  const typed = [...panel.querySelectorAll("input")].filter((el) => typedInPanel.has(el)).map((el) => ({ el, id: idOf(el), value: el.value }));
  const notes = panel.querySelector(".similar-names-note");
  const notesOpen = notes instanceof HTMLDetailsElement ? notes.open : null;
  return () => {
    typed.forEach(({ el, id, value }) => {
      const now = /** @type {HTMLInputElement | undefined} */ (el.isConnected ? undefined : find(id));
      if (!now || now.value === value) return;
      now.value = value;
      typedInPanel.add(now);
      // podmienione pole nie wyśle samo „change”, a bez niego wpisana liczba tylko by wyglądała na przyjętą
      now.addEventListener("blur", () => now.dispatchEvent(new Event("change", { bubbles: true })), { once: true });
    });
    const again = panel.querySelector(".similar-names-note");
    if (notesOpen !== null && again instanceof HTMLDetailsElement) again.open = notesOpen;
    if (active && !active.isConnected) {
      const now = /** @type {any} */ (find(activeId));
      now?.focus({ preventScroll: true });
      if (now && caret) now.setSelectionRange(caret[0], caret[1]);
    }
    scrolled.forEach(([el, top]) => { el.scrollTop = top; });
  };
}

function makeHeadersUnique(headers) {
  const seen = new Map();
  return headers.map((header, index) => {
    const base = String(header || t("colFallback", { n: index + 1 })).trim() || t("colFallback", { n: index + 1 });
    const count = seen.get(base) || 0;
    seen.set(base, count + 1);
    return count ? `${base} (${count + 1})` : base;
  });
}

function formatPercent(part, total) {
  if (!total) return "0%";
  return `${Math.round((part / total) * 100)}%`;
}

function createEmptyInsight(text) {
  const el = document.createElement("div");
  el.className = "insight-empty";
  el.textContent = text;
  return el;
}

function renderInsightList(container, items, emptyText) {
  if (!container) return;
  container.replaceChildren();
  if (!items || !items.length) {
    container.appendChild(createEmptyInsight(emptyText));
    return;
  }
  items.forEach((item) => {
    const row = document.createElement("div");
    row.className = `insight-item${item.tone ? ` ${item.tone}` : ""}`;

    const label = document.createElement("div");
    label.className = "insight-label";
    label.textContent = item.label;

    const value = document.createElement("div");
    value.className = "insight-value";
    value.textContent = item.value;

    row.appendChild(label);
    row.appendChild(value);
    container.appendChild(row);
  });
}

function renderInsightFlags(items) {
  if (!insightFlagsEl) return;
  insightFlagsEl.replaceChildren();
  if (!items || !items.length) {
    insightFlagsEl.appendChild(createEmptyInsight(t("noInsightFlags")));
    return;
  }
  items.forEach((item) => {
    const badge = document.createElement("div");
    badge.className = `insight-flag${item.tone ? ` ${item.tone}` : ""}`;
    badge.textContent = item.label;
    insightFlagsEl.appendChild(badge);
  });
}

function cleanSectionLabel(value) {
  return String(value ?? "").replace(/\s+/g, " ").trim();
}

function formatColRange(startColAbs, endColAbs = startColAbs) {
  const start = XLSX.utils.encode_col(startColAbs);
  const end = XLSX.utils.encode_col(endColAbs);
  return start === end ? start : `${start}:${end}`;
}

function getCellDisplayText(sheet, rowAbs, colAbs) {
  if (!sheet) return "";
  const ref = XLSX.utils.encode_cell({ r: rowAbs, c: colAbs });
  const cell = sheet[ref];
  if (!cell) return "";
  return cleanSectionLabel(cell.w ?? cell.v ?? "");
}

function inferSectionKindLabel(kind) {
  if (kind === "table") return t("secKindTable");
  if (kind === "group") return t("secKindGroup");
  if (kind === "candidate") return t("secKindCandidate");
  if (kind === "subheader") return t("secKindSubheader");
  return t("secKindLayout");
}

function addSection(sections, seen, entry) {
  if (!entry || !entry.label) return;
  const key = `${entry.kind}|${entry.label}|${entry.rowIndex0 ?? ""}|${entry.headerRow ?? ""}|${entry.colIndex ?? ""}`;
  if (seen.has(key)) return;
  seen.add(key);
  sections.push(entry);
}

let sectionsStamp = -1; // sheetDataStamp, z którego są currentSections
function ensureSectionsFresh() {
  const sheet = workbook && workbook.Sheets[currentSheetName];
  if (sectionsStamp === sheetDataStamp || !sheet || !currentHeaders.length) return;
  currentSections = detectSections(sheet, currentHeaderRow, { headers: dcBaseHeaders(), merges: currentMerges, startCol: currentStartCol });
}

function detectSections(sheet, headerRow, data) {
  sectionsStamp = sheetDataStamp;
  if (!sheet || !data || !data.headers || !data.headers.length) return [];
  const range = XLSX.utils.decode_range(sheet["!ref"]);
  const sections = [];
  const seen = new Set();
  const headerAbsRow = headerRow - 1;

  addSection(sections, seen, {
    kind: "table",
    label: t("secTableData"),
    meta: t("secMetaHeader", { row: headerRow, cols: formatColRange(data.startCol || 0, (data.startCol || 0) + data.headers.length - 1) }),
    tone: "info",
    action: "scroll-top",
  });

  const scanHeaderMax = Math.min(range.e.r, range.s.r + 7);
  for (let r = range.s.r; r <= scanHeaderMax; r++) {
    const texts = [];
    let filled = 0;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const txt = getCellDisplayText(sheet, r, c);
      if (!txt) continue;
      filled += 1;
      if (texts.length < 3) texts.push(txt);
    }
    if (filled < 2) continue;
    addSection(sections, seen, {
      kind: "candidate",
      label: r + 1 === headerRow ? t("secCurrentHeaderRow", { row: r + 1 }) : t("secPossibleHeaderRow", { row: r + 1 }),
      meta: texts.join(" • "),
      tone: r + 1 === headerRow ? "info" : "",
      action: r + 1 === headerRow ? "scroll-top" : "set-header",
      headerRow: r + 1,
    });
  }

  const merges = Array.isArray(data.merges) ? data.merges : [];
  merges
    .filter((merge) => merge && merge.s && merge.e)
    .sort((a, b) => (a.s.r - b.s.r) || (a.s.c - b.s.c))
    .forEach((merge) => {
      const colspan = merge.e.c - merge.s.c + 1;
      if (colspan < 2) return;
      const label = getCellDisplayText(sheet, merge.s.r, merge.s.c);
      if (!label) return;
      const isAboveHeader = merge.s.r < headerAbsRow;
      const overlapsTable = merge.e.c >= (data.startCol || 0) && merge.s.c <= (data.startCol || 0) + data.headers.length - 1;
      if (!isAboveHeader && !overlapsTable) return;
      addSection(sections, seen, {
        kind: "group",
        label,
        meta: t("secMetaRowCols", { row: merge.s.r + 1, cols: formatColRange(merge.s.c, merge.e.c) }),
        tone: isAboveHeader ? "" : "info",
        action: overlapsTable ? "scroll-col" : "set-header",
        colIndex: Math.max(0, merge.s.c - (data.startCol || 0)),
        headerRow: merge.s.r + 1,
      });
    });

  baseRows
    .filter((row) => row && row.isSubheader)
    .slice(0, 8)
    .forEach((row) => {
      const firstText = row.values.find((value) => typeof value === "string" && cleanSectionLabel(value));
      if (!firstText) return;
      addSection(sections, seen, {
        kind: "subheader",
        label: cleanSectionLabel(firstText),
        meta: t("secMetaDataRow", { row: row.rowIndex0 + 1 }),
        tone: "",
        action: "scroll-row",
        rowIndex0: row.rowIndex0,
      });
    });

  return sections.slice(0, 14);
}

function renderSections() {
  if (deferAnalysis("sections")) return;
  ensureSectionsFresh();
  if (!sectionNavigatorEl) return;
  sectionNavigatorEl.replaceChildren();
  if (!currentSections.length) {
    sectionNavigatorEl.appendChild(createEmptyInsight(t("sectionsEmpty")));
    return;
  }

  currentSections.forEach((section, index) => {
    const item = document.createElement("div");
    item.className = `section-nav-item${section.tone ? ` ${section.tone}` : ""}`;

    const top = document.createElement("div");
    top.className = "section-nav-top";

    const title = document.createElement("div");
    title.className = "section-nav-title";
    title.textContent = section.label;

    const kind = document.createElement("div");
    kind.className = "section-nav-kind";
    kind.textContent = inferSectionKindLabel(section.kind);

    top.appendChild(title);
    top.appendChild(kind);

    const meta = document.createElement("div");
    meta.className = "section-nav-meta";
    meta.textContent = section.meta || t("secFallback");

    const actions = document.createElement("div");
    actions.className = "section-nav-actions";

    const primary = document.createElement("button");
    primary.className = "btn ghost btn-sm";
    primary.type = "button";
    primary.dataset.sectionIndex = String(index);
    primary.dataset.sectionAction = section.action || "scroll-top";
    primary.textContent = section.action === "set-header" ? t("secSetHeader") : t("secJump");
    actions.appendChild(primary);

    item.appendChild(top);
    item.appendChild(meta);
    item.appendChild(actions);
    sectionNavigatorEl.appendChild(item);
  });
}

function renderSheetInspectorSummary() {
  if (deferAnalysis("inspector")) return;
  ensureSectionsFresh();
  ensureColumnProfilesFresh(); // flaggedProfiles/topProfile mają odzwierciedlać filtr
  if (!sheetInspectorSummaryEl) return;
  sheetInspectorSummaryEl.replaceChildren();

  if (!currentHeaders.length || !baseRows.length) {
    sheetInspectorSummaryEl.appendChild(createEmptyInsight(t("sheetSummaryEmpty")));
    return;
  }

  const blockCount = currentRepeatingBlocks.reduce((sum, group) => sum + (Array.isArray(group.blocks) ? group.blocks.length : 0), 0);
  const flaggedProfiles = currentColumnProfiles.filter((profile) => Array.isArray(profile.flags) && profile.flags.length).length;
  /** @type {{ label: any, value: string, tone?: string, wide?: boolean }[]} */
  const chips = [
    { label: t("inspColumns"), value: String(currentHeaders.length) },
    { label: t("inspChipSections"), value: String(currentSections.length), tone: currentSections.length ? "" : "info" },
    { label: t("inspChipBlocks"), value: String(blockCount), tone: blockCount ? "info" : "" },
    { label: t("inspChipFlagged"), value: String(flaggedProfiles), tone: flaggedProfiles ? "warning" : "" },
  ];

  const topProfile = currentColumnProfiles[0];
  if (topProfile) {
    chips.push({
      label: t("inspTopSignal"),
      value: topProfile.flags.length ? `${topProfile.header} • ${t("profFlag_" + topProfile.flags[0])}` : `${topProfile.header} • ${t("profType_" + topProfile.type)}`,
      tone: topProfile.flags.length ? "warning" : "info",
      wide: true,
    });
  }

  chips.forEach((chip) => {
    const item = document.createElement("div");
    item.className = `sheet-inspector-chip${chip.tone ? ` ${chip.tone}` : ""}${chip.wide ? " wide" : ""}`;

    const label = document.createElement("div");
    label.className = "sheet-inspector-chip-label";
    label.textContent = chip.label;

    const value = document.createElement("div");
    value.className = "sheet-inspector-chip-value";
    value.textContent = chip.value;

    item.appendChild(label);
    item.appendChild(value);
    sheetInspectorSummaryEl.appendChild(item);
  });

  const actions = document.createElement("div");
  actions.className = "sheet-inspector-actions";

  const suggestedHeader = currentSections.find((section) => section.action === "set-header" && section.headerRow && section.headerRow !== currentHeaderRow);
  if (suggestedHeader) {
    const btn = document.createElement("button");
    btn.className = "btn ghost btn-sm";
    btn.type = "button";
    btn.dataset.inspectorAction = "set-header";
    btn.dataset.inspectorHeaderRow = String(suggestedHeader.headerRow);
    btn.textContent = t("inspSetHeaderRow", { row: suggestedHeader.headerRow });
    actions.appendChild(btn);
  }

  if (canUseLongView()) {
    const btn = document.createElement("button");
    btn.className = "btn ghost btn-sm";
    btn.type = "button";
    btn.dataset.inspectorAction = "toggle-long";
    btn.textContent = tableViewMode === "long" ? t("inspBackToClassic") : t("inspSwitchToLong");
    actions.appendChild(btn);
  }

  if (topProfile) {
    const btn = document.createElement("button");
    btn.className = "btn ghost btn-sm";
    btn.type = "button";
    btn.dataset.inspectorAction = "focus-col";
    btn.dataset.profileColIndex = String(topProfile.colIdx);
    btn.textContent = t("inspJumpToCol", { header: topProfile.header });
    actions.appendChild(btn);
  }

  if (actions.childNodes.length) {
    sheetInspectorSummaryEl.appendChild(actions);
  }
}

function focusSection(section) {
  if (!section) return;
  if (section.action === "set-header" && section.headerRow) {
    if (autoHeaderRowEl) autoHeaderRowEl.checked = false;
    headerRowEl.value = String(section.headerRow);
    toast(t("sectionHeaderSet", { row: section.headerRow }), "info");
    loadBtn.click();
    return;
  }

  if (section.action === "scroll-row" && Number.isFinite(section.rowIndex0)) {
    // Nowy silnik tabeli: wiersz poza oknem DOM trzeba najpierw dorysować.
    const rowEl = tbodyEl.querySelector(`tr[data-row-index="${section.rowIndex0}"]`)
      || (typeof swbVirt !== "undefined" ? swbVirt.ensureRowByIndex0(section.rowIndex0) : null);
    if (rowEl) {
      rowEl.scrollIntoView({ behavior: "smooth", block: "center", inline: "nearest" });
      return;
    }
    toast(t("sectionOutsideLimit"), "info");
    return;
  }

  if (section.action === "scroll-col" && Number.isFinite(section.colIndex)) {
    const cells = /** @type {NodeListOf<HTMLElement>} */ (theadEl.querySelectorAll(".guide-row .guide-cell"));
    const cell = cells[section.colIndex];
    if (cell && tableWrapEl) {
      const targetLeft = Math.max(0, cell.offsetLeft - 64);
      tableWrapEl.scrollTo({ left: targetLeft, behavior: "smooth" });
      syncHorizontalScrollbar();
      return;
    }
  }

  if (tableWrapEl) {
    tableWrapEl.scrollTo({ top: 0, left: 0, behavior: "smooth" });
    syncHorizontalScrollbar();
  }
}

function parseRepeatedHeader(header) {
  const raw = cleanSectionLabel(header);
  if (!raw) return null;

  // Pattern 1: trailing digit — "Kwota1", "Wartość_2" → base="Kwota", order=1
  const trailingMatch = raw.match(/^(.*?)(\d+)$/);
  if (trailingMatch) {
    const base = cleanSectionLabel(trailingMatch[1]).replace(/[_\-.\s]+$/, "");
    const order = Number(trailingMatch[2]);
    if (base && Number.isFinite(order)) return { base, order };
  }

  // Pattern 2: middle digit — "Kw1_Kwota", "Q2_Revenue", "M3 Zysk"
  // Cyfra po krótkim prefiksie (max 6 znaków) + separator + reszta nazwy
  const middleMatch = raw.match(/^([A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{1,6})(\d+)([_\-. ].+)$/);
  if (middleMatch) {
    const prefix = middleMatch[1];
    const order = Number(middleMatch[2]);
    const suffix = middleMatch[3].replace(/^[_\-. ]+/, "");
    const base = `${prefix}_${suffix}`;
    if (Number.isFinite(order)) return { base, order };
  }

  return { base: raw, order: 1 };
}

// Czysta funkcja string->string wołana setki tysięcy razy na jedno przeliczenie
// analiz (klucze unikatów, klasyfikacja nagłówków). Memoizacja z twardym limitem,
// żeby cache nie rósł w nieskończoność przy dużych arkuszach.
const _analysisKeyCache = new Map();
const ANALYSIS_KEY_CACHE_LIMIT = 20000;

function normalizeAnalysisKey(value) {
  const raw = String(value ?? "");
  const hit = _analysisKeyCache.get(raw);
  if (hit !== undefined) return hit;
  const out = raw
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  if (_analysisKeyCache.size >= ANALYSIS_KEY_CACHE_LIMIT) _analysisKeyCache.clear();
  _analysisKeyCache.set(raw, out);
  return out;
}


// Leniwe doładowanie ciężkich analiz (duration + aggregation ~76KB) — parse dopiero
// przy pierwszym użyciu panelu. Po dograniu funkcje z analysis-heavy.js nadpisują stuby.
let _analysisHeavyPromise = null;
function ensureAnalysisHeavy() {
  if (window.__analysisHeavyLoaded) return Promise.resolve();
  if (!_analysisHeavyPromise) {
    _analysisHeavyPromise = /** @type {Promise<void>} */ (new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = `app/analysis-heavy.js?v=${APP_BUILD_VERSION}`;
      s.async = false;
      s.onload = () => { window.__analysisHeavyLoaded = true; resolve(); };
      s.onerror = () => { _analysisHeavyPromise = null; reject(new Error("analysis-heavy")); };
      document.head.appendChild(s);
    }));
  }
  return _analysisHeavyPromise;
}

function renderDurationAnalysis() {
  if (deferAnalysis("duration")) return;
  if (!window.__analysisHeavyLoaded) {
    ensureAnalysisHeavy().then(() => renderDurationAnalysis(), () => markAnalysisFailed("duration"));
  }
}

function renderAggregationWorkbench() {
  if (deferAnalysis("aggregation")) return;
  if (!window.__analysisHeavyLoaded) {
    ensureAnalysisHeavy().then(() => renderAggregationWorkbench(), () => markAnalysisFailed("aggregation"));
  }
}
function pluralizeDays(days) {
  const n = Math.abs(days);
  if (currentLang === "en") return n === 1 ? "day" : "days";
  if (n === 1) return "dzien";
  return "dni";
}

function formatDurationDays(days) {
  if (!Number.isFinite(days)) return t("durationNone");
  const rounded = Math.max(0, Math.round(days));
  const months = Math.floor(rounded / 30);
  const restDays = rounded % 30;
  const parts = [];
  if (months > 0) parts.push(`${months} ${t("durationMonthsShort")}`);
  if (restDays > 0 || !parts.length) parts.push(`${restDays} ${pluralizeDays(restDays)}`);
  return parts.join(" ");
}

function pluralizeEntityLabel(label) {
  if (label === "Osoba") return "Osoby";
  if (label === "Pracownik") return "Pracownicy";
  if (label === "Wlasciciel") return "Wlasciciele";
  return `${label}y`;
}

function computeMedian(values) {
  const nums = values.filter((value) => Number.isFinite(value)).slice().sort((a, b) => a - b);
  if (!nums.length) return null;
  const mid = Math.floor(nums.length / 2);
  if (nums.length % 2 === 1) return nums[mid];
  return (nums[mid - 1] + nums[mid]) / 2;
}

function diffDays(start, end) {
  if (!(start instanceof Date) || !(end instanceof Date)) return null;
  const a = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const b = new Date(end.getFullYear(), end.getMonth(), end.getDate());
  const ms = b.getTime() - a.getTime();
  if (!Number.isFinite(ms)) return null;
  const days = Math.round(ms / 86400000);
  return days >= 0 ? days : null;
}

function parseDurationDaysFlexible(value) {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value >= 0 ? value : null;
  }
  if (typeof value !== "string") return null;
  const text = normalizeAnalysisKey(value);
  if (!text) return null;
  const monthMatch = text.match(/(\d+(?:[.,]\d+)?)\s*(m|mies|miesiac|miesiace|miesiecy|month|months)\b/);
  const dayMatch = text.match(/(\d+(?:[.,]\d+)?)\s*(d|dzien|dni|day|days)\b/);
  if (!monthMatch && !dayMatch) {
    if (/^\d+(?:[.,]\d+)?$/.test(text)) {
      const numeric = Number(text.replace(",", "."));
      return Number.isFinite(numeric) && numeric >= 0 ? numeric : null;
    }
    return null;
  }
  const months = monthMatch ? Number(monthMatch[1].replace(",", ".")) : 0;
  const days = dayMatch ? Number(dayMatch[1].replace(",", ".")) : 0;
  const total = (months * 30) + days;
  return Number.isFinite(total) && total >= 0 ? total : null;
}

function findAnalysisColumnIndex(candidates, matchers) {
  for (const matcher of matchers) {
    const hit = candidates.find((candidate) => matcher(candidate.norm, candidate.base));
    if (hit) return hit.idx;
  }
  return -1;
}

function inferAggregationValueKind(header, profile) {
  const baseHeader = parseRepeatedHeader(header)?.base || cleanSectionLabel(header) || header;
  const norm = normalizeAnalysisKey(baseHeader);
  if (profile?.measureType === "date_range") return "duration";
  if (profile?.timeCount > 0 && profile.timeCount >= profile.nonEmptyCount / 2) return "time";
  if (profile?.dateCount > 0 || /\b(data|date|created|closed|start|end|od|do|termin|deadline)\b/.test(norm)) return "date";
  if (profile?.durationCount > 0 || norm.includes("dlugosc") || norm.includes("czas")) return "duration";
  if (profile?.numericCount > 0) return "number";
  return "text";
}

function formatAggregationMetricValue(value, kind = "number") {
  if (!Number.isFinite(value)) return t("aggregationMissing");
  if (kind === "duration") return formatDurationDays(value);
  if (kind === "time") return swbTimeText(value);
  if (kind === "date") {
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return t("aggregationMissing");
    return new Intl.DateTimeFormat(I18N[currentLang]?.locale || "pl-PL", {
      year: "numeric",
      month: "short",
      day: "2-digit",
    }).format(date);
  }
  const rounded = SwbNumberFormat.round(value, 2);
  return String(rounded).replace(".", ",");
}

function collectAggregationProfiles(model) {
  if (!model || !Array.isArray(model.headers) || !Array.isArray(model.rows)) return [];
  return model.headers.map((header, idx) => {
    const profile = {
      header,
      idx,
      nonEmptyCount: 0,
      numericCount: 0,
      timeCount: 0, // godziny i czas trwania — też liczby (numericCount)
      durationCount: 0,
      dateCount: 0,
      textCount: 0,
      timeHeader: false,
      uniqueValues: new Set(),
    };

    // Rodzaj nagłówka zależy tylko od kolumny — liczony raz, nie raz na wiersz.
    // (Wcześniej: klasyfikacja × liczba wierszy = setki tysięcy wywołań na panel.)
    let headerKind = classifyAggregationHeader(header);
    // „Sprzedaż rok” z kwotami to liczby, nie daty z 1902 roku
    if (headerKind === "time" && SWB_YEAR_END_RE.test(header) && !/^(rok|year)\b/i.test(header)
      && !swbIsYearColumn(header, model.mode === "wide" && model.headers[idx] === currentHeaders[idx] ? baseRows : model.rows, idx)) headerKind = "other";
    profile.timeHeader = headerKind === "time";

    model.rows.forEach((row) => {
      const raw = row.values?.[idx];
      const display = getDisplayValue(row, idx);
      const text = String(display ?? raw ?? "").trim();
      if (!text) return;
      profile.nonEmptyCount += 1;
      profile.uniqueValues.add(normalizeAnalysisKey(text));
      if (swbTimeValue(row, idx, raw, display) != null) {
        profile.timeCount += 1;
        profile.numericCount += 1;
        return;
      }

      // Data liczona leniwie: dla zwykłych liczb w kolumnie nie-czasowej wynik i tak
      // był odrzucany, a parseDateFlexible odpalało się raz na KAŻDĄ komórkę arkusza.
      let _asDate;
      let _asDateDone = false;
      const getAsDate = () => {
        if (!_asDateDone) {
          _asDate = parseDateFlexible(raw ?? display);
          _asDateDone = true;
        }
        return _asDate;
      };

      if ((raw instanceof Date || typeof raw === "string" || headerKind === "time") && getAsDate() instanceof Date) {
        profile.dateCount += 1;
        return;
      }

      if (typeof raw === "number" && Number.isFinite(raw)) {
        profile.numericCount += 1;
        return;
      }

      const duration = parseDurationDaysFlexible(raw ?? display);
      if (duration !== null) {
        profile.durationCount += 1;
        return;
      }

      if (getAsDate() instanceof Date) {
        profile.dateCount += 1;
        return;
      }

      profile.textCount += 1;
    });

    profile.uniqueCount = profile.uniqueValues.size;
    return profile;
  });
}

// Klasyfikacja zależy wyłącznie od tekstu nagłówka — memoizujemy, bo wołają ją
// też inne ścieżki (scoring profili, autodetekcja) wielokrotnie dla tych samych kolumn.
const _aggHeaderKindCache = new Map();
const AGG_HEADER_KIND_CACHE_LIMIT = 5000;

function classifyAggregationHeader(header) {
  const cacheKey = String(header ?? "");
  const cached = _aggHeaderKindCache.get(cacheKey);
  if (cached !== undefined) return cached;
  const kind = computeAggregationHeaderKind(header);
  if (_aggHeaderKindCache.size >= AGG_HEADER_KIND_CACHE_LIMIT) _aggHeaderKindCache.clear();
  _aggHeaderKindCache.set(cacheKey, kind);
  return kind;
}

function computeAggregationHeaderKind(header) {
  const baseHeader = parseRepeatedHeader(header)?.base || cleanSectionLabel(header) || header;
  const norm = normalizeAnalysisKey(baseHeader);
  if (/\b(id|uuid|guid|nr|lp|numer|number|no|kod|code|pesel|nip|regon|phone|telefon|email|mail)\b/.test(norm)) return "id";
  if (/\b(imie|nazwisko|osoba|pracownik|employee|person|owner|assignee|agent|user|uzytkownik|manager|opiekun)\b/.test(norm)) return "person";
  if (/\b(status|stage|etap|stan|alert|priority|priorytet|type|typ|rodzaj|category|kategoria|segment|tag)\b/.test(norm)) return "category";
  if (/\b(customer|klient|client|kontrahent|firma|company|vendor|supplier|dostawca|account)\b/.test(norm)) return "entity";
  if (/\b(product|produkt|sku|item|towar|material|usluga|service|projekt|project|task|zadanie)\b/.test(norm)) return "item";
  if (/\b(country|kraj|city|miasto|region|wojewodztwo|powiat|teren|lokalizacja|location|department|dzial|team|zespol)\b/.test(norm)) return "place";
  if (/\b(month|miesiac|week|tydzien|quarter|kwartal|year|rok|data|date|created|closed|start|end|od|do)\b/.test(norm)) return "time";
  return "other";
}

function scoreAggregationGroupProfile(profile, totalRows) {
  if (!profile || profile.nonEmptyCount <= 0) return -1000;
  const nonEmptyRatio = totalRows > 0 ? profile.nonEmptyCount / totalRows : 0;
  const uniqueRatio = profile.nonEmptyCount > 0 ? profile.uniqueCount / profile.nonEmptyCount : 1;
  const textRatio = profile.nonEmptyCount > 0 ? profile.textCount / profile.nonEmptyCount : 0;
  const dateRatio = profile.nonEmptyCount > 0 ? profile.dateCount / profile.nonEmptyCount : 0;
  const numericRatio = profile.nonEmptyCount > 0 ? profile.numericCount / profile.nonEmptyCount : 0;
  const kind = classifyAggregationHeader(profile.header);
  let score = 0;

  score += Math.min(24, nonEmptyRatio * 24);
  if (profile.uniqueCount >= 2 && profile.uniqueCount <= 80) score += 18;
  if (profile.uniqueCount >= 2 && uniqueRatio <= 0.65) score += 18;
  if (profile.uniqueCount >= 2 && uniqueRatio <= 0.25) score += 8;
  if (textRatio >= 0.5) score += 16;
  if (dateRatio >= 0.75) score -= 10;
  if (numericRatio >= 0.75) score -= 16;
  if (profile.uniqueCount <= 1) score -= 28;
  if (profile.uniqueCount > 120 || uniqueRatio > 0.9) score -= 30;
  if (profile.idx <= 4) score += 4;

  if (kind === "person") score += 34;
  if (kind === "category") score += 32;
  if (kind === "entity") score += 24;
  if (kind === "place") score += 22;
  if (kind === "item") score += uniqueRatio <= 0.8 ? 18 : 8;
  if (kind === "time") score += profile.uniqueCount <= 36 ? 10 : -8;
  if (kind === "id") score -= 42;

  return score;
}

function describeAggregationGroupProfile(profile) {
  if (!profile) return "";
  const knownKinds = ["person", "category", "entity", "place", "item", "time", "id", "other"];
  const kind = classifyAggregationHeader(profile.header);
  const kindKey = knownKinds.includes(kind) ? kind : "other";
  return t("aggGroupProfileMeta", {
    kind: t("aggGroupKind_" + kindKey),
    unique: profile.uniqueCount,
    nonEmpty: profile.nonEmptyCount,
  });
}

function detectAggregationDateRangeCandidates(model, profiles) {
  const candidates = [];
  const startRegex = /\b(od|start|data od|from|poczatek|rozpoczecie)\b/;
  const endRegex = /\b(do|end|data do|to|until|koniec|zakonczenie)\b/;

  profiles.forEach((profile, idx) => {
    if (profile.dateCount <= 0) return;
    const base = parseRepeatedHeader(model.headers[idx])?.base || cleanSectionLabel(model.headers[idx]) || model.headers[idx];
    const norm = normalizeAnalysisKey(base);
    if (!startRegex.test(norm)) return;

    let endIdx = -1;
    for (let next = idx + 1; next < profiles.length; next++) {
      if (profiles[next].dateCount <= 0) continue;
      const nextBase = parseRepeatedHeader(model.headers[next])?.base || cleanSectionLabel(model.headers[next]) || model.headers[next];
      const nextNorm = normalizeAnalysisKey(nextBase);
      if (endRegex.test(nextNorm)) {
        endIdx = next;
        break;
      }
      if (next > idx + 2) break;
    }
    if (endIdx < 0) return;

    candidates.push({
      key: `date_range:${idx}:${endIdx}`,
      label: `${model.headers[idx]} -> ${model.headers[endIdx]}`,
      kind: "duration",
      measureType: "date_range",
      startIdx: idx,
      endIdx,
      getValue: (row) => diffDays(swbDateIn(row, idx), swbDateIn(row, endIdx)),
    });
  });

  return candidates;
}

function detectAggregationMeasureCandidates(model, profiles) {
  /** @type {any[]} */
  const candidates = [{
    key: "count_rows",
    label: t("measureOccurrences"),
    kind: "count",
    measureType: "count_rows",
    getValue: () => 1,
  }];

  detectAggregationDateRangeCandidates(model, profiles).forEach((candidate) => {
    candidates.push(candidate);
  });

  profiles.forEach((profile) => {
    if (profile.nonEmptyCount <= 0) return;
    const kind = inferAggregationValueKind(profile.header, profile);
    if (profile.numericCount <= 0 && profile.durationCount <= 0 && profile.dateCount <= 0 && kind !== "text") return;
    candidates.push({
      key: `column:${profile.idx}`,
      label: profile.header,
      kind,
      measureType: "column",
      colIdx: profile.idx,
      getValue: (row) => {
        if (kind === "text") {
          const raw = row.values?.[profile.idx];
          return String(getDisplayValue(row, profile.idx) || raw || "").trim();
        }
        if (kind === "date") {
          const date = parseDateFlexible(row.values?.[profile.idx] ?? getDisplayValue(row, profile.idx));
          return date instanceof Date && !Number.isNaN(date.getTime()) ? date.getTime() : null;
        }
        const raw = row.values?.[profile.idx];
        const time = swbTimeValue(row, profile.idx, raw, getDisplayValue(row, profile.idx));
        if (time != null) return time;
        if (kind === "time") return null; // zwykła liczba albo data w kolumnie godzin to nie doby
        if (typeof raw === "number" && Number.isFinite(raw)) return raw;
        return parseDurationDaysFlexible(raw ?? getDisplayValue(row, profile.idx));
      },
      getRawText: (row) => {
        const raw = row.values?.[profile.idx];
        return String(getDisplayValue(row, profile.idx) || raw || "").trim();
      },
    });
  });

  return candidates;
}

function resolveAggregationGroupOptions(profiles) {
  const totalRows = Math.max(...profiles.map((profile) => profile.nonEmptyCount), 0);
  return profiles
    .filter((profile) => profile.nonEmptyCount > 0)
    .map((profile) => ({
      profile,
      score: scoreAggregationGroupProfile(profile, totalRows),
    }))
    .sort((a, b) => {
      if (Math.abs(b.score - a.score) > 0.001) return b.score - a.score;
      return a.profile.idx - b.profile.idx;
    })
    .map(({ profile, score }) => ({
      value: profile.header,
      label: profile.header,
      idx: profile.idx,
      score,
      meta: describeAggregationGroupProfile(profile),
    }));
}

function chooseDefaultAggregationGroup(groupOptions) {
  if (!groupOptions.length) return "";
  const preferred = groupOptions.find((option) => option.score >= 10);
  return (preferred || groupOptions[0]).value;
}

function chooseDefaultAggregationMeasure(measures) {
  if (!measures.length) return "count_rows";
  const dateRange = measures.find((candidate) => candidate.measureType === "date_range");
  if (dateRange) return dateRange.key;
  const duration = measures.find((candidate) => candidate.kind === "duration");
  if (duration) return duration.key;
  const date = measures.find((candidate) => candidate.kind === "date");
  if (date) return date.key;
  const numeric = measures.find((candidate) => candidate.measureType === "column" && (candidate.kind === "number" || candidate.kind === "time"));
  return numeric ? numeric.key : "count_rows";
}

function chooseDefaultAggregationMethod(measure) {
  if (!measure || measure.measureType === "count_rows") return "count";
  if (measure.kind === "text") return "count";
  if (measure.kind === "date") return "earliest";
  return "avg";
}

function resolveSelectedAggregationMeasures(measures) {
  const selectedKeys = aggregationWorkbenchState.measures.filter(Boolean);
  const seen = new Set();
  return selectedKeys
    .map((key) => measures.find((candidate) => candidate.key === key))
    .filter(Boolean)
    .filter((candidate) => {
      if (seen.has(candidate.key)) return false;
      seen.add(candidate.key);
      return true;
    });
}

function getAggregationKindFamily(kind) {
  if (kind === "date") return "date";
  if (kind === "text") return "text";
  if (kind === "count") return "count";
  return "numeric";
}

function filterCompatibleAggregationMeasures(selectedMeasures, aggregation) {
  if (!selectedMeasures.length) return [];
  if (aggregation === "count" || aggregation === "distinct") return selectedMeasures;
  if (aggregation === "earliest" || aggregation === "latest") {
    return selectedMeasures.filter((measure) => measure.kind === "date");
  }
  return selectedMeasures.filter((measure) => {
    const family = getAggregationKindFamily(measure.kind);
    return family === "numeric";
  });
}

function getAllowedAggregationsForMeasures(selectedMeasures) {
  if (!selectedMeasures.length) return ["count"];
  const columnMeasures = selectedMeasures.filter((measure) => measure.measureType !== "count_rows");
  if (!columnMeasures.length) return ["count"];
  const families = new Set(columnMeasures.map((measure) => getAggregationKindFamily(measure.kind)));
  const allowed = ["count", "distinct"];
  if (families.has("numeric")) allowed.push("avg", "median", "min", "max", "sum");
  if (families.has("date")) allowed.push("earliest", "latest");
  return allowed;
}

function getPrimaryAggregationValueKind(measures, aggregation) {
  if (aggregation === "earliest" || aggregation === "latest") return "date";
  if (aggregation === "distinct" || aggregation === "count") return "number";
  if (measures.length && measures.every((measure) => measure.kind === "time")) return "time";
  if (measures.some((measure) => measure.kind === "duration")) return "duration";
  return "number";
}

// Werdykt autodetekcji wiersza nagłówka. Sam skan buduje PEŁNY kontekst (wszystkie
// wiersze) dla ~8 kandydatów — i robił to przy KAŻDYM przerysowaniu panelu, czyli po
// każdym filtrowaniu i sortowaniu. Wynik zależy od struktury arkusza, a nie od filtra,
// więc wystarczy zapamiętać, KTÓRY wiersz wygrał, i dalej liczyć już tylko jego.
// Wpis w danych też go nie zmienia: skan po każdym wpisie trwałby ok. 2 s przy 15 tys. wierszy.
let _aggHeaderVerdict = null; // { key, wb, headerRow }

function aggHeaderVerdictKey() {
  const lang = typeof currentLang === "string" ? currentLang : "";
  return [currentSheetName || "", currentHeaderRow || 0, lang, aggregationWorkbenchState.sourceMode, ...currentHeaders].join("\u001f");
}

function getNormalizedAggregationWorkbenchContext() {
  let resolvedHeaderRow = currentHeaderRow;
  let context = null;

  if (aggregationWorkbenchState.headerRowChoice === "auto") {
    const verdictKey = aggHeaderVerdictKey();
    if (_aggHeaderVerdict && _aggHeaderVerdict.key === verdictKey && _aggHeaderVerdict.wb === workbook) {
      resolvedHeaderRow = _aggHeaderVerdict.headerRow;
      context = collectAggregationContextForHeaderRow(
        resolvedHeaderRow,
        aggregationWorkbenchState.sourceMode,
        aggregationWorkbenchState.scopeMode
      );
      context = { ...context, score: scoreAggregationContext(context) };
    } else {
      getAggregationHeaderCandidateRows().forEach((candidateRow) => {
        const candidateContext = collectAggregationContextForHeaderRow(
          candidateRow,
          aggregationWorkbenchState.sourceMode,
          aggregationWorkbenchState.scopeMode
        );
        const score = scoreAggregationContext(candidateContext);
        if (!context || score > context.score) {
          context = { ...candidateContext, score };
          resolvedHeaderRow = candidateRow;
        }
      });
      if (context) _aggHeaderVerdict = { key: verdictKey, wb: workbook, headerRow: resolvedHeaderRow };
    }
  } else {
    const explicitRow = Number.isFinite(aggregationWorkbenchState.customHeaderRow)
      ? aggregationWorkbenchState.customHeaderRow
      : currentHeaderRow;
    resolvedHeaderRow = explicitRow > 0 ? explicitRow : currentHeaderRow;
    context = collectAggregationContextForHeaderRow(
      resolvedHeaderRow,
      aggregationWorkbenchState.sourceMode,
      aggregationWorkbenchState.scopeMode
    );
  }

  if (!context) {
    context = collectAggregationContextForHeaderRow(
      currentHeaderRow,
      aggregationWorkbenchState.sourceMode,
      aggregationWorkbenchState.scopeMode
    );
    resolvedHeaderRow = currentHeaderRow;
  }

  const { model, profiles, groupOptions, measures, longAvailable } = context;

  const nextGroupBy = groupOptions.some((option) => option.value === aggregationWorkbenchState.groupBy)
    ? aggregationWorkbenchState.groupBy
    : chooseDefaultAggregationGroup(groupOptions);
  const nextGroupBy2 = groupOptions.some((option) => option.value === aggregationWorkbenchState.groupBy2 && option.value !== nextGroupBy)
    ? aggregationWorkbenchState.groupBy2
    : "";
  const nextGroupBy3 = groupOptions.some((option) => option.value === aggregationWorkbenchState.groupBy3 && option.value !== nextGroupBy && option.value !== nextGroupBy2)
    ? aggregationWorkbenchState.groupBy3
    : "";
  const validMeasures = aggregationWorkbenchState.measures
    .filter((key) => measures.some((candidate) => candidate.key === key));
  const nextMeasures = validMeasures.length
    ? validMeasures
    : [chooseDefaultAggregationMeasure(measures)];
  aggregationWorkbenchState.measures = nextMeasures;
  const measure = measures.find((candidate) => candidate.key === nextMeasures[0]) || measures[0] || null;
  const selectedMeasures = resolveSelectedAggregationMeasures(measures);
  const allowedAggregations = getAllowedAggregationsForMeasures(selectedMeasures);
  const nextAggregation = allowedAggregations.includes(aggregationWorkbenchState.aggregation)
    ? aggregationWorkbenchState.aggregation
    : chooseDefaultAggregationMethod(measure);

  aggregationWorkbenchState.groupBy = nextGroupBy;
  aggregationWorkbenchState.groupBy2 = nextGroupBy2;
  aggregationWorkbenchState.groupBy3 = nextGroupBy3;
  aggregationWorkbenchState.aggregation = nextAggregation;
  if (aggregationWorkbenchState.sourceMode === "long" && !longAvailable) {
    aggregationWorkbenchState.sourceMode = "auto";
  }

  return {
    ...context,
    model,
    profiles,
    groupOptions,
    measures,
    measure,
    selectedMeasures: filterCompatibleAggregationMeasures(selectedMeasures, nextAggregation),
    selectedMeasuresRaw: selectedMeasures,
    longAvailable,
    allowedAggregations,
    // sama lista numerów wierszy-kandydatów jest tania (bez buildRows) — liczymy ją
    // dopiero tutaj, bo pętla skanująca odpala się teraz tylko przy pierwszym wykryciu
    headerCandidates: getAggregationHeaderCandidateRows(),
    resolvedHeaderRow,
  };
}

function computeAggregateMetric(values, aggregation) {
  if (aggregation === "distinct") {
    const unique = new Set(values.map((v) => String(v).trim()).filter((v) => v));
    return unique.size;
  }
  if (aggregation === "count") {
    return values.filter((value) => {
      if (Number.isFinite(value)) return true;
      return String(value ?? "").trim() !== "";
    }).length;
  }
  const nums = values.filter((value) => Number.isFinite(value));
  if (!nums.length) return null;
  if (aggregation === "earliest") return arrMin(nums);
  if (aggregation === "latest") return arrMax(nums);
  if (aggregation === "sum") return nums.reduce((sum, value) => sum + value, 0);
  if (aggregation === "avg") return nums.reduce((sum, value) => sum + value, 0) / nums.length;
  if (aggregation === "median") return computeMedian(nums);
  if (aggregation === "min") return arrMin(nums);
  if (aggregation === "max") return arrMax(nums);
  return null;
}

// ── Scalanie grup wzorcem (pattern group-merging) ──────────────────────────────
// Cel: różne warianty tej samej wartości liczyć jako JEDNĄ grupę w kartach agregacji.
//   np. "Gr 1 J. Kowalski", "Gr1 J. Kowalski", "J. Kowalski" → wszystkie jako "J. Kowalski".
//
// Składnia wzorca (inspirowana SQL LIKE / glob, ale czytelniejsza):
//   =          RDZEŃ — część, która zostaje i definiuje grupę (to, co zliczamy)
//   literał    np. "Gr" — musi pasować dosłownie (ignoruje wielkość liter)
//   *          cokolwiek, krótko        (≤ GROUP_WILD_SHORT znaków)
//   **         cokolwiek, dłużej        (≤ GROUP_WILD_LONG znaków)
//   #          tylko cyfry              (ciąg 1..GROUP_WILD_LONG)
//   @          tylko litery             (ciąg 1..GROUP_WILD_LONG)
//   ?          dokładnie jeden znak
//   Tekst przed "=" to wiodący śmieć do ZDJĘCIA, po "=" to końcowy śmieć do zdjęcia.
//   Śmieć zdejmujemy tylko, gdy pasuje (opcjonalnie) — wartości bez śmiecia zostają.
// Przykłady:  Gr*=   → "Gr 1 J. Kowalski" → "J. Kowalski";  gołe "J. Kowalski" bez zmian
//             =#     → "Faktura12" → "Faktura"  (zdejmij końcowe cyfry)
//             @#=    → "AB12 Kowalski" → "Kowalski"
const GROUP_WILD_SHORT = 3;    // pojedyncze *  (jeden krótki token śmiecia)
const GROUP_WILD_LONG = 12;    // ** / # / @    (dłuższy ciąg)
const GROUP_LETTER_CLASS = "A-Za-zÀ-ÿĄ-ž";  // litery łac. + PL/diakrytyki dla @
const GROUP_SEP_CLASS = "\\s._\\-";          // separatory: spacja, _ . -

// Zamień jedną stronę wzorca (przed lub po "=") na fragment regexpa.
// `*`/`**` to "token śmiecia" ograniczony separatorem przy styku z rdzeniem —
// dzięki temu nie wjeżdża w rdzeń (np. "Gr1 J. Kowalski" → zdejmuje "Gr1 ", nie "Gr1 J").
// `#`/`@`/`?` są klasowe (cyfry/litery/jeden znak) i nie wymagają separatora.
// Zwraca null, jeśli strona jest pusta (brak śmiecia do zdjęcia).
function buildGroupNoiseRegex(side, anchor /* "lead" | "trail" */) {
  const s = String(side || "");
  if (!s) return null;
  let body = "";
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === "*") {
      if (s[i + 1] === "*") { body += `.{0,${GROUP_WILD_LONG}}`; i++; }
      else { body += `.{0,${GROUP_WILD_SHORT}}`; }
    } else if (ch === "#") {
      body += `[0-9]{1,${GROUP_WILD_LONG}}`;
    } else if (ch === "@") {
      body += `[${GROUP_LETTER_CLASS}]{1,${GROUP_WILD_LONG}}`;
    } else if (ch === "?") {
      body += ".";
    } else {
      body += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); // literał — escape
    }
  }
  let pattern;
  if (anchor === "lead") {
    // śmieć wiodący kończy się "any"-wildcardem → dopasowanie kończ na separatorze
    pattern = /\*$/.test(s) ? `^(?:${body})(?<=[${GROUP_SEP_CLASS}])` : `^(?:${body})`;
  } else {
    // śmieć końcowy zaczyna się "any"-wildcardem → musi startować po separatorze
    pattern = /^\*/.test(s) ? `(?<=[${GROUP_SEP_CLASS}])(?:${body})$` : `(?:${body})$`;
  }
  try { return new RegExp(pattern, "iu"); } catch { return null; }
}

function compileGroupPattern(pattern) {
  const raw = String(pattern || "").trim();
  const coreMatch = raw.match(/=+/);
  if (!coreMatch) {
    // bez kotwicy "=" nie wiadomo, co jest rdzeniem → tożsamość (bezpieczny fallback)
    return (label) => String(label ?? "").trim();
  }
  const lead = raw.slice(0, coreMatch.index);
  const trail = raw.slice(coreMatch.index + coreMatch[0].length);
  const leadRe = buildGroupNoiseRegex(lead, "lead");
  const trailRe = buildGroupNoiseRegex(trail, "trail");
  const edgeTrim = new RegExp(`^[${GROUP_SEP_CLASS}]+|[${GROUP_SEP_CLASS}]+$`, "gu");
  return (label) => {
    const original = String(label ?? "").trim();
    let core = original;
    if (trailRe) core = core.replace(trailRe, "");
    if (leadRe) core = core.replace(leadRe, "");
    core = core.replace(edgeTrim, "").trim();
    return core || original; // nigdy nie redukuj do pustego (np. "123" przy =#)
  };
}

// Preset "Rozmyte" — bez wpisywania. Zdejmuje wiodący znacznik grupy:
// krótki token liter + cyfry + separator, ale TYLKO gdy zawiera cyfrę i poprzedza literę.
// "Gr 1 J. Kowalski" → "J. Kowalski";  "J. Kowalski" (inicjał, brak cyfry) → bez zmian.
const FUZZY_LEAD_MARKER = /^[A-Za-zÀ-ÿĄ-ž]{1,6}[\s.]*[0-9]{1,4}[\s._\-]+(?=[A-Za-zÀ-ÿĄ-ž])/u;
function fuzzyGroupTransform(label) {
  const original = String(label ?? "").trim();
  const core = original.replace(FUZZY_LEAD_MARKER, "").trim();
  return core || original;
}

// Rejestr trybów scalania grup — ROZSZERZALNY: dodaj obiekt = nowa opcja w UI.
//   id           unikalny klucz (zapis w stanie)
//   labelKey     klucz i18n etykiety w <select>
//   needsPattern czy pokazać input na wzorzec
//   build(opts) → (label) => coreLabel   (opts.pattern = aktualny wzorzec)
const AGGREGATION_GROUP_TRANSFORMS = [
  {
    id: "exact",
    labelKey: "aggGroupExact",
    needsPattern: false,
    build: () => (label) => String(label ?? "").trim(),
  },
  {
    id: "fuzzy",
    labelKey: "aggGroupFuzzy",
    needsPattern: false,
    build: () => fuzzyGroupTransform,
  },
  {
    id: "pattern",
    labelKey: "aggGroupPattern",
    needsPattern: true,
    build: (opts) => compileGroupPattern(opts && opts.pattern),
  },
  {
    // „Podobne nazwiska” (similar-names.js) — warianty tej samej osoby: kolejność słów, „Gr 1”,
    // tytuły, inicjały, polskie znaki. Potrzebuje WSZYSTKICH etykiet kolumny naraz (needsLabels).
    id: "similar",
    labelKey: "aggGroupSimilar",
    needsPattern: false,
    needsLabels: true,
    build: (opts) => {
      if (typeof SimilarNames === "undefined") return (label) => String(label ?? "").trim();
      const res = SimilarNames.buildSimilarNameGroups(opts.labels || [], { extraPairs: aggregationWorkbenchState.similarPairs || [] });
      lastSimilarGroups = res;
      return (label) => res.map.get(String(label ?? "").trim()) || String(label ?? "").trim();
    },
  },
];
let lastSimilarGroups = null; // ostatnie scalenia „Podobnych nazwisk” — do opisu pod wynikami

function getAggregationGroupTransformDef(id) {
  return AGGREGATION_GROUP_TRANSFORMS.find((def) => def.id === id) || AGGREGATION_GROUP_TRANSFORMS[0];
}

function getActiveGroupTransform(labels = null) {
  const def = getAggregationGroupTransformDef(aggregationWorkbenchState.groupMode);
  try {
    return def.build({ pattern: aggregationWorkbenchState.groupPattern, labels }) || ((label) => String(label ?? "").trim());
  } catch {
    return (label) => String(label ?? "").trim();
  }
}

function buildAggregationWorkbenchResult() {
  const context = getNormalizedAggregationWorkbenchContext();
  const { model, groupOptions, measures, measure } = context;
  if (!model?.headers?.length || !model?.rows?.length) {
    return { status: "empty", ...context };
  }
  if (!groupOptions.length || !measure) {
    return { status: "no-options", ...context };
  }

  const groupHeaders = [
    aggregationWorkbenchState.groupBy,
    aggregationWorkbenchState.groupBy2,
    aggregationWorkbenchState.groupBy3,
  ].filter(Boolean);
  const groupIndexes = groupHeaders.map((header) => model.headers.indexOf(header)).filter((idx) => idx >= 0);
  if (!groupIndexes.length) {
    return { status: "no-options", ...context };
  }

  const isDistinct = aggregationWorkbenchState.aggregation === "distinct";
  const activeMeasures = context.selectedMeasures?.length ? context.selectedMeasures : [measure].filter(Boolean);
  const measureFilterMode = aggregationWorkbenchState.measureFilterMode || "all";
  const measureFilterValue = aggregationWorkbenchState.measureFilterValue || "";
  const buckets = new Map();
  const groupDisplay = (row, groupIdx) => String(getDisplayValue(row, groupIdx) || row.values?.[groupIdx] || "(puste)").trim() || "(puste)";
  // tryb potrzebujący wszystkich etykiet (Podobne nazwiska): najpierw policz warianty
  let groupLabelCounts = null;
  lastSimilarGroups = null;
  if (getAggregationGroupTransformDef(aggregationWorkbenchState.groupMode).needsLabels) {
    const counts = new Map();
    model.rows.forEach((row) => groupIndexes.forEach((gi) => { const l = groupDisplay(row, gi); counts.set(l, (counts.get(l) || 0) + 1); }));
    groupLabelCounts = [...counts].map(([label, count]) => ({ label, count }));
  }
  const groupTransform = getActiveGroupTransform(groupLabelCounts);
  model.rows.forEach((row) => {
    if (measureFilterMode !== "all" && measureFilterValue && activeMeasures.length) {
      const rowMeasureText = activeMeasures
        .map((activeMeasure) => activeMeasure.getRawText
          ? activeMeasure.getRawText(row)
          : getDisplayValue(row, activeMeasure.colIdx) || "")
        .join(" ");
      const rowMeasureLower = rowMeasureText.toLowerCase();
      const filterLower = measureFilterValue.toLowerCase();
      if (measureFilterMode === "contains" && !rowMeasureLower.includes(filterLower)) return;
      if (measureFilterMode === "exact" && rowMeasureLower !== filterLower) return;
    }
    const groupLabels = groupIndexes.map((groupIdx) => {
      const display = groupDisplay(row, groupIdx);
      // Wzorzec/preset scala warianty do wspólnego rdzenia (np. Osoba1 → Osoba)
      return groupTransform(display) || display;
    });
    const groupLabel = groupLabels.join(" / ");
    const key = groupLabels.map((label) => normalizeAnalysisKey(label) || "(puste)").join("\u001f");
    const entry = buckets.get(key) || {
      label: groupLabel,
      groupLabels,
      values: [],
      rowIndexes: new Set(),
    };
    if (isDistinct) {
      activeMeasures.forEach((activeMeasure) => {
        const rawValue = activeMeasure.getRawText
          ? activeMeasure.getRawText(row)
          : activeMeasure.colIdx != null
            ? getDisplayValue(row, activeMeasure.colIdx) || ""
            : "";
        if (rawValue) entry.values.push(rawValue);
      });
    } else {
      if (activeMeasures.some((activeMeasure) => activeMeasure.measureType === "count_rows")) {
        entry.values.push(1);
      } else {
        activeMeasures.forEach((activeMeasure) => {
          const measureValue = activeMeasure.getValue(row);
          if (Number.isFinite(measureValue)) {
            entry.values.push(measureValue);
          } else if (typeof measureValue === "string" && measureValue.trim()) {
            entry.values.push(measureValue.trim());
          }
        });
      }
    }
    entry.rowIndexes.add(row.rowIndex0);
    buckets.set(key, entry);
  });

  const rawEntries = Array.from(buckets.values())
    .map((entry) => {
      const count = computeAggregateMetric(entry.values, "count");
      return {
        label: entry.label,
        groupLabels: entry.groupLabels,
        filterLabel: entry.groupLabels?.[0] || entry.label,
        count,
        average: computeAggregateMetric(entry.values, "avg"),
        median: computeAggregateMetric(entry.values, "median"),
        min: computeAggregateMetric(entry.values, "min"),
        max: computeAggregateMetric(entry.values, "max"),
        sum: computeAggregateMetric(entry.values, "sum"),
        distinct: computeAggregateMetric(entry.values, "distinct"),
        primary: computeAggregateMetric(entry.values, aggregationWorkbenchState.aggregation),
      };
    })
    .filter((entry) => {
      if (aggregationWorkbenchState.aggregation === "distinct") return true;
      return entry.count > 0 || aggregationWorkbenchState.aggregation === "count";
    });

  const totalPrimary = rawEntries.reduce((sum, e) => sum + (e.primary || 0), 0);
  const maxPrimary = rawEntries.length > 0 ? Math.max(...rawEntries.map(e => e.primary || 0)) : 0;

  const entries = rawEntries
    .filter((entry) => {
      if (aggregationWorkbenchState.havingMode === "all") return true;
      const primary = entry.primary || 0;
      const value = aggregationWorkbenchState.havingValue;
      if (aggregationWorkbenchState.havingMode === "above_value") return primary > value;
      if (aggregationWorkbenchState.havingMode === "above_percent") return totalPrimary > 0 && (primary / totalPrimary) * 100 > value;
      if (aggregationWorkbenchState.havingMode === "above_max_percent") return maxPrimary > 0 && (primary / maxPrimary) * 100 > value;
      return true;
    })
    .sort((a, b) => {
      const sortMultiplier = aggregationWorkbenchState.aggregation === "earliest" ? 1 : -1;
      const diff = (Number(a.primary || 0) - Number(b.primary || 0)) * sortMultiplier;
      if (Math.abs(diff) > 0.001) return diff;
      const countDiff = b.count - a.count;
      if (countDiff) return countDiff;
      return a.label.localeCompare(b.label, "pl");
    });

  if (!entries.length) {
    return { status: "no-results", ...context };
  }

  return {
    status: "ok",
    ...context,
    entries,
    summary: {
      groups: entries.length,
      sourceRows: model.rows.length,
      measuredRows: entries.reduce((sum, entry) => sum + entry.count, 0),
    },
    similar: lastSimilarGroups,
  };
}



function buildMergedLabelMap(merges, sheet, tableStartCol, tableEndCol, headerAbsRow) {
  const labels = new Map();
  merges
    .filter((merge) => merge && merge.s && merge.e && merge.s.r < headerAbsRow)
    .forEach((merge) => {
      if (merge.e.c < tableStartCol || merge.s.c > tableEndCol) return;
      const label = getCellDisplayText(sheet, merge.s.r, merge.s.c);
      if (!label) return;
      const startIndex = Math.max(0, merge.s.c - tableStartCol);
      labels.set(startIndex, label);
    });
  return labels;
}

function isMeaningfulSheetCell(cell) {
  if (!cell || typeof cell !== "object") return false;
  if (cell.f) return true;
  if (cell.l && (cell.l.Target || cell.l.target)) return true;
  if (Array.isArray(cell.c) && cell.c.length) return true;
  if (cell.v instanceof Date) return true;
  if (typeof cell.v === "number" && Number.isFinite(cell.v)) return true;
  if (typeof cell.v === "boolean") return true;
  if (typeof cell.v === "string" && cell.v.trim() !== "") return true;
  if (typeof cell.w === "string" && cell.w.trim() !== "") return true;
  return false;
}

const BLANK_GRID_COLS = 8;
function computeEffectiveSheetRange(sheet, headerRow) {
  const fallback = XLSX.utils.decode_range(sheet["!ref"]);
  const headerIndex0 = Math.max(0, (headerRow || 1) - 1);
  let minCol = fallback.e.c;
  let maxCol = fallback.s.c;
  let maxRow = headerIndex0;
  let found = false;

  for (const key in sheet) {
    if (!key || key.charCodeAt(0) === 33) continue;
    const cell = sheet[key];
    if (!isMeaningfulSheetCell(cell)) continue;
    let c = 0;
    let i = 0;
    const len = key.length;
    while (i < len) {
      const ch = key.charCodeAt(i);
      if (ch >= 65 && ch <= 90) { c = c * 26 + (ch - 64); i++; }
      else break;
    }
    if (i === 0 || i === len) continue;
    let r = 0;
    while (i < len) {
      const ch = key.charCodeAt(i);
      if (ch >= 48 && ch <= 57) { r = r * 10 + (ch - 48); i++; }
      else { r = 0; break; }
    }
    if (r <= 0) continue;
    c -= 1;
    r -= 1;
    if (c < minCol) minCol = c;
    if (c > maxCol) maxCol = c;
    if (r >= headerIndex0 && r > maxRow) maxRow = r;
    found = true;
  }

  for (let c = fallback.s.c; c <= fallback.e.c; c++) {
    const cell = sheet[XLSX.utils.encode_cell({ r: headerIndex0, c })];
    if (!isMeaningfulSheetCell(cell)) continue;
    minCol = Math.min(minCol, c);
    maxCol = Math.max(maxCol, c);
    found = true;
  }

  // pusty arkusz (nowy skoroszyt, nowy arkusz): siatka kilku kolumn do wpisywania, jak w Excelu
  // (ta sama reguła w build-rows-core.js — ścieżka przez wątek roboczy)
  if (!found) {
    return { s: fallback.s, e: { r: fallback.e.r, c: Math.max(fallback.e.c, fallback.s.c + BLANK_GRID_COLS - 1) } };
  }

  const merges = Array.isArray(sheet["!merges"]) ? sheet["!merges"] : [];
  merges.forEach((merge) => {
    if (!merge || !merge.s || !merge.e) return;
    const anchor = sheet[XLSX.utils.encode_cell({ r: merge.s.r, c: merge.s.c })];
    if (!isMeaningfulSheetCell(anchor)) return;
    minCol = Math.min(minCol, merge.s.c);
    maxCol = Math.max(maxCol, merge.e.c);
    // scalenie na cały arkusz nie wydłuża tabeli o miliony pustych wierszy (limit jak dawniej: 500)
    if (merge.e.r >= headerIndex0 && merge.e.r - merge.s.r <= 500) {
      maxRow = Math.max(maxRow, merge.e.r);
    }
  });

  return {
    s: { r: fallback.s.r, c: Math.max(fallback.s.c, minCol) },
    e: { r: Math.max(headerIndex0, maxRow), c: Math.max(Math.max(fallback.s.c, minCol), maxCol) },
  };
}

function buildGroupFromSignature(headers, startIndex, span, repeatCount, tableStartCol, mergedLabels) {
  const bases = headers
    .slice(startIndex, startIndex + span)
    .map((header) => parseRepeatedHeader(header)?.base || cleanSectionLabel(header))
    .filter(Boolean);
  const uniqueBases = Array.from(new Set(bases));
  const blocks = [];

  for (let i = 0; i < repeatCount; i++) {
    const blockStart = startIndex + (i * span);
    const blockEnd = blockStart + span - 1;
    blocks.push({
      label: mergedLabels.get(blockStart) || t("blkFallbackLabel", { n: i + 1 }),
      span,
      startIndex: blockStart,
      endIndex: blockEnd,
      startAbs: tableStartCol + blockStart,
      endAbs: tableStartCol + blockEnd,
      headers: headers.slice(blockStart, blockEnd + 1),
    });
  }

  return {
    label: repeatCount >= 2 ? t("blkSignatureLabel", { n: repeatCount }) : t("blkSignatureLabelSingle"),
    kind: "repeating-signature",
    meta: t("blkSignatureMeta", { n: repeatCount, span }),
    prefixCount: startIndex,
    prefixLabel: startIndex > 0 ? formatColRange(tableStartCol, tableStartCol + startIndex - 1) : "",
    longHeaders: uniqueBases.slice(),
    families: uniqueBases.slice(0, 8).map((label) => ({ label, count: repeatCount })),
    blocks,
  };
}

function detectSignatureRepeatingBlocks(headers, tableStartCol, mergedLabels) {
  if (!Array.isArray(headers) || headers.length < 4) return [];

  let best = null;
  const maxSpan = Math.min(12, Math.floor(headers.length / 2));

  for (let startIndex = 0; startIndex < headers.length - 3; startIndex++) {
    for (let span = 2; span <= maxSpan; span++) {
      if (startIndex + (span * 2) > headers.length) break;

      const template = headers.slice(startIndex, startIndex + span).map((header) => parseRepeatedHeader(header)?.base || cleanSectionLabel(header));
      if (!template.some(Boolean)) continue;

      let repeatCount = 1;
      let nextStart = startIndex + span;

      while (nextStart + span <= headers.length) {
        const candidate = headers.slice(nextStart, nextStart + span).map((header) => parseRepeatedHeader(header)?.base || cleanSectionLabel(header));
        if (candidate.length !== template.length) break;
        if (!candidate.every((value, idx) => value === template[idx])) break;
        repeatCount += 1;
        nextStart += span;
      }

      if (repeatCount < 2) continue;

      const score = (repeatCount * span * 100) - startIndex;
      if (!best || score > best.score) {
        best = { score, startIndex, span, repeatCount };
      }
    }
  }

  if (!best) return [];
  return [buildGroupFromSignature(headers, best.startIndex, best.span, best.repeatCount, tableStartCol, mergedLabels)];
}

function detectSuffixedCycleBlocks(headers, tableStartCol, mergedLabels) {
  if (!Array.isArray(headers) || headers.length < 2) return [];

  const baseOrder = [];
  const baseSeen = new Set();
  const byBase = new Map();
  const byOrder = new Map();

  headers.forEach((header, index) => {
    const parsed = parseRepeatedHeader(header);
    if (!parsed || !parsed.base) return;
    const base = parsed.base;
    const order = Number(parsed.order) || 1;
    if (!baseSeen.has(base)) {
      baseSeen.add(base);
      baseOrder.push(base);
    }
    const baseEntry = byBase.get(base) || [];
    baseEntry.push({ index, order, header });
    byBase.set(base, baseEntry);

    const orderEntry = byOrder.get(order) || new Map();
    if (!orderEntry.has(base)) orderEntry.set(base, { index, header });
    byOrder.set(order, orderEntry);
  });

  const repeatedBases = baseOrder.filter((base) => {
    const orders = new Set((byBase.get(base) || []).map((entry) => entry.order));
    return orders.size >= 2;
  });
  if (!repeatedBases.length) return [];

  const minPresent = repeatedBases.length === 1 ? 1 : Math.max(2, Math.ceil(repeatedBases.length * 0.5));
  const blocks = Array.from(byOrder.entries())
    .sort(([a], [b]) => a - b)
    .map(([order, entries]) => {
      const valueIndexes = repeatedBases.map((base) => entries.get(base)?.index ?? -1);
      const presentIndexes = valueIndexes.filter((idx) => idx >= 0);
      if (presentIndexes.length < minPresent) return null;
      const startIndex = arrMin(presentIndexes);
      const endIndex = arrMax(presentIndexes);
      return {
        label: mergedLabels.get(startIndex) || `Cykl ${order}`,
        order,
        span: repeatedBases.length,
        startIndex,
        endIndex,
        startAbs: tableStartCol + startIndex,
        endAbs: tableStartCol + endIndex,
        headers: repeatedBases.slice(),
        valueIndexes,
      };
    })
    .filter(Boolean);

  if (blocks.length < 2) return [];

  const firstStart = Math.min(...blocks.map((block) => block.startIndex));
  return [{
    label: t("blkCycleLabel", { n: blocks.length }),
    kind: "suffixed-cycle",
    meta: t("blkCycleMeta", { n: blocks.length, fields: repeatedBases.length }),
    prefixCount: firstStart,
    prefixLabel: firstStart > 0 ? formatColRange(tableStartCol, tableStartCol + firstStart - 1) : "",
    longHeaders: repeatedBases.slice(),
    families: repeatedBases.slice(0, 10).map((label) => ({ label, count: blocks.length })),
    blocks,
  }];
}

function detectRepeatingBlocks(sheet, headerRow, data) {
  if (!sheet || !data || !Array.isArray(data.headers) || !data.headers.length) return [];
  const merges = Array.isArray(data.merges) ? data.merges : [];
  const headerAbsRow = headerRow - 1;
  const tableStartCol = data.startCol || 0;
  const tableEndCol = tableStartCol + data.headers.length - 1;
  const mergedLabels = buildMergedLabelMap(merges, sheet, tableStartCol, tableEndCol, headerAbsRow);

  const signatureGroups = detectSignatureRepeatingBlocks(data.headers, tableStartCol, mergedLabels);
  if (signatureGroups.length) {
    return signatureGroups;
  }

  const groups = [];

  const mergeBlocks = merges
    .filter((merge) => merge && merge.s && merge.e && merge.s.r < headerAbsRow && merge.e.c >= tableStartCol && merge.s.c <= tableEndCol)
    .sort((a, b) => a.s.c - b.s.c);

  if (mergeBlocks.length >= 2) {
    const bySpan = new Map();
    mergeBlocks.forEach((merge) => {
      const span = merge.e.c - merge.s.c + 1;
      if (span < 2) return;
      const label = getCellDisplayText(sheet, merge.s.r, merge.s.c);
      if (!label) return;
      const list = bySpan.get(span) || [];
      const startIndex = Math.max(0, merge.s.c - tableStartCol);
      const endIndex = Math.min(data.headers.length - 1, merge.e.c - tableStartCol);
      list.push({
        label,
        span,
        startIndex,
        endIndex,
        startAbs: merge.s.c,
        endAbs: merge.e.c,
        headers: data.headers.slice(startIndex, endIndex + 1),
      });
      bySpan.set(span, list);
    });

    bySpan.forEach((blocks, span) => {
      if (blocks.length < 2) return;
      const familyMap = new Map();
      blocks.forEach((block) => {
        block.headers.forEach((header) => {
          const parsed = parseRepeatedHeader(header);
          const key = parsed ? parsed.base : header;
          familyMap.set(key, (familyMap.get(key) || 0) + 1);
        });
      });
      const families = Array.from(familyMap.entries())
        .filter(([, count]) => count >= 2)
        .map(([label, count]) => ({ label, count }))
        .slice(0, 8);

      groups.push({
        label: t("blkSignatureLabel", { n: blocks.length }),
        kind: "merged",
        meta: t("blkMergedMeta", { n: blocks.length, span, first: blocks[0].label, last: blocks[blocks.length - 1].label }),
        prefixCount: blocks[0].startIndex,
        prefixLabel: blocks[0].startIndex > 0 ? formatColRange(tableStartCol, tableStartCol + blocks[0].startIndex - 1) : "",
        families,
        blocks,
      });
    });
  }

  if (groups.length) return groups.slice(0, 4);

  return detectSuffixedCycleBlocks(data.headers, tableStartCol, mergedLabels);
}

function renderRepeatingBlocks() {
  if (deferAnalysis("repeating")) return;
  if (!repeatBlockDetectorEl) return;
  repeatBlockDetectorEl.replaceChildren();
  if (!currentRepeatingBlocks.length) {
    repeatBlockDetectorEl.appendChild(createEmptyInsight(t("repeatBlocksEmpty")));
    return;
  }

  currentRepeatingBlocks.forEach((group, groupIndex) => {
    const summary = document.createElement("div");
    summary.className = "repeat-summary";
    const prefixNote = group.prefixCount ? t("blkPrefixNote", { cols: group.prefixLabel }) : "";
    summary.textContent = `${group.meta || group.label}${prefixNote}`;
    repeatBlockDetectorEl.appendChild(summary);

    group.blocks.slice(0, 10).forEach((block, blockIndex) => {
      const item = document.createElement("div");
      item.className = "repeat-block-item";

      const top = document.createElement("div");
      top.className = "repeat-block-top";

      const title = document.createElement("div");
      title.className = "repeat-block-title";
      title.textContent = block.label;

      const badge = document.createElement("div");
      badge.className = "repeat-block-badge";
      badge.textContent = t("blkSpanBadge", { n: block.span });

      top.appendChild(title);
      top.appendChild(badge);

      const meta = document.createElement("div");
      meta.className = "repeat-block-meta";
      const headerPreview = block.headers.slice(0, 4).join(" • ");
      meta.textContent = `${t("blkColumnsMeta", { range: formatColRange(block.startAbs, block.endAbs) })}${headerPreview ? ` • ${headerPreview}` : ""}`;

      const actions = document.createElement("div");
      actions.className = "section-nav-actions";

      const btn = document.createElement("button");
      btn.className = "btn ghost btn-sm";
      btn.type = "button";
      btn.dataset.repeatGroupIndex = String(groupIndex);
      btn.dataset.repeatBlockIndex = String(blockIndex);
      btn.textContent = t("blkJumpTo");
      actions.appendChild(btn);

      item.appendChild(top);
      item.appendChild(meta);
      item.appendChild(actions);

      if (group.families && group.families.length) {
        const familyList = document.createElement("div");
        familyList.className = "repeat-family-list";
        group.families.slice(0, 6).forEach((family) => {
          const chip = document.createElement("div");
          chip.className = "repeat-family-chip";
          chip.textContent = `${family.label} ×${family.count}`;
          familyList.appendChild(chip);
        });
        item.appendChild(familyList);
      }

      repeatBlockDetectorEl.appendChild(item);
    });
  });
}

function focusRepeatingBlock(groupIndex, blockIndex) {
  const group = currentRepeatingBlocks[groupIndex];
  const block = group && group.blocks ? group.blocks[blockIndex] : null;
  if (!block || !tableWrapEl) return;
  const cells = /** @type {NodeListOf<HTMLElement>} */ (theadEl.querySelectorAll(".guide-row .guide-cell"));
  const cell = cells[block.startIndex];
  if (!cell) {
    toast(t("blockOutsideView"), "info");
    return;
  }
  const targetLeft = Math.max(0, cell.offsetLeft - 64);
  tableWrapEl.scrollTo({ left: targetLeft, behavior: "smooth" });
  syncHorizontalScrollbar();
}

function collectWorkbookStats(wb, fileName) {
  const book = wb && wb.Workbook ? wb.Workbook : {};
  const sheetsMeta = Array.isArray(book.Sheets) ? book.Sheets : [];
  let hiddenSheets = 0;
  let veryHiddenSheets = 0;
  sheetsMeta.forEach((sheetMeta) => {
    const hidden = Number(sheetMeta && sheetMeta.Hidden);
    if (hidden === 1) hiddenSheets += 1;
    if (hidden === 2) veryHiddenSheets += 1;
  });

  const definedNames = Array.isArray(book.Names) ? book.Names.length : 0;
  const ext = String(fileName || "").toLowerCase();
  const hasMacros = !!wb?.vbaraw || ext.endsWith(".xlsm");

  return {
    sheets: Array.isArray(wb?.SheetNames) ? wb.SheetNames.length : 0,
    hiddenSheets,
    veryHiddenSheets,
    definedNames,
    hasMacros,
  };
}

// Cache statystyk liczonych na całym arkuszu. Klucz: tożsamość tablicy baseRows
// (jest wyłącznie podmieniana, nigdy modyfikowana w miejscu), znacznik zmian danych
// (edycja komórki) oraz podpis nagłówków i tryb widoku wide/long.
let _sheetInsightsStatsCache = null;

function getSheetInsightsBaseStats() {
  const headersKey = currentHeaders.join("\u001f");
  const stamp = typeof sheetDataStamp === "number" ? sheetDataStamp : 0;
  const mode = typeof tableViewMode !== "undefined" ? String(tableViewMode) : "";
  const cached = _sheetInsightsStatsCache;
  if (cached
    && cached.rowsRef === baseRows
    && cached.stamp === stamp
    && cached.headersKey === headersKey
    && cached.mode === mode) {
    return cached.data;
  }

  const totalRows = baseRows.length;
  const duplicateRows = (() => {
    const keys = baseRows.map((row) => JSON.stringify(row.values.map((value) => value instanceof Date ? value.toISOString() : value ?? "")));
    return keys.length - new Set(keys).size;
  })();

  let numericColumns = 0;
  let dateColumns = 0;
  let longTextColumns = 0;
  let sparseColumns = 0;

  currentHeaders.forEach((_, colIdx) => {
    let nonEmpty = 0;
    let numeric = 0;
    let dates = 0;
    let maxLen = 0;
    baseRows.forEach((row) => {
      const value = row.values[colIdx];
      if (value === null || value === undefined || String(value).trim() === "") return;
      nonEmpty += 1;
      if (typeof value === "number") numeric += 1;
      if (parseDateFlexible(value) instanceof Date) dates += 1;
      maxLen = Math.max(maxLen, String(getDisplayValue(row, colIdx)).length);
    });
    if (nonEmpty && numeric / nonEmpty >= 0.8) numericColumns += 1;
    if (nonEmpty && dates / nonEmpty >= 0.8) dateColumns += 1;
    if (maxLen > 150) longTextColumns += 1;
    if (totalRows && nonEmpty / totalRows <= 0.4) sparseColumns += 1;
  });

  if (currentSheetStats) Object.assign(currentSheetStats, countSheetExtras());
  const data = { duplicateRows, numericColumns, dateColumns, longTextColumns, sparseColumns };
  _sheetInsightsStatsCache = { rowsRef: baseRows, stamp, headersKey, mode, data };
  return data;
}

// To, co buildRows liczy przy wczytaniu (build-rows-core.js), z bieżących komórek arkusza.
function countSheetExtras() {
  const out = { formulaCount: 0, formulaMissingResultCount: 0, commentCount: 0, hyperlinkCount: 0 };
  const sheet = workbook && workbook.Sheets[currentSheetName];
  const lastCol = currentStartCol + dcBaseHeaders().length - 1;
  for (const ref in sheet) {
    const cell = sheet[ref];
    if (ref[0] === "!" || !cell || !(cell.f || cell.c || cell.l)) continue;
    const { r, c } = XLSX.utils.decode_cell(ref);
    if (r < currentHeaderRow || c < currentStartCol || c > lastCol) continue;
    if (cell.f) {
      out.formulaCount += 1;
      if (cell.v == null && cell.w == null) out.formulaMissingResultCount += 1;
    }
    if (Array.isArray(cell.c) && cell.c.length) out.commentCount += 1;
    if (cell.l && (cell.l.Target || cell.l.target)) out.hyperlinkCount += 1;
  }
  return out;
}

function collectSheetInsights() {
  const workbookItems = currentWorkbookStats ? [
    { label: t("inspSheets"), value: String(currentWorkbookStats.sheets) },
    { label: t("inspHiddenSheets"), value: String(currentWorkbookStats.hiddenSheets), tone: currentWorkbookStats.hiddenSheets ? "warning" : "" },
    { label: t("inspVeryHidden"), value: String(currentWorkbookStats.veryHiddenSheets), tone: currentWorkbookStats.veryHiddenSheets ? "warning" : "" },
    { label: t("inspDefinedNames"), value: String(currentWorkbookStats.definedNames), tone: currentWorkbookStats.definedNames ? "info" : "" },
  ] : [];

  if (!currentHeaders.length || !baseRows.length) {
    return {
      workbookRows: workbookItems,
      rows: [],
      flags: currentWorkbookStats?.hasMacros ? [{ label: t("inspMacroFile"), tone: "warning" }] : [],
    };
  }

  const totalRows = baseRows.length;
  const visibleRows = viewRows.length;
  const totalCols = currentHeaders.length;
  const duplicateHeaders = currentSheetStats?.duplicateHeaderCount || 0;
  // Ciężka część liczona na baseRows i nagłówkach — NIE zależy od filtra ani sortowania,
  // a wcześniej przeliczała się przy każdym „Filtruj" (skan wszystkich komórek
  // + JSON.stringify każdego wiersza). Etykiety t() budowane są dalej na świeżo,
  // więc przełączenie języka nadal działa.
  const { duplicateRows, numericColumns, dateColumns, longTextColumns, sparseColumns } = getSheetInsightsBaseStats();

  const sheetItems = [
    { label: t("inspVisibleAllRows"), value: `${visibleRows} / ${totalRows}`, tone: visibleRows !== totalRows ? "info" : "" },
    { label: t("inspColumns"), value: String(totalCols) },
    { label: t("inspFormulas"), value: String(currentSheetStats?.formulaCount || 0), tone: (currentSheetStats?.formulaCount || 0) ? "info" : "" },
    {
      label: t("inspMerges"),
      value: `${currentSheetStats?.mergeRegions || 0} / ${currentSheetStats?.mergedCells || 0}`,
      tone: (currentSheetStats?.mergeRegions || 0) ? "info" : "",
    },
    { label: t("inspHiddenColsRows"), value: `${currentSheetStats?.hiddenColumns || 0} / ${currentSheetStats?.hiddenRows || 0}`, tone: ((currentSheetStats?.hiddenColumns || 0) || (currentSheetStats?.hiddenRows || 0)) ? "warning" : "" },
    { label: t("inspNumericDateCols"), value: `${numericColumns} / ${dateColumns}` },
    { label: t("inspSparseCols"), value: `${sparseColumns} (${formatPercent(sparseColumns, totalCols)})`, tone: sparseColumns ? "warning" : "" },
    { label: t("inspLongText"), value: String(longTextColumns), tone: longTextColumns ? "info" : "" },
  ];

  const flags = [];
  // Bazowy nagłówek (bez sufiksu cyklu, np. "od2" -> "od"), żeby sygnały procesu/SLA
  // łapały też powtarzalne bloki w trybie wide, nie tylko po Wide-to-Long.
  const normalizedHeaders = currentHeaders.map((header) => normalizeAnalysisKey(parseRepeatedHeader(header)?.base || header));
  const hasStatusHeader = normalizedHeaders.some((header) => /\b(status|stage|etap|stan|alert|priority|priorytet)\b/.test(header));
  const hasOwnerHeader = normalizedHeaders.some((header) => /\b(imie|nazwisko|osoba|pracownik|owner|assignee|agent|opiekun)\b/.test(header));
  const hasStartDateHeader = normalizedHeaders.some((header) => /\b(od|start|data od|from|poczatek|rozpoczecie|created)\b/.test(header));
  const hasEndDateHeader = normalizedHeaders.some((header) => /\b(do|end|data do|to|until|koniec|zakonczenie|closed)\b/.test(header));
  const processSignalCount = [hasStatusHeader, hasOwnerHeader, hasStartDateHeader && hasEndDateHeader].filter(Boolean).length;
  if (processSignalCount >= 2) flags.push({ label: t("flagProcessSheet"), tone: "info" });
  if (currentWorkbookStats?.hasMacros) flags.push({ label: t("inspMacroFile"), tone: "warning" });
  if (duplicateHeaders) flags.push({ label: t("flagDuplicateHeaders", { n: duplicateHeaders }), tone: "warning" });
  if (duplicateRows) flags.push({ label: t("flagDuplicateRows", { n: duplicateRows }), tone: duplicateRows > 0 ? "warning" : "" });
  if ((currentSheetStats?.formulaMissingResultCount || 0) > 0) {
    flags.push({ label: t("flagFormulasNoResult", { n: currentSheetStats.formulaMissingResultCount }), tone: "warning" });
  }
  if ((currentSheetStats?.commentCount || 0) > 0) flags.push({ label: t("flagComments", { n: currentSheetStats.commentCount }), tone: "info" });
  if ((currentSheetStats?.hyperlinkCount || 0) > 0) flags.push({ label: t("flagLinks", { n: currentSheetStats.hyperlinkCount }), tone: "info" });
  if (currentWorkbookStats?.veryHiddenSheets) flags.push({ label: t("flagVeryHiddenSheets"), tone: "warning" });

  return {
    workbookRows: workbookItems,
    rows: sheetItems,
    flags,
  };
}

function isKpiLabelCandidate(text) {
  const label = cleanSectionLabel(text);
  if (!label || label.length < 3 || label.length > 48) return false;
  if (/^\d+$/.test(label)) return false;
  const lowered = label.toLowerCase();
  const keywords = [
    "suma",
    "razem",
    "wartosc",
    "wartość",
    "koszt",
    "budzet",
    "budżet",
    "roznica",
    "różnica",
    "saldo",
    "marza",
    "marża",
    "przychod",
    "przychód",
    "wynik",
    "netto",
    "brutto",
    "plan",
    "wykonanie",
    "liczba",
    "ilosc",
    "ilość",
    "procent",
    "udzial",
    "udział",
    "kpi",
  ];
  return keywords.some((keyword) => lowered.includes(keyword)) || /[:\-]$/.test(label);
}

function isKpiValueCandidate(cell, displayText) {
  if (!cell) return false;
  const display = cleanSectionLabel(displayText);
  if (!display) return false;
  if (typeof cell.v === "number" && Number.isFinite(cell.v)) return true;
  if (cell.v instanceof Date) return true;
  if (/%|zl|zł|pln|eur|usd/i.test(display)) return true;
  if (/^-?\d[\d\s,.\u00A0]*$/.test(display)) return true;
  return false;
}

function normalizeKpiLabel(label) {
  const raw = cleanSectionLabel(label).toLowerCase();
  if (!raw) return "";
  return raw
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\b(na|do|od|i|oraz|jeszcze|samochod|samochodu|wartosc|wartosc)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferKpiSemanticBucket(label) {
  const normalized = normalizeKpiLabel(label);
  if (!normalized) return "";
  if (/budzet/.test(normalized)) return "budget";
  if (/koszt|suma|razem|subtotal/.test(normalized)) return "total";
  if (/roznic|saldo|wynik/.test(normalized)) return "difference";
  if (/marz|procent|udzial|wykonanie/.test(normalized)) return "ratio";
  return normalized;
}

function scoreKpiLabelQuality(label) {
  const clean = cleanSectionLabel(label);
  const normalized = normalizeKpiLabel(label);
  if (!clean || !normalized) return 0;
  let score = normalized.length;
  if (normalized.includes(" ")) score += 4;
  if (clean.length >= 16) score += 4;
  if (/^(suma|razem|subtotal|wynik)$/i.test(normalized)) score -= 8;
  if (/koszt|budzet|roznic|saldo|marza|wykonanie|przychod|brutto|netto/i.test(normalized)) score += 6;
  return score;
}

function dedupeKpiEntries(entries) {
  const bestByKey = new Map();
  entries.forEach((entry) => {
    const semantic = inferKpiSemanticBucket(entry.label);
    const valueKey = cleanSectionLabel(entry.value);
    const key = `${semantic}|${valueKey}`;
    const existing = bestByKey.get(key);
    if (!existing) {
      bestByKey.set(key, {
        ...entry,
        aliases: [],
      });
      return;
    }
    if (entry.label !== existing.label && !existing.aliases.includes(entry.label)) {
      existing.aliases.push(entry.label);
    }
    const existingCompositeScore = existing.score + scoreKpiLabelQuality(existing.label);
    const entryCompositeScore = entry.score + scoreKpiLabelQuality(entry.label);
    if (entryCompositeScore > existingCompositeScore) {
      bestByKey.set(key, {
        ...entry,
        aliases: Array.from(new Set([existing.label, ...existing.aliases])),
      });
    }
  });
  return Array.from(bestByKey.values());
}

function pushKpiEntry(entries, seen, labelText, valueText, valueRef, labelRef, valueCell, scoreExtras = 0) {
  const cleanLabel = cleanSectionLabel(labelText).replace(/[:\-]\s*$/, "");
  const cleanValue = cleanSectionLabel(valueText);
  if (!cleanLabel || !cleanValue) return;
  const seenKey = `${normalizeKpiLabel(cleanLabel)}|${valueRef}`;
  if (seen.has(seenKey)) return;
  seen.add(seenKey);

  const decoded = XLSX.utils.decode_cell(valueRef);
  let score = scoreExtras;
  if (typeof valueCell?.v === "number") score += 3;
  if (valueCell?.f) score += 2;
  if (/%|zl|zł|pln|eur|usd/i.test(cleanValue)) score += 2;
  if (isKpiLabelCandidate(cleanLabel)) score += 2;

  entries.push({
    label: cleanLabel,
    value: cleanValue,
    address: valueRef,
    labelAddress: labelRef,
    rowIndex0: decoded.r,
    colAbs: decoded.c,
    score,
  });
}

function findDistantSameRowKpiTarget(sheet, rowIndex0, labelColAbs, endColAbs) {
  if (!sheet) return null;
  const farCandidates = [];
  const maxOffset = Math.min(6, endColAbs - labelColAbs);
  for (let offset = 3; offset <= maxOffset; offset++) {
    const candidateCol = labelColAbs + offset;
    let gapHasContent = false;
    for (let mid = labelColAbs + 1; mid < candidateCol; mid++) {
      if (getCellDisplayText(sheet, rowIndex0, mid)) {
        gapHasContent = true;
        break;
      }
    }
    if (gapHasContent) continue;
    const valueRef = XLSX.utils.encode_cell({ r: rowIndex0, c: candidateCol });
    const valueCell = sheet[valueRef];
    const valueDisplay = cleanSectionLabel(getCellDisplayText(sheet, rowIndex0, candidateCol));
    if (!isKpiValueCandidate(valueCell, valueDisplay)) continue;
    farCandidates.push({
      valueRef,
      valueCell,
      valueDisplay,
      colAbs: candidateCol,
    });
  }
  return farCandidates.length === 1 ? farCandidates[0] : null;
}

function scanKpiZone(sheet, entries, seen, rowStart, rowEnd, colStart, colEnd) {
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = colStart; c <= colEnd; c++) {
      const labelText = getCellDisplayText(sheet, r, c);
      if (!isKpiLabelCandidate(labelText)) continue;

      const candidates = [
        { row: r, col: c + 1 },
        { row: r, col: c + 2 },
        { row: r + 1, col: c },
      ];

      candidates.forEach((candidate) => {
        if (candidate.row > rowEnd || candidate.col > colEnd) return;
        const valueRef = XLSX.utils.encode_cell({ r: candidate.row, c: candidate.col });
        const valueCell = sheet[valueRef];
        const valueDisplay = cleanSectionLabel(getCellDisplayText(sheet, candidate.row, candidate.col));
        if (!isKpiValueCandidate(valueCell, valueDisplay)) return;
        let score = 0;
        if (candidate.row === r) score += 2;
        if (candidate.col === c + 1) score += 1;
        pushKpiEntry(
          entries,
          seen,
          labelText,
          valueDisplay,
          valueRef,
          XLSX.utils.encode_cell({ r, c }),
          valueCell,
          score
        );
      });

      const distantTarget = findDistantSameRowKpiTarget(sheet, r, c, colEnd);
      if (distantTarget) {
        pushKpiEntry(
          entries,
          seen,
          labelText,
          distantTarget.valueDisplay,
          distantTarget.valueRef,
          XLSX.utils.encode_cell({ r, c }),
          distantTarget.valueCell,
          4
        );
      }
    }
  }

  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = colStart; c <= colEnd; c++) {
      const valueRef = XLSX.utils.encode_cell({ r, c });
      const valueCell = sheet[valueRef];
      const valueDisplay = cleanSectionLabel(getCellDisplayText(sheet, r, c));
      if (!isKpiValueCandidate(valueCell, valueDisplay)) continue;

      const leftLabel = c > colStart ? getCellDisplayText(sheet, r, c - 1) : "";
      const twoLeftLabel = c - 2 >= colStart ? getCellDisplayText(sheet, r, c - 2) : "";
      const aboveLabel = r > rowStart ? getCellDisplayText(sheet, r - 1, c) : "";
      const diagLabel = (r > rowStart && c > colStart) ? getCellDisplayText(sheet, r - 1, c - 1) : "";
      const candidates = [
        { label: leftLabel, ref: c > colStart ? XLSX.utils.encode_cell({ r, c: c - 1 }) : valueRef, bonus: 2 },
        { label: twoLeftLabel, ref: c - 2 >= colStart ? XLSX.utils.encode_cell({ r, c: c - 2 }) : valueRef, bonus: 1 },
        { label: aboveLabel, ref: r > rowStart ? XLSX.utils.encode_cell({ r: r - 1, c }) : valueRef, bonus: 1 },
        { label: diagLabel, ref: (r > rowStart && c > colStart) ? XLSX.utils.encode_cell({ r: r - 1, c: c - 1 }) : valueRef, bonus: 0 },
      ];

      candidates.forEach((candidate) => {
        if (!isKpiLabelCandidate(candidate.label)) return;
        pushKpiEntry(
          entries,
          seen,
          candidate.label,
          valueDisplay,
          valueRef,
          candidate.ref,
          valueCell,
          candidate.bonus
        );
      });
    }
  }
}

let kpiStamp = -1; // sheetDataStamp, z którego są currentKpiEntries
function collectKpiEntries(sheet, headerRow) {
  kpiStamp = sheetDataStamp;
  if (!sheet) return { entries: [], anchorRow: headerRow || 1 };
  const inferredAnchorRow = Math.max(1, detectHeaderRowSimple(sheet));
  const anchorRow = Math.max(1, headerRow || 1, inferredAnchorRow);
  if (anchorRow <= 1) return { entries: [], anchorRow };
  const entries = [];
  const seen = new Set();
  const effectiveRange = computeEffectiveSheetRange(sheet, anchorRow);
  const startRow = Math.max(effectiveRange.s.r, anchorRow - 8);
  const endRow = Math.max(startRow, anchorRow - 1);
  const endCol = effectiveRange.e.c;

  scanKpiZone(sheet, entries, seen, startRow, endRow, effectiveRange.s.c, endCol);

  const bottomStartRow = Math.max(anchorRow, effectiveRange.e.r - 4);
  if (bottomStartRow <= effectiveRange.e.r) {
    scanKpiZone(sheet, entries, seen, bottomStartRow, effectiveRange.e.r, effectiveRange.s.c, endCol);
  }

  return {
    anchorRow,
    entries: dedupeKpiEntries(entries).sort((a, b) => {
      if (b.score !== a.score) return b.score - a.score;
      return a.address.localeCompare(b.address, "pl");
    })
    .slice(0, 8),
  };
}

function renderKpiExtractor() {
  if (deferAnalysis("kpi")) return;
  if (!kpiSummaryEl || !kpiListEl) return;
  if (kpiStamp !== sheetDataStamp && workbook && workbook.Sheets[currentSheetName]) {
    const found = collectKpiEntries(workbook.Sheets[currentSheetName], currentHeaderRow);
    currentKpiEntries = found.entries;
    currentKpiAnchorRow = found.anchorRow;
  }
  kpiSummaryEl.replaceChildren();
  kpiListEl.replaceChildren();

  if (!currentHeaders.length || !currentKpiEntries.length) {
    renderInsightList(kpiSummaryEl, [], t("kpiSummaryEmpty"));
    kpiListEl.appendChild(createEmptyInsight(t("kpiListEmpty")));
    return;
  }

  renderInsightList(kpiSummaryEl, [
    { label: t("kpiCandidates"), value: String(currentKpiEntries.length), tone: "info" },
    {
      label: t("kpiSource"),
      value: currentKpiAnchorRow === currentHeaderRow
        ? t("kpiRowsAboveHeader", { row: currentHeaderRow })
        : t("kpiRowsAboveDetected", { row: currentKpiAnchorRow }),
      tone: currentKpiAnchorRow === currentHeaderRow ? "" : "info",
    },
  ], t("kpiNoSummary"));

  currentKpiEntries.forEach((entry) => {
    const item = document.createElement("div");
    item.className = "kpi-card";

    const label = document.createElement("div");
    label.className = "kpi-label";
    label.textContent = entry.label;

    const value = document.createElement("div");
    value.className = "kpi-value";
    value.textContent = entry.value;
    value.title = entry.aliases?.length
      ? t("kpiTitleAliases", { label: entry.label, value: entry.value, aliases: entry.aliases.join(", ") })
      : `${entry.label}: ${entry.value}`;

    const meta = document.createElement("div");
    meta.className = "kpi-meta";
    meta.textContent = entry.aliases?.length
      ? t("kpiMetaAliases", {
          address: entry.address,
          labelAddress: entry.labelAddress,
          aliases: entry.aliases.slice(0, 2).join(", "),
          more: entry.aliases.length > 2 ? ` +${entry.aliases.length - 2}` : "",
        })
      : t("kpiMetaPlain", { address: entry.address, labelAddress: entry.labelAddress });

    const actions = document.createElement("div");
    actions.className = "section-nav-actions";

    const btn = document.createElement("button");
    btn.className = "btn ghost btn-sm";
    btn.type = "button";
    btn.dataset.kpiAddress = entry.address;
    btn.textContent = t("kpiShowSource");

    actions.appendChild(btn);
    item.appendChild(label);
    item.appendChild(value);
    item.appendChild(meta);
    item.appendChild(actions);
    kpiListEl.appendChild(item);
  });
}

function focusKpiEntry(address) {
  const entry = currentKpiEntries.find((item) => item.address === address);
  if (!entry) return;
  const rowEl = tbodyEl.querySelector(`tr[data-row-index="${entry.rowIndex0}"]`)
    || (typeof swbVirt !== "undefined" ? swbVirt.ensureRowByIndex0(entry.rowIndex0) : null);
  if (rowEl) {
    rowEl.scrollIntoView({ behavior: "smooth", block: "center", inline: "nearest" });
  } else {
    toast(t("kpiAboveTable", { row: entry.rowIndex0 + 1 }), "info");
    if (tableWrapEl) {
      tableWrapEl.scrollTo({ top: 0, behavior: "smooth" });
    }
  }
  const relativeColIdx = entry.colAbs - currentStartCol;
  if (Number.isFinite(relativeColIdx) && relativeColIdx >= 0) {
    focusColumnProfile(relativeColIdx);
  }
}

function inferColumnProfileType(stats) {
  if (!stats || !stats.nonEmpty) return "pusta";
  const ratio = (count) => (stats.nonEmpty ? count / stats.nonEmpty : 0);
  const numberRatio = ratio(stats.numericCount);
  const dateRatio = ratio(stats.dateCount);
  const formulaRatio = ratio(stats.formulaCount);
  const textRatio = ratio(stats.textCount);

  if (formulaRatio >= 0.8) return "formuly";
  if (dateRatio >= 0.8) return "daty";
  if (numberRatio >= 0.8) return "liczby";
  if (textRatio >= 0.8) return "tekst";
  return "mixed";
}

function formatColumnProfileRange(profile) {
  if (!profile) return "";
  if (profile.type === "liczby" && Number.isFinite(profile.minValue) && Number.isFinite(profile.maxValue)) {
    return profile.time ? `${swbTimeText(profile.minValue)} -> ${swbTimeText(profile.maxValue)}` : `${profile.minValue} -> ${profile.maxValue}`;
  }
  if (profile.type === "daty" && profile.minDate instanceof Date && profile.maxDate instanceof Date) {
    return `${toDisplay(profile.minDate)} -> ${toDisplay(profile.maxDate)}`;
  }
  return "";
}

// Kolumna po kolumnie (yield po każdej), żeby liczenie po wpisie dało się podzielić na krótkie kawałki.
function* columnProfileSteps() {
  // Profile liczymy po WIDOCZNYM (przefiltrowanym) zbiorze — żeby „% wypełnienia",
  // liczba unikatów, zakresy itp. odpowiadały temu, co user widzi po filtrze, a nie
  // całemu plikowi. (W trybie „zaznacz"/podgląd viewRows = wszystkie, więc bez filtra
  // wynik jest jak dawniej.)
  const rows = viewRows;
  if (!currentHeaders.length || !rows.length) return [];
  const totalRows = rows.length;
  const realCols = swbRealHeaderCount();
  const totals = swbTotalCells();
  yield;
  const profileOf = (header, colIdx) => {
    const stats = {
      totals: 0, // komórki podsumowań („Razem”) — poza profilem: nie są danymi kolumny
      nonEmpty: 0,
      numericCount: 0,
      timeCount: 0, // godziny i czas trwania — też liczby (numericCount)
      dateCount: 0,
      textCount: 0,
      formulaCount: 0,
      longTextCount: 0,
      minValue: null,
      maxValue: null,
      minDate: null,
      maxDate: null,
      sum: 0,
      digits: 2, // miejsca po przecinku widoczne w komórkach
      unique: new Map(),
    };

    rows.forEach((row) => {
      const value = row.values[colIdx];
      const displayValue = getDisplayValue(row, colIdx);
      const text = String(displayValue ?? "").trim();
      if (text === "") return;
      const time = swbTimeValue(row, colIdx, value, text);
      const num = time ?? (typeof value === "number" ? value : null);
      if (totals.size && num != null && (colIdx < realCols
        ? totals.has(row.rowIndex0 * 16384 + currentStartCol + colIdx)
        : swbIsTotalRow(row))) { stats.totals += 1; return; }

      stats.nonEmpty += 1;
      stats.unique.set(text, (stats.unique.get(text) || 0) + 1);
      if (text.length > 60) stats.longTextCount += 1;

      if (typeof value === "string" && value.startsWith("=")) stats.formulaCount += 1;
      if (num != null) {
        stats.numericCount += 1;
        stats.sum += num;
        stats.digits = Math.max(stats.digits, time != null ? 6 : swbShownDecimals(text));
        stats.minValue = stats.minValue == null ? num : Math.min(stats.minValue, num);
        stats.maxValue = stats.maxValue == null ? num : Math.max(stats.maxValue, num);
      }
      if (time != null) { stats.timeCount += 1; return; } // to nie data z 1899 ani 1904 roku

      const asDate = parseDateFlexible(value);
      if (asDate instanceof Date) {
        stats.dateCount += 1;
        stats.minDate = !stats.minDate || asDate < stats.minDate ? asDate : stats.minDate;
        stats.maxDate = !stats.maxDate || asDate > stats.maxDate ? asDate : stats.maxDate;
      }

      if (typeof value === "string" && !(parseDateFlexible(value) instanceof Date) && !value.startsWith("=")) {
        stats.textCount += 1;
      } else if (!(value instanceof Date) && typeof value !== "number" && typeof value !== "string") {
        stats.textCount += 1;
      }
    });

    const emptyCount = totalRows - stats.totals - stats.nonEmpty;
    const uniqueCount = stats.unique.size;
    const topValues = Array.from(stats.unique.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, 3)
      .map(([label, count]) => ({ label, count }));
    const type = inferColumnProfileType(stats);
    const flags = [];
    let score = 0;

    if (stats.nonEmpty && stats.nonEmpty / totalRows <= 0.4) {
      flags.push("sparse");
      score += 2;
    }
    if (type === "mixed") {
      flags.push("mixed");
      score += 3;
    }
    if (stats.longTextCount > 0) {
      flags.push("longText");
      score += 1;
    }
    if (uniqueCount > Math.max(20, totalRows * 0.9) && type === "tekst") {
      flags.push("mostlyUnique");
      score += 1;
    }
    if (stats.formulaCount > 0 && stats.formulaCount / stats.nonEmpty >= 0.8) {
      flags.push("formulaColumn");
      score += 1;
    }
    if (emptyCount === totalRows) {
      flags.push("empty");
      score += 4;
    }

    return {
      header,
      colIdx,
      colAbs: currentStartCol + colIdx,
      nonEmpty: stats.nonEmpty,
      emptyCount,
      emptyPct: totalRows ? Math.round((emptyCount / totalRows) * 100) : 0,
      uniqueCount,
      numericCount: stats.numericCount,
      timeCount: stats.timeCount,
      sum: stats.sum,
      digits: stats.digits,
      type,
      topValues,
      rangeLabel: formatColumnProfileRange({
        type,
        time: stats.timeCount > 0 && stats.timeCount === stats.numericCount,
        minValue: stats.minValue,
        maxValue: stats.maxValue,
        minDate: stats.minDate,
        maxDate: stats.maxDate,
      }),
      flags,
      score,
    };
  };
  const profiles = [];
  for (const [colIdx, header] of currentHeaders.entries()) {
    profiles.push(profileOf(header, colIdx));
    yield;
  }

  return profiles.sort((a, b) => {
    if (b.score !== a.score) return b.score - a.score;
    if (a.emptyPct !== b.emptyPct) return b.emptyPct - a.emptyPct;
    return a.header.localeCompare(b.header, "pl");
  });
}

// Profile kolumn (Σ w dolnym pasku, „Układ arkusza”) są aktualne, gdy zgadza się i zestaw wierszy (viewRows to
// świeża tablica po każdym filtrze/sortowaniu), i pokolenie danych (sheetDataStamp). Nowy zestaw wierszy liczymy od
// razu, raz dla wszystkich. Sama zmiana danych (wpis, wklejenie, Cofnij, wynik z Workera…) liczy się chwilę później
// i po kawałku: 15 tys. wierszy × 20 kolumn to ok. 115 ms, a pisanie nie może na to czekać. Do tego czasu pasek ma
// aria-busy, a stare sumy są przygaszone (app.css).
/** @type {any} */
let lastProfiledViewRows = false;
let lastProfiledStamp = -1;
let columnProfilesTimer = 0;
/** @type {{ steps: Generator<void, any[], void>, stamp: number } | null} */
let columnProfilesJob = null;
const COLUMN_PROFILES_DELAY_MS = 120;

function setColumnProfiles(profiles) {
  lastProfiledViewRows = viewRows;
  lastProfiledStamp = sheetDataStamp;
  currentColumnProfiles = profiles;
  columnProfilesSettled();
}

function columnProfilesSettled() {
  columnProfilesJob = null;
  clearTimeout(columnProfilesTimer);
  columnProfilesTimer = 0;
  if (cellStatsBarEl) cellStatsBarEl.removeAttribute("aria-busy");
}

function ensureColumnProfilesFresh() {
  if (viewRows === lastProfiledViewRows) return; // zmienione same dane: policzy je scheduleColumnProfiles
  const steps = columnProfileSteps();
  let step = steps.next();
  while (!step.done) step = steps.next();
  setColumnProfiles(step.value);
}

// Wołane przez bumpSheetDataStamp, czyli przy każdej zmianie danych — także 500 razy w jednym wklejeniu.
function scheduleColumnProfiles() {
  if (columnProfilesTimer) return;
  if (cellStatsBarEl) cellStatsBarEl.setAttribute("aria-busy", "true");
  columnProfilesTimer = window.setTimeout(runColumnProfiles, COLUMN_PROFILES_DELAY_MS);
}

function runColumnProfiles() {
  columnProfilesTimer = 0;
  // inny zestaw wierszy: policzy go render tego widoku (ensureColumnProfilesFresh)
  if (viewRows !== lastProfiledViewRows || lastProfiledStamp === sheetDataStamp) { columnProfilesSettled(); return; }
  const scrolling = typeof swbVirt !== "undefined" && swbVirt.isScrolling && swbVirt.isScrolling();
  if (scrolling || (columnProfilesJob && columnProfilesJob.stamp !== sheetDataStamp)) {
    if (!scrolling) columnProfilesJob = null; // dane zmieniły się w trakcie — od nowa, po przerwie
    scheduleColumnProfiles();
    return;
  }
  if (!columnProfilesJob) columnProfilesJob = { steps: columnProfileSteps(), stamp: sheetDataStamp };
  const end = performance.now() + 8;
  let step = columnProfilesJob.steps.next();
  while (!step.done && performance.now() < end) step = columnProfilesJob.steps.next();
  if (!step.done) { columnProfilesTimer = window.setTimeout(runColumnProfiles, 0); return; }
  setColumnProfiles(step.value);
  renderCellStats();
  // panel mógł się w tym czasie narysować ze starymi profilami
  for (const key of ["inspector", "columns"]) if (ANALYSIS_PANELS[key].seen !== undefined) ANALYSIS_PANELS[key].seen = -1;
  scheduleAnalyses();
}

function renderColumnProfiles() {
  if (deferAnalysis("columns")) return;
  ensureColumnProfilesFresh();
  if (!columnProfilerEl) return;
  columnProfilerEl.replaceChildren();
  if (!currentColumnProfiles.length) {
    columnProfilerEl.appendChild(createEmptyInsight(t("columnProfilesEmpty")));
    return;
  }

  currentColumnProfiles.slice(0, 14).forEach((profile, index) => {
    const item = document.createElement("div");
    item.className = "column-profile-item";

    const top = document.createElement("div");
    top.className = "column-profile-top";

    const title = document.createElement("div");
    title.className = "column-profile-title";
    title.textContent = profile.header;

    const kind = document.createElement("div");
    kind.className = "column-profile-kind";
    kind.textContent = t("profType_" + profile.type);

    top.appendChild(title);
    top.appendChild(kind);

    const meta = document.createElement("div");
    meta.className = "column-profile-meta";
    meta.textContent = t("profMeta", { col: XLSX.utils.encode_col(profile.colAbs), empty: profile.emptyPct, unique: profile.uniqueCount });

    const stats = document.createElement("div");
    stats.className = "column-profile-stats";
    if (profile.rangeLabel) {
      const rangeChip = document.createElement("div");
      rangeChip.className = "column-profile-chip";
      rangeChip.textContent = profile.rangeLabel;
      stats.appendChild(rangeChip);
    }
    profile.topValues.forEach((entry) => {
      const chip = document.createElement("div");
      chip.className = "column-profile-chip";
      chip.textContent = `${entry.label.slice(0, 24)}${entry.label.length > 24 ? "..." : ""} ×${entry.count}`;
      stats.appendChild(chip);
    });

    if (profile.flags.length) {
      const flags = document.createElement("div");
      flags.className = "column-profile-flags";
      profile.flags.forEach((flag) => {
        const badge = document.createElement("div");
        badge.className = "column-profile-flag";
        badge.textContent = t("profFlag_" + flag);
        flags.appendChild(badge);
      });
      item.appendChild(top);
      item.appendChild(meta);
      if (stats.childNodes.length) item.appendChild(stats);
      item.appendChild(flags);
    } else {
      item.appendChild(top);
      item.appendChild(meta);
      if (stats.childNodes.length) item.appendChild(stats);
    }

    const actions = document.createElement("div");
    actions.className = "section-nav-actions";
    const btn = document.createElement("button");
    btn.className = "btn ghost btn-sm";
    btn.type = "button";
    btn.dataset.profileColIndex = String(profile.colIdx);
    btn.textContent = t("profJumpToCol");
    actions.appendChild(btn);
    item.appendChild(actions);

    columnProfilerEl.appendChild(item);
  });
}

function focusColumnProfile(colIdx) {
  if (!Number.isFinite(colIdx)) return;
  const cells = /** @type {NodeListOf<HTMLElement>} */ (theadEl.querySelectorAll(".guide-row .guide-cell"));
  const cell = cells[colIdx];
  if (cell && tableWrapEl) {
    const targetLeft = Math.max(0, cell.offsetLeft - 64);
    tableWrapEl.scrollTo({ left: targetLeft, behavior: "smooth" });
    syncHorizontalScrollbar();
    return;
  }
  toast(t("columnOutsideView"), "info");
}

function renderInsights() {
  if (deferAnalysis("insights")) return;
  const data = collectSheetInsights();
  renderInsightList(
    workbookInsightsEl,
    data.workbookRows || [],
    t("workbookInsightsEmpty")
  );
  renderInsightList(
    sheetInsightsEl,
    data.rows || [],
    t("sheetInsightsEmpty")
  );
  renderInsightFlags(data.flags || []);
}

/* ===================== Podsumowanie miesięczne =====================
   Generyczny rozkład danych na 12 ostatnich miesięcy wg dowolnej kolumny z datą.
   Działa na aktualnym widoku (po filtrach), więc np. po przefiltrowaniu po osobie
   pokazuje jej miesięczną częstotliwość. Miary: liczba wierszy / suma / średnia
   wybranej kolumny liczbowej. Pomyślane elastycznie — dla różnych arkuszy/przypadków. */
// dateCols: indeksy kolumn dat do grupowania po miesiącu (multi),
// measureCols: indeksy kolumn miary (multi — parowane pozycyjnie z dateCols per cykl),
// metric: occurrences|rows|sum|avg|min|max, months: okno, anchor: 'data'|'today', split: rozbicie.
/** @type {{ dateCols: number[] | null, metric: string, measureCols: number[] | null, months: number, anchor: string, split: boolean, gap: boolean }} */
let monthlySummaryState = { dateCols: null, metric: "occurrences", measureCols: null, months: 12, anchor: "data", split: true, gap: true };

const MONTH_ABBR = {
  pl: ["sty", "lut", "mar", "kwi", "maj", "cze", "lip", "sie", "wrz", "paź", "lis", "gru"],
  en: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
};
// Paleta segmentów słupków (rozbicie per kolumna) — wyraziste, ale w klimacie palety.
const MONTHLY_SEG_COLORS = ["#2f6f5c", "#b7791f", "#3b6fb0", "#9b59b6", "#cf6679", "#3aa394", "#d98324", "#6b8e23"];
function monthKeyLabel(key) {
  const m = /^(\d{4})-(\d{2})$/.exec(key);
  if (!m) return key;
  const lang = (typeof currentLang !== "undefined" && MONTH_ABBR[currentLang]) ? currentLang : "pl";
  return `${MONTH_ABBR[lang][parseInt(m[2], 10) - 1]} ${m[1]}`;
}
function lastNMonthKeys(endKey, n) {
  const m = /^(\d{4})-(\d{2})$/.exec(endKey);
  if (!m) return [];
  let y = parseInt(m[1], 10), mo = parseInt(m[2], 10) - 1;
  const keys = [];
  for (let i = 0; i < n; i++) {
    keys.unshift(`${y}-${String(mo + 1).padStart(2, "0")}`);
    mo--; if (mo < 0) { mo = 11; y--; }
  }
  return keys;
}
function formatMonthlyDate(ms) {
  const d = new Date(ms);
  if (isNaN(/** @type {any} */ (d))) return "";
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}
// Dni → „Xm Yd" (miesiąc = 30 dni, symetrycznie do parseDurationDaysFlexible).
function formatMonthlyDuration(days) {
  if (!isFinite(days)) return "0";
  const total = Math.max(0, Math.round(days));
  const m = Math.floor(total / 30);
  const d = total - m * 30;
  if (m && d) return `${m}m ${d}d`;
  if (m) return `${m}m`;
  return `${d}d`;
}
// Generyczne formatowanie wartości miary wg TYPU kolumny miary:
//  - 'date'     → śr./min/maks jako data (YYYY-MM-DD),
//  - 'duration' → suma/śr./min/maks jako „Xm Yd" (jak kolumna „Długość"),
//  - 'number'   → liczba; liczniki (occurrences/rows) → liczba całkowita.
function formatMonthlyValue(val, metric, measureType) {
  if (metric === "occurrences" || metric === "rows") return String(Math.round(val));
  if (measureType === "date" && (metric === "avg" || metric === "min" || metric === "max")) return formatMonthlyDate(val);
  if (measureType === "duration") return formatMonthlyDuration(val);
  if (measureType === "time") return swbTimeText(val);
  const rounded = SwbNumberFormat.round(val, 2);
  return (typeof formatStatNumber === "function") ? formatStatNumber(rounded) : String(rounded);
}

// ── Wspólne z Raportem (report.js): te same grupy, te same kolumny dat, ten sam odczyt daty ──

// Aplikacja numeruje powtórzone nagłówki („od (2)”, makeHeadersUnique) — bez tego dopisku znów są takie same.
function swbBareHeader(h) {
  return String(h ?? "").replace(/ \(\d+\)$/, "");
}

/**
 * Budowa tabeli dla Raportu, panelu miesięcznego i PDF. Jedyne miejsce, z którego ją biorą.
 * @typedef {object} SwbStructure
 * @property {string[]} headers
 * @property {number[][]} groups wiersz = grupa, pozycja = pole, wartość = kolumna albo -1; puste przed odpowiedzią i bez grup
 * @property {(string | number)[]} ids numer każdej grupy
 * @property {Map<number, { g: number, f: number }>} at kolumna → grupa i pole
 * @property {number[][]} series kolumny z numerem poza grupami („Kw1_Kwota, Kw2_Kwota”), liczone razem
 * @property {number[][]} alike te same serie, zanim ktoś rozdzielił je w oknie „Zmień”
 * @property {Set<number>} dates kolumny z datami
 * @property {Set<number>} serial kolumny dat, w których są tylko gołe numery Excela (46023)
 * @property {{ kind: string, cols: number[], group?: number, field?: string } | null} question na co czekamy
 * @property {number[]} asked wszystkie kolumny z pytań tego rodzaju: szybka odpowiedź załatwia je razem
 * @property {Set<number>} pending kolumny, których dotyczy pytanie; do odpowiedzi każda jest liczona osobno
 * @property {number[][]} guess przypuszczalne grupy, zanim padnie odpowiedź
 * @property {number[][][] | null} choices dwie szybkie odpowiedzi
 * @property {SwbAnswer | null} answer zapisana odpowiedź
 * @property {string[]} kinds rodzaj każdej kolumny bez poprawek użytkownika
 * @property {number[]} apart kolumny z numerem albo „całość”, które są poza grupami: wymienia je linia „Układ tabeli”
 */

/** Odpowiedź o układzie: g = grupy, k = rodzaj wskazanych kolumn, x = kolumny wyjęte z serii, liczone osobno.
 * @typedef {{ g: number[][], k?: Record<string, string>, x?: number[] }} SwbAnswer */

/** @type {{ model: any, wb: any, stamp: any, value: SwbStructure } | null} */
let _structureMemo = null; // na czas jednego przeliczenia, bo zmiana nazwy kolumny podmienia nagłówek w tej samej tablicy
/** @type {{ key: string, rows: any, wb: any, value: SwbStructure } | null} */
let _structureSheet = null; // arkusz: do zmiany danych, nagłówków albo odpowiedzi

/** @param {any} [model] widok panelu; bez niego (i dla zwykłego widoku) cały arkusz, żeby filtr nie zmieniał budowy tabeli
 * @returns {SwbStructure} */
function swbStructure(model = null) {
  if (_structureMemo?.model === model && _structureMemo.wb === workbook && _structureMemo.stamp === sheetDataStamp) return _structureMemo.value;
  const whole = !model || (model.mode !== "long" && model.headers.length === currentHeaders.length && model.headers.every((h, i) => h === currentHeaders[i]));
  let value;
  if (whole) {
    const answer = swbReadStructure();
    const key = JSON.stringify([sheetDataStamp, currentHeaders, answer]);
    if (_structureSheet?.key !== key || _structureSheet.rows !== baseRows || _structureSheet.wb !== workbook) {
      _structureSheet = { key, rows: baseRows, wb: workbook, value: swbReadTable(currentHeaders, baseRows, swbHeaderLabels(), answer) };
    }
    value = _structureSheet.value;
  } else value = swbReadTable(model.headers, model.rows, [], null);
  if (!_structureMemo) queueMicrotask(() => { _structureMemo = null; });
  _structureMemo = { model, wb: workbook, stamp: sheetDataStamp, value };
  return value;
}

// Kolumna bez nagłówka nazywa się w aplikacji swoją literą („C”) albo „Kolumna 3”; dla rozpoznania nie ma nazwy.
function swbOwnHeader(/** @type {unknown} */ h, /** @type {number} */ i) {
  const text = String(h ?? "");
  return text === swbExplainColLetter(currentStartCol + i) || /^(kolumna|column) ?\d+$/i.test(text) ? "" : text;
}

// Etykiety scalone nad nagłówkiem („1 Cykl” nad czterema kolumnami), powtórzone nad każdą swoją kolumną. Bez scaleń liczą się same
// napisy w wierszu tuż nad nagłówkiem („Zakup” i „Sprzedaż” nad pierwszą kolumną grupy). Jeden napis w pierwszej kolumnie to tytuł.
function swbHeaderLabels() {
  const ws = workbook?.Sheets?.[currentSheetName];
  const top = (currentHeaderRow || 1) - 1;
  for (let r = top - 1; ws && r >= Math.max(0, top - 4); r--) {
    const labels = currentHeaders.map((_, i) => {
      const c = currentStartCol + i;
      const m = currentMerges.find((x) => x.s.r <= r && x.e.r >= r && x.s.c <= c && x.e.c >= c && x.e.c > x.s.c);
      return m ? getCellDisplayText(ws, m.s.r, m.s.c) : "";
    });
    if (new Set(labels.filter(Boolean)).size > 1) return labels;
    if (r !== top - 1) continue;
    const loose = currentHeaders.map((_, i) => (typeof ws[XLSX.utils.encode_cell({ r, c: currentStartCol + i })]?.v === "string" ? getCellDisplayText(ws, r, currentStartCol + i) : ""));
    if (loose.some((l, i) => l && i > 0)) return loose;
  }
  return [];
}

const SWB_DOTTED_RE = /^\d{1,2}\.\d{1,2}\.\d{2}$/; // „1.2.24”: data albo numer wersji, rozstrzyga swbDottedDates

/** @returns {SwbStructure} */
function swbReadTable(headers, rows, labels, answer) {
  const named = headers.map(swbTimeName);
  const plainDate = new Set(); // kolumny, w których choć jedna data nie jest gołym numerem
  const cells = rows.filter((row) => !swbIsSectionRow(row)).map((row) => headers.map((_, c) => {
    const value = row.values?.[c] ?? getDisplayValue(row, c);
    if (value === null || value === undefined || value === "") return null;
    if (typeof value === "string" && (SWB_DOTTED_RE.test(value.trim()) || !/\d/.test(value))) return value;
    const date = swbDateIn(row, c, named[c]);
    if (!date) return swbTimeValue(row, c, value, getDisplayValue(row, c)) ?? value;
    if (!plainDate.has(c) && (typeof value !== "number" || !named[c] || swbDateIn(row, c, false))) plainDate.add(c);
    return date;
  }));
  const found = SwbTableStructure.recognize(headers.map(swbOwnHeader), cells, { labels });
  const question = answer ? null : found.asks[0] || null;
  let groups = (answer ? answer.g : question ? [] : found.rows).filter((g) => g.some((c) => c >= 0));
  if (groups.length < 2) groups = [];
  const at = new Map(groups.flatMap((row, g) => row.map((c, f) => /** @type {[number, { g: number, f: number }]} */ ([c, { g, f }])).filter(([c]) => c >= 0)));
  const idOf = (/** @type {number[]} */ row, /** @type {number} */ i) => {
    const id = found.guess.find((_, k) => found.rows[k].some((c) => c >= 0 && row.includes(c)))?.id ?? i + 1;
    return id < 100000 ? id : id % 100 ? `${String(id % 100).padStart(2, "0")}.${Math.floor(id / 100)}` : String(id / 100);
  };
  const fieldOf = (/** @type {number} */ c) => (at.has(c) ? groups.map((g) => g[at.get(c).f]).filter((x) => x >= 0) : [c]);
  const dates = new Set(found.dates);
  swbDottedDates(headers, found.dotted, cells, dates, fieldOf).forEach((c) => dates.add(c));
  // „Uwagi” z jedną liczbą to tekst: próg ten sam co w Raporcie (rpProfileColumns).
  const kinds = headers.map((_, c) => {
    const full = cells.filter((r) => r[c] !== null);
    return dates.has(c) ? "date" : !full.length ? "" : full.filter((r) => typeof r[c] === "number").length / full.length >= 0.8 ? "number" : "text";
  });
  [...dates].forEach((c) => fieldOf(c).forEach((x) => dates.add(x))); // dalsza grupa bywa prawie pusta
  Object.entries(answer?.k || {}).forEach(([c, kind]) => { if (kind === "date") dates.add(Number(c)); else dates.delete(Number(c)); });
  const alike = found.series.map((list) => list.filter((c) => !at.has(c))).filter((list) => list.length > 1);
  const split = Array.isArray(answer?.x) ? answer.x : [];
  const series = alike.map((list) => list.filter((c) => !split.includes(c))).filter((list) => list.length > 1);
  return {
    headers: headers.slice(),
    groups,
    ids: groups.map(idOf),
    at,
    series,
    alike,
    dates,
    serial: new Set([...dates].filter((c) => !fieldOf(c).some((x) => plainDate.has(x) || found.dotted.includes(x)) && cells.some((r) => r[c] instanceof Date))),
    question,
    asked: question ? found.asks.filter((a) => a.kind === question.kind).flatMap((a) => a.cols) : [],
    pending: new Set(question ? [...found.rows.flat(), ...found.asks.flatMap((a) => a.cols)].filter((c) => c >= 0) : []),
    guess: found.rows,
    choices: found.choices,
    answer,
    kinds,
    apart: [...new Set([...found.near, ...found.whole, ...alike.flat(), ...(answer ? [...found.rows.flat(), ...found.asks.flatMap((a) => a.cols)] : [])])]
      .filter((c) => c >= 0 && !question && !at.has(c) && !series.some((list) => list.includes(c))).sort((a, b) => a - b),
  };
}

// Które kolumny „1.2.24” to daty, a nie numery wersji. „Wersja”, „Kod” i podobne nigdy. Inne, gdy nazwa mówi o dacie, w tym samym
// polu jest prawdziwa data albo dzień czy miesiąc ma zero z przodu („05.05.26”). „Wizyta” także bez zera, ale tylko gdy nic temu nie
// przeczy: jest dzień większy niż 12, każdy tekst to prawdziwa data, a w tabeli nie ma innej kolumny z datami.
const SWB_VISIT_RE = /(^|[^\p{L}])(wizyta|visit)(?!\p{L})/iu;
function swbDottedDates(headers, dotted, cells, dates, fieldOf) {
  const texts = (/** @type {number} */ c) => cells.map((r) => r[c]).filter((v) => typeof v === "string" && /^\d+\.\d/.test(v.trim())).map((v) => v.trim());
  const isVisit = (/** @type {number[]} */ field) => {
    const all = field.flatMap(texts);
    return field.every((x) => SWB_VISIT_RE.test(headers[x]) && !/system|program|\b(nr|numer|number|no)\b/i.test(headers[x]))
      && all.some((v) => parseInt(v, 10) > 12) && all.every((v) => SWB_DOTTED_RE.test(v) && swbDateIn({ values: [v], display: [v] }, 0))
      && ![...dates].some((x) => !field.includes(x)) && !dotted.some((x) => !field.includes(x) && rpDateName(headers[x]));
  };
  return dotted.filter((/** @type {number} */ c) => {
    const h = String(headers[c] ?? "");
    if (/\bdat[ae]\b/i.test(h)) return true;
    if (/wersj|version|\bver\b|release|rewizj|revision|build/i.test(h) || classifyAggregationHeader(h) === "id") return false;
    const field = fieldOf(c);
    return rpDateName(h) || field.some((x) => dates.has(x) || texts(x).some((v) => SWB_DOTTED_RE.test(v) && !/^[1-9]\d?\.[1-9]/.test(v))) || isVisit(field);
  });
}

// Kolumny tego samego pola we wszystkich grupach (od, od2, od3…); poza grupami sama kolumna c.
function swbFieldCols(/** @type {SwbStructure} */ s, /** @type {number} */ c) {
  const own = s.at.get(c);
  return own ? s.groups.map((g) => g[own.f]).filter((x) => x >= 0) : [c];
}

// Kolumny liczone razem z kolumną c: to samo pole w innych grupach albo seria („Rata 1, Rata 2”).
function swbSumCols(/** @type {SwbStructure} */ s, /** @type {number} */ c) {
  return s.series.find((list) => list.includes(c)) || swbFieldCols(s, c);
}

// Pole kolumny c w tej grupie, w której stoi `near` (osoba z tego samego cyklu co data); -1 = ta grupa go nie ma.
// Kolumna spoza grup (Region, termin całego wiersza) jest wspólna dla wszystkich.
function swbGroupPeer(/** @type {SwbStructure} */ s, /** @type {number} */ c, /** @type {number} */ near) {
  const own = s.at.get(c);
  const other = s.at.get(near);
  return own && other ? s.groups[other.g][own.f] ?? -1 : c;
}

// ── Pamięć odpowiedzi ──
// Klucz to skrót nazwy pliku, arkusza i nagłówków, a wartość to same numery kolumn. Treści pliku (nagłówków, nazwisk) tu nie ma,
// więc plik z hasłem zapisuje się tak samo. Inny plik, arkusz albo zmieniony nagłówek = inny skrót = pytanie od nowa.
// shortcut: dwa pliki o tej samej nazwie, z tym samym arkuszem i nagłówkami mają wspólną odpowiedź; plik nie ma trwalszego numeru.
const SWB_STRUCTURE_KEY = "swb-table-structure";
const SWB_STRUCTURE_MAX = 200;
/** @type {Record<string, any>} */
let _structureAnswers = {}; // odpowiedzi z tej karty: działają też bez zapisu w przeglądarce i gdy druga karta nadpisze listę; null = skasowana, choć zapis się nie udał

function swbStructureId() {
  const real = currentHeaders.slice(0, swbRealHeaderCount()).map(swbOwnHeader);
  const text = [currentFileName || "", currentSheetName || "", currentHeaderRow || 0, ...real].join("\u001f");
  let a = 0xdeadbeef, b = 0x41c6ce57; // cyrb53
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    a = Math.imul(a ^ ch, 2654435761);
    b = Math.imul(b ^ ch, 1597334677);
  }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
}

/** @returns {Record<string, any>} */
function swbSavedStructures() {
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem(SWB_STRUCTURE_KEY) || "{}") || {}; } catch { /* uszkodzony wpis albo brak pamięci */ }
  return typeof saved === "object" ? saved : {};
}

/** Zapisana odpowiedź dla tego pliku, arkusza i nagłówków; uszkodzony wpis = brak odpowiedzi. */
function swbReadStructure() {
  const hit = { ...swbSavedStructures(), ..._structureAnswers }[swbStructureId()];
  if (!Array.isArray(hit?.g) || !hit.g.every(Array.isArray)) return null;
  const cols = hit.g.flat();
  const real = cols.filter((c) => c !== -1);
  if (!real.every((c) => Number.isInteger(c) && c >= 0 && c < currentHeaders.length) || new Set(real).size !== real.length || hit.g.some((g) => g.length !== hit.g[0].length)) return null;
  return hit;
}

/** Zapisz odpowiedź (null = zapomnij) i przelicz panel oraz otwarty Raport. Zwraca, czy zapis w przeglądarce się udał.
 * @param {SwbAnswer | null} answer */
function swbSaveStructure(answer) {
  const id = swbStructureId();
  const all = swbSavedStructures(); // świeżo z przeglądarki i zmieniamy tylko swój wpis: resztę mogła zmienić druga karta
  delete all[id]; // najnowsza odpowiedź na końcu listy
  _structureAnswers[id] = answer;
  if (answer) all[id] = answer;
  let saved = false;
  try {
    localStorage.setItem(SWB_STRUCTURE_KEY, JSON.stringify(Object.fromEntries(Object.entries(all).slice(-SWB_STRUCTURE_MAX))));
    saved = true;
    if (!answer) delete _structureAnswers[id];
  } catch { /* brak miejsca albo prywatne okno: zostaje pamięć tej karty */ }
  _structureMemo = null;
  _monthlyLayout = ""; // panel wybiera kolumny od nowa, także po samej zmianie rodzaju
  renderMonthlySummary();
  rpStructureChanged();
  return saved;
}

// Wybór kolumn w panelu miesięcznym to numery, więc ważne są tylko w tym arkuszu i układzie, w którym powstały. Obiektu `workbook`
// tu nie porównujemy: wstawienie wiersza podmienia go na nowy, choć plik i kolumny są te same.
/** @type {string | null} */
let _monthlyLayout = null;
function forgetOldMonthlyCols() {
  const key = JSON.stringify([swbStructureId(), swbStructure().groups]);
  if (_monthlyLayout !== null && _monthlyLayout !== key) {
    monthlySummaryState.dateCols = null;
    monthlySummaryState.measureCols = null;
    ANALYSIS_PANELS.monthly.kept = null;
  }
  _monthlyLayout = key;
}

// Nazwa samej daty: „od”, „C2_od”, „Start”, „Data wpisu”. „Do zapłaty” i „Dopłata od klienta” mają „do” i „od”, ale to kwoty.
function swbTimeName(header) {
  const h = normalizeAnalysisKey(parseRepeatedHeader(swbBareHeader(header).replace(/^\p{L}{1,6}\d+[_\-. ](?=\D)/u, ""))?.base);
  return classifyAggregationHeader(header) === "time" && !/\b(to|na) date\b/.test(h)
    && (/\b(data|date|created|closed)\b/.test(h) || !h.replace(/\b(month|miesiac|week|tydzien|quarter|kwartal|year|rok|start|end|od|do)\b/g, "").trim());
}

// Czy liczba w komórce to data: pokazana jako data (każda liczba na ekranie to jej dzień, miesiąc albo rok, a rok jest),
// z formatem daty w arkuszu („dddd”, „dd.mm”) albo, gdy `bare`, goły numer Excela (46023). „12”, „100 zł” i „10 szt.” nie,
// tak jak kwota 1905, która jako numer Excela też wypada w 1905 roku.
function swbNumberIsDate(row, c, value, shown, bare) {
  const d = value >= 1 && value < 2958466 ? parseDateFlexible(value) : null;
  if (!d) return false;
  const parts = (shown.replace(/\d{1,2}:\d{2}(:\d{2})?/g, " ").match(/\d+/g) || []).map(Number);
  const y = d.getFullYear();
  if (parts.every((n) => [d.getDate(), d.getMonth() + 1, y, y % 100].includes(n))
    && ((parts.includes(y) && value !== y) || (value >= 10000 && parts.length > 1 && parts.includes(y % 100)))) return true;
  if (bare && value >= 10000 && /^[\d\s.,]+$/.test(shown)) return true;
  if (row.isLongViewRow || !Number.isFinite(row.rowIndex0) || c >= swbRealHeaderCount()) return false;
  const z = workbook?.Sheets?.[currentSheetName]?.[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + c })]?.z;
  return isDateFormatCode(z) && /[dmy]/i.test(z);
}

// Data z komórki albo null: jedno miejsce dla panelu miesięcznego, czasu trwania i całego Raportu.
// bare = czy kolumna jest kolumną dat, w której goły numer Excela też jest datą.
function swbDateIn(row, c, bare = true) {
  const shown = String(getDisplayValue(row, c) ?? "").trim();
  const value = row.values?.[c] ?? shown;
  if (typeof value === "string" && !/\d/.test(value)) return null;
  if (swbTimeValue(row, c, value, shown) != null) return null; // godzina to nie data z 1899 roku
  const number = typeof value === "number" ? value : /^\d+(\.\d+)?$/.test(String(value).trim()) ? Number(value) : null;
  if (number !== null) return swbNumberIsDate(row, c, number, shown, bare) ? parseDateFlexible(number) : null;
  const d = parseDateFlexible(value);
  if (!d || Number.isNaN(d.getTime())) return null;
  // Nazwa miesiąca w tekście: przeglądarka robi z „maj 2026” styczeń, a z „Jan 1” rok 2001. Miesiąc i rok muszą być w tekście.
  const written = typeof value === "string" ? value : "";
  const month = (written.toLowerCase().match(/\p{L}+/gu) || []).map((w) => DATE_MONTH_MAP[w]).find(Boolean);
  if (month) {
    /** @type {string[]} */
    const parts = written.match(/\d+/g) || [];
    const hasYear = parts.includes(String(d.getFullYear())) || (parts.length > 1 && parts.includes(String(d.getFullYear() % 100).padStart(2, "0")));
    if (month !== d.getMonth() + 1 || !hasYear) return null;
  }
  return d;
}

// Liczba z komórki w kolumnie liczbowej, tak samo w panelu miesięcznym i w Raporcie. „12,50” i „100 zł” wpisane jako tekst też się
// liczą, a „Umowa 12” i „12 (było 15)” nie, chyba że człowiek ustawił kolumnie rodzaj „Liczba”.
function swbNumberIn(row, c) {
  const raw = row.values ? row.values[c] : null;
  const shown = getDisplayValue(row, c);
  const time = swbTimeValue(row, c, raw, shown);
  if (time != null) return time;
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : null;
  const text = String(shown ?? raw ?? "");
  if (!/\d/.test(text)) return null; // o rodzaj kolumny pytamy dopiero, gdy jest co czytać: ta funkcja działa na każdej komórce
  const forced = !row.isLongViewRow && swbStructure().answer?.k?.[c] === "number";
  if (raw instanceof Date) return forced ? fcFileSerial(raw) : null;
  return forced || /^[^\p{L}\d]*\d[\d\s.,]*\D*$/u.test(text) ? parseCellNumber(raw, shown) : null;
}

// Pasek sekcji to sama etykieta. Wiersz z danymi, omyłkowo wzięty za sekcję („1 | Osoba 2 | 16.4.2026”), liczy się.
function swbIsSectionRow(row) {
  return !row || (row.isSubheader && row.values.filter((v) => v != null && v !== "").length < 2);
}

// Każda data z podanych kolumn = jedno wystąpienie: fn(data, klucz miesiąca, wiersz, kolumna, która z kolei kolumna, nr wiersza).
function swbEachMonthDate(rows, cols, fn) {
  rows.forEach((row, ri) => {
    if (swbIsSectionRow(row)) return;
    cols.forEach((c, k) => {
      const d = swbDateIn(row, c);
      if (d) fn(d, `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`, row, c, k, ri);
    });
  });
}

// Kolumny z datami i oś czasu: kolumna z największą liczbą dat razem z tym samym polem w dalszych grupach. Kolumna samych gołych
// numerów Excela („od”: 46023…) tylko wtedy, gdy innej nie ma.
/** @param {any} model @param {any[]} [profiles] */
function swbMonthDateCols(model, profiles = model.headers.map((_, idx) => ({ idx }))) {
  const s = swbStructure(model);
  profiles.forEach((p) => { p.dateCount = s.dates.has(p.idx) ? model.rows.filter((row) => swbDateIn(row, p.idx)).length : 0; });
  const cols = profiles.filter((p) => p.dateCount > 0);
  const best = cols.filter((p) => p.dateCount > 1).sort((a, b) => (Number(s.serial.has(a.idx)) - Number(s.serial.has(b.idx))) || (b.dateCount - a.dateCount))[0];
  return { cols: best ? cols : [], picked: best ? swbFieldCols(s, best.idx).filter((c) => cols.some((p) => p.idx === c)) : [] };
}

function renderMonthlySummary() {
  if (deferAnalysis("monthly")) return;
  if (!monthlySummaryEl) return;
  monthlySummaryEl.replaceChildren();
  const model = (typeof currentDisplayModel !== "undefined" && currentDisplayModel) ? currentDisplayModel : getDisplayModel();
  if (!model || !Array.isArray(model.rows) || !model.rows.length) {
    monthlySummaryEl.appendChild(createEmptyInsight(t("monthlyNoData")));
    return;
  }
  forgetOldMonthlyCols();
  const profiles = collectAggregationProfiles(model);
  const structure = swbStructure(model);
  // Pytanie dotyczy całego arkusza, więc nie w widoku „szeroka na długą”, który ma inne kolumny.
  if (structure.question && structure === swbStructure()) monthlySummaryEl.appendChild(rpStructureNotice());
  const { cols: dateCols, picked } = swbMonthDateCols(model, profiles);
  if (!dateCols.length) {
    monthlySummaryEl.appendChild(createEmptyInsight(t("monthlyNoDate")));
    return;
  }
  const validIdx = new Set(dateCols.map((p) => p.idx));

  // Wybór kolumn dat (multi). Domyślnie SMART: wszystkie kolumny tego samego pola
  // (np. od/od2/od3) → łączny „obrót". Stan zapamiętany, jeśli wciąż poprawny.
  let selectedCols = Array.isArray(monthlySummaryState.dateCols)
    ? monthlySummaryState.dateCols.filter((i) => validIdx.has(i))
    : [];
  if (!selectedCols.length) selectedCols = picked;
  selectedCols.sort((a, b) => a - b); // rosnąco po indeksie → parowanie pozycyjne z miarami (cykl k)
  const selectedSet = new Set(selectedCols);
  monthlySummaryState.dateCols = selectedCols.slice(); // zapamiętaj efektywny wybór (do chipów)

  // Kandydaci na miarę: kolumny LICZBOWE/DURACJA oraz DATOWE. Daty można wskazać także te,
  // po których grupujemy — bo z 2+ kolumn z datą liczymy ODSTĘP (np. od→do = czas trzymania).
  const allDateIdx = new Set(dateCols.map((p) => p.idx));
  const kindOf = (p) => structure.answer?.k?.[p.idx]; // rodzaj wybrany w oknie „Zmień” wygrywa z rozpoznanym
  const isMeasure = (p) => kindOf(p) === "number" ? p.nonEmptyCount > 0 : p.nonEmptyCount >= 2 && (p.numericCount + p.durationCount) / p.nonEmptyCount >= 0.6;
  const measureFields = new Set(profiles.filter(isMeasure).flatMap((p) => swbSumCols(structure, p.idx)));
  const measureCandidates = profiles.filter((p) => kindOf(p) !== "text" && (isMeasure(p) || allDateIdx.has(p.idx)
    || (measureFields.has(p.idx) && (p.numericCount + p.durationCount > 0 || model.rows.some((row) => swbNumberIn(row, p.idx) != null)))));
  const aggMetric = (m) => m === "sum" || m === "avg" || m === "min" || m === "max";
  const levelMetric = (m) => m === "avg" || m === "min" || m === "max";
  const countMetric = (m) => m === "occurrences" || m === "rows";
  const typeOfMeasure = (idx) => {
    if (idx == null) return null;
    if (allDateIdx.has(idx)) return "date";
    const pr = profiles.find((p) => p.idx === idx);
    if (pr && pr.timeCount > 0 && pr.timeCount >= pr.nonEmptyCount / 2) return "time";
    if (pr && kindOf(pr) === "number") return "number";
    if (pr && pr.durationCount / pr.nonEmptyCount >= 0.5 && pr.durationCount >= pr.numericCount) return "duration";
    return "number";
  };

  // Miara = WIELE kolumn (chipy), parowana POZYCYJNIE z kolumnami dat (cykl k: data_k ↔ miara_k).
  // Dzięki temu „średni czas trzymania" liczy każdy Długość_k w miesiącu swojego od_k — uniwersalnie
  // dla wielu cykli. Smart domyślny: wszystkie kolumny tego samego pola co pierwsza (np. Długość, Długość2…).
  let selectedMeasures = [];
  if (measureCandidates.length) {
    selectedMeasures = Array.isArray(monthlySummaryState.measureCols)
      ? monthlySummaryState.measureCols.filter((i) => measureCandidates.some((p) => p.idx === i))
      : [];
    if (!selectedMeasures.length) {
      // Sensowny domyślny: preferuj DURACJĘ (np. „Długość"), potem liczbę nie-ID, na końcu cokolwiek.
      // Unikamy kolumn ID/„Nr." — średnia z nich jest bez sensu.
      const nonDate = measureCandidates.filter((p) => !allDateIdx.has(p.idx));
      const isId = (p) => (typeof classifyAggregationHeader === "function") && classifyAggregationHeader(p.header) === "id";
      const pref = nonDate.find((p) => typeOfMeasure(p.idx) === "duration")
        || nonDate.find((p) => !isId(p))
        || nonDate[0] || measureCandidates[0];
      selectedMeasures = swbSumCols(structure, pref.idx).filter((c) => measureCandidates.some((p) => p.idx === c));
    }
  }
  selectedMeasures.sort((a, b) => a - b);
  monthlySummaryState.measureCols = selectedMeasures.slice(); // zapamiętaj (do chipów)
  // Typ miary wg pierwszej wybranej: 'date' → wynik jako data; 'duration' → „Xm Yd"; 'number' → liczba.
  const measureType = selectedMeasures.length ? typeOfMeasure(selectedMeasures[0]) : null;
  // ODSTĘP dat: gdy wybrane 2+ kolumny z DATĄ, MOŻNA policzyć span między nimi (czas między datami).
  // Sterowane checkboxem (domyślnie włączony); wyłączony → daty traktujemy jak zwykłą miarę (avg/min/maks dat).
  const canGap = measureType === "date" && selectedMeasures.length >= 2;
  const measureIsGap = canGap && monthlySummaryState.gap !== false;
  const effectiveType = measureIsGap ? "duration" : measureType; // typ do formatowania/skalowania wyniku

  // Dozwolone miary: zawsze liczniki; przy mierze — śr./min/maks; suma dla liczb/duracji/odstępu (nie dla pojedynczej daty).
  const allowedMetrics = ["occurrences", "rows"];
  if (measureCandidates.length) {
    if (effectiveType !== "date") allowedMetrics.push("sum");
    allowedMetrics.push("avg", "min", "max");
  }
  let metric = monthlySummaryState.metric || "occurrences";
  if (metric === "count") metric = "occurrences"; // migracja starej nazwy
  if (!allowedMetrics.includes(metric)) metric = "occurrences";

  const monthsCount = [3, 6, 12, 24, 36].includes(monthlySummaryState.months) ? monthlySummaryState.months : 12;
  const anchor = monthlySummaryState.anchor === "today" ? "today" : "data";
  const canSplit = selectedCols.length > 1;
  const split = canSplit && monthlySummaryState.split !== false;
  const rangeScale = effectiveType === "date" && levelMetric(metric); // daty: skaluj słupki do zakresu, nie od zera

  // Wartość miary z DANEJ kolumny (typ wg measureType). Data → ms; duracja → dni; liczba → liczba.
  const measureValueOfCol = (row, colIdx) => {
    if (colIdx == null) return null;
    const raw = (row.values ? row.values[colIdx] : null) ?? getDisplayValue(row, colIdx);
    if (measureType === "date") return swbDateIn(row, colIdx)?.getTime() ?? null;
    if (measureType === "duration") return parseDurationDaysFlexible(raw);
    if (measureType === "time") return swbTimeValue(row, colIdx, raw, getDisplayValue(row, colIdx));
    return swbNumberIn(row, colIdx);
  };
  // Odstęp dat: span (max − min) wybranych kolumn z datą w wierszu, w dniach (→ duracja „Xm Yd").
  const DAY_MS = 86400000;
  const gapValueOf = (row) => {
    const ms = [];
    selectedMeasures.forEach((ci) => {
      const d = swbDateIn(row, ci);
      if (d) ms.push(d.getTime());
    });
    if (ms.length < 2) return null;
    return (arrMax(ms) - arrMin(ms)) / DAY_MS;
  };
  // Parowanie pozycyjne: cykl k (k-ta wybrana data) ↔ k-ta wybrana miara. Jedna miara → dla
  // wszystkich cykli; za mało miar → ostatnia powtórzona; brak miary/licznik → null.
  // W powtarzających się grupach miara jest z tej samej grupy co data, także gdy grupa jej nie ma (wtedy brak).
  // Jedna miara wskazana ręcznie z kilku zostaje wspólna dla wszystkich dat.
  const { at } = structure;
  const measureField = at.get(selectedMeasures[0])?.f;
  const byGroup = measureField !== undefined && selectedMeasures.every((c) => at.get(c)?.f === measureField) && selectedCols.every((c) => at.has(c))
    && (selectedMeasures.length > 1 || measureCandidates.filter((p) => at.get(p.idx)?.f === measureField).length === 1);
  const measureForPosition = (k) => {
    if (!aggMetric(metric) || !selectedMeasures.length) return null;
    if (byGroup) {
      const c = swbGroupPeer(structure, selectedMeasures[0], selectedCols[k]);
      return selectedMeasures.includes(c) ? c : null;
    }
    if (selectedMeasures.length === 1) return selectedMeasures[0];
    return selectedMeasures[k] != null ? selectedMeasures[k] : selectedMeasures[selectedMeasures.length - 1];
  };
  // Jedna data w wierszu, a miary nie są podzielone na grupy razem z nią („Data, Magazyn 1..3”): liczą się wszystkie, jak w Raporcie.
  const allMeasures = selectedCols.length === 1 && (!at.has(selectedCols[0]) || selectedMeasures.every((c) => !at.has(c)));
  const newAgg = () => ({ occ: 0, rows: new Set(), sum: 0, n: 0, min: Infinity, max: -Infinity });
  const addToAgg = (a, rowId, values) => {
    a.occ += 1; a.rows.add(rowId);
    if (!aggMetric(metric)) return;
    values.forEach((mv) => { if (mv == null) return; a.sum += mv; a.n += 1; if (mv < a.min) a.min = mv; if (mv > a.max) a.max = mv; });
  };
  const aggValue = (a) => {
    if (!a) return 0;
    if (metric === "rows") return a.rows.size;
    if (metric === "sum") return a.sum;
    if (metric === "avg") return a.n ? a.sum / a.n : 0;
    if (metric === "min") return a.n ? a.min : 0;
    if (metric === "max") return a.n ? a.max : 0;
    return a.occ;
  };
  const aggHas = (a) => (a ? (countMetric(metric) ? a.occ > 0 : a.n > 0) : false);

  // Kubełkowanie po roku-miesiącu; każda wybrana kolumna daty liczona osobno + per-kolumna.
  const buckets = new Map();
  let maxKey = null;
  let gapRow = null; // odstęp liczony raz na wiersz
  let gap = null;
  swbEachMonthDate(model.rows, selectedCols, (_d, key, row, ci, k, ri) => {
    const rowId = (typeof row.rowIndex0 === "number") ? row.rowIndex0 : ri;
    if (measureIsGap && gapRow !== row) { gapRow = row; gap = gapValueOf(row); }
    const mv = measureIsGap ? [gap] : (allMeasures ? selectedMeasures : [measureForPosition(k)]).map((c) => measureValueOfCol(row, c)); // odstęp lub miara cyklu
    let b = buckets.get(key);
    if (!b) { b = newAgg(); b.byCol = {}; buckets.set(key, b); }
    addToAgg(b, rowId, mv);
    let bc = b.byCol[ci];
    if (!bc) { bc = newAgg(); b.byCol[ci] = bc; }
    addToAgg(bc, rowId, mv);
    if (maxKey == null || key > maxKey) maxKey = key;
  });
  if (!maxKey) { monthlySummaryEl.appendChild(createEmptyInsight(t("monthlyNoDate"))); return; }

  const todayKey = (() => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; })();
  const endKey = anchor === "today" ? todayKey : maxKey;
  const months = lastNMonthKeys(endKey, monthsCount);
  const rowsData = months.map((key) => {
    const b = buckets.get(key);
    return { key, agg: b, val: aggValue(b), has: aggHas(b), occ: b ? b.occ : 0, byCol: b ? b.byCol : {} };
  });
  const totalCount = rowsData.reduce((s, r) => s + r.occ, 0);
  const segColorFor = (pos) => MONTHLY_SEG_COLORS[pos % MONTHLY_SEG_COLORS.length];

  // Skalowanie długości słupka. Zero-based dla liczników/sum/liczb; range-based dla dat
  // (śr./min/maks daty to „poziom", nie ilość — słupek od najwcześniejszej do najpóźniejszej).
  const presentVals = rowsData.filter((r) => r.has).map((r) => r.val);
  const minVal = presentVals.length ? arrMin(presentVals) : 0;
  const maxVal = Math.max(1, ...presentVals.map((v) => Math.abs(v)));
  const scaleOverall = (val, has) => {
    if (!has) return 0;
    if (rangeScale) return maxVal > minVal ? Math.round(10 + ((val - minVal) / (maxVal - minVal)) * 90) : 60;
    return Math.max(val > 0 ? 3 : 0, Math.round((Math.abs(val) / maxVal) * 100));
  };

  // ── kontrolki ──
  const mkSelect = (ctrl, value, label, options) => {
    const lab = document.createElement("label");
    lab.className = "field";
    lab.textContent = label;
    const sel = document.createElement("select");
    sel.dataset.monthlyControl = ctrl;
    options.forEach((o) => {
      const op = document.createElement("option");
      op.value = String(o.value);
      op.textContent = o.text;
      if (String(o.value) === String(value)) op.selected = true;
      sel.appendChild(op);
    });
    lab.appendChild(sel);
    return lab;
  };

  const controls = document.createElement("div");
  controls.className = "monthly-controls";

  // Wspólny builder chipów (multi-select) — dla dat i dla miar.
  const mkChips = (attr, candidates, selSet, withTypeMarker) => {
    const wrap = document.createElement("div");
    wrap.className = "monthly-chips";
    candidates.forEach((p) => {
      const on = selSet.has(p.idx);
      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = "monthly-chip" + (on ? " active" : "");
      chip.dataset[attr] = String(p.idx);
      chip.setAttribute("aria-pressed", on ? "true" : "false");
      let label = p.header;
      if (withTypeMarker) {
        const isDate = allDateIdx.has(p.idx);
        const isDur = !isDate && p.durationCount / p.nonEmptyCount >= 0.5 && p.durationCount >= p.numericCount;
        label += isDate ? " 📅" : isDur ? " ⏱" : "";
      }
      chip.textContent = label;
      wrap.appendChild(chip);
    });
    return wrap;
  };
  const fieldWrap = (labelText, cls, child, hint) => {
    const w = document.createElement("div");
    w.className = "field" + (cls ? " " + cls : "");
    w.textContent = labelText;
    if (hint) { w.setAttribute("data-hint", hint); w.setAttribute("data-hint-touch", "on"); w.setAttribute("data-hint-tap", ""); }
    w.appendChild(child);
    return w;
  };

  const metricLabels = {
    occurrences: t("monthlyMetricOccurrences"),
    rows: t("monthlyMetricRows"),
    sum: t("monthlyMetricSum"),
    avg: t("monthlyMetricAvg"),
    min: t("monthlyMetricMin"),
    max: t("monthlyMetricMax"),
  };
  // Kolejność jak naturalne zdanie: 1) Co policzyć → 2) z których kolumn → 3) wg jakiej daty (miesiąc).
  controls.appendChild(mkSelect("metric", metric, t("monthlyMetricQ"),
    allowedMetrics.map((m) => ({ value: m, text: metricLabels[m] }))));
  if (aggMetric(metric) && measureCandidates.length) {
    controls.appendChild(fieldWrap(t("monthlyMeasureOf"), "monthly-measure-field",
      mkChips("monthlyMeasurecol", measureCandidates, new Set(selectedMeasures), true), t("monthlyMeasureHint")));
    // Wykryto 2+ kolumny z datą → checkbox włączający liczenie ODSTĘPU między nimi.
    if (canGap) {
      const gapLabel = document.createElement("label");
      gapLabel.className = "field checkbox monthly-gap-field";
      const gcb = document.createElement("input");
      gcb.type = "checkbox";
      gcb.dataset.monthlyControl = "gap";
      gcb.checked = measureIsGap;
      gapLabel.appendChild(gcb);
      gapLabel.appendChild(document.createTextNode(" " + t("monthlyGapToggle")));
      controls.appendChild(gapLabel);
    }
  }
  controls.appendChild(fieldWrap(t("monthlyDateGroup"), "monthly-cols-field",
    mkChips("monthlyDatecol", dateCols, selectedSet, false)));
  controls.appendChild(mkSelect("months", monthsCount, t("monthlyWindow"),
    [3, 6, 12, 24, 36].map((n) => ({ value: n, text: t("monthlyMonthsOption", { n }) }))));
  controls.appendChild(mkSelect("anchor", anchor, t("monthlyAnchor"), [
    { value: "data", text: t("monthlyAnchorData") },
    { value: "today", text: t("monthlyAnchorToday") },
  ]));
  if (canSplit) {
    const splitLabel = document.createElement("label");
    splitLabel.className = "field checkbox";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.dataset.monthlyControl = "split";
    cb.checked = split;
    splitLabel.appendChild(cb);
    splitLabel.appendChild(document.createTextNode(" " + t("monthlySplit")));
    controls.appendChild(splitLabel);
  }
  monthlySummaryEl.appendChild(controls);

  // ── Podsumowanie zapytania prostym językiem (readback) — czytelny tytuł nad wynikami ──
  const readWhat = {
    occurrences: t("monthlyReadOccurrences"),
    rows: t("monthlyReadRows"),
    sum: t("monthlyMetricSum"),
    avg: t("monthlyMetricAvg"),
    min: t("monthlyMetricMin"),
    max: t("monthlyMetricMax"),
  }[metric] || metricLabels[metric];
  let whatPhrase = readWhat;
  if (aggMetric(metric) && selectedMeasures.length) {
    const names = selectedMeasures.map((i) => { const p = measureCandidates.find((x) => x.idx === i); return p ? p.header : String(i); }).join(", ");
    whatPhrase += " " + t(measureIsGap ? "monthlyReadGap" : "monthlyReadOf", { col: names });
  }
  const dateNames = selectedCols.map((ci) => { const p = dateCols.find((x) => x.idx === ci); return p ? p.header : String(ci); }).join(", ");
  const query = document.createElement("div");
  query.className = "monthly-query";
  query.textContent = t("monthlyReadback", { what: whatPhrase, dates: dateNames });
  monthlySummaryEl.appendChild(query);

  const note = document.createElement("div");
  note.className = "monthly-note";
  note.textContent = t("monthlyTotalRows", { count: totalCount });
  monthlySummaryEl.appendChild(note);

  // ── legenda (gdy rozbicie na kolumny) ──
  if (split) {
    const legend = document.createElement("div");
    legend.className = "monthly-legend";
    selectedCols.forEach((ci, pos) => {
      const profile = dateCols.find((p) => p.idx === ci);
      const li = document.createElement("span");
      li.className = "monthly-legend-item";
      const sw = document.createElement("span");
      sw.className = "monthly-swatch";
      sw.style.background = segColorFor(pos);
      li.appendChild(sw);
      li.appendChild(document.createTextNode(profile ? profile.header : String(ci)));
      legend.appendChild(li);
    });
    monthlySummaryEl.appendChild(legend);
  }

  // ── paski miesięczne ──
  // Zawsze JEDEN słupek; przy rozbiciu kolorowe segmenty per kolumna na tym samym słupku.
  // Dla miar addytywnych (wystąpienia/suma) szerokość segmentu = dokładny udział wartości.
  // Dla nie-addytywnych (wiersze/śr./min/maks) segmenty pokazują udział kolumn (kompozycja),
  // a DOKŁADNE wartości per kolumna są w tooltipie (cursor-hint) na wyniku przy słupku.
  const additive = metric === "occurrences" || metric === "sum";
  const list = document.createElement("div");
  list.className = "monthly-list";
  rowsData.forEach((r) => {
    const item = document.createElement("div");
    item.className = "monthly-row";
    const lab = document.createElement("div");
    lab.className = "monthly-label";
    lab.textContent = monthKeyLabel(r.key);
    const track = document.createElement("div");
    track.className = "monthly-track";
    const bar = document.createElement("div");
    bar.className = "monthly-bar";
    bar.style.width = `${scaleOverall(r.val, r.has)}%`;

    // dane per kolumna dla tego miesiąca
    const colData = selectedCols.map((ci, pos) => {
      const bc = r.byCol[ci];
      const ph = dateCols.find((p) => p.idx === ci);
      return { ci, pos, has: aggHas(bc), v: aggValue(bc), header: ph ? ph.header : String(ci) };
    });

    if (split && r.has) {
      bar.classList.add("split");
      const base = colData.reduce((s, c) => s + (c.has ? Math.max(0, c.v) : 0), 0) || 1;
      colData.forEach((c) => {
        if (!c.has || c.v <= 0) return;
        const seg = document.createElement("div");
        seg.className = "monthly-seg";
        seg.style.width = `${(Math.max(0, c.v) / base) * 100}%`;
        seg.style.background = segColorFor(c.pos);
        bar.appendChild(seg);
      });
    }
    track.appendChild(bar);

    const val = document.createElement("div");
    val.className = "monthly-value";
    val.textContent = r.has ? formatMonthlyValue(r.val, metric, effectiveType) : "0";
    // Tooltip (cursor-hint): dokładny wynik per kolumna — także dla miar nie-addytywnych.
    if (selectedCols.length > 1 && r.has) {
      const parts = colData.filter((c) => c.has).map((c) => `${c.header}: ${formatMonthlyValue(c.v, metric, effectiveType)}`);
      if (parts.length) {
        const hint = parts.join("  ·  ");
        val.classList.add("monthly-value-hint");
        val.setAttribute("data-hint", "");
        val.setAttribute("data-hint-pl", hint);
        val.setAttribute("data-hint-en", hint);
        val.setAttribute("data-hint-touch", "on");
        val.setAttribute("data-hint-tap", "");   // dotyk: tap = zerknięcie, przytrzymanie = trzymaj
        val.setAttribute("data-hint-fade", "");  // płynne zniknięcie po „zerknięciu"
        val.setAttribute("data-hint-delay", "0.4");
      }
    }

    item.appendChild(lab);
    item.appendChild(track);
    item.appendChild(val);
    list.appendChild(item);
  });
  monthlySummaryEl.appendChild(list);
}
