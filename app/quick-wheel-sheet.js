// @ts-check
// quick-wheel-sheet.js — wpięcie wspólnego koła poleceń (quick-wheel.js) w Sheet Workbench.
// Koło to SKRÓT do istniejących poleceń (te same przyciski i panele co wstążka) — niczego nowego tu nie ma.
// Rejestr poniżej to tylko NADPISANIA (opis, skrót, miejsca, danger) i polecenia spoza wstążki; resztę wykrywa discoverRibbon() z przycisków
// wstążki (wykryte = „auto”: bez szybkiego ruchu). Przy dodaniu przycisku do wstążki zwykle nic tu nie zmieniasz. Patrz AGENTS.md.
//
// Otwarcie: środkowy przycisk myszy albo przytrzymane Q (touchpad Maca / iPad; krótkie stuknięcie Q pisze jak zawsze);
// na tablecie dotykowym (iPad bez myszy) także stuknięcie dwoma palcami naraz. Na TELEFONIE koła nie ma (decyzja Mateusza:
// palec zasłania wycinki, gesty są zajęte, a jest pasek poleceń).
// Układ (jeden dla całej rodziny aplikacji, patrz README w quick-wheel.js): góra = Szukaj, dół = Zapisz (kotwice, zawsze te same),
// dolne skosy = 2 „ostatnio użyte”, a 4 miejsca z boków (NE, E, W, NW) zależą od tego, nad czym otwarto koło:
//   komórka          Kopiuj · Pokaż tylko takie · Ukryj takie · Edytuj komórkę
//   zaznaczony zakres  Kopiuj · Pokaż tylko takie · Ukryj takie · Wyczyść zawartość   (komórka W OBRĘBIE zaznaczenia wielu komórek)
//   nagłówek kolumny   Sortuj rosnąco · Sortuj malejąco · Szukaj w kolumnie · Zmień nazwę   (nagłówek albo litera kolumny)
//   numer wiersza      Zaznacz wiersz · Wstaw wyżej · Wstaw niżej · Kopiuj wiersz (Usuń celowo bez koła: wybór po puszczeniu gestu)
//   gdzie indziej      Filtry · Wpisywanie · Raport · Spisywanie  (jak dotąd)
// To ustawienia domyślne: zębatka pod kołem otwiera edytor, w którym każde miejsce (komórka, zakres, nagłówek kolumny, numer wiersza,
// reszta ekranu) ma własne 4 polecenia z boków, a obie kotwice (góra, dół) da się zmienić; zapis w localStorage (swb-quick-wheel-layout-v1).
// Pierwsze trzy miejsca komórki i zakresu są te same, żeby ręka się nie myliła. Polecenia kontekstowe to te same działania,
// co w menu prawego przycisku komórki / nagłówka / numeru wiersza — koło woła tamte funkcje, niczego nie powiela.
// „Ostatnie” to polecenia z puli poniżej, których ostatnio używasz — z koła, ze wstążki albo z szyny paneli; dopóki historia
// jest pusta, koło podpowiada pierwsze z puli. Nie dublują kotwic ani poleceń z boków (w komórce wskakują tam np. Filtry i Wpisywanie).

const swbQuickWheel = (() => {
  if (typeof SwbQuickWheel === "undefined") return null;
  const tr = (k) => (typeof t === "function" ? t(k) : k);
  const byId = (id) => /** @type {HTMLButtonElement | null} */ (document.getElementById(id));
  const hasFile = () => typeof currentHeaders !== "undefined" && currentHeaders.length > 0;
  const clickBtn = (id) => () => byId(id)?.click();
  const needsFile = () => !hasFile();
  const rail = (key) => () => {
    if (typeof swbRail !== "undefined" && swbRail?.showKey) swbRail.showKey(key);
    else if (typeof setSidebarOpen === "function") setSidebarOpen(true);
  };
  const panel = (id) => () => {
    if (typeof swbRibbon !== "undefined" && swbRibbon?.openPanel) swbRibbon.openPanel(id);
    else if (typeof setSidebarOpen === "function") setSidebarOpen(true);
  };
  const btnOff = (id) => () => { const b = byId(id); return !hasFile() || !b || b.disabled; };

  // track = selektor kontrolki, której kliknięcie poza kołem liczy się jako „użyte”.
  const ICON = {
    search: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>',
    filters: '<path d="M22 3H2l8 9.46V19l4 2v-8.54z"/>',
    entry: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
    report: '<path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5z"/><path d="M14 2v6h6M8 13h8M8 17h5"/>',
    transcribe: '<path d="m3 17 2 2 4-4M3 7l2 2 4-4M13 6h8M13 12h8M13 18h8"/>',
    sort: '<path d="m3 8 4-4 4 4M7 4v16M21 16l-4 4-4-4M17 20V4"/>',
    check: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/>',
    formulas: '<path d="M18 7V5H6l6 7-6 7h12v-2"/>',
    overview: '<path d="M3 3v18h18M7 16v-5M12 16V8M17 16v-8"/>',
    agg: '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="8.5" y="14" width="7" height="7" rx="1"/>',
    edit: '<path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6"/>',
    view: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7z"/><circle cx="12" cy="12" r="3"/>',
    anon: '<path d="M9.9 4.2A10 10 0 0 1 12 4c7 0 10 8 10 8a15 15 0 0 1-2.2 3.2M6.6 6.6A15 15 0 0 0 2 12s3 8 10 8a10 10 0 0 0 5.4-1.6M2 2l20 20"/>',
    exportCsv: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5M12 15V3"/>',
    keys: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>',
    colorRules: '<path d="M3 5h11M3 12h7M3 19h7"/><rect x="14" y="10" width="7" height="11" rx="1.5"/><path d="M14 15.5h7"/>',
    copy: '<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v1"/>',
    showOnly: '<path d="M22 3H2l8 9.46V19l4 2v-8.54z"/><path d="m9 8 1.5 1.5L13 7"/>',
    hide: '<path d="M22 3H2l8 9.46V19l4 2v-8.54z"/><path d="m8 6 4 4M12 6l-4 4"/>',
    clear: '<path d="m7 21-4-4a2 2 0 0 1 0-2.8l10-10a2 2 0 0 1 2.8 0l5 5a2 2 0 0 1 0 2.8L12 21z"/><path d="M22 21H7M5 11l9 9"/>',
    sortAsc: '<path d="m3 8 4-4 4 4M7 4v16M13 6h8M13 12h6M13 18h4"/>',
    sortDesc: '<path d="m3 16 4 4 4-4M7 20V4M13 6h4M13 12h6M13 18h8"/>',
    rename: '<path d="M9 4h6M9 20h6M12 4v16"/>',
    editCell: '<rect x="3" y="6" width="18" height="12" rx="2"/><path d="M12 9.5v5"/>',
    searchCol: '<circle cx="10" cy="10" r="6"/><path d="m21 21-6.3-6.3M7 10h6"/>',
    selectRow: '<rect x="3" y="9" width="18" height="6" rx="1"/><path d="M3 4h18M3 20h18"/>',
    insAbove: '<rect x="3" y="12" width="18" height="8" rx="1"/><path d="M12 3v6M9 6h6"/>',
    insBelow: '<rect x="3" y="4" width="18" height="8" rx="1"/><path d="M12 15v6M9 18h6"/>',
    resetFilters: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>',
  };
  const cmd = (id, key, icon, run, extra = {}) => ({ id, label: () => tr(key), desc: () => tr(`${key}Desc`), icon: ICON[icon], run, ...extra });
  // places = gdzie polecenie działa (bez `places` = wszędzie, także jako kotwica). Polecenia komórki potrzebują komórki (td),
  // kolumny i wiersza — komórki, nagłówka kolumny albo numeru wiersza, z których znamy kolumnę/wiersz.
  const CELLISH = ["cell", "range"];
  const COLISH = ["cell", "range", "col"];
  const ROWISH = ["cell", "range", "row"];

  // Polecenia niszczące (kasują dane) mają `danger: true` — szybki ruch (tryb ekspercki) ich nie uruchamia, tylko pokazuje koło.
// Dziś jest tylko „Wyczyść zawartość”; wstawianie wierszy dodaje puste miejsce, a Usuń wiersz celowo nie ma koła.
// ── kotwice (góra, dół) i polecenia domyślne (boki, gdy pod kursorem nie ma niczego szczególnego) ──
  const SEARCH = cmd("search", "qwSearch", "search", () => { if (typeof openQuickSearchPopup === "function") openQuickSearchPopup(); }, { disabled: needsFile, hint: "/" });
  const SAVE = cmd("save", "qwSave", "save", () => { const b = byId("saveBtn"); if (b && !b.disabled) b.click(); else byId("saveAsBtn")?.click(); }, { disabled: btnOff("saveAsBtn"), hint: swbKeysText("Ctrl/⌘+S") });
  const FILTERS = cmd("filters", "qwFilters", "filters", rail("filters"), { disabled: needsFile, rb: "rb-rail-filters", track: "#panelToggle" });
  const ENTRY = cmd("entry", "qwEntry", "entry", clickBtn("entryBtn"), { disabled: btnOff("entryBtn"), rb: "rb-id-entryBtn" });
  const REPORT = cmd("report", "qwReport", "report", clickBtn("reportBtn"), { disabled: btnOff("reportBtn"), rb: "rb-id-reportBtn" });
  const TRANSCRIBE = cmd("transcribe", "qwTranscribe", "transcribe", clickBtn("transcribeBtn"), { disabled: btnOff("transcribeBtn"), rb: "rb-id-transcribeBtn" });
  const ANCHORS = ["search", "save"];
  // Pula „ostatnich”: kolejność = podpowiedź przy pustej historii. Reszta narzędzi aplikacji jest dalej we wstążce.
  const POOL = [
    SEARCH, FILTERS, ENTRY, SAVE, REPORT, TRANSCRIBE,
    cmd("sort", "qwSort", "sort", rail("sort"), { disabled: needsFile, rb: "rb-rail-sort" }),
    cmd("editTools", "qwEditTools", "edit", panel("panel-edit-tools"), { disabled: needsFile, rb: "rb-panel-panel-edit-tools" }),
    cmd("colorRules", "rbColorRules", "colorRules", panel("panel-color-rules"), { disabled: needsFile, rb: "rb-panel-panel-color-rules" }),
    cmd("agg", "qwAgg", "agg", panel("panel-aggregation-workbench"), { disabled: needsFile, rb: "rb-panel-panel-aggregation-workbench" }),
    cmd("overview", "qwOverview", "overview", panel("panel-workbench-analysis"), { disabled: needsFile, rb: "rb-panel-panel-workbench-analysis" }),
    cmd("check", "qwCheck", "check", rail("check"), { disabled: needsFile, rb: "rb-rail-check" }),
    cmd("formulas", "qwFormulas", "formulas", rail("formulas"), { disabled: needsFile, rb: "rb-rail-formulas" }),
    cmd("view", "qwView", "view", panel("panel-view"), { rb: "rb-panel-panel-view" }),
    cmd("anon", "qwAnon", "anon", panel("panel-anonymize"), { rb: "rb-panel-panel-anonymize" }),
    cmd("exportCsv", "qwExport", "exportCsv", clickBtn("exportCsvBtn"), { disabled: btnOff("exportCsvBtn"), rb: "rb-id-exportCsvBtn", track: "#exportCsvBtn", hint: swbKeysText("Ctrl/⌘+Shift+E") }),
    cmd("resetFilters", "qwResetFilters", "resetFilters", clickBtn("resetFiltersBtn"), { disabled: needsFile, rb: "rb-id-resetFiltersBtn", track: "#resetFiltersBtn", hint: swbKeysText("Ctrl/⌘+Shift+X") }),
    cmd("shortcuts", "qwShortcuts", "keys", () => { if (typeof swbOpenShortcuts === "function") swbOpenShortcuts(); }, { track: "#shortcutsMenuItem", hint: swbKeysText("Ctrl/⌘+/") }),
  ];

  // ── polecenia wykryte automatycznie: przyciski wstążki są jedynym źródłem prawdy ──
  // Wstążka (#rbCmds) ma wszystkie polecenia aplikacji z podpisem, ikoną i akcją; koło czyta je stąd, więc nowy przycisk dodany do
  // wstążki sam trafia do edytora, bez zmian w kole (do „ostatnich” nie: odpalają się bez potwierdzenia). Wykryte polecenia są „auto”: da się je wybrać w edytorze i
  // uruchomić z koła, ale szybki ruch (tryb ekspercki) ich nie uruchamia, dopóki nie opiszemy ich w POOL (bez `auto`, z `rb`) jako bezpieczne.
  // POOL i polecenia kontekstowe powyżej to tylko NADPISANIA (opis, skrót, flaga danger, miejsca) i polecenia spoza wstążki;
  // pole `rb` nadpisania mówi, który przycisk wstążki zastępuje (klucz z rbKey).
  /** Klucz przycisku wstążki = id polecenia w kole („rb-act-paste”, „rb-panel-panel-view”, „rb-rail-sort”, „rb-id-entryBtn”). */
  const rbKey = (/** @type {HTMLElement} */ b) => b.dataset.rbAct ? `rb-act-${b.dataset.rbAct}` : b.dataset.rbPanel ? `rb-panel-${b.dataset.rbPanel}` : b.dataset.rbRail ? `rb-rail-${b.dataset.rbRail}` : b.id ? `rb-id-${b.id}` : "";
  const RB_BUTTONS = "#rbCmds .rb-panel:not(.rb-cl) button, .rb-rail-btn[data-rb-rail]"; // karty „Uproszczonej” (klasyczne to klony tych samych przycisków)
  const RB_SKIP = ".fmt-split-caret, .tb-menu-btn, .rb-nudge, .rb-tab, [aria-haspopup]:not([aria-haspopup='dialog'])"; // rozwijane menu i strzałki przewijania to nie polecenia
  // Przyciski, które opisuje rejestr (POOL: pole `rb`) albo komórka poniżej (Kopiuj ma w kole jedno miejsce: komórka i zakres), nie są wykrywane drugi raz.
  const rbOverridden = new Set(/** @type {string[]} */ ([...POOL].map((c) => /** @type {any} */ (c).rb).filter(Boolean)).concat("rb-act-copy"));
  /** Ukryty (przycisk albo jego rodzic aż do karty), wyłączony albo odpięty od strony: wyszarzone w kole. */
  const rbOff = (/** @type {HTMLButtonElement} */ b) => {
    if (!b.isConnected || b.disabled || b.getAttribute("aria-disabled") === "true") return true;
    for (let e = /** @type {HTMLElement | null} */ (b); e && !e.classList.contains("rb-panel") && e.id !== "ribbon"; e = e.parentElement) if (e.hidden || e.classList.contains("hidden")) return true;
    return false;
  };
  const rbLabel = (/** @type {HTMLElement} */ b) => (b.getAttribute("aria-label") || b.querySelector("span:not([aria-hidden])")?.textContent || b.textContent || "").replace(/\s+/g, " ").replace(/[▾▸]/g, "").trim();
  const rbDesc = (/** @type {HTMLElement} */ b) => {
    const en = (document.documentElement.lang || "pl").toLowerCase().startsWith("en");
    const h = (en ? b.dataset.hintEn : b.dataset.hintPl) || b.dataset.hint || "";
    return h.replace(/\s*\/\|\s*/g, " ").trim().slice(0, 140);
  };
  // Polecenia wstążki, które zmieniają albo nadpisują dane (nigdy z szybkiego ruchu; w edytorze „Zmienia dane”).
  const RB_DANGER = new Set(["rb-act-cut", "rb-act-paste", "rb-act-fillDown", "rb-act-fillRight", "rb-id-fmtClearBtn"]);
  const RB_NOICON = '<rect x="4" y="4" width="16" height="16" rx="4"/><circle cx="12" cy="12" r="1.6"/>';
  const rbIcon = (/** @type {HTMLElement} */ b) => { const v = b.querySelector("svg"); return v && /^0 0 24 24$/.test(v.getAttribute("viewBox") || "") ? v.innerHTML : RB_NOICON; };
  /** Polecenia wstążki, których nie opisuje POOL (kolejność jak na wstążce). Wyjątek albo brak wstążki = pusta lista. */
  function discoverRibbon() {
    const seen = new Set(), out = [];
    for (const b of /** @type {NodeListOf<HTMLButtonElement>} */ (document.querySelectorAll(RB_BUTTONS))) {
      const key = rbKey(b), label = rbLabel(b);
      if (!key || !label || seen.has(key) || rbOverridden.has(key) || b.matches(RB_SKIP)) continue;
      seen.add(key);
      out.push({ id: key, label, desc: rbDesc(b), icon: rbIcon(b), hint: b.dataset.rbHint ? swbKeysText(b.dataset.rbHint) : "", disabled: () => rbOff(b), run: () => b.click(), ...(RB_DANGER.has(key) ? { danger: true } : {}) });
    }
    return out;
  }

  // ── konteksty: co leży pod kursorem w chwili otwarcia → 4 polecenia z boków (NE, E, W, NW) ──
  // Polecenia kontekstowe to te same działania, co w menu prawego przycisku (filter-bar.js, header-edit.js, row-ops-ui.js);
  // te z menu komórki uruchamiamy przez samo menu (openCellMenu + klik pozycji + zamknięcie w tej samej chwili, bez
  // rysowania), więc zachowują się tak samo: zaznaczenie, filtr doklejany przez &&, schowek, cofnięcie.
  const editable = () => hasFile() && typeof swbIsEditMode === "function" && swbIsEditMode() && currentDisplayModel?.mode === "wide";

  /** @returns {{ kind: "cell"|"range"|"col"|"row"|"default", td?: Element, rowKey?: string, col?: number, x: number, y: number }} */
  function contextAt(ctx) {
    const base = { kind: /** @type {"default"} */ ("default"), x: ctx.x, y: ctx.y };
    const el = ctx.target instanceof Element ? ctx.target : null;
    if (!el || !hasFile() || !el.closest("#dataTable")) return base;
    const rowHead = el.closest("tr[data-row-key] > td.row-head");
    if (rowHead) return { ...base, kind: "row", rowKey: /** @type {HTMLElement} */ (rowHead.parentElement).dataset.rowKey };
    const th = /** @type {HTMLTableCellElement | null} */ (el.closest("thead th"));
    if (th) {
      const col = th.classList.contains("guide-cell") ? th.cellIndex - 1 : parseInt(th.dataset.colIndex || "", 10);
      return Number.isInteger(col) && currentHeaders[col] ? { ...base, kind: "col", col } : base;
    }
    const td = /** @type {HTMLElement | null} */ (el.closest("td[data-col-index]"));
    const rowKey = td?.parentElement?.dataset.rowKey;
    if (!td || td.classList.contains("row-head") || !rowKey) return base;
    const col = parseInt(td.dataset.colIndex || "", 10);
    const inRange = typeof cellMenuSelectionRect === "function" && !!cellMenuSelectionRect(td);
    return { ...base, kind: inRange ? "range" : "cell", td, rowKey, col };
  }

  /** Pozycja menu komórki (id z filter-bar.js: copy, show, hide, clear…) uruchomiona bez pokazywania menu. */
  function viaCellMenu(c, id) {
    const td = c.td && c.td.isConnected ? c.td : findCellElement({ rowKey: c.rowKey, colIndex0: c.col });
    if (!td || typeof openCellMenu !== "function" || !openCellMenu(td, { x: c.x, y: c.y })) return;
    const b = /** @type {HTMLElement | null} */ (cellMenuEl.querySelector(`.cmi-${id}`));
    if (b) b.click(); else closeCellMenu({ restoreFocus: false });
  }
  const preRow = (c) => !!c.td?.classList.contains("pre-cell"); // filtry dotyczą rekordów tabeli, nie tytułu nad nią

  // Wszystkie polecenia komórki: copy/show/hide/clear idą przez menu komórki, edit otwiera edytor. Które stoi w którym miejscu,
  // rozstrzyga układ (domyślny albo użytkownika), tu tylko mówimy, gdzie każde ma sens.
  function cellItems(c) {
    const range = c.kind === "range";
    const view = (id, key, icon, extra) => cmd(id, key, icon, () => viaCellMenu(c, id), { places: CELLISH, ...extra });
    // pusta komórka: napisy jak w menu komórki (filter-bar.js: empty ? cellMenuShowEmpty : cellMenuShowOnly)
    const row = range || !c.td ? null : getRowByKey(c.rowKey);
    const empty = !!row && !String(getDisplayValue(row, c.col) ?? "").trim();
    return [
      view("copy", "cellMenuCopy", "copy", { desc: () => tr(range ? "qwRangeCopyDesc" : "qwCellCopyDesc"), disabled: needsFile, hint: swbKeysText("Ctrl/⌘+C") }),
      view("show", empty ? "cellMenuShowEmpty" : "cellMenuShowOnly", "showOnly", { desc: () => tr(range ? "qwShowOnlyRangeDesc" : empty ? "qwShowEmptyDesc" : "qwShowOnlyDesc"), disabled: () => needsFile() || preRow(c) }),
      view("hide", empty ? "cellMenuHideEmpty" : "cellMenuHide", "hide", { desc: () => tr(range ? "qwHideRangeDesc" : empty ? "qwHideEmptyDesc" : "qwHideDesc"), disabled: () => needsFile() || preRow(c) }),
      view("clear", "cellMenuClear", "clear", { desc: () => tr("qwClearDesc"), disabled: () => !editable(), hint: "Del", danger: true }),
      cmd("edit", "cellMenuEdit", "editCell", () => {
        const td = c.td && c.td.isConnected ? c.td : findCellElement({ rowKey: c.rowKey, colIndex0: c.col });
        if (td && typeof openCellEditor === "function") openCellEditor(td);
      }, { places: CELLISH, desc: () => tr("qwCellEditDesc"), disabled: () => !editable(), hint: "F2" }),
    ];
  }

  function colItems(c) {
    const name = () => currentHeaders[c.col];
    return [
      cmd("hdrSortAsc", "hdrSortAsc", "sortAsc", () => { if (name()) swbHeaderSort(name(), "asc"); }, { places: COLISH, desc: () => tr("qwSortAscDesc"), disabled: needsFile }),
      cmd("hdrSortDesc", "hdrSortDesc", "sortDesc", () => { if (name()) swbHeaderSort(name(), "desc"); }, { places: COLISH, desc: () => tr("qwSortDescDesc"), disabled: needsFile }),
      cmd("hdrSearch", "qwSearchCol", "searchCol", () => {
        if (!name() || typeof openQuickSearchPopup !== "function" || !openQuickSearchPopup()) return;
        // składnia „Kolumna:wartość” działa z włączonymi operatorami (tak samo robi „Pokaż tylko takie”)
        if (quickSearchPopupOperatorsEl) quickSearchPopupOperatorsEl.checked = true;
        quickSearchPopupInput.value = `${name()}:`;
        quickSearchPopupInput.setSelectionRange(quickSearchPopupInput.value.length, quickSearchPopupInput.value.length);
      }, { places: COLISH, desc: () => tr("qwSearchColDesc"), disabled: needsFile }),
      cmd("hdrRename", "hdrRenameItem", "rename", () => { if (typeof swbOpenHeaderEditor === "function") swbOpenHeaderEditor(c.col); },
        { places: COLISH, desc: () => tr("qwRenameDesc"), disabled: () => !swbIsEditMode() || !!swbHeaderRenameBlocker(c.col) }),
    ];
  }

  function rowItems(c) {
    // jak w menu numeru wiersza: klik poza zaznaczeniem najpierw zaznacza ten wiersz, a zaznaczenie kilku wierszy zostaje
    const selectRow = () => {
      const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
      if (!(rect && rect.rowKeys.has(c.rowKey) && rect.colMin === 0) && typeof swbSelectWholeRows === "function") swbSelectWholeRows(c.rowKey, c.rowKey);
    };
    const rowOp = (id) => () => { selectRow(); swbRowOpsUi.items("rows").find((x) => x.id === id)?.run(); };
    // Bez „Usuń wiersz”: koło wybiera po puszczeniu gestu (przeciągnięcie, Q), więc destrukcyjne polecenie stałoby „po drodze”.
    // Usuwanie zostaje w menu numeru wiersza (prawy klik) i pod Ctrl/⌘+−; tu jest bezpieczne Kopiuj wiersz.
    return [
      cmd("rowSelect", "qwSelectRow", "selectRow", selectRow, { places: ROWISH, desc: () => tr("qwSelectRowDesc"), disabled: needsFile }),
      cmd("rowInsAbove", "qwInsAbove", "insAbove", rowOp("ins-row-above"), { places: ROWISH, desc: () => tr("qwInsAboveDesc"), disabled: () => !editable() }),
      cmd("rowInsBelow", "qwInsBelow", "insBelow", rowOp("ins-row-below"), { places: ROWISH, desc: () => tr("qwInsBelowDesc"), disabled: () => !editable() }),
      cmd("rowCopy", "qwCopyRow", "copy", () => { selectRow(); copySelectionToClipboard(); }, { places: ROWISH, desc: () => tr("qwCopyRowDesc"), disabled: needsFile, hint: swbKeysText("Ctrl/⌘+C") }),
    ];
  }

  /** Kontekst miejsca (raz na otwarcie, zapamiętany w ctx.sheet; onPick dostaje go w info.context). Podgląd w edytorze: samo `kind`. */
  const contextOf = (ctx) => ctx.sheet || (ctx.sheet = ctx.preview ? { kind: ctx.place, x: 0, y: 0, preview: true } : contextAt(ctx));

  /** Wszystkie polecenia, które aplikacja daje kołu, związane z tym miejscem: wspólne (kotwice, „ostatnie”) + komórki, kolumny, wiersza. */
  function commandsFor(ctx) {
    const c = contextOf(ctx);
    return [...POOL, ...cellItems(c), ...colItems(c), ...rowItems(c)];
  }

  // Miejsca otwarcia koła i ich domyślne 4 polecenia boczne (NE, E, W, NW); kolejność = kolejność w edytorze.
  const PLACES = [
    { id: "cell", label: () => tr("qwPlaceCell"), items: ["copy", "show", "hide", "edit"] },
    { id: "range", label: () => tr("qwPlaceRange"), items: ["copy", "show", "hide", "clear"] },
    { id: "col", label: () => tr("qwPlaceCol"), items: ["hdrSortAsc", "hdrSortDesc", "hdrSearch", "hdrRename"] },
    { id: "row", label: () => tr("qwPlaceRow"), items: ["rowSelect", "rowInsAbove", "rowInsBelow", "rowCopy"] },
    { id: "default", label: () => tr("qwPlaceDefault"), items: ["filters", "entry", "report", "transcribe"] },
  ];

  // Teksty edytora (moduł ma angielskie zapasowe): klucz „title” → qweTitle w language.js; brak = undefined = zapasowy
  const editorText = (k) => { const key = `qwe${k.charAt(0).toUpperCase()}${k.slice(1)}`; const v = tr(key); return v === key ? undefined : v; };

  // Telefon (dotyk jako główne wejście i krótszy bok ekranu < 700 px) = koła nie ma. Tablet = krótszy bok ≥ 700 px —
  // niezależnie od myszy, gładzika czy klawiatury (iPad z Magic Keyboard zgłasza (any-pointer: fine) i (czasem) pointer: fine,
  // a dwa dotknięcia i tak są typu touch; wcześniejszy warunek „bez myszy” wyłączał gest na takim iPadzie).
  const coarseMq = matchMedia("(pointer: coarse)");
  const shortSide = () => Math.min(screen.width, screen.height);
  const isPhone = () => coarseMq.matches && shortSide() < 700;
  const isTablet = () => shortSide() >= 700;

  // Tryb ekspercki (Widok → Tabela, domyślnie wyłączony): szybki ruch uruchamia polecenie bez rysowania koła. Na telefonie koła nie ma.
  const EXPERT_KEY = "swb-quick-wheel-expert-v1";
  const expertBox = /** @type {HTMLInputElement | null} */ (document.getElementById("qwExpert"));
  let expert = false;
  try { expert = localStorage.getItem(EXPERT_KEY) === "1"; } catch { /* tryb prywatny */ }
  if (expertBox) {
    expertBox.checked = expert;
    expertBox.addEventListener("change", () => {
      expert = expertBox.checked;
      try { localStorage.setItem(EXPERT_KEY, expert ? "1" : "0"); } catch { /* pełny zapis */ }
    });
    const field = expertBox.closest("label");
    const sync = () => { if (field) field.hidden = isPhone(); };
    sync();
    addEventListener("resize", sync);
  }

  const wheel = SwbQuickWheel.createQuickWheel({
    anchors: ANCHORS,
    commands: commandsFor,
    discover: discoverRibbon,
    places: PLACES,
    placeOf: (ctx) => contextOf(ctx).kind,
    storageKey: "swb-quick-wheel-v1",
    layoutKey: "swb-quick-wheel-layout-v1",
    t: editorText,
    customizeLabel: () => tr("qwCustomize"),
    expert: () => expert && !isPhone(),
    label: () => tr("qwLabel"),
    // nie otwieramy nad oknami (modal) ani nad paskiem, gdzie środkowy przycisk ma własne znaczenie przeglądarki (karty, linki)
    twoFingerTap: isTablet,
    canOpen: (e) => !isPhone() && !(e.target instanceof Element && e.target.closest("a[href], .modal:not(.hidden), [role='dialog']:not(.hidden):not([hidden])")),
    onPick: (item) => { /** @type {any} */ (item).run(); },
  });

  // polecenie użyte poza kołem (wstążka, szyna paneli, menu) też trafia do „ostatnich”
  document.addEventListener("click", (e) => {
    const target = e.target instanceof Element ? e.target : null;
    if (!target || target.closest(".qw")) return;
    const rb = /** @type {HTMLElement | null} */ (target.closest(RB_BUTTONS));
    const key = rb ? rbKey(rb) : "";
    // wykryte automatycznie (bez wpisu w rejestrze) nie wchodzą do „ostatnich”: mogą nadpisywać dane, a dolne skosy odpalają się bez potwierdzenia
    if (key) { const known = POOL.find((c) => /** @type {any} */ (c).rb === key); if (known) wheel.noteUsed(known.id); return; }
    for (const c of POOL) {
      const sel = /** @type {any} */ (c).track;
      if (sel && target.closest(sel)) { wheel.noteUsed(c.id); break; }
    }
  }, true);

  return wheel;
})();
