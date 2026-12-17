// @ts-check
// quick-wheel-sheet.js — wpięcie wspólnego koła poleceń (quick-wheel.js) w Sheet Workbench.
// Koło to SKRÓT do istniejących poleceń (te same przyciski i panele co wstążka) — niczego nowego tu nie ma.
//
// Otwarcie: środkowy przycisk myszy albo przytrzymane Q (touchpad Maca / iPad; krótkie stuknięcie Q pisze jak zawsze);
// na tablecie dotykowym (iPad bez myszy) także stuknięcie dwoma palcami naraz. Na TELEFONIE koła nie ma (decyzja Mateusza:
// palec zasłania wycinki, gesty są zajęte, a jest pasek poleceń).
// Wycinki (8, zgodnie z ruchem wskazówek od góry): 6 stałych + 2 „ostatnio użyte” (dolne skosy). „Ostatnie” to
// polecenia z puli poniżej, których ostatnio używasz — z koła, ze wstążki albo z szyny paneli; dopóki historia
// jest pusta, koło podpowiada pierwsze z puli. Stałe polecenia nigdy nie dublują się w „ostatnich”.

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

  // Kolejność w `FIXED` = kolejność wycinków (góra, NE, E, [recent], S, [recent], W, NW).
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
    resetFilters: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>',
  };
  const cmd = (id, key, icon, run, extra = {}) => ({ id, label: () => tr(key), icon: ICON[icon], run, ...extra });

  const FIXED = [
    cmd("search", "qwSearch", "search", () => { if (typeof openQuickSearchPopup === "function") openQuickSearchPopup(); }, { disabled: needsFile, hint: "/" }),
    cmd("filters", "qwFilters", "filters", rail("filters"), { disabled: needsFile, track: '[data-rb-rail="filters"], #panelToggle' }),
    cmd("entry", "qwEntry", "entry", clickBtn("entryBtn"), { disabled: btnOff("entryBtn") }),
    cmd("save", "qwSave", "save", () => { const b = byId("saveBtn"); if (b && !b.disabled) b.click(); else byId("saveAsBtn")?.click(); }, { disabled: btnOff("saveAsBtn"), hint: swbKeysText("Ctrl/⌘+S") }),
    cmd("report", "qwReport", "report", clickBtn("reportBtn"), { disabled: btnOff("reportBtn") }),
    cmd("transcribe", "qwTranscribe", "transcribe", clickBtn("transcribeBtn"), { disabled: btnOff("transcribeBtn") }),
  ];
  // Pula „ostatnich”: kolejność = podpowiedź przy pustej historii. Reszta narzędzi aplikacji jest dalej we wstążce.
  const POOL = [
    ...FIXED,
    cmd("sort", "qwSort", "sort", rail("sort"), { disabled: needsFile, track: '[data-rb-rail="sort"]' }),
    cmd("editTools", "qwEditTools", "edit", panel("panel-edit-tools"), { disabled: needsFile, track: '[data-rb-panel="panel-edit-tools"]' }),
    cmd("agg", "qwAgg", "agg", panel("panel-aggregation-workbench"), { disabled: needsFile, track: '[data-rb-panel="panel-aggregation-workbench"]' }),
    cmd("overview", "qwOverview", "overview", panel("panel-workbench-analysis"), { disabled: needsFile, track: '[data-rb-panel="panel-workbench-analysis"]' }),
    cmd("check", "qwCheck", "check", rail("check"), { disabled: needsFile, track: '[data-rb-rail="check"]' }),
    cmd("formulas", "qwFormulas", "formulas", rail("formulas"), { disabled: needsFile, track: '[data-rb-rail="formulas"]' }),
    cmd("view", "qwView", "view", panel("panel-view"), { track: '[data-rb-panel="panel-view"]' }),
    cmd("anon", "qwAnon", "anon", panel("panel-anonymize"), { track: '[data-rb-panel="panel-anonymize"]' }),
    cmd("exportCsv", "qwExport", "exportCsv", clickBtn("exportCsvBtn"), { disabled: btnOff("exportCsvBtn"), track: "#exportCsvBtn" }),
    cmd("resetFilters", "qwResetFilters", "resetFilters", clickBtn("resetFiltersBtn"), { disabled: needsFile, track: "#resetFiltersBtn" }),
    cmd("shortcuts", "qwShortcuts", "keys", () => { if (typeof swbOpenShortcuts === "function") swbOpenShortcuts(); }, { track: "#shortcutsMenuItem" }),
  ];

  // Telefon (dotyk jako główne wejście i krótszy bok ekranu < 700 px) = koła nie ma. Tablet = krótszy bok ≥ 700 px —
  // niezależnie od myszy, gładzika czy klawiatury (iPad z Magic Keyboard zgłasza (any-pointer: fine) i (czasem) pointer: fine,
  // a dwa dotknięcia i tak są typu touch; wcześniejszy warunek „bez myszy” wyłączał gest na takim iPadzie).
  const coarseMq = matchMedia("(pointer: coarse)");
  const shortSide = () => Math.min(screen.width, screen.height);
  const isPhone = () => coarseMq.matches && shortSide() < 700;
  const isTablet = () => shortSide() >= 700;

  const wheel = SwbQuickWheel.createQuickWheel({
    items: () => FIXED,
    pool: () => POOL,
    storageKey: "swb-quick-wheel-v1",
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
    for (const c of POOL) {
      const sel = /** @type {any} */ (c).track;
      if (sel && target.closest(sel)) { wheel.noteUsed(c.id); break; }
    }
  }, true);

  return wheel;
})();
