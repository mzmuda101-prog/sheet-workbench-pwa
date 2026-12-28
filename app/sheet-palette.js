// @ts-check
// sheet-palette.js — adapter wspólnej palety poleceń (app/command-palette.js) dla Sheet Workbench.
//
// Jedno źródło prawdy: nie dublujemy logiki narzędzi — wywołujemy istniejące przyciski,
// panele i funkcje aplikacji (te same co wstążka, szyna, menu ⋯ i quick-wheel).
//
// 3 sekcje wyników:
//   1. Narzędzia i polecenia (z lokalizacją w menu, skrótem i potocznymi synonimami PL/EN)
//   2. Arkusze (zakładki) w otwartym skoroszycie (z liczbą wierszy i natychmiastowym skokiem)
//   3. Funkcje Excela (~494 funkcji z FormulaEngine — wstawia =NAZWA( do paska formuły)

const swbCommandPalette = (() => {
  if (typeof SwbCommandPalette === "undefined") return null;

  const tr = (k, params) => (typeof t === "function" ? t(k, params) : k);
  const byId = (id) => /** @type {HTMLElement | null} */ (document.getElementById(id));
  const btn = (id) => /** @type {HTMLButtonElement | null} */ (document.getElementById(id));
  const hasFile = () => typeof currentHeaders !== "undefined" && currentHeaders.length > 0;
  const needsFile = () => !hasFile();
  const isEdit = () => hasFile() && typeof swbIsEditMode === "function" && swbIsEditMode();
  const isWide = () => hasFile() && typeof currentDisplayModel !== "undefined" && currentDisplayModel?.mode === "wide";
  const hasCell = () => hasFile() && typeof focusedCellState !== "undefined" && !!focusedCellState;

  const clickId = (id) => () => {
    const el = byId(id);
    if (el) el.click();
  };
  const clickSel = (sel) => () => {
    const el = /** @type {HTMLElement | null} */ (document.querySelector(sel));
    if (el) el.click();
  };
  const openRail = (key, fallbackPanel) => () => {
    if (typeof swbRail !== "undefined" && swbRail?.showKey) swbRail.showKey(key);
    else if (fallbackPanel && typeof swbRibbon !== "undefined" && swbRibbon?.openPanel) swbRibbon.openPanel(fallbackPanel);
    else if (typeof setSidebarOpen === "function") setSidebarOpen(true);
  };
  const openPanel = (panelId, afterFn) => () => {
    if (typeof swbRibbon !== "undefined" && swbRibbon?.openPanel) swbRibbon.openPanel(panelId);
    else {
      if (typeof setSidebarOpen === "function") setSidebarOpen(true);
      const d = /** @type {HTMLDetailsElement | null} */ (document.getElementById(panelId));
      if (d) { d.open = true; requestAnimationFrame(() => d.scrollIntoView({ block: "nearest" })); }
    }
    if (typeof afterFn === "function") requestAnimationFrame(afterFn);
  };
  const openEditOp = (opValue) => openPanel("panel-edit-tools", () => {
    const sel = /** @type {HTMLSelectElement | null} */ (document.getElementById("editOp"));
    if (sel) {
      sel.value = opValue;
      sel.dispatchEvent(new Event("change", { bubbles: true }));
    }
  });
  const toggleCheckbox = (id) => () => {
    const cb = /** @type {HTMLInputElement | null} */ (document.getElementById(id));
    if (!cb) return;
    cb.checked = !cb.checked;
    cb.dispatchEvent(new Event("change", { bubbles: true }));
  };
  const openRowOpsMenu = (kind) => () => {
    const act = kind === "ins" ? "rowOpsIns" : "rowOpsDel";
    const rbBtn = /** @type {HTMLElement | null} */ (document.querySelector(`[data-rb-act="${act}"]`));
    const rbVisible = !!rbBtn && rbBtn.getBoundingClientRect().width > 0;
    if (typeof swbRowOpsUi !== "undefined" && swbRowOpsUi?.openMenu) {
      const cell = typeof focusedCellState !== "undefined" && focusedCellState && typeof findCellElement === "function"
        ? findCellElement(focusedCellState)
        : null;
      const cellVisible = !!cell && cell.getBoundingClientRect().width > 0;
      const anchor = rbVisible ? rbBtn : (cellVisible ? cell : { x: Math.round(window.innerWidth / 2), y: Math.round(window.innerHeight / 3) });
      swbRowOpsUi.openMenu(kind, anchor, { from: rbVisible ? rbBtn : cell, keyboard: true });
    } else if (rbBtn) {
      rbBtn.click();
    }
  };

  // Ikony SVG 24×24 (spójne ze wstążką i kołem poleceń)
  const IC = {
    open: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
    export: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5M12 15V3"/>',
    search: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>',
    filter: '<path d="M22 3H2l8 9.46V19l4 2v-8.54z"/>',
    sort: '<path d="m3 8 4-4 4 4M7 4v16M21 16l-4 4-4-4M17 20V4"/>',
    reset: '<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>',
    shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/>',
    edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    list: '<path d="m3 17 2 2 4-4M3 7l2 2 4-4M13 6h8M13 12h8M13 18h8"/>',
    fx: '<path d="M18 7V5H6l6 7-6 7h12v-2"/>',
    help: '<circle cx="12" cy="12" r="9"/><path d="M9.1 9a3 3 0 0 1 5.8 1c0 2-3 3-3 3M12 17h.01"/>',
    agg: '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="8.5" y="14" width="7" height="7" rx="1"/>',
    chart: '<path d="M3 3v18h18M7 16v-5M12 16V8M17 16v-8"/>',
    calendar: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M3 10h18M8 14h3M8 18h8"/>',
    view: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7-10-7-10-7z"/><circle cx="12" cy="12" r="3"/>',
    pin: '<path d="M12 17v5M9 10.8V5h6v5.8l2.8 3.2a1 1 0 0 1-.8 1.7H7a1 1 0 0 1-.8-1.7z"/><path d="M8 5h8"/>',
    note: '<path d="M15.5 3H5a2 2 0 0 0-2 2v14c0 1.1.9 2 2 2h14a2 2 0 0 0 2-2V8.5L15.5 3Z"/><path d="M15 3v6h6"/>',
    undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/>',
    redo: '<path d="M21 7v6h-6"/><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7"/>',
    spark: '<path d="M12 3l1.8 5.4L19 10l-5.2 1.6L12 17l-1.8-5.4L5 10l5.2-1.6L12 3z"/>',
    wheel: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="3"/><path d="M12 3v6M12 15v6M3 12h6M15 12h6"/>',
    theme: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
    globe: '<circle cx="12" cy="12" r="9"/><path d="M2 12h20M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
    keys: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>',
    sheet: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/>',
    rows: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M12 13v6M9 16h6"/>',
    del: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M9 13l6 6M15 13l-6 6"/>',
    zoomIn: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3M11 8v6M8 11h6"/>',
    zoomOut: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3M8 11h6"/>',
    check: '<path d="m9 11 3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
    fillDown: '<path d="M12 4v14"/><path d="m6 12 6 6 6-6"/><path d="M5 21h14"/>',
    fillRight: '<path d="M4 12h14"/><path d="m12 6 6 6-6 6"/><path d="M21 5v14"/>',
    report: '<path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5z"/><path d="M14 2v6h6M8 13h8M8 17h5"/>',
  };

  function getCommands() {
    const needFileMsg = tr("cpNeedFile");
    const needCellMsg = tr("cpNeedCell");
    const needEditMsg = tr("cpNeedEdit");
    const enLang = typeof currentLang === "string" && currentLang === "en";
    const isFrozenHead = !!(/** @type {HTMLInputElement | null} */ (document.getElementById("freezeHeaders"))?.checked);
    const isFrozenCol = !!(/** @type {HTMLInputElement | null} */ (document.getElementById("freezeFirstCol"))?.checked);
    const isCfOn = !!(/** @type {HTMLInputElement | null} */ (document.getElementById("showConditionalFormatting"))?.checked);

    return [
      // ── Plik ──
      {
        id: "open-file",
        label: tr("cpCmdOpenFile"),
        path: tr("cpPathFile"),
        icon: IC.open,
        starter: true,
        keywords: ["otworz", "wczytaj", "plik", "excel", "xlsx", "csv", "import", "open", "load", "file", "upload"],
        run: clickId("fileInput"),
      },
      {
        id: "new-workbook",
        label: tr("cpCmdNewWorkbook"),
        path: tr("cpPathFile"),
        icon: IC.plus,
        keywords: ["nowy", "pusty", "skoroszyt", "utworz", "od zera", "new", "blank", "workbook"],
        run: clickId("newWorkbookBtn"),
      },
      {
        id: "load-sample",
        label: tr("cpCmdSample"),
        path: tr("cpPathFile"),
        icon: IC.sheet,
        keywords: ["przyklad", "przykladowy", "demo", "testowy", "dane testowe", "sample", "example"],
        run: clickId("loadSampleBtn"),
      },
      {
        id: "save",
        label: tr("cpCmdSave"),
        path: tr("cpPathFile"),
        shortcut: "Ctrl/⌘+S",
        icon: IC.save,
        starter: true,
        disabled: () => { const b = btn("saveAsBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["zapisz", "zachowaj", "nadpisz", "save", "download"],
        run: () => {
          const b = btn("saveBtn");
          if (b && !b.disabled) b.click();
          else btn("saveAsBtn")?.click();
        },
      },
      {
        id: "save-as",
        label: tr("cpCmdSaveAs"),
        path: tr("cpPathFile"),
        shortcut: "Ctrl/⌘+Alt+S",
        icon: IC.save,
        disabled: () => { const b = btn("saveAsBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["zapisz jako", "kopia", "pobierz xlsx", "save as", "copy"],
        run: clickId("saveAsBtn"),
      },
      {
        id: "export",
        label: tr("cpCmdExport"),
        path: tr("cpPathFile"),
        shortcut: "Ctrl/⌘+Shift+E",
        icon: IC.export,
        starter: true,
        disabled: () => { const b = btn("exportCsvBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["eksport", "eksportuj", "csv", "xlsx", "pdf", "drukuj", "pobierz", "export", "print"],
        run: clickId("exportCsvBtn"),
      },
      {
        id: "load-options",
        label: tr("cpCmdLoadOpts"),
        path: tr("cpPathFileInfo"),
        icon: IC.file,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["wczytywanie", "naglowek", "wiersz naglowka", "zakres", "header row", "load options"],
        run: openPanel("panel-file-sheet"),
      },

      // ── Tryby pracy i wyszukiwanie ──
      {
        id: "quick-search",
        label: tr("cpCmdQuickSearch"),
        path: tr("cpPathToolbar"),
        shortcut: "Ctrl/⌘+Shift+F",
        icon: IC.search,
        starter: true,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["szukaj w arkuszu", "znajdz dane", "wyszukaj tekst", "filtruj tekst", "find in sheet", "search data"],
        run: () => { if (typeof openQuickSearchPopup === "function") openQuickSearchPopup(); },
      },
      {
        id: "entry-mode",
        label: tr("cpCmdEntry"),
        path: tr("cpPathMode"),
        icon: IC.edit,
        starter: true,
        disabled: () => { const b = btn("entryBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["wpisywanie", "kartki", "przepisywanie", "kolejka", "formularz", "wpisz", "smart", "zdaj", "wydaj", "entry", "cards", "queue"],
        run: clickId("entryBtn"),
      },
      {
        id: "transcribe-mode",
        label: tr("cpCmdTranscribe"),
        path: tr("cpPathMode"),
        icon: IC.list,
        disabled: () => { const b = btn("transcribeBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["spisywanie", "lista", "odhaczanie", "checklista", "przepisz na papier", "transcribe", "checklist"],
        run: clickId("transcribeBtn"),
      },
      {
        id: "toggle-edit-mode",
        label: isEdit() ? tr("cpCmdSwitchView") : tr("cpCmdSwitchEdit"),
        path: tr("cpPathMode"),
        icon: IC.view,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["tryb", "podglad", "edycja", "tylko odczyt", "odblokuj", "zablokuj", "read only", "view mode", "edit mode"],
        run: () => {
          const next = isEdit() ? "view" : "edit";
          const mi = /** @type {HTMLElement | null} */ (document.querySelector(`#rbModeMenu [data-rb-mode="${next}"]`));
          if (mi) mi.click();
          else /** @type {HTMLElement | null} */ (document.querySelector(`#sheetModeSwitch [data-mode="${next}"]`))?.click();
        },
      },
      {
        id: "nlq-search",
        label: tr("cpCmdNlq"),
        path: tr("cpPathToolbar"),
        icon: IC.spark,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["zapytaj", "zwyklymi slowami", "jezyk naturalny", "pytanie", "ai szukanie", "ask", "natural language", "nlq"],
        run: clickId("nlqOpenBtn"),
      },

      // ── Anonimizacja, filtry, sortowanie, walidacja, duplikaty ──
      {
        id: "anonymize",
        label: tr("cpCmdAnonymize"),
        path: tr("cpPathData"),
        icon: IC.shield,
        starter: true,
        keywords: ["anonimizacja", "anonimizuj", "rodo", "gdpr", "ukryj dane", "dane osobowe", "maskuj", "pseudonimizacja", "pesel", "nazwiska", "prywatnosc", "anonymize", "mask", "privacy", "redact"],
        run: openPanel("panel-anonymize"),
      },
      {
        id: "filters",
        label: tr("cpCmdFilters"),
        path: tr("cpPathRail"),
        icon: IC.filter,
        starter: true,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["filtry", "filtruj", "odsiej", "pokaz tylko", "warunki", "filters", "filter rows"],
        run: openRail("filters", "panel-text-filters"),
      },
      {
        id: "filter-values",
        label: tr("cpCmdFilterValues"),
        path: tr("cpPathFilters"),
        icon: IC.filter,
        disabled: () => !hasFile() || !focusedCellState || currentDisplayModel?.mode !== "wide",
        disabledReason: needCellMsg,
        keywords: ["autofiltr", "filtruj wartosci", "lista wartosci", "filtr kolumny", "ptaszki", "autofilter", "filter column", "filter values"],
        run: () => swbOpenValueFilter(currentHeaders[focusedCellState.colIndex0], { keyboard: true }),
      },
      {
        id: "smart-filters-dupes",
        label: tr("cpCmdDuplicates"),
        path: tr("cpPathFilters"),
        icon: IC.filter,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["duplikaty", "powtorki", "takie same", "powtarzajace", "puste", "braki", "anomalie", "filtry inteligentne", "duplicates", "repeats", "blanks", "smart filters"],
        run: openPanel("panel-smart-filters"),
      },
      {
        id: "reset-filters",
        label: tr("cpCmdResetFilters"),
        path: tr("cpPathFilters"),
        shortcut: "Ctrl/⌘+Shift+X",
        icon: IC.reset,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["wyczysc filtry", "resetuj filtry", "pokaz wszystko", "zdejmij filtr", "clear filters", "reset filters"],
        run: clickId("resetFiltersBtn"),
      },
      {
        id: "sort",
        label: tr("cpCmdSort"),
        path: tr("cpPathRail"),
        icon: IC.sort,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["sortuj", "sortowanie", "kolejnosc", "rosnaco", "malejaco", "alfabetycznie", "sort", "order"],
        run: openRail("sort", "panel-sort-workbench"),
      },
      {
        id: "reset-sort",
        label: tr("cpCmdResetSort"),
        path: tr("cpPathData"),
        shortcut: "Ctrl/⌘+Alt+R",
        icon: IC.reset,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["domyslne sortowanie", "resetuj sortowanie", "przywroc kolejnosc", "reset sort"],
        run: () => { if (typeof swbResetSort === "function") swbResetSort(); else clickId("resetSortBtn")(); },
      },
      {
        id: "validation",
        label: tr("cpCmdValidation"),
        path: tr("cpPathRail"),
        icon: IC.check,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["walidacja", "sprawdzanie wartosci", "poprawnosc", "slownik", "bledne wartosci", "kontrola jakosci", "data validation", "check values"],
        run: openRail("check", "panel-validation"),
      },

      // ── Narzędzia edycji i wiersze/kolumny ──
      {
        id: "find-replace",
        label: tr("cpCmdFindReplace"),
        path: tr("cpPathHome"),
        icon: IC.search,
        starter: true,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["znajdz i zamien", "zamien", "podmien", "zamiana tekstu", "replace", "find and replace", "substitute"],
        run: openEditOp("replace"),
      },
      {
        id: "clean-trim",
        label: tr("cpCmdClean"),
        path: tr("cpPathHome"),
        icon: IC.edit,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["czyszczenie", "przytnij", "spacje", "biale znaki", "wielkosc liter", "oczysc", "clean", "trim", "whitespace"],
        run: openEditOp("trim"),
      },
      {
        id: "unify-variants",
        label: tr("cpCmdUnify"),
        path: tr("cpPathHome"),
        icon: IC.edit,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["ujednolic", "warianty", "podobne nazwy", "literowki", "duplikaty nazw", "scal warianty", "unify", "similar names", "normalize"],
        run: openEditOp("unify"),
      },
      {
        id: "undo",
        label: tr("cpCmdUndo"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘+Z",
        icon: IC.undo,
        disabled: () => { const b = btn("undoBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: () => (hasFile() ? "" : needFileMsg),
        keywords: ["cofnij", "wstecz", "anuluj zmiane", "undo"],
        run: clickId("undoBtn"),
      },
      {
        id: "redo",
        label: tr("cpCmdRedo"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘+Shift+Z",
        icon: IC.redo,
        disabled: () => { const b = btn("redoBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: () => (hasFile() ? "" : needFileMsg),
        keywords: ["ponow", "przywracanie", "redo"],
        run: clickId("redoBtn"),
      },
      {
        id: "insert-row-col",
        label: tr("cpCmdInsertRowCol"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘++",
        icon: IC.rows,
        disabled: () => !isEdit() || !isWide(),
        disabledReason: needEditMsg,
        keywords: ["wstaw wiersz", "dodaj wiersz", "nowy wiersz", "wstaw kolumne", "dodaj kolumne", "insert row", "insert column", "add row"],
        run: openRowOpsMenu("ins"),
      },
      {
        id: "delete-row-col",
        label: tr("cpCmdDeleteRowCol"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘+−",
        icon: IC.del,
        disabled: () => !isEdit() || !isWide(),
        disabledReason: needEditMsg,
        keywords: ["usun wiersz", "skasuj wiersz", "usun kolumne", "skasuj kolumne", "delete row", "delete column", "remove row"],
        run: openRowOpsMenu("del"),
      },
      {
        id: "fill-down",
        label: tr("cpCmdFillDown"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘+D",
        icon: IC.fillDown,
        disabled: () => !isEdit() || !hasCell(),
        disabledReason: needCellMsg,
        keywords: ["wypelnij w dol", "przeciagnij w dol", "skopiuj w dol", "fill down"],
        run: clickSel('[data-rb-act="fillDown"]'),
      },
      {
        id: "fill-right",
        label: tr("cpCmdFillRight"),
        path: tr("cpPathHome"),
        shortcut: "Ctrl/⌘+R",
        icon: IC.fillRight,
        disabled: () => !isEdit() || !hasCell(),
        disabledReason: needCellMsg,
        keywords: ["wypelnij w prawo", "skopiuj w prawo", "fill right"],
        run: clickSel('[data-rb-act="fillRight"]'),
      },
      {
        id: "cell-note",
        label: tr("cpCmdNote"),
        path: tr("cpPathInsert"),
        shortcut: "Shift+F2",
        icon: IC.note,
        disabled: () => !hasCell(),
        disabledReason: needCellMsg,
        keywords: ["notatka", "komentarz", "dopisek", "uwaga", "dodaj notatke", "note", "comment"],
        run: clickSel('[data-rb-act="note"]'),
      },
      {
        id: "derived-column",
        label: tr("cpCmdDerivedCol"),
        path: tr("cpPathInsert"),
        icon: IC.plus,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["kolumna wyliczana", "nowa kolumna", "obliczona kolumna", "derived column", "calculated column"],
        run: openPanel("panel-derived-columns"),
      },
      {
        id: "charts",
        label: tr("rbChart"),
        path: tr("cpPathInsert"),
        icon: IC.chart,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["wykres", "wykresy", "wstaw wykres", "kolumnowy", "slupkowy", "liniowy", "kolowy", "punktowy", "chart", "graph", "plot"],
        run: openPanel("panel-charts"),
      },

      // ── Formuły i analiza ──
      {
        id: "explain-formula",
        label: tr("cpCmdExplainFormula"),
        path: tr("cpPathFormulas"),
        icon: IC.help,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["wyjasnij formule", "co robi", "wytlumacz", "rozpisz formule", "zrozum formule", "explain formula", "what does"],
        run: clickSel('[data-rb-act="explain"]'),
      },
      {
        id: "formula-overview",
        label: tr("cpCmdFormulaOverview"),
        path: tr("cpPathRail"),
        icon: IC.fx,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["przeglad formul", "lista formul", "wszystkie formuly", "audyt formul", "bledy formul", "formulas overview"],
        run: openRail("formulas", "panel-formula-workbench"),
      },
      {
        id: "insert-fx",
        label: tr("cpCmdInsertFx"),
        path: tr("cpPathFormulas"),
        icon: IC.fx,
        disabled: () => !hasFile(),
        disabledReason: needFileMsg,
        keywords: ["wstaw funkcje", "fx", "kreator formul", "funkcja excela", "insert function"],
        run: clickId("fxInsertBtn"),
      },
      {
        id: "aggregations",
        label: tr("cpCmdAggregations"),
        path: tr("cpPathAnalysis"),
        icon: IC.agg,
        starter: true,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["agregacje", "grupowanie", "podsumowania", "tabela przestawna", "pivot", "grupuj", "sumy", "group by", "summary", "aggregate"],
        run: openPanel("panel-aggregation-workbench"),
      },
      {
        id: "monthly-summary",
        label: tr("cpCmdMonthly"),
        path: tr("cpPathAnalysis"),
        icon: IC.calendar,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["podsumowanie miesieczne", "miesiace", "okresy", "raport miesieczny", "monthly summary"],
        run: openPanel("panel-monthly-summary"),
      },
      {
        id: "sheet-overview",
        label: tr("cpCmdOverview"),
        path: tr("cpPathAnalysis"),
        icon: IC.chart,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["przeglad arkusza", "statystyki", "profil", "analiza kolumn", "overview", "statistics"],
        run: openPanel("panel-workbench-analysis"),
      },
      {
        id: "kpi-extractor",
        label: tr("cpCmdKpi"),
        path: tr("cpPathAnalysis"),
        icon: IC.chart,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["kluczowe liczby", "kpi", "wskazniki", "metryki", "key numbers", "metrics"],
        run: openPanel("panel-kpi-extractor"),
      },
      {
        id: "sheet-inspector",
        label: tr("cpCmdInspector"),
        path: tr("cpPathAnalysis"),
        icon: IC.sheet,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["uklad arkusza", "struktura", "inspektor", "szerokosci", "sheet layout", "inspector"],
        run: openPanel("panel-sheet-inspector"),
      },
      {
        id: "report",
        label: tr("cpCmdReport"),
        path: tr("cpPathAnalysis"),
        icon: IC.report,
        disabled: () => { const b = btn("reportBtn"); return !hasFile() || !b || b.disabled; },
        disabledReason: needFileMsg,
        keywords: ["raport", "drukuj", "pdf", "wydruk", "kartka a4", "zestawienie", "report", "print"],
        run: clickId("reportBtn"),
      },

      // ── Widok, zamrażanie, formatowanie warunkowe, powiększenie ──
      {
        id: "freeze-headers",
        label: isFrozenHead ? tr("cpCmdUnfreezeHeaders") : tr("cpCmdFreezeHeaders"),
        path: tr("cpPathViewFreeze"),
        icon: IC.pin,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["zamroz", "zamrazanie", "przypnij", "zablokuj naglowek", "zablokuj wiersz", "okienka", "freeze", "pin header", "freeze panes", "freeze rows"],
        run: toggleCheckbox("freezeHeaders"),
      },
      {
        id: "freeze-first-col",
        label: isFrozenCol ? tr("cpCmdUnfreezeCol") : tr("cpCmdFreezeCol"),
        path: tr("cpPathViewFreeze"),
        icon: IC.pin,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["zamroz kolumne", "przypnij kolumne", "zablokuj pierwsza kolumne", "zablokuj lewa", "freeze column", "pin column"],
        run: toggleCheckbox("freezeFirstCol"),
      },
      {
        id: "conditional-formatting",
        label: isCfOn ? tr("cpCmdHideCf") : tr("cpCmdShowCf"),
        path: tr("cpPathView"),
        icon: IC.view,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["formatowanie warunkowe", "kolory warunkowe", "reguly kolorow", "podswietlenie excela", "conditional formatting", "cf"],
        run: toggleCheckbox("showConditionalFormatting"),
      },
      {
        id: "color-rules",
        label: tr("rbColorRules"),
        path: tr("cpPathHome"),
        icon: IC.view,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["reguly kolorow", "nowa regula", "formatowanie warunkowe", "koloruj komorki", "powtorzone wartosci", "color rules", "conditional formatting", "highlight cells"],
        run: openPanel("panel-color-rules"),
      },
      {
        id: "zoom-in",
        label: tr("cpCmdZoomIn"),
        path: tr("cpPathView"),
        icon: IC.zoomIn,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["powieksz", "przybliz", "wieksza czcionka", "zoom in", "larger"],
        run: clickId("zoomInBtn"),
      },
      {
        id: "zoom-out",
        label: tr("cpCmdZoomOut"),
        path: tr("cpPathView"),
        icon: IC.zoomOut,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["pomniejsz", "oddal", "mniejsza czcionka", "zoom out", "smaller"],
        run: clickId("zoomOutBtn"),
      },
      {
        id: "zoom-reset",
        label: tr("cpCmdZoomReset"),
        path: tr("cpPathView"),
        icon: IC.reset,
        disabled: needsFile,
        disabledReason: needFileMsg,
        keywords: ["powiekszenie 100", "resetuj zoom", "domyslny rozmiar", "zoom 100", "reset zoom"],
        run: () => {
          const z = /** @type {HTMLSelectElement | null} */ (document.getElementById("zoomLevel"));
          if (z) { z.value = "1"; z.dispatchEvent(new Event("change", { bubbles: true })); }
        },
      },
      {
        id: "view-settings",
        label: tr("cpCmdViewSettings"),
        path: tr("cpPathView"),
        icon: IC.view,
        keywords: ["ustawienia widoku", "gestosc wierszy", "zawijanie", "szerokosci kolumn", "view settings", "density"],
        run: openPanel("panel-view"),
      },

      // ── Aplikacja, AI, koło, motyw, język, pomoc ──
      {
        id: "local-ai",
        label: tr("cpCmdAi"),
        path: tr("cpPathMenu"),
        icon: IC.spark,
        keywords: ["asystent ai", "ai", "llm", "model lokalny", "czat", "pomocnik", "assistant"],
        run: clickId("aiMenuItem"),
      },
      {
        id: "quick-wheel-editor",
        label: tr("cpCmdWheelEditor"),
        path: tr("cpPathWheel"),
        shortcut: "Q",
        icon: IC.wheel,
        disabled: () => typeof swbQuickWheel === "undefined" || !swbQuickWheel?.openEditor,
        keywords: ["kolo polecen", "kolko", "pie", "szybkie menu", "edytor kola", "radial", "quick wheel", "customize wheel"],
        run: () => { if (typeof swbQuickWheel !== "undefined" && swbQuickWheel?.openEditor) swbQuickWheel.openEditor(); },
      },
      {
        id: "toggle-theme",
        label: tr("cpCmdTheme"),
        path: tr("cpPathMenu"),
        shortcut: "Ctrl/⌘+Alt+/",
        icon: IC.theme,
        starter: true,
        keywords: ["motyw", "ciemny", "nocny", "jasny", "tryb ciemny", "tryb jasny", "dark mode", "light mode", "theme", "appearance"],
        run: () => { if (typeof toggleThemeQuick === "function") toggleThemeQuick(); },
      },
      {
        id: "toggle-lang",
        label: enLang ? tr("cpCmdLangPl") : tr("cpCmdLangEn"),
        path: tr("cpPathMenu"),
        icon: IC.globe,
        keywords: ["jezyk", "polski", "angielski", "tlumaczenie", "zmien jezyk", "language", "english", "polish"],
        run: () => { if (typeof applyLanguage === "function") applyLanguage(enLang ? "pl" : "en"); },
      },
      {
        id: "shortcuts",
        label: tr("cpCmdShortcuts"),
        path: tr("cpPathMenu"),
        shortcut: "Ctrl/⌘+/",
        icon: IC.keys,
        keywords: ["skroty klawiszowe", "klawiatura", "pomoc", "sciagawka", "shortcuts", "hotkeys", "keyboard", "help"],
        run: () => { if (typeof swbOpenShortcuts === "function") swbOpenShortcuts(); },
      },
      {
        id: "whats-new",
        label: tr("cpCmdWhatsNew"),
        path: tr("cpPathMenu"),
        icon: IC.spark,
        keywords: ["co nowego", "wersja", "zmiany", "nowosci", "aktualizacje", "changelog", "whats new", "version"],
        run: () => { if (typeof swbShowWhatsNew === "function") swbShowWhatsNew(); },
      },
      {
        id: "settings-backup",
        label: tr("cpCmdBackup"),
        path: tr("cpPathMenu"),
        icon: IC.save,
        keywords: ["kopia ustawien", "backup", "json", "eksport ustawien", "settings backup"],
        run: clickId("settingsBackupItem"),
      },
      {
        id: "event-log",
        label: tr("cpCmdLog"),
        path: tr("cpPathHelp"),
        icon: IC.file,
        keywords: ["dziennik zdarzen", "logi", "historia", "diagnoza", "event log", "logs"],
        run: openPanel("panel-log"),
      },
    ];
  }

  // ── Sekcja 2: Arkusze (zakładki) w otwartym skoroszycie ──
  function estimateSheetRows(ws) {
    if (!ws || !ws["!ref"]) return null;
    const m = /:([A-Z]+)(\d+)$/i.exec(String(ws["!ref"]));
    if (!m) return null;
    const n = parseInt(m[2], 10);
    return Number.isFinite(n) && n > 0 ? n : null;
  }

  function buildSheetsSection(normQ) {
    if (typeof workbook === "undefined" || !workbook || !Array.isArray(workbook.SheetNames)) return null;
    const names = workbook.SheetNames;
    if (!names.length) return null;
    // Bez zapytania pokazuj zakładki tylko gdy skoroszyt ma ≥2 arkusze
    if (!normQ && names.length < 2) return null;

    const cur = typeof currentSheetName === "string" ? currentSheetName : "";
    const qWords = normQ ? normQ.split(/\s+/) : [];
    const asksForSheets = qWords.some((w) => w === "arkusz" || w === "arkusze" || w === "zakladka" || w === "zakladki" || w === "sheet" || w === "sheets" || w === "tab" || w === "tabs");
    const matched = [];
    for (let i = 0; i < names.length; i++) {
      const name = names[i];
      const normName = SwbCommandPalette.normalizeText(name);
      if (normQ && !normName.includes(normQ) && !asksForSheets) {
        continue;
      }
      const rows = estimateSheetRows(workbook.Sheets?.[name]);
      const isCur = name === cur;
      matched.push({
        id: `sheet:${name}`,
        label: name,
        path: rows ? tr("cpSheetRows", { n: rows }) : tr("cpSheetTab"),
        badge: isCur ? tr("cpSheetCurrent") : "",
        badgeCurrent: isCur,
        icon: IC.sheet,
        remember: false,
        run: () => {
          if (typeof sheetSelect !== "undefined" && sheetSelect) {
            if (sheetSelect.value === name && currentSheetName === name) return;
            sheetSelect.value = name;
            if (typeof loadBtn !== "undefined" && loadBtn) loadBtn.click();
            else sheetSelect.dispatchEvent(new Event("change", { bubbles: true }));
          }
        },
      });
    }
    if (!matched.length) return null;
    return { id: "sheets", title: tr("cpSectionSheets"), items: matched };
  }

  // ── Sekcja 3: Funkcje Excela (~494 z FormulaEngine) ──
  const FN_KEYWORDS = {
    SUM: ["suma", "dodaj", "lacznie", "razem", "add", "total"],
    SUMIF: ["suma jezeli", "suma warunkowa", "dodaj jezeli"],
    SUMIFS: ["suma warunkow", "suma wielokrotna"],
    SUMPRODUCT: ["suma iloczynow", "wazone", "weighted"],
    AVERAGE: ["srednia", "przecietna", "mean", "avg"],
    AVERAGEIF: ["srednia jezeli", "srednia warunkowa"],
    AVERAGEIFS: ["srednia warunkow"],
    MEDIAN: ["mediana", "srodkowa"],
    STDEV: ["odchylenie", "odchylenie standardowe", "rozrzut"],
    "STDEV.S": ["odchylenie", "odchylenie standardowe", "statystyka"],
    "STDEV.P": ["odchylenie populacji", "odchylenie standardowe"],
    COUNT: ["ile liczb", "policz", "liczba"],
    COUNTA: ["ile niepustych", "policz komorki"],
    COUNTIF: ["licz jezeli", "ile pasuje", "policz warunek"],
    COUNTIFS: ["licz warunki"],
    IF: ["jezeli", "warunek", "czy", "jesli", "condition"],
    IFS: ["warunki", "wiele warunkow"],
    IFERROR: ["jezeli blad", "ukryj blad", "fallback"],
    VLOOKUP: ["wyszukaj pionowo", "szukaj w tabeli", "polacz tabele", "lookup"],
    XLOOKUP: ["x.wyszukaj", "wyszukaj", "szukaj w tabeli", "nowoczesne wyszukiwanie", "lookup"],
    HLOOKUP: ["wyszukaj poziomo"],
    INDEX: ["indeks", "wyszukaj"],
    MATCH: ["podaj pozycje", "znajdz pozycje", "dopasuj"],
    PMT: ["rata", "kredyt", "pozyczka", "splata", "odsetki", "loan", "mortgage", "payment"],
    IPMT: ["rata odsetkowa", "odsetki", "kredyt"],
    PPMT: ["rata kapitalowa", "kapital", "kredyt"],
    RATE: ["stopa", "oprocentowanie", "kredyt", "interest"],
    NPER: ["liczba rat", "okresy", "kredyt"],
    PV: ["wartosc biezaca", "kredyt", "kapital"],
    FV: ["wartosc przyszla", "oszczednosci", "lokata", "procent skladany"],
    IRR: ["wewnetrzna stopa zwrotu", "inwestycja", "zwrot"],
    XIRR: ["stopa zwrotu", "inwestycja", "daty", "nieregularne przeplywy", "return"],
    NPV: ["wartosc biezaca netto", "inwestycja", "przeplywy"],
    XNPV: ["wartosc biezaca netto", "inwestycja", "daty"],
    DATE: ["data", "utworz date", "rok miesiac dzien"],
    TODAY: ["dzis", "dzisiaj", "aktualna data", "biezaca data"],
    NOW: ["teraz", "aktualny czas", "data i godzina"],
    DATEDIF: ["roznica dat", "ile dni", "wiek", "staz"],
    EOMONTH: ["koniec miesiaca", "ostatni dzien miesiaca"],
    NETWORKDAYS: ["dni robocze", "pracujace", "bez weekendow"],
    TEXTSPLIT: ["podziel tekst", "rozdziel", "separator", "split"],
    TEXTJOIN: ["polacz tekst", "zlacz tekst", "sklej", "join"],
    TEXTBEFORE: ["tekst przed", "wytnij przed"],
    TEXTAFTER: ["tekst po", "wytnij po"],
    CONCAT: ["zlacz", "polacz tekst", "sklej"],
    LEFT: ["lewy", "pierwsze znaki", "poczatek tekstu"],
    RIGHT: ["prawy", "ostatnie znaki", "koniec tekstu"],
    MID: ["fragment tekstu", "wytnij ze srodka"],
    SUBSTITUTE: ["podstaw", "zamien tekst"],
    REGEXEXTRACT: ["regex", "wyrazenie regularne", "wyodrebnij"],
    ROUND: ["zaokraglij", "miejsca po przecinku"],
    UNIQUE: ["unikalne", "bez powtorzen", "bez duplikatow"],
    FILTER: ["filtruj dane", "wybierz wiersze"],
    SORT: ["sortuj zakres", "posortuj"],
    LET: ["zmienna", "nazwij wynik", "excel 365"],
    LAMBDA: ["wlasna funkcja", "lambda", "excel 365"],
    AGGREGATE: ["agreguj", "suma bez bledow", "pomin ukryte"],
    SUBTOTAL: ["sumy posrednie", "widoczne wiersze"],
  };

  /** @type {{ en: string, enNorm: string, pl: string, plNorm: string, kwNorm: string[], rank: number }[] | null} */
  let fnIndexCache = null;

  function getFnIndex() {
    if (fnIndexCache) return fnIndexCache;
    if (typeof FormulaEngine === "undefined") return [];
    const FE = FormulaEngine;
    const catRank = new Map();
    let idx = 0;
    (FE.CATALOG || []).forEach((row) => { if (!catRank.has(row[0])) catRank.set(row[0], idx++); });
    const all = FE.UI_FUNCTIONS || FE.ALL_FUNCTIONS || Object.keys(FE.PL_NAMES || {});
    fnIndexCache = all.map((en) => {
      const pl = (FE.PL_NAMES && FE.PL_NAMES[en]) || en;
      const kws = FN_KEYWORDS[en] || [];
      return {
        en,
        enNorm: SwbCommandPalette.normalizeText(en),
        pl,
        plNorm: SwbCommandPalette.normalizeText(pl),
        kwNorm: kws.map(SwbCommandPalette.normalizeText),
        rank: catRank.has(en) ? catRank.get(en) : 2000,
      };
    });
    return fnIndexCache;
  }

  function insertExcelFunction(en) {
    if (!hasFile()) return;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return;
    // Na telefonie (body.ph-on) pasek formuły (#editBars) jest ukryty poza trybem .ph-editing — pokaż go przed fokusem
    if (document.body.classList.contains("ph-on")) {
      document.body.classList.add("ph-editing");
    }
    // Jeśli żadna komórka nie jest zaznaczona, ustaw fokus na pierwszą widoczną komórkę danych
    if (typeof focusedCellState !== "undefined" && !focusedCellState) {
      const firstTd = /** @type {HTMLElement | null} */ (document.querySelector("#dataTable tbody tr[data-row-key] td[data-col-index]"));
      if (firstTd) firstTd.click();
    }
    if (typeof window.swbInsertFormulaFunction === "function") {
      window.swbInsertFormulaFunction(en);
    }
  }

  function buildFunctionsSection(rawQ, normQ) {
    if (normQ.length < 2) return null;
    const index = getFnIndex();
    if (!index.length) return null;
    const isPl = typeof currentLang !== "string" || currentLang === "pl";
    const needFileMsg = tr("cpNeedFile");
    const scored = [];

    for (let i = 0; i < index.length; i++) {
      const fn = index[i];
      let score = 0;
      if (fn.enNorm === normQ || fn.plNorm === normQ) score = 1000;
      else if (fn.plNorm.startsWith(normQ) || fn.enNorm.startsWith(normQ)) score = 820;
      else if (fn.plNorm.includes(normQ) || fn.enNorm.includes(normQ)) score = 620;
      else if (fn.kwNorm.some((kw) => kw === normQ)) score = 580;
      else if (fn.kwNorm.some((kw) => kw.startsWith(normQ) || kw.includes(normQ))) score = 480;
      if (score <= 0) continue;
      // Funkcje z głównego katalogu wygrywają remisy
      const bonus = fn.rank < 1000 ? Math.max(0, 60 - Math.floor(fn.rank / 5)) : 0;
      scored.push({ fn, score: score + bonus });
    }

    if (!scored.length) return null;
    scored.sort((a, b) => b.score - a.score || a.fn.rank - b.fn.rank || a.fn.pl.localeCompare(b.fn.pl, "pl"));
    const top = scored.slice(0, 8);

    const items = top.map(({ fn }) => {
      const dispName = isPl ? fn.pl : fn.en;
      const altName = isPl && fn.pl !== fn.en ? fn.en : (!isPl && fn.pl !== fn.en ? fn.pl : "");
      const syn = typeof window.swbFormulaSyntax === "function" ? window.swbFormulaSyntax(fn.en) : `${dispName}(…)`;
      return {
        id: `fn:${fn.en}`,
        label: altName ? `${dispName} (${altName})` : dispName,
        subtitle: `=${syn}`,
        monoSub: true,
        badge: "fx",
        icon: IC.fx,
        remember: false,
        disabled: needsFile,
        disabledReason: needFileMsg,
        run: () => insertExcelFunction(fn.en),
      };
    });

    return { id: "functions", title: tr("cpSectionFunctions"), items };
  }

  // ── Utworzenie instancji palety ──
  const paletteText = (k, params) => {
    const key = `cp${k.charAt(0).toUpperCase()}${k.slice(1)}`;
    const v = tr(key, params);
    return v === key ? undefined : v;
  };

  const palette = SwbCommandPalette.createCommandPalette({
    storageKey: "swb-cmd-palette-recent-v1",
    maxRecent: 5,
    t: paletteText,
    label: () => tr("cpLabel"),
    placeholder: () => tr("cpPlaceholder"),
    formatShortcut: (s) => (typeof swbKeysText === "function" ? swbKeysText(s) : s),
    getCommands,
    getExtraSections: (rawQ, normQ) => {
      const out = [];
      const sheets = buildSheetsSection(normQ);
      if (sheets) out.push(sheets);
      const fns = buildFunctionsSection(rawQ, normQ);
      if (fns) out.push(fns);
      return out;
    },
    canOpen: () => {
      // Nie otwieraj nad pełnoekranowym raportem ani otwartym oknem dialogowym aplikacji
      if (typeof rpIsOpen !== "undefined" && rpIsOpen) return false;
      if (document.querySelector('.modal:not(.hidden), .app-dialog-backdrop:not([hidden])')) return false;
      return true;
    },
  });

  // ── Podpięcie dyskretnych wyzwalaczy UI (desktop: wstążka ⌘K; telefon/menu: menu ⋯) ──
  function syncTriggerLabels() {
    const triggerBtn = byId("cmdPaletteBtn");
    if (triggerBtn) {
      triggerBtn.setAttribute("aria-label", tr("cpTriggerAria"));
      const kbd = triggerBtn.querySelector("kbd");
      if (kbd && typeof swbKeysText === "function") kbd.textContent = swbKeysText("Ctrl/⌘+K");
    }
    const menuItem = byId("cmdPaletteMenuItem");
    if (menuItem) {
      const txt = byId("cmdPaletteMenuText");
      if (txt) txt.textContent = tr("cpMenuLabel");
      const kbd = byId("cmdPaletteMenuKbd");
      if (kbd && typeof swbKeysText === "function") kbd.textContent = swbKeysText("Ctrl/⌘+K");
    }
  }

  document.addEventListener("DOMContentLoaded", () => {
    syncTriggerLabels();
    byId("cmdPaletteBtn")?.addEventListener("click", () => palette.open());
    byId("cmdPaletteMenuItem")?.addEventListener("click", () => {
      const menu = byId("appMenu");
      if (menu) menu.hidden = true;
      byId("appMenuBtn")?.setAttribute("aria-expanded", "false");
      palette.open();
    });
  });

  // Odśwież teksty po zmianie języka
  if (typeof window.applyLanguage === "function") {
    const origApplyLang = window.applyLanguage;
    window.applyLanguage = function applyLanguagePalette(...args) {
      const res = origApplyLang.apply(this, args);
      syncTriggerLabels();
      palette.refresh();
      return res;
    };
  }

  return palette;
})();
