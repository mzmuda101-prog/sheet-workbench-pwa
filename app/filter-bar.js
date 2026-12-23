// @ts-check
// filter-bar.js — dwie rzeczy, które skracają drogę do filtra:
//
//  1. Pasek „co teraz filtruje" (#activeFilters): pod paskiem narzędzi jedna linia
//     pigułek — każdy aktywny filtr z ×, liczba „Widać X z Y" i „Wyczyść". Bez niego
//     przy 12 wierszach z 3000 trzeba było otwierać panel, żeby zrozumieć, co je ukrywa.
//     Czyta STAN KONTROLEK w chwili applyFilters (migawka lastAppliedFilters), więc
//     pokazuje to, co naprawdę działa, a nie to, co ktoś wpisał w panelu i nie zatwierdził.
//
//  2. Menu komórki (#cellMenu): prawy klik, przytrzymanie palcem albo klawisz menu /
//     Shift+F10 na komórce → „Pokaż tylko takie" / „Ukryj takie" / „Kopiuj".
//     Filtr trafia do szybkiego szukania jako zwykła składnia („Status:="Anulowana"",
//     „Status:!="Anulowana""), więc widać go w polu, da się go poprawić ręcznie,
//     a kolejne kliknięcia DOKLEJAJĄ się przez && (jak „filtr według zaznaczenia" w Accessie).

// ── 1. Pasek aktywnych filtrów ──────────────────────────────────────────────────

const activeFiltersEl = document.getElementById("activeFilters");

function afSelectText(select) {
  const opt = select && select.selectedOptions && select.selectedOptions[0];
  return opt ? String(opt.textContent || "").trim() : "";
}

function afShort(text, max = 40) {
  const s = String(text || "").replace(/\s+/g, " ").trim();
  return s.length > max ? `${s.slice(0, max - 1)}…` : s;
}

// Zapytanie po ludzku: „Osoba:="Anna" && Projekt:!="Beta"" → „Osoba = Anna · Projekt ≠ Beta".
// Tłumaczy tylko proste warunki kolumnowe (=, !=, puste); resztę zostawia jak w polu.
// null = nie ma czego upiększać (zwykły tekst zostaje w cudzysłowie „…”).
function afPrettyQuery(query) {
  if (!/:!?=/.test(query) || /[{}]|\|\|/.test(query)) return null;
  const parts = query.split("&&").map((p) => p.trim()).filter(Boolean);
  let changed = false;
  const out = parts.map((part) => {
    const m = part.match(/^(.+?):(!?)=(?!<<|>>)\s*(.*)$/);
    if (!m) return part;
    changed = true;
    const val = unquoteTerm(m[3]);
    const shown = val ? afShort(val, 28) : t("cellMenuEmptyValue");
    return `${m[1].trim()} ${m[2] ? "≠" : "="} ${shown}`;
  });
  return changed ? out.join(" · ") : null;
}

// Opis jednego filtra tekstowego: „„faktura”” + NIE / tryb / puste / kolumny.
function afTextFilterChip(queryEl, modeEl, negateEl, emptyEl, colSet) {
  const query = String(queryEl?.value || "").trim();
  const emptyMode = emptyEl ? getNormalizedSelectValue(emptyEl) : "all";
  if (!query && emptyMode === "all") return null;
  const parts = [];
  if (negateEl?.checked) parts.push({ text: t("activeFiltersNot"), tag: "not" });
  if (query) {
    const pretty = afPrettyQuery(query);
    parts.push({ text: pretty || `„${afShort(query)}”`, tag: "query" });
  }
  const mode = modeEl ? getNormalizedSelectValue(modeEl) : "contains";
  if (query && mode && mode !== "contains") parts.push({ text: afSelectText(modeEl), tag: "meta" });
  if (emptyMode !== "all") parts.push({ text: afSelectText(emptyEl), tag: "meta" });
  if (colSet && colSet.size) parts.push({ text: t("activeFiltersCols", { n: colSet.size }), tag: "meta" });
  return parts;
}

function afDateChip() {
  const mode = getNormalizedSelectValue(dateModeEl);
  const emptyMode = getNormalizedSelectValue(dateEmptyModeEl);
  const parts = [];
  if (dateNegateEl.checked) parts.push({ text: t("activeFiltersNot"), tag: "not" });
  if (mode === "last_n_days") {
    const n = Math.max(1, parseInt(lastDaysEl.value || "30", 10));
    parts.push({ text: t("activeFiltersLastDays", { n }), tag: "query" });
  } else {
    const from = dateFromEl.value.trim();
    const to = dateToEl.value.trim();
    if (from && mode !== "before") parts.push({ text: t("activeFiltersFrom", { d: from }), tag: "query" });
    if (to && mode !== "after") parts.push({ text: t("activeFiltersTo", { d: to }), tag: "query" });
  }
  if (emptyMode !== "all") parts.push({ text: afSelectText(dateEmptyModeEl), tag: "meta" });
  const hasRange = parts.some((p) => p.tag === "query");
  if (!hasRange && emptyMode === "all") return null;
  return parts;
}

// Zdjęcie jednego filtra = wyzerowanie JEGO kontrolek + ten sam przebieg co „Filtruj".
function afRerun() {
  filtersCommitted = true;
  applyFilters();
  sortRows();
  scheduleViewRefresh({ table: true, analyses: true, filterBadge: true });
}

function afClearSearch1() {
  searchQueryEl.value = "";
  filterNegateEl.checked = false;
  filterEmptyModeEl.value = "all";
  quickSearchHighlightMode = false;
  quickSearchCellsMode = false;
  quickSearchFilterCellsMode = false;
  syncQuickSearchInputs();
  syncQuickSearchModeControls();
  afRerun();
}
function afClearSearch2() {
  searchQuery2El.value = "";
  filterNegate2El.checked = false;
  filterEmptyMode2El.value = "all";
  afRerun();
}
function afClearDates() {
  dateModeEl.value = "between";
  dateFromEl.value = "";
  dateToEl.value = "";
  lastDaysEl.value = "";
  dateEmptyModeEl.value = "all";
  dateNegateEl.checked = false;
  updateDateChipsActive();
  afRerun();
}
function afClearOnlyData() {
  onlyNonEmptyEl.checked = false;
  afRerun();
}
function afClearSmart() {
  resetSmartFilterState({ silent: false });
  afRerun();
}
function afClearValidation() {
  validationState.showOnly = false;
  const cb = /** @type {HTMLInputElement | null} */ (document.getElementById("validationShowOnly"));
  if (cb) cb.checked = false;
  if (typeof refreshValidationView === "function") refreshValidationView();
  else afRerun();
}

function afCollectChips() {
  const chips = [];
  const s1 = afTextFilterChip(searchQueryEl, filterModeEl, filterNegateEl, filterEmptyModeEl, columnSelections.filter1);
  if (s1) chips.push({ id: "search1", parts: s1, clear: afClearSearch1 });
  const s2 = afTextFilterChip(searchQuery2El, filterMode2El, filterNegate2El, filterEmptyMode2El, columnSelections.filter2);
  if (s2) chips.push({ id: "search2", parts: [{ text: t("activeFiltersFilter2"), tag: "label" }, ...s2], clear: afClearSearch2 });
  const d = afDateChip();
  if (d) chips.push({ id: "dates", parts: [{ text: t("activeFiltersDates"), tag: "label" }, ...d], clear: afClearDates });
  columnValueFilters.forEach((c, name) => chips.push({ id: "values", parts: [{ text: swbValueFilterText(name, c.neg, [...c.vals.values()]), tag: "query" }], clear: () => { columnValueFilters.delete(name); afRerun(); } }));
  if (onlyNonEmptyEl.checked) chips.push({ id: "onlydata", parts: [{ text: t("activeFiltersOnlyData"), tag: "label" }], clear: afClearOnlyData });
  const smartN = typeof smartActiveCount === "function" ? smartActiveCount() : 0;
  if (smartN) chips.push({ id: "smart", parts: [{ text: t("activeFiltersSmart", { n: smartN }), tag: "label" }], clear: afClearSmart });
  if (validationState && validationState.showOnly) chips.push({ id: "validation", parts: [{ text: t("activeFiltersValidation"), tag: "label" }], clear: afClearValidation });
  if (typeof swbChangedOnly !== "undefined" && swbChangedOnly) chips.push({ id: "changed", parts: [{ text: t("activeFiltersChanged"), tag: "label" }], clear: () => swbSetChangedOnly("") });
  if (typeof swbNotesOnly !== "undefined" && swbNotesOnly) chips.push({ id: "notes", parts: [{ text: t("activeFiltersNotes"), tag: "label" }], clear: () => swbSetNotesOnly(false) });
  return chips;
}

function renderActiveFilters() {
  if (!activeFiltersEl) return;
  const snap = lastAppliedFilters;
  const chips = (snap && currentHeaders.length) ? afCollectChips() : [];
  const filtering = !!(chips.length && snap && (snap.filtering || snap.marking));
  // sortowanie też jest „stanem widoku” — widać je tu i zdejmuje się je jednym ×
  const sortText = Array.isArray(multiSortState) && multiSortState.length && currentHeaders.length
    ? describeViewSort({ sort: multiSortState }) : "";
  // Nic nie filtruje, nie wyróżnia ani nie sortuje → pasek znika (zero miejsca na ekranie).
  if (!filtering && !sortText) {
    activeFiltersEl.classList.add("hidden");
    activeFiltersEl.replaceChildren();
    return;
  }
  activeFiltersEl.setAttribute("aria-label", t("activeFiltersAria"));
  const frag = document.createDocumentFragment();

  if (filtering) {
    const count = document.createElement("span");
    count.className = "af-count";
    const loc = typeof currentLang !== "undefined" && currentLang === "en" ? "en-US" : "pl-PL";
    const fmt = (n) => Number(n).toLocaleString(loc);
    count.textContent = snap.filtering
      ? t("activeFiltersShown", { shown: fmt(snap.matched), total: fmt(snap.total) })
      : t("activeFiltersMarked", { count: fmt(snap.matched), total: fmt(snap.total) });
    frag.appendChild(count);
  }
  if (sortText) {
    const el = document.createElement("span");
    el.className = "af-chip af-sort";
    el.dataset.filter = "sort";
    const part = document.createElement("span");
    part.className = "af-part af-label";
    part.textContent = t("vsSortLabel", { sort: sortText });
    el.appendChild(part);
    const x = document.createElement("button");
    x.type = "button";
    x.className = "af-remove";
    x.textContent = "×";
    x.setAttribute("aria-label", t("resetSortAria"));
    x.dataset.hint = t("resetSortHint");
    x.addEventListener("click", () => swbResetSort());
    el.appendChild(x);
    frag.appendChild(el);
  }

  chips.forEach((chip) => {
    const el = document.createElement("span");
    el.className = "af-chip";
    el.dataset.filter = chip.id;
    const label = chip.parts.map((p) => p.text).join(" ");
    chip.parts.forEach((p) => {
      const part = document.createElement("span");
      part.className = `af-part af-${p.tag}`;
      part.textContent = p.text;
      el.appendChild(part);
    });
    const x = document.createElement("button");
    x.type = "button";
    x.className = "af-remove";
    x.textContent = "×";
    x.setAttribute("aria-label", t("activeFiltersRemove", { label }));
    x.addEventListener("click", chip.clear);
    el.appendChild(x);
    frag.appendChild(el);
  });

  // zapisany widok (qs-history.js): jego nazwa, gdy pasuje dokładnie; inaczej „☆ Zapisz widok”
  if (typeof swbCurrentViewName === "function") {
    const viewName = swbCurrentViewName();
    if (viewName) {
      const v = document.createElement("span");
      v.className = "af-view";
      v.textContent = `★ ${viewName}`;
      v.setAttribute("aria-label", t("viewsActive", { name: viewName }));
      frag.appendChild(v);
    } else {
      const save = document.createElement("button");
      save.type = "button";
      save.className = "af-save-view";
      save.textContent = t("viewsSaveBtn");
      save.addEventListener("click", () => swbSaveCurrentView());
      frag.appendChild(save);
    }
  }

  if (filtering) {
    const clearAll = document.createElement("button");
    clearAll.type = "button";
    clearAll.className = "af-clear-all";
    clearAll.textContent = t("activeFiltersClearAll");
    clearAll.setAttribute("aria-label", t("activeFiltersClearAllAria"));
    clearAll.addEventListener("click", () => { if (resetFiltersBtn) resetFiltersBtn.click(); });
    frag.appendChild(clearAll);
  }

  activeFiltersEl.replaceChildren(frag);
  activeFiltersEl.classList.remove("hidden");
}

// ── 2. Menu komórki: „Pokaż tylko takie / Ukryj takie" ─────────────────────────

const cellMenuEl = document.getElementById("cellMenu");
let cellMenuTarget = null;         // { header, value, td }
let cellMenuReturnFocus = null;
let suppressCellClickUntil = 0;    // po przytrzymaniu palcem: połknij klik (nie otwieraj edytora)
// Menu otwarte PRZYTRZYMANIEM leży pod palcem — puszczenie palca daje kliknięcie, które trafiało
// w pozycję menu pod nim (np. „Pokaż wiersze…” albo „Sortuj rosnąco” bez decyzji użytkownika).
// Połykamy tylko TEN jeden klik; każde nowe stuknięcie zaczyna się od touchstart i zeruje flagę.
let swallowLongPressMenuClick = false;
function swbMenuOpenedByLongPress() {
  swallowLongPressMenuClick = true;
  setTimeout(() => { swallowLongPressMenuClick = false; }, 1500);
}
document.addEventListener("touchstart", () => { swallowLongPressMenuClick = false; }, { capture: true, passive: true });

// Safari i Chrome „przyciągają” palec do pobliskiego klikalnego elementu, a w siatce jedynym takim jest
// aktywna komórka (tabindex=0). Przy wierszach ~20 px stuknięcie wiersz niżej trafiało w nią i otwierało
// jej menu, a „Usuń wiersz” usuwał nie ten wiersz. Liczy się to, co leży pod palcem.
const swbIsFinger = (e) => e.pointerType === "touch" || e.pointerType === "pen";
function swbTouchEl(e) {
  if (!e.touches && !swbIsFinger(e)) return e.target; // mysz i klawisz menu wskazują dokładnie
  const p = e.touches ? e.touches[0] : e;
  return (p && document.elementFromPoint(p.clientX, p.clientY)) || e.target;
}
let touchTap = null; // { el, x, y } ostatniego dotknięcia
document.addEventListener("pointerdown", (e) => {
  touchTap = swbIsFinger(e) ? { el: swbTouchEl(e), x: e.clientX, y: e.clientY } : null;
}, true);
document.addEventListener("pointercancel", () => { touchTap = null; }, true);
// przeciągnięcie rysikiem też może skończyć się „click” — to nie stuknięcie
document.addEventListener("pointerup", (e) => { if (touchTap && Math.hypot(e.clientX - touchTap.x, e.clientY - touchTap.y) > 10) touchTap = null; }, true);
window.addEventListener("click", (e) => {
  if (!e.isTrusted || !touchTap || !tableEl) return;
  const tap = touchTap;
  touchTap = null;
  const target = /** @type {Element} */ (e.target);
  if (!tableEl.contains(target)) return;
  const real = tap.el.isConnected ? tap.el : document.elementFromPoint(tap.x, tap.y); // wiersz mógł się przerysować
  const cell = real?.closest("td, th");
  if (!cell || !tableEl.contains(cell) || cell === target.closest("td, th")) return;
  e.stopImmediatePropagation();
  e.preventDefault();
  real.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: window, detail: e.detail, clientX: tap.x, clientY: tap.y }));
}, true);

// Menu działa na tym, dla czego je otwarto — także gdy zaznaczenie zmieni się, zanim wybierze się pozycję.
// Zwraca funkcję: przywróć tamto zaznaczenie; false = to już inny arkusz, plik wczytany od nowa, inne kolumny
// albo inne wiersze w zaznaczeniu (filtr, sortowanie). Taka zmiana od razu zamyka menu (renderActiveTable).
function swbKeepSelection(close) {
  const [focus, end, kind, wb, sheet] = [focusedCellState, selectedCellState, selectionKind, workbook, currentSheetName];
  const seen = () => JSON.stringify([currentDisplayModel?.mode, currentDisplayModel?.headers, swbRangeRowKeys(focus, end)]);
  const before = seen();
  const same = () => wb === workbook && sheet === currentSheetName && seen() === before;
  swbMenuGuard = { same, close };
  return () => {
    if (!same()) return false;
    if (focus === focusedCellState && end === selectedCellState && kind === selectionKind) return true;
    setSelectionKind(kind, { repaint: false });
    setFocusedCell(focus ? focus.rowKey : "", focus ? focus.colIndex0 : -1, { scroll: false });
    if (end) setSelectedCell(end.rowKey, end.colIndex0, { scroll: false });
    return true;
  };
}

// Wartość komórki w składni szybkiego szukania. null = nie da się jej wyrazić
// (&&, ||, { } rozbiłyby zapytanie na części; „ !” parser bierze za wykluczenie słowa,
// a cudzysłów w środku zamknąłby frazę — „Uwaga !pilne” dawało dwa warunki).
function buildCellFilterTerm(header, value, exclude) {
  const h = String(header ?? "").replace(/\s+/g, " ").trim();
  const v = String(value ?? "").replace(/\s+/g, " ").trim();
  const bad = (x) => /&&|\|\||[{}"]|(^|\s)!/.test(x);
  if (bad(h) || bad(v)) return null;
  return `${h}:${exclude ? "!=" : "="}"${v}"`;
}

// Doklejenie do istniejącego zapytania przez && — tylko gdy znaczenie zostaje to samo.
// Zwraca { query, replaced }.
function combineWithCurrentQuery(term) {
  const prev = String(searchQueryEl.value || "").trim();
  const committed = !!(lastAppliedFilters && (lastAppliedFilters.filtering || lastAppliedFilters.marking));
  if (!prev || !committed) return { query: term, replaced: false };
  // cały warunek już jest (jako jedna z części &&) — samo „zawiera” brało A:="x" za obecne w Data A:="x"
  if (prev.split("&&").some((part) => part.trim().toLowerCase() === term.toLowerCase())) return { query: prev, replaced: false };
  // Odwrócone szukanie (≠) odwróciłoby też doklejony warunek — tu nie da się połączyć.
  if (filterNegateEl.checked) return { query: term, replaced: true };
  // Poprzednie zapytanie bez operatorów było dosłownym tekstem; włączając operatory
  // zmienilibyśmy jego sens, jeśli ma znaki specjalne.
  if (!filterOperatorsEl?.checked && /&&|\|\||[{}!:]|>>|<</.test(prev)) return { query: term, replaced: true };
  if (prev.includes("||")) {
    if (/[{}]/.test(prev)) return { query: term, replaced: true }; // nawiasów nie zagnieżdżamy
    return { query: `{${prev}} && ${term}`, replaced: false };
  }
  return { query: `${prev} && ${term}`, replaced: false };
}

// ── Menu dla zaznaczenia WIELU komórek ───────────────────────────────────────
// Wiersz zaznaczenia = kombinacja wartości w zaznaczonych kolumnach. „Pokaż" = wiersze,
// które mają KTÓRĄKOLWIEK z tych kombinacji; „Ukryj" = wiersze, które nie mają żadnej.
// Parser szukania zna ||, && oraz grupy {…} jednego poziomu (także !{…}), więc:
//   jedna kolumna:  pokaż {K:="a" || K:="b"}          ukryj K:!="a" && K:!="b"
//   kilka kolumn:   pokaż {A:="x" && B:="y"} || {…}   ukryj !{A:="x" && B:="y"} && !{…}
const CELL_MENU_MULTI_MAX = 40; // więcej różnych kombinacji = nieczytelne zapytanie

// Prostokąt zaznaczenia, jeśli komórka pod menu leży W NIM i ma on > 1 komórkę.
function cellMenuSelectionRect(td) {
  const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
  if (!rect || rect.rowCount * rect.colCount < 2) return null;
  const rowKey = td.parentElement?.dataset.rowKey || "";
  const col = parseInt(td.dataset.colIndex || "", 10);
  if (!rect.rowKeys.has(rowKey) || !(col >= rect.colMin && col <= rect.colMax)) return null;
  return rect;
}

function collectSelectionCombos(rect) {
  const headers = [];
  for (let c = rect.colMin; c <= rect.colMax; c++) headers.push({ col: c, header: rect.model.headers[c] });
  const seen = new Set();
  const combos = [];
  for (let r = rect.rowStart; r <= rect.rowEnd; r++) {
    const row = rect.model.rows[r];
    if (!row || row.isPreRow) continue; // filtr dotyczy rekordów, nie tytułu nad tabelą
    const values = headers.map(({ col }) => String(getDisplayValue(row, col) ?? "").replace(/\s+/g, " ").trim());
    const key = values.join("\u0000").toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    combos.push(values);
  }
  return { headers, combos };
}

// Zwraca { term, andChain } albo { error }. andChain = da się dokleić do bieżącego
// zapytania przez && (bez zagnieżdżania nawiasów).
function buildMultiCellFilterQuery(target, exclude) {
  const { headers, combos } = target;
  if (headers.some((h) => !String(h.header ?? "").trim())) return { error: t("cellMenuNoHeader") };
  if (combos.length > CELL_MENU_MULTI_MAX) {
    return { error: t("cellMenuMultiTooMany", { count: combos.length, max: CELL_MENU_MULTI_MAX }) };
  }
  const parts = [];
  for (const values of combos) {
    const terms = values.map((v, i) => buildCellFilterTerm(headers[i].header, v, false));
    if (terms.some((x) => !x)) return { error: t("cellMenuUnsupported") };
    parts.push(terms);
  }
  if (headers.length === 1) {
    if (exclude) {
      const terms = combos.map((values) => buildCellFilterTerm(headers[0].header, values[0], true));
      if (terms.some((x) => !x)) return { error: t("cellMenuUnsupported") };
      return { term: terms.join(" && "), andChain: true };
    }
    const flat = parts.map((terms) => terms[0]);
    return { term: flat.length === 1 ? flat[0] : `{${flat.join(" || ")}}`, andChain: true };
  }
  if (exclude) return { term: parts.map((terms) => `!{${terms.join(" && ")}}`).join(" && "), andChain: true };
  if (parts.length === 1) return { term: parts[0].join(" && "), andChain: true };
  return { term: parts.map((terms) => `{${terms.join(" && ")}}`).join(" || "), andChain: false };
}

function applyCellFilter(exclude) {
  const target = cellMenuTarget;
  closeCellMenu({ restoreFocus: false });
  if (!target) return;
  let term;
  let andChain = true;
  if (target.multi) {
    const built = buildMultiCellFilterQuery(target, exclude);
    if (built.error) { toast(built.error, "warning"); return; }
    ({ term, andChain } = built);
  } else {
    if (!String(target.header ?? "").trim()) { toast(t("cellMenuNoHeader"), "warning"); return; }
    term = buildCellFilterTerm(target.header, target.value, exclude);
    if (!term) { toast(t("cellMenuUnsupported"), "warning"); return; }
  }
  // Suma kombinacji (…) || (…) nie da się dokleić przez && bez zagnieżdżania nawiasów,
  // których parser nie zna — wtedy bieżące szukanie jest zastępowane (z komunikatem).
  const hadQuery = !!String(searchQueryEl.value || "").trim()
    && !!(lastAppliedFilters && (lastAppliedFilters.filtering || lastAppliedFilters.marking));
  // Warunki, które bieżące szukanie JUŻ zawiera, nie są doklejane drugi raz
  // (np. zaznaczenie wiersza po wcześniejszym „Pokaż tylko takie" na jednej z jego komórek).
  if (target.multi && andChain && hadQuery && !/[{}]/.test(term)) {
    const prevParts = new Set(String(searchQueryEl.value || "").split("&&").map((p) => p.trim().toLowerCase()));
    const fresh = term.split(" && ").filter((part) => !prevParts.has(part.trim().toLowerCase()));
    if (fresh.length) term = fresh.join(" && ");
  }
  const { query, replaced } = andChain ? combineWithCurrentQuery(term) : { query: term, replaced: hadQuery };

  if (replaced && filterNegateEl.checked) filterNegateEl.checked = false;
  // Składnia „Kolumna:" działa tylko z operatorami — włączamy je wszędzie naraz.
  [filterOperatorsEl, quickSearchOperatorsEl, quickSearchPopupOperatorsEl].forEach((el) => { if (el) el.checked = true; });
  // „Pokaż tylko" ma filtrować; „Zaznacz"/„Podświetl" zostawiłyby wszystkie wiersze.
  const action = quickSearchActionEl ? quickSearchActionEl.value : "filter";
  const nextAction = action === "filter-cells" ? "filter-cells" : "filter";
  [quickSearchActionEl, quickSearchPopupActionEl].forEach((el) => { if (el) el.value = nextAction; });
  if (quickSearchEl) quickSearchEl.value = query;
  if (quickSearchPopupInput) quickSearchPopupInput.value = query;
  searchQueryEl.value = query;
  syncQuickSearchModeControls();
  applyQuickSearch();
  if (replaced) toast(t("cellMenuReplaced"), "info");
}

// „Wklej" pojawia się dopiero, gdy coś skopiowano W TEJ APCE — etykieta mówi, CO się
// wklei (wartość albo rozmiar bloku), a przy jednej wartości i zakresie: do ilu komórek.
// Schowka systemu nie podglądamy (iOS pytałby o zgodę przy każdym otwarciu menu);
// skopiowane gdzie indziej wkleja Ctrl/⌘+V albo „Wklej" w pasku akcji.
function cellMenuPasteItem(target) {
  const clip = typeof internalClipboard !== "undefined" ? internalClipboard : null;
  if (!clip || !workbook || currentDisplayModel?.mode !== "wide") return null;
  const cells = target.multi ? target.rect.rowCount * target.rect.colCount : 1;
  let label;
  if (clip.rows === 1 && clip.cols === 1) {
    const f = clip.cells && clip.cells[0][0] && clip.cells[0][0].f;
    const val = (f && swbFormulaShiftText(f, 0, 0)) || clip.tsv;
    const shown = val.trim() ? `„${afShort(val, 22)}”` : t("cellMenuEmptyValue");
    label = cells > 1 ? t("cellMenuPasteFill", { value: shown, count: cells }) : t("cellMenuPaste", { value: shown });
  } else {
    label = t("cellMenuPasteBlock", { rows: clip.rows, cols: clip.cols });
  }
  return { id: "paste", label, run: () => { closeCellMenu(); pasteClipboardToSelection({ source: "app" }); } };
}

// „Wklej same wartości” — tylko gdy kopia niesie format (z tej aplikacji); bez niej oba
// wklejenia byłyby identyczne.
function cellMenuPasteValuesItem(target) {
  const clip = typeof internalClipboard !== "undefined" ? internalClipboard : null;
  if (!clip || !clip.cells || !workbook || currentDisplayModel?.mode !== "wide") return null;
  return { id: "paste-values", label: t("cellMenuPasteValues"), run: () => { closeCellMenu(); pasteClipboardToSelection({ source: "app", mode: "values" }); } };
}

// „Wyjaśnij formułę” (formula-explain.js) — tylko gdy komórka ma formułę z pliku/wpisaną
function cellMenuExplainItem(target) {
  if (typeof swbOpenFormulaExplain !== "function" || !target.row || !Number.isFinite(target.row.rowIndex0) || currentDisplayModel?.mode !== "wide") return null;
  const r = target.row.rowIndex0;
  const c = currentStartCol + target.col;
  const formula = typeof swbFormulaText === "function" ? swbFormulaText(currentSheetName, XLSX.utils.encode_cell({ r, c })) : null;
  if (!formula) return null;
  return { id: "explain", label: t("cellMenuExplain"), run: () => { closeCellMenu(); swbOpenFormulaExplain({ formula, r, c }); } };
}

// „Wyczyść zawartość” (= Delete, format zostaje — jak w Excelu); na telefonie bez klawiatury
// to jedyna droga, żeby opróżnić kilka komórek naraz.
function cellMenuClearItem() {
  if (!workbook || currentDisplayModel?.mode !== "wide") return null;
  if (typeof swbIsEditMode === "function" && !swbIsEditMode()) return null;
  return { id: "clear", label: t("cellMenuClear"), run: () => { closeCellMenu(); cfmtClearContents(); } };
}

// Wypełnianie zaznaczenia — na dotyku to JEDYNA droga (róg pod palcem tylko rozciąga
// zaznaczenie, autofill.js), a na myszy skrót obok Ctrl+D/R i uchwytu.
function cellMenuFillItems(target) {
  const rect = target.rect;
  if (!rect || !workbook || currentDisplayModel?.mode !== "wide" || typeof swbFillRange !== "function") return [];
  if (typeof swbIsEditMode === "function" && !swbIsEditMode()) return [];
  return [
    { id: "fill-series", label: t("cellMenuFillSeries"), run: () => { closeCellMenu(); swbFillSeriesSelection(); } },
    // jeden wiersz (także sama komórka) = kopia z wiersza wyżej, jak Ctrl+D w Excelu — tak dociąga się
    // formułę do komórki, która jej nie dostała (dawniej pozycja była tylko przy zaznaczeniu wielu wierszy)
    rect.rowCount > 1 ? { id: "fill-down", label: t("cellMenuFillDown"), run: () => { closeCellMenu(); swbFillCopy("down"); } }
      : rect.rowStart > 0 ? { id: "fill-down", label: t("cellMenuFillFromAbove"), run: () => { closeCellMenu(); swbFillCopy("down"); } } : null,
    rect.colCount > 1 ? { id: "fill-right", label: t("cellMenuFillRight"), run: () => { closeCellMenu(); swbFillCopy("right"); } } : null,
  ];
}

// Kolejność jak w menu Excela: najpierw schowek (Wytnij, Kopiuj, Wklej…), potem czyszczenie
// i wypełnianie, a filtrowanie i reszta niżej (zgłoszenie 2026-10-31: „jak w Excelu — rozciągasz
// zaznaczenie, a potem prawy klik / przytrzymanie: kopiuj, wklej…”).
function cellMenuItems(target) {
  const paste = cellMenuPasteItem(target);
  const pasteValues = paste ? cellMenuPasteValuesItem(target) : null;
  // „Pokaż/Ukryj wiersze z tą wartością” filtruje REKORDY tabeli — komórka nad nagłówkiem
  // (tytuł, KPI) nie jest rekordem, więc tam tych pozycji nie ma.
  const preOnly = target.multi
    ? [...target.rect.rowKeys].every((k) => k.startsWith("pre:"))
    : !!target.row?.isPreRow;
  const filterItem = (item) => (preOnly ? null : item);
  const editable = !!workbook && currentDisplayModel?.mode === "wide" && (typeof swbIsEditMode !== "function" || swbIsEditMode());
  const cut = editable ? { id: "cut", label: t("cellMenuCut"), run: () => { closeCellMenu(); cutSelectionToClipboard(); } } : null;
  // przeniesienie przeciągnięciem (move-cells.js) — odpowiednik „przytrzymaj i przeciągnij” z Excela
  const move = editable && typeof swbMoveCells !== "undefined"
    ? { id: "move", label: t("cellMenuMove"), run: () => { closeCellMenu({ restoreFocus: false }); swbMoveCells.start(); } } : null;
  if (target.multi) {
    return [
      cut,
      move,
      { id: "copy", label: t("cellMenuMultiCopy"), run: () => { closeCellMenu(); copySelectionToClipboard(); } },
      paste,
      pasteValues,
      ...(typeof swbRowOpsUi !== "undefined" ? swbRowOpsUi.cellMenuItems() : []), // wstaw/usuń wiersz (jak Excel)
      cellMenuClearItem(),
      ...cellMenuFillItems(target),
      filterItem({ id: "show", label: t("cellMenuMultiShow"), run: () => applyCellFilter(false) }),
      filterItem({ id: "hide", label: t("cellMenuMultiHide"), run: () => applyCellFilter(true) }),
    ].filter(Boolean);
  }
  const empty = !String(target.value ?? "").trim();
  // Palec: „Edytuj” na górze — podwójne stuknięcie bywa nieodkrywalne (Excel ma tu też
  // pasek formuły; u nas jest, ale schowany przy zwiniętym nagłówku).
  const coarse = typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches;
  const editItem = editable && coarse && target.td
    ? { id: "edit", label: t("cellMenuEdit"), run: () => {
      closeCellMenu({ restoreFocus: false });
      const td = findCellElement({ rowKey: getRowSelectionKey(target.row), colIndex0: target.col }) || target.td;
      if (td && typeof openCellEditor === "function") openCellEditor(td);
    } }
    : null;
  return [
    editItem,
    cut,
    move,
    { id: "copy", label: t("cellMenuCopy"), run: () => { closeCellMenu(); copySelectionToClipboard(); } },
    paste,
    pasteValues,
    ...(typeof swbRowOpsUi !== "undefined" ? swbRowOpsUi.cellMenuItems() : []), // wstaw/usuń wiersz (jak Excel)
    cellMenuClearItem(),
    filterItem({ id: "show", label: t(empty ? "cellMenuShowEmpty" : "cellMenuShowOnly"), run: () => applyCellFilter(false) }),
    filterItem({ id: "hide", label: t(empty ? "cellMenuHideEmpty" : "cellMenuHide"), run: () => applyCellFilter(true) }),
    cellMenuExplainItem(target),
    ...(typeof swbNoteMenuItems === "function" ? swbNoteMenuItems(target) : []),
  ].filter(Boolean);
}

function openCellMenu(td, point, { viaKeyboard = false } = {}) {
  if (!cellMenuEl || !td || !currentDisplayModel) return false;
  const tr = td.parentElement;
  const rowKey = tr?.dataset.rowKey || "";
  const colIndex0 = parseInt(td.dataset.colIndex || "", 10);
  if (!rowKey || !Number.isFinite(colIndex0)) return false;
  const row = getRowByKey(rowKey); // także wiersz nad nagłówkiem („pre:N”)
  if (!row) return false;
  hideCellTooltip();

  const head = document.createElement("div");
  head.className = "cell-menu-head";
  const h = document.createElement("span");
  h.className = "cell-menu-col";
  const v = document.createElement("span");
  v.className = "cell-menu-val";

  // Klik W OBRĘBIE zaznaczenia wielu komórek: zaznaczenie zostaje, menu działa na całość.
  const selRect = cellMenuSelectionRect(td);
  if (selRect) {
    const { headers, combos } = collectSelectionCombos(selRect);
    cellMenuTarget = { multi: true, rect: selRect, headers, combos, td };
    h.textContent = afShort(headers.map((x) => x.header || "—").join(", "), 34);
    v.textContent = t("cellMenuMultiHead", { cells: selRect.rowCount * selRect.colCount, distinct: combos.length });
  } else {
    // Komórka pod menu staje się aktywną (Kopiuj kopiuje właśnie ją, widać, o co chodzi).
    setSelectionKind("cell", { repaint: false });
    setFocusedCell(rowKey, colIndex0, { scroll: false });
    // nad nagłówkiem nazwa kolumny nic nie mówi — adres komórki (jak w polu nazwy)
    const header = row.isPreRow ? XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + colIndex0 }) : currentDisplayModel.headers[colIndex0];
    const value = String(getDisplayValue(row, colIndex0) ?? "");
    cellMenuTarget = { header, value, td, row, col: colIndex0 };
    h.textContent = afShort(header || "—", 28);
    v.textContent = value.trim() ? `„${afShort(value, 34)}”` : t("cellMenuEmptyValue");
  }
  cellMenuReturnFocus = viaKeyboard ? td : null;
  head.append(h, v);

  const restoreSelection = swbKeepSelection(() => closeCellMenu());
  const frag = document.createDocumentFragment();
  frag.appendChild(head);
  cellMenuItems(cellMenuTarget).forEach((item, i) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `cell-menu-item cmi-${item.id}`;
    btn.setAttribute("role", "menuitem");
    btn.tabIndex = i === 0 ? 0 : -1;
    btn.textContent = item.label;
    btn.addEventListener("click", () => { if (restoreSelection()) item.run(); else closeCellMenu({ restoreFocus: false }); });
    frag.appendChild(btn);
  });
  cellMenuEl.replaceChildren(frag);
  cellMenuEl.setAttribute("aria-label", t(cellMenuTarget.multi ? "cellMenuMultiAria" : "cellMenuAria"));
  cellMenuEl.classList.remove("hidden");

  // Pozycja: przy punkcie kliknięcia/palca, a z klawiatury pod komórką; zawsze w oknie.
  const rect = td.getBoundingClientRect();
  const vv = window.visualViewport;
  const vw = vv ? vv.width : window.innerWidth;
  const vh = vv ? vv.height : window.innerHeight;
  let x = point ? point.x : rect.left;
  cellMenuEl.style.maxHeight = "";
  const mw = cellMenuEl.offsetWidth;
  let mh = cellMenuEl.offsetHeight;
  if (x + mw > vw - 8) x = Math.max(8, vw - mw - 8);
  // pod punktem/komórką, a gdy brak miejsca — nad nią; gdy nie mieści się nigdzie, po stronie z większą
  // ilością miejsca i przewija się. Nigdy NA komórce: drugie stuknięcie dwutapu ma trafić w komórkę.
  const below = vh - (point ? point.y : rect.bottom) - 12;
  const above = (point ? point.y : rect.top) - 12;
  const up = mh > below && (mh <= above || above > below);
  if (mh > (up ? above : below)) { mh = Math.max(120, up ? above : below); cellMenuEl.style.maxHeight = `${Math.round(mh)}px`; }
  let y = up ? (point ? point.y : rect.top) - mh - 4 : (point ? point.y : rect.bottom) + 4;
  y = Math.max(8, y);
  // rect/clientX liczą się od WIDOCZNEGO obszaru, a position:fixed (iOS) od layout viewportu —
  // przy klawiaturze albo po pinch-zoomie menu lądowało obok komórki (jak cell-suggest w ui-controls.js)
  cellMenuEl.style.left = `${Math.round(x + (vv ? vv.offsetLeft : 0))}px`;
  cellMenuEl.style.top = `${Math.round(y + (vv ? vv.offsetTop : 0))}px`;

  if (viaKeyboard) /** @type {HTMLElement | null} */ (cellMenuEl.querySelector(".cell-menu-item"))?.focus();
  return true;
}

function closeCellMenu({ restoreFocus = true } = {}) {
  if (!cellMenuEl || cellMenuEl.classList.contains("hidden")) return;
  swbMenuGuard = null;
  cellMenuEl.classList.add("hidden");
  cellMenuEl.replaceChildren();
  const back = cellMenuReturnFocus;
  cellMenuTarget = null;
  cellMenuReturnFocus = null;
  if (restoreFocus && back && document.contains(back)) back.focus({ preventScroll: true });
}

function cellMenuTd(target) {
  const td = target?.closest?.("td[data-col-index]");
  if (!td || td.classList.contains("row-head")) return null;
  if (td.querySelector("input.cell-editor")) return null; // w edycji zostaje natywne menu pola
  if (tbodyEl && tbodyEl.contains(td)) return td;
  // wiersz nad nagłówkiem — te same działania, co komórka danych (bez filtrów, patrz niżej)
  return td.classList.contains("pre-cell") && td.parentElement?.dataset.rowKey ? td : null;
}

if (cellMenuEl && tbodyEl) {
  // Mysz: prawy klik. (Android przy przytrzymaniu też wysyła contextmenu.)
  tableEl.addEventListener("contextmenu", (e) => {
    const td = cellMenuTd(swbTouchEl(e));
    if (!td || !workbook) return;
    e.preventDefault();
    openCellMenu(td, { x: e.clientX, y: e.clientY });
    suppressCellClickUntil = Date.now() + 500;
  });

  // Palec: przytrzymanie ~0,5 s bez ruchu. Listenery passive — nigdy nie blokują
  // przewijania; ruch > 10 px = to przewijanie, nie przytrzymanie.
  let lpTimer = 0;
  let lpX = 0;
  let lpY = 0;
  const lpCancel = () => { if (lpTimer) { clearTimeout(lpTimer); lpTimer = 0; } };
  tableEl.addEventListener("touchstart", (e) => {
    lpCancel();
    if (e.touches.length !== 1 || !workbook) return;
    const td = cellMenuTd(swbTouchEl(e));
    if (!td) return;
    const touch = e.touches[0];
    lpX = touch.clientX;
    lpY = touch.clientY;
    lpTimer = setTimeout(() => {
      lpTimer = 0;
      if (openCellMenu(td, { x: lpX, y: lpY })) {
        suppressCellClickUntil = Date.now() + 800;
        swbMenuOpenedByLongPress();
        if (navigator.vibrate) { try { navigator.vibrate(10); } catch { /* bez haptyki */ } }
      }
    }, 520);
  }, { passive: true });
  tableEl.addEventListener("touchmove", (e) => {
    if (!lpTimer) return;
    const touch = e.touches[0];
    if (!touch || Math.abs(touch.clientX - lpX) > 10 || Math.abs(touch.clientY - lpY) > 10) lpCancel();
  }, { passive: true });
  tableEl.addEventListener("touchend", lpCancel, { passive: true });
  tableEl.addEventListener("touchcancel", lpCancel, { passive: true });

  // Klik, który kończy przytrzymanie, nie może trafić do siatki (drugi tap = edytor).
  window.addEventListener("click", (e) => {
    if (swallowLongPressMenuClick && cellMenuEl.contains(/** @type {Node} */ (e.target))) {
      swallowLongPressMenuClick = false;
      e.stopPropagation();
      e.preventDefault();
      return;
    }
    if (Date.now() > suppressCellClickUntil) return;
    if (cellMenuEl.contains(/** @type {Node} */ (e.target))) return;
    if (tableEl.contains(/** @type {Node} */ (e.target))) { e.stopPropagation(); e.preventDefault(); }
  }, true);

  // Klawiatura: klawisz menu albo Shift+F10 na komórce siatki.
  tableEl.addEventListener("keydown", (e) => {
    if (!(e.key === "ContextMenu" || (e.key === "F10" && e.shiftKey))) return;
    const td = cellMenuTd(e.target) || cellMenuTd(document.activeElement)
      || (focusedCellState ? findCellElement(focusedCellState) : null);
    if (!td) return;
    e.preventDefault();
    e.stopPropagation();
    openCellMenu(td, null, { viaKeyboard: true });
  });

  cellMenuEl.addEventListener("keydown", (e) => {
    const items = /** @type {HTMLElement[]} */ (Array.from(cellMenuEl.querySelectorAll(".cell-menu-item")));
    const i = items.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeCellMenu(); return; }
    if (e.key === "Tab") { e.preventDefault(); closeCellMenu(); return; }
    let next = null;
    if (e.key === "ArrowDown") next = (i + 1) % items.length;
    if (e.key === "ArrowUp") next = (i - 1 + items.length) % items.length;
    if (e.key === "Home") next = 0;
    if (e.key === "End") next = items.length - 1;
    if (next === null) return;
    e.preventDefault();
    e.stopPropagation();
    items.forEach((b, k) => { b.tabIndex = k === next ? 0 : -1; });
    items[next].focus();
  });

  document.addEventListener("pointerdown", (e) => {
    if (!cellMenuEl.classList.contains("hidden") && !cellMenuEl.contains(/** @type {Node} */ (e.target))) closeCellMenu({ restoreFocus: false });
  }, true);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !cellMenuEl.classList.contains("hidden")) { e.stopPropagation(); closeCellMenu(); }
  }, true);
  if (tableWrapEl) tableWrapEl.addEventListener("scroll", () => closeCellMenu({ restoreFocus: false }), { passive: true });
  window.addEventListener("resize", () => closeCellMenu({ restoreFocus: false }));
}

// ── 3. Migawka widoku: „przy jakim filtrze to robiłem?" ─────────────────────────
// Tryb spisywania bierze wiersze z BIEŻĄCEGO widoku (filtry, szukanie, sortowanie).
// Żeby po powrocie — albo w nowej wersji pliku — dało się stwierdzić, że widok jest
// inny, i jednym ruchem przywrócić tamten, zapisujemy stan kontrolek w postaci
// niezależnej od DOM i od numerów kolumn (wszędzie NAZWY nagłówków).
//
// Liczy się tylko to, co faktycznie zawęża listę wierszy: przy trybach „wyróżnij"
// (bez filtrowania) widać wszystkie wiersze, więc filtr = brak. Sortowanie zapisujemy
// zawsze, bo zmienia kolejność kart, a ta ma się zgadzać z kartką.

// Kolumny, do których odwołuje się zapytanie („Status:=W toku”). Rozpoznajemy je TAK
// SAMO jak parser (resolveScopedTerm): prefiks jest kolumną tylko, gdy równa się nazwie
// nagłówka. Zapisujemy je, bo przy braku kolumny parser po cichu szukałby tekstu
// „Status:=W toku” w całym wierszu — i filtr dawałby zero wierszy bez słowa wyjaśnienia.
function vsQueryColumns(query, opsEnabled, headers = currentHeaders) {
  if (!opsEnabled || !String(query || "").includes(":")) return [];
  const known = new Set(headers.map((h) => normalizeHeaderKey(h)).filter(Boolean));
  const out = new Set();
  String(query).split(/&&|\|\||[{}]/).forEach((raw) => {
    const q = raw.trim().replace(/^!\s*/, "");
    if (!q || (q.startsWith('"') && q.endsWith('"'))) return;
    let best = "";
    for (let k = q.indexOf(":"); k > 0; k = q.indexOf(":", k + 1)) {
      const key = normalizeHeaderKey(q.slice(0, k));
      if (known.has(key)) best = q.slice(0, k).trim();
    }
    if (best) out.add(best);
  });
  return Array.from(out).sort();
}

function vsTextPart(queryEl, modeEl, negateEl, emptyEl, opsEl, colSet) {
  const q = String(queryEl?.value || "").trim();
  const empty = emptyEl ? getNormalizedSelectValue(emptyEl) || "all" : "all";
  if (!q && empty === "all") return null;
  const ops = !!opsEl?.checked;
  return {
    q,
    mode: modeEl ? getNormalizedSelectValue(modeEl) || "contains" : "contains",
    neg: !!negateEl?.checked,
    empty,
    ops,
    cols: Array.from(colSet || []).sort(),
    qcols: vsQueryColumns(q, ops),
  };
}

function vsDatePart() {
  const mode = getNormalizedSelectValue(dateModeEl) || "between";
  const empty = getNormalizedSelectValue(dateEmptyModeEl) || "all";
  const from = dateFromEl.value.trim();
  const to = dateToEl.value.trim();
  const days = lastDaysEl.value.trim();
  const hasRange = mode === "last_n_days" || (from && mode !== "before") || (to && mode !== "after");
  if (!hasRange && empty === "all") return null;
  return { mode, from, to, days, empty, neg: !!dateNegateEl.checked, cols: Array.from(columnSelections.date).sort() };
}

// Filtr z kontrolek (bez pytania, czy został zatwierdzony) albo null.
function vsFilterPart() {
    const f = {};
    const f1 = vsTextPart(searchQueryEl, filterModeEl, filterNegateEl, filterEmptyModeEl, filterOperatorsEl, columnSelections.filter1);
    if (f1) f.f1 = f1;
    const f2 = vsTextPart(searchQuery2El, filterMode2El, filterNegate2El, filterEmptyMode2El, filterOperators2El, columnSelections.filter2);
    if (f2) f.f2 = f2;
    const d = vsDatePart();
    if (d) f.date = d;
    if (onlyNonEmptyEl.checked) f.onlyData = true;
    if (columnValueFilters.size) f.values = [...columnValueFilters].map(([col, c]) => ({ col, neg: c.neg, vals: [...c.vals.values()].sort() }));
    if (typeof smartActiveCount === "function" && smartActiveCount() > 0) {
      f.smart = {
        states: smartFilterState.states.slice().sort(),
        rowFlags: smartFilterState.rowFlags.slice().sort(),
        only: smartFilterState.only || "",
        minDays: Number.isFinite(smartFilterState.minDays) ? smartFilterState.minDays : null,
      };
    }
    if (validationState && validationState.showOnly) f.validation = true;
    if (typeof swbNotesOnly !== "undefined" && swbNotesOnly) f.notes = true;
    if (typeof swbChangedOnly !== "undefined" && swbChangedOnly) f.changed = swbChangedOnly;
    return Object.keys(f).length ? f : null;
}

// marking: także szukanie w trybie „zaznacz” / „podświetl”, które niczego nie ukrywa.
function captureViewState({ marking = false } = {}) {
  swbValuesFollowFormat();
  const snap = lastAppliedFilters;
  const filtering = !!(snap && snap.filtering);
  /** @type {any} */
  let filter = filtering || (marking && snap && snap.marking) ? vsFilterPart() : null;
  if (filter && !marking && snap.marking) filter = { values: filter.values }; // szukanie tylko wyróżnia, wiersze chowa sam filtr wartości
  normalizeSortState();
  const total = Array.isArray(baseRows) ? baseRows.length : 0;
  return {
    v: 1,
    filter,
    sort: multiSortState.map((r) => ({ col: r.col, dir: r.dir })),
    shown: filtering && snap ? snap.matched : total,
    total,
  };
}

// Porównanie: te same klucze w tej samej kolejności niezależnie od tego, skąd przyszedł
// obiekt (JSON z localStorage vs świeża migawka).
function vsCanonText(p) {
  return p ? [p.q, p.mode, !!p.neg, p.empty, !!p.ops, (p.cols || []).slice().sort()] : null;
}
function viewFilterKey(vs) {
  const f = vs && vs.filter;
  if (!f) return "null";
  const d = f.date;
  return JSON.stringify([
    vsCanonText(f.f1),
    vsCanonText(f.f2),
    d ? [d.mode, d.from, d.to, d.mode === "last_n_days" ? d.days : "", d.empty, !!d.neg, (d.cols || []).slice().sort()] : null,
    !!f.onlyData,
    f.smart ? [f.smart.states, f.smart.rowFlags, f.smart.only, f.smart.minDays] : null,
    !!f.validation,
    ...(f.values || []).map((v) => [v.col, !!v.neg, ...v.vals]).sort((a, b) => (a[0] < b[0] ? -1 : 1)),
  ]);
}
function viewSortKey(vs) {
  return JSON.stringify((vs && Array.isArray(vs.sort) ? vs.sort : []).map((r) => [r.col, r.dir === "desc" ? "desc" : "asc"]));
}
function viewStatesDiffer(a, b) {
  return { filter: viewFilterKey(a) !== viewFilterKey(b), sort: viewSortKey(a) !== viewSortKey(b) };
}

// ── Opis po ludzku (baner w spisywaniu, panel „Postęp") ──

function vsOptionText(select, value) {
  const opt = select && Array.from(select.options || []).find((o) => o.value === value);
  return opt ? String(opt.textContent || "").trim() : value;
}

function vsDescribeText(p, modeEl, emptyEl) {
  const bits = [];
  if (p.neg) bits.push(t("activeFiltersNot"));
  if (p.q) bits.push(afPrettyQuery(p.q) || `„${afShort(p.q)}”`);
  if (p.q && p.mode && p.mode !== "contains") bits.push(`(${vsOptionText(modeEl, p.mode)})`);
  if (p.empty && p.empty !== "all") bits.push(`(${vsOptionText(emptyEl, p.empty)})`);
  if (p.cols && p.cols.length) bits.push(t("vsInCols", { cols: afShort(p.cols.join(", "), 40) }));
  return bits.join(" ");
}

function describeViewFilter(vs) {
  const f = vs && vs.filter;
  if (!f) return [];
  const out = [];
  if (f.f1) out.push(vsDescribeText(f.f1, filterModeEl, filterEmptyModeEl));
  if (f.f2) out.push(`${t("activeFiltersFilter2")}: ${vsDescribeText(f.f2, filterMode2El, filterEmptyMode2El)}`);
  if (f.date) {
    const d = f.date;
    const bits = [];
    if (d.neg) bits.push(t("activeFiltersNot"));
    if (d.mode === "last_n_days") bits.push(t("activeFiltersLastDays", { n: Math.max(1, parseInt(d.days || "30", 10)) }));
    else {
      if (d.from && d.mode !== "before") bits.push(t("activeFiltersFrom", { d: d.from }));
      if (d.to && d.mode !== "after") bits.push(t("activeFiltersTo", { d: d.to }));
    }
    if (d.empty && d.empty !== "all") bits.push(`(${vsOptionText(dateEmptyModeEl, d.empty)})`);
    out.push(`${t("activeFiltersDates")}: ${bits.join(" ")}`);
  }
  (f.values || []).forEach((v) => out.push(swbValueFilterText(v.col, v.neg, v.vals)));
  if (f.onlyData) out.push(t("activeFiltersOnlyData"));
  if (f.smart) {
    const chips = typeof SMART_CHIPS !== "undefined" ? SMART_CHIPS : [];
    const label = (key) => {
      const chip = chips.find((c) => c.key === key);
      return chip ? t(chip.label) : key;
    };
    const names = [...f.smart.states, ...f.smart.rowFlags, ...(f.smart.only ? [f.smart.only] : [])].map(label);
    if (Number.isFinite(f.smart.minDays)) names.push(t("vsSmartDays", { n: f.smart.minDays }));
    out.push(`${t("vsSmart")}: ${names.join(", ")}`);
  }
  if (f.validation) out.push(t("activeFiltersValidation"));
  return out;
}

function describeViewSort(vs) {
  const sort = vs && Array.isArray(vs.sort) ? vs.sort : [];
  if (!sort.length) return "";
  return sort.map((r) => `${r.col} ${r.dir === "desc" ? "↓" : "↑"}`).join(", ");
}

// Jedno zdanie: „Status = W toku · sortowanie: Data ↑” albo „bez filtra”.
function describeViewState(vs, { withSort = true } = {}) {
  const parts = describeViewFilter(vs);
  const text = parts.length ? parts.join(" · ") : t("vsNoFilter");
  const sort = withSort ? describeViewSort(vs) : "";
  return sort ? `${text} · ${t("vsSortLabel", { sort })}` : text;
}

// ── Przywracanie ──
// Najpierw sprawdzamy WSZYSTKO, dopiero potem ruszamy kontrolki. Brak którejkolwiek
// kolumny = nie przywracamy nic: pół filtra jest gorsze niż żaden, bo daje inną
// listę wierszy, która WYGLĄDA na tamtą (np. filtr bez kolumn = szukanie po wszystkich).
function viewStateProblems(vs) {
  const problems = [];
  const have = new Set(currentHeaders.map((h) => normalizeHeaderKey(h)));
  const missing = new Set();
  const need = (name) => { if (name && !have.has(normalizeHeaderKey(name))) missing.add(name); };
  const f = vs && vs.filter;
  if (f) {
    [f.f1, f.f2].forEach((p) => {
      if (!p) return;
      (p.cols || []).forEach(need);
      (p.qcols || []).forEach(need);
    });
    if (f.date) (f.date.cols || []).forEach(need);
    (f.values || []).forEach((v) => need(v.col));
    if (f.smart && !(typeof getSmartModel === "function" && getSmartModel())) problems.push(t("vsProblemSmart"));
    if (f.validation && !(validationState && validationState.colIdx >= 0)) problems.push(t("vsProblemValidation"));
  }
  (vs && Array.isArray(vs.sort) ? vs.sort : []).forEach((r) => need(r.col));
  if (missing.size) problems.unshift(t("vsProblemColumns", { names: Array.from(missing).map((n) => `„${n}”`).join(", ") }));
  return problems;
}

function vsSetText(p, queryEl, modeEl, negateEl, emptyEl, opsEl, colSet) {
  queryEl.value = p ? p.q || "" : "";
  if (modeEl) modeEl.value = p ? p.mode || "contains" : "contains";
  if (negateEl) negateEl.checked = !!(p && p.neg);
  if (emptyEl) emptyEl.value = p ? p.empty || "all" : "all";
  if (opsEl && p) opsEl.checked = !!p.ops; // bez filtra zostaje to, co ustawił resetFilterInputs (zapamiętany wybór)
  colSet.clear();
  // Nazwy z zapisu mapujemy na DOKŁADNĄ pisownię nagłówków tego pliku (resolveIndexes
  // porównuje dosłownie, a sprawdzenie brakujących kolumn szło bez wielkości liter).
  const byKey = new Map(currentHeaders.map((h) => [normalizeHeaderKey(h), h]));
  (p ? p.cols || [] : []).forEach((name) => {
    const h = byKey.get(normalizeHeaderKey(name));
    if (h !== undefined) colSet.add(h);
  });
}

// { ok: true, shown } albo { ok: false, problems } — w tym drugim przypadku NIC nie zmieniono.
// order: numery wierszy w kolejności, w jakiej mają stać (posortowany widok); render: false = rysuje wywołujący.
function applyViewState(vs, { order = null, render = true } = {}) {
  const problems = viewStateProblems(vs);
  if (problems.length) return { ok: false, problems };
  const f = (vs && vs.filter) || null;
  resetFilterInputs();
  vsSetText(f && f.f1, searchQueryEl, filterModeEl, filterNegateEl, filterEmptyModeEl, filterOperatorsEl, columnSelections.filter1);
  vsSetText(f && f.f2, searchQuery2El, filterMode2El, filterNegate2El, filterEmptyMode2El, filterOperators2El, columnSelections.filter2);
  if (f && f.date) {
    const d = f.date;
    dateModeEl.value = d.mode || "between";
    dateFromEl.value = d.from || "";
    dateToEl.value = d.to || "";
    lastDaysEl.value = d.days || "";
    dateEmptyModeEl.value = d.empty || "all";
    dateNegateEl.checked = !!d.neg;
    const byKey = new Map(currentHeaders.map((h) => [normalizeHeaderKey(h), h]));
    (d.cols || []).forEach((name) => {
      const h = byKey.get(normalizeHeaderKey(name));
      if (h !== undefined) columnSelections.date.add(h);
    });
  }
  (f && f.values || []).forEach((v) => {
    const name = currentHeaders.find((h) => normalizeHeaderKey(h) === normalizeHeaderKey(v.col));
    columnValueFilters.set(name, { neg: !!v.neg, vals: new Map(v.vals.map((x) => [swbValueKey(x), x])) });
  });
  onlyNonEmptyEl.checked = !!(f && f.onlyData);
  if (f && f.smart) {
    smartFilterState = {
      states: (f.smart.states || []).slice(),
      rowFlags: (f.smart.rowFlags || []).slice(),
      only: f.smart.only || "",
      minDays: Number.isFinite(f.smart.minDays) ? f.smart.minDays : null,
    };
  }
  if (typeof swbSetNotesOnly === "function") swbSetNotesOnly(!!(f && f.notes), { rerun: false });
  if (typeof swbSetChangedOnly === "function") swbSetChangedOnly((f && f.changed) || "", { rerun: false });
  if (f && f.validation) {
    validationState.showOnly = true;
    const cb = /** @type {HTMLInputElement | null} */ (document.getElementById("validationShowOnly"));
    if (cb) cb.checked = true;
  }
  const byKey = new Map(currentHeaders.map((h) => [normalizeHeaderKey(h), h]));
  multiSortState = (vs && Array.isArray(vs.sort) ? vs.sort : [])
    .map((r) => ({ col: byKey.get(normalizeHeaderKey(r.col)), dir: r.dir === "desc" ? "desc" : "asc" }))
    .filter((r) => r.col !== undefined);
  normalizeSortState();

  if (typeof setSecondFilterVisible === "function") setSecondFilterVisible(!!(f && f.f2));
  syncQuickSearchInputs();
  syncQuickSearchModeControls();
  syncQuickSearchOperatorsControls();
  updateColumnSummary();
  updateDateChipsActive();
  filtersCommitted = !!f;
  if (vs && vs.look) {
    const { action, cells, cellsDate } = vs.look;
    quickSearchHighlightMode = action === "highlight";
    quickSearchCellsMode = action === "cells";
    quickSearchFilterCellsMode = action === "filter-cells";
    [quickSearchActionEl, quickSearchPopupActionEl].forEach((el) => { if (el) el.value = action; });
    if (highlightMatchCellsEl) highlightMatchCellsEl.checked = cells;
    if (highlightMatchCellsDateEl) highlightMatchCellsDateEl.checked = cellsDate;
  }
  applyFilters();
  sortRows();
  if (order && multiSortState.length) {
    swbRowOrderHold = { src: viewRows, sig: JSON.stringify(multiSortState), pos: new Map(order.map((r, i) => [r, i])) };
  }
  if (typeof updateSortControls === "function") updateSortControls();
  if (typeof renderSmartFilterUi === "function") renderSmartFilterUi();
  // Synchronicznie: wywołujący (spisywanie) od razu czyta nowy model widoku.
  if (render) scheduleViewRefresh({ table: true, analyses: true, filterBadge: true, immediate: true });
  return { ok: true, shown: viewRows.length };
}

// ── Widok po operacji, która wczytuje plik od nowa ──────────────────────────────
// Wstawianie i usuwanie wierszy / kolumn, „Formatuj jako tabelę” oraz ich Cofnij i Ponów (sheet-ops-ui.js):
// szukanie, filtry i sortowanie zostają, a warunki idą za SWOJĄ kolumną, także gdy zmieniła nazwę (kolumna bez
// nazwy nazywa się literą, powtórzona ma numer).

// Wiersze pokazywane mimo filtra: wstawione przed chwilą (puste, więc do niczego nie pasują). Jak w Excelu
// znikają dopiero przy następnym filtrowaniu.
/** @type {{ wb: any, sheet: string, key: string, rows: Set<number> } | null} */
let swbPinnedRows = null;
function swbPinnedNow() {
  const p = swbPinnedRows;
  return p && p.wb === workbook && p.sheet === currentSheetName && p.key === JSON.stringify(vsFilterPart()) ? p.rows : null;
}

/** Zmiana układu arkusza; `at` od 1, w kolejności wykonania. @typedef {{ axis: "row"|"col", kind: "ins"|"del", at: number, count: number }} SwbShift */

/** Nowe miejsce wiersza / kolumny (od 0) po operacjach; -1 = usunięte. */
function swbShiftIndex(/** @type {number} */ i, /** @type {"row"|"col"} */ axis, /** @type {SwbShift[]} */ ops) {
  for (const o of ops) {
    if (o.axis !== axis || i < o.at - 1) continue;
    if (o.kind === "ins") i += o.count;
    else if (i < o.at - 1 + o.count) return -1;
    else i -= o.count;
  }
  return i;
}
/** @returns {SwbShift[]} */
function swbShiftInverse(/** @type {SwbShift[]} */ ops) {
  return ops.map((o) => /** @type {SwbShift} */ ({ ...o, kind: o.kind === "ins" ? "del" : "ins" })).reverse();
}

function swbGrabView() {
  const pinned = swbPinnedNow();
  const wide = currentDisplayModel && currentDisplayModel.mode === "wide";
  return {
    vs: {
      ...captureViewState({ marking: true }),
      look: { action: quickSearchActionEl ? quickSearchActionEl.value : "filter", cells: !!highlightMatchCellsEl?.checked, cellsDate: !!highlightMatchCellsDateEl?.checked },
    },
    heads: currentHeaders.slice(0, swbRealHeaderCount()),
    startCol: currentStartCol,
    headerRow: currentHeaderRow,
    order: wide && multiSortState.length ? currentDisplayModel.rows.map((r) => r.rowIndex0) : null,
    pinned: pinned ? [...pinned] : [],
    validation: validationState.showOnly ? { ...validationState } : null,
  };
}
function swbViewSame(a, b) {
  const key = (v) => JSON.stringify([v.vs.filter, v.vs.sort, v.vs.look]);
  return !!a && !!b && key(a) === key(b);
}

// Zapytanie bez warunków na usunięte kolumny. Tylko proste „a && b”; przy „lub” i odwróceniu wycięcie
// jednej części zmieniłoby sens reszty, więc znika całe.
function vsDropConditions(p, uses) {
  if (p.neg || /\|\|(?![^{]*\})/.test(p.q)) return "";
  return p.q.split(/&&(?![^{]*\})/).map((x) => x.trim()).filter((x) => x && !uses(x)).join(" && ");
}

// Odtworzenie widoku `v` (swbGrabView sprzed operacji) w świeżo wczytanym arkuszu, przed rysowaniem.
// anchor: wiersz (od 0, sprzed operacji), przy którym stoją wstawione. Zwraca nazwy kolumn, których
// filtr albo sortowanie zniknęły razem z nimi.
function swbRestoreView(v, /** @type {SwbShift[]} */ ops = [], /** @type {{ row: number, after: boolean } | null} */ anchor = null) {
  const real = swbRealHeaderCount();
  const colOf = (i) => {
    const abs = swbShiftIndex(v.startCol + i, "col", ops);
    const c = abs < 0 ? -1 : abs - currentStartCol;
    return c >= 0 && c < real ? c : -1;
  };
  const to = new Map(); // stara nazwa → nowa albo null
  v.heads.forEach((name, i) => { const c = colOf(i); to.set(name, c < 0 ? null : currentHeaders[c]); });
  const byKey = new Map(v.heads.map((h) => [normalizeHeaderKey(h), h]));
  const renames = [...to].filter(([a, b]) => b != null && a !== b);
  const lost = new Set();
  const nameOf = (n) => {
    const old = to.has(n) ? n : byKey.get(normalizeHeaderKey(n));
    if (old === undefined) return n; // kolumna wyliczana — stoi za arkuszem, nazwa bez zmian
    if (to.get(old) == null) lost.add(old);
    return to.get(old);
  };
  const cols = (list) => list.map(nameOf).filter((n) => n != null);
  const isGone = (n) => nameOf(n) == null;
  const text = (p) => {
    if (!p) return undefined;
    const kept = cols(p.cols);
    if (p.cols.length && !kept.length) return undefined;
    const uses = (part) => vsQueryColumns(part, p.ops, v.heads).some(isGone);
    const q = uses(p.q) ? vsDropConditions(p, uses) : p.q;
    if (!q && p.empty === "all") return undefined;
    return { ...p, q: swbRenameInQuery(q, p.ops ? renames : []), cols: kept, qcols: [] };
  };

  const f = v.vs.filter ? { ...v.vs.filter } : null;
  if (f) {
    f.f1 = text(f.f1);
    f.f2 = text(f.f2);
    if (f.date) {
      const kept = cols(f.date.cols);
      f.date = f.date.cols.length && !kept.length ? undefined : { ...f.date, cols: kept };
    }
    if (f.values) {
      const kept = f.values.map((v) => ({ ...v, col: nameOf(v.col) })).filter((v) => v.col != null);
      f.values = kept.length ? kept : undefined;
    }
    if (f.smart && !getSmartModel()) { delete f.smart; toast(t("vsProblemSmart"), "warning"); }
    if (f.validation) {
      const c = colOf(v.validation.colIdx);
      if (c < 0) { lost.add(v.heads[v.validation.colIdx]); delete f.validation; }
      else {
        validationState = { ...v.validation, colIdx: c, dictIdx: (v.validation.dictIdx ?? -1) >= 0 ? colOf(v.validation.dictIdx) : -1 };
        if (validationColumnEl) validationColumnEl.value = String(c);
        if (validationShowOnlyWrapEl) validationShowOnlyWrapEl.classList.remove("hidden");
      }
    }
  }
  const filter = f && Object.values(f).some(Boolean) ? f : null;
  const sort = v.vs.sort.map((r) => ({ col: nameOf(r.col), dir: r.dir })).filter((r) => r.col != null);

  // nowe wiersze: numery po wszystkich operacjach
  let fresh = [];
  ops.forEach((o) => {
    if (o.axis !== "row") return;
    fresh = fresh.map((r) => swbShiftIndex(r, "row", [o])).filter((r) => r >= 0);
    if (o.kind === "ins") for (let k = 0; k < o.count; k++) fresh.push(o.at - 1 + k);
  });
  const rowOf = (r) => swbShiftIndex(r, "row", ops);
  let order = v.order && sort.length === v.vs.sort.length ? v.order.map(rowOf).filter((r) => r >= 0) : null;
  if (order && fresh.length) {
    const at = anchor ? order.indexOf(rowOf(anchor.row)) : -1;
    if (at >= 0) order.splice(at + (anchor.after ? 1 : 0), 0, ...fresh);
    else order = null; // nie wiadomo, gdzie je postawić — zwykłe sortowanie
  }
  if (!filter && !sort.length) return [...lost];
  const res = applyViewState({ ...v.vs, filter, sort }, { order, render: false });
  if (!res.ok) { toast(res.problems.join(" "), "warning"); return [...lost]; }
  const pinned = [...v.pinned.map(rowOf).filter((r) => r >= 0), ...fresh];
  if (filter && pinned.length) {
    swbPinnedRows = { wb: workbook, sheet: currentSheetName, key: JSON.stringify(vsFilterPart()), rows: new Set(pinned) };
    applyViewState({ ...v.vs, filter, sort }, { order, render: false });
  }
  flipNextRender = false; // świeżo wczytana tabela: bez animacji przestawiania
  updateFilterBadge();
  return [...lost];
}

// ── Właściciel widoku: szukanie, filtry i sortowanie należą do ARKUSZA (jak w Excelu) ──────────
// Kontrolki są jedne na całą aplikację, więc każde wczytanie arkusza (loadBtn) idzie przez load(): najpierw
// czyste kontrolki, potem widok TEGO arkusza. Przełączenie zakładki, operacja na pliku i Cofnij różnią się
// tylko tym, co przedtem wpiszą przez set(). Nowe miejsce, które filtruje, nie musi o tym nic wiedzieć.
const swbViews = (() => {
  /** @type {Map<string, { view: any, ops: SwbShift[], anchor: { row: number, after: boolean } | null }>} */
  const kept = new Map();
  /** @type {{ wb: any, sheet: string } | null} czyj widok stoi teraz w kontrolkach */
  let shown = null;
  /** @type {string[]} kolumny, z którymi przy ostatnim wczytaniu zniknął filtr */
  let lost = [];
  const isShown = (/** @type {string} */ sheet) => !!shown && shown.wb === workbook && shown.sheet === sheet && currentSheetName === sheet;
  return {
    /** Odłóż widok arkusza, który jest na ekranie. */
    save() { if (shown && isShown(shown.sheet)) kept.set(shown.sheet, { view: swbGrabView(), ops: [], anchor: null }); },
    /** Widok arkusza: z ekranu albo odłożony; null = arkusz nie był jeszcze otwarty. */
    get(/** @type {string} */ sheet) { return isShown(sheet) ? swbGrabView() : (kept.get(sheet) || { view: null }).view; },
    set(/** @type {string} */ sheet, /** @type {any} */ view, /** @type {SwbShift[]} */ ops = [], /** @type {any} */ anchor = null) { kept.set(sheet, { view, ops, anchor }); },
    /** Arkusz właśnie wczytany (przed rysowaniem). */
    load(/** @type {string} */ sheet) {
      resetFilterInputs();
      const k = kept.get(sheet);
      kept.delete(sheet);
      for (const name of [...kept.keys()]) if (!workbook.Sheets[name]) kept.delete(name); // usunięty arkusz
      shown = { wb: workbook, sheet };
      lost = [];
      try { if (k) lost = swbRestoreView(k.view, k.ops, k.anchor); } catch (err) {
        resetFilterInputs(); // widok bez filtra zamiast pół filtra
        viewRows = baseRows.slice();
        log(`Widok arkusza nie wrócił: ${(err && err.message) || err}`, "error");
      }
    },
    rename(/** @type {string} */ from, /** @type {string} */ to) { const k = kept.get(from); if (k) { kept.delete(from); kept.set(to, k); } },
    clear() { kept.clear(); shown = null; },
    /** Odłożone widoki do oddania, gdy wczytanie pliku od nowa się nie uda (sheet-ops-ui.js); gone = ekran pokazuje już coś innego. */
    hold() {
      const copy = new Map(kept), was = shown;
      return (/** @type {boolean} */ gone) => { kept.clear(); copy.forEach((v, k) => kept.set(k, v)); shown = gone ? null : was; };
    },
    get lost() { return lost; },
    /** „kolumna „X” zniknęła, więc filtr też” albo "". */
    lostText() { return lost.length ? t("viewFilterGone", { names: lost.map((n) => `„${n}”`).join(", ") }) : ""; },
  };
})();
