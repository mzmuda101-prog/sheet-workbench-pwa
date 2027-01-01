// @ts-check
// Table models, layout calculations, and DOM rendering for the main grid.

function canUseLongView() {
  const group = getActiveRepeatingGroup();
  return !!(group && Array.isArray(group.blocks) && group.blocks.length >= 2);
}

function updateWideLongToggle() {
  if (!wideLongToggleEl) return;
  const available = canUseLongView();
  if (!available) {
    tableViewMode = "wide";
  }
  wideLongToggleEl.classList.toggle("hidden", !available);
  wideLongToggleEl.setAttribute("aria-hidden", available ? "false" : "true");
  wideLongToggleEl.setAttribute("aria-pressed", tableViewMode === "long" ? "true" : "false");
  wideLongToggleEl.textContent = tableViewMode === "long" ? t("classicView") : "Wide-to-Long";
  wideLongToggleEl.title = tableViewMode === "long"
    ? t("backToClassicTitle")
    : t("switchToLongTitle");
}

function buildWideDisplayModelFromRows(rows, options = {}) {
  const headers = Array.isArray(options.headers) ? options.headers.slice() : currentHeaders.slice();
  const startCol = Number.isFinite(options.startCol) ? options.startCol : currentStartCol;
  const headerRow = Number.isFinite(options.headerRow) ? options.headerRow : currentHeaderRow;
  return {
    mode: "wide",
    headers,
    rows: rows.slice(),
    guideLabels: headers.map((_, i) => XLSX.utils.encode_col(i + startCol)),
    headerRowLabel: String(headerRow),
    rowHeadFormatter: (row) => String((row?.rowIndex0 ?? 0) + 1),
    editable: true,
  };
}

function buildWideDisplayModel() {
  return buildWideDisplayModelFromRows(viewRows);
}

function buildLongViewModelFromRows(rows, group = getActiveRepeatingGroup(), options = {}) {
  if (!group || !Array.isArray(group.blocks) || !group.blocks.length) return buildWideDisplayModelFromRows(rows);

  const firstBlock = group.blocks[0];
  const prefixCount = Math.max(0, Number(group.prefixCount) || 0);
  const sourceHeaders = Array.isArray(options.headers) ? options.headers.slice() : currentHeaders.slice();
  const headerRow = Number.isFinite(options.headerRow) ? options.headerRow : currentHeaderRow;
  const prefixHeaders = sourceHeaders.slice(0, prefixCount);
  const repeatedHeaders = Array.isArray(group.longHeaders) && group.longHeaders.length
    ? group.longHeaders.slice()
    : firstBlock.headers.map((header) => parseRepeatedHeader(header)?.base || cleanSectionLabel(header) || header);
  const headers = [...prefixHeaders, t("longColBlockNum"), t("longColBlock"), ...repeatedHeaders];
  const nextRows = [];
  const smartFilterHonored = options.smartFilter !== false
    && typeof smartRecordAccepted === "function"
    && typeof getActiveRepeatingGroup === "function"
    && group === getActiveRepeatingGroup()
    && typeof smartFilterIsActive === "function"
    && smartFilterIsActive();

  rows.forEach((row) => {
    group.blocks.forEach((block, blockIndex) => {
      const valueIndexes = Array.isArray(block.valueIndexes) && block.valueIndexes.length
        ? block.valueIndexes
        : null;
      const blockValues = valueIndexes
        ? valueIndexes.map((idx) => idx >= 0 ? row.values[idx] : null)
        : row.values.slice(block.startIndex, block.endIndex + 1);
      const blockDisplay = valueIndexes
        ? valueIndexes.map((idx) => idx >= 0 ? getDisplayValue(row, idx) : "")
        : blockValues.map((_, idx) => getDisplayValue(row, block.startIndex + idx));
      const hasMeaningfulValue = blockDisplay.some((value) => String(value ?? "").trim() !== "");
      if (!hasMeaningfulValue) return;
      // Tryby auto: w widoku long pokazujemy TYLKO trafione cykle (to jest ten
      // „pokaż mi wyłącznie tam, gdzie zaczął i nie skończył"). Dotyczy wyłącznie
      // aktywnej grupy bloków — agregacja licząca na innym wierszu nagłówka zostaje bez zmian.
      if (smartFilterHonored && !smartRecordAccepted(row, blockIndex)) return;

      const prefixValues = row.values.slice(0, prefixCount);
      const prefixDisplay = prefixValues.map((_, idx) => getDisplayValue(row, idx));
      const values = [...prefixValues, blockIndex + 1, block.label, ...blockValues];
      const display = [...prefixDisplay, String(blockIndex + 1), block.label, ...blockDisplay];

      nextRows.push({
        values,
        rawValues: values.slice(),
        display,
        rowIndex0: row.rowIndex0,
        sourceRowIndex0: row.rowIndex0,
        sourceBlockIndex: blockIndex,
        sourceBlockLabel: block.label,
        isLongViewRow: true,
      });
    });
  });

  return {
    mode: "long",
    headers,
    rows: nextRows,
    guideLabels: headers.map((_, idx) => `${idx + 1}`),
    headerRowLabel: `${headerRow} -> long`,
    rowHeadFormatter: (row) => `${(row?.sourceRowIndex0 ?? row?.rowIndex0 ?? 0) + 1}.${(row?.sourceBlockIndex ?? 0) + 1}`,
    editable: false,
  };
}

function buildLongViewModel() {
  return buildLongViewModelFromRows(viewRows);
}

function getRowSelectionKey(row) {
  if (!row) return "";
  if (row.isPreRow) return `pre:${row.rowIndex0}`;
  if (row.isLongViewRow) {
    return `long:${row.sourceRowIndex0 ?? row.rowIndex0}:${row.sourceBlockIndex ?? 0}`;
  }
  return `wide:${row.rowIndex0 ?? ""}`;
}

// Ile wierszy faktycznie da się obejrzeć: nowy silnik (virt-rows.js) pokazuje wszystkie,
// stary render — do limitu z pola „Limit wierszy”.
function effectiveRowLimit() {
  if (typeof swbVirt !== "undefined" && swbVirt.isActive()) return Infinity;
  return Math.max(1, parseInt(maxRowsEl.value || "200", 10));
}

function buildFocusedRowStatusSuffix(model) {
  if (!focusedCellState || !model?.rows?.length) return "";
  const idx = model.rows.findIndex((row) => getRowSelectionKey(row) === focusedCellState.rowKey);
  if (idx < 0) return "";
  if (idx >= effectiveRowLimit()) return "";
  return t("statusFocusedRow", { pos: idx + 1 });
}

function updateTableStatus(model) {
  if (!model?.headers?.length) return;
  // puste wiersze robocze (klik w pusty wiersz pod danymi) to jeszcze nie wiersze — nie liczymy ich
  const rows = (Array.isArray(model.rows) ? model.rows : []).filter((r) => !(r && r.isDraftRow && Array.isArray(r.values) && r.values.every((v) => v == null || v === "")));
  if (!rows.length) return;
  const limit = effectiveRowLimit();
  const modeLabel = model.mode === "long" ? t("statusLongMode") : "";
  const focusedSuffix = buildFocusedRowStatusSuffix(model);
  const shown = Math.min(rows.length, limit);
  const parts = {
    rows: formatRowCount(rows.length),
    // „pokazano N” tylko gdy limit faktycznie coś ukrywa — inaczej to powtórzenie liczby
    limitNote: shown < rows.length ? t("statusRowsLimited", { shown: shown.toLocaleString(currentLang === "en" ? "en-US" : "pl-PL") }) : "",
    mode: modeLabel,
  };
  // puls tylko przy zmianie licznika, nie przy samym przejściu kursora do innego wiersza
  setStatus(t("statusTableRows", { ...parts, focused: focusedSuffix }), { pulseKey: t("statusTableRows", { ...parts, focused: "" }) });
}

// ── Wiersze nad nagłówkiem W MODELU ZAZNACZENIA ────────────────────────────────
// Tytuł, KPI, opis z pliku (wiersze 1…nagłówek−1, appendPreHeaderRows) to zwykłe komórki
// arkusza, ale dawniej miały WŁASNE, osobne zaznaczenie (klasa pre-active) — więc
// formatowanie, strzałki, Delete, pisanie, kopiuj/wklej, menu, zakresy i uchwyt ich nie
// widziały, a działał tylko dwuklik (zgłoszenie 2026-10-31). Teraz to wiersze z kluczem
// „pre:N” na początku LISTY ZAZNACZENIA: selection view = [...nad nagłówkiem, ...dane].
// Filtry, sortowanie, analizy i liczniki dalej widzą wyłącznie currentDisplayModel.rows —
// widok zaznaczenia dotyczy tylko tego, po czym chodzi kursor.
let _selViewCache = { model: null, rows: null, n: -1, pre: null, view: null };
function swbSelPreRows(model) {
  if (!model || model.mode !== "wide" || !Array.isArray(model.headers) || !theadEl || !theadEl.querySelector("tr.pre-row")) return [];
  return collectPreHeaderRows(model.headers.length);
}
function swbSelView(model = currentDisplayModel) {
  if (!model || !Array.isArray(model.rows)) return model;
  if (model.base) return model; // już jest widokiem
  const pre = swbSelPreRows(model);
  if (!pre.length) return model;
  const c = _selViewCache;
  if (c.model === model && c.rows === model.rows && c.n === model.rows.length && c.pre === pre) return c.view;
  const view = { ...model, rows: pre.concat(model.rows), base: model, preCount: pre.length };
  _selViewCache = { model, rows: model.rows, n: model.rows.length, pre, view };
  return view;
}
// Pozycja wiersza w widoku zaznaczenia (nowy silnik tabeli zna indeksy bez szukania).
function swbSelIndexOfKey(view, key) {
  if (!view || !key || !Array.isArray(view.rows)) return -1;
  const pre = view.preCount || 0;
  if (key.startsWith("pre:")) {
    for (let i = 0; i < pre; i++) if (getRowSelectionKey(view.rows[i]) === key) return i;
    return -1;
  }
  const base = view.base || view;
  if (typeof swbVirt !== "undefined" && swbVirt.isActive() && base === currentDisplayModel) {
    const r = swbVirt.indexOfKey(key);
    return r < 0 ? -1 : r + pre;
  }
  return view.rows.findIndex((row) => getRowSelectionKey(row) === key);
}
const isPreRowKey = (key) => typeof key === "string" && key.startsWith("pre:");

// Komórki siatki leżą w <tbody> ORAZ w wierszach nad nagłówkiem (<thead> tr.pre-row) —
// oba mają tr[data-row-key], wiersze nagłówka i liter kolumn go nie mają.
function findCellElement(cellState) {
  if (!cellState) return null;
  return tableEl.querySelector(
    `tr[data-row-key="${CSS.escape(cellState.rowKey)}"] td[data-col-index="${cellState.colIndex0}"]`
  );
}

function findFocusedRowElement() {
  if (!focusedCellState) return null;
  return tableEl.querySelector(`tr[data-row-key="${CSS.escape(focusedCellState.rowKey)}"]`);
}

// Czy zaznaczona jest dokładnie jedna komórka (zakres 1×1) — np. po Shift+kliku
// w pojedynczą komórkę. Wtedy pokazujemy tylko obwódkę komórki, bez zielonego
// podświetlenia całego wiersza.
function isSingleCellSelection() {
  return !!(focusedCellState && selectedCellState &&
    focusedCellState.rowKey === selectedCellState.rowKey &&
    focusedCellState.colIndex0 === selectedCellState.colIndex0);
}

// --- Fokus klawiatury w siatce (roving tabindex) -----------------------------
// Model zaznaczania zostaje w JS (focusedCellState/selectedCellState) — tu tylko
// dokładamy PRAWDZIWY fokus przeglądarki na aktywnej komórce. Po co:
//  1. Tab wchodzi do tabeli (dotąd kursor komórki dało się postawić WYŁĄCZNIE klikiem),
//  2. shouldIgnoreTableArrowNavigation() przepuszcza <td> (to nie input/button),
//     więc strzałki działają też po nawigacji Tabem — dotąd milkły na każdym przycisku,
//  3. :focus-visible rysuje obwódkę tylko przy obsłudze z klawiatury → mysz i dotyk
//     wyglądają dokładnie jak wcześniej.
// Dokładnie jedna komórka ma tabindex="0" (reszta jest poza kolejnością Tab), więc
// Tab/Shift+Tab wchodzi i wychodzi z siatki jednym skokiem, a nie przez tysiące komórek.
let gridFocusSyncing = false; // strażnik pętli: nasz .focus() → focusin → setFocusedCell → .focus()

function firstNavigableCell() {
  return tbodyEl.querySelector("tr[data-row-key] td[data-col-index]");
}

// Jedyny punkt wejścia Tabem: aktywna komórka, a gdy jej nie ma — pierwsza w widoku.
function syncGridRovingTabindex(cell) {
  // po Esc punktem wejścia zostaje ta sama komórka, inaczej Shift+Tab wpadałby z powrotem do pierwszej
  const target = cell || findCellElement(focusedCellState) || tableEl.querySelector('tr[data-row-key] > td[tabindex="0"]') || firstNavigableCell();
  tableEl.querySelectorAll('tr[data-row-key] > td[tabindex="0"]').forEach((td) => {
    if (td !== target) td.removeAttribute("tabindex");
  });
  if (target && target.getAttribute("tabindex") !== "0") target.setAttribute("tabindex", "0");
  return target;
}

// preventScroll: przewijaniem steruje scrollIntoView({block:"nearest"}) niżej —
// natywny scroll przy focus() potrafiłby wyrwać wiersz na środek ekranu.
function focusGridCell(cell) {
  if (!cell || document.activeElement === cell) return;
  gridFocusSyncing = true;
  try {
    cell.focus({ preventScroll: true });
  } catch {
    cell.focus();
  } finally {
    gridFocusSyncing = false;
  }
}

// Klik/tapniecie w komorke musi TEZ oddac siatce fokus DOM. Bez tego, po dotknieciu
// jakiegokolwiek przycisku, `document.activeElement` zostawal na tym przycisku —
// komorka wygladala na zaznaczona, ale shouldIgnoreTableArrowNavigation() blokowal
// pisanie i strzalki. Na dotyku bylo to szczegolnie dotkliwe: Safari fokusuje przycisk
// przy tapnieciu, a tapniecie komorki fokusu nie zabieralo (komorki poza roving
// tabindex go nie maja). Objaw: „zaznaczam Shift+tapem i nie moge zaczac pisac,
// dopiero za ktoryms razem lapie" — lapalo, gdy trafil w komorke z roving tabindex.
function giveGridDomFocus() {
  const cell = findCellElement(focusedCellState);
  if (cell) focusGridCell(cell);
}

function gridHasDomFocus() {
  const active = document.activeElement;
  return !!(active && (tbodyEl.contains(active) || !!active.closest?.("#dataTable tr.pre-row")));
}

// Esc zdjął zaznaczenie i fokus: następny Tab rusza stąd. Safari po blur() liczy od początku strony, więc oddajemy fokus komórce
// (bez zaznaczania jej) tuż przed domyślnym ruchem przeglądarki.
let swbGridLeft = false;
document.addEventListener("focusin", () => { swbGridLeft = false; });
document.addEventListener("pointerdown", () => { swbGridLeft = false; }, true);
function swbTabFromGrid() {
  if (!swbGridLeft || focusedCellState || document.activeElement !== document.body) return;
  const cell = tableEl.querySelector('tr[data-row-key] > td[tabindex="0"]');
  focusGridCell(cell);
}

// Czy Tab przechodzi po komórkach. Fokus na <body> (np. klik obok tabeli) też się liczy, bo pisanie trafia wtedy do zaznaczonej
// komórki; nie liczy się pod oknem albo nakładką. Zaznaczony cały wiersz w Podglądzie to rekord, nie komórka: Tab wychodzi.
function swbTabMoves() {
  if (!focusedCellState || !(isCellSelectionMode() || swbIsEditMode() || isPreRowKey(focusedCellState.rowKey))) return false;
  if (gridHasDomFocus()) return true;
  return document.activeElement === document.body && !isQuickSearchPopupOpen() && tableEl.offsetParent !== null
    && !tableEl.closest("[inert]") && !document.querySelector(".modal:not(.hidden)");
}

// Bieżący poziom zaznaczenia. Ustawiany przez gest (klik / Shift+klik / Shift+strzałka
// / Shift+Spacja), nie przez ustawienie — patrz komentarz przy selectionKind w core.js.
function isCellSelectionMode() {
  return selectionKind === "cell";
}

function setSelectionKind(kind, options = {}) {
  const next = kind === "cell" ? "cell" : "row";
  if (selectionKind === next && !options.force) return;
  selectionKind = next;
  if (options.repaint !== false) {
    syncFocusedCellInDom({ clearMissing: false });
    syncRangeHighlightInDom(); // litera kolumny zależy od trybu (komórka / wiersz)
  }
}

// Przewijanie tabeli w bok — ←/→ przy zaznaczonym wierszu. Zwraca true tylko gdy
// realnie było dokąd przewinąć, żeby handler nie zjadał klawisza bez powodu.
function scrollTableHorizontally(dir) {
  if (!tableWrapEl) return false;
  const max = tableWrapEl.scrollWidth - tableWrapEl.clientWidth;
  if (max <= 1) return false;
  const before = tableWrapEl.scrollLeft;
  const step = Math.max(80, Math.round(tableWrapEl.clientWidth * 0.2));
  tableWrapEl.scrollLeft = Math.max(0, Math.min(max, before + dir * step));
  return tableWrapEl.scrollLeft !== before;
}

// Przewinięcie do komórki PO ZATWIERDZENIU wpisu (Enter/Tab w edytorze) odkładamy do
// najbliższej klatki (rAF biegnie przed malowaniem — na ekranie to samo). Wołane od razu
// wymuszało ułożenie tabeli w środku zmian DOM, a WebKit układa całą tabelę po zmianie
// jednej komórki: wpis pojawiał się z opóźnieniem (2026-10-15, iPhone). Strzałki NIE —
// przy kilku krokach na klatkę odłożone przewinięcie dawało skoki widoku (virt-guard).
/** @type {Record<string, any> | null} */
let _cellScrollTarget = null;
let _cellScrollFrame = 0;
let _deferCellScrollDepth = 0;
// WebKit po wpisanym znaku dosuwa widok do kursora z opóźnieniem, więc przy szybkim Enter robił to już PO naszym
// przewinięciu i nowa komórka (np. kolumna A po serii Tab) zostawała poza ekranem. Przez chwilę trzymamy pozycję
// w poziomie; pierwszy gest albo klawisz oddaje przewijanie użytkownikowi.
let _holdScrollSeq = 0;
function holdScrollLeft() {
  const seq = ++_holdScrollSeq;
  const left = tableWrapEl.scrollLeft;
  const end = performance.now() + 400;
  const check = () => {
    if (seq !== _holdScrollSeq || !tableWrapEl) return;
    if (Math.abs(tableWrapEl.scrollLeft - left) > 1) tableWrapEl.scrollLeft = left;
    if (performance.now() < end) requestAnimationFrame(check);
  };
  requestAnimationFrame(check);
}
for (const type of ["pointerdown", "touchstart", "wheel", "keydown"]) {
  window.addEventListener(type, () => { _holdScrollSeq += 1; }, { capture: true, passive: true });
}
function withDeferredCellScroll(fn) {
  _deferCellScrollDepth += 1;
  try { return fn(); } finally { _deferCellScrollDepth -= 1; }
}
function scrollCellIntoView(el) {
  if (_deferCellScrollDepth > 0) {
    _cellScrollTarget = el;
    if (!_cellScrollFrame) {
      _cellScrollFrame = requestAnimationFrame(() => {
        _cellScrollFrame = 0;
        const target = _cellScrollTarget;
        _cellScrollTarget = null;
        if (target && target.isConnected) {
          const sl = tableWrapEl.scrollLeft;
          target.scrollIntoView({ block: "nearest", inline: "nearest" });
          keepCellClearOfFrozen(target, sl);
          holdScrollLeft();
        }
      });
    }
    return;
  }
  // zwykłe przewinięcie od razu — i bez starego, odłożonego celu, który cofnąłby widok
  if (_cellScrollFrame) { cancelAnimationFrame(_cellScrollFrame); _cellScrollFrame = 0; _cellScrollTarget = null; }
  const sl = tableWrapEl.scrollLeft;
  el.scrollIntoView({ block: "nearest", inline: "nearest" });
  keepCellClearOfFrozen(el, sl); // zamrożone kolumny (core.js)
}

function syncFocusedCellInDom(options = {}) {
  // Hak dla CSS: obwódka fokusu na POJEDYNCZEJ komórce ma się rysować wyłącznie
  // wtedy, gdy pracujemy na poziomie komórki. Przy zaznaczonym wierszu wyglądała
  // jak druga, konkurencyjna selekcja („wiersz podświetlony, a w nim jeszcze jedna
  // komórka w ramce") — wiersz ma być wierszem, komórka komórką.
  tbodyEl.classList.toggle("sel-cell", isCellSelectionMode());
  // Czy fokus DOM jest w siatce — czytane NA SAMYM POCZĄTKU. Dorysowanie okna nowego
  // silnika (ensureRowRendered niżej) przestawia roving tabindex, a zdjęcie tabindex
  // z ofokusowanej komórki od razu gubi fokus (activeElement → <body>).
  const hadGridFocus = gridHasDomFocus();
  tbodyEl.querySelectorAll("tr.row-focused").forEach((row) => row.classList.remove("row-focused"));
  tableEl.querySelectorAll("tr[data-row-key] > td.cell-active").forEach((td) => td.classList.remove("cell-active"));
  let rowEl = findFocusedRowElement();
  // Nowy silnik: wiersz może istnieć w danych, ale leżeć poza oknem DOM. Przy jawnym
  // przewinięciu do niego (strzałki, Enter w edytorze) dorysuj okno; w przeciwnym razie
  // NIE kasuj fokusu — wiersz jest, tylko go nie widać.
  const virtKeeps = typeof swbVirt !== "undefined" && focusedCellState && swbVirt.hasKey(focusedCellState.rowKey);
  if (!rowEl && virtKeeps && options.scroll) rowEl = swbVirt.ensureRowRendered(focusedCellState.rowKey);
  if (!rowEl) {
    if (options.clearMissing !== false && !virtKeeps) focusedCellState = null;
    syncGridRovingTabindex();
    return null;
  }
  if (!isSingleCellSelection() && !isCellSelectionMode()) rowEl.classList.add("row-focused");
  const cell = findCellElement(focusedCellState);
  // UWAGA: czytamy fokus PRZED syncGridRovingTabindex. Zdjęcie tabindex z komórki,
  // która ma właśnie fokus, natychmiast go gubi (activeElement → <body>) — sprawdzane
  // po tej linii dawałoby zawsze false i strzałki zostawiałyby fokus na body.
  // passive = odświeżenie po dorysowaniu okna w trakcie przewijania: same klasy i tabindex,
  // bez focus() i bez przewijania (inaczej walczylibyśmy z palcem użytkownika).
  const keepDomFocus = !options.passive && (options.focusDom || hadGridFocus);
  if (options.scroll && !options.passive) scrollCellIntoView(cell || rowEl);
  syncGridRovingTabindex(cell);
  // W trybie „Sama komórka" aktywna komórka niesie całe podświetlenie — niezależnie
  // od tego, czy wszedłeś do niej myszą, dotykiem czy strzałką (obwódka :focus-visible
  // pokazuje się tylko po klawiaturze, więc sama nie wystarczy).
  // Wiersz nad nagłówkiem nie jest rekordem tabeli — tam zawsze stoi się na komórce.
  if (cell && (isCellSelectionMode() || isPreRowKey(focusedCellState.rowKey))) cell.classList.add("cell-active");
  // Fokus DOM przenosimy tylko wtedy, gdy user faktycznie jest w siatce (albo jawnie
  // o to prosimy). Bez tego renderTable po każdym wpisanym znaku w szybkim szukaniu
  // kradłby fokus z pola do tabeli.
  if (cell && keepDomFocus) focusGridCell(cell);
  return rowEl;
}

function syncSelectedCellInDom(options = {}) {
  tableEl.querySelectorAll("tr[data-row-key] > td.cell-selected").forEach((cell) => cell.classList.remove("cell-selected"));
  let cell = findCellElement(selectedCellState);
  const virtKeeps = typeof swbVirt !== "undefined" && selectedCellState && swbVirt.hasKey(selectedCellState.rowKey);
  if (!cell && virtKeeps && options.scroll && swbVirt.ensureRowRendered(selectedCellState.rowKey)) {
    cell = findCellElement(selectedCellState);
  }
  if (!cell) {
    // koniec zakresu na przykrytej części scalenia: komórki nie ma na ekranie, ale zakres dalej obowiązuje
    const view = !virtKeeps && selectedCellState ? swbSelView() : null;
    const covered = view && swbMergeAt(view, swbSelIndexOfKey(view, selectedCellState.rowKey), selectedCellState.colIndex0);
    if (options.clearMissing !== false && !virtKeeps && !covered) selectedCellState = null;
    return null;
  }
  cell.classList.add("cell-selected");
  if (options.scroll) scrollCellIntoView(cell);
  return cell;
}

function setFocusedCell(rowKey, colIndex0, options = {}) {
  swbBlankHeader = null;
  if (!options.keepLane) swbMergeLane = null;
  if (!rowKey || !Number.isFinite(colIndex0) || colIndex0 < 0) {
    focusedCellState = null;
    syncFocusedCellInDom({ clearMissing: false });
    // bez zaznaczenia nie ma gdzie pisać, więc ramka fokusu też znika; następny Tab rusza z tego miejsca strony
    const active = /** @type {HTMLElement | null} */ (document.activeElement);
    if (active?.matches("#dataTable tr[data-row-key] > td")) { active.blur(); swbGridLeft = true; }
    syncRangeHighlightInDom();
    updateCellStats();
    updateTableStatus(currentDisplayModel);
    return;
  }
  if (swbTabRun && (swbTabRun.rowKey !== rowKey || swbTabRun.at !== colIndex0)) swbTabRun = null;
  focusedCellState = { rowKey, colIndex0 };
  if (options.keepSelection) swbRememberRangeRows();
  // Nowa aktywna komórka (kotwica) = świeży start: wyczyść poprzedni zakres,
  // chyba że jawnie go rozszerzamy (Shift → options.keepSelection). Dzięki temu
  // zwykły klik / strzałka daje pojedynczą komórkę, a nie zakres od starego końca.
  if (!options.keepSelection) selectedCellState = null;
  syncFocusedCellInDom(options);
  // Po wyczyszczeniu zakresu zdejmij też zalegającą obwódkę poprzedniej komórki
  // (cell-selected), inaczej zostałaby w DOM aż do kolejnego pełnego renderu.
  if (!options.keepSelection) syncSelectedCellInDom({ clearMissing: false });
  syncRangeHighlightInDom();
  updateCellStats();
  updateTableStatus(currentDisplayModel);
}

function setSelectedCell(rowKey, colIndex0, options = {}) {
  if (!rowKey || !Number.isFinite(colIndex0) || colIndex0 < 0) {
    selectedCellState = null;
    syncSelectedCellInDom({ clearMissing: false });
    syncRangeHighlightInDom();
    updateCellStats();
    return;
  }
  selectedCellState = { rowKey, colIndex0 };
  swbRememberRangeRows();
  syncSelectedCellInDom(options);
  // Zaznaczenie mogło zwinąć się do 1×1 (lub rozszerzyć) — odśwież podświetlenie
  // wiersza, by przy pojedynczej komórce nie świecił cały wiersz.
  syncFocusedCellInDom({ clearMissing: false });
  syncRangeHighlightInDom();
  updateCellStats();
}

// Zakres to dwa rogi, a wiersze między nimi bierze z bieżącego widoku. Po zmianie filtra albo sortowania
// te same rogi obejmowały inne wiersze i Usuń, Wyczyść czy Wytnij ruszały to, czego nikt nie zaznaczył.
// Dlatego zakres pamięta swoje wiersze; gdy doszedłby choć jeden obcy, zostaje sama aktywna komórka.
function swbRememberRangeRows() {
  if (selectedCellState) selectedCellState.rows = getSelectionRectangle()?.rowKeys || null;
}
// Klucze wierszy od rogu do rogu, w kolejności widoku. Wprost z modelu: indeks nowego silnika
// (swbVirt.indexOfKey) jest aktualny dopiero po narysowaniu tabeli.
function swbRangeRowKeys(focus, end) {
  const rows = (focus && swbSelView()?.rows) || [];
  const at = (key) => rows.findIndex((row) => getRowSelectionKey(row) === key);
  const a = focus ? at(focus.rowKey) : -1;
  const b = end ? at(end.rowKey) : a;
  if (a < 0 || b < 0) return [];
  const box = swbWidenToMerges(swbSelView(), { r1: Math.min(a, b), r2: Math.max(a, b), c1: Math.min(focus.colIndex0, (end || focus).colIndex0), c2: Math.max(focus.colIndex0, (end || focus).colIndex0) });
  return rows.slice(box.r1, box.r2 + 1).map(getRowSelectionKey);
}
// Zakres, który dotyka scalenia, obejmuje je całe, jak w Excelu; każde dołożone może dotknąć następnego. Jedna komórka oraz całe
// wiersze i kolumny zostają, jakie są: tak samo robi Excel, a „Usuń wiersze” nie może wziąć więcej, niż ktoś zaznaczył.
/** @param {any} view @param {{ r1: number, r2: number, c1: number, c2: number }} box */
function swbWidenToMerges(view, box) {
  if (!currentMerges?.length || view.mode !== "wide" || selectionKind === "row" || (box.r1 === box.r2 && box.c1 === box.c2)
    || (box.r1 === 0 && box.r2 === view.rows.length - 1) || (box.c1 === 0 && box.c2 >= view.headers.length - 1)) return box;
  // stara tabela kończy się na limicie wierszy: dalszej części scalenia nie widać, więc Delete nie może tam sięgnąć
  const last = Math.max(box.r2, (view.preCount || 0) + effectiveRowLimit() - 1);
  let at = null; // wiersz arkusza → miejsce w widoku; dopiero, gdy jakieś scalenie leży w tych kolumnach
  for (let grew = true; grew;) {
    grew = false;
    for (const m of currentMerges) {
      if (!m?.s || !m.e || m.e.c - currentStartCol < box.c1 || m.s.c - currentStartCol > box.c2) continue;
      at ||= new Map(view.rows.map((/** @type {any} */ row, /** @type {number} */ i) => [row.rowIndex0, i]));
      for (let r = m.s.r; r <= m.e.r; r++) {
        const i = at.get(r);
        if (i === undefined || i < box.r1 || i > box.r2) continue;
        const w = swbMergeAt(view, i, Math.max(m.s.c - currentStartCol, box.c1));
        if (!w) break;
        w.bottom = Math.min(w.bottom, last);
        if (w.top >= box.r1 && w.bottom <= box.r2 && w.left >= box.c1 && w.right <= box.c2) break;
        box = { r1: Math.min(box.r1, w.top), r2: Math.max(box.r2, w.bottom), c1: Math.min(box.c1, w.left), c2: Math.max(box.c2, w.right) };
        grew = true;
        break;
      }
    }
  }
  return box;
}
function swbDropWidenedRange() {
  const known = selectedCellState?.rows;
  if (known && swbRangeRowKeys(focusedCellState, selectedCellState).some((key) => !known.has(key))) selectedCellState = null;
}
/** @type {Record<string, any> | null} */
let swbMenuGuard = null; // { same, close } otwartego menu (swbKeepSelection w filter-bar.js)

// Seria Tab jak w Excelu: Enter po niej wraca do kolumny, w której seria się zaczęła, wiersz niżej.
// Pamiętamy komórkę, na której seria stoi; wybór innej komórki (klik, strzałka) kończy serię (setFocusedCell).
/** @type {{ rowKey: string, start: number, at: number } | null} */
let swbTabRun = null; // { rowKey, start, at }
// move.skip = ruch bez wpisu (Tab w serii, Enter na zaznaczonej komórce), move.arrow = strzałka po wpisie
function swbMoveAfterEntry(rowKey, col, move) {
  // strzałka po wpisie idzie prosto, nie na początek serii Tab (to robi tylko Enter)
  const run = !move.arrow && swbTabRun && swbTabRun.rowKey === rowKey && swbTabRun.at === col ? swbTabRun : null;
  const grow = (move.row || 0) === 1;
  const view = swbSelView();
  const right = swbMergeAt(view, swbSelIndexOfKey(view, rowKey), col)?.right ?? col;
  // Tab i strzałka po wpisie w ostatniej kolumnie: następna kolumna, jak w Excelu (inaczej dalsze pisanie nadpisałoby świeży wpis)
  if ((move.tab || move.arrow) && move.col === 1 && !move.skip && right === currentDisplayModel.headers.length - 1 && swbRowGrow.canAdd() && !swbDerivedAt(col)
    && swbInSheet(0, right + 1)) {
    swbRowGrow.growGrid(-1, right + 1);
    renderActiveTable();
  }
  if (run && grow) setFocusedCell(swbMergeLane?.rowKey || rowKey, run.start, { scroll: false });
  else setFocusedCell(rowKey, col, { scroll: false, keepLane: true });
  const moved = moveFocusedCell(move.row || 0, move.col || 0, { grow, entry: true });
  // następna liczba zastąpiłaby tę świeżo wpisaną, więc mówimy, czemu kursor nie zszedł niżej
  if (grow && !move.skip && focusedCellState?.rowKey === rowKey && swbRowGrow.canAdd() && swbRowGrow.filtered()) toast(t("addRowFiltered"), "info");
  swbTabRun = move.tab && focusedCellState ? { rowKey: focusedCellState.rowKey, start: run ? run.start : col, at: focusedCellState.colIndex0 } : null;
  return moved;
}

// Skąd kursor wszedł w scalenie: { rowKey, col } komórki, na której by stał, gdyby scalenia nie było. Wyjście wraca do tego
// wiersza i kolumny. Kasuje to każdy inny wybór komórki (setFocusedCell bez keepLane).
/** @type {{ rowKey: string, col: number } | null} */
let swbMergeLane = null;

// Scalenie, w którym leży komórka widoku: { top, left, bottom, right, endRow } albo null. Zakres taki, jaki rysują
// computeMergeLayout i appendPreHeaderRows (sortowanie albo filtr może je rozciąć), bo przykrytej komórki nie ma na ekranie
// i nie da się w niej pisać. endRow = ostatni wiersz scalenia w arkuszu, także poza danymi.
function swbMergeAt(view, rowIndex, col) {
  const rows = view?.rows;
  const r = rows?.[rowIndex]?.rowIndex0;
  if (!Number.isFinite(r) || view.mode !== "wide" || !currentMerges?.length) return null;
  const c = currentStartCol + col;
  const m = currentMerges.find((x) => x?.s && x.e && r >= x.s.r && r <= x.e.r && c >= x.s.c && c <= x.e.c);
  const preCount = view.preCount || 0;
  const pre = rowIndex < preCount; // nad nagłówkiem puste wiersze są pominięte, a scalenie ucięte do tabeli
  const lastCol = view.headers.length - 1;
  if (!m || m.s.c < currentStartCol || (pre ? m.e.r > rows[preCount - 1].rowIndex0 : m.e.c - currentStartCol > lastCol)) return null;
  const joined = (/** @type {number} */ a) => rows[a + 1]?.rowIndex0 <= m.e.r && (pre || rows[a + 1].rowIndex0 === rows[a].rowIndex0 + 1);
  let top = rowIndex;
  while (top > 0 && rows[top - 1].rowIndex0 >= m.s.r && rows[top - 1].rowIndex0 < rows[top].rowIndex0 && joined(top - 1)) top--;
  if (rows[top].rowIndex0 !== m.s.r) return null;
  let bottom = rowIndex;
  while (joined(bottom)) bottom++;
  return { top, left: m.s.c - currentStartCol, bottom, right: Math.min(m.e.c - currentStartCol, lastCol), endRow: m.e.r };
}

// Scalenie, które przykrywa komórkę arkusza (r = wiersz pliku, col = kolumna widoku), także gdy filtr ukrył jego początek i komórka
// wygląda na zwykłą, pustą. Po zdjęciu filtra i w Excelu widać tylko wartość z lewego górnego rogu, więc wpis tutaj by zniknął.
function swbUnderMerge(r, col) {
  const c = currentStartCol + col;
  return currentMerges?.find((m) => m?.s && m.e && r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c && (r !== m.s.r || c !== m.s.c)) || null;
}
function swbUnderMergeRefuse(r, col) {
  const m = swbUnderMerge(r, col);
  // filtr do zdjęcia tylko wtedy, gdy to on ukrył początek scalenia (po sortowaniu i przy przenoszeniu widać go na ekranie)
  if (m) toast(t(swbRowGrow.filtered() && !swbSelView().rows.some((/** @type {any} */ x) => x.rowIndex0 === m.s.r) ? "mergeCoveredFilter" : "mergeCovered", { ref: XLSX.utils.encode_cell(m.s) }), "warning");
  return !!m;
}
// Wklejanie i wypełnianie omijają takie komórki; liczymy te, przy których coś przepadło. shown(wiersz arkusza, kolumna widoku): czy
// lewy górny róg scalenia też dostaje wartość albo jest jej źródłem, więc na ekranie nic nie zginęło.
let swbMergeSkipped = 0;
function swbMergeSkips(row, col, filled, shown) {
  const m = swbUnderMerge(row.rowIndex0, col);
  if (m && filled && !shown(m.s.r, m.s.c - currentStartCol)) swbMergeSkipped += 1;
  return !!m;
}
function swbMergeSkippedTell() {
  if (swbMergeSkipped) toast(t("mergeSkipped", { count: swbMergeSkipped }), "warning");
  swbMergeSkipped = 0;
}

// Skąd liczy się ruch: ze scalenia od wiersza i kolumny sprzed wejścia, poza nim od samej komórki.
function swbLaneStart(view, from, row, col) {
  const lane = from && swbMergeLane;
  const laneRow = lane ? swbSelIndexOfKey(view, lane.rowKey) : -1;
  return lane && laneRow >= from.top && laneRow <= from.bottom && lane.col >= from.left && lane.col <= from.right ? { row: laneRow, col: lane.col } : { row, col };
}

function moveFocusedCell(rowDelta, colDelta, opts = {}) {
  if (!focusedCellState || !currentDisplayModel?.rows?.length || !currentDisplayModel?.headers?.length) return false;
  const view = swbSelView(); // strzałka w górę z 1. wiersza danych wchodzi nad nagłówek
  const rowIndex = swbSelIndexOfKey(view, focusedCellState.rowKey);
  if (rowIndex < 0) {
    focusedCellState = null;
    return false;
  }
  // Zaznaczony cały wiersz idzie po jednym wierszu, bez względu na scalenia: to rekordy, nie komórki (nad nagłówkiem zawsze komórka).
  const merged = (/** @type {number} */ r, /** @type {number} */ c) => (opts.entry || isCellSelectionMode() || r < (view.preCount || 0) ? swbMergeAt(view, r, c) : null);
  // Ze scalonej komórki wychodzi się za całe scalenie, w wierszu albo kolumnie sprzed wejścia; wejście staje na jego lewym górnym rogu.
  const from = merged(rowIndex, focusedCellState.colIndex0);
  const { row, col } = swbLaneStart(view, from, rowIndex, focusedCellState.colIndex0);
  const bottom = from ? from.bottom : row;
  // Enter albo strzałka po wpisie w OSTATNIM wierszu = nowy wiersz pod danymi (row-grow.js), jak w Excelu
  if (opts.grow && rowDelta === 1 && bottom === view.rows.length - 1 && typeof swbRowGrow !== "undefined" && swbRowGrow.canAdd() && !swbRowGrow.filtered()) {
    // Scalenie powyżej 500 wierszy tabela pokazuje tylko do końca danych (computeEffectiveSheetRange). Nowy wiersz byłby w nim
    // przykryty, a wpis by przepadł, więc kursor zostaje na scaleniu.
    const inside = from && from.endRow > view.rows[bottom].rowIndex0;
    if (!inside && swbRowGrow.addDraft({ col })) return true;
  }
  const nextRow = Math.max(0, Math.min(view.rows.length - 1, (rowDelta > 0 ? bottom : rowDelta < 0 && from ? from.top : row) + rowDelta));
  const nextCol = Math.max(0, Math.min(view.headers.length - 1, (colDelta > 0 && from ? from.right : colDelta < 0 && from ? from.left : col) + colDelta));
  const into = merged(nextRow, nextCol);
  const stays = into && from && into.top === from.top && into.left === from.left; // brzeg arkusza: dalej to samo scalenie
  // w pionie pamięta się kolumnę, w bok wiersz; drugą współrzędną wyznacza róg scalenia
  const lane = into && {
    rowKey: getRowSelectionKey(view.rows[stays ? row : colDelta ? nextRow : into.top]),
    col: stays ? col : rowDelta ? nextCol : into.left,
  };
  setFocusedCell(getRowSelectionKey(view.rows[into ? into.top : nextRow]), into ? into.left : nextCol, { scroll: true });
  swbMergeLane = lane;
  return true;
}

function moveSelectedCell(rowDelta, colDelta) {
  if (!selectedCellState || !currentDisplayModel?.rows?.length || !currentDisplayModel?.headers?.length) return false;
  const view = swbSelView();
  const rowIndex = swbSelIndexOfKey(view, selectedCellState.rowKey);
  if (rowIndex < 0) {
    selectedCellState = null;
    return false;
  }
  // scalenie to jeden krok, jak przy zwykłej strzałce
  const col = selectedCellState.colIndex0;
  const m = swbMergeAt(view, rowIndex, col);
  const nextRowIndex = Math.max(0, Math.min(view.rows.length - 1, (m && rowDelta ? (rowDelta > 0 ? m.bottom : m.top) : rowIndex) + rowDelta));
  const nextColIndex = Math.max(0, Math.min(view.headers.length - 1, (m && colDelta ? (colDelta > 0 ? m.right : m.left) : col) + colDelta));
  const nextRow = view.rows[nextRowIndex];
  setSelectedCell(getRowSelectionKey(nextRow), nextColIndex, { scroll: true });
  return true;
}

// --- Pasek statystyk komórek (Excel-style) ------------------------------
// Zakres = prostokąt od kotwicy (focusedCellState) do ruchomego końca
// (selectedCellState). Istnieje tylko gdy obie komórki są ustawione.
function getSelectionRectangle() {
  if (!focusedCellState || !selectedCellState) return null;
  if (!currentDisplayModel?.rows?.length) return null;
  const model = swbSelView(); // rect.model.rows = wiersze nad nagłówkiem + dane
  const anchorRowIdx = swbSelIndexOfKey(model, focusedCellState.rowKey);
  const endRowIdx = swbSelIndexOfKey(model, selectedCellState.rowKey);
  if (anchorRowIdx < 0 || endRowIdx < 0) return null;
  const { r1: rowStart, r2: rowEnd, c1: colMin, c2: colMax } = swbWidenToMerges(model, {
    r1: Math.min(anchorRowIdx, endRowIdx), r2: Math.max(anchorRowIdx, endRowIdx),
    c1: Math.min(focusedCellState.colIndex0, selectedCellState.colIndex0), c2: Math.max(focusedCellState.colIndex0, selectedCellState.colIndex0),
  });
  const rowKeys = new Set();
  for (let i = rowStart; i <= rowEnd; i++) rowKeys.add(getRowSelectionKey(model.rows[i]));
  return {
    model,
    rowStart,
    rowEnd,
    colMin,
    colMax,
    rowKeys,
    rowCount: rowEnd - rowStart + 1,
    colCount: colMax - colMin + 1,
  };
}

// Tolerancyjne parsowanie liczby z komórki: liczba wprost, albo string z
// separatorami PL/EN (spacje/nbsp jako tysiące, przecinek lub kropka jako
// dziesiętny), z opcjonalnym znakiem procenta.
function parseCellNumber(raw, display) {
  if (typeof raw === "number" && Number.isFinite(raw)) return raw;
  if (raw instanceof Date) return null; // z „5 gru 2026” wychodziło 52026
  let s = display != null && String(display).trim() ? String(display) : String(raw ?? "");
  s = s.trim();
  if (!s || /\d:\d/.test(s) || /^#\p{L}/u.test(s)) return null; // tekst „23:30” to nie 2330, a błąd „#DZIEL/0!” to nie 0
  const percent = /%\s*$/.test(s);
  s = s.replace(/[^\d.,\-]/g, "");
  if (!s || s === "-" || s === "." || s === ",") return null;
  const lastComma = s.lastIndexOf(",");
  const lastDot = s.lastIndexOf(".");
  let normalized;
  if (lastComma > lastDot) {
    // przecinek to separator dziesiętny → kropki to tysiące
    normalized = s.replace(/\./g, "").replace(/,/g, ".");
  } else {
    // kropka dziesiętna (lub brak przecinka) → przecinki to tysiące
    normalized = s.replace(/,/g, "");
  }
  const n = Number(normalized);
  if (!Number.isFinite(n)) return null;
  return percent ? n / 100 : n;
}

// Czy tekst „9:30” to godzina z tej liczby. 930 w formacie 00\:00 wygląda tak samo, ale 930 to nie 9:30.
function swbTimeTextFits(/** @type {string} */ text, /** @type {number} */ v) {
  const [h, m, s = 0] = text.replace(",", ".").split(":").map(parseFloat);
  const days = (Math.abs(h) * 3600 + m * 60 + s) / 86400;
  return [Math.abs(v), Math.abs(v) % 1].some((x) => Math.abs(x - days) < 1 / 1440);
}

// Godzina albo czas trwania w komórce → ułamek doby (12:00 = 0,5), jak liczy je Excel; null = coś innego.
// Z pliku i z formuły to Date (w systemie 1904 o 1462 dni dalej), wpisane w aplikacji to liczba. Zwykle rozstrzyga
// tekst z tabeli; w arkuszu szukamy formatu tylko przy zapisie bez dwukropka ([h], h "godz.").
const SWB_TIME_TEXT_RE = /^\s*-?\d+:\d{2}(?::\d{2})?(?:[.,]\d+)?(?:\s*[AP]M)?\s*$/i;
function swbTimeValue(/** @type {any} */ row, /** @type {number} */ col, /** @type {any} */ v, /** @type {any} */ shown) {
  const isDate = v instanceof Date;
  if (!isDate && (typeof v !== "number" || !Number.isFinite(v))) return null;
  const text = String(shown ?? "");
  if (!SWB_TIME_TEXT_RE.test(text) || (!isDate && !swbTimeTextFits(text, v))) {
    if (isDate ? !(v.getFullYear() < 1906) : !text.includes(":") && (/[.,]/.test(text) || String(v) === text)) return null;
    if (row.isLongViewRow || !Number.isFinite(row.rowIndex0) || col >= swbRealHeaderCount()) return null;
    const cell = workbook?.Sheets?.[currentSheetName]?.[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + col })];
    if (!cell || !swbFillIsTimeFmt(cell.z)) return null;
  }
  return isDate ? Math.round(fcFileSerial(v) * 86400000) / 86400000 : v;
}

// Suma godzin po ludzku: 31:00, nie 7:00 (format h:mm gubi pełne doby); sekundy tylko, gdy są.
function swbTimeText(/** @type {number} */ days) {
  const s = Math.round(Math.abs(days) * 86400);
  const p2 = (/** @type {number} */ n) => String(n).padStart(2, "0");
  return `${days < 0 && s ? "-" : ""}${Math.floor(s / 3600)}:${p2(Math.floor(s / 60) % 60)}${s % 60 ? `:${p2(s % 60)}` : ""}`;
}

function computeSelectionStats(rect) {
  if (!rect) return null;
  const { model, rowStart, rowEnd, colMin, colMax } = rect;
  let cellCount = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;
  let timeCount = 0;
  let minTime = false; // najmniejsza / największa wartość jest godziną (w zaznaczeniu mieszanym)
  let maxTime = false;
  let digits = 2;
  for (let r = rowStart; r <= rowEnd; r++) {
    const row = model.rows[r];
    if (!row) continue;
    for (let c = colMin; c <= colMax; c++) {
      const display = getDisplayValue(row, c);
      if (display != null && String(display).trim()) cellCount += 1;
      const time = swbTimeValue(row, c, row.values?.[c], display);
      const num = time ?? parseCellNumber(row.values?.[c], display);
      if (num != null && Number.isFinite(num)) {
        numericCount += 1;
        sum += num;
        digits = Math.max(digits, time != null ? 6 : swbShownDecimals(display));
        if (time != null) timeCount += 1;
        if (num < min) { min = num; minTime = time != null; }
        if (num > max) { max = num; maxTime = time != null; }
      }
    }
  }
  return {
    cellCount,
    numericCount,
    time: timeCount > 0 && timeCount === numericCount,
    minTime,
    maxTime,
    sum,
    digits,
    avg: numericCount ? sum / numericCount : 0,
    min: numericCount ? min : 0,
    max: numericCount ? max : 0,
  };
}

function formatStatNumber(n, digits = 6) {
  const locale = (I18N[currentLang] && I18N[currentLang].locale) || "pl-PL";
  const rounded = Math.round(n * 1e6) / 1e6 || 0; // bez „-0”
  if (Math.abs(rounded) * 10 ** digits < 0.5) digits = 6; // 0,003 w formacie 0,00 to nie zero
  return rounded.toLocaleString(locale, { maximumFractionDigits: digits });
}
// Suma ma tyle miejsc po przecinku, ile widać w zsumowanych komórkach (co najmniej 2): 547,10, nie 547,10004.
function swbShownDecimals(/** @type {any} */ shown) {
  const s = String(shown ?? "");
  if (/\de[+-]?\d|\d\/\d/i.test(s)) return 6; // zapis naukowy i ułamek „1/8”
  const part = (s.match(/[.,]\d+/g) || []).pop() || "."; // ostatnia grupa; za nią może stać „m2” albo „zł/m3”
  return Math.min(6, Math.max(2, part.length - 1 + (s.includes("%") ? 2 : 0)));
}

const RANGE_EDGE_CLASSES = [
  "cell-in-range",
  "range-edge-top",
  "range-edge-bottom",
  "range-edge-left",
  "range-edge-right",
  "range-anchor",
];

// Czyści natywne (OS-owe) zaznaczenie tekstu — używane przy zaznaczaniu zakresu
// komórek, żeby gest Shift nie pozostawiał podświetlonej treści komórek.
function clearTextSelection() {
  const sel = typeof window.getSelection === "function" ? window.getSelection() : null;
  if (sel && typeof sel.removeAllRanges === "function") sel.removeAllRanges();
}

// Czy istnieje realny zakres zaznaczenia (więcej niż jedna komórka), a nie sama kotwica.
function hasActiveCellRange() {
  const rect = getSelectionRectangle();
  return !!rect && !(rect.rowCount === 1 && rect.colCount === 1);
}

// ── Kopiuj/wklej zakresu komórek (Ctrl/⌘+C / Ctrl/⌘+V) ──
// Serializacja do TSV (tabulator między kolumnami, nowa linia między wierszami) —
// to format, którego używają Excel/Arkusze Google przy kopiowaniu zakresów, więc
// wklejanie działa też do/z zewnętrznych arkuszy, nie tylko wewnątrz tej appki.

// getSelectionRectangle() zwraca null, gdy jest tylko fokus (bez zakresu) —
// do kopiowania traktujemy wtedy pojedynczą skupioną komórkę jako zakres 1×1.
function rangeCellsToCopy() {
  const rect = getSelectionRectangle();
  if (rect) return rect;
  if (!focusedCellState || !currentDisplayModel?.rows?.length) return null;
  const model = swbSelView();
  const rowIdx = swbSelIndexOfKey(model, focusedCellState.rowKey);
  if (rowIdx < 0) return null;
  return {
    model,
    rowStart: rowIdx,
    rowEnd: rowIdx,
    colMin: focusedCellState.colIndex0,
    colMax: focusedCellState.colIndex0,
    rowKeys: new Set([focusedCellState.rowKey]),
    rowCount: 1,
    colCount: 1,
  };
}

function serializeRangeToTsv(rect) {
  const lines = [];
  for (let r = rect.rowStart; r <= rect.rowEnd; r++) {
    const row = rect.model.rows[r];
    const cells = [];
    for (let c = rect.colMin; c <= rect.colMax; c++) {
      const v = row ? getDisplayValue(row, c) : "";
      // Tabulator/nowa linia wewnątrz komórki zepsułby siatkę TSV po wklejeniu —
      // zamieniamy na spację (zgubienie takiego formatowania jest tu akceptowalne).
      cells.push(String(v ?? "").replace(/\t/g, " ").replace(/\r?\n/g, " "));
    }
    lines.push(cells.join("\t"));
  }
  return lines.join("\n");
}

// ── Schowek: systemowy + własny ─────────────────────────────────────────────
//
// Dlaczego własny. Na dotyku siatka ma `user-select: none` i `-webkit-touch-callout: none`
// (bez tego iOS łapie przeciągnięcie palcem po tekście komórki jako zaznaczanie i tabela
// przestaje się przewijać — patrz komentarz przy @media (pointer: coarse) w app.css).
// Skutek uboczny: nie ma natywnego menu „Kopiuj/Wklej". Do tego `clipboard.readText()`
// na telefonie potrafi po prostu odmówić — iOS pyta o zgodę przy każdym odczycie,
// Android bywa łaskawszy, ale też nie zawsze. Przycisk „Wklej", który czasem nic nie robi,
// jest gorszy niż brak przycisku, więc kopiowanie zapisuje treść RÓWNIEŻ u nas.
// Kolejność przy wklejaniu: najpierw system (bo user mógł skopiować coś w innej apce),
// dopiero potem własny bufor — i mówimy wprost, z którego źródła poszło.
/** @type {Record<string, any> | null} */
let internalClipboard = null; // { tsv, rows, cols, ts, cells, file, sheet, inOs }; inOs = trafiło też do schowka systemu

// Jedno miejsce zapisu komórki — używa tego i wklejanie, i wypełnianie zakresu.
// Zwraca: "ok" | "formula" (formuł ze schowka nie wklejamy) | "skip" (poza tabelą
// albo wiersz nieedytowalny).
function writeCellFromInput(model, row, col, raw) {
  if (!row || row.isLongViewRow) return "skip"; // podnagłówek (domysł) da się edytować jak w Excelu
  if (col < 0 || col >= model.headers.length) return "skip";
  if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) return "skip"; // kolumna wyliczana
  const parsed = parseCellInput(raw, row.rowIndex0, col);
  if (parsed && parsed.type === "formula") {
    // wklejona / wypełniona formuła (Excel też wkleja tekst „=…” jako formułę)
    if (typeof swbFormulaCommit !== "function") return "formula";
    return swbFormulaCommit(row, col, raw, { silent: true }) === "ok" ? "ok" : "formula";
  }
  updateSheetCell(row.rowIndex0, col, parsed);
  const newVal = parsed ? parsed.value : null;
  if (Array.isArray(row.values)) row.values[col] = newVal;
  if (Array.isArray(row.rawValues)) row.rawValues[col] = newVal;
  if (Array.isArray(row.display)) row.display[col] = newVal == null ? "" : toDisplay(newVal);
  if (typeof cfmtRefreshDisplay === "function") cfmtRefreshDisplay(row, col);
  return "ok";
}

// Komórka do własnego schowka: PRAWDZIWA wartość (nie tekst z ekranu — „2,35” z 2,345 albo
// „15 paź 26” wracały przez parser jako coś innego) + komplet formatu (cfmtCaptureFormatAt).
// null = komórka spoza pliku (wiersz widoku „long”, kolumna wyliczana) → wklejamy tekst.
/** @param {any} row @param {number} col @param {{ mergeEdges?: boolean }} [opts] */
function clipCellOf(row, col, { mergeEdges = false } = {}) {
  if (!row || row.isLongViewRow || !Number.isFinite(row.rowIndex0)) return null;
  if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) return null;
  const cell = workbook?.Sheets?.[currentSheetName]?.[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + col })];
  let val = null;
  if (cell && cell.t !== "z" && cell.v != null && cell.v !== "") {
    if (cell.t === "e") val = { type: "error", value: String(cell.w || cell.v) };
    // godzina i czas trwania jako liczba: Date zależy od systemu dat pliku (1900 / 1904), a kopia może iść do innego
    else if (cell.v instanceof Date && swbFillIsTimeFmt(cell.z)) val = { type: "number", value: Math.round(fcDateSerial(cell) * 86400000) / 86400000 };
    else if (cell.v instanceof Date) val = { type: "date", value: new Date(cell.v.getTime()) };
    else if (cell.t === "n") val = { type: "number", value: Number(cell.v) };
    else if (cell.t === "b") val = { type: "boolean", value: !!cell.v };
    else val = { type: "string", value: String(cell.v) };
  }
  return { val, fmt: typeof cfmtCaptureFormatAt === "function" ? cfmtCaptureFormatAt(row, col, { mergeEdges }) : null,
    f: (cell && cell.f) || null, F: (cell && cell.F) || null, r: row.rowIndex0, c: currentStartCol + col };
}

// Lista rozlana z formuły (UNIKATOWE, FILTRUJ…) skopiowana razem ze swoją formułą: jak w Excelu wkleja się
// sama formuła, a pozycje rozleją się w nowym miejscu. Wklejone jako wartości dawałyby #ROZLANIE!.
function clipMarkSpill(cells) {
  const flat = cells.flat().filter(Boolean);
  flat.forEach((a) => {
    if (!a.f || !a.F || !/:/.test(a.F) || !swbFormulaIsSpill(a.f)) return;
    const g = XLSX.utils.decode_range(a.F);
    flat.forEach((x) => { if (x !== a && !x.f && x.r >= g.s.r && x.r <= g.e.r && x.c >= g.s.c && x.c <= g.e.c) x.spilled = true; });
  });
}

async function copySelectionToClipboard({ quiet = false } = {}) {
  const rect = rangeCellsToCopy();
  if (!rect) { if (!quiet) toast(t("fmtPickCell"), "info"); return; } // dawniej cisza (testerzy AI 2026-12-11)
  swbCancelCut(); // nowa kopia kończy poprzednie wycinanie (jak w Excelu)
  const tsv = serializeRangeToTsv(rect);
  const count = rect.rowCount * rect.colCount;
  const isSingleCell = rect.rowCount === 1 && rect.colCount === 1;
  const cells = [];
  for (let r = rect.rowStart; r <= rect.rowEnd; r++) {
    const line = [];
    for (let c = rect.colMin; c <= rect.colMax; c++) line.push(clipCellOf(rect.model.rows[r], c, { mergeEdges: isSingleCell }));
    cells.push(line);
  }
  clipMarkSpill(cells);
  internalClipboard = { tsv, rows: rect.rowCount, cols: rect.colCount, ts: Date.now(), cells, file: swbFileId, sheet: currentSheetName };
  try {
    const clip = internalClipboard;
    await navigator.clipboard.writeText(tsv);
    clip.inOs = true;
    if (!quiet) toast(t("cellsCopied", { count }), "success");
  } catch {
    // Zapis do schowka systemu odpadł (brak zgody / kontekst bez HTTPS), ale własny
    // bufor już mamy — wklejenie W TEJ APCE zadziała, i tylko to obiecujemy.
    if (!quiet) toast(t("cellsCopiedApp", { count }), "success");
  }
}

// ── Wytnij (Ctrl/⌘+X, menu komórki) — jak w Excelu ─────────────────────────────
// Wyrocznia Excela (2026-10-31): wytnij A1 (pogrubione „5”) → wklej w B3: B3 = 5, pogrubione,
// A1 pusta (bez formatu), a formuła C1 „=A1*2” staje się „=B3*2”. Czyli PRZENIESIENIE:
// wartość/formuła + format jadą do celu, źródło znika, odwołania do bloku idą za nim.
// Do chwili wklejenia nic się nie zmienia (przerywana ramka na źródle); Esc albo nowa kopia
// anulują. Blok musi być prostokątem w ARKUSZU — po filtrze sąsiednie wiersze widoku nie
// muszą być sąsiednimi wierszami pliku, a przenoszenie „dziurawego” bloku byłoby zgadywaniem.
/** @type {Record<string, any> | null} */
let swbCutSource = null; // { wb, sheet, startCol, r1, r2, c1, c2, clip }

function swbCutValid() {
  const s = swbCutSource;
  return !!(s && s.wb === workbook && s.sheet === currentSheetName && s.startCol === currentStartCol && s.clip === internalClipboard);
}
function swbCancelCut() {
  if (!swbCutSource) return false;
  swbCutSource = null;
  syncCutMarksInDom();
  return true;
}
function syncCutMarksInDom() {
  tableEl.querySelectorAll("td.cell-cut").forEach((td) => td.classList.remove("cell-cut"));
  if (!swbCutValid()) return;
  const s = swbCutSource;
  /** @type {NodeListOf<HTMLElement>} */ (tableEl.querySelectorAll("tr[data-row-key]")).forEach((tr) => {
    const r = parseInt(String(tr.dataset.rowKey).split(":")[1], 10);
    if (!(r >= s.r1 && r <= s.r2) || tr.dataset.rowKey.startsWith("long:")) return;
    for (let c = s.c1; c <= s.c2; c++) {
      const td = tr.querySelector(`td[data-col-index="${c}"]`);
      if (td) td.classList.add("cell-cut");
    }
  });
}

// Zaznaczenie jako blok ARKUSZA { r1, r2, c1, c2 } (wiersze pliku, kolumny widoku) — albo null
// z wyjaśnieniem. Wspólne dla Wytnij i przenoszenia przeciąganiem (move-cells.js).
function swbSelectionSheetBlock() {
  if (typeof swbEditGuard === "function" && !swbEditGuard()) return null;
  if (!workbook || !currentDisplayModel || currentDisplayModel.mode !== "wide") { toast(t("editWideOnly"), "info"); return null; }
  const rect = rangeCellsToCopy();
  if (!rect) { toast(t("fmtPickCell"), "info"); return null; }
  const idx = [];
  for (let r = rect.rowStart; r <= rect.rowEnd; r++) {
    const row = rect.model.rows[r];
    if (!row || row.isLongViewRow || !Number.isFinite(row.rowIndex0)) { toast(t("cutBlockedRow"), "info"); return null; }
    idx.push(row.rowIndex0);
  }
  if (idx.some((v, i) => v !== idx[0] + i)) { toast(t("cutNeedsContiguous"), "info"); return null; }
  for (let c = rect.colMin; c <= rect.colMax; c++) {
    if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(c)) { toast(t("editDerivedCol"), "info"); return null; }
  }
  return { r1: idx[0], r2: idx[idx.length - 1], c1: rect.colMin, c2: rect.colMax, rect };
}

async function cutSelectionToClipboard() {
  const block = swbSelectionSheetBlock();
  if (!block) return false;
  const rect = block.rect;
  await copySelectionToClipboard({ quiet: true });
  swbCutSource = { wb: workbook, sheet: currentSheetName, startCol: currentStartCol, r1: block.r1, r2: block.r2, c1: block.c1, c2: block.c2, clip: internalClipboard };
  syncCutMarksInDom();
  toast(t("cellsCut", { count: rect.rowCount * rect.colCount }), "info");
  return true;
}

// Wiersz po indeksie w arkuszu: dane (także odfiltrowane) i wiersze nad nagłówkiem; gdy
// wiersza nie ma w modelu (np. za danymi) — zaślepka, render i tak zbuduje go od nowa.
function swbRowForIndex0(r) {
  const view = swbSelView();
  for (let i = 0; i < (view?.preCount || 0); i++) if (view.rows[i].rowIndex0 === r) return view.rows[i];
  const hit = Array.isArray(baseRows) ? baseRows.find((row) => row && !row.isLongViewRow && row.rowIndex0 === r) : null;
  return hit || { rowIndex0: r, values: [], display: [], cellStyles: [], isStub: true };
}

// ── Skok do krawędzi danych (Ctrl/⌘+strzałka w Excelu; „pstryknięcie” uchwytem na telefonie) ──
// Excel: gdy bieżąca i następna komórka są pełne — do ostatniej pełnej przed pustą; w przeciwnym
// razie — do najbliższej pełnej; gdy dalej nic nie ma — na brzeg arkusza (tu: widoku).
function swbCellFilled(row, col) {
  if (!row || !Array.isArray(row.values)) return false;
  const v = row.values[col];
  return v != null && v !== "";
}
function swbDataEdge(view, rowIdx, col, dir) {
  const rows = view.rows;
  const lastRow = rows.length - 1;
  const lastCol = view.headers.length - 1;
  const vertical = dir === "down" || dir === "up";
  const step = dir === "down" || dir === "right" ? 1 : -1;
  const filled = (r, c) => swbCellFilled(rows[r], c);
  let r = rowIdx;
  let c = col;
  /** @type {() => [number, number]} */ const next = () => (vertical ? [r + step, c] : [r, c + step]);
  const inside = ([nr, nc]) => nr >= 0 && nr <= lastRow && nc >= 0 && nc <= lastCol;
  if (!inside(next())) return { r, c };
  if (filled(r, c) && filled(...next())) {
    while (inside(next()) && filled(...next())) [r, c] = next();
    return { r, c };
  }
  [r, c] = next();
  while (!filled(r, c) && inside(next())) [r, c] = next();
  return { r, c };
}
// Przykrytej części scalenia nie ma na ekranie i wpis by w niej przepadł: skok i pole nazwy stają na całym scaleniu, jak zwykła strzałka.
// Zaznaczony cały wiersz w Podglądzie to rekord: scalenia się nie liczą (moveFocusedCell), a pisać i tak się tam nie da.
const swbWholeAt = (view, r, c) => (isCellSelectionMode() || swbIsEditMode() ? swbMergeAt(view, r, c) : null);
function swbFocusWhole(view, r, c) {
  const into = swbWholeAt(view, r, c);
  setFocusedCell(getRowSelectionKey(view.rows[into ? into.top : r]), into ? into.left : c, { scroll: true });
  swbMergeLane = into && { rowKey: getRowSelectionKey(view.rows[r]), col: c };
  return into;
}
// Ruch fokusu (extend=false) albo końca zaznaczenia (extend=true) do krawędzi danych.
function swbJumpToEdge(dir, extend) {
  if (!focusedCellState) return false;
  const view = swbSelView();
  if (!view || !view.rows.length) return false;
  const from = extend && selectedCellState ? selectedCellState : focusedCellState;
  const idx = swbSelIndexOfKey(view, from.rowKey);
  if (idx < 0) return false;
  if (extend) {
    const { r, c } = swbDataEdge(view, idx, from.colIndex0, dir);
    setSelectionKind("cell", { repaint: false });
    setSelectedCell(getRowSelectionKey(view.rows[r]), c, { scroll: true });
  } else {
    const at = swbLaneStart(view, swbWholeAt(view, idx, from.colIndex0), idx, from.colIndex0);
    const { r, c } = swbDataEdge(view, at.row, at.col, dir);
    const into = swbFocusWhole(view, r, c);
    const vertical = dir === "down" || dir === "up";
    swbMergeLane = into && { rowKey: getRowSelectionKey(view.rows[vertical ? into.top : r]), col: vertical ? c : into.left };
  }
  return true;
}

// Wklejenie wyciętego bloku: lewy górny róg = aktywna komórka (albo róg zaznaczenia).
function swbPasteCut(at) {
  const s = swbCutSource;
  if (!Number.isFinite(at.row.rowIndex0) || at.row.isLongViewRow) { toast(t("cutNoRoom"), "warning"); return; }
  const dr = at.row.rowIndex0 - s.r1;
  const dc = at.col - s.c1;
  if (dr === 0 && dc === 0) { swbCancelCut(); return; }
  swbCutSource = null; // przed przerysowaniem — inaczej przerywana ramka wróciłaby na źródło
  if (!swbMoveBlock(s, dr, dc)) { swbCutSource = s; syncCutMarksInDom(); return; }
  internalClipboard = null; // jak w Excelu: wycięte wkleja się raz
}

// Kolumna wyliczana (istnieje tylko w widoku): nie ma dokąd wkleić, a prawdziwa kolumna by ją przesunęła.
function swbDerivedAt(col) { return col < currentHeaders.length && col >= swbRealHeaderCount(); }
function swbInSheet(r, c) { return r < 1048576 && currentStartCol + c < 16384; }

// Wiersze arkusza r1…r2 stoją w widoku jeden pod drugim (nic między nimi nie ukrywa filtr ani nie rozrzuca
// sortowanie). Blok przenosimy po numerach wierszy pliku, więc inaczej nadpisałby coś, czego nie widać.
function swbBlockVisible(r1, r2) {
  const at = new Map();
  swbSelView().rows.forEach((row, i) => at.set(row.rowIndex0, i));
  const known = new Set(baseRows.map((row) => row.rowIndex0));
  let last = currentHeaderRow - 1;
  known.forEach((r) => { if (r > last) last = r; });
  if (r2 > last && swbRowGrow.filtered()) return false;
  let prev = -1;
  for (let r = r1; r <= Math.min(r2, last); r++) {
    const i = at.get(r);
    if (i === undefined) { if (known.has(r)) return false; continue; } // nagłówek stoi poza listą
    if (prev >= 0 && i !== prev + 1) return false;
    prev = i;
  }
  return true;
}

// Nazwy kolumn, których nie wolno zmienić (tabela Excela, formuła, scalenie), blokują całe wklejenie.
function swbHeaderWritable(c1, c2) {
  for (let c = c1; c <= Math.min(c2, swbRealHeaderCount() - 1); c++) {
    const reason = swbHeaderRenameBlocker(c);
    if (reason) { toast(reason, "info"); return false; }
  }
  return true;
}

// Czy blok zabiera wszystkie dane swoich kolumn (wiersz sumy może zostać pod spodem).
function swbWholeColumnData(s) {
  const totals = swbTotalRowSet();
  let any = false;
  for (const row of baseRows) {
    const inside = row.rowIndex0 >= s.r1 && row.rowIndex0 <= s.r2;
    if (!inside && totals.has(row.rowIndex0)) continue;
    for (let c = s.c1; c <= s.c2; c++) if (swbCellFilled(row, c)) { if (!inside) return false; any = true; }
  }
  return any;
}

// PRZENIESIENIE bloku arkusza s = { r1, r2, c1, c2 } o (dr, dc): wartości/formuły + format do
// celu, źródło puste, formuły zależne przepięte (wyrocznia Excela — patrz Wytnij wyżej).
// Jeden krok Cofnij. Zwraca false, gdy blok się nie mieści.
function swbMoveBlock(s, dr, dc) {
  const h = s.r2 - s.r1 + 1;
  const w = s.c2 - s.c1 + 1;
  if (s.c1 + dc < 0 || s.r1 + dr < 0 || !swbInSheet(s.r2 + dr, s.c2 + dc)) { toast(t("cutNoRoom"), "warning"); return false; }
  if (swbDerivedAt(s.c1 + dc)) { toast(t("editDerivedCol"), "info"); return false; }
  if (!swbBlockVisible(s.r1 + dr, s.r2 + dr)) { toast(t("pasteCutHidden"), "warning"); return false; }
  const hdrR = currentHeaderRow - 1;
  if (s.r1 + dr <= hdrR && s.r2 + dr >= hdrR && !swbHeaderWritable(s.c1 + dc, s.c2 + dc)) return false;
  for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
    const cell = workbook.Sheets[currentSheetName][XLSX.utils.encode_cell({ r, c: currentStartCol + c })];
    const filled = cell && (cell.f || (cell.v != null && cell.v !== ""));
    if ((filled || (h === 1 && w === 1)) && swbUnderMergeRefuse(r + dr, c + dc)) return false; // jedna komórka: także pusta, bo niesie format
  }
  undoNoteCols(swbRealHeaderCount());
  swbRowGrow.growGrid(s.r2 + dr, s.c2 + dc);
  if (dr === 0 && swbWholeColumnData(s)) { // całe kolumny: filtry i sortowanie idą za nimi, także przy Cofnij (undo.js)
    undoOpenStep.colMove = { c1: s.c1, c2: s.c2, dc };
    swbMoveColumnRefs(undoOpenStep.colMove);
  }
  const model = swbSelView();
  const sheet = workbook.Sheets[currentSheetName];
  const lang = typeof currentLang === "string" ? currentLang : "pl";
  const FE = typeof FormulaEngine !== "undefined" ? FormulaEngine : null;
  const box = { r1: s.r1, r2: s.r2, c1: currentStartCol + s.c1, c2: currentStartCol + s.c2 };
  const sameSheet = (name) => name == null || name === currentSheetName;
  const moveFormula = (f) => {
    if (!FE) return null;
    try { return "=" + FE.serialize(FE.moveRefs(FE.parse(f, { lang: "en" }), box, dr, dc, sameSheet).ast, { lang }); } catch { return null; }
  };
  // 1. migawka źródła (bieżący stan, nie z chwili wycięcia)
  const isSingleCell = s.r1 === s.r2 && s.c1 === s.c2;
  const snaps = [];
  for (let r = s.r1; r <= s.r2; r++) {
    const row = swbRowForIndex0(r);
    for (let c = s.c1; c <= s.c2; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c: currentStartCol + c })];
      snaps.push({ r, c, clip: row.isStub ? { val: null, fmt: null } : clipCellOf(row, c, { mergeEdges: isSingleCell }), f: cell && cell.f ? cell.f : null });
    }
  }
  clipMarkSpill([snaps.map((sn) => sn.clip)]);
  // 2. formuły w tym arkuszu, które wskazują na blok (poza samym blokiem) — przepinamy po zapisie
  const deps = [];
  const farDeps = []; // inne arkusze i kolumny poza widokiem — zapis prosto do arkusza (Excel też je przepina)
  const inDest = (r, c) => r >= s.r1 + dr && r <= s.r2 + dr && c >= s.c1 + dc && c <= s.c2 + dc;
  for (const name of workbook.SheetNames || []) {
    const sh = workbook.Sheets[name];
    if (!sh) continue;
    for (const ref in sh) {
      if (ref.charCodeAt(0) === 33 || !sh[ref] || !sh[ref].f) continue;
      const { r, c } = XLSX.utils.decode_cell(ref);
      if (name === currentSheetName && r >= s.r1 && r <= s.r2 && c >= box.c1 && c <= box.c2) continue;
      // formuła w miejscu docelowym zostaje przykryta przeniesionym blokiem (jak w Excelu) — dawniej
      // przepięta wracała na wierzch: wartość ginęła, a komórka dostawała odwołanie cykliczne
      if (name === currentSheetName && inDest(r, c - currentStartCol)) continue;
      let moved = null, movedAst = null;
      try {
        const res = FE.moveRefs(FE.parse(sh[ref].f, { lang: "en" }), box, dr, dc, (n) => (n == null ? name === currentSheetName : n === currentSheetName));
        if (res.changed) { moved = "=" + FE.serialize(res.ast, { lang }); movedAst = res.ast; }
      } catch { moved = null; }
      if (!moved) continue;
      if (name !== currentSheetName || c - currentStartCol < 0 || c - currentStartCol >= model.headers.length) { farDeps.push({ sheet: name, ref, r, c, ast: movedAst }); continue; }
      deps.push({ r, c: c - currentStartCol, text: moved });
    }
  }
  swbRowGrow.whilePasting(() => {
  // 3. źródło: pusto i bez formatu (poza częścią, którą zaraz przykryje cel)
  for (const sn of snaps) {
    if (inDest(sn.r, sn.c)) continue;
    const row = swbRowForIndex0(sn.r);
    writeClipCell(model, row, sn.c, { val: null, fmt: null }, "", false); // także wartość w wierszu widoku — inaczej tabela dalej ją pokazuje
    if (isSingleCell) cfmtApplyWhole(row, sn.c, { reset: true }); else cfmtApplyAt(row, sn.c, { reset: true });
  }
  // 4. cel: format i wartości, na końcu przesunięte formuły (lista ma gdzie się rozlać)
  for (const pass of ["values", "formulas"]) for (const sn of snaps) {
    if ((pass === "formulas") !== !!sn.f) continue;
    const r = sn.r + dr;
    const c = sn.c + dc;
    const row = swbRowForIndex0(r);
    const clip = sn.clip || { val: null, fmt: null };
    const text = sn.f ? moveFormula(sn.f) : null;
    if (text && writeClipFormula(row, c, clip.fmt, text, isSingleCell) === "ok") continue;
    writeClipCell(model, row, c, clip.spilled ? { ...clip, val: null } : clip, "", true, isSingleCell);
  }
  // 5. formuły zależne idą za blokiem
  deps.forEach((d) => swbFormulaCommitAt(d.r, d.c, d.text, { silent: true }));
  });
  // 6. formuły w innych arkuszach (i w kolumnach poza widokiem) — prosto w arkuszu; razem z krokiem
  // bieżącego arkusza jedno Cofnij (krok zbiorczy jak przy anonimizacji). Lista 3.11: dawniej tylko ostrzeżenie.
  if (farDeps.length) swbMoveFarDeps(farDeps);
  setDirtyState(true);
  renderActiveTable();
  if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true, filterBadge: true });
  // zaznaczony zostaje przeniesiony blok
  const view = swbSelView();
  const topKey = getRowSelectionKey(swbRowForIndex0(s.r1 + dr));
  const botKey = getRowSelectionKey(swbRowForIndex0(s.r2 + dr));
  if (swbSelIndexOfKey(view, topKey) >= 0 && swbSelIndexOfKey(view, botKey) >= 0) {
    setSelectionKind("cell", { repaint: false });
    setFocusedCell(topKey, s.c1 + dc, { scroll: false });
    if (h > 1 || w > 1) setSelectedCell(botKey, s.c2 + dc, { scroll: false });
  }
  toast(t("cellsMoved", { count: h * w }), "success", swbUndoToastOpts());
  if (deps.length + farDeps.length) toast(t("cutFormulasFollowed", { count: deps.length + farDeps.length }), "info");
  log(`Przeniesiono ${h * w} kom. o (${dr}, ${dc}); przepięte formuły: ${deps.length} + ${farDeps.length} w innych arkuszach/poza widokiem`, "success");
  return true;
}

// Formuły poza bieżącym widokiem (inne arkusze, kolumny poza zakresem tabeli) przepięte przy
// przeniesieniu bloku: zapis w arkuszu + pendingEdits, wartość przeliczona; Cofnij = jeden krok
// zbiorczy z bieżącym arkuszem.
function swbMoveFarDeps(list) {
  const FE = typeof FormulaEngine !== "undefined" ? FormulaEngine : null;
  if (!FE) return;
  if (typeof undoCloseStep === "function") undoCloseStep(); // zmiany bieżącego arkusza → krok na stosie
  const cur = typeof undoStack !== "undefined" ? undoStack[undoStack.length - 1] : null;
  const curOk = cur && cur.workbook === workbook && cur.sheet === currentSheetName && !cur.group;
  const bySheet = new Map();
  for (const d of list) {
    const ws = workbook.Sheets[d.sheet];
    if (!ws) continue;
    if (!bySheet.has(d.sheet)) bySheet.set(d.sheet, { workbook, sheet: d.sheet, changes: [] });
    const step = bySheet.get(d.sheet);
    const col = d.c - (d.sheet === currentSheetName ? currentStartCol : 0);
    if (typeof undoSnapshot === "function") step.changes.push({ cellRef: d.ref, rowIndex0: d.r, col, absCol: d.c, snap: undoSnapshot(d.sheet, d.ref, d.r, col, null) });
    const fileF = FE.serialize(d.ast, { file: true });
    let value = null;
    try { value = swbFormulaForFile(() => FE.evaluate(d.ast, fcContext(d.sheet, d.r, d.c))); if (value === FE.UNSUPPORTED) value = null; } catch { value = null; }
    const prev = ws[d.ref];
    const cell = { f: fileF };
    if (prev && prev.s) cell.s = prev.s;
    if (prev && prev.z) cell.z = prev.z;
    if (prev && prev.c) cell.c = prev.c;
    let payload;
    if (value == null) {
      if (prev) { cell.t = prev.t; cell.v = prev.v; if (prev.w != null) cell.w = prev.w; } else { cell.t = "s"; cell.v = ""; }
      payload = { f: fileF, t: "n", v: null };
    } else {
      fcStore(cell, value);
      payload = cell.t === "e" ? { f: fileF, t: "e", err: cell.v } : { f: fileF, t: cell.t === "d" ? "n" : cell.t, v: cell.v instanceof Date ? fcFileSerial(cell.v) : cell.v };
    }
    ws[d.ref] = cell;
    recordPendingEdit(d.sheet, d.ref, payload);
    if (typeof swbFormulaCellChanged === "function") swbFormulaCellChanged(d.sheet, d.ref);
    if (typeof swbFormulaTouched === "function") swbFormulaTouched(d.sheet, d.r, d.c);
  }
  bumpSheetDataStamp();
  const far = [...bySheet.values()].filter((st) => st.changes.length);
  if (!far.length || typeof undoStack === "undefined") return;
  if (curOk) undoStack.pop();
  const group = curOk ? [cur, ...far] : far;
  undoStack.push({ workbook, sheet: currentSheetName, group, changes: group.flatMap((st) => st.changes) });
  if (undoStack.length > UNDO_LIMIT) undoStack.shift();
  redoStack = [];
  updateUndoButtons();
}

// Excel bierze w cudzysłów komórkę z tabulatorem albo złamaniem wiersza w środku („"Opis w⏎dwóch liniach"”).
function parseTsvClipboard(text) {
  // Kopiowanie z Excela/Arkuszy zwykle dokleja jedną pustą linię na końcu —
  // bez tego cięcia wklejenie dorzucałoby dodatkowy pusty wiersz pod spodem.
  const s = String(text ?? "").replace(/\r\n?/g, "\n").replace(/\n$/, "");
  const quoted = /"([^"]*(?:""[^"]*)*)"(?=[\t\n]|$)/y;
  const plain = /[^\t\n]*/y;
  const rows = [[]];
  for (let i = 0; ; i++) {
    quoted.lastIndex = plain.lastIndex = i;
    const q = s[i] === '"' ? quoted.exec(s) : null;
    const multi = q && /[\t\n]/.test(q[1]);
    const cell = multi ? q[1].replace(/""/g, '"') : plain.exec(s)[0];
    rows[rows.length - 1].push(cell);
    i += multi ? q[0].length : cell.length;
    if (i >= s.length) return rows;
    if (s[i] === "\n") rows.push([]);
  }
}

// Kod, który jako liczba straciłby cyfry: zera na początku („007”) albo ponad 15 cyfr (nr konta).
const SWB_CODE_RE = /^(?:0\d+|\d{16,})$/;

// Czy schowek to KOMÓRKI (tabela, formuła albo liczba z tej aplikacji, kod z zerami), a nie zwykły tekst. Klik w pustą
// komórkę od razu otwiera pole — takie nietknięte pole oddaje komórki siatce.
function swbPasteIsCells(text) {
  if (/[\t\n\r]/.test(text.replace(/\r?\n$/, "")) || SWB_CODE_RE.test(text.trim())) return true;
  const own = internalClipboard && text === internalClipboard.tsv ? internalClipboard.cells[0][0] : null;
  return !!own && (!!swbCutSource || !!own.f || own.val?.type !== "string"); // sam tekst może zostać w polu do dopisania
}

// Nasz TEKST wklejany do pola pisania: gdy pole wzięłoby go za coś innego („=1+1”, „1-2”), dostaje apostrof (jak w Excelu).
function swbPasteFieldText(text) {
  if (!internalClipboard || text !== internalClipboard.tsv || internalClipboard.cells[0][0]?.val?.type !== "string") return text;
  const typed = parseInputValue(text);
  return typed && typed.type === "string" && typed.value === text ? text : `'${text}`;
}

// Schowek systemu ma pierwszeństwo (user mógł skopiować datę w notatniku). Własna kopia zastępuje go tylko
// wtedy, gdy nie da się go odczytać albo kopia do niego nie trafiła; pusty (skopiowany obrazek) znaczy pusty.
// `source` mówi w komunikacie, skąd wklejono.
async function readClipboardTsv() {
  let osText = null;
  try { osText = await navigator.clipboard.readText(); } catch { /* brak zgody */ }
  if (osText) return { text: osText, source: "os" };
  const own = internalClipboard;
  return own && (osText === null || !own.inOs || own.tsv === "") ? { text: own.tsv, source: "app" } : null;
}

// Wklejanie jak w Excelu (decyzja Mateusza 2026-10-26: wybór „z formatowaniem” albo „same wartości”):
// - kopia z TEJ aplikacji niesie prawdziwe wartości i format komórek (clipCellOf):
//   opts.mode "all" (domyślnie: Ctrl/⌘+V, „Wklej”) = wartość + format źródła (liczby/daty,
//   czcionka, wypełnienie, wyrównanie, obramowanie); "values" (Ctrl/⌘+Shift+V, „Wklej same
//   wartości”) = prawdziwa wartość, wygląd komórki docelowej zostaje,
// - tekst z innej aplikacji: rozpoznawany jak wpisany (parseInputValue; format celu zostaje), tylko
//   kody z zerami na początku zostają tekstem.
// Formuły (2026-12-22, Mateusz: jak w Excelu; wcześniej wklejały się wyniki): „all” przenosi formułę
// z odwołaniami przesuniętymi tak samo jak wypełnianie (swbFormulaShiftText), „values” — wynik.
// Tabela większa niż arkusz: brakujące wiersze i kolumny dokładają się same (row-grow.js growGrid).
// Przy filtrze i sortowaniu wklejamy w WIDOCZNE wiersze, po kolei; ukryte zostają nietknięte.
// opts.source === "app" → tylko własny bufor (menu komórki pokazuje w etykiecie, CO
// wklei, więc musi wkleić dokładnie to; przy okazji iOS nie pyta o zgodę na schowek).
// opts.text → treść ze zdarzenia „paste” (pole otwarte w pustej komórce); opts.got → schowek już odczytany.
async function pasteClipboardToSelection(opts = {}) {
  if (typeof swbEditGuard === "function" && !swbEditGuard()) return;
  if (!workbook || !currentDisplayModel || currentDisplayModel.mode !== "wide") {
    toast(t("editWideOnly"), "info");
    return;
  }
  const got = opts.got || (opts.text != null ? { text: opts.text, source: "os" } : opts.source === "app"
    ? (internalClipboard && { text: internalClipboard.tsv, source: "app" })
    : await readClipboardTsv());
  if (opts.got == null && !swbEditGuard()) return; // zanim schowek odpowiedział, mogło ruszyć wczytywanie pliku (Cofnij, wstawianie)
  // cel ustalamy TERAZ, z tego, co widać: otwarte pole (wstążka nie zabiera mu fokusu) najpierw się zamyka
  flushCellEditor();
  swbFlushHeaderEditor();
  const at = pasteAnchor();
  if (!at) {
    toast(t("fmtPickCell"), "info");
    return;
  }
  if (!got) {
    toast(t("pasteNoClipboard", { keys: swbKeysText("Ctrl/⌘+V") }), "warning");
    return;
  }
  if (swbDerivedAt(at.col)) {
    toast(t("editDerivedCol"), "info");
    return;
  }
  // Schowek systemu z tym samym tekstem, który właśnie skopiowaliśmy = nasza kopia.
  const own = internalClipboard && (got.source === "app" || got.text === internalClipboard.tsv) ? internalClipboard : null;
  // Wycięty blok (i schowek dalej niesie właśnie jego) → przeniesienie, nie kopia
  if (own && swbCutValid() && opts.mode !== "values") {
    swbPasteCut(at);
    return;
  }
  // Wycięte w INNYM arkuszu: przenoszenie działa w obrębie arkusza — wklejamy kopię i mówimy to wprost
  // (testerzy AI 2026-12-11: źródło zostawało bez słowa, wyglądało na zgubione „Wytnij”).
  const cutElsewhere = own && swbCutSource && own.file === swbFileId && swbCutSource.sheet !== currentSheetName
    && swbCutSource.clip === own ? swbCutSource.sheet : null;
  if (swbCutSource) swbCancelCut(); // w schowku jest już coś innego
  const grid = own ? own.tsv.split("\n").map((line) => line.split("\t")) : parseTsvClipboard(got.text);
  const clip = own && own.cells ? own.cells : null;

  // Zaznaczenie będące wielokrotnością kopii wypełnia się powtórzeniami (Excel): jedna wartość → każda
  // komórka, jeden wiersz → każdy zaznaczony wiersz.
  let h = grid.length;
  let w = grid.reduce((m, line) => Math.max(m, line.length), 0);
  const repeats = at.rect && at.rect.rowCount % h === 0 && at.rect.colCount % w === 0;
  if (repeats) { h = at.rect.rowCount; w = at.rect.colCount; }

  // Wiersze celu z widoku; nagłówek stoi poza listą, a w arkuszu między wierszami nad nim i danymi.
  const view = swbSelView();
  const pre = view.preCount || 0;
  const header = swbHeaderRowObj();
  const line = repeats ? view.rows : [...view.rows.slice(0, pre), header, ...view.rows.slice(pre)];
  const from = at.header ? pre : at.index + (!repeats && at.index >= pre ? 1 : 0);
  let targets = line.slice(from, from + h);
  const missing = h - targets.length;
  const last = baseRows.reduce((m, row) => Math.max(m, row.rowIndex0), currentHeaderRow - 1);
  if (missing && swbRowGrow.filtered()) {
    toast(t("pasteFiltered", { count: missing }), "warning");
    return;
  }
  if (!swbInSheet(last + missing, at.col + w - 1)) {
    toast(t("pasteTooBig"), "warning");
    return;
  }
  if (targets.includes(header) && !swbHeaderWritable(at.col, at.col + w - 1)) return;

  let changed = 0;
  let skippedFormula = 0;
  let asValues = 0;
  const bump = (res) => {
    if (res === "ok") changed += 1;
    else if (res === "formula") skippedFormula += 1;
  };
  const withFormat = opts.mode !== "values";
  // Obcy tekst: kolumna z „2.500,00” ma kropkę tysięcy, więc „1.234” obok nie może stać się ułamkiem — zostaje tekstem
  const dotIsThousands = clip ? [] : Array.from({ length: w }, (_, c) => grid.some((g) => /^\d{1,3}(\.\d{3})+(,\d+|\.\d{3})$/.test(swbCsvBody(g[c] || ""))));
  undoNoteCols(swbRealHeaderCount());
  swbRowGrow.whilePasting(() => {
    if (missing || at.col + w > swbRealHeaderCount()) swbRowGrow.growGrid(last + missing, at.col + w - 1);
    if (missing) targets = targets.concat(baseRows.slice(-missing));
    if (targets.includes(header)) targets[targets.indexOf(header)] = swbHeaderRowObj(); // z dołożonymi kolumnami
    const model = swbSelView();
    const single = grid.length === 1 && grid[0].length === 1; // kopia jednej komórki
    const one = repeats && single; // jedna wartość na całe zaznaczenie
    const rowsIn = new Set(targets.map((row) => row.rowIndex0));
    // Format na całe scalenie tylko wtedy, gdy całe leży w miejscu wklejania; wklejenie w jedną komórkę obejmuje scalenie zawsze.
    // Wiersze ukryte filtrem w środku scalenia nie są w rowsIn, więc liczą się skrajne.
    const rowNos = [...rowsIn];
    const topIn = Math.min(...rowNos);
    const bottomIn = Math.max(...rowNos);
    const wholeAt = (/** @type {any} */ row, /** @type {number} */ col) => {
      if (!single) return false;
      if (h === 1 && w === 1) return true;
      const m = (currentMerges || []).find((x) => x?.s && x.e && x.s.r === row.rowIndex0 && x.s.c === currentStartCol + col);
      return !m || (m.s.r >= topIn && m.e.r <= bottomIn && m.e.c - currentStartCol < at.col + w);
    };
    const formulas = []; // po wartościach: wynik liczy się od razu z wklejonych danych, a lista ma gdzie się rozlać
    targets.forEach((row, rOff) => {
      for (let cOff = 0; cOff < w; cOff++) {
        const gr = rOff % grid.length;
        const gc = repeats ? cOff % grid[gr].length : cOff;
        let raw = grid[gr][gc];
        if (raw === undefined) continue; // krótszy wiersz w schowku nie czyści komórek
        if (dotIsThousands[gc] && /^\d*\.\d+$/.test(swbCsvBody(raw))) raw = `'${raw.trim()}`;
        const col = at.col + cOff;
        const src = clip && clip[gr] ? clip[gr][gc] || null : null;
        if (swbMergeSkips(row, col, String(raw).trim() !== "", (r, c) => one && rowsIn.has(r) && c >= at.col && c < at.col + w)) continue;
        if (src && src.f && withFormat && Number.isFinite(row.rowIndex0) && !row.isLongViewRow) {
          const text = clipFormulaText(own, src, row.rowIndex0, currentStartCol + col, cutElsewhere);
          if (text) { formulas.push({ row, col, src, text }); continue; }
          asValues += 1;
        }
        bump(writeClipCell(model, row, col, src && src.spilled && withFormat ? { ...src, val: null } : src, raw, withFormat, wholeAt(row, col)));
      }
    });
    formulas.forEach(({ row, col, src, text }) => {
      bump(writeClipFormula(row, col, src.fmt, text, wholeAt(row, col)));
    });
  });

  if (changed > 0) {
    setDirtyState(true);
    renderActiveTable();
    scheduleViewRefresh({ analyses: true, filterBadge: true });
    toast(got.source === "app"
      ? t("cellsPastedApp", { count: changed })
      : t("cellsPasted", { count: changed }), "success", swbUndoToastOpts());
    log(`Wklejono ${changed} komorek ze schowka (${got.source})`, "success");
  } else {
    toast(t("editToolNoChange"), "info");
  }
  // pole otwarte w pustej komórce już zamknięte — klawiatura wraca do siatki
  if (at.header) setFocusedCell(targets[1] ? getRowSelectionKey(targets[1]) : "", at.col, { scroll: false }); // nagłówek ma już nazwę
  if (opts.text != null || opts.got) {
    if (typeof giveGridDomFocus === "function") giveGridDomFocus();
  }
  swbMergeSkippedTell();
  if (skippedFormula > 0) toast(t("pasteSkippedFormulas", { count: skippedFormula }), "warning");
  if (asValues > 0) toast(t(own.file === swbFileId ? "pasteFormulasUnread" : "pasteFormulasAsValues", { count: asValues }), "warning");
  if (swbRowGrow.filtered() && targets.some((row, i) => i && row.rowIndex0 !== targets[i - 1].rowIndex0 + 1)) toast(t("pasteVisibleOnly"), "info");
  if (cutElsewhere && changed > 0) toast(t("cutPastedAsCopy", { sheet: cutElsewhere }), "info");
}

// Dokąd wkleić: { row, index (w swbSelView), col, rect } — LEWY GÓRNY róg zaznaczonego zakresu (jak Excel)
// albo aktywna komórka; { row, header: true, col } — kliknięty pusty nagłówek (A1 nowego skoroszytu).
function pasteAnchor() {
  const b = swbBlankHeaderHere();
  if (b) return { header: true, row: swbHeaderRowObj(), col: b.col, rect: null };
  if (!focusedCellState) return null;
  const view = swbSelView();
  const rect = getSelectionRectangle();
  const isRange = !!(rect && (rect.rowCount > 1 || rect.colCount > 1));
  const index = isRange ? rect.rowStart : swbSelIndexOfKey(view, focusedCellState.rowKey);
  if (index < 0) return null;
  return { row: view.rows[index], index, col: isRange ? rect.colMin : focusedCellState.colIndex0, rect: isRange ? rect : null };
}

// Formuła z własnej kopii dla komórki arkusza (r, c). null = do innego pliku nie da się jej przenieść
// (odwołuje się do arkusza, tabeli albo nazwy z pliku źródłowego) — wtedy wklejamy wynik.
function clipFormulaText(clip, src, r, c, cutFrom) {
  if (clip.file !== swbFileId) {
    try { if (FormulaEngine.refsOf(FormulaEngine.parse(src.f, { lang: "en" })).some((d) => d.sheet != null || d.table || d.name)) return null; } catch { return null; }
  }
  return cutFrom ? swbFormulaShiftText(src.f, 0, 0, cutFrom) : swbFormulaShiftText(src.f, r - src.r, c - src.c);
}

// Formuła z własnej kopii: format, potem formuła wprost — przez parser wpisywania format „Tekst” zrobiłby z niej napis.
function writeClipFormula(row, col, fmt, text, whole = false) {
  if (fmt) (whole ? cfmtApplyWhole : cfmtApplyAt)(row, col, fmt);
  return swbFormulaCommit(row, col, text, { silent: true }) === "ok" ? "ok" : "formula";
}

// Komórka z własnej kopii: najpierw format (Cofnij łapie stan „przed” przy pierwszym dotyku),
// potem wartość wprost — bez przepuszczania tekstu z ekranu przez parser. whole = format jednej komórki na całe scalenie.
function writeClipCell(model, row, col, src, raw, withFormat, whole = false) {
  if (!src) return writeCellFromInput(model, row, col, SWB_CODE_RE.test(raw.trim()) ? `'${raw.trim()}` : raw);
  if (!row || row.isLongViewRow || !Number.isFinite(row.rowIndex0)) return "skip";
  if (col < 0 || col >= model.headers.length) return "skip";
  if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) return "skip";
  if (withFormat && src.fmt) (whole ? cfmtApplyWhole : cfmtApplyAt)(row, col, src.fmt);
  const val = src.val ? { ...src.val, value: src.val.value instanceof Date ? new Date(src.val.value.getTime()) : src.val.value } : null;
  updateSheetCell(row.rowIndex0, col, val);
  const newVal = val ? val.value : null;
  if (Array.isArray(row.values)) row.values[col] = newVal;
  if (Array.isArray(row.rawValues) && row.rawValues !== row.values) row.rawValues[col] = newVal;
  if (Array.isArray(row.display)) row.display[col] = newVal == null ? "" : toDisplay(newVal);
  if (typeof cfmtRefreshDisplay === "function") cfmtRefreshDisplay(row, col);
  return "ok";
}

// ── Wypełnianie zakresu ─────────────────────────────────────────────────────
//
// To jest odpowiedź na „szybciej wpiszę tę datę piąty raz, niż ją skopiuję": zaznaczasz
// zakres, jedno tapnięcie i pierwsza komórka rozlewa się na resztę. Nie dotyka schowka
// systemowego, więc nie ma tu żadnej zgody do wyklikania i nic nie może odmówić.
function fillSelection(direction) {
  // Kopia jak Ctrl+D / Ctrl+R w Excelu (autofill.js): zakres → pierwszy wiersz/kolumna
  // rozlewa się na resztę; jeden wiersz (albo komórka) → kopia wiersza nad zaznaczeniem.
  // Wcześniej kopia szła przez tekst (cellEditString → parser), więc tekst „007” wracał
  // jako liczba 7, a kwota/procent traciły format.
  return swbFillCopy(direction);
}

// Podświetla prostokąt zaznaczenia: wypełnienie + obwódkę całego zakresu
// (klasy krawędziowe na komórkach brzegowych — jak w Arkuszach Google).
function syncRangeHighlightInDom() {
  // uchwyt wypełniania idzie za zaznaczeniem (autofill.js)
  if (typeof swbFillHandleSync === "function") swbFillHandleSync();
  if (swbCutSource) syncCutMarksInDom(); // przerywana ramka wyciętego bloku przeżywa render
  if (typeof swbMoveCells !== "undefined" && swbMoveCells.active) swbMoveCells.place();
  tableEl
    .querySelectorAll("tr[data-row-key] > td.cell-in-range")
    .forEach((c) => c.classList.remove(...RANGE_EDGE_CLASSES));
  const rect = getSelectionRectangle();
  if (!rect || (rect.rowCount === 1 && rect.colCount === 1)) {
    // brak zakresu → pełne podświetlenie wiersza fokusu wraca do normy
    tbodyEl.classList.remove("has-cell-range");
    syncSelectionHeadersInDom(rect, null);
    return;
  }
  // jest zakres → stłum pas wiersza fokusu, by nie kolidował z prostokątem zaznaczenia
  tbodyEl.classList.add("has-cell-range");
  // Nowy silnik: zakres może liczyć tysiące wierszy, a w DOM jest tylko okno — idziemy
  // po narysowanych wierszach zamiast szukać każdego wiersza zakresu osobno.
  const virtual = typeof swbVirt !== "undefined" && swbVirt.isActive() && (rect.model.base || rect.model) === currentDisplayModel;
  const targets = [];
  if (virtual) {
    // narysowane wiersze: nad nagłówkiem (zawsze w DOM) + okno nowego silnika
    /** @type {NodeListOf<HTMLElement>} */ (tableEl.querySelectorAll("tr[data-row-key]")).forEach((tr) => {
      const r = swbSelIndexOfKey(rect.model, tr.dataset.rowKey);
      if (r >= rect.rowStart && r <= rect.rowEnd) targets.push([r, tr]);
    });
  } else {
    for (let r = rect.rowStart; r <= rect.rowEnd; r++) {
      const row = rect.model.rows[r];
      if (!row) continue;
      const tr = tableEl.querySelector(`tr[data-row-key="${CSS.escape(getRowSelectionKey(row))}"]`);
      if (tr) targets.push([r, tr]);
    }
  }
  for (const [r, tr] of targets) {
    for (let c = rect.colMin; c <= rect.colMax; c++) {
      const td = tr.querySelector(`td[data-col-index="${c}"]`);
      if (!td) continue; // komórka pokryta przez scalenie: jego obwódkę niesie komórka z lewego górnego rogu
      td.classList.add("cell-in-range");
      if (r === rect.rowStart) td.classList.add("range-edge-top");
      if (r + td.rowSpan - 1 >= rect.rowEnd) td.classList.add("range-edge-bottom");
      if (c === rect.colMin) td.classList.add("range-edge-left");
      if (c + td.colSpan - 1 >= rect.colMax) td.classList.add("range-edge-right");
      // komórka aktywna (kotwica) — w Excelu zostaje niezabarwiona wewnątrz zakresu
      if (c === focusedCellState.colIndex0 && tr.dataset.rowKey === focusedCellState.rowKey) td.classList.add("range-anchor");
    }
  }
  syncSelectionHeadersInDom(rect, targets);
}

// Podświetlone nagłówki zaznaczenia: numer wiersza (td.row-head) i litera kolumny
// (th.guide-cell) aktywnej komórki/zakresu. Pamiętamy, co zaznaczyliśmy ostatnio, i ruszamy
// wyłącznie różnicę — bez przeszukiwania tabeli przy każdym ruchu strzałką (iPhone, długie
// arkusze). Kolumna tylko przy zaznaczeniu na poziomie komórki: zaznaczony wiersz to cały wiersz.
let _hdrSelEls = new Set();
function syncSelectionHeadersInDom(rect, rangeRows) {
  const next = new Set();
  const blank = swbBlankHeaderHere();
  if (blank) next.add(swbHeaderTh(blank.col));
  next.delete(null);
  if (focusedCellState) {
    if (rangeRows) {
      for (const [, tr] of rangeRows) {
        const head = tr.cells[0];
        if (head && head.classList.contains("row-head")) next.add(head);
      }
    } else {
      const tr = /** @type {HTMLTableRowElement | null} */ (findFocusedRowElement());
      const head = tr && tr.cells[0];
      if (head && head.classList.contains("row-head")) next.add(head);
    }
    const guide = (rect || isCellSelectionMode()) && theadEl ? /** @type {HTMLTableRowElement | null} */ (theadEl.querySelector("tr.guide-row")) : null;
    if (guide) {
      const c0 = rect ? rect.colMin : focusedCellState.colIndex0;
      const c1 = rect ? rect.colMax : c0;
      for (let c = c0; c <= c1; c++) {
        const th = guide.cells[c + 1]; // [0] = narożnik
        if (th) next.add(th);
      }
    }
  }
  _hdrSelEls.forEach((el) => { if (!next.has(el)) el.classList.remove("hdr-sel"); });
  next.forEach((el) => el.classList.add("hdr-sel"));
  _hdrSelEls = next;
}

// Przycisk „Odznacz" (dotykowy zamiennik Esc) — widoczny, gdy jest aktywny
// fokus lub zaznaczenie. Czyści wszystko jednym tapnięciem.
// Tylko po dotyku/rysiku: przy myszy to robi Esc albo klik obok, a przycisk zasłaniał róg tabeli
// (Mateusz, 2026-11-20). Ostatnie urządzenie wskazujące, nie „czy ekran jest dotykowy” — iPad z gładzikiem.
let swbClearFabTouch = false;
document.addEventListener("pointerdown", (e) => { swbClearFabTouch = e.pointerType === "touch" || e.pointerType === "pen"; }, true);
function updateClearSelectionFab() {
  if (!clearSelectionFabEl) return;
  const active = swbClearFabTouch && !!(focusedCellState || selectedCellState);
  clearSelectionFabEl.classList.toggle("is-visible", active);
}

// Dawniej wiersze nad nagłówkiem miały osobne zaznaczenie (pre-active) i trzeba je było
// zdejmować osobno. Teraz to zwykłe focusedCellState („pre:N”), więc „Odznacz” i Esc
// czyszczą je razem ze wszystkim — zostaje tylko zgodność wywołań.
function clearPreActiveCell() { return false; }

// Nagłówki, których sumowanie nie ma sensu (identyfikatory: Nr/ID/LP/kod… oraz lata)
// — pomijamy je w totalach widoku, bo „suma ID/lat" to szum, nie informacja.
// Nagłówek kończący się na „rok” to lata („Rok”, „Data rok”) albo kwoty za rok („Sprzedaż rok”): rozstrzygają liczby.
const SWB_YEAR_END_RE = /\b(rok|year)$/i;
// Lata to prawie same liczby 1900–2100. Jedna odstająca też może być rokiem: dawnym (1895) albo z literówką (20226).
// Pytamy o wszystkie wiersze arkusza, nie o widoczne: filtr nie może zmieniać kwot w lata.
const SWB_YEAR_TYPO_RE = /^(?:[12]\d{3}|(?:19|20)\d{3})$/;
let swbYearMemo = { rows: /** @type {any} */ (null), stamp: -1, map: new Map() };
function swbIsYearColumn(header, rows, col) {
  if (!SWB_YEAR_END_RE.test(String(header || "").trim())) return false;
  if (swbYearMemo.rows !== rows || swbYearMemo.stamp !== sheetDataStamp) swbYearMemo = { rows, stamp: sheetDataStamp, map: new Map() };
  let res = swbYearMemo.map.get(col);
  if (res !== undefined) return res;
  const totals = rows === baseRows ? swbTotalCells() : new Set();
  let years = 0;
  const other = [];
  for (const row of rows) {
    const v = row.values?.[col];
    if (typeof v !== "number" || totals.has(row.rowIndex0 * 16384 + currentStartCol + col)) continue;
    if (Number.isInteger(v) && v >= 1900 && v <= 2100) years += 1; else other.push(v);
  }
  res = other.length <= (years + other.length) * 0.05 || (years > 1 && other.length === 1 && SWB_YEAR_TYPO_RE.test(String(other[0])));
  swbYearMemo.map.set(col, res);
  return res;
}
function isNonSummableHeader(header, years = true) {
  const h = String(header || "").trim().toLowerCase();
  if (!h) return false;
  if (/^(rok|lata|year)\b/.test(h) || (years && SWB_YEAR_END_RE.test(h))) return true;
  return /^(id|nr|nr\.|lp|lp\.|l\.?p\.?|kod|numer|no|nº|#|poz|poz\.)\b/.test(h) || /\bid$/.test(h);
}

// Godzina na zegarze (Od, Do, Wejście): suma nic nie mówi. „Godziny”, „Czas pracy” i reszta się sumują.
const SWB_CLOCK_HEADER_RE = /^(?:od|do|start|stop|koniec|początek|rozpoczęcie|zakończenie|wejście|wyjście|przyjście|godzina|from|to|in|out|end)(?!\p{L})/iu;

// Totale CAŁEGO przefiltrowanego widoku (status bar w stylu ERP): liczba wierszy
// + suma każdej kolumny liczbowej, bez wierszy podsumowań (swbIsTotalCell — „Razem” liczyłoby się drugi raz). Reużywa zmemoizowanych profili kolumn
// (analysis.js: raz na zestaw wierszy, po zmianie danych z krótkim opóźnieniem), więc jest niemal darmowe.
function computeViewTotals() {
  if (!currentHeaders.length || !viewRows.length) return null;
  if (typeof ensureColumnProfilesFresh === "function") ensureColumnProfilesFresh();
  const profiles = Array.isArray(currentColumnProfiles) ? currentColumnProfiles : [];
  // Kryterium liczbowości oparte o DANE, nie o etykietę typu: kolumna jest „miarą",
  // gdy ≥80% niepustych komórek to prawdziwe liczby. (Etykieta type bywa „daty" dla
  // kolumn całkowitych — parseDateFlexible myli gołe liczby z datami 1900.)
  const columns = profiles
    .filter(
      (p) =>
        p &&
        p.numericCount > 0 &&
        p.nonEmpty > 0 &&
        p.numericCount / p.nonEmpty >= 0.8 &&
        !isNonSummableHeader(p.header, swbIsYearColumn(p.header, baseRows, p.colIdx)) &&
        !(p.timeCount && SWB_CLOCK_HEADER_RE.test(String(p.header).trim()))
    )
    .sort((a, b) => a.colIdx - b.colIdx)
    .slice(0, 8) // chronimy pasek przed zalaniem przy arkuszach z wieloma kolumnami liczb
    .map((p) => ({ colIdx: p.colIdx, header: p.header, sum: p.sum, digits: p.digits, time: p.timeCount === p.numericCount }));
  return { rowCount: viewRows.length, columns };
}

function renderCellStatsChips(parts, { animate = true } = {}) {
  const wasHidden = cellStatsBarEl.classList.contains("hidden");
  const canAnimate = animate && !wasHidden;
  /** @type {Map<string, HTMLElement>} */
  const existing = new Map();
  Array.from(cellStatsBarEl.children).forEach((child) => {
    const el = /** @type {HTMLElement} */ (child);
    if (el.dataset && el.dataset.statKey) existing.set(el.dataset.statKey, el);
  });

  /** @type {Set<string>} */
  const keepKeys = new Set();
  const ordered = parts.map((item) => {
    const key = String(item[0]);
    const label = String(item[1]);
    const value = String(item[2]);
    const useNf = item[3] === true;
    const willChange = item[4] === true;
    keepKeys.add(key);

    let chip = existing.get(key);
    let created = false;
    if (!chip) {
      chip = document.createElement("span");
      chip.className = "cell-stat";
      chip.dataset.statKey = key;
      const l = document.createElement("span");
      l.className = "cell-stat-label";
      const v = document.createElement("span");
      v.className = "cell-stat-value";
      chip.append(l, v);
      created = true;
    }
    const lEl = chip.querySelector(".cell-stat-label");
    const vEl = chip.querySelector(".cell-stat-value");
    if (lEl && lEl.textContent !== label) lEl.textContent = label;
    if (vEl) {
      const synced = useNf && typeof SwbNumberFlow !== "undefined"
        && SwbNumberFlow.sync(vEl, value, { animate: canAnimate && !created, willChange });
      if (!synced) vEl.textContent = value;
    }
    return chip;
  });

  // Remove stale chips not in the new set
  Array.from(cellStatsBarEl.children).forEach((child) => {
    const el = /** @type {HTMLElement} */ (child);
    if (!el.dataset || !keepKeys.has(el.dataset.statKey || "")) el.remove();
  });

  // Reorder in place without detaching already-ordered nodes (preserves active WAAPI animations in WebKit)
  let cursor = cellStatsBarEl.firstElementChild;
  for (let i = 0; i < ordered.length; i++) {
    const chip = ordered[i];
    if (chip === cursor) {
      cursor = cursor.nextElementSibling;
    } else {
      cellStatsBarEl.insertBefore(chip, cursor);
    }
  }
  cellStatsBarEl.classList.remove("hidden");
}

// ── Pasek działań na zaznaczeniu (dotyk) ────────────────────────────────────
//
// Po co istnieje: na `pointer: coarse` siatka ma wyłączone zaznaczanie tekstu i callout,
// więc systemowe „Kopiuj/Wklej" z długiego przytrzymania nie ma prawa się pokazać (i nie
// może wrócić — to ono psuło przewijanie palcem na iOS). Bez tego paska na telefonie nie
// da się skopiować komórki w ogóle.
//
// Stoi w NORMALNYM przepływie pod tabelą, nad paskiem statystyk — nie jako pływająca
// nakładka. Dzięki temu nigdy nie zasłania komórek, nie bije się z klawiaturą ekranową
// ani z FAB-ami, i zawsze jest w tym samym miejscu.
const cellActionsEl = document.getElementById("cellActions");
const cellActionsGroupEl = document.getElementById("cellActionsGroup");
const cellActionsToggleEl = /** @type {HTMLButtonElement} */ (document.getElementById("cellActionsToggle"));
const cellActionCopyEl = /** @type {HTMLButtonElement} */ (document.getElementById("cellActionCopy"));
const cellActionPasteEl = /** @type {HTMLButtonElement} */ (document.getElementById("cellActionPaste"));
const cellActionFillDownEl = /** @type {HTMLButtonElement} */ (document.getElementById("cellActionFillDown"));
const cellActionFillRightEl = /** @type {HTMLButtonElement} */ (document.getElementById("cellActionFillRight"));

const cellActionsCoarseMQ = typeof matchMedia === "function" ? matchMedia("(pointer: coarse)") : null;

// Stan zwinięcia jest preferencją URZĄDZENIA, nie pliku — kto raz zwinie pasek, ma go
// zwinięty do odwołania. Osobny klucz, żeby nie mieszać z ustawieniami widoku.
const CELL_ACTIONS_COLLAPSED_KEY = "excel-workbench-cell-actions-collapsed";
// DOMYŚLNIE ZWINIĘTY. Na telefonie liczy się każdy piksel, a większość czasu i tak
// nie kopiuje się komórek — więc startujemy od samej pigułki „Akcje" i to user decyduje,
// kiedy chce więcej. Rozwinięcie też jest zapamiętywane.
let cellActionsCollapsed = (() => {
  try {
    const saved = localStorage.getItem(CELL_ACTIONS_COLLAPSED_KEY);
    return saved === null ? true : saved === "1";
  } catch { return true; }
})();

function setCellActionsCollapsed(next) {
  cellActionsCollapsed = !!next;
  try { localStorage.setItem(CELL_ACTIONS_COLLAPSED_KEY, cellActionsCollapsed ? "1" : "0"); } catch { /* prywatne okno */ }
  updateCellActionBar();
}

function updateCellActionBar() {
  if (!cellActionsEl) return;
  // Wyłączony przełącznikiem (patrz CELL_ACTIONS_ENABLED w core.js) — pasek ma nie
  // istnieć wizualnie, ale cała logika niżej zostaje na miejscu.
  if (!CELL_ACTIONS_ENABLED) {
    cellActionsEl.classList.add("hidden");
    liftFabsAboveActions();
    return;
  }
  const coarse = !!cellActionsCoarseMQ && cellActionsCoarseMQ.matches;
  const hasFocus = !!focusedCellState && !!currentDisplayModel;
  if (!coarse || !workbook || !hasFocus) {
    cellActionsEl.classList.add("hidden");
    liftFabsAboveActions();
    return;
  }
  // W trakcie edycji pasek się chowa: klawiatura ekranowa i tak zjada pół ekranu,
  // a wtedy liczy się widok edytowanej komórki i lista podpowiedzi, nie „Wklej".
  // Sprawdzamy DOM, a nie zmienną z ui-controls.js — moduły to zwykłe skrypty,
  // więc sięganie po cudze `let` zależałoby od kolejności ładowania.
  if (tbodyEl && tbodyEl.querySelector("input.cell-editor")) {
    cellActionsEl.classList.add("hidden");
    liftFabsAboveActions();
    return;
  }
  const wide = currentDisplayModel.mode === "wide";
  const rect = getSelectionRectangle();
  const rowCount = rect ? rect.rowCount : 1;
  const colCount = rect ? rect.colCount : 1;
  const hasRange = rowCount > 1 || colCount > 1;

  cellActionsEl.classList.toggle("is-collapsed", cellActionsCollapsed);
  if (cellActionsGroupEl) cellActionsGroupEl.classList.toggle("hidden", cellActionsCollapsed);
  if (cellActionsToggleEl) {
    cellActionsToggleEl.setAttribute("aria-expanded", cellActionsCollapsed ? "false" : "true");
    cellActionsToggleEl.setAttribute("aria-label", t(cellActionsCollapsed ? "cellActionsExpand" : "cellActionsCollapse"));
    const label = cellActionsToggleEl.querySelector(".ca-toggle-label");
    if (label) label.textContent = t("cellActionsLabel");
    const chev = cellActionsToggleEl.querySelector(".ca-chevron");
    if (chev) chev.textContent = cellActionsCollapsed ? "⌃" : "⌄";
    // Kropka przy zwiniętym pasku: sygnał „jest tu coś więcej dla tego zaznaczenia".
    // Bez niej zwinięty pasek ukrywałby wypełnianie tak skutecznie, że nikt by go nie znalazł.
    cellActionsToggleEl.classList.toggle("has-more", cellActionsCollapsed && wide && hasRange);
  }

  // Etykiety ustawiamy tutaj (a nie w applyStaticTranslations), bo pasek i tak
  // przerysowuje się przy każdej zmianie zaznaczenia — i przy zmianie języka,
  // która woła updateCellStats().
  if (cellActionCopyEl) {
    cellActionCopyEl.querySelector(".ca-label").textContent = t("cellActionCopy");
    cellActionCopyEl.setAttribute("aria-label", t("cellActionCopyAria", { n: rowCount * colCount }));
  }
  if (cellActionPasteEl) {
    cellActionPasteEl.querySelector(".ca-label").textContent = t("cellActionPaste");
    cellActionPasteEl.classList.toggle("hidden", !wide);
  }
  // Wypełnianie pokazujemy DOPIERO, gdy jest co wypełniać — przycisk, który przy
  // jednej komórce tylko tłumaczy się toastem, uczy ignorować pasek.
  // Etykiety wypełniania są SKRÓCONE („w dół" zamiast „Wypełnij w dół"), bo stoją obok
  // strzałki ↓/→, która i tak mówi, o co chodzi — a pasek ma zmieścić się w jednym rzędzie.
  // Pełne brzmienie zostaje w aria-label dla czytnika ekranu.
  if (cellActionFillDownEl) {
    cellActionFillDownEl.querySelector(".ca-label").textContent = t("cellActionFillDownShort");
    cellActionFillDownEl.setAttribute("aria-label", t("cellActionFillDown"));
    cellActionFillDownEl.classList.toggle("hidden", !(wide && rowCount > 1));
  }
  if (cellActionFillRightEl) {
    cellActionFillRightEl.querySelector(".ca-label").textContent = t("cellActionFillRightShort");
    cellActionFillRightEl.setAttribute("aria-label", t("cellActionFillRight"));
    cellActionFillRightEl.classList.toggle("hidden", !(wide && colCount > 1));
  }
  cellActionsEl.classList.remove("hidden");
  if (cellActionsGroupEl) {
    cellActionsGroupEl.classList.toggle(
      "has-overflow",
      cellActionsGroupEl.scrollWidth - cellActionsGroupEl.clientWidth > 4,
    );
  }
  liftFabsAboveActions();
}

// Pasek jest nakładką w lewym dolnym rogu tabeli — dokładnie tam, gdzie stoi FAB wyboru
// arkusza. Odsuwamy więc TYLKO jego, o realną wysokość paska (prawa kolumna FAB-ów ma
// własny róg i zapas `max-width` po stronie CSS).
function liftFabsAboveActions() {
  if (!cellActionsEl) return;
  const host = cellActionsEl.parentElement;
  if (!host) return;
  const visible = !cellActionsEl.classList.contains("hidden");
  const h = visible ? cellActionsEl.offsetHeight + 8 : 0;
  host.style.setProperty("--cell-actions-h", `${h}px`);

  // Pasek jest pozycjonowany względem SEKCJI, ale ma siedzieć w dolnym rogu SIATKI.
  // Bez tej korekty lądował na pasku statystyk („Σ Długość …" — widać było na iPhonie).
  // Liczymy odstęp od dołu sekcji do dołu okna tabeli, czyli wysokość wszystkiego,
  // co jest pod siatką (pasek przewijania + statystyki + zakładki arkuszy).
  if (!visible || !tableWrapEl) return;
  const hostRect = host.getBoundingClientRect();
  const wrapRect = tableWrapEl.getBoundingClientRect();
  const bottom = Math.max(8, Math.round(hostRect.bottom - wrapRect.bottom) + 10);
  cellActionsEl.style.bottom = `${bottom}px`;
}

if (cellActionsToggleEl) {
  cellActionsToggleEl.addEventListener("click", () => setCellActionsCollapsed(!cellActionsCollapsed));
}
if (cellActionCopyEl) cellActionCopyEl.addEventListener("click", () => { copySelectionToClipboard(); });
if (cellActionPasteEl) cellActionPasteEl.addEventListener("click", () => { pasteClipboardToSelection(); });
if (cellActionFillDownEl) cellActionFillDownEl.addEventListener("click", () => fillSelection("down"));
if (cellActionFillRightEl) cellActionFillRightEl.addEventListener("click", () => fillSelection("right"));

function updateCellStats() {
  if (typeof sheetEditUi !== "undefined") sheetEditUi.sync(); // pasek formuły + stan przycisków formatu
  updateClearSelectionFab();
  if (typeof updateUndoButtons === "function") updateUndoButtons(); // nowy plik → chowa stare Cofnij
  updateCellActionBar();
  renderCellStats();
  if (typeof swbCfRulesUi !== "undefined") swbCfRulesUi.sync(); // zakres nowej reguły kolorów
  if (typeof swbChartsUi !== "undefined") swbChartsUi.sync(); // zakres nowego wykresu, filtr i sortowanie
}

// Sam pasek liczb — bez paska formuły i przycisków, więc bezpieczny także w trakcie pisania (analysis.js).
function renderCellStats() {
  if (!cellStatsBarEl) return;
  const rect = getSelectionRectangle();
  const hasRange = rect && !(rect.rowCount === 1 && rect.colCount === 1);

  // 1) Zaznaczony zakres (>1 komórki) → statystyki zaznaczenia (jak w Excelu).
  if (hasRange) {
    const stats = computeSelectionStats(rect);
    if (stats && stats.cellCount > 0) {
      /** @type {Array<[string, string, string, boolean, boolean]>} */
      const parts = [
        ["range", t("cellStatsRange"), `${rect.rowCount}×${rect.colCount}`, false, false],
        ["count", t("cellStatsCount"), formatStatNumber(stats.cellCount), true, false],
      ];
      if (stats.numericCount > 0) {
        // godziny zmieszane z liczbami: suma i średnia jak w Excelu, w dobach (12:00 = 0,5)
        const show = (/** @type {number} */ n, /** @type {boolean} */ time, digits = 6) => (time ? swbTimeText(n) : formatStatNumber(n, digits));
        parts.push(["sum", t("cellStatsSum"), show(stats.sum, stats.time, stats.digits), !stats.time, true]);
        parts.push(["avg", t("cellStatsAvg"), show(stats.avg, stats.time), !stats.time, true]);
        parts.push(["min", t("cellStatsMin"), show(stats.min, stats.minTime), !stats.minTime, false]);
        parts.push(["max", t("cellStatsMax"), show(stats.max, stats.maxTime), !stats.maxTime, false]);
      }
      const modeChanged = cellStatsBarEl.classList.contains("view-totals");
      cellStatsBarEl.classList.remove("view-totals");
      renderCellStatsChips(parts, { animate: !modeChanged });
      if (modeChanged) cellStatsBarEl.scrollLeft = 0; // inne liczby niż przed chwilą — czytamy od pierwszej
      return;
    }
  }

  // 2) Brak zaznaczenia → SUMY kolumn-miar całego przefiltrowanego widoku.
  // (Liczby wierszy NIE dublujemy — pokazuje ją już górna pigułka statusu nad tabelą.)
  const totals = computeViewTotals();
  if (!totals || !totals.columns.length) {
    cellStatsBarEl.classList.add("hidden");
    cellStatsBarEl.classList.remove("view-totals");
    cellStatsBarEl.replaceChildren();
    return;
  }
  /** @type {Array<[string, string, string, boolean, boolean]>} */
  const parts = totals.columns.map((col, idx) => [`tot:${col.colIdx ?? idx}:${col.header}`, `Σ ${col.header}`, col.time ? swbTimeText(col.sum) : formatStatNumber(col.sum, col.digits), idx < 4 && !col.time, idx < 2]);
  const modeChanged = !cellStatsBarEl.classList.contains("view-totals");
  cellStatsBarEl.classList.add("view-totals");
  renderCellStatsChips(parts, { animate: !modeChanged });
  if (modeChanged) cellStatsBarEl.scrollLeft = 0;
}

function shouldIgnoreTableArrowNavigation() {
  const active = /** @type {HTMLElement | null} */ (document.activeElement);
  if (!active) return false;
  const tag = String(active.tagName || "").toLowerCase();
  return active.isContentEditable || ["input", "textarea", "select", "button"].includes(tag);
}

function getAggregationSourceRows(scopeMode) {
  return scopeMode === "all" ? baseRows.slice() : viewRows.slice();
}

function getAggregationHeaderCandidateRows() {
  const candidates = new Set([currentHeaderRow]);
  currentSections.forEach((section) => {
    if (section?.action === "set-header" && Number.isFinite(section.headerRow)) {
      candidates.add(section.headerRow);
    }
  });
  for (let row = Math.max(1, currentHeaderRow - 3); row <= currentHeaderRow + 4; row++) {
    candidates.add(row);
  }
  return Array.from(candidates)
    .filter((row) => Number.isFinite(row) && row > 0)
    .sort((a, b) => a - b);
}

// Autodetekcja wiersza nagłówka sprawdza ~8 kandydatów, a dla każdego robiła pełny
// buildRows() + detectRepeatingBlocks() na całym arkuszu — i powtarzała to przy KAŻDYM
// renderze panelu agregacji, czyli także po każdym filtrze i sortowaniu.
// Wynik zależy wyłącznie od (arkusz, wiersz nagłówka, język wyświetlania dat) i pokolenia
// danych, więc trzymamy go w cache. Filtrowanie zakresu (scopeMode) zostaje poza cache.
let _headerScanCache = new Map();
let _headerScanCacheStamp = -1;
let _headerScanCacheLang = null;

// PAMIĘĆ: jeden wpis to PEŁNA kopia arkusza (wszystkie wiersze × kolumny). Autodetekcja
// sprawdza ~8 kandydatów na wiersz nagłówka, więc bez limitu cache trzymał 6–8 kopii
// naraz — zmierzone: +17 MB na pliku 563×33, czyli przy dużym arkuszu setki megabajtów
// i pewna zadyszka telefonu. Trzymamy więc tylko kilka NAJŚWIEŻSZYCH wpisów (LRU);
// werdykt autodetekcji i tak jest osobno zapamiętany, więc ponowne renderowanie panelu
// pyta zwykle o jeden wiersz nagłówka.
const HEADER_SCAN_CACHE_LIMIT = 3;

function getCachedHeaderRowScan(sheet, headerRow) {
  const lang = typeof currentLang === "string" ? currentLang : "";
  const stamp = typeof sheetDataStamp === "number" ? sheetDataStamp : 0;
  if (_headerScanCacheStamp !== stamp || _headerScanCacheLang !== lang) {
    _headerScanCache = new Map();
    _headerScanCacheStamp = stamp;
    _headerScanCacheLang = lang;
  }
  const key = `${currentSheetName}\u001f${headerRow}`;
  const hit = _headerScanCache.get(key);
  if (hit) {
    // odśwież pozycję w kolejce LRU (Map pamięta kolejność wstawiania)
    _headerScanCache.delete(key);
    _headerScanCache.set(key, hit);
    return hit;
  }

  const data = buildRows(sheet, headerRow, workbook);
  const groups = detectRepeatingBlocks(sheet, headerRow, data);
  const entry = { data, group: Array.isArray(groups) && groups.length ? groups[0] : null };
  _headerScanCache.set(key, entry);
  while (_headerScanCache.size > HEADER_SCAN_CACHE_LIMIT) {
    const oldest = _headerScanCache.keys().next().value;
    _headerScanCache.delete(oldest);
  }
  return entry;
}

function getAggregationHeaderSourceData(headerRow = currentHeaderRow, scopeMode = aggregationWorkbenchState.scopeMode) {
  if (!workbook || !currentSheetName || headerRow === currentHeaderRow) {
    return {
      headerRow: currentHeaderRow,
      rows: getAggregationSourceRows(scopeMode),
      headers: currentHeaders.slice(),
      startCol: currentStartCol,
      group: getActiveRepeatingGroup(),
      longAvailable: canUseLongView(),
      helperMode: false,
    };
  }

  const sheet = workbook.Sheets[currentSheetName];
  if (!sheet) {
    return {
      headerRow: currentHeaderRow,
      rows: getAggregationSourceRows(scopeMode),
      headers: currentHeaders.slice(),
      startCol: currentStartCol,
      group: getActiveRepeatingGroup(),
      longAvailable: canUseLongView(),
      helperMode: false,
    };
  }

  try {
    const { data, group } = getCachedHeaderRowScan(sheet, headerRow);
    const rows = markSubheaderRows(data.rows.slice(), data.merges);
    const visibleRowIndexes = scopeMode === "filtered"
      ? new Set(viewRows.map((row) => row.rowIndex0))
      : null;
    const scopedRows = visibleRowIndexes
      ? rows.filter((row) => visibleRowIndexes.has(row.rowIndex0))
      : rows;
    return {
      headerRow,
      rows: scopedRows,
      headers: data.headers.slice(),
      startCol: data.startCol || 0,
      group,
      longAvailable: !!(group && Array.isArray(group.blocks) && group.blocks.length >= 2),
      helperMode: headerRow !== currentHeaderRow,
    };
  } catch {
    return {
      headerRow: currentHeaderRow,
      rows: getAggregationSourceRows(scopeMode),
      headers: currentHeaders.slice(),
      startCol: currentStartCol,
      group: getActiveRepeatingGroup(),
      longAvailable: canUseLongView(),
      helperMode: false,
    };
  }
}

function collectAggregationContextForHeaderRow(headerRow, sourceMode = aggregationWorkbenchState.sourceMode, scopeMode = aggregationWorkbenchState.scopeMode) {
  const source = getAggregationHeaderSourceData(headerRow, scopeMode);
  source.rows = source.rows.filter((row) => !swbIsTotalRow(row, source.startCol)); // „Razem” to nie rekord
  const normalizedSource = sourceMode === "auto"
    ? (source.longAvailable ? "long" : "wide")
    : sourceMode;
  const model = normalizedSource === "long" && source.longAvailable
    ? buildLongViewModelFromRows(source.rows, source.group, {
      headers: source.headers,
      headerRow: source.headerRow,
      startCol: source.startCol,
    })
    : buildWideDisplayModelFromRows(source.rows, {
      headers: source.headers,
      headerRow: source.headerRow,
      startCol: source.startCol,
    });
  const profiles = collectAggregationProfiles(model);
  const groupOptions = resolveAggregationGroupOptions(profiles);
  const measures = detectAggregationMeasureCandidates(model, profiles);
  return {
    ...source,
    model,
    profiles,
    groupOptions,
    measures,
    resolvedSourceMode: normalizedSource,
  };
}

function scoreAggregationContext(context) {
  if (!context?.model?.rows?.length) return -1;
  const dateRangeBonus = context.measures.some((candidate) => candidate.measureType === "date_range") ? 30 : 0;
  const textGroupBonus = context.groupOptions.some((option) => /\b(imie|nazwisko|osoba|pracownik|owner|assignee)\b/.test(normalizeAnalysisKey(option.label))) ? 12 : 0;
  const currentHeaderBonus = context.headerRow === currentHeaderRow ? 4 : 0;
  return (context.groupOptions.length * 8)
    + (context.measures.length * 10)
    + dateRangeBonus
    + textGroupBonus
    + currentHeaderBonus
    + Math.min(context.model.rows.length, 500) * 0.02;
}

function isValidAggregationHeaderRow(headerRow) {
  if (!Number.isFinite(headerRow) || headerRow < 1) return false;
  if (!workbook || !currentSheetName) return false;
  const sheet = workbook.Sheets[currentSheetName];
  if (!sheet) return false;
  try {
    const data = buildRows(sheet, headerRow, workbook);
    return Array.isArray(data?.headers) && data.headers.length > 0 && Array.isArray(data?.rows) && data.rows.length > 0;
  } catch {
    return false;
  }
}

function getDisplayModel() {
  if (tableViewMode === "long" && canUseLongView()) {
    return buildLongViewModel();
  }
  return buildWideDisplayModel();
}

// Edycja nie przestawia wierszy, jak w Excelu (sortowanie jest jednorazowe). Dawniej każdy render
// sortował od nowa: po „Wyczyść” w arkuszu posortowanym po Statusie puste wiersze uciekały na koniec,
// a na ich miejsce wjeżdżały kolejne „Nie zaczęte” (wyglądało, jakby część się nie wyczyściła).
// Pierwsza zmiana komórki w wierszach danych (undoCaptureCell) zapamiętuje kolejność widoku; render
// trzyma ją, dopóki user nie posortuje ponownie (sortRows), nie zmieni reguł sortowania albo zestawu
// wierszy (filtr, arkusz, wczytanie — nowa tablica viewRows). Odświeżenie danych bez nowego
// sortowania (swbRefreshRows w workbook.js) przenosi pamięć na nową tablicę.
// Pamięć trzyma rowIndex0 (tylko widok „wide”, gdzie jest unikalny i nie zmienia się po edycji).
/** @type {{ src: any[], sig: string, pos: Map<number, number> } | null} */
let swbRowOrderHold = null; // { src: viewRows, sig, pos: Map(rowIndex0 → pozycja) }
function swbHoldRowOrder() {
  const m = currentDisplayModel;
  if (!multiSortState.length || !m || m.mode !== "wide" || !Array.isArray(m.rows)) return;
  if (swbRowOrderHold && swbRowOrderHold.src === viewRows) return; // wołane na każdą komórkę — tanio (reguły sprawdza render)
  const sig = JSON.stringify(multiSortState);
  const pos = new Map();
  m.rows.forEach((r, i) => pos.set(r.rowIndex0, i));
  swbRowOrderHold = { src: viewRows, sig, pos };
}

// Wiersze w zapamiętanej kolejności, bez sortowania: każdy wiersz trafia na swoją pozycję (O(n)).
// Wiersze spoza pamięci idą na koniec, posortowane regułami: to szkice z „Nowy wiersz” (row-grow.js),
// wiersze z rozlania formuł i nowe wiersze pod danymi — wszystkie leżą pod danymi, więc koniec jest
// ich miejscem i w kolejności z pliku. Szkic usunięty i dodany ponownie ma ten sam rowIndex0, a jego
// zapamiętana pozycja i tak była ostatnia.
function swbRowsInHeldOrder(rows, headers, pos) {
  const slots = new Array(pos.size);
  const extra = [];
  for (const row of rows) {
    const p = pos.get(row.rowIndex0);
    if (p === undefined || slots[p]) extra.push(row);
    else slots[p] = row;
  }
  sortRowsForHeaders(extra, headers);
  for (const row of extra) if (!pos.has(row.rowIndex0)) pos.set(row.rowIndex0, pos.size); // od teraz mają swoje miejsce: następny render ich nie zamieni
  const out = [];
  for (const row of slots) if (row) out.push(row);
  for (const row of extra) out.push(row);
  return out;
}

// Układ widoku z ostatniego renderu. Ta sama tablica viewRows i te same reguły sortowania bez
// sortRows() pomiędzy = przebudowa tego samego układu (edycja, Wyczyść, Wklej, Wypełnij, przeliczenie,
// swbRefreshRows): przewinięcie zostaje (renderTable). Sortowanie, zmiana reguł i filtr (nowa viewRows)
// wracają na górę, jak przed pamięcią kolejności.
/** @type {{ src: any[] | null, sig: string, resorted: boolean }} */
let swbViewLayout = { src: null, sig: "", resorted: false };

function renderActiveTable() {
  if (swbHoldRedraw("table")) return; // ktoś pisze w komórce: narysuje się po wpisie (ui-controls.js)
  dcRefresh(); // przebudowane wiersze nie mają jeszcze kolumn wyliczanych
  const before = currentDisplayModel?.rows;
  currentDisplayModel = getDisplayModel();
  const layoutSig = JSON.stringify(multiSortState);
  currentDisplayModel.keepScroll = swbViewLayout.src === viewRows && swbViewLayout.sig === layoutSig && !swbViewLayout.resorted;
  swbViewLayout = { src: viewRows, sig: layoutSig, resorted: false };
  const hold = swbRowOrderHold;
  if (hold && (hold.src !== viewRows || hold.sig !== JSON.stringify(multiSortState) || currentDisplayModel.mode !== "wide")) swbRowOrderHold = null;
  if (swbRowOrderHold) currentDisplayModel.rows = swbRowsInHeldOrder(currentDisplayModel.rows, currentDisplayModel.headers, swbRowOrderHold.pos);
  else sortRowsForHeaders(currentDisplayModel.rows, currentDisplayModel.headers);
  // inne wiersze albo inna kolejność niż przed chwilą (filtr, szukanie, sortowanie) — od góry listy (renderTable)
  const rows = currentDisplayModel.rows;
  currentDisplayModel.toTop = !currentDisplayModel.keepScroll && !!before
    && (before.length !== rows.length || before.some((r, i) => r.rowIndex0 !== rows[i].rowIndex0));
  // sam widok też ma być w szkicu: nagłe zamknięcie po filtrowaniu nie wysyła „ukryto stronę” (bez zmian w pliku nic nie robi)
  if (!currentDisplayModel.keepScroll && typeof swbDrafts !== "undefined") swbDrafts.save();
  swbDropWidenedRange();
  const doRender = () => renderTable(currentDisplayModel);
  if (flipNextRender) {
    flipNextRender = false;
    flipRows(doRender); // wiersze dojeżdżają na nowe pozycje / wchodzą fade+slide (FLIP)
  } else {
    doRender();
  }
  if (swbMenuGuard && !swbMenuGuard.same()) swbMenuGuard.close(); // menu mówi o wierszach, których widok już tak nie pokazuje
  updateWideLongToggle();
  if (typeof sheetEditUi !== "undefined") sheetEditUi.sync(); // paski edycji: pokaż po wczytaniu, odśwież po zmianie
  if (typeof swbNotesSyncFilterUi === "function") swbNotesSyncFilterUi(); // notatki w panelu filtrów (arkusz mógł się zmienić)
}

function updateSortControls() {
  if (!resetSortBtn) return;
  normalizeSortState();
  const active = multiSortState.length > 0;
  resetSortBtn.classList.toggle("hidden", !active);
  resetSortBtn.setAttribute("aria-hidden", active ? "false" : "true");
  renderSortRules();
  if (typeof renderActiveFilters === "function") renderActiveFilters(); // chip „sortowanie: … ×”
}

function toPixelWidth(meta) {
  if (!meta || typeof meta !== "object") return null;
  if (Number.isFinite(meta.wpx)) return Math.max(40, Math.round(meta.wpx));
  if (Number.isFinite(meta.wch)) return Math.max(40, Math.round(meta.wch * 8 + 16));
  if (Number.isFinite(meta.width)) return Math.max(40, Math.round(meta.width * 7 + 8));
  return null;
}

// Gęstość wierszy to skala ekranu, jak powiększenie: wysokości z pliku i przeciągnięte trzymamy w miarze
// pliku, a na ekranie mnożymy. Dlatego wyższe wiersze zostają proporcjonalnie wyższe, a zapis nic o niej nie wie.
// Wiersze bez ustalonej wysokości dostają to samo z odstępów w CSS (:root[data-density]).
const DENSITY_SCALE = { standard: 1, compact: 0.82 };
const DENSITY_SCALE_COMFORTABLE = 1.4; // Wygodna = brak data-density
function swbRowScale() {
  const zoom = (typeof zoomLevelEl !== "undefined" && zoomLevelEl && parseFloat(zoomLevelEl.value)) || 1;
  const density = document.documentElement.dataset.density;
  const factor = zoom * (DENSITY_SCALE[density] || DENSITY_SCALE_COMFORTABLE);
  if (density !== "compact") return { factor, min: 0 };
  // Kompaktowa: nie niżej niż linia tekstu (1 em, app.css) i ramka, inaczej model wysokości rozjeżdża się z ekranem
  const font = (isExcelLayoutEnabled() && workbook && getWorkbookDefaultFontSize(workbook)) || 12.5;
  return { factor, min: Math.ceil(font * zoom) + 1 };
}
const swbScaleRowPx = (px, scale) => Math.max(scale.min, Math.round(px * scale.factor));

// Ustalona wysokość wiersza na ekranie (0 = brak): przeciągnięta > „Wysokość wierszy (px)” > własna z pliku.
// Pole „Wysokość wierszy (px)” to wprost piksele ekranu, więc bez skali.
function swbFixedRowHeight(row, useExcelLayout, scale = swbRowScale()) {
  const manual = manualRowHeights[row.rowIndex0];
  if (manual) return swbScaleRowPx(manual, scale);
  if (manualRowHeightAll > 0) return manualRowHeightAll;
  const own = useExcelLayout ? toPixelHeight(currentSheetRowHeights[row.rowIndex0]) : 0;
  return own ? swbScaleRowPx(own, scale) : 0;
}

// Wysokość wiersza bez własnej w pliku (Wymiary z Excela): domyślna arkusza
// (<sheetFormatPr defaultRowHeight>) — Excel tak rysuje wiersze bez „ht” („bazy” od wiersza 24:
// 14 pt, a apka dawała ~31 px). Wiersz z tekstem w kilku liniach Excel by dopasował — tu też.
function excelFileRowHeight(row) {
  const pt = typeof currentSheetDefaultRowPt === "number" ? currentSheetDefaultRowPt : 0;
  if (!(pt > 0)) return 0;
  // Nowy silnik (przewijanie wirtualne) też dostaje tę wysokość (2026-11-02): traktuje ją jak szacunek
  // i mierzy narysowane wiersze (swbFixedRowHeight bierze tylko WŁASNE wysokości z pliku).
  if (Array.isArray(row.display) && row.display.some((d) => typeof d === "string" && d.includes("\n"))) return 0;
  return swbScaleRowPx(Math.max(ROW_MIN_PX, (pt * 96) / 72), swbRowScale());
}

// Najniższy wiersz: tak samo przy przeciąganiu i po wczytaniu, inaczej wiersz ściągnięty niżej po powrocie na arkusz odskakiwał.
const ROW_MIN_PX = 18;
function toPixelHeight(meta) {
  if (!meta || typeof meta !== "object") return null;
  if (Number.isFinite(meta.hpx)) return Math.max(ROW_MIN_PX, meta.hpx);
  if (Number.isFinite(meta.hpt)) return Math.max(ROW_MIN_PX, (meta.hpt * 96) / 72);
  return null;
}

// Wysokość wiersza ustalona (z pliku, ręczna, „wszystkie wiersze”) jest DOKŁADNA, jak w Excelu: --row-h
// ucina zawinięty tekst (.wrap-clip), bo sama komórka <td> rosłaby z treścią. Bez niej wiersz się dopasowuje.
function setRowFixedHeight(tr, px) {
  tr.style.height = px ? `${px}px` : "";
  if (px) tr.style.setProperty("--row-h", `${px}px`);
  else tr.style.removeProperty("--row-h");
}

// „Zawijaj tekst” jak w Excelu (wyrocznia 2026-12-15): zawija się tylko tekst — liczba, data i PRAWDA/FAŁSZ
// nigdy (za wąskie pokazują ###, cell-spill.js). Zawinięty tekst siedzi w bloku ucinanym do --row-h.
function applyExcelWrap(td, value, clip) {
  if (typeof value !== "string") { td.classList.remove("cell-wrap"); return; }
  td.classList.add("cell-wrap");
  if (!clip || td.querySelector(".wrap-clip")) return;
  const box = document.createElement("div");
  box.className = "wrap-clip";
  box.append(...td.childNodes);
  td.appendChild(box);
}

function normalizeHexColor(input) {
  if (!input) return null;
  const raw = String(input).replace(/^#/, "").trim();
  if (/^[A-Fa-f0-9]{8}$/.test(raw)) return `#${raw.slice(2)}`;
  if (/^[A-Fa-f0-9]{6}$/.test(raw)) return `#${raw}`;
  if (/^[A-Fa-f0-9]{3}$/.test(raw)) return `#${raw[0]}${raw[0]}${raw[1]}${raw[1]}${raw[2]}${raw[2]}`;
  return null;
}

// Legacy 56-kolorowa paleta indeksowana Excela (color indexed="N").
// 64/65 = automatyczny foreground/background → null (traktujemy jak domyślny).
const INDEXED_COLORS = [
  "#000000","#FFFFFF","#FF0000","#00FF00","#0000FF","#FFFF00","#FF00FF","#00FFFF",
  "#000000","#FFFFFF","#FF0000","#00FF00","#0000FF","#FFFF00","#FF00FF","#00FFFF",
  "#800000","#008000","#000080","#808000","#800080","#008080","#C0C0C0","#808080",
  "#9999FF","#993366","#FFFFCC","#CCFFFF","#660066","#FF8080","#0066CC","#CCCCFF",
  "#000080","#FF00FF","#FFFF00","#00FFFF","#800080","#800000","#008080","#0000FF",
  "#00CCFF","#CCFFFF","#CCFFCC","#FFFF99","#99CCFF","#FF99CC","#CC99FF","#FFCC99",
  "#3366FF","#33CCCC","#99CC00","#FFCC00","#FF9900","#FF6600","#666699","#969696",
  "#003366","#339966","#003300","#333300","#993300","#993366","#333399","#333333",
  null, null,
];

// Domyślna paleta motywu Office (2013+). Indeksy jak w atrybucie color theme="N":
// 0/1 (tło1/tekst1) są zamienione względem clrScheme — zgodnie z tym, co pokazuje Excel.
const THEME_COLORS = [
  "#FFFFFF", "#000000", "#E7E6E6", "#44546A",
  "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000",
  "#5B9BD5", "#70AD47", "#0563C1", "#954F72",
];

// Tint motywu wg OOXML: modyfikuje LUMINANCJĘ w HSL (nie per-kanał).
// Paleta motywu Z PLIKU (xl/theme/theme1.xml → SheetJS wb.Themes). Sztywna THEME_COLORS to
// Office 2013–2022; Excel od 2023 ma inną (akcent 1 #156082 zamiast #4472C4), więc kolory
// motywu z nowszych plików wychodziły inne niż w Excelu. Kolejność indeksów Excela:
// 0 lt1, 1 dk1, 2 lt2, 3 dk2 (jasne/ciemne zamienione względem XML), 4–9 akcenty, 10–11 linki.
const _themePaletteCache = new WeakMap();
function swbThemeColors(wb) {
  if (!wb || typeof wb !== "object") return THEME_COLORS;
  if (_themePaletteCache.has(wb)) return _themePaletteCache.get(wb);
  const scheme = wb.Themes && wb.Themes.themeElements && wb.Themes.themeElements.clrScheme;
  let out = THEME_COLORS;
  if (Array.isArray(scheme) && scheme.length >= 10) {
    const byName = {};
    scheme.forEach((c) => { if (c && c.name) byName[c.name] = normalizeHexColor(c.rgb); });
    const order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    out = order.map((n, i) => byName[n] || THEME_COLORS[i]);
  }
  _themePaletteCache.set(wb, out);
  return out;
}

function applyColorTint(hex, tint) {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex || "");
  if (!m || !tint) return hex;
  const num = parseInt(m[1], 16);
  let r = ((num >> 16) & 255) / 255;
  let g = ((num >> 8) & 255) / 255;
  let b = (num & 255) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0, l = (max + min) / 2;
  const d = max - min;
  if (d !== 0) {
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  l = Math.min(1, Math.max(0, l));
  let R, G, B;
  if (s === 0) { R = G = B = l; }
  else {
    const hue2rgb = (p, q, t) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    R = hue2rgb(p, q, h + 1 / 3); G = hue2rgb(p, q, h); B = hue2rgb(p, q, h - 1 / 3);
  }
  const toHex = (v) => Math.round(v * 255).toString(16).padStart(2, "0");
  return `#${toHex(R)}${toHex(G)}${toHex(B)}`;
}

// Rozwiązuje kolor węzła stylu. Przy podanym `resolveTheme` obsługuje też
// color indexed="N" oraz color theme="N" (+ tint) — Excel tak zwykle zapisuje
// kolory czcionek. Bez flagi: tylko rgb/auto (jak dotąd — dla teł/obramowań).
// Czy kolor (hex) jest jasny — do decyzji, czy pod zaznaczeniem wiersza zamienić tekst
// na czytelny (var(--ink)). Próg na percepcyjnej luminancji.
function isLightColor(hex) {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex || "");
  if (!m) return false;
  const n = parseInt(m[1], 16);
  const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) > 165;
}

// Wstawia nową liczbę w PROSTY format z pamięci (np. „47 d" → „50 d", „12 dni", „5 zł").
// Zwraca null dla formatów złożonych (np. daty „2026-06-07") — wtedy nie nadpisujemy.
function reuseNumberFormat(cachedW, num) {
  if (cachedW == null || cachedW === "") return String(num);
  const m = /^(\D{0,3})(-?\d+(?:[.,]\d+)?)(\s*\D{0,5})$/.exec(String(cachedW));
  if (!m) return null;
  return m[1] + num + m[3];
}

// `wb` = skoroszyt, z którego motywu jest kolor; w trakcie wczytywania podaje się nowy, bo `workbook` to jeszcze poprzedni plik.
function colorFromStyleNode(node, resolveTheme = false, wb = workbook) {
  if (!node || typeof node !== "object") return null;
  // Systemowe kolory Excela (64 = System Foreground / auto, 65 = System Background):
  // SheetJS dopisuje im syntetyczne rgb ("000"/"ffffff"), ale to kolor domyślny, nie jawny.
  const idx = node.indexed ?? node.Indexed ?? node.index;
  if (Number.isInteger(idx) && idx >= 64) return null;
  const direct = normalizeHexColor(node.rgb ?? node.RGB);
  if (direct) return direct;
  if (resolveTheme) {
    const tint = Number(node.tint ?? node.Tint) || 0;
    // SheetJS zapisuje kolor czcionki z palety jako {index, rgb} i psuje rgb (indexed 2 → "ff00"
    // bez zer, normalizeHexColor go odrzuca), więc wtedy bierzemy numer z palety.
    if (Number.isInteger(idx) && INDEXED_COLORS[idx]) {
      return tint ? applyColorTint(INDEXED_COLORS[idx], tint) : INDEXED_COLORS[idx];
    }
    const themeIdx = node.theme ?? node.Theme;
    const palette = swbThemeColors(wb);
    if (Number.isInteger(themeIdx) && palette[themeIdx]) {
      return applyColorTint(palette[themeIdx], tint);
    }
  }
  const auto = normalizeHexColor(node.auto);
  if (auto) return auto;
  return null;
}

function isDefaultLikeFill(fill, fillColor) {
  if (!fill || typeof fill !== "object") return true;
  const patternType = String(fill.patternType || fill.PatternType || "none").toLowerCase();
  if (!patternType || patternType === "none") return true;
  if (!fillColor) return true;
  const fg = fill.fgColor || fill.FgColor || null;
  const fgIdx = fg && typeof fg === "object" ? (fg.indexed ?? fg.Indexed ?? fg.index) : null;
  const hasExplicitFgColor = !!(
    fg
    && typeof fg === "object"
    && (
      fg.rgb != null
      || fg.RGB != null
      || (Number.isInteger(fgIdx) && fgIdx < 64)
      || fg.theme != null
      || fg.Theme != null
      || fg.tint != null
      || fg.Tint != null
    )
  );
  const normalized = String(fillColor).toUpperCase();
  // White-ish or pure black fill can be intentionally chosen by the user (solid fill),
  // so treat it as custom when the fg color is explicitly present in style.
  if (normalized === "#FFFFFF" || normalized === "#FFFFFE" || normalized === "#000000") {
    return !(patternType === "solid" && hasExplicitFgColor);
  }
  return false;
}

/** @param {string | null} fontColor @param {Record<string, any> | null} [colorNode] */
function isDefaultLikeFontColor(fontColor, colorNode = null) {
  if (!fontColor) return true;
  const normalized = String(fontColor).toUpperCase();
  if (normalized !== "#000000" && normalized !== "#FFFFFF") return false;
  // Jawny rgb="FF000000" / rgb="FFFFFFFF" (bez theme/auto/indexed) pochodzi z ręcznego wyboru koloru
  // (w tym po zapisie .xlsx) — nie traktujemy go jak domyślny kolor z importu.
  if (colorNode && typeof colorNode === "object") {
    const idx = colorNode.indexed ?? colorNode.Indexed ?? colorNode.index;
    const hasExplicitRgb = !!(colorNode.rgb || colorNode.RGB)
      && idx == null
      && colorNode.theme == null && colorNode.Theme == null
      && !colorNode.auto;
    if (hasExplicitRgb) return false;
  }
  return true;
}

function isCustomAlignment(alignment) {
  if (!alignment || typeof alignment !== "object") return false;
  const horizontal = String(alignment.horizontal || alignment.Horizontal || "").toLowerCase();
  const vertical = String(alignment.vertical || alignment.Vertical || "").toLowerCase();
  const wrapText = !!(alignment.wrapText || alignment.wrap || alignment.WrapText);
  const isDefaultHorizontal = !horizontal || horizontal === "general";
  const isDefaultVertical = !vertical || vertical === "bottom";
  return !isDefaultHorizontal || !isDefaultVertical || wrapText;
}

// Wspólna krawędź dwóch komórek to w Excelu JEDNA linia (plik zwykle zapisuje ją w obu: dół wiersza 1
// i górę wiersza 2). Ramki rysujemy na każdej komórce osobno, więc bez tego linia wychodziła podwójnie
// gruba (zgłoszenie 2026-11-02, „Obieg terenów”: medium+medium pod „1 Cykl”, thick+thick między cyklami).
// Górną/lewą krawędź pomijamy, gdy sąsiad nad/po lewej ma na niej linię co najmniej tak samo grubą.
const BORDER_EDGE_WEIGHT = { hair: 1, dotted: 1, dashDot: 1, dashDotDot: 1, dashed: 2, thin: 2, slantDashDot: 2, mediumDashDotDot: 3, mediumDashDot: 3, mediumDashed: 3, medium: 3, double: 4, thick: 4 };
function borderEdgeWeight(edge) {
  const s = edge && (edge.style || edge.Style);
  return s && s !== "none" ? (BORDER_EDGE_WEIGHT[s] || 2) : 0;
}
function collapseSharedEdges(style, r, c, xfStyleAt) {
  const b = style && style.hasBorder && style.border;
  if (!b || typeof xfStyleAt !== "function") return style;
  const top = b.top || b.Top;
  const left = b.left || b.Left;
  if (!borderEdgeWeight(top) && !borderEdgeWeight(left)) return style;
  const edgeOf = (rr, cc, side) => {
    if (rr < 0 || cc < 0) return null;
    const xf = xfStyleAt(XLSX.utils.encode_cell({ r: rr, c: cc }));
    return xf && xf.border ? (xf.border[side] || xf.border[side[0].toUpperCase() + side.slice(1)]) : null;
  };
  let out = null;
  const wTop = borderEdgeWeight(top);
  if (wTop && borderEdgeWeight(edgeOf(r - 1, c, "bottom")) >= wTop) out = { ...b, top: null, Top: null };
  const wLeft = borderEdgeWeight(left);
  if (wLeft && borderEdgeWeight(edgeOf(r, c - 1, "right")) >= wLeft) out = { ...(out || b), left: null, Left: null };
  return out ? { ...style, border: out, hasBorder: hasCustomBorder(out) } : style;
}

function hasCustomBorder(border) {
  if (!border || typeof border !== "object") return false;
  const edges = [
    border.top || border.Top,
    border.right || border.Right,
    border.bottom || border.Bottom,
    border.left || border.Left,
    border.diagonal || border.Diagonal,
  ];
  return edges.some((edge) => {
    const style = String(edge?.style || edge?.Style || "").toLowerCase();
    return !!style && style !== "none";
  });
}

// Domyślny rozmiar czcionki skoroszytu (fonts[0]) — baza do skalowania względnego.
// Excel domyślnie to Calibri 11pt; jeśli nie da się odczytać, zakładamy 11.
function getWorkbookDefaultFontSize(wb) {
  const fonts = wb?.Styles?.Fonts || wb?.Styles?.fonts;
  const f0 = Array.isArray(fonts) ? fonts[0] : null;
  const sz = f0 ? Number(f0.sz ?? f0.Sz ?? f0.size ?? f0.Size) : 0;
  return sz > 0 ? sz : 11;
}

// Mapuje nazwę czcionki z pliku Excel na stos CSS: najpierw oryginalna nazwa
// (użyta, jeśli zainstalowana — np. Calibri na Windows), potem web-safe zamienniki
// i rodzina ogólna. Dzięki temu na każdym systemie wygląd jest najbliższy Excelowi
// bez ryzyka „braku" czcionki.
// Stos CSS dla czcionki z pliku — app/excel-fonts.js (wspólne z wątkiem roboczym).
function excelFontToCssStack(name, bold = false, italic = false) {
  return typeof swbExcelFontStack === "function" ? swbExcelFontStack(name, bold, italic) : (name ? `"${name}", sans-serif` : "");
}

function decodeXmlEntities(s) {
  return String(s)
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d))
    .replace(/&amp;/g, "&");
}

// Parsuje surowy XML arkusza → Map<cellRef, xfIndex> z atrybutów <c r="A1" s="N">.
function parseCellStyleIndices(sheetXml) {
  const map = new Map();
  const re = /<c\s+r="([A-Z]+\d+)"([^>]*)>/g;
  let m;
  while ((m = re.exec(sheetXml))) {
    const sMatch = /\bs="(\d+)"/.exec(m[2]);
    if (sMatch) map.set(m[1], parseInt(sMatch[1], 10));
  }
  return map;
}

// Odzyskuje mapę stylów per arkusz wprost z pliku .xlsx (JSZip), bo ten build
// xlsx-js-style nie wystawia indeksu stylu na komórce. Zwraca
// Map<sheetName, Map<cellRef, xfIndex>> albo null (brak JSZip / błąd / nie-xlsx).
async function buildStyleIndexMap(bytes, wb) {
  if (typeof JSZip === "undefined" || !bytes || !wb) return null;
  try {
    const zip = await getSharedWorkbookZip(bytes);
    if (!zip) return null;
    const wbXml = await readSharedZipText(zip, "xl/workbook.xml");
    const relsXml = await readSharedZipText(zip, "xl/_rels/workbook.xml.rels");
    if (!wbXml || !relsXml) return null;

    const ridToPath = cfSheetPathsFromRels(relsXml); // Id/Target w dowolnej kolejności

    const result = new Map();
    const sheetRe = /<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"[^>]*?\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml))) {
      const name = decodeXmlEntities(sm[1]);
      const path = ridToPath.get(sm[2]);
      const xml = path ? await readSharedZipText(zip, path) : undefined;
      if (xml == null) continue;
      result.set(name, parseCellStyleIndices(xml));
    }
    return result.size ? result : null;
  } catch {
    return null;
  }
}

// Rozwiązuje styl z indeksu xf (s="N" z surowego XML komórki) → font/fill/border.
// KLUCZOWE: ten build xlsx-js-style przy odczycie wrzuca do `cell.s` tylko fill,
// gubiąc font/border/alignment — ale pełne tabele są w `wb.Styles.CellXf/Fonts/...`
// (Fonts mają już policzony color.rgb), więc po odzyskaniu indeksu wszystko wraca.
function resolveXfStyleFromIndex(sIdx, wb) {
  if (!Number.isInteger(sIdx) || !wb || !wb.Styles) return null;
  const st = wb.Styles;
  const xfs = st.CellXf || st.CellXfs || st.cellXfs;
  const xf = Array.isArray(xfs) ? xfs[sIdx] : null;
  if (!xf) return null;
  const pick = (a, b) => {
    const v = a ?? b;
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
  };
  const fontId = pick(xf.fontId, xf.fontid);
  const fillId = pick(xf.fillId, xf.fillid);
  const borderId = pick(xf.borderId, xf.borderid);
  const fonts = st.Fonts || st.fonts || [];
  const fills = st.Fills || st.fills || [];
  const borders = st.Borders || st.borders || [];
  return {
    fontId,
    font: fontId != null ? fonts[fontId] : null,
    fill: fillId != null ? fills[fillId] : null,
    border: borderId != null ? borders[borderId] : null,
    alignment: xf.alignment || xf.Alignment || null,
  };
}

// Wypełnienie gradientowe z pliku (<gradientFill>, stopnie z łatki SheetJS) → tło CSS.
// Excel: linear — kąt 0° = od lewej do prawej, rośnie zgodnie z zegarem (CSS: 90° + kąt);
// path — od prostokąta left/right/top/bottom (0 = róg lewy-górny, 0,5 = środek) na zewnątrz.
// Kolory 64/65 (auto) = czarny/biały. Zwraca { css, first } albo null.
function excelGradientCss(gradient) {
  const stops = gradient && Array.isArray(gradient.stops) ? gradient.stops : [];
  if (stops.length < 2) return null;
  const parts = [];
  for (const st of stops) {
    const c = st.color || {};
    const hex = c.indexed === 64 ? "#000000" : c.indexed === 65 ? "#FFFFFF" : colorFromStyleNode(c, true);
    if (!hex) return null;
    parts.push(`${hex} ${Math.round((Number(st.position) || 0) * 100)}%`);
  }
  // kolor „zastępczy” (kontrast tekstu, zaznaczenie) = średnia stopni — przy fiolet→biały tekst ma być
  // czarny jak w Excelu, a nie biały „bo pierwszy kolor jest ciemny”
  const rgb = parts.map((p) => parseInt(p.slice(1, 7), 16));
  const avg = (shift) => Math.round(rgb.reduce((a, v) => a + ((v >> shift) & 255), 0) / rgb.length);
  const first = `#${[16, 8, 0].map((sh) => avg(sh).toString(16).padStart(2, "0")).join("")}`;
  if (gradient.type === "path") {
    const x = Math.round(((gradient.left || 0) + (gradient.right || 0)) * 50);
    const y = Math.round(((gradient.top || 0) + (gradient.bottom || 0)) * 50);
    return { css: `radial-gradient(farthest-corner at ${x}% ${y}%, ${parts.join(", ")})`, first };
  }
  return { css: `linear-gradient(${Math.round(90 + (Number(gradient.degree) || 0))}deg, ${parts.join(", ")})`, first };
}

function extractCellStyle(cell, wb, xfStyle = null) {
  const cellS = cell && cell.s && typeof cell.s === "object" ? cell.s : null;
  if (!cellS && !xfStyle) return null;

  // Źródła: font/border/alignment bierzemy z xf (cell.s ich nie ma w tym buildzie),
  // a fill z xf (autorytatywny, ma rgb) lub z samego cell.s (bywa węzłem fill).
  const cellFillNode = cellS && (cellS.patternType != null || cellS.PatternType != null || cellS.fgColor || cellS.FgColor)
    ? cellS
    : (cellS?.fill || cellS?.Fill || null);
  const fill = (xfStyle && xfStyle.fill) || cellFillNode || null;
  const border = (xfStyle && xfStyle.border) || cellS?.border || cellS?.Border || null;
  const alignment = (xfStyle && xfStyle.alignment) || cellS?.alignment || cellS?.Alignment || null;
  const rawFont = (xfStyle && xfStyle.font) || cellS?.font || cellS?.Font || null;
  // Font domyślny skoroszytu (fontId 0) zostawiamy natywnemu wyglądowi aplikacji —
  // inaczej KAŻDA komórka dostałaby kolor/rodzinę domyślną (psułoby też dark mode).
  const isDefaultFont = xfStyle ? xfStyle.fontId === 0 : false;
  const font = isDefaultFont ? null : rawFont;
  // …chyba że domyślnej czcionki nie ma w systemie i Excel rysuje ją zastępczo (Times) — wtedy tylko
  // rodzina, żeby układ tekstu był jak w Excelu (kolor/rozmiar dalej z aplikacji).
  // komórka bez s= w pliku (brak xfStyle) też ma czcionkę domyślną skoroszytu (Fonts[0])
  const defaultFontNode = isDefaultFont ? rawFont : (!xfStyle && cell ? (wb?.Styles?.Fonts || [])[0] : null);
  const defaultFontName = defaultFontNode ? (defaultFontNode.name || defaultFontNode.Name || "") : "";
  const defaultUnknown = !!defaultFontName && typeof swbIsKnownExcelFont === "function" && !swbIsKnownExcelFont(defaultFontName);

  const fillGradient = fill && fill.gradient ? excelGradientCss(fill.gradient) : null;
  const fillColor = fillGradient ? fillGradient.first : colorFromStyleNode(fill?.fgColor || fill?.FgColor || fill?.bgColor || fill?.BgColor, true);
  const fontColorNode = font?.color || font?.Color || null;
  const fontColor = colorFromStyleNode(fontColorNode, true);
  const hasCustomFill = fillGradient ? true : !isDefaultLikeFill(fill, fillColor);
  // Domyślny kolor z motywu/auto pomijamy (żeby nie psuć domyślnego stylu arkusza),
  // ale jawny rgb="FF000000"/"FFFFFFFF" (lub kolor na własnym wypełnieniu) honorujemy.
  const fontColorIsDefaultLike = isDefaultLikeFontColor(fontColor, fontColorNode);
  const hasCustomFontColor = !!fontColor && (!fontColorIsDefaultLike || hasCustomFill);
  const hasCustomAlign = isCustomAlignment(alignment);
  const hasBorder = hasCustomBorder(border);

  // Czcionka jak w Excelu: rodzina (nazwa) + względny rozmiar wobec domyślnej.
  const fontName = (font && (font.name || font.Name || font.rFont)) || "";
  const rawFontSize = font ? Number(font.sz ?? font.Sz ?? font.size ?? font.Size) : 0;
  const baseFontSize = getWorkbookDefaultFontSize(wb);
  // jawna czcionka = domyślna czcionka skoroszytu (np. „Calibri” po wklejeniu i zapisie) — jak komórka
  // bez stylu (czcionka aplikacji), bo w Excelu wyglądają tak samo (testerzy AI 2026-12-11).
  // Kopia w build-rows-core.js.
  const wbFont0 = (wb?.Styles?.Fonts || [])[0];
  const wbFontName = wbFont0 ? String(wbFont0.name || wbFont0.Name || "") : "";
  const wbFontKnown = !wbFontName || typeof swbIsKnownExcelFont !== "function" || swbIsKnownExcelFont(wbFontName);
  const sameAsDefault = !!fontName && wbFontKnown && fontName.trim().toLowerCase() === wbFontName.trim().toLowerCase();
  const fontFamily = fontName && !sameAsDefault
    ? excelFontToCssStack(fontName, !!(font.bold || font.b || font.Bold), !!(font.italic || font.i || font.Italic))
    : (defaultUnknown ? excelFontToCssStack(defaultFontName) : "");
  const fontScale = rawFontSize > 0 && baseFontSize > 0 ? rawFontSize / baseFontSize : 0;

  const styleOut = {
    fillColor,
    fillGradient: fillGradient ? fillGradient.css : "",
    hasCustomFill,
    fontColor,
    hasCustomFontColor,
    fontColorIsDefaultLike,
    fontFamily,
    fontScale,
    bold: !!(font && (font.bold || font.b || font.Bold)),
    italic: !!(font && (font.italic || font.i || font.Italic)),
    underline: !!(font && (font.underline || font.u || font.Underline)),
    horizontal: hasCustomAlign ? (alignment?.horizontal || alignment?.Horizontal || "") : "",
    vertical: hasCustomAlign ? (alignment?.vertical || alignment?.Vertical || "") : "",
    wrapText: hasCustomAlign ? !!(alignment && (alignment.wrapText || alignment.wrap || alignment.WrapText)) : false,
    hasBorder,
    border,
  };

  return styleOut;
}

function applyEdgeBorder(td, edge) {
  if (!edge) return;
  const borderStyle = edge.style || edge.Style || "";
  if (!borderStyle || borderStyle === "none") return;
  // Automatyczny = czarny, jak w Excelu; reszta (motyw, paleta, rgb) jak w pliku. Krawędzie czyta łatka SheetJS (pc: left/right/top/bottom).
  const node = edge.color || edge.Color;
  const color = (node && !node.auto && colorFromStyleNode(node, true)) || "#000000";
  // Excel: cienka 1 px, średnia 2 px, gruba 3 px
  const width = borderStyle === "thick" ? 3 : /^(medium|mediumDashed|mediumDashDot|mediumDashDotDot)$/.test(borderStyle) ? 2 : 1;
  const line = /dash|dot/i.test(borderStyle) ? (/dot/i.test(borderStyle) && !/dash/i.test(borderStyle) ? "dotted" : "dashed") : (borderStyle === "double" ? "double" : "solid");
  return `${borderStyle === "double" ? 3 : width}px ${line} ${color}`;
}

function applyCellStyle(td, style) {
  if (!style) return;
  let fillShownColor = null;
  if (cellStyleShowFills && style.hasCustomFill && style.fillColor) {
    td.classList.add("cell-has-fill");
    // Kolor wypełnienia jak w Excelu — PEŁNE krycie (2026-10-31). Dawniej 28% (chyba że był
    // też kolor tekstu): granat wychodził bladoniebieski, żółty prawie znikał na kremowym tle,
    // a pliki, w których kolor coś znaczy (statusy, grafiki), traciły sens.
    const bg = hexToRgba(style.fillColor, 1);
    if (bg) {
      td.style.background = style.fillGradient || bg;
      td.style.setProperty("--cell-fill", bg); // zaznaczenie kładzie się NA kolor (styles: cell-has-fill)
      fillShownColor = style.fillColor;
    }
  }
  if (cellStyleShowFontColors && style.hasCustomFontColor && style.fontColor) {
    // Czerń/biel i jasny tekst na komórce z wypełnieniem z pliku trzymamy tylko PO TO,
    // by pasowały do własnego tła komórki. Jeśli „Pokaż wypełnienia” jest wyłączone,
    // nie nakładamy ich na biały arkusz (inaczej np. biały nagłówek na ciemnym tle zniknie).
    // Ręczny wybór #FFFFFF/#000000 na komórce BEZ wypełnienia nadal działa 1:1.
    const fillShown = cellStyleShowFills && style.hasCustomFill;
    const normFont = String(style.fontColor).toUpperCase();
    const hideOnDisabledFill = style.hasCustomFill && !cellStyleShowFills
      && (normFont === "#FFFFFF" || normFont === "#000000" || isLightColor(style.fontColor));
    if (!hideOnDisabledFill && (!style.fontColorIsDefaultLike || fillShown)) {
      td.style.color = style.fontColor;
      // Jasny tekst: pod zaznaczeniem wiersza (które zakrywa tło) CSS zamieni go na czytelny var(--ink).
      if (isLightColor(style.fontColor)) td.classList.add("cell-light-text");
    }
  }
  // Tekst „Automatyczny” na wypełnieniu: Excel daje czarny. U nas dobieramy po jasności tła,
  // żeby na ciemnym wypełnieniu był czytelny.
  if (fillShownColor && !td.style.color) td.style.color = isLightColor(fillShownColor) ? "#000000" : "#FFFFFF";
  if (cellStyleShowFonts && style.fontFamily) td.style.fontFamily = style.fontFamily;
  if (cellStyleShowFonts && style.fontScale && Math.abs(style.fontScale - 1) > 0.01) {
    td.style.setProperty("--cell-font-scale", String(Math.round(style.fontScale * 1000) / 1000));
  }
  // Pogrubienie/kursywa/podkreślenie też pod „Pokaż formatowanie tekstu" (cellStyleShowFonts),
  // żeby dało się je wyłączyć (użytkownik nie zawsze chce dziedziczyć pogrubienia z pliku).
  if (cellStyleShowFonts && style.bold) td.style.fontWeight = "700";
  if (cellStyleShowFonts && style.italic) td.style.fontStyle = "italic";
  if (cellStyleShowFonts && (style.underline || style.strike)) {
    td.style.textDecoration = [style.underline ? "underline" : "", style.strike ? "line-through" : ""].filter(Boolean).join(" ");
  }
  // Zawijanie nadane ręcznie na pasku formatu (z pliku dalej steruje przełącznik w Widoku).
  if (style.userWrap) td.classList.add("cell-wrap");
  if (style.horizontal) td.style.textAlign = style.horizontal;
  if (style.vertical) td.style.verticalAlign = style.vertical;
  // Zawijanie z pliku per komórka: tylko przy „Układzie jak w Excelu” (buildTableRow — tam wysokości
  // wierszy też są z pliku). Poza nim: przełącznik „Zawijaj tekst we wszystkich komórkach” (#dataTable.wrap-cells).

  if (cellStyleShowBorders && style.hasBorder && style.border && typeof style.border === "object") {
    const t = applyEdgeBorder(td, style.border.top || style.border.Top);
    const r = applyEdgeBorder(td, style.border.right || style.border.Right);
    const b = applyEdgeBorder(td, style.border.bottom || style.border.Bottom);
    const l = applyEdgeBorder(td, style.border.left || style.border.Left);
    if (t) td.style.borderTop = t;
    if (r) td.style.borderRight = r;
    if (b) td.style.borderBottom = b;
    if (l) td.style.borderLeft = l;
  }
}

// Ramki scalenia jak w Excelu: dolną krawędź rysuje ostatni wiersz scalenia, prawą — ostatnia
// kolumna (np. notatki C56:M59 — górna linia gruba z C56, dolna z C59). Sama kotwica ich nie ma.
// Czyta najpierw bieżące edycje (pendingEdits), a potem styl z pliku (currentStyleIndexMap).
function applyMergeEdgeBorders(td, s, e) {
  if (!cellStyleShowBorders || !workbook || !s || !e) return;
  const idx = currentStyleIndexMap ? currentStyleIndexMap.get(currentSheetName) : null;
  const pend = typeof pendingEdits === "object" && pendingEdits ? pendingEdits[currentSheetName] : null;
  const normalizePendingEdge = (edge) => {
    if (!edge || !edge.style || edge.style === "none") return null;
    const color = typeof edge.color === "string" ? { rgb: `FF${edge.color.replace(/^#/, "").toUpperCase()}` } : edge.color;
    return { style: edge.style, color: color || null };
  };
  const edgeAt = (r, c, side) => {
    const ref = XLSX.utils.encode_cell({ r, c });
    const pf = pend && pend[ref] && pend[ref].fmt ? pend[ref].fmt : null;
    if (pf && pf.border && side in pf.border) return { fromPending: true, edge: normalizePendingEdge(pf.border[side]) };
    if (pf && pf.reset) return { fromPending: true, edge: null };
    if (!idx) return { fromPending: false, edge: null };
    const xf = resolveXfStyleFromIndex(idx.get(ref), workbook);
    const b = xf && xf.border;
    return { fromPending: false, edge: b ? (b[side] || b[side[0].toUpperCase() + side.slice(1)]) : null };
  };
  if (e.r > s.r) {
    const res = edgeAt(e.r, s.c, "bottom");
    const line = res.edge && applyEdgeBorder(td, res.edge);
    if (line) td.style.borderBottom = line;
    else if (res.fromPending) td.style.borderBottom = "";
  }
  if (e.c > s.c) {
    const res = edgeAt(s.r, e.c, "right");
    const line = res.edge && applyEdgeBorder(td, res.edge);
    if (line) td.style.borderRight = line;
    else if (res.fromPending) td.style.borderRight = "";
  }
}

// Style tabel Excela („Formatuj jako tabelę”): paski wierszy i nagłówek. Wbudowane style z kolorem N
// (1 = tekst, 2–7 = akcenty 1–6), wg rodzin:
//   Light 1–7 i 15–21: pasek = kolor N rozjaśniony (tekst 85%, akcent 80%), nagłówek bez wypełnienia;
//   Light 8–14: bez pasków, nagłówek w kolorze N;
//   Medium 1–7: pasek jak Light, nagłówek w kolorze N;
//   Medium 15–21: pasek szary (tło −15%), nagłówek w kolorze N.
// Nagłówek w kolorze N = biały pogrubiony tekst. Wyrocznia Excela (display format): „bazy” Light1 →
// pierwszy wiersz danych D9D9D9, drugi bez; „Obieg terenów” Medium19 → nagłówek 0F9ED5 (akcent 4 motywu
// pliku) z białym pogrubionym tekstem, paski D9D9D9. Inne style (ciemne, Medium 8–14) — bez zmian.
let _tableBandCache = { key: null, list: [] };
function tableBandList() {
  const src = typeof currentTables === "object" && currentTables ? currentTables : null;
  const key = src && currentSheetName ? currentSheetName : null;
  if (_tableBandCache.key === key && _tableBandCache.src === src) return _tableBandCache.list;
  const list = [];
  const seen = new Set();
  if (src && workbook) {
    const palette = swbThemeColors(workbook);
    Object.values(src).forEach((t) => {
      if (!t || seen.has(t) || t.sheetName !== currentSheetName) return;
      seen.add(t);
      const m = /^TableStyle(Light|Medium)(\d+)$/.exec(t.styleName || "");
      if (!m) return;
      const num = Number(m[2]);
      const fam = Math.floor((num - 1) / 7); // 0: 1–7, 1: 8–14, 2: 15–21
      if (fam > 2 || (m[1] === "Medium" && fam === 1)) return;
      const n = ((num - 1) % 7) + 1;
      const base = n === 1 ? palette[1] : palette[4 + n - 2];
      let band = null;
      if (t.rowStripes) {
        if (m[1] === "Medium" && fam === 2) band = applyColorTint(palette[0], -0.15);
        else if (!(m[1] === "Light" && fam === 1)) band = applyColorTint(base, n === 1 ? 0.85 : 0.8);
      }
      const header = m[1] === "Medium" || fam === 1 ? base : null;
      let range;
      try { range = XLSX.utils.decode_range(t.ref); } catch { return; }
      const first = range.s.r + (t.headerRows || 0);
      const last = range.e.r - (t.totalsRows || 0);
      list.push({ r0: first, r1: last, c0: range.s.c, c1: range.e.c, color: band, headerRow: t.headerRows ? range.s.r : -1, header });
    });
  }
  _tableBandCache = { key, src, list };
  return list;
}
function tableBandColorAt(rowIndex0, colAbs) {
  const list = tableBandList();
  for (const b of list) {
    if (!b.color || rowIndex0 < b.r0 || rowIndex0 > b.r1 || colAbs < b.c0 || colAbs > b.c1) continue;
    return (rowIndex0 - b.r0) % 2 === 0 ? b.color : null;
  }
  return null;
}
function tableHeaderColorAt(rowIndex0, colAbs) {
  const list = tableBandList();
  for (const b of list) {
    if (b.header && rowIndex0 === b.headerRow && colAbs >= b.c0 && colAbs <= b.c1) return b.header;
  }
  return null;
}
// Nagłówek tabeli Excela w kolorze stylu (komórka bez własnego wypełnienia): tło + biały pogrubiony tekst
function applyTableHeaderStyle(cellEl, rowIndex0, colAbs) {
  if (!cellStyleShowFills || cellEl.classList.contains("cell-has-fill")) return;
  const color = tableHeaderColorAt(rowIndex0, colAbs);
  if (!color) return;
  cellEl.classList.add("cell-has-fill", "cell-table-head");
  cellEl.style.background = color;
  cellEl.style.setProperty("--cell-fill", color);
  cellEl.style.color = isLightColor(color) ? "#000000" : "#FFFFFF";
  cellEl.style.fontWeight = "700";
}

function computeMergeLayout(rowsShown, colCount) {
  if (!Array.isArray(currentMerges) || !currentMerges.length || !rowsShown.length) return null;
  const rowPosByAbs = new Map();
  rowsShown.forEach((row, pos) => rowPosByAbs.set(row.rowIndex0, pos));
  const anchors = new Map();
  const covered = new Set();

  currentMerges.forEach((merge) => {
    if (!merge || !merge.s || !merge.e) return;
    if (merge.s.c < currentStartCol || merge.e.c >= currentStartCol + colCount) return;
    const topPos = rowPosByAbs.get(merge.s.r);
    if (topPos == null) return;
    // Wysokość = kolejne pokazane wiersze od góry scalenia. Całkiem puste wiersze w środku (bez komórek
    // w pliku — tak zapisuje np. openpyxl) nie trafiają do tabeli; dawniej przez nie przepadało CAŁE
    // scalenie (notatka w jednej komórce z „…”), teraz kończy się na ostatnim kolejnym wierszu.
    let rowspan = 0;
    for (let r = merge.s.r; r <= merge.e.r; r++) {
      if (rowPosByAbs.get(r) !== topPos + (r - merge.s.r)) break;
      rowspan++;
    }
    const startCol = merge.s.c - currentStartCol;
    const endCol = merge.e.c - currentStartCol;
    const colspan = endCol - startCol + 1;
    if (rowspan < 2 && colspan < 2) return;

    const anchorKey = `${topPos}:${startCol}`;
    anchors.set(anchorKey, {
      rowspan,
      colspan,
      s: merge.s,
      e: merge.e,
      ref: XLSX.utils.encode_range({
        s: { r: merge.s.r, c: merge.s.c },
        e: { r: merge.e.r, c: merge.e.c },
      }),
    });
    for (let rp = topPos; rp < topPos + rowspan; rp++) {
      for (let c = startCol; c <= endCol; c++) {
        if (rp === topPos && c === startCol) continue;
        covered.add(`${rp}:${c}`);
      }
    }
  });

  return { anchors, covered };
}

function computeHeaderMergeLayout(colCount) {
  if (!Array.isArray(currentMerges) || !currentMerges.length) return null;
  const headerAbsRow = currentHeaderRow - 1;
  const anchors = new Map();
  const covered = new Set();

  currentMerges.forEach((merge) => {
    if (!merge || !merge.s || !merge.e) return;
    if (merge.s.r !== headerAbsRow || merge.e.r !== headerAbsRow) return;
    if (merge.s.c < currentStartCol || merge.e.c >= currentStartCol + colCount) return;
    const startCol = merge.s.c - currentStartCol;
    const endCol = merge.e.c - currentStartCol;
    const colspan = endCol - startCol + 1;
    if (colspan < 2) return;
    anchors.set(startCol, {
      colspan,
      ref: XLSX.utils.encode_range({
        s: { r: merge.s.r, c: merge.s.c },
        e: { r: merge.e.r, c: merge.e.c },
      }),
    });
    for (let c = startCol + 1; c <= endCol; c++) covered.add(c);
  });

  return { anchors, covered };
}

// Cache szerokości kolumn — unikamy kosztownego canvas.measureText przy re-renderze,
// gdy zmienia się tylko wysokość wierszy, fokus, zamrożenie nagłówków itp.
let _colWidthCacheKey = "";
let _colWidthCacheVal = null;
function invalidateColumnWidthCache() { _colWidthCacheKey = ""; _colWidthCacheVal = null; }
function columnWidthCacheKey(headers, rows, useExcelLayout) {
  const zoom = (typeof zoomLevelEl !== "undefined" && parseFloat(zoomLevelEl.value)) || 1;
  const manualKeys = Object.keys(manualColumnWidths).sort().map((k) => `${k}:${manualColumnWidths[k]}`).join(",");
  const sampleN = Math.min(rows.length, 300);
  let rowSig = String(rows.length);
  for (let r = 0; r < sampleN; r += 25) { // rzadka próbka — wystarczy do invalidacji po filtrze
    const row = rows[r];
    if (!row) continue;
    rowSig += `|${r}:`;
    const lim = Math.min(headers.length, 12);
    for (let c = 0; c < lim; c++) rowSig += `${String(getDisplayValue(row, c)).length},`;
  }
  return [
    headers.join("\x00"), rowSig, useExcelLayout ? 1 : 0,
    manualColWidthAll, manualKeys,
    cellStyleShowFonts ? 1 : 0, cellStyleSmartWidths ? 1 : 0,
    zoom, currentSheetName || "",
    useExcelLayout && currentSheetColWidths ? currentSheetColWidths.length : 0,
  ].join("\x1e");
}

function computeColumnWidths(headers, rows, useExcelLayout) {
  const cacheKey = columnWidthCacheKey(headers, rows, useExcelLayout);
  if (cacheKey === _colWidthCacheKey && _colWidthCacheVal) return _colWidthCacheVal;

  const widths = headers.map(() => 0);
  const min = 80;
  const max = 520;

  // Globalna szerokość kolumn (pole „Szerokość kolumn (px)") ma pierwszeństwo nad
  // auto-dopasowaniem i Wymiarami z Excela; ręczne przeciągnięcie pojedynczej kolumny dalej wygrywa.
  if (manualColWidthAll > 0) {
    const out = widths.map((_, i) => Math.max(40, Math.min(900, manualColumnWidths[i] || manualColWidthAll)));
    _colWidthCacheKey = cacheKey;
    _colWidthCacheVal = out;
    return out;
  }

  if (useExcelLayout && Array.isArray(currentSheetColWidths) && currentSheetColWidths.length) {
    // Szerokości z pliku rosną z powiększeniem (jak w Excelu) — inaczej przy 150% tekst rósł,
    // a kolumny zostawały te same i wszystko kończyło się „…”.
    const zoom = (typeof zoomLevelEl !== "undefined" && parseFloat(zoomLevelEl.value)) || 1;
    const out = widths.map((_, i) => {
      const manual = manualColumnWidths[i];
      if (manual) return Math.max(min, Math.min(max, manual));
      // Wierność wymiarom z pliku: NIE podnosimy do min=80 (toPixelWidth ma już podłogę 40px),
      // żeby wąskie kolumny Excela (np. „Nr.") realnie były wąskie — inaczej nie widać różnicy.
      const fromSheet = toPixelWidth(currentSheetColWidths[i]);
      if (fromSheet) return Math.min(max * zoom, Math.round(fromSheet * zoom));
      return Math.round(140 * zoom);
    });
    _colWidthCacheKey = cacheKey;
    _colWidthCacheVal = out;
    return out;
  }

  const canvas = document.createElement("canvas");
  const ctx = canvas.getContext("2d");
  // Mierzymy osobno wariantem normalnym i POGRUBIONYM — pogrubiony tekst jest szerszy,
  // a wcześniej mierzyliśmy wszystko jako normalny → kolumny (np. dat) bywały za wąskie
  // i ucinały ~połowę wartości. Czcionka brana z realnego stylu tabeli.
  const cs = getComputedStyle(tableEl);
  // WAŻNE: mierzymy rozmiarem realnie używanym przez <td> (CSS: 12.5px × zoom),
  // a NIE font-size samego <table> (bywa inny, np. 12px) — inaczej kolumny wychodzą
  // za wąskie i ucinają tekst, gdy formatowanie tekstu z pliku jest wyłączone.
  const zoom = (typeof zoomLevelEl !== "undefined" && parseFloat(zoomLevelEl.value)) || 1;
  const fSize = `${12.5 * zoom}px`;
  const fFamily = cs.fontFamily || "sans-serif";
  const normalFont = `${fSize} ${fFamily}`;
  const boldFont = `700 ${fSize} ${fFamily}`;
  const fontsShown = cellStyleShowFonts; // pogrubienie pokazywane tylko gdy włączone
  const measure = (text, bold, scale) => {
    ctx.font = bold ? boldFont : normalFont;
    let w = ctx.measureText(text).width;
    if (scale > 1) w *= scale;
    return w;
  };

  headers.forEach((h, i) => {
    const hs = currentHeaderStyles && currentHeaderStyles[i];
    widths[i] = Math.max(widths[i], measure(h, fontsShown && hs && hs.bold, (hs && hs.fontScale) || 1));
  });
  const limit = Math.min(rows.length, 300);
  const samples = headers.map(() => []);
  for (let r = 0; r < limit; r++) {
    rows[r].values.forEach((v, i) => {
      // Zabezpieczenie: wiersz może mieć więcej wartości niż nagłówków
      // (np. uszkodzony/pusty model long) — pomijamy kolumny poza zakresem nagłówków.
      if (i >= samples.length) return;
      const text = getDisplayValue(rows[r], i);
      // Puste komórki POMIJAMY w próbce — inaczej w kolumnach z dużą liczbą pustych
      // (np. od2/do2 w późniejszych cyklach) 90. percentyl spada do ~0, kolumna zwija
      // się do minimum i nieliczne realne daty zostają ucięte.
      if (!text || !text.trim()) return;
      const cellStyle = rows[r].cellStyles && rows[r].cellStyles[i];
      samples[i].push(measure(text, fontsShown && cellStyle && cellStyle.bold, (cellStyle && cellStyle.fontScale) || 1));
    });
  }
  const padding = 26;
  // Inteligentnie: dopasuj do większości (p90) i przytnij skrajnie długie teksty, by
  // kolumny nie robiły się ogromne. Wyłączone: zmieść CAŁĄ zawartość (najdłuższa komórka),
  // z wyższym limitem szerokości.
  const pct = cellStyleSmartWidths ? 0.9 : 1.0;
  const maxW = cellStyleSmartWidths ? max : 900;
  const out = widths.map((base, i) => {
    const manual = manualColumnWidths[i];
    if (manual) return Math.max(min, Math.min(900, manual));
    const colSamples = samples[i].sort((a, b) => a - b);
    const idx = Math.floor(colSamples.length * pct);
    const pVal = colSamples.length ? colSamples[Math.min(idx, colSamples.length - 1)] : base;
    const raw = Math.max(base, pVal) * 1.02 + padding; // +2% zapasu na różnice renderowania
    return Math.max(min, Math.min(maxW, Math.ceil(raw)));
  });
  _colWidthCacheKey = cacheKey;
  _colWidthCacheVal = out;
  return out;
}

// ── Ponowne użycie wierszy DOM (sortowanie / filtrowanie) ────────────────────
// Sortowanie i filtrowanie zmieniają KOLEJNOŚĆ i ZESTAW wierszy, ale nie treść
// komórek — a mimo to każdy render budował od zera ~6800 węzłów (200 wierszy × 33
// kolumny). Zmierzone: sam renderActiveTable to 232 ms z 250 ms całego cyklu
// filtrowania (Chromium, CPU ×6, plik 563×33).
//
// Dlatego trzymamy zbudowane <tr> pod kluczem wiersza i przy kolejnym renderze
// PRZESTAWIAMY je zamiast odtwarzać. Warunek bezpieczeństwa: wszystko, co wpływa
// na TREŚĆ komórek, musi być niezmienione — to pilnuje `envKey` poniżej. Rzeczy
// zmienne z natury (zaznaczenie, podświetlenie trafień, numer wiersza w widoku long,
// wysokość wiersza) odświeżamy jawnie w refreshReusedRow().
//
// Scalone komórki (rowspan/colspan) zależą od WIDOCZNEGO zakresu wierszy, więc przy
// nich reuse jest wyłączony. Tak samo przy otwartym edytorze komórki.
let _rowNodeCache = new Map();   // rowKey -> <tr>
let _rowNodeEnvKey = "";

const NARROW_COL_PX = 64;
const TIGHT_COL_PX = 100;
function swbHeaderCellEmpty(i) {
  const sh = typeof workbook !== "undefined" && workbook && workbook.Sheets[currentSheetName];
  if (!sh) return false;
  const cell = sh[XLSX.utils.encode_cell({ r: (currentHeaderRow || 1) - 1, c: currentStartCol + i })];
  return !cell || cell.v == null || String(cell.v).trim() === "";
}
function computeRenderEnvKey(model, headers, useExcelLayout, limit, hasCfMap) {
  return [
    currentSheetName, // arkusze z tymi samymi nagłówkami („Styczeń”, „Luty”) mają te same klucze wierszy
    model.mode,
    headers.length,
    headers.join("\u0001"),
    typeof sheetDataStamp === "number" ? sheetDataStamp : 0,
    typeof dcAppliedCount === "number" ? dcAppliedCount : 0,
    document.documentElement.dataset.density || "", // gęstość wierszy = inne wysokości
    useExcelLayout ? 1 : 0,
    cellStyleShowFontColors ? 1 : 0,
    cellStyleShowFills ? 1 : 0,
    cellStyleShowFonts ? 1 : 0,
    cellStyleShowBorders ? 1 : 0,
    cellStyleShowConditionalFormatting ? 1 : 0,
    cellStyleShowSubheaders ? 1 : 0,
    recalcDateFormulas ? 1 : 0,
    displayModeEl ? displayModeEl.value : "",
    limit,
    manualRowHeightAll,
    typeof currentLang === "string" ? currentLang : "",
    hasCfMap ? cfToday() : 0, // „dziś” w regułach: po północy te same wiersze mogą mieć inne kolory
    currentStartCol,
    tableViewMode,
    typeof currentHeaderRow === "number" ? currentHeaderRow : 0,
    // wysokości wierszy zależą też od zawijania wszystkich komórek i powiększenia — nowy silnik
    // trzyma pamięć zmierzonych wysokości per ten klucz (virt-rows heightEnv)
    tableEl && tableEl.classList.contains("wrap-cells") ? 1 : 0,
    zoomLevelEl ? zoomLevelEl.value : "1",
  ].join("\u001f");
}

function invalidateRowNodeCache() {
  _rowNodeCache = new Map();
  _rowNodeEnvKey = "";
}

// Odświeża w gotowym wierszu TYLKO to, co zmienia się między renderami.
function refreshReusedRow(tr, row, rowPos, model, useExcelLayout, pulseMatches) {
  const rowKey = tr.dataset.rowKey;
  tr._swbRow = row;
  const classes = [];
  if (focusedCellState && focusedCellState.rowKey === rowKey
    && !isSingleCellSelection() && !isCellSelectionMode()) classes.push("row-focused");
  if (cellStyleShowSubheaders && row.isSubheader) classes.push("row-subheader");
  if (quickSearchHighlightMode && matchedRowIndexes.size > 0) {
    if (matchedRowIndexes.has(row.rowIndex0)) {
      classes.push("row-matched");
      if (pulseMatches) classes.push("search-match-pulse");
    } else {
      classes.push("row-unmatched");
    }
  }

  const rowH = swbFixedRowHeight(row, useExcelLayout) || (useExcelLayout ? excelFileRowHeight(row) : 0);
  setRowFixedHeight(tr, rowH);
  if (rowH) classes.push("row-fixed-height");
  tr.className = classes.join(" ");

  const cells = tr.children;
  const head = cells[0];
  if (head) {
    const label = model.rowHeadFormatter ? model.rowHeadFormatter(row, rowPos) : String(row.rowIndex0 + 1);
    // textContent skasowałoby uchwyt zmiany wysokości — podmieniamy sam węzeł tekstowy.
    if (head.firstChild && head.firstChild.nodeType === 3) head.firstChild.nodeValue = label;
    else head.insertBefore(document.createTextNode(label), head.firstChild);
  }

  // Klasy komórek (zaznaczenie, trafienie filtra) zmieniamy RÓŻNICOWO. Przejście
  // pętlą po wszystkich komórkach przy każdym renderze kosztowało więcej, niż dawało
  // ponowne użycie wiersza (6600 wywołań classList na 200×33) — przy sortowaniu
  // wychodziło wolniej niż budowa od zera. Zapamiętujemy więc na wierszu, co zostało
  // nałożone ostatnio, i ruszamy wyłącznie różnicę; w typowym renderze to zero komórek.
  const matchedCols = highlightMatchedCells ? matchedCellsByRow.get(row.rowIndex0) : null;
  const nextMatched = matchedCols ? Array.from(matchedCols) : [];
  const prevMatched = tr._swbMatched || [];
  if (prevMatched.length || nextMatched.length) {
    const nextSet = matchedCols || null;
    prevMatched.forEach((colIndex) => {
      if (nextSet && nextSet.has(colIndex)) return;
      const td = cells[colIndex + 1];
      if (td) td.classList.remove("cell-filter-match");
    });
    nextMatched.forEach((colIndex) => {
      const td = cells[colIndex + 1];
      if (td) td.classList.add("cell-filter-match");
    });
    tr._swbMatched = nextMatched.length ? nextMatched : null;
  }

  const selectedCol = (selectedCellState && selectedCellState.rowKey === rowKey)
    ? selectedCellState.colIndex0
    : -1;
  const prevSelectedCol = typeof tr._swbSelectedCol === "number" ? tr._swbSelectedCol : -1;
  if (prevSelectedCol !== selectedCol) {
    if (prevSelectedCol >= 0) {
      const td = cells[prevSelectedCol + 1];
      if (td) td.classList.remove("cell-selected");
    }
    if (selectedCol >= 0) {
      const td = cells[selectedCol + 1];
      if (td) td.classList.add("cell-selected");
    }
    tr._swbSelectedCol = selectedCol;
  }
  return tr;
}

// Buduje (albo bierze z pamięci i odświeża) JEDEN wiersz tabeli. Wspólne dla zwykłego
// renderu i wirtualnego (virt-rows.js), żeby oba silniki rysowały wiersz identycznie.
// ctx = { model, headers, useExcelLayout, pulseMatches, mergeLayout, cfMapForRender,
//         canReuse, reuseMap, nextRowNodes }
function buildTableRow(ctx, row, rowPos) {
  const { model, headers, useExcelLayout, pulseMatches, mergeLayout, cfMapForRender, canReuse, nextRowNodes } = ctx;
  const reuseKey = getRowSelectionKey(row);
  if (canReuse) {
    const cached = ctx.reuseMap.get(reuseKey);
    // Liczba komórek musi się zgadzać — inaczej to wiersz z innego układu.
    if (cached && cached.childElementCount === headers.length + 1) {
      refreshReusedRow(cached, row, rowPos, model, useExcelLayout, pulseMatches);
      nextRowNodes.set(reuseKey, cached);
      return cached;
    }
  }
  const tr = document.createElement("tr");
  tr.dataset.rowKey = reuseKey;
  tr._swbRow = row; // cell-spill.js: dane wiersza bez szukania po kluczu
  if (focusedCellState && focusedCellState.rowKey === tr.dataset.rowKey
    && !isSingleCellSelection() && !isCellSelectionMode()) tr.classList.add("row-focused");
  if (cellStyleShowSubheaders && row.isSubheader) tr.classList.add("row-subheader");
  if (quickSearchHighlightMode && matchedRowIndexes.size > 0) {
    if (matchedRowIndexes.has(row.rowIndex0)) {
      tr.classList.add("row-matched");
      if (pulseMatches) tr.classList.add("search-match-pulse");
    } else {
      tr.classList.add("row-unmatched");
    }
  }
  if (typeof row.rowIndex0 === "number") {
    tr.dataset.rowIndex = String(row.rowIndex0);
  }
  // Wysokość wiersza: ręczne przeciąganie > jednolita z pola > z pliku (Wymiary z Excela).
  const rowH = swbFixedRowHeight(row, useExcelLayout) || (useExcelLayout ? excelFileRowHeight(row) : 0);
  if (rowH) {
    setRowFixedHeight(tr, rowH);
    tr.classList.add("row-fixed-height");
  }
  const rowHead = document.createElement("td");
  rowHead.className = "row-head";
  rowHead.textContent = model.rowHeadFormatter ? model.rowHeadFormatter(row, rowPos) : String(row.rowIndex0 + 1);
  if (typeof row.rowIndex0 === "number") {
    const rowResizer = document.createElement("div");
    rowResizer.className = "row-resizer";
    rowResizer.dataset.rowIndex = String(row.rowIndex0);
    rowHead.appendChild(rowResizer);
  }
  tr.appendChild(rowHead);
  const matchedCols = highlightMatchedCells ? matchedCellsByRow.get(row.rowIndex0) : null;
  // Notatki komórek (cell-notes.js) — tylko widok „wide”, gdzie kolumna = kolumna arkusza.
  const noteCols = model.mode === "wide" && typeof swbNotesRowCols === "function" && !row.isLongViewRow
    ? swbNotesRowCols(row.rowIndex0) : null;
  row.values.forEach((v, i) => {
    const mergeKey = `${rowPos}:${i}`;
    if (mergeLayout && mergeLayout.covered.has(mergeKey)) return;
    const td = document.createElement("td");
    const displayValue = getDisplayValue(row, i);
    td.textContent = displayValue;
    // BEZ `data-full-text` na komórkach danych: ten atrybut trzymał DRUGĄ kopię tekstu
    // każdej komórki (przy 563×33 to 19 000 zdublowanych łańcuchów w DOM), a czytające
    // go miejsca i tak mają fallback na textContent — który dla <td> jest pełną treścią
    // (CSS przycina tylko wizualnie). Na nagłówkach atrybut ZOSTAJE, bo tam textContent
    // zawiera doklejoną strzałkę sortowania.
    td.dataset.colIndex = String(i);
    if (ctx.narrowCols && ctx.narrowCols.has(i)) td.classList.add(ctx.narrowCols.get(i));
    if (selectedCellState && selectedCellState.rowKey === tr.dataset.rowKey && selectedCellState.colIndex0 === i) {
      td.classList.add("cell-selected");
    }
    if (matchedCols && matchedCols.has(i)) td.classList.add("cell-filter-match");
    if (noteCols && noteCols.has(currentStartCol + i)) td.classList.add("cell-has-note");
    // Znacznik przeliczenia na dziś: róg komórki + treść dla podpowiedzi (hover/tap).
    // Powstaje wyłącznie w buildRows przy włączonym „Przeliczaj formuły z datą",
    // więc odznaczenie opcji (= przebudowa danych) sprząta go automatycznie.
    if (row.recalcCells) {
      const fromFile = row.recalcCells[i];
      if (fromFile !== undefined) {
        td.classList.add("cell-recalced");
        td.dataset.recalcWas = String(fromFile);
      }
    }

    if (mergeLayout) {
      const anchor = mergeLayout.anchors.get(mergeKey);
      if (anchor) {
        if (anchor.rowspan > 1) td.rowSpan = anchor.rowspan;
        if (anchor.colspan > 1) td.colSpan = anchor.colspan;
        td.classList.add("cell-merged");
        if (anchor.ref) td.title = `Scalona komórka: ${anchor.ref}`;
      }
    }

    if (row.cellStyles && row.cellStyles[i]) applyCellStyle(td, row.cellStyles[i]);
    // Układ jak w Excelu: „Zawijaj tekst” z pliku działa w każdej komórce (2026-11-02, decyzja Mateusza:
    // „jeśli to zbliży do Excela — włącz”). Wysokość wiersza zostaje z pliku, nadmiar się ucina jak
    // w Excelu. Bez układu Excela zawijanie dalej tylko z przełącznika w Widoku / paska formatu.
    // (nie przy przewijaniu wirtualnym — jak wysokości z pliku: zawinięte wiersze rozjeżdżały mu pozycje)
    if ((useExcelLayout && row.cellStyles && row.cellStyles[i] && row.cellStyles[i].wrapText)
      || td.classList.contains("cell-wrap")) applyExcelWrap(td, v, true);
    // scalenie: ramki z krawędzi scalenia (dół z ostatniego wiersza, prawa z ostatniej kolumny)
    if (td.classList.contains("cell-merged")) {
      const anchor = mergeLayout && mergeLayout.anchors.get(mergeKey);
      if (anchor) applyMergeEdgeBorders(td, anchor.s, anchor.e);
    }
    // pasek wiersza tabeli Excela — tylko pod komórką bez własnego wypełnienia (formatowanie warunkowe niżej nadpisze)
    if (model.mode === "wide") applyTableHeaderStyle(td, row.rowIndex0, currentStartCol + i);
    if (cellStyleShowFills && model.mode === "wide" && !td.classList.contains("cell-has-fill")) {
      const band = tableBandColorAt(row.rowIndex0, currentStartCol + i);
      if (band) {
        td.classList.add("cell-has-fill", "cell-table-band");
        td.style.background = band;
        td.style.setProperty("--cell-fill", band);
        if (!td.style.color) td.style.color = isLightColor(band) ? "#000000" : "#FFFFFF";
      }
    }
    // kolor z formatu liczbowego ([Red]/[Czerwony] dla ujemnych…) — cell-format.js
    if (row.nfFmt && row.nfFmt[i] && typeof swbApplyNumFmtColor === "function") swbApplyNumFmtColor(td, row, i);
    if (cfMapForRender) applyCfToCell(td, cfMapForRender.draw(tr, row.rowIndex0, currentStartCol + i));
    tr.appendChild(td);
  });
  // punkt odniesienia dla różnicowego odświeżania przy kolejnym renderze
  tr._swbMatched = matchedCols ? Array.from(matchedCols) : null;
  tr._swbSelectedCol = (selectedCellState && selectedCellState.rowKey === reuseKey)
    ? selectedCellState.colIndex0
    : -1;
  nextRowNodes.set(reuseKey, tr);
  return tr;
}

// Wynik formatowania warunkowego na komórce (wiersze danych i wiersze nad nagłówkiem).
function applyCfToCell(td, cf) {
  if (!cf) return;
  if (cf.fontColor) { td.style.color = cf.fontColor; if (isLightColor(cf.fontColor)) td.classList.add("cell-light-text"); }
  if (cf.fillColor) {
    td.classList.add("cell-has-fill");
    const cbg = hexToRgba(cf.fillColor, 1); // pełne krycie, jak w Excelu (2026-10-31)
    if (cbg) { td.style.background = cbg; td.style.setProperty("--cell-fill", cbg); if (!cf.fontColor) td.style.color = isLightColor(cf.fillColor) ? "#000000" : "#FFFFFF"; }
  }
  if (cf.bold != null) td.style.fontWeight = cf.bold ? "700" : "400";
  if (cf.italic != null) td.style.fontStyle = cf.italic ? "italic" : "normal";
  // shortcut: ramka z reguły rysowana jako obwódka całej komórki w kolorze z dxf (bez stylów/boków osobno)
  if (cf.borderColor) td.style.boxShadow = `inset 0 0 0 2px ${cf.borderColor}`;
}

// ── Wiersze NAD nagłówkiem (punkt A1, 2026-10-11) ─────────────────────────────
// Excel pokazuje arkusz od wiersza 1: tytuł, KPI, opisy nad tabelą. Rysujemy je w <thead>
// między literami kolumn a nagłówkiem tabeli — przy przewijaniu odjeżdżają pod przyklejone
// litery, a nagłówek („Zablokuj wiersze nagłówków”) przykleja się jak „Zablokuj okienka”.
// Filtry, sortowanie, szukanie i analizy dalej liczą tylko tabelę POD nagłówkiem — te
// wiersze stoją w miejscu, dokładnie jak wiersze nad zakresem autofiltru w Excelu.
// Przełącznik: Widok → „Wiersze nad nagłówkiem” (domyślnie pokazane).
const ROWS_ABOVE_HEADER_KEY = "swb-rows-above-header-v1";
const PRE_HEADER_MAX_ROWS = 60; // nagłówek bardzo nisko — pokazujemy ostatnie 60 wierszy nad nim
let _preHeaderCache = { key: "", rows: [] };

function rowsAboveHeaderEnabled() {
  try { return localStorage.getItem(ROWS_ABOVE_HEADER_KEY) !== "0"; } catch (_) { return true; }
}

function setRowsAboveHeaderEnabled(on) {
  try { localStorage.setItem(ROWS_ABOVE_HEADER_KEY, on ? "1" : "0"); } catch (_) { /* tryb prywatny */ }
  syncRowsAboveHeaderToggle();
}

function syncRowsAboveHeaderToggle() {
  const btn = /** @type {HTMLButtonElement} */ (document.getElementById("rowsAboveHeaderToggle"));
  if (!btn) return;
  const on = rowsAboveHeaderEnabled();
  btn.setAttribute("aria-pressed", String(on));
  btn.textContent = on ? t("rowsAboveHeaderOn") : t("rowsAboveHeader");
}

// Wiersze 1…(nagłówek−1) bieżącego arkusza w kolumnach tabeli. Puste na całej szerokości
// zostają (jak w Excelu), ale gdy NIC nad nagłówkiem nie ma treści — nie ma czego pokazywać.
function collectPreHeaderRows(colCount) {
  if (!workbook || !currentSheetName || !(currentHeaderRow > 1) || !colCount) return [];
  const sheet = workbook.Sheets[currentSheetName];
  if (!sheet) return [];
  const mode = displayModeEl ? displayModeEl.value : "values";
  const key = [currentSheetName, currentHeaderRow, currentStartCol, colCount, sheetDataStamp, mode, currentLang, recalcDateFormulas ? 1 : 0].join("\u001f");
  if (_preHeaderCache.key === key) return _preHeaderCache.rows;
  const rowMeta = sheet["!rows"] || [];
  const styleIndexForSheet = currentStyleIndexMap ? currentStyleIndexMap.get(currentSheetName) : null;
  const xfStyleAt = (ref) => (styleIndexForSheet ? resolveXfStyleFromIndex(styleIndexForSheet.get(ref), workbook) : null);
  const last = currentHeaderRow - 2; // 0-based: ostatni wiersz nad nagłówkiem
  const first = Math.max(0, last - PRE_HEADER_MAX_ROWS + 1);
  const rows = [];
  let anyContent = false;
  for (let r = first; r <= last; r++) {
    if (rowMeta[r] && rowMeta[r].hidden) continue;
    const values = [];
    const display = [];
    const cellStyles = [];
    for (let i = 0; i < colCount; i++) {
      const ref = XLSX.utils.encode_cell({ r, c: currentStartCol + i });
      const cell = sheet[ref];
      let v = cell && cell.v !== undefined ? cell.v : null; // pusta komórka z samym formatem (t:"z") = null
      let shown = cell && cell.w ? String(cell.w) : (swbMissingCellText(cell) ?? toDisplay(v));
      shown = localizeDisplayedDate(v, shown, cell);
      shown = swbLocalizeCellText(shown, cell, currentLang);
      // jak w buildRows: „Stan na dziś: =TODAY()” pokazuje dzisiejszą wartość (tylko podgląd)
      if (cell && cell.f && recalcDateFormulas && mode !== "formulas"
          && /\b(?:TODAY|NOW)\s*\(/i.test(cell.f) && typeof cfRecomputeCellFormula === "function") {
        const rv = cfRecomputeCellFormula(sheet, cell.f, r);
        if (typeof rv === "string") { v = rv; shown = rv; }
        else if (typeof rv === "number") {
          const fmt = reuseNumberFormat(cell.w, rv);
          if (fmt !== null) { v = rv; shown = fmt; }
        }
      }
      if (mode === "formulas" && cell && cell.f) { v = "=" + cell.f; shown = v; }
      if (v !== null && v !== undefined && v !== "") anyContent = true;
      values.push(v);
      display.push(shown == null ? "" : String(shown));
      cellStyles.push(collapseSharedEdges(extractCellStyle(cell, workbook, xfStyleAt(ref)), r, currentStartCol + i, xfStyleAt));
    }
    rows.push({ rowIndex0: r, values, display, cellStyles, isPreRow: true });
  }
  // formaty z bieżącej sesji (pogrubienie, kolor, format liczb…) — jak w wierszach danych
  if (anyContent && typeof cfmtOverlayRows === "function") cfmtOverlayRows(rows);
  _preHeaderCache = { key, rows: anyContent ? rows : [] };
  return _preHeaderCache.rows;
}

function appendPreHeaderRows(model, headers, narrowCols = null) {
  if (model.mode !== "wide" || !rowsAboveHeaderEnabled()) return 0;
  const pre = collectPreHeaderRows(headers.length);
  if (!pre.length) return 0;
  // Scalenia leżące w całości nad nagłówkiem → colspan/rowspan (tytuły zwykle są scalone).
  const firstR = pre[0].rowIndex0;
  const lastR = pre[pre.length - 1].rowIndex0;
  const shownRows = new Set(pre.map((p) => p.rowIndex0));
  const anchors = new Map();
  const covered = new Set();
  (currentMerges || []).forEach((m) => {
    if (!m || !m.s || !m.e || m.s.r < firstR || m.e.r > lastR) return;
    const c0 = m.s.c - currentStartCol;
    const c1 = Math.min(m.e.c - currentStartCol, headers.length - 1);
    if (c0 < 0 || c0 >= headers.length || c1 < c0) return;
    let rowspan = 0;
    for (let r = m.s.r; r <= m.e.r; r++) if (shownRows.has(r)) rowspan += 1;
    anchors.set(`${m.s.r}:${c0}`, {
      colspan: c1 - c0 + 1,
      rowspan: Math.max(1, rowspan),
      s: { r: m.s.r, c: m.s.c },
      e: { r: m.e.r, c: currentStartCol + c1 },
    });
    for (let r = m.s.r; r <= m.e.r; r++) {
      for (let c = c0; c <= c1; c++) if (r !== m.s.r || c !== c0) covered.add(`${r}:${c}`);
    }
  });
  const useExcelLayout = isExcelLayoutEnabled();
  const preCfMap = cellStyleShowConditionalFormatting ? getSheetCFMap(currentSheetName) : null;
  const frag = document.createDocumentFragment();
  pre.forEach((p) => {
    const tr = document.createElement("tr");
    tr.className = "pre-row";
    tr.dataset.rowIndex = String(p.rowIndex0);
    tr.dataset.rowKey = getRowSelectionKey(p); // „pre:N” — ta sama siatka zaznaczenia co dane
    tr._swbRow = p; // tekst wylewa się na puste komórki obok — cell-spill.js, jak w wierszach danych
    const head = document.createElement("td");
    head.className = "row-head";
    head.textContent = String(p.rowIndex0 + 1);
    tr.appendChild(head);
    const noteCols = typeof swbNotesRowCols === "function" ? swbNotesRowCols(p.rowIndex0) : null;
    for (let i = 0; i < headers.length; i++) {
      const k = `${p.rowIndex0}:${i}`;
      if (covered.has(k)) continue;
      const td = document.createElement("td");
      td.className = "pre-cell";
      td.dataset.colIndex = String(i);
      if (narrowCols && narrowCols.has(i)) td.classList.add(narrowCols.get(i));
      if (noteCols && noteCols.has(currentStartCol + i)) td.classList.add("cell-has-note");
      const text = p.display[i] || "";
      td.textContent = text;
      if (p.cellStyles[i]) applyCellStyle(td, p.cellStyles[i]);
      applyTableHeaderStyle(td, p.rowIndex0, currentStartCol + i);
      if (preCfMap) applyCfToCell(td, preCfMap.draw(tr, p.rowIndex0, currentStartCol + i));
      // „Zawijaj tekst” z pliku w wierszach nad nagłówkiem (Wymiary z Excela) — jak nagłówek z th-wrap:
      // to tytuły i dopiski, którym Excel daje wysoki wiersz (np. „Aktualizacja 1.1: …” w 4 liniach).
      if ((useExcelLayout && p.cellStyles[i] && p.cellStyles[i].wrapText) || td.classList.contains("cell-wrap")) applyExcelWrap(td, p.values ? p.values[i] : text, false);
      const merge = anchors.get(k);
      if (merge) {
        if (merge.colspan > 1) td.colSpan = merge.colspan;
        if (merge.rowspan > 1) td.rowSpan = merge.rowspan;
        td.classList.add("cell-merged");
        applyMergeEdgeBorders(td, merge.s, merge.e);
      }
      tr.appendChild(td);
    }
    frag.appendChild(tr);
  });
  theadEl.appendChild(frag);
  return pre.length;
}

// Edycja komórek nad nagłówkiem: od 2026-10-31 zwykły edytor komórki (openCellEditor),
// zwykłe kliknięcie/dwuklik (ui-controls.js) i zwykłe zaznaczenie — to wiersze „pre:N”
// w widoku zaznaczenia (swbSelView). Dawny osobny edytor i pre-active usunięte.

let _renderedSheet = { wb: null, name: "" }; // arkusz ostatniego renderu (przewinięcie zostaje w tym samym)
function renderTable(modelOrHeaders, maybeRows) {
  const model = Array.isArray(modelOrHeaders)
    ? {
        mode: "wide",
        headers: modelOrHeaders,
        rows: Array.isArray(maybeRows) ? maybeRows : [],
        guideLabels: modelOrHeaders.map((_, i) => XLSX.utils.encode_col(i + currentStartCol)),
        headerRowLabel: String(currentHeaderRow),
        rowHeadFormatter: (row) => String((row?.rowIndex0 ?? 0) + 1),
        editable: true,
      }
    : (modelOrHeaders || { headers: [], rows: [] });
  const renderStartedAt = performance.now();
  const headers = Array.isArray(model.headers) ? model.headers : [];
  const rows = Array.isArray(model.rows) ? model.rows : [];
  // Konsumuj sygnał pulsu trafień raz (żeby nie odpalał się przy zwykłych re-renderach).
  const pulseMatches = animateMatchPulseNextRender;
  animateMatchPulseNextRender = false;

  updateSortControls();
  // Pusty widok (arkusz bez danych / filtr bez trafień): zdejmij stary render — dawniej zostawał
  // ukryty <tbody> i zamontowany nowy silnik ze starymi kluczami (strzałki, skoki z analiz
  // i ResizeObserver dalej przewijały i dorysowywały wiersze poprzedniego widoku).
  const dropStaleBody = () => {
    if (typeof flushCellEditor === "function") flushCellEditor();
    if (typeof swbVirt !== "undefined") swbVirt.unmount();
    if (tbodyEl) tbodyEl.replaceChildren();
  };
  if (!headers.length) {
    dropStaleBody();
    setStatus(t("tableNoData"));
    if (tableScrollbarEl) tableScrollbarEl.classList.add("hidden");
    // plik otwarty, a arkusz bez nagłówków = pusty arkusz, nie ekran startowy „Wczytaj plik”
    if (typeof workbook !== "undefined" && workbook) setEmptyState(t("tableSheetEmpty"), t("tableSheetEmptyHint"), ["tableSheetEmpty", "tableSheetEmptyHint"]);
    else setEmptyState(DEFAULT_EMPTY_TITLE, defaultEmptySub());
    updateCellStats();
    return;
  }
  // pusty arkusz w Edycji: sama siatka (wiersz nagłówka + „duchy” pod nim) — gotowa do wpisywania
  const blankGrid = !rows.length && typeof baseRows !== "undefined" && !baseRows.length && typeof swbIsEditMode === "function" && swbIsEditMode();
  if (!rows.length && !blankGrid) {
    dropStaleBody();
    setStatus(t("statusTableRowsEmpty"));
    if (tableScrollbarEl) tableScrollbarEl.classList.add("hidden");
    // arkusz bez wierszy danych ≠ filtr bez trafień (dawniej „Zmień filtry” także w pustym arkuszu)
    const keys = typeof baseRows !== "undefined" && !baseRows.length ? ["tableSheetEmpty", "tableSheetEmptyHint"] : ["tableNoResults", "tableNoResultsHint"];
    setEmptyState(t(keys[0]), t(keys[1]), keys);
    updateCellStats();
    return;
  }

  showTable();
  // Czy user siedzi w siatce PRZED przebudową? replaceChildren usuwa ofokusowaną
  // komórkę → activeElement leci na <body>, więc po renderze nie dałoby się już tego
  // odczytać. Zapamiętujemy, żeby po sortowaniu/filtrze oddać fokus tam, gdzie był.
  const hadGridFocus = gridHasDomFocus();
  // Otwarta edycja komórki: zatwierdź PRZED przebudową (Safari/iPad nie wysyła blur przy
  // usunięciu pola — wpis przepadał, a edycja zostawała zablokowana). ui-controls.js.
  if (typeof flushCellEditor === "function") flushCellEditor();
  // Przewinięcie zostaje przy przebudowie tego samego układu w tym samym arkuszu (model.keepScroll,
  // renderActiveTable) — jak w starym renderze, gdzie przeglądarka je trzyma.
  // Opróżnienie <tbody> na chwilę skraca tabelę i przeglądarka ucina scrollTop do 0; nowy silnik
  // (virt-rows.js) budował wtedy okno od góry, więc Wyczyść, Wklej czy przeliczenie formuł w połowie
  // długiego arkusza przewijało widok na początek. Sortowanie, filtr, inny arkusz albo plik — od góry, jak dotąd.
  // Samo opróżnienie nie wystarcza, żeby wrócić na górę: przy aktywnej komórce przewinięcie zostawało i po szukaniu
  // w połowie arkusza było widać koniec listy wyników. Dlatego zerujemy je wprost.
  const sameTable = _renderedSheet.wb === workbook && _renderedSheet.name === currentSheetName;
  if (sameTable && model.toTop && tableWrapEl) tableWrapEl.scrollTop = 0;
  const sameSheet = sameTable && !!model.keepScroll;
  const keepScrollTop = sameSheet && tableWrapEl ? tableWrapEl.scrollTop : null;
  const keepView = sameSheet && typeof swbVirt !== "undefined" && swbVirt.isActive() ? swbVirt.viewAnchor() : null;
  _renderedSheet = { wb: workbook, name: currentSheetName };
  if (typeof frameCompact !== "undefined") frameCompact.syncAuto(); // Automatyczna zależy też od arkusza
  theadEl.replaceChildren();
  tbodyEl.replaceChildren();

  const useExcelLayout = isExcelLayoutEnabled();
  const widths = computeColumnWidths(headers, rows, useExcelLayout);
  // Wąskie kolumny z Excela: odstęp wewnętrzny maleje z szerokością (Excel ma 2–3 px). Przy stałych
  // 12 px „WE:” w 40 px kończyło się „W…”, a „Osoba 004” w 73 px — „Osoba…”. Szerokie bez zmian.
  const narrowCols = new Map(); // indeks → klasa
  const zoomNow = (zoomLevelEl && parseFloat(zoomLevelEl.value)) || 1; // szerokości rosną z zoomem — progi też
  if (useExcelLayout) widths.forEach((w, i) => { if (w <= NARROW_COL_PX * zoomNow) narrowCols.set(i, "cell-narrow"); else if (w <= TIGHT_COL_PX * zoomNow) narrowCols.set(i, "cell-tight"); });
  const rowHeaderDigits = String(rows.length + currentHeaderRow).length;
  const rowHeaderWidth = Math.max(42, rowHeaderDigits * 8 + 18);
  // Offset dla sticky 1. kolumny danych (blokada kolumny) = szerokość kolumny numerów.
  if (tableWrapEl) tableWrapEl.style.setProperty("--row-head-w", `${rowHeaderWidth}px`);
  // Układ jak w Excelu: tekst w skali Excela na Macu — 1 pt = 1 px przy 100% (wyrocznia 2026-11-02:
  // „Czwartek” 12 pt ≈ 47 px w Excelu, w apce przy 12,5 px/11 pt było 52 px). Szerokości kolumn są
  // już w pikselach Excela, więc dopiero teraz tekst mieści się tak jak tam (bez „poprze…”, „Niedzi…”).
  // Oba silniki (nowy mierzy wysokości wierszy po narysowaniu).
  const excelFontPx = useExcelLayout && workbook ? getWorkbookDefaultFontSize(workbook) : 0;
  [tableEl, tableWrapEl].forEach((el) => {
    if (!el) return;
    if (excelFontPx > 0) { el.style.setProperty("--cell-font-base", `${excelFontPx}px`); el.style.setProperty("--th-font-base", `${excelFontPx}px`); }
    else { el.style.removeProperty("--cell-font-base"); el.style.removeProperty("--th-font-base"); }
  });

  const colgroup = document.createElement("colgroup");
  const rowHeadCol = document.createElement("col");
  rowHeadCol.style.width = `${rowHeaderWidth}px`;
  colgroup.appendChild(rowHeadCol);
  widths.forEach((w) => {
    const col = document.createElement("col");
    col.style.width = `${w}px`;
    colgroup.appendChild(col);
  });
  tableEl.replaceChildren();
  tableEl.appendChild(colgroup);
  tableEl.appendChild(theadEl);
  tableEl.appendChild(tbodyEl);
  if (tableWrapEl) tableWrapEl.dataset.renderedSheet = currentSheetName || ""; // widok startowy z Excela czeka na swój arkusz

  const guideRow = document.createElement("tr");
  guideRow.className = "guide-row";
  const corner = document.createElement("th");
  corner.className = "corner-cell";
  corner.textContent = "";
  guideRow.appendChild(corner);
  headers.forEach((_, i) => {
    const th = document.createElement("th");
    th.className = "guide-cell";
    th.setAttribute("scope", "col");
    const guideLabel = Array.isArray(model.guideLabels) && model.guideLabels[i] ? model.guideLabels[i] : XLSX.utils.encode_col(i + currentStartCol);
    th.textContent = guideLabel;
    th.dataset.fullText = guideLabel; // [EN] Full label for truncated header tooltip
    const resizer = document.createElement("div");
    resizer.className = "col-resizer";
    resizer.dataset.colIndex = String(i);
    th.appendChild(resizer);
    guideRow.appendChild(th);
  });
  theadEl.appendChild(guideRow);
  const preRowCount = appendPreHeaderRows(model, headers, narrowCols);
  if (tableWrapEl) tableWrapEl.classList.toggle("has-pre-rows", preRowCount > 0);

  const headRow = document.createElement("tr");
  headRow.className = "header-row";
  const rowHead = document.createElement("th");
  rowHead.className = "row-head";
  rowHead.setAttribute("scope", "row");
  const headerRowLabel = model.headerRowLabel || String(currentHeaderRow);
  rowHead.textContent = headerRowLabel;
  rowHead.dataset.fullText = headerRowLabel; // [EN] Full label for truncated header tooltip
  headRow.appendChild(rowHead);
  const headerMergeLayout = model.mode === "wide" ? computeHeaderMergeLayout(headers.length) : null;
  const filteredCols = swbFilteredColumns(); // znaczek lejka (value-filter.js)
  for (let i = 0; i < headers.length; i++) {
    if (headerMergeLayout && headerMergeLayout.covered.has(i)) continue;
    const h = headers[i];
    const th = document.createElement("th");
    th.setAttribute("scope", "col");
    th.dataset.sortHeader = h; // sort przez delegację na theadEl (bez N listenerów przy każdym renderze)
    th.dataset.colIndex = String(i); // menu nagłówka / zmiana nazwy (header-edit.js)
    // Pusta komórka nagłówka: nazwa kolumny to litera (A, B…) — potrzebna do filtrów, ale w samym
    // wierszu nagłówka Excel pokazuje pustkę (litera i tak stoi w wierszu nad nim).
    const headCellEmpty = model.mode === "wide" && h === XLSX.utils.encode_col(i + currentStartCol) && swbHeaderCellEmpty(i);
    th.textContent = headCellEmpty ? "" : h;
    th.dataset.fullText = h; // [EN] Header text without sort arrow — for truncated tooltip
    if (currentHeaderStyles[i]) applyCellStyle(th, currentHeaderStyles[i]);
    // „Zawijaj tekst” z pliku w wierszu nagłówka (Excel: „ile ogl.” w dwóch liniach) — w treści
    // komórek dalej steruje przełącznik w Widoku, ale nagłówek ma w pliku wysokość na kilka linii
    if (useExcelLayout && currentHeaderStyles[i] && currentHeaderStyles[i].wrapText) th.classList.add("th-wrap");
    if (model.mode === "wide") applyTableHeaderStyle(th, currentHeaderRow - 1, i + currentStartCol); // nagłówek tabeli Excela
    if (narrowCols.has(i)) th.classList.add(narrowCols.get(i));

    if (headerMergeLayout) {
      const merge = headerMergeLayout.anchors.get(i);
      if (merge) {
        th.colSpan = merge.colspan;
        th.classList.add("cell-merged");
        if (merge.ref) th.title = `Scalona komórka: ${merge.ref}`;
      }
    }

    const primarySort = multiSortState[0];
    if (primarySort && primarySort.col === h) {
      const arrow = document.createElement("span");
      arrow.className = "sort-arrow";
      arrow.textContent = primarySort.dir === "asc" ? "▲" : "▼";
      th.appendChild(arrow);
    }
    if (filteredCols.has(h)) {
      th.classList.add("col-filtered");
      const mark = document.createElement("span");
      mark.className = "col-filter-mark";
      mark.setAttribute("role", "img");
      mark.setAttribute("aria-label", t("vfColumnFiltered"));
      mark.innerHTML = '<svg width="10" height="10" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M2 3h20l-8 10v8l-4-2v-6z"/></svg>';
      th.appendChild(mark);
    }

    headRow.appendChild(th);
  }
  theadEl.appendChild(headRow);

  const limit = Math.max(1, parseInt(maxRowsEl.value || "200", 10));
  const rowsShown = rows.slice(0, limit);
  const mergeLayout = model.mode === "wide" ? computeMergeLayout(rowsShown, headers.length) : null;

  // Formatowanie warunkowe: kolor/tło per komórka (tylko widok „wide" — w „long"
  // komórki są przeukładane, więc odwołania CF nie mają sensu).
  const cfMapForRender = (cellStyleShowConditionalFormatting && model.mode === "wide")
    ? getSheetCFMap(currentSheetName)
    : null;

  // Ponowne użycie wierszy: bezpieczne tylko, gdy nic nie zmieniło TREŚCI komórek
  // (envKey), nie ma scaleń (zależą od widocznego zakresu) i nie jest otwarty edytor.
  const envKey = computeRenderEnvKey(model, headers, useExcelLayout, limit, !!cfMapForRender) + "\u0001n" + [...narrowCols].map(([i, k]) => `${i}${k[5]}`).join(",");
  const mergesActive = !!(mergeLayout && ((mergeLayout.anchors && mergeLayout.anchors.size > 0) || (mergeLayout.covered && mergeLayout.covered.size > 0)));
  const editorOpen = typeof activeCellEditor !== "undefined" && !!activeCellEditor;
  const reuseBlocked = mergesActive || editorOpen || (typeof window !== "undefined" && window.__swbNoRowReuse === true);
  const canReuse = !reuseBlocked && envKey === _rowNodeEnvKey && _rowNodeCache.size > 0;
  const nextRowNodes = new Map();

  const rowCtx = {
    model, headers, useExcelLayout, pulseMatches, mergeLayout, cfMapForRender, narrowCols,
    canReuse, reuseMap: _rowNodeCache, nextRowNodes, scrollTop: keepScrollTop, viewAnchor: keepView,
  };
  // Nowy silnik tabeli (virt-rows.js): w DOM tylko okno widocznych wierszy + zapas.
  // Sam decyduje, czy może przejąć ten render (włączony, dość wierszy, bez zawijania wszystkich
  // komórek, scalenia do 300 wierszy — liczy ich układ dla całego arkusza); jeśli nie — po staremu.
  const virtual = typeof swbVirt !== "undefined" && swbVirt.mount(rowCtx, rows, envKey);
  if (!virtual) {
    const tbodyFragment = document.createDocumentFragment();
    rowsShown.forEach((row, rowPos) => tbodyFragment.appendChild(buildTableRow(rowCtx, row, rowPos)));
    tbodyEl.appendChild(tbodyFragment);
    // Pomiar kosztu tej przebudowy (do następnej klatki) → limit wierszy na miarę urządzenia.
    // Tylko stary render: w nowym koszt nie zależy od liczby wierszy.
    if (typeof renderBudget !== "undefined") renderBudget.measureRender(rowsShown.length * (headers.length + 1), renderStartedAt);
  }
  // Pamiętamy TYLKO wiersze faktycznie narysowane — żeby nie hodować odłączonych węzłów.
  _rowNodeCache = nextRowNodes;
  _rowNodeEnvKey = reuseBlocked ? "" : envKey;
  cfShownDay = cfToday();

  updateTableStatus(model);
  syncFocusedCellInDom({ clearMissing: true, focusDom: hadGridFocus });
  syncSelectedCellInDom({ clearMissing: true });
  syncRangeHighlightInDom();
  updateCellStats();
  applyZoom();
  applyFreezeHeaders();
  // Odczyty layoutu zależne od świeżo wstawionych wierszy (scrollTop dla FAB-a „do góry",
  // scrollWidth dla poziomego paska) robimy w rAF — po naturalnym layoucie przeglądarki.
  // Wcześniej biegły synchronicznie w środku renderu i wymuszały pełny reflow tabeli
  // (forced reflow). Jedna klatka opóźnienia jest niewidoczna, a zadanie renderu kończy
  // się szybciej → płynniejsze sort/filtr/toggle na słabszych urządzeniach.
  requestAnimationFrame(() => {
    if (typeof updateScrollTopFab === "function") updateScrollTopFab();
    syncHorizontalScrollbar();
  });
  if (typeof swbSpill !== "undefined") swbSpill.invalidate(); // tekst na puste komórki obok (nowy układ kolumn)
}

// Pusty odstęp w środku danych (widoczny jak w Excelu) to nie rekord — raport i Spisywanie go pomijają.
function swbRowHasData(row) {
  return !!row && Array.isArray(row.values) && row.values.some((v) => v !== null && v !== undefined && String(v).trim() !== "");
}

function buildRows(sheet, headerRow, wb) {
  const originalRange = XLSX.utils.decode_range(sheet["!ref"]);
  const range = computeEffectiveSheetRange(sheet, headerRow);
  // wiersze i kolumny wstawione w tej sesji są widoczne, choć puste (row-ops-ui.js; kopia w build-rows-core.js)
  const kept = typeof swbRowOpsUi !== "undefined" && swbRowOpsUi ? swbRowOpsUi.kept(currentSheetName) : null;
  if (kept) {
    kept.rows.forEach((r) => { if (r > range.e.r) range.e.r = r; });
    kept.cols.forEach((c) => { if (c < range.s.c) range.s.c = c; if (c > range.e.c) range.e.c = c; });
  }
  const colMeta = sheet["!cols"] || [];
  const rowMeta = sheet["!rows"] || [];
  const merges = Array.isArray(sheet["!merges"]) ? sheet["!merges"] : [];
  const styleIndexForSheet = currentStyleIndexMap ? currentStyleIndexMap.get(currentSheetName) : null;
  const xfStyleAt = (ref) => (styleIndexForSheet ? resolveXfStyleFromIndex(styleIndexForSheet.get(ref), wb) : null);

  // Cache stylów i zwijania krawędzi per indeks XF — zamiast 200 tys. wywołań extractCellStyle
  // i 600 tys. encode_cell na dużym arkuszu liczymy każdy unikalny styl XF raz.
  const xfsArr = wb && wb.Styles ? (wb.Styles.CellXf || wb.Styles.CellXfs || wb.Styles.cellXfs) : null;
  const xfCount = Array.isArray(xfsArr) ? xfsArr.length : 0;
  /** @type {any[]} */ const xfBaseStyles = new Array(xfCount);
  /** @type {any[]} */ const xfFills = new Array(xfCount);
  /** @type {any[]} */ const xfCollapsed = new Array(xfCount * 4);
  const xfTopW = new Uint8Array(xfCount);
  const xfBotW = new Uint8Array(xfCount);
  const xfLeftW = new Uint8Array(xfCount);
  const xfRightW = new Uint8Array(xfCount);
  xfTopW.fill(255);
  function ensureXfStyle(sIdx) {
    const xfStyle = resolveXfStyleFromIndex(sIdx, wb);
    xfFills[sIdx] = xfStyle ? xfStyle.fill : null;
    const base = xfStyle ? extractCellStyle(null, wb, xfStyle) : null;
    xfBaseStyles[sIdx] = base;
    const b = xfStyle && xfStyle.border;
    xfTopW[sIdx] = b ? borderEdgeWeight(b.top || b.Top) : 0;
    xfBotW[sIdx] = b ? borderEdgeWeight(b.bottom || b.Bottom) : 0;
    xfLeftW[sIdx] = b ? borderEdgeWeight(b.left || b.Left) : 0;
    xfRightW[sIdx] = b ? borderEdgeWeight(b.right || b.Right) : 0;
  }
  function collapsedXfStyle(sIdx, hideTop, hideLeft) {
    const mask = (hideTop ? 1 : 0) | (hideLeft ? 2 : 0);
    if (mask === 0) return xfBaseStyles[sIdx];
    const slot = sIdx * 4 + mask;
    let cached = xfCollapsed[slot];
    if (cached !== undefined) return cached;
    const base = xfBaseStyles[sIdx];
    const b = base && base.border;
    if (!b) {
      xfCollapsed[slot] = base;
      return base;
    }
    const out = { ...b };
    if (hideTop) { out.top = null; out.Top = null; }
    if (hideLeft) { out.left = null; out.Left = null; }
    cached = { ...base, border: out, hasBorder: hasCustomBorder(out) };
    xfCollapsed[slot] = cached;
    return cached;
  }

  const startCol = range.s.c;
  const colCount = range.e.c - startCol + 1;
  /** @type {string[]} */
  const colLetters = new Array(colCount);
  for (let ci = 0; ci < colCount; ci++) colLetters[ci] = XLSX.utils.encode_col(startCol + ci);
  const leftOfRangeCol = startCol > 0 ? XLSX.utils.encode_col(startCol - 1) : "";
  const prevRowXf = new Int32Array(colCount);
  prevRowXf.fill(-1);

  const rawHeaders = [];
  const headerStyles = [];
  const hdrRowStr = String(headerRow);
  for (let ci = 0; ci < colCount; ci++) {
    const c = startCol + ci;
    const ref = colLetters[ci] + hdrRowStr;
    const cell = sheet[ref];
    const v = cell ? cell.v : null;
    rawHeaders.push(v ? (v instanceof Date ? toDisplay(v) : String(v).trim()) : colLetters[ci]);
    if (styleIndexForSheet) {
      const sIdx = styleIndexForSheet.get(ref);
      prevRowXf[ci] = sIdx !== undefined ? sIdx : -1;
    }
    headerStyles.push(wb ? collapseSharedEdges(extractCellStyle(cell, wb, xfStyleAt(ref)), headerRow - 1, c, xfStyleAt) : null);
  }
  const headers = makeHeadersUnique(rawHeaders);
  const duplicateHeaderCount = rawHeaders.length - new Set(rawHeaders).size;
  const rows = [];
  let formulaCount = 0;
  let formulaMissingResultCount = 0;
  let commentCount = 0;
  let hyperlinkCount = 0;
  const modeFormulas = displayModeEl.value === "formulas";
  const hasVolatileDates = !modeFormulas && recalcDateFormulas && typeof cfRecomputeCellFormula === "function"
    && (currentVolatileDateSheets === null || currentVolatileDateSheets.has(currentSheetName));
  // Puste wiersze W ŚRODKU danych są zawsze widoczne, jak w Excelu (Mateusz, 2026-12-11);
  // puste na końcu odpadają same, bo zakres kończy się na ostatnim wierszu z treścią.
  for (let r = headerRow; r <= range.e.r; r++) {
    const rowStr = String(r + 1);
    const values = new Array(colCount);
    const display = new Array(colCount);
    const cellStyles = new Array(colCount);
    // Mapa „ta komórka pokazuje wynik PRZELICZONY na dziś, a w pliku było co innego".
    // Alokowana leniwie — na typowym arkuszu takich komórek nie ma wcale.
    let recalcCells = null;
    let prevXf = leftOfRangeCol && styleIndexForSheet ? (styleIndexForSheet.get(leftOfRangeCol + rowStr) ?? -1) : -1;
    for (let ci = 0; ci < colCount; ci++) {
      const c = startCol + ci;
      const ref = colLetters[ci] + rowStr;
      const cell = sheet[ref];
      let v = cell && cell.v !== undefined ? cell.v : null; // pusta komórka z samym formatem (t:"z") = null
      let shown = cell && cell.w ? String(cell.w) : (swbMissingCellText(cell) ?? toDisplay(v));
      shown = localizeDisplayedDate(v, shown, cell);
      shown = swbLocalizeCellText(shown, cell, currentLang);
      if (cell && cell.f) {
        formulaCount += 1;
        if (cell.v == null && cell.w == null) formulaMissingResultCount += 1;
        // Odśwież formuły zależne od dziś (TODAY/NOW) — np. „Długość dni" liczone do
        // bieżącej daty — żeby nie trzeba było wcześniej otwierać pliku w Excelu.
        // Tylko PODGLĄD (nie zapisujemy); nieobsługiwane/między-arkuszowe → zostaje wartość z pliku.
        if (hasVolatileDates && /\b(?:TODAY|NOW)\s*\(/i.test(cell.f)) {
          const rv = cfRecomputeCellFormula(sheet, cell.f, r);
          if (rv !== null) {
            const fromFile = shown; // co pokazywał Excel (wartość z dnia zapisu pliku)
            if (typeof rv === "string") { v = rv; shown = rv; }
            else if (typeof rv === "boolean") { v = rv; shown = rv ? "TRUE" : "FALSE"; }
            else if (typeof rv === "number") {
              const fmt = reuseNumberFormat(cell.w, rv);
              if (fmt !== null) { v = rv; shown = fmt; }
            }
            // Znaczymy TYLKO realną różnicę. Formuła z TODAY(), która i tak daje to samo,
            // nie ma o czym informować — znacznik ma być rzadki, żeby coś znaczył.
            if (shown !== fromFile) {
              if (!recalcCells) recalcCells = {};
              recalcCells[ci] = fromFile;
            }
          }
        }
      }
      if (cell && Array.isArray(cell.c) && cell.c.length) commentCount += 1;
      if (cell && cell.l && (cell.l.Target || cell.l.target)) hyperlinkCount += 1;
      if (modeFormulas && cell && cell.f) {
        v = "=" + cell.f;
        shown = v;
      }
      values[ci] = v;
      display[ci] = shown;

      let style = null;
      const sIdx = styleIndexForSheet ? (styleIndexForSheet.get(ref) ?? -1) : -1;
      const topXf = prevRowXf[ci];
      prevRowXf[ci] = sIdx;
      if (wb) {
        if (sIdx >= 0 && sIdx < xfCount) {
          if (xfTopW[sIdx] === 255) ensureXfStyle(sIdx);
          if (!cell || !cell.s || cell.s === xfFills[sIdx]) {
            const base = xfBaseStyles[sIdx];
            if (!base || !base.hasBorder || (xfTopW[sIdx] === 0 && xfLeftW[sIdx] === 0)) {
              style = base;
            } else {
              let hideTop = false;
              const wTop = xfTopW[sIdx];
              if (wTop > 0 && topXf >= 0 && topXf < xfCount) {
                if (xfTopW[topXf] === 255) ensureXfStyle(topXf);
                if (xfBotW[topXf] >= wTop) hideTop = true;
              }
              let hideLeft = false;
              const wLeft = xfLeftW[sIdx];
              if (wLeft > 0 && prevXf >= 0 && prevXf < xfCount) {
                if (xfTopW[prevXf] === 255) ensureXfStyle(prevXf);
                if (xfRightW[prevXf] >= wLeft) hideLeft = true;
              }
              style = collapsedXfStyle(sIdx, hideTop, hideLeft);
            }
          } else {
            style = collapseSharedEdges(extractCellStyle(cell, wb, xfStyleAt(ref)), r, c, xfStyleAt);
          }
        } else if (cell && cell.s) {
          style = collapseSharedEdges(extractCellStyle(cell, wb, null), r, c, xfStyleAt);
        }
      }
      prevXf = sIdx;
      cellStyles[ci] = style;
    }
    rows.push({ values, display, rawValues: values, rowIndex0: r, cellStyles, recalcCells });
  }
  // Wymiary z Excela: szerokości kolumn (z !cols, wyrównane do wyświetlanego zakresu od range.s.c)
  // i wysokości wierszy (z !rows, mapa po 0-based indeksie wiersza = rowIndex0). Konsumuje je
  // computeColumnWidths / render przy włączonym przełączniku „Wymiary z Excela".
  const colWidths = headers.map((_, i) => colMeta[range.s.c + i] || null);
  const rowHeights = {};
  for (let i = 0; i < rowMeta.length; i++) {
    if (rowMeta[i]) rowHeights[i] = rowMeta[i];
  }
  return {
    headers,
    headerStyles,
    rows,
    startCol: range.s.c,
    merges,
    colWidths,
    rowHeights,
    stats: {
      duplicateHeaderCount,
      formulaCount,
      formulaMissingResultCount,
      commentCount,
      hyperlinkCount,
      mergeRegions: merges.length,
      mergedCells: merges.reduce((sum, merge) => sum + ((merge.e.r - merge.s.r + 1) * (merge.e.c - merge.s.c + 1)), 0),
      hiddenColumns: colMeta.filter((meta) => meta && meta.hidden).length,
      hiddenRows: rowMeta.filter((meta) => meta && meta.hidden).length,
      sourceRange: XLSX.utils.encode_range(originalRange),
      effectiveRange: XLSX.utils.encode_range(range),
    },
  };
}

const BUILD_ROWS_WORKER_MIN_ROWS = 2500; // [EN] Worker only for large sheets — sync path stays default
let buildRowsWorker = null;
let buildRowsWorkerJobId = 0;

function estimateBuildRowsRows(sheet, headerRow) {
  if (!sheet || !sheet["!ref"]) return 0;
  try {
    const range = XLSX.utils.decode_range(sheet["!ref"]);
    return Math.max(0, range.e.r - Math.max(1, headerRow || 1) + 1);
  } catch {
    return 0;
  }
}

function collectBuildRowsWorkerOptions() {
  const styleMap = currentStyleIndexMap && currentSheetName ? currentStyleIndexMap.get(currentSheetName) : null;
  return {
    styleIndexEntries: styleMap ? Array.from(styleMap.entries()) : null,
    displayMode: displayModeEl ? displayModeEl.value : "values",
    locale: (typeof I18N !== "undefined" && I18N[currentLang]) ? I18N[currentLang].locale : "pl-PL",
    lang: typeof currentLang !== "undefined" ? currentLang : "pl",
    kept: typeof swbRowOpsUi !== "undefined" && swbRowOpsUi ? swbRowOpsUi.kept(currentSheetName) : null,
  };
}

function getBuildRowsWorker() {
  if (buildRowsWorker) return buildRowsWorker;
  if (typeof Worker === "undefined") return null;
  try {
    const v = typeof APP_BUILD_VERSION !== "undefined" ? APP_BUILD_VERSION : "1";
    const w = buildRowsWorker = new Worker(`app/build-rows-worker.js?v=${encodeURIComponent(v)}`);
    w.addEventListener("error", () => {
      try { w.terminate(); } catch (_) { /* noop */ }
      if (buildRowsWorker === w) buildRowsWorker = null;
    });
    // Skrypty wątku mogą nie przyjść (milcząca sieć): po limicie to błąd i wiersze liczą się w głównym wątku.
    const alive = new Promise((resolve) => { ["message", "error"].forEach((type) => w.addEventListener(type, resolve, { once: true })); });
    swbWithin(alive, SWB_OPEN_LIMITS.wasm).catch(() => w.dispatchEvent(new Event("error")));
    w.postMessage({ type: "ping" });
    return w;
  } catch {
    return null;
  }
}

let buildRowsWorkerBusy = 0;

function releaseIdleBuildRowsWorker() {
  if (!buildRowsWorker || buildRowsWorkerBusy > 0) return false;
  try { buildRowsWorker.terminate(); } catch (_) { /* noop */ }
  buildRowsWorker = null;
  return true;
}

function buildRowsViaWorker(sheet, headerRow, wb) {
  const worker = getBuildRowsWorker();
  if (!worker) return Promise.reject(new Error("worker unavailable"));
  swbFillMissingCellText({ Sheets: { [currentSheetName]: sheet }, Workbook: wb?.Workbook }); // wątek roboczy nie umie sformatować komórek wpisanych w aplikacji
  const id = ++buildRowsWorkerJobId;
  buildRowsWorkerBusy++;
  return new Promise((resolve, reject) => {
    const done = () => { buildRowsWorkerBusy = Math.max(0, buildRowsWorkerBusy - 1); };
    const onMessage = (event) => {
      const msg = event.data || {};
      if (msg.id !== id) return;
      worker.removeEventListener("message", onMessage);
      worker.removeEventListener("error", onError);
      done();
      if (msg.ok) resolve(msg.result);
      else reject(new Error(msg.error || "buildRows worker failed"));
    };
    const onError = () => {
      worker.removeEventListener("message", onMessage);
      worker.removeEventListener("error", onError);
      done();
      reject(new Error("buildRows worker error"));
    };
    worker.addEventListener("message", onMessage);
    worker.addEventListener("error", onError);
    try {
      worker.postMessage({
        type: "buildRows",
        id,
        sheet,
        headerRow,
        workbook: wb,
        options: collectBuildRowsWorkerOptions(),
      });
    } catch (e) {
      worker.removeEventListener("message", onMessage);
      worker.removeEventListener("error", onError);
      done();
      reject(e);
    }
  });
}

async function buildRowsAsync(sheet, headerRow, wb) {
  const needsSyncRecalc = recalcDateFormulas && displayModeEl && displayModeEl.value !== "formulas";
  const rowEst = estimateBuildRowsRows(sheet, headerRow);
  if (needsSyncRecalc || rowEst < BUILD_ROWS_WORKER_MIN_ROWS) {
    return buildRows(sheet, headerRow, wb); // [EN] Sync path — no extra rAF frame (was causing visible “loading” beat)
  }
  try {
    return await buildRowsViaWorker(sheet, headerRow, wb);
  } catch (_) {
    return buildRows(sheet, headerRow, wb);
  }
}

// Sort nagłówków: jeden listener na thead (przetrwa replaceChildren w renderTable).
if (theadEl && !theadEl.dataset.sortClickBound) {
  theadEl.dataset.sortClickBound = "1";
  theadEl.addEventListener("click", (e) => {
    if (/** @type {Element} */ (e.target).closest(".col-resizer, input")) return; // pole zmiany nazwy ≠ sortowanie
    const th = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("th[data-sort-header]"));
    if (!th) return;
    const h = th.dataset.sortHeader;
    if (!h) return;
    // pusta kolumna bez nazwy (np. nowy skoroszyt): klik = wpisz nazwę, sortować i tak nie ma czego
    const col = parseInt(th.dataset.colIndex || "", 10);
    if (typeof swbHeaderIsBlankColumn === "function" && swbHeaderIsBlankColumn(col)) { swbOpenHeaderEditor(col, { blank: true }); return; }
    if (sortState.col === h) setPrimarySort(h, sortState.dir === "asc" ? "desc" : "asc");
    else setPrimarySort(h, "asc");
    if (tableViewMode !== "long") sortRows();
    updateSortControls();
    renderActiveTable();
  });
}

// Wejście do siatki z klawiatury: Tab ląduje na komórce z tabindex="0" (roving),
// a ten listener przekłada fokus DOM na model zaznaczania. Jeden listener na tabeli (komórki nad
// nagłówkiem leżą w thead) — przeżywa replaceChildren w renderTable, tak jak sort na thead.
// gridFocusSyncing odcina pętlę: nasz focusGridCell() → focusin → setFocusedCell() → …
if (tableEl && !tableEl.dataset.gridFocusBound) {
  tableEl.dataset.gridFocusBound = "1";
  tableEl.addEventListener("focusin", (e) => {
    if (gridFocusSyncing) return;
    const td = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target)?.closest?.("td[data-col-index]"));
    if (!td) return; // m.in. fokus inputa edytora komórki — tam stan jest już ustawiony
    const rowKey = td.parentElement?.dataset.rowKey || "";
    const colIndex0 = parseInt(td.dataset.colIndex || "", 10);
    if (!rowKey || !Number.isFinite(colIndex0)) return;
    if (focusedCellState && focusedCellState.rowKey === rowKey && focusedCellState.colIndex0 === colIndex0) return;
    setFocusedCell(rowKey, colIndex0, { scroll: false });
  });
}
