// @ts-check
// changed-rows.js — filtr „Zmienione wiersze” (Mateusz 2026-11-20: po Wpisywaniu chcę zobaczyć, co zmieniłem).
//
// Dwa zakresy:
//   • „niezapisane” — wiersze z komórkami w pendingEdits bieżącego arkusza (po Zapisz znikają; pendingEdits
//     zostaje, bo plik składamy zawsze z oryginału, więc odejmujemy to, co trafiło do ostatniego zapisu),
//   • „od otwarcia pliku” — każda komórka zmieniona w tej sesji z plikiem, także już zapisana
//     (ponowne wczytanie po operacji na arkuszu ich nie gubi; nowy plik — od zera).
// Wpięte jak „Tylko wiersze z notatkami”: warunek w swbBuildRowFilter (workbook.js), licznik filtrów,
// chip z ✕ (filter-bar.js). Po wyjściu z Wpisywania dymek ma „Pokaż zmienione” (entry.js).

/** @type {"" | "unsaved" | "all"} */
let swbChangedOnly = "";
/** @type {Map<string, Set<number>>} arkusz → numery wierszy (od 0) zmienione od otwarcia pliku */
const swbChangedSinceOpen = new Map();
/** Zmiany wpisane już do pliku w pamięci przez operację na arkuszu, ale jeszcze niezapisane na dysk. @type {Map<string, Set<number>>} */
const swbChangedCarried = new Map();
/** Stan poprawek z ostatniego udanego zapisu: arkusz → komórka → wpis. @type {Map<string, Map<string, string>>} */
let swbChangedSaved = new Map();
/** @type {{ wb: any, edits: Map<string, Map<string, string>> } | null} plik zbudowany, zapis jeszcze trwa */
let swbChangedBuild = null;
let swbChangedSaves = 0; // ile razy zapisano plik
const swbChangedOnlyEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("changedOnly"));

/** Wiersz (od 0) z adresu komórki „C7” → 6. */
function swbRowFromRef(/** @type {string} */ cellRef) {
  const m = /([0-9]+)$/.exec(String(cellRef || ""));
  return m ? Number(m[1]) - 1 : -1;
}

/** Wołane z recordPendingEdit (workbook.js) przy każdej zmianie komórki. */
function swbNoteChangedCell(/** @type {string} */ sheetName, /** @type {string} */ cellRef) {
  const r = swbRowFromRef(cellRef);
  // @ts-ignore — undo.js: zapis na próbę zaraz się cofnie
  if (!sheetName || r < 0 || undoTrialOn) return;
  let set = swbChangedSinceOpen.get(sheetName);
  if (!set) { set = new Set(); swbChangedSinceOpen.set(sheetName, set); }
  set.add(r);
}

/** Zbiór wierszy do pokazania dla bieżącego arkusza albo null, gdy filtr wyłączony. */
function swbChangedRowSet() {
  if (!swbChangedOnly) return null;
  // @ts-ignore — globalne z core.js
  const sheet = typeof currentSheetName === "string" ? currentSheetName : "";
  const out = swbUnsavedRows(sheet);
  if (swbChangedOnly === "all") (swbChangedSinceOpen.get(sheet) || []).forEach((/** @type {number} */ r) => out.add(r));
  return out;
}

// Wpis do porównania; wynik formuły pomijamy, bo przelicza się sam.
const swbEditKey = (/** @type {any} */ p) => JSON.stringify(p && p.f ? { ...p, v: 0, t: 0, err: 0 } : p);

/** Wiersze arkusza z czymś, czego nie ma w zapisanym pliku. */
function swbUnsavedRows(/** @type {string} */ sheet) {
  const out = new Set(swbChangedCarried.get(sheet) || []);
  // @ts-ignore — globalne z core.js
  const pend = (typeof pendingEdits !== "undefined" && pendingEdits && pendingEdits[sheet]) || {};
  const saved = swbChangedSaved.get(sheet) || new Map();
  const add = (/** @type {string} */ ref) => { const r = swbRowFromRef(ref); if (r >= 0) out.add(r); };
  Object.keys(pend).forEach((ref) => { if (!saved.has(ref) || saved.get(ref) !== swbEditKey(pend[ref])) add(ref); });
  saved.forEach((/** @type {string} */ _, /** @type {string} */ ref) => { if (!(ref in pend)) add(ref); }); // cofnięte po zapisie
  return out;
}

/** Plik właśnie jest składany (buildOutputBytes). */
function swbChangedBuilt() {
  // @ts-ignore — globalne z core.js
  const all = Object.entries(pendingEdits || {});
  // @ts-ignore — globalne z core.js
  swbChangedBuild = { wb: workbook, edits: new Map(all.map(([sheet, cells]) => [sheet, new Map(Object.entries(cells || {}).map(([ref, p]) => [ref, swbEditKey(p)]))])) };
}
/** Zapis się udał (markSavedAfterBuild). */
function swbChangedSavedNow() {
  const b = swbChangedBuild;
  swbChangedBuild = null;
  // @ts-ignore — globalne z core.js
  if (!b || b.wb !== workbook) return; // w trakcie zapisu plik wczytano od nowa — numery wierszy są już inne
  swbChangedSaved = b.edits;
  swbChangedSaves += 1;
  swbChangedCarried.clear();
  // @ts-ignore — cell-notes.js
  if (swbChangedOnly === "unsaved" && typeof swbRerunFilters === "function") swbRerunFilters();
}

function swbChangedSyncUi() {
  if (!swbChangedOnlyEl) return;
  swbChangedOnlyEl.value = swbChangedOnly;
  const tt = (/** @type {string} */ k) => (typeof t === "function" ? t(k) : k);
  const label = document.getElementById("changedOnlyLabel");
  if (label) label.textContent = tt("changedOnlyLabel");
  const opts = { "": "changedOnlyOff", unsaved: "changedOnlyUnsaved", all: "changedOnlyAll" };
  Array.from(swbChangedOnlyEl.options).forEach((o) => { o.textContent = tt(opts[/** @type {"" | "unsaved" | "all"} */ (o.value)]); });
}

function swbSetChangedOnly(/** @type {string} */ mode, { rerun = true } = {}) {
  swbChangedOnly = mode === "unsaved" || mode === "all" ? mode : "";
  swbChangedSyncUi();
  // @ts-ignore — cell-notes.js
  if (rerun && typeof swbRerunFilters === "function") swbRerunFilters();
}

/** Zmienione wiersze przed wczytaniem pliku od nowa (pendingEdits zaraz się wyzerują). */
function swbChangedCarry() {
  // @ts-ignore — globalne z core.js
  new Set([...Object.keys(pendingEdits || {}), ...swbChangedSaved.keys()]).forEach((sheet) => swbChangedCarried.set(sheet, swbUnsavedRows(sheet)));
  swbChangedSaved = new Map();
}
/** Kopia i powrót przy Cofnij operacji na całym pliku (sheet-ops-ui.js fileState). */
function swbChangedState() { return { carried: new Map([...swbChangedCarried].map(([k, set]) => [k, new Set(set)])), saved: swbChangedSaved, saves: swbChangedSaves }; }
function swbChangedRestore(/** @type {ReturnType<typeof swbChangedState>} */ s) {
  swbChangedCarried.clear();
  s.carried.forEach((set, k) => swbChangedCarried.set(k, set));
  swbChangedSaved = s.saved;
}
/** Cofnij i Ponów operacji. Po zapisie zrobionym już po niej dawny punkt odniesienia jest nieaktualny: niezapisane są wiersze
 * niezapisane tuż przed Cofnij (swbChangedCarry i swbChangedShift już je przeniosły), a poprawki z `edits` leżą w pliku na dysku. */
function swbChangedStep(/** @type {ReturnType<typeof swbChangedState>} */ s, /** @type {Record<string, any>} */ edits) {
  if (s.saves === swbChangedSaves) { swbChangedRestore(s); return; }
  swbChangedSaved = new Map(Object.entries(edits).map(([sheet, cells]) => [sheet, new Map(Object.entries(cells || {}).map(([ref, p]) => [ref, swbEditKey(p)]))]));
}
function swbChangedRename(/** @type {string} */ from, /** @type {string} */ to) {
  [swbChangedSinceOpen, swbChangedCarried].forEach((m) => { const set = m.get(from); if (set) { m.delete(from); m.set(to, set); } });
}
/** Wstawione / usunięte wiersze przesuwają numery zapamiętanych. */
function swbChangedShift(/** @type {string} */ sheet, /** @type {any[]} */ ops) {
  [swbChangedSinceOpen, swbChangedCarried].forEach((m) => {
    const set = m.get(sheet);
    // @ts-ignore — filter-bar.js
    if (set) m.set(sheet, new Set([...set].map((r) => swbShiftIndex(r, "row", ops)).filter((r) => r >= 0)));
  });
}

/** Nowy plik: zmiany i filtr od zera (ponowne wczytanie po operacji na arkuszu — bez zmian). */
function swbChangedReset() {
  swbChangedSinceOpen.clear();
  swbChangedCarried.clear();
  swbChangedSaved = new Map();
  swbChangedOnly = "";
  swbChangedSyncUi();
}

if (swbChangedOnlyEl) swbChangedOnlyEl.addEventListener("change", () => swbSetChangedOnly(swbChangedOnlyEl.value));
swbChangedSyncUi();
