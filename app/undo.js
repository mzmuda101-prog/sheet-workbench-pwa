// @ts-check
// undo.js — Cofnij / Ponów dla edycji komórek (Ctrl/⌘+Z, Ctrl/⌘+Shift+Z, Ctrl+Y).
//
// Jak to działa: KAŻDA zmiana wartości komórki przechodzi przez updateSheetCell()
// (edytor, wklejanie, „Wypełnij w dół", narzędzia edycji). Tam, tuż przed zmianą,
// woła się undoCaptureCell() — zapisujemy stan „przed": obiekt komórki arkusza,
// wpis w pendingEdits (to, co trafi do pliku przy zapisie) i wartość w wierszu tabeli.
//
// Krok = wszystko, co zmieniło się w JEDNYM zadaniu JS (zamykamy go mikro-zadaniem).
// Dzięki temu wklejenie 200 komórek albo „Znajdź i zamień" to jedno Cofnij, a żaden
// z tych modułów nie musiał się o tym dowiadywać.
//
// Cofnięcie przywraca dokładnie zapisany stan — łącznie z tym, że komórka wraca do
// „nieedytowanej" (znika z pendingEdits), więc zapis nie dotknie jej w pliku, a formuła
// albo styl z oryginału zostają nietknięte. Ponów działa tak samo w drugą stronę.

const UNDO_LIMIT = 100;
/** @type {SwbUndoStep[]} */
let undoStack = [];
/** @type {SwbUndoStep[]} */
let redoStack = [];
/** @type {SwbUndoStep | null} */
let undoOpenStep = null;
let undoApplying = false;
// Część AUTOMATYCZNA zmiany (row-grow.js: formuły i wygląd dopisane do nowego wiersza). Jak w Excelu
// pierwsze Cofnij zdejmuje tylko automat — wpis użytkownika zostaje; drugie cofa sam wpis.
let undoAutoDepth = 0;
function undoAutoPart(fn) {
  undoAutoDepth++;
  try { return fn(); } finally { undoAutoDepth--; }
}

const undoBtnEl = /** @type {HTMLButtonElement} */ (document.getElementById("undoBtn"));
const redoBtnEl = /** @type {HTMLButtonElement} */ (document.getElementById("redoBtn"));

function undoRowMap() {
  const map = new Map();
  if (currentHeaders.length) map.set(currentHeaderRow - 1, swbHeaderRowObj());
  for (const row of baseRows) {
    if (row && !row.isLongViewRow && Number.isFinite(row.rowIndex0) && !map.has(row.rowIndex0)) map.set(row.rowIndex0, row);
  }
  return map;
}

function undoSnapshot(sheetName, cellRef, rowIndex0, col, rowMap) {
  const sheet = workbook?.Sheets?.[sheetName];
  const cell = sheet && sheet[cellRef] ? { ...sheet[cellRef] } : null;
  const pend = pendingEdits[sheetName];
  const pendingHas = !!pend && Object.prototype.hasOwnProperty.call(pend, cellRef);
  // autoDate: wynik formuły z tła jeszcze nie przyszedł i ma dostać format daty (formula-calc.js)
  const snap = { cell, pendingHas, pending: pendingHas ? pend[cellRef] : undefined, rowVals: /** @type {{ v: any, r: any, d: any, s: any } | null} */ (null), autoDate: fcWasmAutoDate.has(`${sheetName}\u0000${cellRef}`) };
  const row = rowMap ? rowMap.get(rowIndex0) : null;
  if (row) {
    snap.rowVals = {
      v: Array.isArray(row.values) ? row.values[col] : undefined,
      r: Array.isArray(row.rawValues) ? row.rawValues[col] : undefined,
      d: Array.isArray(row.display) ? row.display[col] : undefined,
      // styl do rysowania (format z paska „Narzędzia główne” — cell-format.js)
      s: Array.isArray(row.cellStyles) ? row.cellStyles[col] : undefined,
    };
  }
  return snap;
}

function undoValueKey(cell) {
  if (!cell) return "∅";
  const v = cell.v instanceof Date ? `d${cell.v.getTime()}` : String(cell.v);
  return `${cell.t}|${v}|${cell.f || ""}|${cell.z || ""}`;
}

// Wpis w pendingEdits jako tekst — sama zmiana formatu (fmt) też jest zmianą do cofnięcia.
function undoPendingKey(p) {
  if (p === undefined) return "u";
  return JSON.stringify(p, (k, v) => (v instanceof Date ? `d${v.getTime()}` : v));
}

function undoCaptureSelection() {
  if (!focusedCellState) return null;
  const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
  const rows = rect?.rowKeys ? new Set(rect.rowKeys) : (selectedCellState?.rows ? new Set(selectedCellState.rows) : null);
  return {
    focus: { rowKey: focusedCellState.rowKey, colIndex0: focusedCellState.colIndex0 },
    end: selectedCellState ? { rowKey: selectedCellState.rowKey, colIndex0: selectedCellState.colIndex0 } : null,
    rowKeys: rows,
  };
}

// Wołane z updateSheetCell() PRZED zmianą.
function undoCaptureCell(rowIndex0, colIndex0) {
  if (undoApplying || !workbook || !currentSheetName) return;
  const cellRef = XLSX.utils.encode_cell({ r: rowIndex0, c: currentStartCol + colIndex0 });
  if (!undoOpenStep) {
    undoOpenStep = { workbook, sheet: currentSheetName, changes: [], seen: new Set(), rowMap: null, lane: swbMergeLane, selection: undoCaptureSelection() };
    queueMicrotask(undoCloseStep);
  }
  const step = undoOpenStep;
  const seen = (step.seen ??= new Set());
  if (step.sheet !== currentSheetName || seen.has(cellRef)) return; // liczy się PIERWSZY stan „przed"
  // edycja w wierszach danych nie przestawia wierszy (table.js); nagłówek i wiersze nad nim się nie liczą
  if (rowIndex0 >= currentHeaderRow && typeof swbHoldRowOrder === "function") swbHoldRowOrder();
  seen.add(cellRef);
  if (!step.rowMap) step.rowMap = undoRowMap();
  const ch = { cellRef, rowIndex0, col: colIndex0, snap: undoSnapshot(step.sheet, cellRef, rowIndex0, colIndex0, step.rowMap) };
  if (undoAutoDepth > 0) ch.auto = true;
  step.changes.push(ch);
  // kotwica listy (UNIKATOWE, FILTRUJ…): pozycje znikną albo zmienią się razem z nią, więc wracają w tym
  // samym kroku; te, które zostaną bez zmian, odpadną w undoCloseStep
  const F = workbook.Sheets[currentSheetName]?.[cellRef]?.F;
  if (!F || F.split(":")[0] !== cellRef) return;
  const g = XLSX.utils.decode_range(F);
  for (let r = g.s.r; r <= g.e.r; r++) for (let c = g.s.c; c <= g.e.c; c++) {
    if (r !== rowIndex0 || c !== g.s.c) undoCaptureCell(r, c - currentStartCol);
  }
}

// Operacja zmienia liczbę kolumn widoku (wklejenie poza ostatnią kolumnę, row-grow.js). Krok zna OBIE liczby:
// viewCols = do ilu wraca, viewColsBack = ile było po operacji (dla kroku odwrotnego). Liczone przy nagraniu,
// a nie przy cofaniu — wtedy na ekranie może być inny arkusz.
function undoNoteCols(n) {
  if (undoApplying || !workbook || !currentSheetName) return;
  if (!undoOpenStep) {
    undoOpenStep = { workbook, sheet: currentSheetName, changes: [], seen: new Set(), rowMap: null, selection: undoCaptureSelection() };
    queueMicrotask(undoCloseStep);
  }
  if (!Number.isInteger(undoOpenStep.viewCols)) undoOpenStep.viewCols = n;
}

function undoCloseStep() {
  const step = undoOpenStep;
  undoOpenStep = null;
  if (!step || !step.changes.length) return;
  // Odrzuć komórki, które po całej operacji wyglądają jak przedtem (np. formuła odrzucona)
  // — ale TYLKO gdy nie przybył im też wpis w pendingEdits. Wklejenie tej samej wartości
  // nie zmienia komórki, a jednak oznacza ją do zapisu; bez tego warunku Cofnij zostawiało
  // takie „ciche" wpisy i zapis przepisywał komórkę, której user już nie chciał ruszać.
  const sheet = workbook?.Sheets?.[step.sheet];
  const pendNow = pendingEdits[step.sheet];
  step.changes = step.changes.filter((ch) =>
    undoValueKey(ch.snap.cell) !== undoValueKey(sheet ? sheet[ch.cellRef] : null)
    || ch.snap.pendingHas !== (!!pendNow && Object.prototype.hasOwnProperty.call(pendNow, ch.cellRef))
    || undoPendingKey(ch.snap.pending) !== undoPendingKey(pendNow ? pendNow[ch.cellRef] : undefined));
  delete step.seen;
  delete step.rowMap;
  if (Number.isInteger(step.viewCols)) step.viewColsBack = swbRealHeaderCount();
  if (!step.changes.length) return;
  const auto = step.changes.filter((ch) => ch.auto);
  if (auto.length && auto.length < step.changes.length) {
    // dwa kroki: najpierw (niżej na stosie) wpis, nad nim automat — to on cofa się pierwszy
    const user = { ...step, changes: step.changes.filter((ch) => !ch.auto) };
    undoStack.push(user);
    undoStack.push({ ...step, changes: auto, auto: true, pair: user });
  } else {
    undoStack.push(step);
  }
  while (undoStack.length > UNDO_LIMIT) undoStack.shift();
  redoStack = [];
  updateUndoButtons();
}

// Przywraca stan zapisany w kroku; zwraca krok odwrotny (do drugiego stosu).
function undoApplyStep(step) {
  // operacja na całym pliku („Formatuj jako tabelę”): wczytanie zapisanego pliku (sheet-ops-ui.js)
  if (step.file) return typeof swbSheetOpsUi !== "undefined" ? swbSheetOpsUi.fileStep(step) : null;
  // szerokość kolumny / wysokość wiersza (layout-edit.js)
  if (step.layout) return typeof swbLayoutEdit !== "undefined" ? swbLayoutEdit.applyStep(step) : null;
  // Krok zbiorczy (anonimizacja całego pliku): kilka arkuszy jako jedno Cofnij.
  if (step.group) {
    const inv = [];
    for (let i = step.group.length - 1; i >= 0; i--) { const r = undoApplyStep(step.group[i]); if (r) inv.unshift(r); }
    const inverse = { workbook: step.workbook, sheet: step.sheet, group: inv, changes: inv.flatMap((s) => s.changes) };
    if ("anonCleanup" in step) {
      inverse.anonCleanup = typeof swbAnonPendingCleanup !== "undefined" ? swbAnonPendingCleanup : null;
      if (typeof swbAnonPendingCleanup !== "undefined") swbAnonPendingCleanup = step.anonCleanup;
    }
    return inverse;
  }
  const sheet = workbook?.Sheets?.[step.sheet];
  if (!sheet) return null;
  const here = step.sheet === currentSheetName && currentDisplayModel?.mode === "wide";
  const back = step.colMove && { c1: step.colMove.c1 + step.colMove.dc, c2: step.colMove.c2 + step.colMove.dc, dc: -step.colMove.dc };
  const grown = Number.isInteger(step.viewCols); // krok zmienił liczbę kolumn widoku
  if (grown && here) { // Ponów: kolumny i wiersze wracają przed wartościami
    const lastRow = step.changes.reduce((m, ch) => (ch.snap.cell && ch.snap.cell.t !== "z" ? Math.max(m, ch.rowIndex0) : m), 0);
    swbRowGrow.growGrid(lastRow, step.viewCols - 1);
  }
  if (back && here) swbMoveColumnRefs(back); // filtry i sortowanie wracają razem z kolumną
  const rowMap = step.sheet === currentSheetName ? undoRowMap() : null;
  /** @type {SwbUndoStep} */
  const inverse = {
    workbook: step.workbook,
    sheet: step.sheet,
    changes: [],
    lane: step.lane,
    selection: step.selection || (step.sheet === currentSheetName ? undoCaptureSelection() : null),
  };
  if (step.auto) inverse.auto = true;
  if (back) inverse.colMove = back;
  if (grown) Object.assign(inverse, { viewCols: step.viewColsBack, viewColsBack: step.viewCols });
  undoApplying = true;
  try {
    for (let i = step.changes.length - 1; i >= 0; i--) {
      const ch = step.changes[i];
      // absCol: krok nagrany na arkuszu innym niż widoczny — kolumna względem bieżącego widoku
      const col = Number.isInteger(ch.absCol) && step.sheet === currentSheetName ? ch.absCol - currentStartCol : ch.col;
      inverse.changes.unshift({ ...ch, snap: undoSnapshot(step.sheet, ch.cellRef, ch.rowIndex0, col, rowMap) });
      if (ch.snap.cell) sheet[ch.cellRef] = { ...ch.snap.cell };
      else delete sheet[ch.cellRef];
      pendingSheetEdits(step.sheet);
      if (ch.snap.pendingHas) pendingEdits[step.sheet][ch.cellRef] = ch.snap.pending;
      else delete pendingEdits[step.sheet][ch.cellRef];
      fcWasmAutoDate[ch.snap.autoDate ? "add" : "delete"](`${step.sheet}\u0000${ch.cellRef}`);
      const row = rowMap ? rowMap.get(ch.rowIndex0) : null;
      // Komórka nowej kolumny (row-grow.js): w chwili nagrania kolumny w wierszu nie było
      // (v i d undefined) — nie wpisujemy „undefined” do wiersza; układ i tak wczyta się od nowa.
      const absentCol = !!(ch.snap.rowVals && ch.snap.rowVals.v === undefined && ch.snap.rowVals.d === undefined);
      if (row && !absentCol) {
        // Wartości wiersza: dokładnie te sprzed zmiany; gdy ich nie mamy (krok nagrany
        // na innym arkuszu), odtwarzamy z komórki.
        const rv = ch.snap.rowVals;
        const v = rv ? rv.v : (ch.snap.cell ? ch.snap.cell.v : null);
        if (Array.isArray(row.values)) row.values[col] = v;
        if (Array.isArray(row.rawValues)) row.rawValues[col] = rv ? rv.r : v;
        if (Array.isArray(row.display)) row.display[col] = rv ? rv.d : (v == null ? "" : toDisplay(v));
        if (rv && Array.isArray(row.cellStyles)) row.cellStyles[col] = rv.s;
        if (!rv && v != null) cfmtRefreshDisplay(row, col);
      }
    }
  } finally {
    undoApplying = false;
  }
  if (grown && here && step.viewCols < swbRealHeaderCount()) swbRowGrow.setRealCols(step.viewCols);
  bumpSheetDataStamp();
  // Cofnięta zmiana nazwy kolumny: nazwy kolumn (i sort/filtry/szukanie) wracają razem z komórką
  if (typeof swbHeaderRowTouched === "function") step.changes.forEach((ch) => swbHeaderRowTouched(step.sheet, ch.rowIndex0));
  if (typeof swbNotesInvalidate === "function") swbNotesInvalidate(); // komórka mogła odzyskać/stracić notatkę
  // formuły: indeks (komórka mogła odzyskać/stracić formułę) + przeliczenie zależnych
  step.changes.forEach((ch) => {
    if (typeof swbFormulaCellChanged === "function") swbFormulaCellChanged(step.sheet, ch.cellRef);
    if (typeof swbFormulaTouched === "function") {
      const { r, c } = XLSX.utils.decode_cell(ch.cellRef);
      swbFormulaTouched(step.sheet, r, c);
    }
  });
  return inverse;
}

// Zapis na próbę: write() zmienia arkusz (false = nic nie zapisał), read() czyta wynik i wszystko wraca, bez śladu w Cofnij i Ponów.
let undoTrialOn = false; // nowy wiersz nie rozszerza wtedy tabel ani nie pokazuje dymka (row-grow.js), wiersz nie jest „zmieniony” (changed-rows.js)
function undoTrial(write, read) {
  undoCloseStep(); // wcześniejsze zmiany z tego zadania to osobny krok
  const undo = undoStack, redo = redoStack;
  const sheet = workbook?.Sheets[currentSheetName], ref = sheet["!ref"];
  undoStack = [];
  undoTrialOn = true;
  try {
    const done = write();
    undoCloseStep();
    return done ? read() : null;
  } finally {
    undoCloseStep();
    while (undoStack.length) undoApplyStep(undoStack.pop());
    undoTrialOn = false;
    sheet["!ref"] = ref;
    undoStack = undo;
    redoStack = redo;
    updateUndoButtons();
  }
}

function undoDropStale() {
  undoStack = undoStack.filter((s) => s.workbook === workbook);
  redoStack = redoStack.filter((s) => s.workbook === workbook);
}

function undoRedo(direction) {
  // trwa wczytywanie pliku (operacja albo Cofnij kroku „cały plik”) — Cofnij teraz nic by nie trafił
  if (typeof swbSheetOpsUi !== "undefined" && swbSheetOpsUi.isBusy()) { toast(t("undoWaitFile"), "info"); return false; }
  // tryb Podgląd chroni arkusz także przed skrótami Ctrl/⌘+Z i Ctrl/⌘+Shift+Z
  if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
  undoCloseStep(); // domknij krok z bieżącego zadania, jeśli jest
  undoDropStale(); // inny plik → stara historia nie ma sensu
  // krok „cały plik” wczytuje plik od nowa: zaczęty wpis najpierw się zapisuje (i to jego cofnie Cofnij), inaczej by zniknął
  if ((direction === "undo" ? undoStack : redoStack).at(-1)?.file) { flushCellEditor(); swbFlushHeaderEditor(); undoCloseStep(); }
  const from = direction === "undo" ? undoStack : redoStack;
  const to = direction === "undo" ? redoStack : undoStack;
  const step = from.pop();
  if (!step) {
    toast(t(direction === "undo" ? "undoNothing" : "redoNothing"), "info");
    updateUndoButtons();
    return false;
  }
  const inverse = undoApplyStep(step);
  if (inverse) to.push(inverse);
  if (inverse && typeof swbEntry !== "undefined" && swbEntry.stepMoved) swbEntry.stepMoved(step, inverse, direction === "undo"); // kartki Wpisywania
  setDirtyState(true);
  // krok „cały plik”: widok i dymek po wczytaniu robi sheet-ops-ui.js
  if (step.file) { updateUndoButtons(); return true; }
  // Cofnięte/ponowione dodanie kolumny: kolumny wynikają z arkusza — układ od nowa (row-grow.js)
  if (typeof swbRowGrow !== "undefined") swbRowGrow.afterUndo(step);

  const count = step.changes.length || 1; // krok układu (szerokość/wysokość) nie ma komórek
  if (step.sheet === currentSheetName) {
    // filtr „niezapisane”: Cofnij i Ponów zmieniają, co różni się od pliku na dysku, tak samo jak zapis
    if (swbChangedOnly === "unsaved") swbRerunFilters(); else renderActiveTable();
    scheduleViewRefresh({ analyses: true, filterBadge: true });
    // Pokaż, co się zmieniło: dla operacji na zakresie odtwórz cały zakres tylko gdy zbiór wierszy
    // między końcami się nie zmienił (po sortowaniu/filtrze nie wciągamy obcych wierszy) i zmiany
    // mieszczą się w tym zakresie; przy pojedynczej komórce zawsze sprowadź cel do kotwicy scalenia.
    const first = step.changes[0];
    const view = typeof swbSelView === "function" ? swbSelView() : currentDisplayModel;
    if (view && view.mode === "wide" && Array.isArray(view.rows) && view.rows.length) {
      const idxOfKey = (k) => (typeof swbSelIndexOfKey === "function" ? swbSelIndexOfKey(view, k) : view.rows.findIndex((r) => getRowSelectionKey(r) === k));
      const idxOfRow0 = (r0) => view.rows.findIndex((r) => r && Number.isFinite(r.rowIndex0) && r.rowIndex0 === r0);
      const maxCol = view.headers.length - 1;
      const toAnchor = (rowIdx, col) => {
        const clampedCol = Math.max(0, Math.min(maxCol, col));
        const m = typeof swbMergeAt === "function" ? swbMergeAt(view, rowIdx, clampedCol) : null;
        const rIdx = m ? m.top : rowIdx;
        const cIdx = m ? m.left : clampedCol;
        return { rowKey: getRowSelectionKey(view.rows[rIdx]), rowIdx: rIdx, col: cIdx };
      };
      const selFocus = step.selection?.focus || null;
      const selEnd = step.selection?.end || null;
      const savedRowKeys = step.selection?.rowKeys || null;
      const isMulti = !!(selFocus && selEnd && (selEnd.rowKey !== selFocus.rowKey || selEnd.colIndex0 !== selFocus.colIndex0));
      let restoredRange = false;
      if (isMulti && selFocus && selEnd && savedRowKeys && savedRowKeys.size > 0
        && selFocus.colIndex0 >= 0 && selFocus.colIndex0 <= maxCol
        && selEnd.colIndex0 >= 0 && selEnd.colIndex0 <= maxCol) {
        const fIdx = idxOfKey(selFocus.rowKey);
        const eIdx = idxOfKey(selEnd.rowKey);
        if (fIdx >= 0 && eIdx >= 0) {
          const boxOf = (r, c) => {
            const raw = { r1: Math.min(r, eIdx), r2: Math.max(r, eIdx), c1: Math.min(c, selEnd.colIndex0), c2: Math.max(c, selEnd.colIndex0) };
            return typeof swbWidenToMerges === "function" ? swbWidenToMerges(view, raw) : raw;
          };
          const box = boxOf(fIdx, selFocus.colIndex0);
          const nowKeys = [];
          const nowRow0s = new Set();
          for (let i = box.r1; i <= box.r2; i++) {
            const row = view.rows[i];
            if (!row) continue;
            nowKeys.push(getRowSelectionKey(row));
            if (Number.isFinite(row.rowIndex0)) nowRow0s.add(row.rowIndex0);
          }
          const sameRows = nowKeys.length === savedRowKeys.size && nowKeys.every((k) => savedRowKeys.has(k));
          const changesInside = step.changes.length > 0 && step.changes.every((ch) => {
            const c = typeof ch.absCol === "number" && Number.isInteger(ch.absCol) ? ch.absCol - currentStartCol : ch.col;
            return nowRow0s.has(ch.rowIndex0) && c >= box.c1 && c <= box.c2;
          });
          const af = toAnchor(fIdx, selFocus.colIndex0);
          // cały wiersz (kolumna) przecinający scalenie: kotwica leży poza nim i dociągnęłaby obce wiersze (kolumny)
          const wide = boxOf(af.rowIdx, af.col);
          const grew = wide.r1 < box.r1 || wide.r2 > box.r2 || wide.c1 < box.c1 || wide.c2 > box.c2;
          if (sameRows && changesInside && !grew) {
            setFocusedCell(af.rowKey, af.col, { scroll: true });
            setSelectedCell(selEnd.rowKey, selEnd.colIndex0, { scroll: false });
            swbMergeLane = step.lane || null;
            restoredRange = true;
          }
        }
      }
      if (!restoredRange && first) {
        const firstCol = typeof first.absCol === "number" && Number.isInteger(first.absCol) ? first.absCol - currentStartCol : first.col;
        const firstIdx = idxOfRow0(first.rowIndex0);
        /** @type {{ rowKey: string, rowIdx: number, col: number } | null} */
        let target = null;
        if (selFocus && selFocus.colIndex0 >= 0 && selFocus.colIndex0 <= maxCol) {
          const fIdx = idxOfKey(selFocus.rowKey);
          if (fIdx >= 0) {
            const m = typeof swbMergeAt === "function" ? swbMergeAt(view, fIdx, selFocus.colIndex0) : null;
            const firstInFocus = m
              ? (firstIdx >= m.top && firstIdx <= m.bottom && firstCol >= m.left && firstCol <= m.right)
              : (firstIdx === fIdx && firstCol === selFocus.colIndex0);
            if (firstInFocus) target = toAnchor(fIdx, selFocus.colIndex0);
          }
        }
        if (!target && firstIdx >= 0 && firstCol >= 0 && firstCol <= maxCol) {
          target = toAnchor(firstIdx, firstCol);
        }
        if (target) {
          setFocusedCell(target.rowKey, target.col, { scroll: true });
          swbMergeLane = step.lane || null; // wpis w scaleniu: dalej z kolumny, w której ktoś pisał (table.js)
        }
      }
    }
    // po Cofnij z dymka (albo Ctrl+Z) — w dymku od razu „Ponów”, po Ponów — „Cofnij”
    toast(step.auto ? t(direction === "undo" ? "undoAutoDone" : "redoAutoDone") : t(direction === "undo" ? "undoDone" : "redoDone", { count }), "info", {
      action: t(direction === "undo" ? "redoAction" : "undoAction"),
      onAction: () => (direction === "undo" ? redoLast() : undoLast()),
    });
  } else {
    toast(t(direction === "undo" ? "undoDoneSheet" : "redoDoneSheet", { count, sheet: step.sheet }), "info");
  }
  updateUndoButtons();
  // Po kliknięciu #undoBtn/#redoBtn (które mogą się ukryć/wyszarzyć i zrzucić fokus na BODY)
  // oddaj fokus siatce, chyba że otwarte jest okno modalne albo tryb Wpisywanie.
  if (step.sheet === currentSheetName && typeof giveGridDomFocus === "function"
    && !document.querySelector(".modal:not(.hidden), #entryOverlay:not(.hidden)")) {
    const a = document.activeElement;
    if (!a || a === document.body || a === undoBtnEl || a === redoBtnEl || !!a.closest?.("#dataTable")) {
      giveGridDomFocus();
    }
  }
  return true;
}

function undoLast() { return undoRedo("undo"); }
function redoLast() { return undoRedo("redo"); }

// Opcje dymka „Cofnij” po operacji zbiorczej (wklejenie, Zamień wszystkie, Wypełnij, Wyczyść,
// przeniesienie…) — kontrakt UX: odwracalne robimy BEZ pytania, a w dymku dajemy Cofnij.
// Przycisk cofa TYLKO ten krok: jeśli w międzyczasie doszła inna zmiana (albo krok już
// cofnięto Ctrl+Z), nie ruszamy cudzej pracy, tylko mówimy, że tego już nie da się tu cofnąć.
function swbUndoToastOpts() {
  undoCloseStep();
  const step = undoStack[undoStack.length - 1] || null;
  if (!step) return null;
  return {
    action: t("undoAction"),
    onAction: () => {
      undoCloseStep();
      if (undoStack[undoStack.length - 1] === step) {
        undoLast();
        // dymek po operacji (wklejenie pod danymi…) cofa CAŁĄ operację — także wpis pod automatem
        if (step.pair && undoStack[undoStack.length - 1] === step.pair) undoLast();
      }
      else toast(t("undoStepGone"), "info");
    },
  };
}

function updateUndoButtons() {
  const canUndo = undoStack.some((s) => s.workbook === workbook);
  const canRedo = redoStack.some((s) => s.workbook === workbook);
  if (undoBtnEl) {
    undoBtnEl.classList.toggle("hidden", !canUndo && !canRedo);
    undoBtnEl.disabled = !canUndo;
  }
  if (redoBtnEl) {
    redoBtnEl.classList.toggle("hidden", !canRedo);
    redoBtnEl.disabled = !canRedo;
  }
}

if (undoBtnEl) undoBtnEl.addEventListener("click", undoLast);
if (redoBtnEl) redoBtnEl.addEventListener("click", redoLast);

// Skróty: w polach tekstowych (edytor komórki, szukanie, panel) zostaje natywne
// cofanie PISANIA — tu obsługujemy tylko cofanie zmian w arkuszu.
document.addEventListener("keydown", (e) => {
  if (!swbMod(e) || e.altKey) return;
  const isZ = e.code === "KeyZ" || String(e.key).toLowerCase() === "z";
  // Ctrl+Y = Ponów tylko poza Makiem (tam ⌘⇧Z; ⌘Y to w przeglądarce historia)
  const isY = (e.code === "KeyY" || String(e.key).toLowerCase() === "y") && !SWB_APPLE_KB && !e.metaKey;
  if (!isZ && !isY) return;
  const a = document.activeElement;
  const tag = String(a?.tagName || "").toLowerCase();
  if (a && (/** @type {HTMLInputElement} */ (a).isContentEditable || tag === "textarea" || (tag === "input" && !["checkbox", "radio", "button"].includes(/** @type {HTMLInputElement} */ (a).type)))) return;
  const trOverlay = document.getElementById("transcribeOverlay");
  if (trOverlay && !trOverlay.classList.contains("hidden")) return; // Spisywanie ma własne cofanie
  if (!workbook) return;
  e.preventDefault();
  if (isY || e.shiftKey) redoLast();
  else undoLast();
});
