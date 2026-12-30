// @ts-check
// sheet-ops-ui.js — „Nowy skoroszyt” i arkusze: dodaj / zmień nazwę / usuń (app/sheet-ops.js).
//
// Gdzie (docs/OD-ZERA.md, „Dom poleceń”):
//   • Nowy skoroszyt — panel „Plik i arkusz” (obok wyboru pliku); skrót na ekranie startowym.
//   • Arkusze — lista pod nazwą arkusza w nagłówku (▾): na dole „Nowy arkusz”, „Zmień nazwę…”,
//     „Usuń arkusz…” dla bieżącego arkusza. Telefon: ta sama lista od dołu ekranu.
//
// Jak: bieżące poprawki trafiają najpierw do pliku w pamięci (ten sam ZIP-patch co przy zapisie),
// potem operacja na pliku i ponowne wczytanie skoroszytu — bez okna „porzucić zmiany?” i bez
// wpisu w „Ostatnio otwierane”. Plik zostaje niezapisany (Zapisz jak zawsze). Dodania i zmiany nazwy
// arkusza, jak w Excelu, nie da się cofnąć — historia Cofnij zaczyna się od nowa. Usunięcie arkusza oraz wstawianie
// i usuwanie wierszy i kolumn (row-ops-ui.js) historię zachowuje: patrz fileState.

// Zapamiętane PRZED owinięciem przez drafts/recent-files/session-resume (DOMContentLoaded):
// ponowne wczytanie po operacji na arkuszu to ten sam plik, nie „otwarcie innego”.
const swbHandleFileCore = handleFile;

const swbSheetOpsUi = (() => {
  let bookCounter = 0;
  let busy = false;
  let opening = false; // wczytuje się inny plik (openFile)
  const isBusy = () => busy || opening;
  // Jedno wczytywanie naraz: inny plik czeka, aż skończy się operacja albo Cofnij, a w trakcie jego wczytywania żadna nie ruszy.
  // Inaczej operacja starego pliku kończyła się już na nowym (historia, a nawet stara treść pod nową nazwą).
  /** @param {() => Promise<boolean>} ask pytanie o niezapisane zmiany @param {() => Promise<any>} open */
  async function openFile(ask, open) {
    const idle = async () => { while (isBusy()) await new Promise((r) => setTimeout(r, 40)); };
    await idle(); // pytanie dopiero o stan po operacji
    if (!(await ask())) return undefined;
    await idle();
    opening = true;
    try { return await open(); } finally { opening = false; }
  }
  // Czekanie przed operacją (bajty pliku) w tej samej kolejce: do końca `work` nic innego się nie zacznie.
  async function hold(work) {
    busy = true;
    try { return await work(); } finally { busy = false; }
  }

  const SVG = {
    plus: '<path d="M12 5v14M5 12h14"/>',
    pencil: '<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/>',
    trash: '<path d="M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>',
    flag: '<path d="M4 22V4a1 1 0 0 1 1-1h12l-2 4 2 4H5"/>',
  };
  function icon(name) {
    const s = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    s.setAttribute("viewBox", "0 0 24 24");
    s.setAttribute("width", "16");
    s.setAttribute("height", "16");
    s.setAttribute("fill", "none");
    s.setAttribute("stroke", "currentColor");
    s.setAttribute("stroke-width", "2");
    s.setAttribute("stroke-linecap", "round");
    s.setAttribute("stroke-linejoin", "round");
    s.setAttribute("aria-hidden", "true");
    s.innerHTML = SVG[name];
    return s;
  }

  // ── Nowy skoroszyt ───────────────────────────────────────────────────────────
  async function newWorkbook() {
    if (isBusy()) return false;
    if (!(await ensureXlsxLibs(true))) return false;
    const zip = await swbSheetOps.newWorkbook(JSZip, { sheetName: `${t("sheetBase")}1`, headingSheets: t("sheetHeadingPair") });
    const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    const file = new File([bytes], `${t("newWorkbookBase")}${++bookCounter}.xlsx`, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    if (typeof swbRecent !== "undefined") swbRecent.skipNextOpen(); // pusty zeszyt nie trafia do „Ostatnio otwierane”
    // window.handleFile: pyta o niezapisane zmiany poprzedniego pliku (drafts.js)
    const opened = await window.handleFile(file, null, { isNew: true });
    if (!opened || !workbook) { bookCounter--; return false; }
    if (typeof sheetEditUi !== "undefined") sheetEditUi.setMode("edit"); // od razu do pisania
    openSheet(workbook.SheetNames[0]);
    return true;
  }

  function openSheet(name, headerRow = 0) {
    sheetLoadedName = null; // ustawi ją dopiero wczytanie, które dobiegnie końca (ui-controls.js)
    if (autoHeaderRowEl) autoHeaderRowEl.checked = !headerRow;
    if (headerRow) headerRowEl.value = String(headerRow);
    sheetSelect.value = name;
    loadBtn.click();
  }

  // ── operacje na arkuszach ────────────────────────────────────────────────────
  // Plik z bieżącymi poprawkami (pendingEdits, dopisane wiersze, szerokości) — baza operacji na ZIP
  // i „zdjęcie” stanu do Cofnij.
  async function currentBytes() {
    if (typeof swbFormulaWhenIdle === "function" && !(await swbFormulaWhenIdle(30000))) toast(t("formulaSaveStillCalc"), "warning");
    const grow = typeof swbRowGrow !== "undefined" ? swbRowGrow.growInfo() : null;
    const edits = typeof swbFormulaSaveEdits === "function" ? swbFormulaSaveEdits(pendingEdits) : pendingEdits;
    return buildPatchedXlsx(originalFileBytes, edits, buildSheetFormulaMaps(), { grow, layout: pendingLayout });
  }
  // Stan pliku w pamięci: bajty i poprawki OSOBNO. Kroki komórek leżące w historii pod operacją przywracają wpis do zapisu
  // względem tych bajtów, więc Cofnij operacji musi oddać dokładnie tę parę, a nie plik z wpisami już wpisanymi w środek.
  // tables/dv/cf/grow: zakresy, które urosły w aplikacji razem z nowymi wierszami (row-grow.js growInApp).
  const fileState = () => ({
    bytes: originalFileBytes, edits: pendingEdits, layout: pendingLayout,
    tables: currentTables, dv: dvRulesBySheet, cf: currentCFRules, grow: swbRowGrow.state(), changed: swbChangedState(),
  });
  function restoreFileState(state) {
    // zakresy przed poprawkami: applyEdits buduje indeks formuł od nowa już na nich; bez zmian zostają wyniki z pliku
    const grown = Object.keys(state.tables).some((k) => state.tables[k].ref !== currentTables[k]?.ref);
    currentTables = state.tables;
    dvRulesBySheet = state.dv;
    currentCFRules = state.cf;
    if (grown || Object.values(state.edits).some((cells) => Object.keys(cells).length)) swbDrafts.applyEdits(state.edits);
    swbLayoutEdit.restoreAll(state.layout);
    swbRowGrow.restoreState(state.grow);
    swbChangedStep(state.changed, state.edits);
  }
  // Każda operacja trzyma w pamięci plik sprzed siebie; najstarsze odpadają razem z historią pod nimi.
  const UNDO_FILE_BYTES = 120e6;
  function trimFileSteps() {
    const seen = new Set();
    let sum = 0;
    for (let i = undoStack.length - 1; i >= 0; i--) {
      const bytes = undoStack[i].file && undoStack[i].state.bytes;
      if (!bytes || seen.has(bytes)) continue;
      seen.add(bytes);
      sum += bytes.length;
      if (sum > UNDO_FILE_BYTES && seen.size > 1) { undoStack.splice(0, i + 1); return; }
    }
    while (undoStack.length > UNDO_LIMIT) undoStack.shift();
  }

  // Czekamy, aż arkusz wczytany przez openSheet będzie gotowy. need: czy musi być model tabeli; still: tabela rysuje się dopiero w przejściu.
  function sheetReady(need, still) {
    const t0 = performance.now();
    return /** @type {Promise<void>} */ (new Promise((resolve) => {
      const ready = () => document.body.getAttribute("aria-busy") !== "true" && (!need() || !!currentDisplayModel)
        && (!still || !document.documentElement.classList.contains("vt-scene"));
      const tick = () => (sheetLoadedName === null && document.body.getAttribute("aria-busy") !== "true") || ready() || performance.now() - t0 > 15000 ? resolve() : setTimeout(tick, 40);
      setTimeout(tick, 80);
    }));
  }
  // Stan sprzed wczytania pliku od nowa. Zwrócona funkcja oddaje go w całości, gdy wczytanie się nie uda, także po podmianie skoroszytu:
  // wracają te same obiekty, bez drugiego wczytywania (najczęstszy powód błędu to brak pamięci).
  function holdFile() {
    const state = fileState();
    const [wb, sheet, headerRow, name, handle, stats, active] = [workbook, currentSheetName, currentHeaderRow, currentFileName, currentFileHandle, currentWorkbookStats, currentWorkbookActiveSheet];
    const [styles, dates, frozenRows, frozenCols, sheetViews] = [currentStyleIndexMap, currentVolatileDateSheets, currentFrozenRowsBySheet, currentFrozenColsBySheet, currentSheetViewBySheet];
    const [structure, dirty, notesOnly, auto, header, long] = [swbStructureDirty, hasUnsavedChanges, swbNotesOnly, autoHeaderRowEl?.checked, headerRowEl.value, tableViewMode];
    const fileSpills = fcFileSpills;
    const sinceOpen = new Map([...swbChangedSinceOpen].map(([k, set]) => [k, new Set(set)]));
    const views = swbViews.hold(), kept = swbRowOpsUi.holdKept();
    return async () => {
      currentTables = state.tables;
      dvRulesBySheet = state.dv;
      currentCFRules = state.cf;
      swbRowGrow.restoreState(state.grow);
      swbChangedRestore(state.changed);
      swbChangedSinceOpen.clear();
      sinceOpen.forEach((set, k) => swbChangedSinceOpen.set(k, set));
      const swapped = workbook !== wb;
      views(swapped);
      kept();
      if (swapped) {
        swbFormulaDispose();
        fcFileSpills = fileSpills;
        workbook = wb;
        originalFileBytes = state.bytes;
        pendingEdits = state.edits;
        pendingLayout = state.layout;
        [currentStyleIndexMap, currentVolatileDateSheets, currentFrozenRowsBySheet, currentFrozenColsBySheet, currentSheetViewBySheet] = [styles, dates, frozenRows, frozenCols, sheetViews];
        [currentWorkbookStats, currentWorkbookActiveSheet, currentFileName, currentFileHandle, swbNotesOnly] = [stats, active, name, handle, notesOnly];
        bumpSheetDataStamp();
        sheetSelect.replaceChildren(...(wb?.SheetNames || []).map((s) => Object.assign(document.createElement("option"), { value: s, textContent: s })));
        buildSheetTabs();
        swbFormulaPrewarm();
        if (long === "long") tableViewMode = long;
        excelStartViewDone.add(sheet);
        openSheet(sheet, headerRow);
        await sheetReady(() => baseRows.length > 0, false);
        if (autoHeaderRowEl) autoHeaderRowEl.checked = !!auto;
        headerRowEl.value = header;
      }
      swbStructureDirty = structure;
      setDirtyState(dirty);
    };
  }

  // Wczytanie pliku od nowa (po operacji albo przy Cofnij/Ponów kroku „cały plik”) z zachowaniem
  // nazwy, uchwytu, trybu i stanu „niezapisane”; arkusz `sheet` na wierzchu.
  // keep = { view, ops, anchor }: widok, z którym arkusz ma wrócić (filter-bar.js, swbViews); shift: zmiany
  // układu arkusza (przesuwają numery zmienionych wierszy); renamed: poprzednia nazwa arkusza `sheet`;
  // state: stan z fileState, do którego należą `bytes` (Cofnij i Ponów); stay: układ arkusza się nie zmienił (reguły kolorów),
  // więc zostaje też przewinięcie i zaznaczenie.
  /** @param {any} bytes @param {string} sheet @param {{ model?: boolean, keep?: { view: any, ops: any, anchor?: any } | null, shift?: any[], renamed?: string, state?: any, stay?: boolean }} [opts] */
  async function reopen(bytes, sheet, { model = false, keep = null, shift = [], renamed = "", state = null, stay = false } = {}) {
    const auto = !autoHeaderRowEl || autoHeaderRowEl.checked;
    swbViews.save();
    const giveBack = holdFile();
    const before = workbook;
    const scroll = (stay || shift.length) && currentSheetName === (renamed || sheet) ? { top: tableWrapEl.scrollTop, left: tableWrapEl.scrollLeft } : null;
    const picked = stay && scroll ? { focus: focusedCellState, end: selectedCellState, kind: selectionKind, lane: swbMergeLane } : null;
    try {
      if (typeof swbChangedCarry === "function") swbChangedCarry();
      if (renamed) {
        swbViews.rename(renamed, sheet);
        if (sheetOwnRowHeights.has(renamed)) sheetOwnRowHeights.set(sheet, !!sheetOwnRowHeights.get(renamed));
        if (typeof swbChangedRename === "function") swbChangedRename(renamed, sheet);
      }
      if (keep) swbViews.set(sheet, keep.view, keep.ops, keep.anchor);
      const name = currentFileName;
      const handle = currentFileHandle;
      const mode = typeof swbEditMode !== "undefined" ? swbEditMode : null;
      const ok = await swbHandleFileCore(new File([bytes], name), handle, { reopen: true });
      if (!ok) throw new Error("reopen");
      if (mode && typeof sheetEditUi !== "undefined") sheetEditUi.setMode(mode);
      if (typeof swbRowGrow !== "undefined") swbRowGrow.snapshot(); // dopisane wiersze są już w pliku
      swbStructureDirty = true;
      setDirtyState(true);
      // formuły z odwołaniem do usuniętego arkusza mają w pliku „#REF!”, a w komórce starą wartość — przelicz
      if (typeof swbFormulaRecalcCells === "function") {
        const keys = [];
        workbook?.SheetNames.forEach((sn) => { const ws = workbook?.Sheets[sn]; Object.keys(ws).forEach((ref) => { if (ref[0] !== "!" && ws[ref] && ws[ref].f && ws[ref].f.includes("#REF!")) keys.push(`${sn}\u0000${ref}`); }); });
        swbFormulaRecalcCells(keys);
      }
      if (typeof swbChangedShift === "function") swbChangedShift(sheet, shift);
      if (state && state.edits) restoreFileState(state);
      // wiersz nagłówka zostaje ten sam (z nim nazwy kolumn, do których odwołują się filtry); usunięty → wykrywanie
      if (scroll) excelStartViewDone.add(sheet); // zostajemy w miejscu zmiany, bez skoku do widoku startowego z pliku
      openSheet(sheet, keep ? swbShiftIndex(keep.view.headerRow - 1, "row", keep.ops) + 1 : 0);
      // dymek po wczytaniu arkusza — inaczej „Wczytano …” przychodzi później i go zastępuje. Czekamy też
      // na model tabeli: bez niego kolejna operacja (np. „Tylko zaznaczenie” zaraz po Cofnij) widziała
      // „nie tryb szeroki” i kończyła się po cichu (table-undo 3, Chromium).
      // Model tylko na żądanie (Cofnij/Ponów tabeli) — pusty arkusz („Nowy arkusz”) modelu nie ma; po wstawieniu
      // i usunięciu wierszy też, bo zaraz ustawiamy w nim zaznaczenie (chyba że nie ma czego pokazać)
      await sheetReady(() => model || ((stay || shift.length > 0) && viewRows.length > 0), !!scroll);
      if (sheetLoadedName === null && document.body.getAttribute("aria-busy") !== "true") throw new Error("sheet"); // wczytanie arkusza przerwał błąd
    } catch (err) {
      await giveBack();
      throw err;
    }
    if (typeof swbEntry !== "undefined" && swbEntry.moved) swbEntry.moved(before, sheet, shift, renamed); // karta i kolejka Wpisywania
    if (keep && autoHeaderRowEl) autoHeaderRowEl.checked = auto;
    if (scroll) { tableWrapEl.scrollTop = scroll.top; tableWrapEl.scrollLeft = scroll.left; }
    if (picked && picked.focus && getRowByKey(picked.focus.rowKey)) {
      const { focus, end, kind, lane } = picked;
      setSelectionKind(kind, { repaint: false });
      setFocusedCell(focus.rowKey, focus.colIndex0, { scroll: false });
      if (end) setSelectedCell(end.rowKey, end.colIndex0, { scroll: false });
      swbMergeLane = lane; // wejście w scalenie: strzałka dalej wychodzi tą samą kolumną
    }
  }
  // Jeden dymek: osobne ostrzeżenie zasłaniałoby przycisk „Cofnij”.
  function toastDone(text, type, opts) {
    const gone = swbViews.lostText();
    if (!gone) toast(text, type, opts);
    else toast(`${text}. ${gone}`, "warning", opts);
  }

  // Poprawki do pliku → operacja na ZIP → ponowne wczytanie, arkusz `target` na wierzchu.
  // Bez `opts.undo` historia Cofnij zaczyna się od nowa (kroki komórek odnoszą się do starego pliku). Z `opts.undo`
  // (nazwa) operacja sama staje się krokiem Cofnij „cały plik”, a wcześniejsze kroki zostają pod nią: cofa się po kolei,
  // więc zanim przyjdzie ich kolej, plik ma znów układ, w którym je nagrano. `opts.before` (Formatuj jako tabelę): stan
  // „przed” to te bajty i historia zaczyna się od nowa. Po anonimizacji też, żeby Cofnij nie wczytało oryginału bez czyszczenia śladów.
  async function apply(op, okMessage, opts = {}) {
    if (!workbook || !originalFileBytes) return false;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
    if (typeof flushCellEditor === "function") flushCellEditor();
    if (typeof swbFlushHeaderEditor === "function") swbFlushHeaderEditor();
    busy = true;
    setLoading(true, t("loadingFile"), { mode: "file" });
    try {
      const base = await currentBytes();
      const zip = await JSZip.loadAsync(base);
      const target = await op(zip);
      const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
      const view = swbViews.get(opts.renamed || target);
      const goneView = opts.gone ? swbViews.get(opts.gone) : null;
      const ops = opts.shift || [];
      undoCloseStep();
      const anon = swbAnonPendingCleanup?.file === swbFileId || undoStack.some((s) => s.workbook === workbook && "anonCleanup" in s);
      const history = opts.undo && !opts.before && !anon ? undoStack.filter((s) => s.workbook === workbook) : null;
      const state = history ? fileState() : { bytes: opts.before || base };
      await reopen(bytes, target, { keep: view && { view, ops, anchor: opts.anchor || null }, shift: ops, renamed: opts.renamed, stay: opts.stay });
      undoStack = history || [];
      redoStack = [];
      for (const s of undoStack) s.workbook = workbook; // nowy obiekt skoroszytu po wczytaniu
      if (opts.undo) undoStack.push({ file: true, workbook, sheet: target, changes: [], label: opts.undo, state, undoKey: opts.undoKey, redoKey: opts.redoKey,
        shift: swbShiftInverse(ops), sel: opts.sel, stay: opts.stay, view, seen: view && swbViews.get(target),
        ...(opts.gone ? { gone: opts.gone, sheet: opts.gone, leave: target, view: goneView } : {}) });
      trimFileSteps();
      if (typeof updateUndoButtons === "function") updateUndoButtons();
      toastDone(okMessage(target), "success", opts.toast ? opts.toast(target) : null);
      return true;
    } catch (err) {
      // err.i18nKey (+ i18nParams): odmowa z powodem (row-ops-ui.js), plik bez zmian
      const failKey = opts.failKey || "sheetOpFailed";
      const key = err && (err.i18nKey || (/^sheet[A-Z]/.test(err.message) ? err.message : null)) || failKey;
      toast(t(key, err && err.i18nParams), key === failKey ? "error" : "warning", key === failKey ? { details: err?.message } : null);
      log(`Operacja na arkuszu nie powiodła się: ${(err && err.message) || err}`, "error");
      setLoading(false);
      return false;
    } finally {
      busy = false;
    }
  }

  // Cofnij / Ponów kroku „cały plik” (undo.js undoApplyStep): wczytuje zapisany plik, a historia zostaje. Zwraca krok odwrotny od
  // razu; wczytanie biegnie potem (undoRedo kończy się synchronicznie, kolejne Cofnij czeka na isBusy).
  function fileStep(step) {
    // Widok nieruszony od operacji → wraca dokładnie ten sprzed niej (także filtr usuniętej kolumny);
    // zmieniony w międzyczasie → zostaje bieżący, przesunięty razem z wierszami i kolumnami.
    // Usunięty arkusz (gone): Cofnij otwiera go z jego widokiem, Ponów wraca na sąsiada, z którego widokiem nic się nie działo.
    const now = swbViews.get(step.gone ? step.leave : step.sheet);
    const keep = step.gone ? step.view && { view: step.view, ops: [] } : !now ? null : swbViewSame(now, step.seen) ? { view: step.view, ops: [] } : { view: now, ops: step.shift };
    // „Zmienione wiersze” wracają z Cofnij także po wyłączeniu (ustalone w recenzji PR #59)
    const changed = step.view && step.view.vs.filter && step.view.vs.filter.changed;
    if (keep && changed && !(keep.view.vs.filter && keep.view.vs.filter.changed)) {
      keep.view = { ...keep.view, vs: { ...keep.view.vs, filter: { ...keep.view.vs.filter, changed } } };
    }
    const inverse = { ...step, state: fileState(), shift: swbShiftInverse(step.shift), view: now, seen: null,
      ...(step.gone ? { sheet: step.leave, leave: step.sheet, view: step.leave === step.gone ? now : null } : {}) };
    const saved = [swbStructureDirty, hasUnsavedChanges]; // undoRedo zaraz po nas ustawi „niezapisane”
    busy = true;
    setLoading(true, t("loadingFile"), { mode: "file" });
    inverse.done = Promise.resolve().then(async () => {
      const u = undoStack;
      const r = redoStack;
      let ok = true;
      try { await reopen(step.state.bytes, step.sheet, { model: true, keep, shift: step.shift, state: step.state, stay: step.stay }); if (now) inverse.seen = swbViews.get(step.sheet); } catch (err) {
        ok = false;
        // historia jak sprzed próby: krok odwrotny znika, a ten wraca na swój stos. Inaczej następne Cofnij brało wpis nagrany w innym
        // układzie wierszy i zmieniało cudzą komórkę.
        const [from, to] = r.includes(inverse) ? [u, r] : [r, u];
        to.splice(to.indexOf(inverse), 1);
        from.push(step);
        if (typeof swbEntry !== "undefined" && swbEntry.stepMoved) swbEntry.stepMoved(inverse, step, from === r);
        swbStructureDirty = saved[0];
        setDirtyState(saved[1]);
        toast(t("sheetOpFailed"), "error", { details: err?.message });
        log(`Cofnij/Ponów operacji na pliku nie powiodło się: ${(err && err.message) || err}`, "error");
        setLoading(false);
      } finally {
        undoStack = u;
        redoStack = r;
        // nowy obiekt skoroszytu po wczytaniu; treść arkusza jest ta sama co przy nagraniu kroków
        // (Ponów zmian komórek po tabeli zostaje — undoDropStale by je inaczej wyrzucił)
        for (const s of [...u, ...r]) s.workbook = workbook;
        busy = false;
        if (typeof updateUndoButtons === "function") updateUndoButtons();
      }
      if (!ok) return false;
      if (step.sel && step.shift.length) swbRowOpsUi.reselect({ ...step.sel, kind: step.shift[0].kind, ops: step.shift });
      const undone = r.includes(inverse);
      toastDone(t(undone ? (step.undoKey || "fileStepUndone") : (step.redoKey || "fileStepRedone"), { name: step.label }), "info", {
        action: t(undone ? "redoAction" : "undoAction"),
        onAction: () => (undone ? redoLast() : undoLast()),
      });
      return true;
    });
    return inverse;
  }

  async function addSheet() {
    if (!workbook) return false;
    const name = swbSheetOps.nextName(workbook.SheetNames, t("sheetBase"));
    return apply((zip) => swbSheetOps.addSheet(zip, { name, afterName: currentSheetName }), (n) => t("sheetAdded", { name: n }));
  }

  async function renameSheet(from = currentSheetName) {
    if (!workbook || !from) return false;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
    const names = workbook.SheetNames;
    const file = swbFileId;
    const raw = await appPrompt(t("sheetRenamePrompt", { name: from }), from, {
      title: t("sheetRenameTitle"),
      okLabel: t("sheetRenameOk"),
      maxLength: 31,
      validate: (v) => { const k = swbSheetOps.nameProblem(v, names, from); return k ? t(k) : ""; },
    });
    if (raw == null || raw === from || file !== swbFileId) return false; // przy otwartym oknie mógł się wczytać inny plik
    return apply((zip) => swbSheetOps.renameSheet(zip, { from, to: raw }), (n) => t("sheetRenamed", { name: n }), { renamed: from });
  }

  async function deleteSheet(name = currentSheetName) {
    if (!workbook || !name) return false;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
    const meta = (workbook.Workbook && workbook.Workbook.Sheets) || [];
    const visible = workbook.SheetNames.filter((n, i) => !meta[i] || !meta[i].Hidden);
    if (visible.length <= 1 && visible.includes(name)) { toast(t("sheetDeleteLast"), "info"); return false; }
    // jak Excel: pytamy, gdy w arkuszu coś jest (pusty znika od razu)
    const ws = workbook.Sheets[name];
    const file = swbFileId;
    const hasData = ws && Object.keys(ws).some((k) => k[0] !== "!" && (typeof isMeaningfulSheetCell !== "function" || isMeaningfulSheetCell(ws[k])));
    if (hasData && !(await appConfirm(t("sheetDeleteMsg"), { title: t("sheetDeleteTitle", { name }), okLabel: t("sheetDeleteOk"), danger: true }))) return false;
    if (file !== swbFileId) return false;
    return apply((zip) => swbSheetOps.deleteSheet(zip, { name }), () => t("sheetDeleted", { name }),
      { undo: name, gone: name, undoKey: "sheetDeleteUndone", redoKey: "sheetDeleteRedone", toast: () => swbRowOpsUi.undoToast() });
  }

  // „Ustaw jako arkusz startowy” (Mateusz 2026-11-20): Excel otworzy plik na tym arkuszu (po zapisaniu).
  // W apce zostajemy na bieżącym arkuszu.
  async function setStartSheet(name = currentSheetName) {
    if (!workbook || !name || !originalFileBytes || isBusy()) return false;
    try {
      const now = await hold(async () => swbSheetOps.startSheetName(await (await JSZip.loadAsync(await currentBytes())).file("xl/workbook.xml")?.async("string")));
      if (now === name) {
        toast(t("sheetStartAlready", { name }), "info");
        return false;
      }
    } catch { /* sprawdzenie pomocnicze — operacja i tak sprawdzi plik */ }
    const stay = currentSheetName;
    return apply(async (zip) => { await swbSheetOps.setStartSheet(zip, { name }); return stay; }, () => t("sheetStartSet", { name }));
  }

  // Pozycje na dole listy arkuszy (menu pod nazwą arkusza i lista od dołu na telefonie) oraz menu karty
  // arkusza (prawy klik / przytrzymanie) — wtedy `name` to arkusz z karty, nie bieżący.
  function menuActions(close, itemClass, name = null) {
    // bez `name` (lista arkuszy) — bieżący arkusz W CHWILI KLIKNIĘCIA; lista na telefonie buduje się raz przy wczytaniu
    const target = () => name || currentSheetName;
    const make = (id, label, ico, run, danger) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = `${itemClass} sheet-op-item`;
      b.dataset.sheetOp = id;
      if (danger) b.classList.add("is-danger");
      const text = document.createElement("span");
      text.className = "app-menu-item-text";
      text.textContent = label;
      b.append(icon(ico), text);
      b.addEventListener("click", () => { close(); run(); });
      return b;
    };
    const sep = document.createElement("div");
    sep.className = "app-menu-sep";
    sep.setAttribute("role", "separator");
    return [
      sep,
      make("start", t("sheetStartItem"), "flag", () => setStartSheet(target())),
      make("add", t("sheetAdd"), "plus", addSheet),
      make("rename", t("sheetRenameItem"), "pencil", () => renameSheet(target())),
      make("delete", t("sheetDeleteItem"), "trash", () => deleteSheet(target()), true),
    ];
  }

  function init() {
    const tableBtn = document.getElementById("fmtTableBtn");
    if (tableBtn) tableBtn.addEventListener("click", () => { formatAsTable(); });
    ["newWorkbookBtn", "emptyNewBtn"].forEach((id) => {
      const b = document.getElementById(id);
      if (b) b.addEventListener("click", () => { newWorkbook(); });
    });
  }

  // Formatuj jako tabelę: wiersz nagłówka + wszystkie wiersze danych; kolumny zaznaczone (gdy zaznaczono
  // kilka) albo wszystkie. Nazwy kolumn jak Excel trafiają do komórek nagłówka, potem tabela w pliku.
  // exact = zakres arkusza { s, e } (przycisk „Tylko zaznaczenie” w komunikacie): tabela dokładnie
  // na nim, pierwszy wiersz to nagłówek — jak Ctrl+T w Excelu na zaznaczeniu.
  /** @param {{ s: { r: number, c: number }, e: { r: number, c: number } } | null} [exact] */
  async function formatAsTable(exact = null) {
    if (!workbook || !currentSheetName) return false;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide") { toast(t("tableNotWide"), "info"); return false; }
    const real = typeof swbRealHeaderCount === "function" ? swbRealHeaderCount() : currentHeaders.length;
    if (!real) return false;
    const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
    const c0 = rect && rect.colCount > 1 ? Math.min(rect.colMin, real - 1) : 0;
    let c1 = rect && rect.colCount > 1 ? Math.min(rect.colMax, real - 1) : real - 1;
    // bez zaznaczenia: puste kolumny z prawej (pusta siatka nowego skoroszytu) nie wchodzą — jak bieżący obszar w Excelu
    const wsH = workbook.Sheets[currentSheetName];
    const colEmpty = (c) => { const h = wsH[XLSX.utils.encode_cell({ r: currentHeaderRow - 1, c: currentStartCol + c })]; return !(h && h.v != null && h.v !== "") && !baseRows.some((row) => row && Array.isArray(row.values) && row.values[c] != null && row.values[c] !== ""); };
    if (!(rect && rect.colCount > 1)) while (c1 > c0 && colEmpty(c1)) c1--;
    let r0 = currentHeaderRow - 1;
    let r1 = r0 + 1; // tabela bez danych: nagłówek + jeden pusty wiersz (jak Excel)
    baseRows.forEach((row) => {
      if (!row || !Number.isFinite(row.rowIndex0) || row.rowIndex0 <= r1) return;
      if (Array.isArray(row.values) && row.values.slice(c0, c1 + 1).some((v) => v != null && v !== "")) r1 = row.rowIndex0;
    });
    let range = { s: { r: r0, c: currentStartCol + c0 }, e: { r: r1, c: currentStartCol + c1 } };
    const auto = range;
    if (exact) { range = exact; r0 = exact.s.r; }
    const hc0 = range.s.c - currentStartCol; // kolumna nagłówka względem widoku (updateSheetCell)
    // zaznaczenie inne niż zakres tabeli: w komunikacie „Tylko zaznaczenie” (wiersze ciągłe, ≥ 2)
    const sel = !exact ? selectionRange(rect) : null;
    const offer = sel && XLSX.utils.encode_range(sel) !== XLSX.utils.encode_range(auto) ? sel : null;
    const cross = (a) => a.s.r <= range.e.r && a.e.r >= range.s.r && a.s.c <= range.e.c && a.e.c >= range.s.c;
    const hit = [...new Set(Object.values(currentTables || {}))].find((tb) => {
      if (!tb || tb.sheetName !== currentSheetName) return false;
      try { return cross(XLSX.utils.decode_range(tb.ref)); } catch { return false; }
    });
    if (hit) { toast(t("tableOverlap", { name: hit.displayName || "" }), "info"); return false; }
    if ((currentMerges || []).some((m) => m && m.s && m.e && cross(m))) { toast(t("tableMerged"), "info"); return false; }
    const ws = workbook.Sheets[currentSheetName];
    const raw = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: r0, c })];
      raw.push(cell && cell.v != null && cell.v !== "" ? String(cell.w != null ? cell.w : cell.v) : null);
    }
    const columns = swbSheetOps.tableColumnNames(raw, t("tableEmptyCol"));
    // Cofnij wraca do stanu PRZED wpisaniem nazw kolumn do nagłówka (niżej), nie tylko sprzed tabeli;
    // otwarty edytor komórki zatwierdzamy najpierw, żeby jego wpis był w tym stanie
    if (typeof flushCellEditor === "function") flushCellEditor();
    const before = await hold(currentBytes);
    // Excel: nagłówek tabeli to zawsze tekst równy nazwie kolumny (formuła i liczba też stają się tekstem)
    columns.forEach((name, i) => {
      const cell = ws[XLSX.utils.encode_cell({ r: r0, c: range.s.c + i })];
      if (!cell || cell.f || cell.t !== "s" || cell.v !== name) updateSheetCell(r0, hc0 + i, { value: name, type: "string" });
    });
    const taken = new Set(Object.keys(currentTables || {}).concat(((workbook.Workbook && workbook.Workbook.Names) || []).map((n) => String(n.Name || "").toLowerCase())));
    let k = 1;
    while (taken.has(`${t("tableBase")}${k}`.toLowerCase())) k++;
    const name = `${t("tableBase")}${k}`;
    const ref = XLSX.utils.encode_range(range);
    const col = (c) => XLSX.utils.encode_col(c);
    const cols = range.s.c === range.e.c ? col(range.s.c) : `${col(range.s.c)}–${col(range.e.c)}`;
    const msg = exact ? t("tableCreated", { name, ref }) : t("tableCreatedRange", { name, ref, row: r0 + 1, cols });
    return apply((zip) => swbSheetOps.addTable(zip, { sheet: currentSheetName, ref, name, columns }).then(() => currentSheetName), () => msg, {
      undo: name,
      before,
      toast: () => {
        const step = undoStack[undoStack.length - 1]; // krok tej tabeli (apply go właśnie dodał)
        // przyciski dymka działają tylko na TĘ tabelę — po innej zmianie nie cofają cudzego kroku
        const undoThis = () => {
          if (typeof undoCloseStep === "function") undoCloseStep();
          if (undoStack[undoStack.length - 1] !== step || !undoLast()) { toast(t("undoStepGone"), "info"); return null; }
          return redoStack[redoStack.length - 1];
        };
        return {
          stack: !!offer,
          action: t("undoAction"),
          onAction: () => { undoThis(); },
          ...(offer ? {
            action2: t("tableOnlySel", { ref: XLSX.utils.encode_range(offer) }),
            // cofnij tę tabelę, potem utwórz ją dokładnie na zaznaczeniu
            onAction2: async () => {
              try {
                const inv = undoThis();
                if (!inv || !(await inv.done)) return;
                await formatAsTable(offer);
              } catch (err) {
                toast(t("sheetOpFailed"), "error", { details: err?.message });
                log(`Tylko zaznaczenie: ${(err && err.message) || err}`, "error");
              }
            },
          } : {}),
        };
      },
    });
  }

  // Zaznaczenie jako zakres arkusza — tylko gdy to ciągłe wiersze danych (bez wierszy nad nagłówkiem,
  // w kolejności arkusza: po sortowaniu albo filtrze widoczne wiersze nie muszą leżeć obok siebie).
  function selectionRange(rect) {
    if (!rect || rect.rowCount < 2) return null;
    const idx = [];
    for (let i = rect.rowStart; i <= rect.rowEnd; i++) {
      const row = rect.model.rows[i];
      if (!row || row.isPreRow || !Number.isFinite(row.rowIndex0)) return null;
      idx.push(row.rowIndex0);
    }
    if (idx.some((r, i) => i && r !== idx[i - 1] + 1)) return null;
    const real = typeof swbRealHeaderCount === "function" ? swbRealHeaderCount() : currentHeaders.length;
    if (rect.colMin > real - 1) return null;
    return { s: { r: idx[0], c: currentStartCol + rect.colMin }, e: { r: idx[idx.length - 1], c: currentStartCol + Math.min(rect.colMax, real - 1) } };
  }

  // apply/currentBytes — także dla wstawiania i usuwania wierszy/kolumn (row-ops-ui.js)
  return { newWorkbook, addSheet, renameSheet, deleteSheet, setStartSheet, formatAsTable, fileStep, menuActions, init, apply, currentBytes, openFile, isBusy };
})();

document.addEventListener("DOMContentLoaded", () => swbSheetOpsUi.init());
