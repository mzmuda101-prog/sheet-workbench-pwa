// @ts-check
// entry.js — tryb „Wpisywanie”: przepisywanie fizycznych kartek / kart pracy DO arkusza.
//
// Odwrotność Spisywania (transcribe.js). Jedna kartka = jedna karta: cel (istniejący wiersz albo
// nowy) → pola → podgląd „było → będzie” → zatwierdzenie. Projekt:
// docs/superpowers/specs/2026-11-15-wpisywanie-design.md.
//
// Zasady, których pilnuje ten plik:
//   • zapis WYŁĄCZNIE przez writeCellFromInput (ta sama droga co wklejanie: parsowanie PL, styl,
//     pendingEdits, Cofnij), nowy wiersz WYŁĄCZNIE przez swbRowGrow.addDraft (styl i formuły
//     z wiersza wyżej, tabele Excela rosną przy zapisie);
//   • najpierw sprawdzamy CAŁĄ kartkę, dopiero potem piszemy — błąd w jednym polu = zero zapisów;
//   • puste pole nigdy nie czyści komórki; niepusta komórka zmienia się tylko z jawną zgodą
//     (overwrite); kolumny z formułą i wyliczane są tylko do odczytu;
//   • cel to numer wiersza ARKUSZA (rowIndex0), nigdy pozycja w widoku (sortowanie, filtr), razem z tym,
//     czyj to wiersz (rowId): numer sam nie wystarcza, bo wiersze przybywają i ubywają;
//   • arkusz zmieniony między podglądem a zatwierdzeniem → odmowa „stale”, nic nie piszemy.
// Wejście programowe swbEntry.fill({ target, fields }) — pod przyszłe skanowanie kart (OCR).

const swbEntry = (() => {
  const isBlank = (v) => v === null || v === undefined || (typeof v === "string" && v.trim() === "");
  let lastPlan = null;    // { key, before: {col: text} } — ostatni podgląd (do wykrycia „stale”)
  // Zatwierdzone kartki: { steps: kroki historii [wpis, automat?], off: cofnięta, onFlip } — każda cofa tylko SIEBIE.
  let cards = [];
  let lastCard = null;
  let filled = null;      // stan karty z fill()

  const ready = () => typeof workbook !== "undefined" && !!workbook && !!currentSheetName
    && typeof currentDisplayModel !== "undefined" && !!currentDisplayModel && currentDisplayModel.mode === "wide"
    && Array.isArray(currentDisplayModel.headers);

  const sheetCell = (rowIndex0, col) => {
    const ws = workbook.Sheets[currentSheetName];
    return ws ? ws[XLSX.utils.encode_cell({ r: rowIndex0, c: currentStartCol + col })] : null;
  };

  // Wiersze danych (bez wierszy widoku long i tego, co nad/w nagłówku), w kolejności arkusza.
  // Z pamięci, dopóki dane się nie zmienią (sheetDataStamp rośnie przy każdym zapisie komórki,
  // baseRows podmienia się przy przebudowie) — pole celu woła to przy każdym klawiszu.
  let memo = null; // { rows, base, len, stamp, sheet, byIndex, foldCache }
  function memoNow() {
    if (!ready() || !Array.isArray(baseRows)) return null;
    const stamp = typeof sheetDataStamp === "number" ? sheetDataStamp : 0;
    if (memo && memo.base === baseRows && memo.len === baseRows.length && memo.stamp === stamp && memo.sheet === currentSheetName) return memo;
    const rows = baseRows
      .filter((r) => r && !r.isLongViewRow && Number.isFinite(r.rowIndex0) && r.rowIndex0 >= currentHeaderRow
        && Array.isArray(r.values) && r.values.some((v) => !isBlank(v)))
      .sort((a, b) => a.rowIndex0 - b.rowIndex0);
    memo = { rows, base: baseRows, len: baseRows.length, stamp, sheet: currentSheetName, byIndex: new Map(rows.map((r) => [r.rowIndex0, r])), foldCache: new Map() };
    return memo;
  }
  const candidates = () => { const m = memoNow(); return m ? m.rows : []; };
  const rowAt = (rowIndex0) => { const m = memoNow(); return (m && m.byIndex.get(rowIndex0)) || null; };
  const foldCache = () => { const m = memoNow(); return m ? m.foldCache : null; };
  // Wiersze do szukania celu: klucz jako TEKST Z KOMÓRKI (to, co widać i co jest na kartce) —
  // liczba 32 w formacie 000 to dla człowieka „032”; surowa wartość dawała „32” i brak trafienia.
  const searchRows = (keyCol) => {
    const m = memoNow();
    if (!m) return [];
    if (!m.search) m.search = new Map();
    if (!m.search.has(keyCol)) {
      m.search.set(keyCol, m.rows.map((r) => {
        const v = []; // tablica — silnik czyta values[keyCol] tylko z tablicy
        v[keyCol] = String(getDisplayValue(r, keyCol) ?? "");
        return { rowIndex0: r.rowIndex0, values: v };
      }));
    }
    return m.search.get(keyCol);
  };
  // ── Czyj to wiersz ──
  // Numer wiersza zmienia właściciela po wstawieniu, usunięciu, Cofnij albo wczytaniu innej wersji pliku,
  // więc cel pamięta też klucz i skróty komórek. Albo wiemy na pewno, że to ten wpis, albo pytamy.
  const rowKeyText = (row, col) => String(getDisplayValue(row, col) ?? "").trim();
  // komórki z formułą się nie liczą: wynik zmienia się sam (np. liczba dni do dziś)
  const cellSig = (row, col) => { const c = sheetCell(row.rowIndex0, col); return c && c.f ? "" : trValueSig(row, col); };
  const sigCols = () => currentDisplayModel.headers.map((_, c) => typeof cfmtIsRealCol !== "function" || cfmtIsRealCol(c));
  function rowsWithKey(col, key) {
    const m = memoNow();
    if (!m) return [];
    if (!m.keys) m.keys = new Map();
    if (!m.keys.has(col)) {
      const map = new Map();
      m.rows.forEach((r) => { const k = rowKeyText(r, col); if (map.has(k)) map.get(k).push(r); else map.set(k, [r]); });
      m.keys.set(col, map);
    }
    return m.keys.get(col).get(key) || [];
  }
  const sameCells = (row, cells) => cells.every((h, c) => cellSig(row, c) === h);
  // { col, key, one: klucz jedyny w arkuszu, solo: nie ma bliźniaka o tej samej treści, cells: skróty kolumn „a|b||c” }
  function rowId(rowIndex0, col) {
    const row = rowAt(rowIndex0);
    if (!row) return null;
    const cells = sigCols().map((real, c) => (real ? cellSig(row, c) : ""));
    const key = rowKeyText(row, col);
    const peers = rowsWithKey(col, key);
    return { col, key, one: !!key && peers.length === 1, solo: !peers.some((r) => r !== row && sameCells(r, cells)), cells: cells.join("|") };
  }
  // Poprawka w tym samym wierszu przy powtórzonym albo pustym kluczu: co najmniej połowa treści została i żaden inny
  // wiersz nie ma dawnej (wiersze zamienione miejscami albo wpisane od nowa — pytamy).
  function corrected(row, cells, col) {
    const had = cells.map((h, c) => [h, c]).filter(([h, c]) => h && c !== col);
    const kept = had.filter(([h, c]) => cellSig(row, Number(c)) === h).length;
    return kept > 0 && kept * 2 >= had.length && !candidates().some((x) => x !== row && sameCells(x, cells));
  }
  // Numer wiersza, który NA PEWNO jest tym z id, albo null. tracked = numer rowIndex0 był przesuwany razem z arkuszem.
  function locate(id, rowIndex0, tracked) {
    if (!id || !ready()) return null;
    const cells = String(id.cells || "").split("|");
    const peers = Number.isInteger(id.col) ? rowsWithKey(id.col, id.key) : candidates();
    const only = Number.isInteger(id.col) && !!id.key && peers.length === 1 ? peers[0] : null;
    const here = tracked ? rowAt(rowIndex0) : null;
    if (here && peers.includes(here) && (here === only || sameCells(here, cells) || corrected(here, cells, id.col))) return rowIndex0;
    // ten sam jedyny klucz i nic, co było wpisane, się nie zmieniło (dopisane komórki nie przeszkadzają)
    if (only && id.one && cells.every((h, c) => !h || cellSig(only, c) === h)) return only.rowIndex0;
    if (!id.solo) return null;
    const twins = peers.filter((r) => sameCells(r, cells));
    return twins.length === 1 ? twins[0].rowIndex0 : null;
  }
  const lastDataRow = () => { const c = candidates(); return c.length ? c[c.length - 1] : null; };

  const sameValue = (a, b) => {
    if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
    if (isBlank(a) && isBlank(b)) return true;
    if (typeof a === "string" && typeof b === "string") return a.trim() === b.trim();
    return a === b;
  };

  // Tekst, który POKAŻE komórka po zapisie — w jej formacie liczbowym (jak cfmtDisplayFor),
  // a nie surowa wartość: „12.03” w kolumnie dat to liczba, którą komórka pokaże jako 12.01.1900.
  function previewText(parsed, refIdx, col, fallback) {
    if (!parsed || parsed.value == null) return fallback;
    const v = parsed.value;
    const fileFmt = typeof cfmtNumFmtAt === "function" ? cfmtNumFmtAt(refIdx, col) : "General";
    const code = parsed.numFmt && fileFmt === "General" ? parsed.numFmt : fileFmt;
    if (code && code !== "General" && typeof cfmtFormatValue === "function") { // także data: „d mmm yy” → „15 lis 26”, jak komórka
      const out = cfmtFormatValue(v, code);
      if (out != null) return out;
    }
    return typeof swbGeneralText === "function" ? swbGeneralText(v) : toDisplay(v);
  }

  const noteAt = (rowIndex0, col) => (typeof swbNoteOf === "function"
    ? swbNoteOf(currentSheetName, XLSX.utils.encode_cell({ r: rowIndex0, c: currentStartCol + col })) : null);
  // „było” każdej zmiany: wartość pod kluczem kolumny, notatka pod „n<kolumna>” (wykrycie „stale”)
  const expectOf = (p) => Object.fromEntries(p.changes.map((c) => [c.kind === "note" ? `n${c.col}` : String(c.col), c.before]));

  const keyOf = (target) => (target && target.newRow ? "new" : `r${target && target.rowIndex0}`);

  // Podgląd kartki: co się zmieni, co blokuje, przed czym ostrzec. Niczego nie zapisuje.
  function plan(input) {
    const out = { ok: false, changes: [], errors: [], warnings: [] };
    if (!ready() || !input || !input.target) return out;
    const isNew = !!input.target.newRow;
    const row = isNew ? null : rowAt(input.target.rowIndex0);
    if (!isNew && !row) { out.errors.push({ col: -1, reason: "no-target" }); return out; }
    // nowy wiersz: format, lista wyboru i formuły jak w ostatnim wierszu danych (tak rośnie tabela w Excelu)
    const ref = isNew ? lastDataRow() : row;
    const refIdx = ref ? ref.rowIndex0 : currentHeaderRow;
    const overwrite = new Set((input.overwrite || []).map(Number));
    const n = currentDisplayModel.headers.length;
    Object.keys(input.fields || {}).map(Number).sort((a, b) => a - b).forEach((col) => {
      const raw = input.fields[col];
      if (!Number.isInteger(col) || col < 0 || col >= n) return;
      if (isBlank(raw)) return; // puste pole nigdy nie czyści komórki
      const text = String(raw).trim();
      if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) { out.errors.push({ col, reason: "not-real-col" }); return; }
      const fcell = ref ? sheetCell(refIdx, col) : null;
      if (fcell && fcell.f) { out.errors.push({ col, reason: "formula" }); return; }
      const parsed = parseCellInput(text, refIdx, col);
      const current = row ? row.values[col] : null;
      if (row && parsed && sameValue(parsed.value, current)) return;
      if (row && swbUnderMerge(refIdx, col)) { out.errors.push({ col, reason: "merged" }); return; }
      const before = row ? String(getDisplayValue(row, col) ?? "") : "";
      const isOverwrite = !!row && !isBlank(current);
      const after = parsed && parsed.type === "formula" ? text : previewText(parsed, refIdx, col, text);
      if (isOverwrite && !overwrite.has(col)) out.errors.push({ col, reason: "overwrite-not-allowed" });
      let dv = null;
      try { dv = typeof getCellDataValidation === "function" ? getCellDataValidation(currentSheetName, refIdx, currentStartCol + col) : null; } catch { dv = null; }
      if (dv && !(parsed && parsed.type === "formula")) {
        const norm = String(parsed ? parsed.value : text).trim().toLowerCase();
        const hit = dv.values.some((v) => String(v).trim().toLowerCase() === norm);
        if (!hit && dv.mode === "stop") out.errors.push({ col, reason: "dv-stop" });
        else if (!hit && dv.mode === "warning") out.warnings.push({ col, reason: "dv-warning" });
      }
      out.changes.push({ col, kind: "value", raw: text, before, after, parsedType: parsed ? parsed.type : "empty", overwrite: isOverwrite });
    });
    // Notatki komórek (cell-notes.js): te same zasady co wartości — puste pole nic nie usuwa,
    // zmiana istniejącej notatki tylko ze zgodą; wolno też w kolumnie z formułą (jak w Excelu).
    const overwriteNotes = new Set((input.overwriteNotes || []).map(Number));
    Object.keys(input.notes || {}).map(Number).sort((a, b) => a - b).forEach((col) => {
      const raw = input.notes[col];
      if (!Number.isInteger(col) || col < 0 || col >= n) return;
      if (isBlank(raw)) return;
      const text = String(raw).replace(/\r\n?/g, "\n").replace(/\s+$/, "");
      if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) { out.errors.push({ col, reason: "not-real-col", kind: "note" }); return; }
      const cur = row ? noteAt(row.rowIndex0, col) : null;
      if (cur && cur.threaded) { out.errors.push({ col, reason: "note-threaded", kind: "note" }); return; }
      if (cur && cur.text === text) return;
      if (cur && !overwriteNotes.has(col)) out.errors.push({ col, reason: "note-overwrite-not-allowed", kind: "note" });
      out.changes.push({ col, kind: "note", raw: text, before: cur ? cur.text : "", after: text, parsedType: "note", overwrite: !!cur });
    });
    // nowy wiersz z samymi notatkami nie jest wierszem danych — tabela by nie urosła, a notatka wisiałaby pod nią
    if (isNew && out.changes.length && !out.changes.some((c) => c.kind === "value")) out.errors.push({ col: -1, reason: "new-row-needs-value" });
    out.ok = out.errors.length === 0;
    lastPlan = { key: keyOf(input.target), before: expectOf(out) };
    return out;
  }

  // trwa ponowne wczytywanie pliku (wstawianie wierszy, Cofnij całego pliku) — numery wierszy zaraz się zmienią
  const fileBusy = () => typeof swbSheetOpsUi !== "undefined" && swbSheetOpsUi.isBusy();
  const undoTop = () => (typeof undoStack !== "undefined" && undoStack.length ? undoStack[undoStack.length - 1] : null);
  const nextTask = () => new Promise((r) => setTimeout(r, 0));

  // Zatwierdzenie kartki. Asynchroniczne tylko po to, żeby policzyć kroki Cofnij — krok
  // domyka się mikro-zadaniem po zapisie (undo.js); same zapisy idą w JEDNYM zadaniu.
  async function commit(input) {
    if (!ready()) return { ok: false, reason: "guard" };
    if (typeof swbIsEditMode === "function" && !swbIsEditMode()) return { ok: false, reason: "guard" };
    if (fileBusy()) return { ok: false, reason: "busy" };
    const isNew = !!(input && input.target && input.target.newRow);
    if (isNew && (typeof swbRowGrow === "undefined" || swbRowGrow.filtered())) return { ok: false, reason: "filtered" };
    const expect = input && input.expect ? input.expect : (lastPlan && lastPlan.key === keyOf(input && input.target) ? lastPlan.before : null);
    const p = plan(input);
    if (p.errors.some((e) => e.reason === "no-target")) return { ok: false, reason: "stale", plan: p };
    if (!isNew && expect && isStale(rowAt(input.target.rowIndex0), expect)) return { ok: false, reason: "stale", plan: p };
    if (!p.ok) return { ok: false, reason: "invalid", plan: p };
    if (!p.changes.length) return { ok: false, reason: "empty", plan: p };

    const topBefore = undoTop();
    const depthBefore = typeof undoStack !== "undefined" ? undoStack.length : 0;
    let row;
    if (isNew) {
      const key = swbRowGrow.addDraft({ col: p.changes[0].col });
      row = key ? getRowByKey(key) : null;
      if (!row) return { ok: false, reason: "filtered", plan: p };
    } else {
      row = rowAt(input.target.rowIndex0);
    }
    const failed = writeChanges(row, p.changes);
    const steps = await finishWrite(topBefore, depthBefore);
    if (failed.length) return { ok: false, reason: "write-failed", failed, rowIndex0: row.rowIndex0, undoSteps: steps };
    return { ok: true, rowIndex0: row.rowIndex0, undoSteps: steps };
  }

  function snapshotOf(row, fields, notes) {
    const out = {};
    if (!row) return out;
    Object.keys(fields || {}).forEach((k) => { if (!isBlank(fields[k])) out[k] = String(getDisplayValue(row, Number(k)) ?? ""); });
    Object.keys(notes || {}).forEach((k) => { if (!isBlank(notes[k])) { const cur = noteAt(row.rowIndex0, Number(k)); out[`n${k}`] = cur ? cur.text : ""; } });
    return out;
  }

  // Arkusz zmieniony od podglądu? expect = { "kol": tekst wartości, "n<kol>": tekst notatki }.
  function isStale(row, expect) {
    if (!row) return true;
    return Object.keys(expect || {}).some((k) => {
      if (k[0] === "n") { const cur = noteAt(row.rowIndex0, Number(k.slice(1))); return (cur ? cur.text : "") !== expect[k]; }
      return String(getDisplayValue(row, Number(k)) ?? "") !== expect[k];
    });
  }

  // Zapis zmian jednego wiersza (wartości, potem notatki). Wołane w tym samym zadaniu JS dla całej
  // kartki albo całej serii — undo.js składa to w jeden krok Cofnij. Zwraca listę nieudanych.
  function writeChanges(row, changes) {
    const failed = [];
    changes.filter((c) => c.kind === "value").forEach((c) => {
      const res = writeCellFromInput(currentDisplayModel, row, c.col, c.raw);
      if (res !== "ok") failed.push({ rowIndex0: row.rowIndex0, col: c.col, reason: res });
      else if (typeof rememberColumnValue === "function") {
        const v = row.values[c.col];
        rememberColumnValue(c.col, v instanceof Date && typeof formatDateForEdit === "function" ? formatDateForEdit(v) : v);
      }
    });
    // notatki po wartościach (nowy wiersz już istnieje), w tym samym zadaniu = ten sam krok Cofnij
    changes.filter((c) => c.kind === "note").forEach((c) => {
      const okNote = typeof swbSetNote === "function" && swbSetNote(row.rowIndex0, c.col, c.raw, typeof swbNoteAuthor === "function" ? swbNoteAuthor() : "");
      if (!okNote) failed.push({ rowIndex0: row.rowIndex0, col: c.col, reason: "note" });
    });
    return failed;
  }

  // Pod otwartą nakładką tabeli nie widać, a rysowanie jej po każdej kartce to większość czekania: narysuje ją
  // wyjście z Wpisywania (close). true = odłożone. Cofnij i operacje na arkuszu rysują tabelę same.
  let tableLate = false;
  const tableLater = () => document.body.classList.contains("en-active") && (tableLate = true);
  function showTable() {
    if (!tableLate) return;
    tableLate = false;
    if (typeof renderActiveTable === "function") renderActiveTable();
  }

  // Po zapisie: odśwież tabelę, policz kroki Cofnij (domykają się mikro-zadaniem) i zapamiętaj je.
  async function finishWrite(topBefore, depthBefore) {
    if (typeof setDirtyState === "function") setDirtyState(true);
    if (!tableLater() && typeof renderActiveTable === "function") renderActiveTable();
    await nextTask();
    const top = undoTop();
    let steps = 0;
    if (typeof undoStack !== "undefined" && top && top !== topBefore) {
      steps = Math.max(1, Math.min(2, undoStack.length - depthBefore));
      if (undoStack.length - depthBefore < 1) steps = top.auto ? 2 : 1; // stos ucięty limitem
    }
    lastCard = steps ? { steps: undoStack.slice(-steps), off: false, onFlip: null } : null;
    // karty, których nie da się już cofnąć ani ponowić, oddają swoje kroki
    cards = cards.filter((c) => {
      const live = c.steps.some((x) => undoStack.includes(x) || redoStack.includes(x));
      if (!live) { c.steps = []; c.onFlip = null; }
      return live;
    });
    if (lastCard) cards.push(lastCard);
    lastPlan = null;
    return steps;
  }

  // ── Kolejka „wszystkim naraz”: te same pola w wielu ISTNIEJĄCYCH wierszach ──
  // overwriteAll = jedna zgoda na nadpisania we wszystkich wierszach (pokazana z liczbą w podglądzie).
  // items = [{ rowIndex0, fields, notes, overwriteNotes }] — każdy wiersz z WŁASNYMI polami (tryb smart:
  // data w kolumnie swojego cyklu); bez items: te same fields/notes w każdym z targets.
  function planMany(input) {
    const items = Array.isArray(input && input.items) ? input.items
      : (Array.isArray(input && input.targets) ? input.targets : []).map((r) => ({ rowIndex0: r, fields: input.fields || {}, notes: input.notes || {} }));
    const all = currentDisplayModel && Array.isArray(currentDisplayModel.headers) ? currentDisplayModel.headers.map((_, i) => i) : [];
    const rows = items.map((it) => ({
      rowIndex0: it.rowIndex0,
      plan: plan({ target: { rowIndex0: it.rowIndex0 }, fields: it.fields || {}, notes: it.notes || {}, overwrite: input.overwriteAll ? all : [], overwriteNotes: input.overwriteAll ? all : (it.overwriteNotes || []) }),
    }));
    const ow = rows.reduce((n, r) => n + (r.plan.changes.some((c) => c.overwrite) ? 1 : 0), 0);
    const changes = rows.reduce((n, r) => n + r.plan.changes.length, 0);
    lastPlan = null;
    return {
      ok: rows.length > 0 && rows.every((r) => r.plan.ok) && changes > 0,
      rows, overwriteCount: ow, changes,
      // „było” dla KAŻDEGO pola z formularza, także bez zmiany w podglądzie — inaczej komórka zmieniona
      // w międzyczasie (np. Cofnij w tabeli) zostałaby nadpisana zgodą „we wszystkich” bez pokazania
      expect: Object.fromEntries(items.map((it) => [it.rowIndex0, snapshotOf(rowAt(it.rowIndex0), it.fields, it.notes)])),
    };
  }

  async function commitMany(input) {
    if (!ready()) return { ok: false, reason: "guard" };
    if (typeof swbIsEditMode === "function" && !swbIsEditMode()) return { ok: false, reason: "guard" };
    if (fileBusy()) return { ok: false, reason: "busy" };
    const p = planMany(input);
    if (!p.rows.length) return { ok: false, reason: "empty", plan: p };
    if (p.rows.some((r) => r.plan.errors.some((e) => e.reason === "no-target"))) return { ok: false, reason: "stale", plan: p };
    const expect = input && input.expect;
    if (expect && p.rows.some((r) => expect[r.rowIndex0] && isStale(rowAt(r.rowIndex0), expect[r.rowIndex0]))) return { ok: false, reason: "stale", plan: p };
    if (!p.rows.every((r) => r.plan.ok)) return { ok: false, reason: "invalid", plan: p };
    if (!p.changes) return { ok: false, reason: "empty", plan: p };
    const topBefore = undoTop();
    const depthBefore = typeof undoStack !== "undefined" ? undoStack.length : 0;
    const failed = [];
    const written = [];
    p.rows.forEach((r) => {
      if (!r.plan.changes.length) return;
      failed.push(...writeChanges(rowAt(r.rowIndex0), r.plan.changes));
      written.push({ rowIndex0: r.rowIndex0, changes: r.plan.changes.length });
    });
    const steps = await finishWrite(topBefore, depthBefore);
    if (failed.length) return { ok: false, reason: "write-failed", failed, rows: written, undoSteps: steps };
    return { ok: true, rows: written, undoSteps: steps };
  }

  // Cofnij kartkę (domyślnie ostatnią) — tylko gdy na wierzchu historii nadal leży jej krok.
  function undoCard(card = lastCard) {
    if (!card || card.off || !card.steps.includes(undoTop())) return false;
    while (!card.off && undoLast()) { /* automat i wpis */ }
    return card.off;
  }
  // undo.js: krok cofnięty albo ponowiony (dymek, ⌘Z, przycisk) — made to krok odwrotny, który go zastąpił.
  function stepMoved(step, made, off) {
    cards.forEach((c) => {
      const i = c.steps.indexOf(step);
      if (i < 0) return;
      c.steps[i] = made;
      if (i === 0) { c.off = off; if (c.onFlip) c.onFlip(off); }
    });
  }

  // Wejście programowe (ręczna karta i w przyszłości skan): ustawia cel i pola, zwraca podgląd.
  function fill(input) {
    filled = { target: input && input.target ? { ...input.target } : null, fields: { ...((input && input.fields) || {}) } };
    return filled.target ? plan({ target: filled.target, fields: filled.fields }) : null;
  }

  // ── Tryb smart: źródło cykli dla bieżącego arkusza (z pamięci, jak lista wierszy) ──
  // roles = ręczna poprawka z Ustawień (null = zgadywanie). Formuła = kolumna z formułą w którymś z pierwszych wierszy.
  function cycleSource(roles = null) {
    const m = memoNow();
    if (!m || typeof SwbEntryCore === "undefined") return null;
    const key = JSON.stringify(roles || null);
    if (!m.cycles) m.cycles = new Map();
    if (!m.cycles.has(key)) {
      const hs = currentDisplayModel.headers;
      const probe = m.rows.slice(0, 20);
      const info = (c) => ({ // tylko dla kolumn cykli: liczenie typów wszystkich kolumn trwało przy każdym zapisie
        type: SwbEntryCore.columnType(m.rows.map((r) => r.values[c])),
        formula: probe.some((r) => { const x = sheetCell(r.rowIndex0, c); return !!(x && x.f); }),
      });
      m.cycles.set(key, SwbEntryCore.detectCycleColumns(hs, info, { roles }));
    }
    return m.cycles.get(key);
  }
  // Decyzja smart dla wiersza: planCycleAction + stan cykli (do paska stanu i okna „poprzedni otwarty”).
  function smartPlan(rowIndex0, action, opts = {}) {
    const src = cycleSource(opts.roles || null);
    const row = rowAt(rowIndex0);
    if (!src || !row) return { status: "no-source" };
    const cycles = SwbEntryCore.cyclesOfRow(row.values, src);
    return { ...SwbEntryCore.planCycleAction(cycles, action, opts), state: SwbEntryCore.cycleState(cycles), cycles };
  }

  const api = { showTable, tableLater, candidates, plan, commit, planMany, commitMany, undoCard, stepMoved, lastCard: () => lastCard, fill, sheetCell, rowAt, lastDataRow, ready, previewText, foldCache, expectOf, searchRows, cycleSource, smartPlan, rowId, locate, rowsWithKey, _filled: () => filled };
  return api;
})();

// ── Nakładka: cel → pola → podgląd ─────────────────────────────────────────────
// Stan karty żyje tu (card), DOM rysujemy od nowa przy zmianie kroku; w kroku 2 pola
// aktualizują tylko swoje podpowiedzi (bez przebudowy — fokus i klawiatura zostają).
(() => {
  const C = typeof SwbEntryCore !== "undefined" ? SwbEntryCore : null;
  const overlay = document.getElementById("entryOverlay");
  const btn = document.getElementById("entryBtn");
  if (!overlay || !C) return;

  const DEFAULT_OPTIONS = { fuzzyTarget: true, typoHints: true, typeHints: true, suggestions: true, duplicateGuard: true, confirmStep: true, queryOperators: true,
    queueLists: true, queueAutoNext: true, queueMissing: "skip", orNumbersAsList: false }; // || domyślnie = „lub” jak w szybkim szukaniu (decyzja Mateusza 2026-11-16)
  const ui = {
    open: false, step: /** @type {number | string} */ (1), keyCol: 0, query: "", targets: [], active: -1,
    target: null, fields: {}, overwrite: new Set(), pinned: new Set(), font: 2,
    options: { ...DEFAULT_OPTIONS }, profiles: new Map(), lastPlan: null, sessionLog: [], logCards: new Map(), returnFocus: null,
    fieldOrder: [], selected: new Set(), panel: null, reminded: false,
    drafts: [], rebind: null, // niedokończone kartki do wznowienia; rebind = ta, dla której człowiek właśnie wybiera wiersz
    sheet: "", wb: null, heads: null, cyc: /** @type {{ labels: string[], roles: string[] } | null} */ (null), ops: [], // arkusz, plik, kolumny i przesunięcia, do których odnoszą się zapamiętane numery
    notes: {}, overwriteNotes: new Set(), queryMode: false, queryTotal: 0,
    list: null, queue: null, queueDraft: null, at: 0,
    live: new Map(), // arkusze zostawione w tej sesji: { queue, wb, ops, at } — Cofnij i zmiany wierszy docierają do nich dalej
    from: "", // z której kartki są pola przeniesione do ręcznie wybranego wiersza
    smartCfg: null, smart: null, smartLast: null,
    fresh: /** @type {string | null} */ (null), // odcisk ustawień domyślnych pliku, w którym człowiek jeszcze nic nie ustawił ani nie odpowiedział na „Przenieść?”
    keepDate: /** @type {string | null} */ (null), // data Zdaj/Wydaj zostawiona na następne karty
    year: new Date().getFullYear(), // rok, który dostają daty bez roku na kartce, w kolejce i szkicach (freezeYears)
    noteSeen: "", // uwaga o starej dacie, którą człowiek ma teraz przed oczami
  };

  // ── Pamięć (localStorage, tylko na tym urządzeniu) ──
  // { options, scopes: { "plik\tarkusz": { keyCol, fieldOrder, selected, pinned: {kol: wartość}, draft, at } } }
  // Opcje są wspólne dla wszystkich plików; reszta per arkusz. Brak localStorage = działa bez pamięci.
  const STORE_KEY = "excel-workbench-entry";
  const MAX_SCOPES = 30;
  const secret = swbSecretScopes("\t"); // plik z hasłem: kartki i kolejka zostają w tej karcie przeglądarki
  function loadStore() {
    let store = {};
    try { const x = JSON.parse(localStorage.getItem(STORE_KEY) || "{}"); if (x && typeof x === "object") store = x; } catch { /* bez pamięci */ }
    store.scopes = secret.join(store.scopes || {});
    return store;
  }
  function saveStore(store) {
    try {
      const scopes = store.scopes = secret.take(store.scopes || {});
      const keys = Object.keys(scopes);
      if (keys.length > MAX_SCOPES) keys.sort((a, b) => (scopes[a]?.at || 0) - (scopes[b]?.at || 0)).slice(0, keys.length - MAX_SCOPES).forEach((k) => delete scopes[k]);
      localStorage.setItem(STORE_KEY, JSON.stringify(store));
    } catch { /* brak miejsca / tryb prywatny — karta działa dalej, bez pamięci */ }
  }
  const scopeKey = (sheet = currentSheetName) => `${typeof currentFileName !== "undefined" && currentFileName ? currentFileName : ""}\t${sheet || ""}${secret.mark()}`;
  function cleanFields(obj) {
    const out = {};
    Object.keys(obj || {}).forEach((k) => { const v = obj[k]; if (v != null && String(v) !== "") out[k] = String(v); });
    return out;
  }
  function persist({ draft = true } = {}) {
    if (!ui.scope) return;
    keepQueueCard();
    const store = loadStore();
    store.options = { ...ui.options };
    store.scopes = store.scopes || {};
    const pinned = {};
    ui.pinned.forEach((c) => { if (ui.fields[c] != null && ui.fields[c] !== "") pinned[c] = String(ui.fields[c]); else pinned[c] = ""; });
    const rec = { keyCol: ui.keyCol, fieldOrder: ui.fieldOrder.slice(), selected: [...ui.selected], pinned, heads: ui.heads, cyc: ui.cyc, at: ui.at = Date.now() };
    rec.draft = draft && !ui.queue ? takeDraft() : null;
    rec.drafts = ui.drafts; // czekające kartki zostają, dopóki człowiek ich nie wznowi albo nie odrzuci
    rec.queue = ui.queue || ui.queueDraft;
    rec.smart = { ...ui.smartCfg };
    rec.fresh = ui.fresh;
    rec.keepDate = filledVal(ui.keepDate) ? ui.keepDate : null;
    rec.year = ui.year;
    store.scopes[ui.scope] = rec; // nie scopeKey(): w tle mógł się otworzyć inny plik
    saveStore(store);
  }
  // Zawartość otwartej kartki — do szkicu i do pozycji kolejki.
  function cardNow() {
    const s = ui.smart;
    const derived = smartActive() && !!ui.smartLast; // pola wyliczone z Zdaj/Wydaj, nie wpisane
    return { fields: derived ? {} : cleanFields(ui.fields), notes: derived ? {} : cleanFields(ui.notes),
      smart: s ? { off: s.off, action: s.action, date: s.date, day: s.day, carried: s.carried, data: { ...s.data }, note: s.note } : null };
  }
  // Co wpisano na kartce, do pokazania przy zgubionym wierszu: „kolumna: wartość”
  const cardVals = (d) => Object.keys(d.fields || {}).filter((c) => !ui.pinned.has(Number(c))).map((c) => `${headers()[c]}: ${d.fields[c]}`)
    .concat(Object.keys(d.notes || {}).map((c) => `${headers()[c]} (${t("entryNote")}): ${d.notes[c]}`), ownSmart(d));
  // Co człowiek wpisał sam w Zdaj/Wydaj (data domyślna się nie liczy): [{ kolumna z karty, wartość }]
  function ownSmart(d) {
    const s = d.smart;
    if (!s) return [];
    const src = smartSrc() || ui.cyc, labels = src ? dataLabels(src) : [];
    const out = Object.keys(s.data || {}).filter((k) => String(s.data[k] ?? "").trim()).map((k) => `${labels[k] || ""}: ${s.data[k]}`);
    if (s.date != null && s.date !== smartDefaultDate()) out.push(t("entrySmartDate", { col: s.date || "—" }));
    if (s.note) out.push(s.note);
    return out;
  }
  const ownCount = (d) => Object.keys(d.fields || {}).filter((c) => !ui.pinned.has(Number(c))).length + Object.keys(d.notes || {}).length + ownSmart(d).length;
  function takeDraft() {
    if (!ui.target) return null;
    /** @type {any} */
    const d = { target: { ...ui.target }, key: ui.target.id ? ui.target.id.key : "", ...cardNow(), from: ui.from, query: ui.query, savedAt: Date.now() };
    return ownCount(d) ? d : null;
  }
  // Kartka otwarta z kolejki zostaje przy swojej pozycji (skok do innej, Esc, odświeżenie strony).
  function keepQueueCard() {
    const q = ui.queue;
    const it = q && ui.target && (q.mode === "walk" || q.mode === "fix") ? q.items[q.pos] : null;
    if (!it || it.state === "done") return;
    const card = cardNow();
    if (JSON.stringify(card) !== ui.cardStart) it.card = card; else delete it.card;
  }
  let persistTimer = null;
  const persistSoon = () => { clearTimeout(persistTimer); persistTimer = setTimeout(() => persist(), 300); };
  const persistNow = () => { clearTimeout(persistTimer); persistTimer = null; persist(); };
  function restore() {
    const store = loadStore();
    ui.options = { ...DEFAULT_OPTIONS, ...(store.options || {}) };
    const rec = (store.scopes || {})[scopeKey()] || null;
    const n = headers().length;
    const valid = (c) => Number.isInteger(c) && c >= 0 && c < n;
    // ten sam zapis co przy wyjściu z arkusza = numery nadal śledzone; inaczej (nowa sesja, druga karta przeglądarki) po treści
    const kept = ui.live.get(scopeKey());
    const live = rec && kept && kept.at === rec.at ? kept : null;
    ui.wb = live ? live.wb : null;
    ui.ops = live ? live.ops : [];
    const cols = realCols();
    const order = rec && Array.isArray(rec.fieldOrder) ? rec.fieldOrder.filter((c) => valid(c) && cols.includes(c)) : [];
    cols.forEach((c) => { if (!order.includes(c)) order.push(c); });
    ui.fieldOrder = order;
    ui.selected = new Set(rec && Array.isArray(rec.selected) ? rec.selected.filter(valid) : cols);
    cols.forEach((c) => { if (rec && Array.isArray(rec.fieldOrder) && !rec.fieldOrder.includes(c)) ui.selected.add(c); }); // nowa kolumna = na karcie
    ui.keyColSaved = rec && valid(rec.keyCol) ? rec.keyCol : null;
    ui.smartCfg = { ...DEFAULT_SMART, ...((rec && rec.smart) || {}) };
    ui.fresh = rec ? rec.fresh || null : ""; // "" = plik otwarty tu pierwszy raz: odcisk domyślnych ustawień liczy open()
    ui.keepDate = rec && filledVal(rec.keepDate) ? String(rec.keepDate) : null;
    ui.year = recYear(rec);
    if (!ui.smart) ui.smart = newSmart();
    ui.pinned = new Set();
    const pinnedVals = {};
    if (rec && rec.pinned) Object.keys(rec.pinned).forEach((k) => { const c = Number(k); if (valid(c)) { ui.pinned.add(c); if (rec.pinned[k]) pinnedVals[c] = rec.pinned[k]; } });
    if (!ui.target) ui.fields = { ...pinnedVals };
    ui.drafts = rec ? [rec.draft, ...(Array.isArray(rec.drafts) ? rec.drafts : [])].filter((d) => d && d.target) : [];
    ui.queueDraft = rec && rec.queue && Array.isArray(rec.queue.items) && rec.queue.items.length ? (live && live.queue) || rec.queue : null;
    // szkice sprzed zapamiętywania dnia: dzień ostatniego zapisu
    const qs = ui.queueDraft && ui.queueDraft.smart;
    if (qs && filledVal(qs.date) && !qs.day) qs.day = C.todayText(new Date(rec.at));
    ui.heads = rec && Array.isArray(rec.heads) ? rec.heads : null;
    ui.cyc = rec && rec.cyc && Array.isArray(rec.cyc.labels) && Array.isArray(rec.cyc.roles) ? rec.cyc : null;
    ui.oldCols = !!rec && !ui.heads && Array.isArray(rec.fieldOrder) && rec.fieldOrder.length !== cols.length;
  }

  // ── Ustawienia z poprzedniej wersji pliku („…_edited.xlsx” to dla pamięci inny plik) ──
  // Tylko propozycja nad wyborem wiersza, jak w Spisywaniu: przenosi je człowiek, a odmowa niczego nie zmienia.
  const recYear = (rec) => (rec && (rec.year || (rec.at && new Date(rec.at).getFullYear()))) || new Date().getFullYear();
  const settingsNow = () => ({ keyCol: ui.keyCol, fieldOrder: ui.fieldOrder, selected: ui.selected, pinned: Object.fromEntries([...ui.pinned].map((c) => [c, String(ui.fields[c] ?? "")])), smart: cfg(), keepDate: ui.keepDate });
  const settingsSig = (x) => JSON.stringify([x.keyCol, x.fieldOrder, [...x.selected].sort((a, b) => a - b), Object.entries(x.pinned).sort(), { ...DEFAULT_SMART, ...x.smart }, x.keepDate || null]);
  const fileFamily = (name) => C.fold(name.replace(/\.[^.]+$/, "").replace(/ \(\d+\)$/, "").replace(/_edited.*$/i, ""));
  // Ustawienia z rec przełożone na kolumny tego arkusza po nazwach; null = to nie jest ten sam układ
  function settingsFrom(rec, minShare) {
    const old = rec.heads, now = headers(), cols = realCols();
    const once = (list, h) => list.indexOf(h) === list.lastIndexOf(h);
    const to = (c) => { const h = old[c], i = h === undefined ? -1 : now.indexOf(h); return i >= 0 && once(now, h) && once(old, h) && cols.includes(i) ? i : -1; };
    const map = old.map((_, c) => to(c)), same = map.filter((c) => c >= 0);
    if (!same.length || same.length < Math.max(old.length, now.length) * minShare) return null;
    const list = (a) => (Array.isArray(a) ? a : []).map((c) => map[c]).filter((c) => c >= 0);
    const order = list(rec.fieldOrder);
    const src = swbEntry.cycleSource(null), labels = rec.cyc && rec.cyc.labels;
    return {
      keyCol: map[rec.keyCol] >= 0 ? map[rec.keyCol] : ui.keyCol,
      fieldOrder: order.concat(cols.filter((c) => !order.includes(c))),
      selected: new Set(list(rec.selected).concat(cols.filter((c) => !same.includes(c)))),
      pinned: withYears(Object.fromEntries(Object.entries(rec.pinned || {}).filter(([c]) => map[c] >= 0).map(([c, v]) => [map[c], String(v ?? "")])), null, recYear(rec)),
      smart: { ...DEFAULT_SMART, ...(rec.smart || {}), ...(src && labels && labels.join("\t") === src.labels.join("\t") ? {} : { roles: null }) },
      keepDate: filledVal(rec.keepDate) ? smartDateText(rec.keepDate, recYear(rec)) : null,
    };
  }
  function findSettings() {
    const now = settingsNow();
    if (!ui.fresh || ui.fresh !== settingsSig(now)) return null;
    const scopes = loadStore().scopes || {}, family = fileFamily(currentFileName || "");
    return Object.keys(scopes).filter((k) => k !== ui.scope && k.split("\t")[1] === currentSheetName && scopes[k] && Array.isArray(scopes[k].heads))
      .map((k) => ({ rec: scopes[k], name: k.split("\t")[0], kin: fileFamily(k.split("\t")[0]) === family }))
      .sort((a, b) => Number(b.kin) - Number(a.kin) || (b.rec.at || 0) - (a.rec.at || 0))
      .map((x) => ({ ...x, set: settingsFrom(x.rec, x.kin ? 0.6 : 0.9) }))
      .find((x) => x.set && settingsSig(x.set) !== ui.fresh) || null;
  }
  function settingsNotice(found) {
    const { set, name, rec } = found, now = settingsNow(), json = JSON.stringify;
    const what = [
      set.keyCol !== now.keyCol && t("entryMoveKey", { col: headers()[set.keyCol] }),
      (json(set.fieldOrder) !== json(now.fieldOrder) || json([...set.selected].sort()) !== json([...now.selected].sort())) && t("entryMoveFields"),
      Object.keys(set.pinned).length > 0 && t("entryMovePins"),
      set.keepDate && t("entryMoveDate", { date: set.keepDate }),
      json(set.smart) !== json({ ...DEFAULT_SMART, ...now.smart }) && t("entryMoveSmart"),
    ].filter(Boolean).join(", ");
    const left = rec.draft || (rec.drafts || []).length || rec.queue ? ` ${t("entryMoveLeft")}` : "";
    const note = document.createElement("div");
    note.className = "tr-notice en-draft";
    note.id = "enMove";
    note.setAttribute("role", "status");
    note.innerHTML = `<div class="tr-notice-text">${esc(t("entryMoveAsk", { name, what }) + left)}</div>
      <div class="tr-notice-actions"><button class="btn btn-xs" id="enMoveYes" type="button">${esc(t("trSuggestYes"))}</button>
      <button class="btn btn-xs ghost" id="enMoveNo" type="button">${esc(t("trSuggestNo"))}</button></div>`;
    note.querySelector("#enMoveYes").addEventListener("click", () => {
      if (stale()) return;
      ui.fresh = null;
      ui.keyCol = ui.keyColSaved = set.keyCol;
      ui.fieldOrder = set.fieldOrder; ui.selected = set.selected;
      ui.pinned = new Set(Object.keys(set.pinned).map(Number));
      ui.fields = Object.fromEntries(Object.entries(set.pinned).filter(([, v]) => v));
      ui.smartCfg = set.smart; ui.keepDate = set.keepDate; ui.smart = newSmart();
      drawPanel(); render(); persistNow();
      toast(t("entryMoved", { name }), "success");
    });
    note.querySelector("#enMoveNo").addEventListener("click", () => { ui.fresh = null; persistNow(); render(); });
    return note;
  }

  // ── Zgodność z arkuszem ──
  // Wołane przed każdym rysowaniem i zapisem: numery wierszy i kolumn idą za arkuszem, a cel, którego nie da się
  // na pewno odnaleźć, przestaje być celem (kartka czeka na ponowny wybór). Zwraca true, gdy coś straciło cel.
  //
  // Tożsamość wiersza (id) zapisują tylko trzy miejsca: sync() po odnalezieniu wiersza, wybór człowieka i własny zapis
  // w tym wierszu — dwa ostatnie wyłącznie, gdy current(). Cofnij i Ponów jej nie ruszają: mogą przyjść przy innym
  // arkuszu albo przed przesunięciem numerów, więc wiersz sprawdza dopiero następny sync().
  const current = () => ui.scope === scopeKey() && ui.wb === workbook && !ui.ops.length && swbEntry.ready();
  // Wybór z listy narysowanej przed zmianą arkusza jest nieważny: rysujemy od nowa, człowiek wybiera jeszcze raz.
  function stale() {
    if (current()) return false;
    if (ui.queue && !ui.target) { ui.queue.mode = null; ui.step = "queue"; }
    render();
    return true;
  }
  const aimAt = (rowIndex0) => ({ rowIndex0, id: swbEntry.rowId(rowIndex0, ui.keyCol) });
  function sync() {
    const tracked = ui.wb === workbook;
    const ops = ui.ops;
    ui.ops = [];
    ui.wb = workbook;
    const old = ui.heads, now = headers();
    ui.heads = now.slice();
    if (old && (old.length !== now.length || old.some((h, i) => h !== now[i]))) {
      const once = (list, h) => list.indexOf(h) === list.lastIndexOf(h);
      syncCols(old, old.map((h, i) => {
        const c = now.indexOf(h);
        if (c >= 0 && once(now, h) && once(old, h)) return c;
        // zmieniona nazwa: tylko w tym samym, nieprzebudowanym pliku kolumna na pewno została na miejscu
        return tracked && !ops.length && old.length === now.length ? i : -1;
      }));
    }
    if (!tracked || ops.length) dropConsent(); // zgoda dotyczyła wierszy, które było widać
    syncCycles(tracked && !ops.length);
    const at = (r) => (ops.length ? swbShiftIndex(r, "row", ops) : r);
    const place = (id, r) => swbEntry.locate(id, at(r), tracked);
    let lost = false;
    [ui.queue, ui.queueDraft].forEach((q) => { if (q && syncQueue(q, place, at)) lost = true; });
    ui.drafts.forEach((d) => {
      if (d.target.newRow) return;
      // raz zgubiona szuka już tylko po treści: jej numer mógł przyjść z innego pliku
      const r = d.target.id ? swbEntry.locate(d.target.id, at(d.target.rowIndex0), tracked && !d.lost) : ui.oldCols ? null : placeOld(d.query, d.target.rowIndex0);
      d.lost = r === null;
      if (!d.lost) d.target = aimAt(r); else if (Number.isInteger(d.target.rowIndex0)) d.target.rowIndex0 = at(d.target.rowIndex0);
    });
    ui.oldCols = false;
    if (ui.target && !ui.target.newRow) {
      const r = place(ui.target.id, ui.target.rowIndex0);
      if (r !== null) ui.target = aimAt(r);
      else { dropTarget(); lost = true; }
    }
    freezeYears();
    if (lost) toast(t("entryRowLost"), "warning");
    return lost;
  }
  // Szkic sprzed zapamiętywania wiersza: ten sam numer, ten sam jedyny klucz — inaczej człowiek wybiera sam.
  function placeOld(text, r) {
    const row = swbEntry.rowAt(r);
    const key = row ? keyText(row).trim() : "";
    return key && C.fold(key) === C.fold(text) && swbEntry.rowsWithKey(ui.keyCol, key).length === 1 ? r : null;
  }
  // Otwarta kartka straciła wiersz: wpisane pola zostają (w kolejce przy pozycji, poza nią jako kartka do wznowienia).
  function dropTarget() {
    const q = ui.queue;
    if (q) { keepQueueCard(); q.mode = null; ui.step = "queue"; }
    else {
      const d = takeDraft();
      if (d) { d.lost = true; ui.drafts.unshift(d); }
      ui.query = "";
      ui.step = 1;
    }
    clearCard();
  }
  function clearCard() {
    ui.target = null; ui.fields = ui.queue ? {} : pinnedFields(); ui.notes = {};
    ui.overwrite = new Set(); ui.overwriteNotes = new Set(); ui.smartLast = null; ui.from = "";
  }
  // „Inny wiersz”: zaczęta kartka czeka nad wyborem wiersza („Wróć do niej” / „Odrzuć”), jak po odświeżeniu
  function changeTarget() {
    const d = takeDraft();
    // nowy wiersz z samym kluczem przepisanym z pola wyboru: nic nie ginie, tekst w tym polu zostaje
    const onlyKey = d && d.target.newRow && ownCount(d) === 1 && d.fields[ui.keyCol] === C.trimQuery(ui.query);
    if (d && !onlyKey) ui.drafts.unshift(d);
    clearCard();
    ui.step = 1; render(); persistNow();
  }
  function startRebind(d) { ui.rebind = d; ui.query = d.key || d.query || ""; ui.rebindAsk = true; }

  function syncQueue(q, place, at) {
    let lost = false;
    q.items.forEach((it) => {
      if (Number.isInteger(it.choice)) {
        const was = it.choice;
        if (it.state === "done") { it.choice = it.rowIndex0 = at(was); return; }
        const r = it.id ? place(it.id, was) : placeOld(it.text, was);
        if (r === null) { it.choice = null; it.status = "lost"; it.options = null; lost = true; return; }
        if (it.text === t("entryRowN", { n: excelRow(was) })) it.text = t("entryRowN", { n: excelRow(r) });
        setChoice(it, r);
      }
    });
    // pozycje bez wiersza: arkusz mógł dostać albo stracić pasujące wiersze
    q.items.forEach((it) => {
      if (it.state === "done" || (it.status !== "missing" && it.status !== "ambiguous" && it.status !== "lost")) return;
      const key = it.id ? it.id.key : it.text;
      const res = C.resolveList([key], swbEntry.searchRows(ui.keyCol), ui.keyCol, { foldCache: swbEntry.foldCache() })[0];
      const options = res.status === "ambiguous" ? res.options : res.status === "ok" ? [res.rowIndex0] : [];
      if (it.status === "missing" && options.length) { it.status = "lost"; it.choice = null; lost = true; }
      if (Number.isInteger(it.choice) && !options.includes(it.choice)) options.push(it.choice);
      it.options = options;
    });
    return lost;
  }
  function setChoice(it, r) { it.choice = it.rowIndex0 = r; it.id = swbEntry.rowId(r, ui.keyCol); }
  // własny zapis zmienił treść tych wierszy, ale to nadal te same wpisy
  function wrote(rows) {
    if (ui.queue && current()) ui.queue.items.forEach((it) => { if (pickable(it) && rows.includes(it.choice)) setChoice(it, it.choice); });
  }

  // Kolumny przesunięte, dodane albo usunięte: map[stary numer] = nowy numer albo -1.
  function syncCols(old, map) {
    const list = (cols) => [...cols].map((c) => map[c]).filter((c) => c >= 0);
    const byCol = (obj, gone) => {
      const out = {};
      Object.keys(obj || {}).forEach((c) => {
        if (map[c] >= 0) out[map[c]] = obj[c];
        else if (gone && String(obj[c] ?? "").trim()) gone.push(`${old[c]}: ${obj[c]}`);
      });
      return out;
    };
    const fixId = (id) => {
      if (!id) return;
      id.col = map[id.col] >= 0 ? map[id.col] : null;
      const cells = headers().map(() => "");
      String(id.cells || "").split("|").forEach((h, c) => { if (map[c] >= 0) cells[map[c]] = h; });
      id.cells = cells.join("|");
    };
    const fixCard = (d) => {
      const gone = d.gone || [];
      d.fields = byCol(d.fields, gone); d.notes = byCol(d.notes, gone);
      if (gone.length) d.gone = gone;
    };
    const cols = realCols();
    ui.fieldOrder = list(ui.fieldOrder); ui.selected = new Set(list(ui.selected));
    cols.forEach((c) => { if (!ui.fieldOrder.includes(c)) { ui.fieldOrder.push(c); ui.selected.add(c); } });
    ui.keyCol = map[ui.keyCol] >= 0 ? map[ui.keyCol] : defaultKeyCol();
    ui.pinned = new Set(list(ui.pinned));
    ui.drafts.forEach((d) => { fixCard(d); fixId(d.target.id); });
    [ui.queue, ui.queueDraft].forEach((q) => {
      if (!q) return;
      const gone = q.gone || [];
      q.common = byCol(q.common, gone);
      if (q.walkCommon) q.walkCommon = byCol(q.walkCommon);
      const key = (k) => (k[0] !== "f" ? k : map[k.slice(1)] >= 0 ? `f${map[k.slice(1)]}` : "");
      if (Array.isArray(q.perRow)) q.perRow = q.perRow.map(key).filter(Boolean);
      q.items.forEach((it) => {
        fixId(it.id);
        if (it.card) { fixCard(it.card); if (it.card.gone) { gone.push(...it.card.gone); delete it.card.gone; } }
        if (it.vals) it.vals = Object.fromEntries(Object.entries(it.vals).flatMap(([k, v]) => { if (key(k)) return [[key(k), v]]; if (String(v ?? "").trim()) gone.push(`${old[k.slice(1)]}: ${v}`); return []; }));
      });
      if (gone.length) q.gone = gone;
    });
    if (ui.target) {
      fixId(ui.target.id);
      const card = { fields: ui.fields, notes: ui.notes };
      fixCard(card);
      ui.fields = card.fields; ui.notes = card.notes; ui.smartLast = null;
      ui.overwrite = new Set(); ui.overwriteNotes = new Set();
      if (card.gone) toast(t("entryColGone", { list: card.gone.join(" · ") }), "warning");
    } else ui.fields = byCol(ui.fields);
  }
  // Zdaj/Wydaj trzyma osobę, miejsce itd. po kolejności w cyklu, więc po zmianie kolejności kolumn
  // wartości (i ręcznie ustawione role) idą za nazwą. Bez cykli w arkuszu czekają nietknięte.
  function syncCycles(renamed) {
    const old = ui.cyc;
    let src = cycleSrc();
    if (old && src && cfg().roles && src.labels.join("\t") !== old.labels.join("\t")) {
      const roles = src.labels.map((l) => old.roles[old.labels.indexOf(l)]);
      ui.smartCfg.roles = roles.every(Boolean) ? roles : null;
      src = cycleSrc();
    }
    if (!src) return;
    ui.cyc = { labels: src.labels.slice(), roles: src.roles.slice() };
    if (!old) return;
    const from = dataLabels(old), to = dataLabels(src);
    if (from.join("\t") === to.join("\t")) return;
    const map = from.map((l, i) => {
      const k = to.indexOf(l);
      return k >= 0 ? k : renamed && from.length === to.length && !from.includes(to[i]) ? i : -1;
    });
    const move = (data, gone) => {
      const out = {};
      Object.keys(data || {}).forEach((k) => { if (map[k] >= 0) out[map[k]] = data[k]; else if (filledVal(data[k])) gone.push(`${from[k]}: ${data[k]}`); });
      return out;
    };
    const fix = (holder, box) => {
      if (!holder.smart) return;
      const gone = box.gone || [];
      holder.smart.data = move(holder.smart.data, gone);
      if (gone.length) box.gone = gone;
    };
    ui.drafts.forEach((d) => fix(d, d));
    if (ui.target) {
      const box = { gone: null };
      fix(ui, box);
      if (box.gone) toast(t("entryColGone", { list: box.gone.join(" · ") }), "warning");
    }
    [ui.queue, ui.queueDraft].forEach((q) => {
      if (!q) return;
      fix(q, q);
      const key = (k) => (k[0] !== "d" ? k : map[k.slice(1)] >= 0 ? `d${map[k.slice(1)]}` : "");
      if (Array.isArray(q.perRow)) q.perRow = q.perRow.map(key).filter(Boolean);
      q.items.forEach((it) => {
        if (it.card) fix(it.card, q);
        const gone = q.gone || [];
        if (it.vals) it.vals = Object.fromEntries(Object.entries(it.vals).flatMap(([k, v]) => { if (key(k)) return [[key(k), v]]; if (filledVal(v)) gone.push(`${from[k.slice(1)]}: ${v}`); return []; }));
        if (gone.length) q.gone = gone;
      });
    });
  }
  const dataLabels = (c) => c.labels.filter((_, p) => c.roles[p] === "data");
  const defaultKeyCol = () => {
    // arkusz z cyklami: klucz to kolumna PRZED cyklami (Nr.), nie osoba z któregoś cyklu
    const rows = swbEntry.candidates(), cyc = smartSrc();
    const cols = headers().slice(0, cyc && cyc.first > 0 ? cyc.first : headers().length);
    return C.pickKeyColumn(cols, cols.map((_, i) => rows.map((r) => r.values[i])));
  };
  // Przed użyciem celu: false = nie wolno pisać (inny plik, trwa wczytywanie albo wiersz się zgubił).
  function targetsOk() {
    if (ui.scope !== scopeKey() || !swbEntry.ready()) { close(); toast(t("entryOtherFile"), "warning"); return false; }
    const same = current(), lost = sync();
    if (!lost && (same || ui.step === 2)) return true;
    if (!lost) toast(t("entryStale"), "warning"); // podgląd pokazywał poprzedni stan arkusza
    render(); persistNow();
    return false;
  }
  const suggests = [];
  let wakeLock = null;
  let dayTimer = 0;

  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
  const headers = () => currentDisplayModel.headers;
  const realCols = () => headers().map((_, i) => i).filter((i) => typeof cfmtIsRealCol !== "function" || cfmtIsRealCol(i));
  const columnValues = (col) => swbEntry.candidates().map((r) => r.values[col]);
  const profile = (col) => {
    if (!ui.profiles.has(col)) ui.profiles.set(col, C.profileColumn(columnValues(col)));
    return ui.profiles.get(col);
  };
  // Kolumny opisujące kandydatów to tylko napisy obok klucza: liczone raz na otwarcie, z próbki wierszy
  // rozłożonej po całym arkuszu. Liczenie z 10 000 wierszy przy każdym klawiszu zatrzymywało pisanie.
  const TELLING_SAMPLE = 1000;
  let telling = null; // { key, wb, cols: Map(n → kolumny) }
  function tellingCols(n) {
    const key = `${ui.scope}\t${ui.keyCol}\t${headers().join("\t")}`;
    if (!telling || telling.key !== key || telling.wb !== workbook) telling = { key, wb: workbook, cols: new Map() };
    if (!telling.cols.has(n)) {
      const all = swbEntry.candidates(), step = Math.max(1, Math.ceil(all.length / TELLING_SAMPLE));
      const rows = step === 1 ? all : all.filter((_, i) => i % step === 0);
      telling.cols.set(n, C.distinguishingCols(headers(), headers().map((_, i) => rows.map((r) => r.values[i])), ui.keyCol, n));
    }
    return telling.cols.get(n);
  }
  const isFormulaCol = (col) => {
    const ref = ui.target && !ui.target.newRow ? swbEntry.rowAt(ui.target.rowIndex0) : swbEntry.lastDataRow();
    const cell = ref ? swbEntry.sheetCell(ref.rowIndex0, col) : null;
    return !!(cell && cell.f);
  };
  const excelRow = (rowIndex0) => rowIndex0 + 1;
  // Odmiana do komunikatów z liczbą: „1 pozycja / 3 pozycje / 5 pozycji”, „do 1 wiersza”, „w 2 wierszach”.
  function countWords(n) {
    if (typeof currentLang !== "undefined" && currentLang === "en") return { items: n === 1 ? "item" : "items", rowsGen: n === 1 ? "row" : "rows", rowsLoc: n === 1 ? "row" : "rows" };
    const f = typeof plPluralForm === "function" ? plPluralForm(n) : (n === 1 ? "one" : "many");
    return { items: f === "one" ? "pozycja" : f === "few" ? "pozycje" : "pozycji", rowsGen: f === "one" ? "wiersza" : "wierszy", rowsLoc: f === "one" ? "wierszu" : "wierszach" };
  }
  const tn = (key, n, extra = {}) => t(key, { n, ...countWords(n), ...extra });
  const keyText = (row) => (row ? String(getDisplayValue(row, ui.keyCol) ?? "") : "");

  // ── Tryb smart (cykle od/do): karta pokazuje akcję, a silnik sam wybiera kolumny ──
  // Nazwy akcji i słowo na pozycję są per arkusz (Ustawienia), bo z kart korzystają różne osoby z różnymi arkuszami.
  const DEFAULT_SMART = { on: true, issueName: "", closeName: "", item: "", dateDefault: "today", anomalies: "ask", roles: null };
  const cfg = () => ui.smartCfg || DEFAULT_SMART;
  const smartSrc = () => (cfg().on && swbEntry.ready() ? swbEntry.cycleSource(cfg().roles) : null);
  const smartName = (a) => cfg()[a === "issue" ? "issueName" : "closeName"] || t(a === "issue" ? "entrySmartIssue" : "entrySmartClose");
  const itemWord = () => cfg().item || t("entrySmartItem");
  const smartDefaultDate = () => (filledVal(ui.keepDate) ? ui.keepDate : cfg().dateDefault === "empty" ? "" : C.todayText());
  // day = dzień, w którym data stanęła na kartce (kartka z wczoraj wraca ze swoją datą i to widać),
  // carried = data przeniesiona z poprzedniej karty: uwaga zostaje przy niej także po odpięciu „Zostaje”
  function newSmart(over = {}) { return { off: false, action: null, date: null, day: null, carried: null, data: {}, resolve: null, note: "", ...over }; }
  // ── Data zostawiona na następne karty („Zostaw”) i data z kartki sprzed dziś ──
  // s = ui.smart (karta) albo ui.queue.smart (ekran kolejki). Zmiana zostawionej daty zmienia też to, co zostaje.
  const dateKept = (s) => ui.keepDate !== null && s.date === ui.keepDate;
  const inWalk = (s) => (ui.queue && s !== ui.queue.smart ? ui.queue : null);
  function keepDateOf(s) {
    ui.keepDate = s.date;
    const q = inWalk(s);
    if (q) q.keep = true; // następne pozycje kolejki biorą zostawioną datę zamiast wspólnej
    if (ui.queue && s === ui.queue.smart) s.kept = true;
  }
  function setSmartDate(s, v) {
    const kept = dateKept(s);
    s.date = v; s.day = C.todayText();
    if (kept) keepDateOf(s);
  }
  // po zapisie zostaje pełna data: „28.12” zostawione w grudniu nie zmieni w styczniu roku
  function settleKeptDate() {
    if (!filledVal(ui.keepDate)) return;
    const full = smartDateText(ui.keepDate), sm = ui.queue && ui.queue.smart;
    if (sm && dateKept(sm)) sm.date = full;
    ui.keepDate = full;
  }
  function toggleKeepDate(s) {
    if (!dateKept(s)) { keepDateOf(s); return; }
    ui.keepDate = null;
    const q = inWalk(s);
    if (!q) { if (ui.queue) s.kept = false; return; }
    q.keep = false;
    if (q.smart && q.smart.kept) Object.assign(q.smart, { date: smartDefaultDate(), day: C.todayText(), carried: null, kept: false });
  }
  function useToday(s) {
    const q = inWalk(s), was = s.date;
    ui.keepDate = null;
    [s, q && q.smart && (q.smart.date === was || q.smart.kept) ? q.smart : null].forEach((x) => { if (x) Object.assign(x, { date: C.todayText(), day: C.todayText(), carried: null, kept: false }); });
    if (q) q.keep = false;
  }
  function dateNoticeText(s) {
    const date = smartDateText(s.date), today = C.todayText();
    if (!date || date === today) return "";
    if (dateKept(s)) return t("entryKeepDate", { date, today });
    if (filledVal(s.carried) && smartDateText(s.carried) === date) return t("entryCarriedDate", { date, today });
    return s.day && s.day !== today ? t("entryOldDate", { day: s.day, date, today }) : "";
  }
  const dateNoteHtml = () => `<div class="tr-notice en-date-note" id="enDateNote" hidden><div class="tr-notice-text"></div>
        <div class="tr-notice-actions"><button class="btn btn-xs" id="enDateToday" type="button">${esc(t("entryDateToday"))}</button></div></div>`;
  const dateFieldHtml = (s, label, id, attrs) => `<div class="tr-field en-field" id="enDateField">
      <div class="en-field-head"><label class="tr-field-label" for="${id}">${esc(label)}</label>
        <button class="btn btn-xs ghost en-pin" id="enKeepDate" type="button" aria-pressed="false">${ICON_PIN}<span></span></button></div>
      ${dateNoteHtml()}
      <input class="en-input" id="${id}" type="text" autocomplete="off" spellcheck="false" ${attrs} value="${esc(s.date)}">
      <div class="en-preview" id="enSmartNotes"></div>
    </div>`;
  function drawDateNote(s) {
    const pin = overlay.querySelector("#enKeepDate"), note = /** @type {HTMLElement | null} */ (overlay.querySelector("#enDateNote"));
    if (!pin || !note) return;
    const on = dateKept(s), text = dateNoticeText(s);
    pin.setAttribute("aria-pressed", String(on));
    /** @type {HTMLElement} */ (pin).dataset.hint = t(on ? "entryUnpin" : "entryKeepDateHint");
    pin.querySelector("span").textContent = t(on ? "entryPinOn" : "entryPinOff");
    showDateNote(note, text);
  }
  function showDateNote(note, text) {
    note.querySelector(".tr-notice-text").textContent = ui.noteSeen = text;
    note.hidden = !text;
  }
  // Podgląd ma tę samą uwagę o dacie co karta. Kartka mogła też stać na ekranie przez północ, więc nic nie idzie do
  // arkusza, dopóki aktualna uwaga nie była pokazana.
  const smartWrites = () => smartActive() && ui.smartLast && !ui.smartLast.note;
  const reviewedDate = () => (ui.step === "queueReview" ? (qSmartOn() ? qSmart() : null) : smartWrites() ? ui.smart : null);
  const unseenNote = (s) => !!s && !!dateNoticeText(s) && dateNoticeText(s) !== ui.noteSeen;
  function wireReviewDate(stage, s, redo) {
    const note = stage.querySelector("#enDateNote"), text = s ? dateNoticeText(s) : "";
    showDateNote(note, text);
    note.querySelector("#enDateToday").addEventListener("click", () => { useToday(s); redo(); render(); persistNow(); });
    return text;
  }
  // Nowy dzień przy otwartym Wpisywaniu (także na Macu, który nie przechodzi w tło)
  function dayTick() {
    if (!ui.open || committing || !current()) return;
    const turned = freezeYears(), review = ui.step === 3 || ui.step === "queueReview";
    if (review) { if (turned || unseenNote(reviewedDate())) render(); return; }
    const s = ui.step === 2 ? (smartActive() ? ui.smart : null) : ui.step === "queue" && qSmartOn() ? qSmart() : null;
    if (!unseenNote(s)) return;
    drawDateNote(s);
    live(dateNoticeText(s));
  }
  function wireDateField(s, input) {
    overlay.querySelector("#enKeepDate").addEventListener("click", () => { toggleKeepDate(s); drawDateNote(s); persistNow(); });
    overlay.querySelector("#enDateToday").addEventListener("click", () => {
      useToday(s);
      input.value = s.date;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      persistNow();
      (ui.step === 2 && s.action === "close" ? /** @type {HTMLElement} */ (overlay.querySelector("#enReviewBtn")) : input).focus();
    });
    drawDateNote(s);
    if (dateNoticeText(s)) live(dateNoticeText(s));
  }
  const smartActive = () => !!(ui.target && !ui.target.newRow && ui.smart && !ui.smart.off && smartSrc());
  const smartOpts = (s, resolve = s.resolve) => ({ date: s.date ?? smartDefaultDate(), data: s.data, resolve, roles: cfg().roles });
  const cellOf = (row, col) => String(getDisplayValue(row, col) ?? "");
  function cycleStateText(row, p) {
    if (!row || !p || !p.state) return "";
    const st = p.state, cy = p.cycles;
    const who = (c) => c.data.map((d) => cellOf(row, d.col)).filter(Boolean).join(" · ");
    const parts = [];
    if (st.issues.length) parts.push(t("entrySmartCheck", { why: st.issues.map((x) => t(x === "odd" ? "entrySmartOdd" : "entrySmartManyOpen")).join(", ") }));
    st.open.forEach((i) => { const c = cy[i]; parts.push([t("entrySmartOpenSince", { n: c.n, date: cellOf(row, c.start.col) }), who(c)].filter(Boolean).join(": ")); });
    if (!st.issues.length && !st.open.length) parts.push(st.free >= 0 ? t("entrySmartFree", { n: st.free + 1 }) : t("entrySmartFull"));
    return parts.join(" · ");
  }
  // Nota „Tylko notatka”: w komórce klucza; istniejąca notatka zostaje, nowa treść dochodzi pod nią.
  function smartNote(rowIndex0, text) {
    const cur = typeof swbNoteOf === "function" ? swbNoteOf(currentSheetName, XLSX.utils.encode_cell({ r: rowIndex0, c: currentStartCol + ui.keyCol })) : null;
    return { notes: { [ui.keyCol]: cur && cur.text ? `${cur.text}\n${text}` : text }, overwriteNotes: cur ? [ui.keyCol] : [] };
  }
  // główna kolumna decyzji (do pokazania „→ do2”): koniec przy Zdaj, start przy Wydaj
  const smartCol = (p, action) => (p.cycles && p.cycle ? p.cycles[p.cycle - 1][action === "close" ? "end" : "start"].col : null);

  const ICON_PIN = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="12" y1="17" x2="12" y2="22"/><path d="M5 17h14v-1.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1v4.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24Z"/></svg>';
  const ICON_NOTE = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>';
  const ICON_X = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';

  function destroySuggests() { while (suggests.length) { try { suggests.pop().destroy(); } catch { /* już zamknięte */ } } }

  function shell() {
    const src = `${esc(typeof currentFileName !== "undefined" && currentFileName ? currentFileName : "")} · ${esc(currentSheetName)}`;
    overlay.innerHTML = `
      <div class="tr-head">
        <div class="tr-head-main">
          <div class="tr-title" id="entryTitle">${esc(t("entryTitle"))}</div>
          <div class="tr-source">${src}</div>
        </div>
        <div class="tr-head-tools">
          <button class="btn btn-sm ghost" id="enLogBtn" type="button" aria-expanded="false" aria-controls="enLog">${esc(t("entryLog", { n: logged().length }))}</button>
          <button class="btn btn-sm ghost" id="enSettingsBtn" type="button" aria-expanded="false" aria-controls="enSettings">${esc(t("entrySettings"))}</button>
          <button class="btn btn-sm ghost" id="enFontBtn" type="button" aria-label="${esc(t("entryFont"))}" data-hint="${esc(t("entryFontHint"))}">Aa</button>
          <button class="modal-close" id="enCloseBtn" type="button" aria-label="${esc(t("entryClose"))}">${ICON_X}</button>
        </div>
      </div>
      <div class="en-live visually-hidden" id="enLive" aria-live="polite"></div>
      <div class="tr-stage-wrap en-stage-wrap"><div class="en-panel-slot" id="enPanelSlot"></div><div class="tr-stage en-stage" id="enStage"></div></div>
      <div class="tr-bar en-bar" id="enBar"></div>`;
    overlay.querySelector("#enCloseBtn").addEventListener("click", close);
    overlay.querySelector("#enSettingsBtn").addEventListener("click", () => togglePanel("settings"));
    overlay.querySelector("#enLogBtn").addEventListener("click", () => togglePanel("log"));
    overlay.querySelector("#enFontBtn").addEventListener("click", () => {
      ui.font = ui.font % 3 + 1;
      overlay.dataset.font = String(ui.font);
    });
  }
  function togglePanel(which) {
    ui.panel = ui.panel === which ? null : which;
    drawPanel();
    if (!ui.panel) render();
  }

  // „Ostatnie wpisy” bez kartek cofniętych (dymek, ⌘Z, przycisk) — ponowione wracają na listę
  const logged = () => ui.sessionLog.filter((x) => !(ui.logCards.get(x.g) || {}).off);
  function trackCard(card, flip) {
    ui.logCards.set(ui.logGroup, card);
    if (card) card.onFlip = (off) => { if (flip) flip(off); if (ui.open) drawPanel(); };
  }

  function drawPanel() {
    const slot = overlay.querySelector("#enPanelSlot");
    if (!slot) return;
    overlay.querySelector("#enSettingsBtn")?.setAttribute("aria-expanded", String(ui.panel === "settings"));
    overlay.querySelector("#enLogBtn")?.setAttribute("aria-expanded", String(ui.panel === "log"));
    const logBtn = overlay.querySelector("#enLogBtn");
    if (logBtn) logBtn.textContent = t("entryLog", { n: logged().length });
    if (ui.panel === "settings") {
      const opts = [["fuzzyTarget", "entryOptFuzzy"], ["typoHints", "entryOptTypo"], ["typeHints", "entryOptType"], ["suggestions", "entryOptSuggest"], ["duplicateGuard", "entryOptDup"], ["confirmStep", "entryOptConfirm"], ["queryOperators", "entryOptQuery"]];
      const textCols = realCols();
      slot.innerHTML = `<section class="tr-card en-card en-panel" id="enSettings" aria-label="${esc(t("entrySettings"))}">
        <label class="en-label" for="enKeyCol">${esc(t("entryKeyColLabel"))}</label>
        <select class="en-select" id="enKeyCol">${textCols.map((c) => `<option value="${c}" ${c === ui.keyCol ? "selected" : ""}>${esc(headers()[c])}</option>`).join("")}</select>
        <h2 class="en-panel-title">${esc(t("entryOptionsTitle"))}</h2>
        ${opts.map(([k, label]) => `<label class="en-check"><input type="checkbox" data-en-opt="${k}" ${ui.options[k] ? "checked" : ""}> ${esc(t(label))}</label>`).join("")}
        <p class="en-hint">${esc(t("entryOptionsNote"))}</p>
        <h2 class="en-panel-title">${esc(t("entryQueueTitle"))}</h2>
        ${[["queueLists", "entryOptQueueLists"], ["orNumbersAsList", "entryOptOrList"], ["queueAutoNext", "entryOptQueueAutoNext"]].map(([k, label]) => `<label class="en-check"><input type="checkbox" data-en-opt="${k}" ${ui.options[k] ? "checked" : ""}> ${esc(t(label))}</label>`).join("")}
        <label class="en-label" for="enQueueMissing">${esc(t("entryQueueMissingLabel"))}</label>
        <select class="en-select" id="enQueueMissing">
          <option value="skip" ${ui.options.queueMissing !== "new" ? "selected" : ""}>${esc(t("entryQSkipOpt"))}</option>
          <option value="new" ${ui.options.queueMissing === "new" ? "selected" : ""}>${esc(t("entryQNewOpt"))}</option>
        </select>
        ${smartSettingsHtml()}
        <h2 class="en-panel-title">${esc(t("entryFieldsTitle"))}</h2>
        <ul class="en-fieldlist">${ui.fieldOrder.map((c, i) => `<li class="en-fieldrow" data-en-fieldrow="${c}">
          <label class="en-check"><input type="checkbox" data-en-field-on ${ui.selected.has(c) ? "checked" : ""}> ${esc(headers()[c])}</label>
          <span class="en-move">
            <button class="btn btn-xs ghost" type="button" data-en-move="up" ${i === 0 ? "disabled" : ""} aria-label="${esc(t("entryMoveUp", { name: headers()[c] }))}">↑</button>
            <button class="btn btn-xs ghost" type="button" data-en-move="down" ${i === ui.fieldOrder.length - 1 ? "disabled" : ""} aria-label="${esc(t("entryMoveDown", { name: headers()[c] }))}">↓</button>
          </span></li>`).join("")}</ul>
      </section>`;
      slot.querySelector("#enKeyCol").addEventListener("change", (e) => { ui.keyCol = Number(/** @type {HTMLInputElement} */ (e.target).value); ui.keyColSaved = ui.keyCol; persistNow(); });
      slot.querySelectorAll("[data-en-opt]").forEach((cb) => cb.addEventListener("change", () => { ui.options[/** @type {HTMLElement} */ (cb).dataset.enOpt] = /** @type {HTMLInputElement} */ (cb).checked; persistNow(); }));
      slot.querySelector("#enQueueMissing").addEventListener("change", (e) => { ui.options.queueMissing = /** @type {HTMLInputElement} */ (e.target).value === "new" ? "new" : "skip"; persistNow(); });
      wireSmartSettings(slot);
      slot.querySelectorAll("[data-en-fieldrow]").forEach((li) => {
        const c = Number(/** @type {HTMLElement} */ (li).dataset.enFieldrow);
        li.querySelector("[data-en-field-on]").addEventListener("change", (e) => { if (/** @type {HTMLInputElement} */ (e.target).checked) ui.selected.add(c); else ui.selected.delete(c); persistNow(); });
        li.querySelectorAll("[data-en-move]").forEach((b) => b.addEventListener("click", () => {
          const i = ui.fieldOrder.indexOf(c);
          const j = /** @type {HTMLElement} */ (b).dataset.enMove === "up" ? i - 1 : i + 1;
          if (j < 0 || j >= ui.fieldOrder.length) return;
          [ui.fieldOrder[i], ui.fieldOrder[j]] = [ui.fieldOrder[j], ui.fieldOrder[i]];
          persistNow();
          drawPanel();
          /** @type {HTMLElement | null} */ (slot.querySelector(`[data-en-fieldrow="${c}"] [data-en-move="${/** @type {HTMLElement} */ (b).dataset.enMove}"]`))?.focus();
        }));
      });
    } else if (ui.panel === "log") {
      const fmt = (ms) => new Date(ms).toLocaleTimeString(currentLang === "en" ? "en-GB" : "pl-PL", { hour: "2-digit", minute: "2-digit" });
      // ostatni zapis (kartka albo „naraz”) — ile wierszy cofnie (testerzy AI 2026-12-11: Cofnij był tylko w znikającym dymku)
      const log = logged(), top = log[0];
      const lastN = top ? log.filter((x) => top.g != null && x.g === top.g).length || 1 : 0;
      slot.innerHTML = `<section class="tr-card en-card en-panel" id="enLog" aria-label="${esc(t("entryLogTitle"))}">
        <h2 class="en-panel-title">${esc(t("entryLogTitle"))}</h2>
        ${top ? `<button class="btn btn-sm ghost" type="button" id="enLogUndo">${esc(t("entryLogUndo", { n: lastN }))}</button>` : ""}
        ${log.length ? `<ul class="en-fieldlist">${log.map((x) => `<li class="en-fieldrow">
          <span class="en-log-key">${esc(x.key)} · ${esc(x.rowIndex0 < 0 ? t("entryRowGone") : t("entryRowN", { n: x.rowIndex0 + 1 }))} · ${esc(fmt(x.at))}</span>
          ${x.rowIndex0 < 0 ? "" : `<button class="btn btn-xs ghost" type="button" data-en-log-row="${x.rowIndex0}">${esc(t("entryDoneShow"))}</button>`}</li>`).join("")}</ul>` : `<p class="en-hint">${esc(t("entryLogEmpty"))}</p>`}
      </section>`;
      slot.querySelectorAll("[data-en-log-row]").forEach((b) => b.addEventListener("click", () => showInTable(log.find((x) => String(x.rowIndex0) === /** @type {HTMLElement} */ (b).dataset.enLogRow))));
      slot.querySelector("#enLogUndo")?.addEventListener("click", () => {
        if (!swbEntry.undoCard(ui.logCards.get(top.g) || null)) { toast(t("entryUndoGone"), "info"); return; }
        toast(t("entryUndone"), "info");
        render();
      });
    } else {
      slot.innerHTML = "";
    }
  }

  // Ustawienia → Tryb smart (per arkusz). Sekcja tylko, gdy arkusz ma cykle (wykrycie automatyczne).
  function smartSettingsHtml() {
    const auto = swbEntry.ready() ? swbEntry.cycleSource(null) : null;
    if (!auto) return "";
    const c = cfg();
    const src = swbEntry.cycleSource(c.roles) || auto;
    const roleOpt = (p, r) => `<option value="${r}" ${src.roles[p] === r ? "selected" : ""}>${esc(t({ data: "entrySmartRoleData", start: "entrySmartRoleStart", end: "entrySmartRoleEnd", skip: "entrySmartRoleSkip" }[r]))}</option>`;
    const sel = (id, label, val, opts) => `<label class="en-label" for="${id}">${esc(t(label))}</label>
      <select class="en-select" id="${id}">${opts.map(([v, k]) => `<option value="${v}" ${val === v ? "selected" : ""}>${esc(t(k))}</option>`).join("")}</select>`;
    const txt = (id, label, val, ph) => `<label class="en-label" for="${id}">${esc(t(label))}</label>
      <input class="en-input" id="${id}" type="text" autocomplete="off" value="${esc(val)}" placeholder="${esc(ph)}">`;
    return `<h2 class="en-panel-title">${esc(t("entrySmartTitle"))}</h2>
      <p class="en-hint">${esc(t("entrySmartDetected", { count: src.count, span: src.span, labels: src.labels.join(", ") }))}</p>
      <label class="en-check"><input type="checkbox" id="enSmartOnOpt" ${c.on ? "checked" : ""}> ${esc(t("entrySmartOptOn"))}</label>
      ${txt("enSmartIssueName", "entrySmartIssueNameLabel", c.issueName, t("entrySmartIssue"))}
      ${txt("enSmartCloseName", "entrySmartCloseNameLabel", c.closeName, t("entrySmartClose"))}
      ${txt("enSmartItemWord", "entrySmartItemLabel", c.item, t("entrySmartItem"))}
      ${sel("enSmartDateDefault", "entrySmartDateLabel", c.dateDefault, [["today", "entrySmartDateToday"], ["empty", "entrySmartDateEmpty"]])}
      ${sel("enSmartAnomalies", "entrySmartAnomLabel", c.anomalies, [["ask", "entrySmartAnomAsk"], ["skip", "entrySmartAnomSkip"]])}
      <div class="en-label">${esc(t("entrySmartRolesLabel"))}</div>
      <ul class="en-fieldlist">${src.labels.map((l, p) => `<li class="en-fieldrow"><label class="en-role-label" for="enRole${p}">${esc(l)}</label>
        <select class="en-select" id="enRole${p}" data-en-role="${p}">${["data", "start", "end", "skip"].map((r) => roleOpt(p, r)).join("")}</select></li>`).join("")}</ul>
      <p class="en-warn" id="enSmartRolesBad" hidden>${esc(t("entrySmartRolesBad"))}</p>`;
  }
  function wireSmartSettings(slot) {
    if (!slot.querySelector("#enSmartOnOpt")) return;
    const c = ui.smartCfg;
    const save = () => { persistNow(); };
    slot.querySelector("#enSmartOnOpt").addEventListener("change", (e) => { c.on = e.target.checked; save(); });
    [["enSmartIssueName", "issueName"], ["enSmartCloseName", "closeName"], ["enSmartItemWord", "item"]].forEach(([id, k]) => {
      const el = slot.querySelector(`#${id}`);
      const set = () => { c[k] = el.value.trim(); save(); };
      el.addEventListener("input", set); el.addEventListener("change", set);
    });
    slot.querySelector("#enSmartDateDefault").addEventListener("change", (e) => { c.dateDefault = e.target.value === "empty" ? "empty" : "today"; save(); });
    slot.querySelector("#enSmartAnomalies").addEventListener("change", (e) => { c.anomalies = e.target.value === "skip" ? "skip" : "ask"; save(); });
    slot.querySelectorAll("[data-en-role]").forEach((el) => el.addEventListener("change", () => {
      const roles = [...slot.querySelectorAll("[data-en-role]")].map((x) => x.value);
      const good = roles.filter((r) => r === "start").length === 1 && roles.filter((r) => r === "end").length === 1;
      slot.querySelector("#enSmartRolesBad").hidden = good;
      c.roles = good ? roles : null;
      save();
    }));
  }

  // ── Zapisane kartki: „Ostatnie wpisy” i „Pokaż w tabeli” w dymku ──
  // Dymek może wisieć długo i przeżyć wyjście z Wpisywania, zmianę arkusza i wstawione wiersze, więc numery
  // przesuwają się od razu przy operacji (moved), a nie dopiero przy następnym rysowaniu.
  let written = { wb: null, list: [] };
  function logWritten(rowIndex0, at = Date.now()) {
    if (written.wb !== workbook) written = { wb: workbook, list: [] };
    const x = { key: keyText(swbEntry.rowAt(rowIndex0)), rowIndex0, at, g: ui.logGroup, sheet: currentSheetName, col: ui.keyCol, id: swbEntry.rowId(rowIndex0, ui.keyCol) };
    written.list.push(x);
    ui.sessionLog.unshift(x);
    return x;
  }
  async function showInTable(x) {
    if (written.wb !== workbook || !written.list.includes(x)) { toast(t("entryShowOther"), "warning"); return; }
    if (!workbook.Sheets[x.sheet]) { toast(t("entryShowGone"), "warning"); return; }
    // po sortowaniu wiersz stoi gdzie indziej, a usunięty mógł wrócić przez Cofnij: najpierw szukamy go po treści
    const find = () => swbEntry.locate(x.id, x.rowIndex0, x.rowIndex0 >= 0) ?? x.rowIndex0;
    if (currentSheetName === x.sheet && swbEntry.ready() && find() < 0) { toast(t("entryShowGone"), "warning"); return; }
    close();
    if (currentSheetName !== x.sheet || !swbEntry.ready()) {
      const was = currentDisplayModel, end = Date.now() + 6000;
      const there = () => currentSheetName === x.sheet && currentDisplayModel !== was && swbEntry.ready() && document.body.getAttribute("aria-busy") !== "true";
      sheetSelect.value = x.sheet;
      loadBtn.click();
      while (!there() && Date.now() < end) await new Promise((res) => setTimeout(res, 60));
      if (!there()) return;
      if (written.wb !== workbook) { toast(t("entryShowOther"), "warning"); return; } // w tym czasie wczytał się inny plik
      if (find() < 0) { toast(t("entryShowGone"), "warning"); return; }
    }
    setFocusedCell(`wide:${find()}`, x.col, { scroll: true });
  }

  const live = (msg) => { const el = overlay.querySelector("#enLive"); if (el) el.textContent = msg; };

  function render() {
    destroySuggests();
    const stage = overlay.querySelector("#enStage");
    const bar = overlay.querySelector("#enBar");
    if (!stage || !bar) return;
    if (ui.scope !== scopeKey() || !swbEntry.ready()) { targetsOk(); return; }
    sync();
    if (ui.step === 1) renderTarget(stage, bar);
    else if (ui.step === 2) renderFields(stage, bar);
    else if (ui.step === "queue") renderQueue(stage, bar);
    else if (ui.step === "queueReview") renderQueueReview(stage, bar);
    else if (ui.step === "queueAfter") renderQueueAfter(stage, bar);
    else renderReview(stage, bar);
  }

  // ── Krok 1: cel ──
  const pickingItem = () => (ui.rebind && ui.rebind.item) || null; // wiersz dla pozycji kolejki, nie nowa kartka
  function renderTarget(stage, bar) {
    const forItem = pickingItem();
    stage.innerHTML = `
      <div class="tr-card en-card">
        <div class="en-target-line"><label class="en-label" for="enTargetInput">${esc(t("entryTargetLabel"))}</label></div>
        <input class="en-input en-target-input" id="enTargetInput" type="text" autocomplete="off" spellcheck="false"
          enterkeyhint="go" role="combobox" aria-expanded="false" aria-controls="enCandidates" aria-autocomplete="list"
          placeholder="${esc(t("entryTargetPlaceholder"))}" value="${esc(ui.query)}">
        <div class="en-hint" id="enKeyHint">${esc(t("entryTargetHint", { col: headers()[ui.keyCol] || "" }))}</div>
        <div class="en-candidates" id="enCandidates" role="listbox" aria-label="${esc(t("entryTargetLabel"))}"></div>
        <dl class="en-help" id="enHelp" ${String(ui.query || "").trim() || forItem ? "hidden" : ""}>
          <dt>${esc(t("entryHelpOne"))}</dt><dd>${esc(t("entryHelpOneEx"))}</dd>
          <dt>${esc(t("entryHelpList"))}</dt><dd>${esc(t("entryHelpListEx"))}</dd>
          <dt>${esc(t("entryHelpQuery"))}</dt><dd>${esc(t("entryHelpQueryEx"))}</dd>
          <dt>${esc(t("entryHelpNew"))}</dt><dd>${esc(t("entryHelpNewEx"))}</dd>
        </dl>
      </div>`;
    bar.innerHTML = `<span class="en-keys">${esc(t("entryKeysHint"))}</span>`;
    if (ui.queueDraft && !ui.queue) {
      const qd = ui.queueDraft;
      const note = document.createElement("div");
      note.className = "tr-notice en-draft";
      note.id = "enQueueDraft";
      note.setAttribute("role", "status");
      note.innerHTML = `<div class="tr-notice-text">${esc(t("entryQDraft", { done: qd.done || 0, n: qd.items.length }))}</div>
        <div class="tr-notice-actions"><button class="btn btn-xs" id="enQueueDraftResume" type="button">${esc(t("entryDraftResume"))}</button>
        <button class="btn btn-xs ghost" id="enQueueDraftDiscard" type="button">${esc(t("entryDraftDiscard"))}</button></div>`;
      stage.prepend(note);
      note.querySelector("#enQueueDraftResume").addEventListener("click", () => {
        ui.queue = ui.queueDraft; ui.queueDraft = null; ui.queue.mode = null; ui.target = null; ui.step = "queue"; render(); persistNow();
      });
      note.querySelector("#enQueueDraftDiscard").addEventListener("click", () => {
        ui.queueDraft = null; persistNow(); note.remove(); /** @type {HTMLElement | null} */ (overlay.querySelector("#enTargetInput"))?.focus();
      });
    }
    if (forItem) {
      const note = document.createElement("div");
      note.className = "tr-notice en-draft";
      note.setAttribute("role", "status");
      note.innerHTML = `<div class="tr-notice-text">${esc(t("entryQPicking", { key: forItem.text }) + valsText(itemVals(forItem)))}</div>
        <div class="tr-notice-actions"><button class="btn btn-xs ghost" id="enQPickCancel" type="button">${esc(t("entryCancel"))}</button></div>`;
      note.querySelector("#enQPickCancel").addEventListener("click", () => { ui.rebind = null; ui.query = ""; ui.step = "queue"; render(); });
      stage.prepend(note);
    } else {
      const found = findSettings();
      if (found) stage.prepend(settingsNotice(found));
      [...ui.drafts].reverse().forEach((d) => stage.prepend(draftNotice(d, d === ui.drafts[0])));
    }
    const input = stage.querySelector("#enTargetInput");
    // ściągawka = pusty stan pola: znika, gdy pojawiają się wyniki
    input.addEventListener("input", () => { ui.query = input.value; ui.rebindAsk = false; stage.querySelector("#enHelp").hidden = !!input.value.trim() || !!forItem; search(); });
    input.addEventListener("keydown", onTargetKey);
    search();
    input.focus();
  }

  // „Masz niedokończoną kartkę…”: wznowienie od razu albo (gdy nie wiadomo, który to teraz wiersz) po wyborze wiersza.
  const valsText = (vals) => (vals.length ? ` (${vals.join(" · ")})` : "");
  const draftKey = (d) => d.key || (d.target.id && d.target.id.key) || d.query || (d.target.newRow ? t("entryDraftNew") : t("entryRowN", { n: excelRow(d.target.rowIndex0) }));
  function draftNotice(d, first) {
    const picking = ui.rebind === d;
    const key = draftKey(d);
    // szkic starszej wersji nie wie, czyj był wiersz — to nie znaczy, że arkusz się zmienił
    const text = !d.lost ? t("entryDraft", { key, n: ownCount(d) })
      : t(picking ? "entryDraftPicking" : d.target.id ? "entryDraftLost" : "entryDraftOld", { key }) + valsText(cardVals(d));
    const gone = d.gone ? ` ${t("entryColGone", { list: d.gone.join(" · ") })}` : "";
    const note = document.createElement("div");
    note.className = "tr-notice en-draft";
    if (first) note.id = "enDraft";
    note.setAttribute("role", "status");
    note.innerHTML = `<div class="tr-notice-text">${esc(text + gone)}</div>
      <div class="tr-notice-actions"><button class="btn btn-xs${picking ? " ghost" : ""}" ${first ? 'id="enDraftResume"' : ""} data-en-resume type="button">${esc(t(picking ? "entryCancel" : d.lost ? "entryDraftPick" : "entryDraftResume"))}</button>
      <button class="btn btn-xs ghost" ${first ? 'id="enDraftDiscard"' : ""} data-en-discard type="button">${esc(t("entryDraftDiscard"))}</button></div>`;
    note.querySelector("[data-en-resume]").addEventListener("click", () => {
      if (picking) { ui.rebind = null; ui.query = ""; render(); }
      else if (d.lost) { startRebind(d); render(); }
      else resumeDraft(d, d.target);
    });
    note.querySelector("[data-en-discard]").addEventListener("click", () => {
      ui.drafts = ui.drafts.filter((x) => x !== d);
      if (picking) { ui.rebind = null; ui.query = ""; }
      render(); persistNow();
    });
    return note;
  }
  function resumeDraft(d, where) {
    ui.drafts = ui.drafts.filter((x) => x !== d);
    ui.from = ui.rebind === d ? draftKey(d) : d.from || "";
    ui.rebind = null;
    ui.query = d.query || "";
    ui.target = where;
    ui.fields = { ...pinnedFields(), ...d.fields };
    ui.notes = { ...(d.notes || {}) };
    ui.overwrite = new Set();
    ui.overwriteNotes = new Set();
    ui.smart = newSmart(d.smart ? { ...d.smart, day: d.smart.day || C.todayText(new Date(d.savedAt || Date.now())) } : { off: true }); // szkice bez „smart” to wpisane pola — wraca zwykła karta
    ui.smartLast = null;
    ui.step = 2;
    render(); persistNow();
  }

  function search() {
    const rows = swbEntry.candidates();
    const q = C.trimQuery(ui.query);
    // lista celów („031, 032, 045-048”) = propozycja kolejki zamiast szukania jednego wiersza
    ui.list = ui.options.queueLists && !pickingItem() ? C.parseTargetList(q, headers(), { orList: ui.options.orNumbersAsList }) : null;
    if (ui.list) { ui.queryMode = false; ui.queryCrit = null; ui.targets = []; ui.active = 0; drawCandidates(); return; }
    ui.queryMode = !!ui.options.queryOperators && C.looksLikeQuery(q, headers());
    ui.queryCrit = null;
    if (ui.queryMode) {
      // ta sama składnia i ten sam silnik co szybkie szukanie (workbook.js) — po wszystkich kolumnach pliku
      const criterion = { query: q, mode: "contains", indexes: realCols(), headers: headers(), operatorsEnabled: true, negated: false, emptyMode: "all" };
      ui.queryCrit = criterion;
      let hits = [];
      try { hits = rows.filter((r) => rowMatchesTextFilter(r, [criterion], false)); } catch { hits = []; }
      ui.queryTotal = hits.length;
      ui.queryHits = hits.map((r) => r.rowIndex0);
      ui.targets = hits.slice(0, 6).map((r) => ({ rowIndex0: r.rowIndex0, score: 3, exact: false }));
      ui.active = hits.length === 1 ? 0 : -1; // zapytanie jest precyzyjne — jedno trafienie = wybrane
    } else {
      ui.queryTotal = 0;
      ui.targets = C.findTargets(swbEntry.searchRows(ui.keyCol), ui.keyCol, q, { fuzzy: ui.options.fuzzyTarget, foldCache: swbEntry.foldCache() });
      // jeden dokładny kandydat = podświetlony (Enter go wybiera); kilka albo literówki — wybiera człowiek
      const exact = ui.targets.filter((x) => x.exact);
      ui.active = exact.length === 1 && ui.targets[0] && ui.targets[0].exact ? 0 : -1;
      if (ui.rebind && ui.rebindAsk) ui.active = -1; // ponowny wybór wiersza robi człowiek, nie sam Enter
    }
    drawCandidates();
  }

  function drawCandidates() {
    const box = overlay.querySelector("#enCandidates");
    const input = overlay.querySelector("#enTargetInput");
    if (!box || !input) return;
    const cols = tellingCols(2);
    const q = C.trimQuery(ui.query);
    if (ui.list) {
      const dup = ui.list.dupes.length ? `<div class="en-hint">${esc(t("entryQueueDupes", { list: ui.list.dupes.join(", ") }))}</div>` : "";
      box.innerHTML = `<div class="en-cand en-cand-new en-cand-queue" role="option" id="enCand0" data-en-queue aria-selected="true">${esc(tn("entryQueueOpen", ui.list.items.length))}</div>${dup}`;
      input.setAttribute("aria-expanded", "true");
      input.setAttribute("aria-activedescendant", "enCand0");
      const opt = box.querySelector("[data-en-queue]");
      opt.addEventListener("mousedown", (e) => e.preventDefault()); // fokus zostaje w polu (nie pointerdown: WebKit kasuje wtedy click po dotyku)
      opt.addEventListener("click", () => openQueue(ui.list));
      const keyHint = overlay.querySelector("#enKeyHint");
      if (keyHint) /** @type {HTMLElement} */ (keyHint).hidden = false;
      return;
    }
    const items = ui.targets.map((tg, i) => {
      const row = swbEntry.rowAt(tg.rowIndex0);
      const extra = cols.map((c) => `${esc(headers()[c])}: ${esc(getDisplayValue(row, c) || "—")}`).join(" · ");
      // przy zapytaniu: DLACZEGO ten wiersz pasuje (np. „032” w innej kolumnie niż numer)
      let why = "";
      if (ui.queryCrit && typeof collectMatchingCellsForRow === "function") {
        let hitCols = [];
        try { hitCols = [...collectMatchingCellsForRow(row, [ui.queryCrit], null)].filter((c) => c !== ui.keyCol).sort((a, b) => a - b).slice(0, 2); } catch { hitCols = []; }
        if (hitCols.length) why = `<span class="en-cand-why">${esc(t("entryWhy", { where: hitCols.map((c) => `${headers()[c]}: ${getDisplayValue(row, c)}`).join(" · ") }))}</span>`;
      }
      return `<div class="en-cand" role="option" id="enCand${i}" data-en-row="${tg.rowIndex0}" aria-selected="${i === ui.active}">
        <span class="en-cand-key">${esc(keyText(row))}</span>
        <span class="en-cand-extra">${extra}</span>${why}
        <span class="en-cand-row">${esc(t("entryRowN", { n: excelRow(tg.rowIndex0) }))}</span></div>`;
    });
    const newIdx = ui.targets.length;
    const newLabel = ui.queryMode ? t("entryNewRow") : t("entryNewRowFor", { text: q });
    if (q && !pickingItem()) items.push(`<div class="en-cand en-cand-new" role="option" id="enCand${newIdx}" data-en-new aria-selected="${ui.active === newIdx}">${esc(newLabel)}</div>`);
    const keyHint = overlay.querySelector("#enKeyHint");
    if (keyHint) /** @type {HTMLElement} */ (keyHint).hidden = ui.queryMode; // zapytanie szuka we wszystkich kolumnach, nie tylko w kluczu
    // przy kilku wynikach zapytania: wszystkie naraz do kolejki (np. „Status:=wzięta” → przejdź po każdym)
    const allBtn = ui.queryMode && ui.queryTotal >= 2 && !pickingItem()
      ? `<button class="btn btn-xs en-queue-all" type="button" data-en-queue-all>${esc(t("entryQueueAll", { n: ui.queryTotal }))}</button>` : "";
    box.innerHTML = (ui.queryMode ? `<div class="en-hint en-query-hint" id="enQueryHint">${esc(t("entryQueryHint", { n: ui.queryTotal }))}</div>${allBtn}` : "") + items.join("");
    box.querySelector("[data-en-queue-all]")?.addEventListener("click", () => openQueueRows(ui.queryHits || []));
    input.setAttribute("aria-expanded", items.length ? "true" : "false");
    if (ui.active >= 0) input.setAttribute("aria-activedescendant", `enCand${ui.active}`); else input.removeAttribute("aria-activedescendant");
    box.querySelectorAll(".en-cand").forEach((el, i) => { // przycisk „wszystkie do kolejki” nie jest opcją listy
      // indeks = pozycja wśród opcji (podpowiedź o zapytaniu nie jest opcją)
      el.addEventListener("mousedown", (e) => e.preventDefault()); // fokus zostaje w polu (nie pointerdown: WebKit kasuje wtedy click po dotyku)
      el.addEventListener("click", () => { ui.active = i; choose(); });
    });
    if (q && !ui.targets.length) live(t(ui.queryMode ? "entryQueryNone" : "entryNoMatch"));
    else if (ui.targets.length > 1 && ui.active < 0) live(t("entryPickHint"));
  }

  function onTargetKey(e) {
    const total = ui.targets.length + (ui.query.trim() && !pickingItem() ? 1 : 0);
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (!total) return;
      const d = e.key === "ArrowDown" ? 1 : -1;
      ui.active = ui.active < 0 ? (d > 0 ? 0 : total - 1) : (ui.active + d + total) % total;
      drawCandidates();
    } else if (e.key === "Enter" && !e.ctrlKey && !e.metaKey) {
      e.preventDefault();
      if (ui.list) { openQueue(ui.list); return; }
      if (ui.active >= 0) choose();
      else if (ui.rebind && ui.rebindAsk) live(t("entryPickHint"));
      else if (ui.query.trim() && !ui.targets.length && !ui.queryMode && !pickingItem()) { ui.active = 0; choose(); }
      else if (ui.queryMode && !ui.targets.length) live(t("entryQueryNone"));
      else if (ui.targets.length) live(t("entryPickHint"));
    }
  }

  async function choose() {
    const isNew = ui.active === ui.targets.length;
    if (!isNew) {
      const tg = ui.targets[ui.active];
      if (!tg) return;
      startCard({ rowIndex0: tg.rowIndex0 });
      return;
    }
    if (!ui.queryMode && ui.options.duplicateGuard && C.isDuplicateRisk(ui.targets)) {
      const best = ui.targets[0];
      const row = swbEntry.rowAt(best.rowIndex0);
      const n = excelRow(best.rowIndex0);
      const ans = await appDialog({
        title: t("entryDupTitle"),
        message: t("entryDupMsg", { key: keyText(row), n }),
        actions: [{ label: t("entryDupFill", { n }), value: "fill", kind: "primary" }, { label: t("entryDupNew"), value: "new", kind: "secondary" }],
      });
      if (ans === "fill") { startCard({ rowIndex0: best.rowIndex0 }); return; }
      if (ans !== "new") { /** @type {HTMLElement | null} */ (overlay.querySelector("#enTargetInput"))?.focus(); return; }
    }
    startCard({ newRow: true });
  }

  function pinnedFields() {
    const out = {};
    ui.pinned.forEach((c) => { if (ui.fields[c] != null && ui.fields[c] !== "") out[c] = ui.fields[c]; });
    return out;
  }

  function startCard(to) {
    if (stale()) return;
    const item = pickingItem();
    if (item) {
      if (ui.queue.items.some((x) => x !== item && x.choice === to.rowIndex0)) { toast(t("entryQTaken"), "warning"); return; }
      setChoice(item, to.rowIndex0);
      item.options = [...new Set([...(item.options || []), to.rowIndex0])];
      item.resolve = undefined; item.cycle = undefined;
      ui.rebind = null; ui.query = ""; ui.step = "queue";
      render(); persistNow();
      return;
    }
    const where = to.newRow ? to : aimAt(to.rowIndex0);
    // ponowny wybór wiersza dla zgubionej kartki albo wiersz, który ma już zaczętą kartkę — wracają wpisane pola
    const d = ui.rebind || (to.newRow ? null : ui.drafts.find((x) => !x.lost && !x.target.newRow && x.target.rowIndex0 === to.rowIndex0));
    if (d) { resumeDraft(d, where); return; }
    const keep = pinnedFields();
    ui.target = where;
    ui.fields = { ...keep };
    if (to.newRow && C.trimQuery(ui.query) && !ui.queryMode) ui.fields[ui.keyCol] = C.trimQuery(ui.query);
    ui.overwrite = new Set();
    ui.notes = {};
    ui.overwriteNotes = new Set();
    ui.smart = newSmart();
    ui.smartLast = null;
    ui.from = "";
    ui.step = 2;
    render();
    persistNow();
  }

  // ── Krok 2: pola ──
  const fromHtml = () => (ui.from ? `<p class="en-warn" id="enFrom" role="status">${esc(t("entryFrom", { key: ui.from }))}</p>` : "");
  function renderFields(stage, bar) {
    if (smartActive()) { renderSmart(stage, bar); return; }
    const row = ui.target.newRow ? null : swbEntry.rowAt(ui.target.rowIndex0);
    const head = ui.target.newRow ? t("entryNewRow") : t("entryTargetExisting", { n: excelRow(ui.target.rowIndex0), key: keyText(row) });
    const cardCols = ui.fieldOrder.filter((c) => ui.selected.has(c));
    const fieldsHtml = cardCols.map((col) => {
      const formula = isFormulaCol(col);
      const now = row ? String(getDisplayValue(row, col) ?? "") : "";
      const val = formula ? now : (ui.fields[col] ?? "");
      const pinned = ui.pinned.has(col);
      const curNote = row && typeof swbNoteOf === "function" ? swbNoteOf(currentSheetName, XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + col })) : null;
      const noteVal = ui.notes[col] ?? (curNote ? curNote.text : "");
      const noteOpen = ui.notes[col] != null && ui.notes[col] !== "";
      const noteBtnLabel = curNote ? t("entryNoteEdit", { name: headers()[col] }) : t("entryNoteAdd", { name: headers()[col] });
      const noteHtml = `<button class="btn btn-xs ghost en-note-btn${curNote ? " has-note" : ""}" type="button" aria-expanded="${noteOpen}" aria-controls="enN${col}" aria-label="${esc(noteBtnLabel)}">${ICON_NOTE}<span>${esc(t("entryNote"))}</span></button>`;
      const noteArea = `<textarea class="en-input en-note" id="enN${col}" rows="2" ${noteOpen ? "" : "hidden"} ${curNote && curNote.threaded ? "readonly" : ""}
          aria-label="${esc(noteBtnLabel)}" placeholder="${esc(t("entryNotePlaceholder"))}">${esc(noteVal)}</textarea>`;
      return `<div class="tr-field en-field${formula ? " is-formula" : ""}" data-en-col="${col}">
        <div class="en-field-head">
          <label class="tr-field-label" for="enF${col}">${esc(headers()[col])}</label>
          <span class="en-field-tools">${noteHtml}
          ${formula ? `<span class="en-tag">${esc(t("entryFormulaField"))}</span>` : `<button class="btn btn-xs ghost en-pin" type="button" aria-pressed="${pinned}" data-hint="${esc(pinned ? t("entryUnpin") : t("entryPin"))}">${ICON_PIN}<span>${esc(t(pinned ? "entryPinOn" : "entryPinOff"))}</span></button>`}</span>
        </div>
        <input class="en-input" id="enF${col}" type="text" autocomplete="off" spellcheck="false" enterkeyhint="next"
          ${formula ? "readonly tabindex=\"-1\"" : ""} value="${esc(val)}" placeholder="${esc(!formula && now ? now : "")}"${!formula && now ? ' data-en-now=""' : ""}
          aria-describedby="enP${col}">
        <div class="en-preview" id="enP${col}" aria-live="polite"></div>
        ${noteArea}
      </div>`;
    }).join("");
    const walking = !!(ui.queue && ui.queue.mode === "walk");
    const fixing = !!(ui.queue && ui.queue.mode === "fix");
    const targetTools = fixing ? `<button class="btn btn-xs ghost" id="enQFixBack" type="button">${esc(t("entryQBack"))}</button>`
      : walking
      ? `<span class="en-field-tools"><button class="btn btn-xs ghost" id="enQBack" type="button">${esc(t("entryQBackBulk"))}</button>
         <button class="btn btn-xs ghost" id="enQSkip" type="button">${esc(t("entryQSkip"))}</button></span>`
      : `<button class="btn btn-xs ghost" id="enChangeTarget" type="button">${esc(t("entryChangeTarget"))}</button>`;
    const smartBack = fixing ? "" : !ui.target.newRow && ui.smart && ui.smart.off && smartSrc()
      ? `<button class="btn btn-xs ghost en-smart-toggle" id="enSmartOn" type="button">${esc(t("entrySmartBack", { close: smartName("close"), issue: smartName("issue") }))}</button>` : "";
    stage.innerHTML = `<div class="tr-card en-card">
      ${walking ? queueProgressHtml() : ""}
      <div class="en-target-line"><span class="en-target-name">${esc(head)}</span>${targetTools}</div>
      ${fromHtml()}${smartBack}${fieldsHtml}</div>`;
    stage.querySelector("#enSmartOn")?.addEventListener("click", () => { ui.smart.off = false; persistSoon(); render(); });
    stage.querySelector("#enQFixBack")?.addEventListener("click", endQueueFix);
    bar.innerHTML = `<span class="en-keys">${esc(t("entryKeysHint"))}</span>
      <button class="btn" id="enReviewBtn" type="button">${esc(ui.options.confirmStep ? t("entryReview") : (walking ? t("entryQCommitNext") : t("entryCommit")))}</button>`;
    stage.querySelector("#enChangeTarget")?.addEventListener("click", changeTarget);
    if (walking) wireQueueWalk(stage);
    bar.querySelector("#enReviewBtn").addEventListener("click", toReview);
    stage.querySelectorAll(".en-field").forEach((f) => {
      const col = Number(f.dataset.enCol);
      const btn = f.querySelector(".en-note-btn");
      const area = f.querySelector(".en-note");
      if (!btn || !area) return;
      btn.addEventListener("click", () => {
        const open = area.hidden;
        area.hidden = !open;
        btn.setAttribute("aria-expanded", String(open));
        if (open) area.focus();
      });
      area.addEventListener("input", () => { ui.notes[col] = area.value; persistSoon(); });
      // Enter w notatce = nowa linia; Ctrl/⌘+Enter idzie do podglądu (obsługa globalna)
    });
    const inputs = [...stage.querySelectorAll(".en-field:not(.is-formula) input")];
    inputs.forEach((input, i) => {
      const col = Number(input.closest("[data-en-col]").dataset.enCol);
      // Lista podpowiedzi tylko dla pola z fokusem: inaczej otwarta lista z pliku zasłaniała
      // sąsiednie pola (tap w pinezkę wybierał pozycję listy), a każda lista kręciła własną pętlę rAF.
      let sug = null;
      input.addEventListener("focus", () => {
        if (sug || !(ui.options.suggestions || fieldDv(col))) return;
        sug = attachSuggest(input, col, () => focusField(inputs, i + 1));
      });
      input.addEventListener("blur", () => setTimeout(() => {
        if (!sug || document.activeElement === input || (sug.isInteracting && sug.isInteracting())) return;
        const k = suggests.indexOf(sug);
        if (k >= 0) suggests.splice(k, 1);
        try { sug.destroy(); } catch { /* już zamknięta */ }
        sug = null;
      }, 0));
      input.addEventListener("input", () => { ui.fields[col] = input.value; hint(col); persistSoon(); });
      input.addEventListener("keydown", (e) => {
        if (e.key !== "Enter" || e.ctrlKey || e.metaKey) return;
        e.preventDefault();
        if (e.shiftKey) focusField(inputs, i - 1);
        else if (i === inputs.length - 1) toReview();
        else focusField(inputs, i + 1);
      });
      input.closest("[data-en-col]").querySelector(".en-pin")?.addEventListener("click", (e) => {
        const b = e.currentTarget;
        if (ui.pinned.has(col)) ui.pinned.delete(col); else ui.pinned.add(col);
        const on = ui.pinned.has(col);
        b.setAttribute("aria-pressed", String(on));
        b.dataset.hint = on ? t("entryUnpin") : t("entryPin");
        b.querySelector("span").textContent = t(on ? "entryPinOn" : "entryPinOff");
        persistNow();
      });
      hint(col);
    });
    const firstEmpty = inputs.find((x) => !x.value) || inputs[0];
    if (firstEmpty) firstEmpty.focus();
  }

  // ── Karta smart jednego wiersza ──
  function renderSmart(stage, bar) {
    const src = smartSrc();
    const row = swbEntry.rowAt(ui.target.rowIndex0);
    const s = ui.smart;
    if (s.date === null) { s.date = smartDefaultDate(); s.day = C.todayText(); s.carried = ui.keepDate; }
    const now = swbEntry.smartPlan(row.rowIndex0, "close", smartOpts(s, null));
    if (!s.action) s.action = now.state && now.state.open.length ? "close" : "issue";
    const walking = !!(ui.queue && ui.queue.mode === "walk");
    const head = t("entryTargetExisting", { n: excelRow(row.rowIndex0), key: keyText(row) });
    const targetTools = walking
      ? `<span class="en-field-tools"><button class="btn btn-xs ghost" id="enQBack" type="button">${esc(t("entryQBackBulk"))}</button>
         <button class="btn btn-xs ghost" id="enQSkip" type="button">${esc(t("entryQSkip"))}</button></span>`
      : `<button class="btn btn-xs ghost" id="enChangeTarget" type="button">${esc(t("entryChangeTarget"))}</button>`;
    const dataPos = dataPositions(src);
    const dateLabel = src.labels[src.roles.indexOf(s.action === "close" ? "end" : "start")];
    const dataHtml = s.action !== "issue" ? "" : dataPos.map((p, i) => `<div class="tr-field en-field">
        <label class="tr-field-label" for="enSD${i}">${esc(src.labels[p])}</label>
        <input class="en-input" id="enSD${i}" data-en-smart-data="${i}" data-col="${src.first + p}" type="text" autocomplete="off" spellcheck="false" enterkeyhint="next" value="${esc(s.data[i] ?? "")}">
        <div class="en-preview"></div></div>`).join("");
    stage.innerHTML = `<div class="tr-card en-card" id="enSmart">
      ${walking ? queueProgressHtml() : ""}
      <div class="en-target-line"><span class="en-target-name">${esc(head)}</span>${targetTools}</div>
      ${fromHtml()}<p class="en-smart-state" id="enSmartState">${esc(`${itemWord()} ${keyText(row)} · ${cycleStateText(row, now)}`)}</p>
      <div class="en-seg" role="group" aria-label="${esc(t("entrySmartAction"))}">
        ${["close", "issue"].map((a) => `<button class="en-seg-btn" type="button" data-en-action="${a}" aria-pressed="${s.action === a}">${esc(smartName(a))}</button>`).join("")}
      </div>
      ${dataHtml}
      ${dateFieldHtml(s, t("entrySmartDate", { col: dateLabel }), "enSmartDate", 'enterkeyhint="go"')}
      <p class="en-warn" id="enSmartMsg" role="status" hidden></p>
      <button class="btn btn-xs ghost en-smart-toggle" id="enSmartOff" type="button">${esc(t("entrySmartAllFields"))}</button>
    </div>`;
    bar.innerHTML = `<span class="en-keys">${esc(t("entryKeysHint"))}</span>
      <button class="btn" id="enReviewBtn" type="button">${esc(walking && !ui.options.confirmStep ? t("entryQCommitNext") : (ui.options.confirmStep ? t("entryReview") : t("entryCommit")))}</button>`;
    stage.querySelector("#enChangeTarget")?.addEventListener("click", changeTarget);
    if (walking) wireQueueWalk(stage);
    bar.querySelector("#enReviewBtn").addEventListener("click", toReview);
    stage.querySelectorAll("[data-en-action]").forEach((b) => b.addEventListener("click", () => {
      s.action = b.dataset.enAction; persistSoon(); render(); /** @type {HTMLElement | null} */ (overlay.querySelector(`[data-en-action="${s.action}"]`))?.focus();
    }));
    stage.querySelector("#enSmartOff").addEventListener("click", () => { s.off = true; persistSoon(); render(); });
    const inputs = [...stage.querySelectorAll("[data-en-smart-data], #enSmartDate")];
    inputs.forEach((input, i) => {
      const isDate = input.id === "enSmartDate";
      const k = isDate ? -1 : Number(input.dataset.enSmartData);
      const set = (v) => { if (isDate) { setSmartDate(s, v); drawDateNote(s); } else { s.data[k] = v; dataNotes(); } persistSoon(); smartNotes(); const m = stage.querySelector("#enSmartMsg"); if (m) m.hidden = true; };
      const dataNotes = () => drawNotes(input.nextElementSibling, input, dataFieldNotes(k, Number(input.dataset.col), input.value, ui.target.rowIndex0));
      if (!isDate) {
        dataNotes();
        let sug = null;
        input.addEventListener("focus", () => {
          if (sug || !(ui.options.suggestions || fieldDv(Number(input.dataset.col)))) return;
          sug = attachSuggest(input, Number(input.dataset.col), () => focusField(inputs, i + 1), set);
        });
        input.addEventListener("blur", () => setTimeout(() => {
          if (!sug || document.activeElement === input || (sug.isInteracting && sug.isInteracting())) return;
          const j = suggests.indexOf(sug);
          if (j >= 0) suggests.splice(j, 1);
          try { sug.destroy(); } catch { /* już zamknięta */ }
          sug = null;
        }, 0));
      }
      input.addEventListener("input", () => set(input.value));
      input.addEventListener("keydown", (e) => {
        if (e.key !== "Enter" || e.ctrlKey || e.metaKey) return;
        e.preventDefault();
        if (e.shiftKey) focusField(inputs, i - 1);
        else if (i === inputs.length - 1) toReview();
        else focusField(inputs, i + 1);
      });
    });
    wireDateField(s, stage.querySelector("#enSmartDate"));
    smartNotes();
    // Zdaj: data już jest (dziś) — fokus na przycisku, bez klawiatury na telefonie; Wydaj: pierwsze pole danych
    const first = s.action === "issue" ? inputs[0] : (s.date ? bar.querySelector("#enReviewBtn") : stage.querySelector("#enSmartDate"));
    first?.focus();
  }

  // uwagi do daty pod polem Zdaj/Wydaj — w kolumnie cyklu, do którego trafi (nieznany: pierwszy cykl)
  function smartNotes() {
    const s = ui.smart, at = ui.target.rowIndex0, src = smartSrc();
    const p = swbEntry.smartPlan(at, s.action, smartOpts(s, null));
    const role = s.action === "close" ? "end" : "start";
    const writes = p.status === "ok" ? p.writes : { [src.first + src.roles.indexOf(role)]: s.date };
    const notes = [...dateNotes(writes, at)].filter(([c]) => dateRole(c)).flatMap(([, n]) => n).filter((n) => p.status === "ok" || n.kind !== "order");
    drawNotes(overlay.querySelector("#enSmartNotes"), overlay.querySelector("#enSmartDate"), notes);
  }

  function smartMsg(text) {
    const m = overlay.querySelector("#enSmartMsg");
    if (m) { m.textContent = text; /** @type {HTMLElement} */ (m).hidden = !text; }
    live(text);
  }

  // Okno przy nietypowym wierszu (decyzja Mateusza 3): stan + wybór, nigdy automat.
  async function smartAsk(p, row) {
    const key = keyText(row);
    const state = cycleStateText(row, p);
    const cancel = { label: t("entryCancel"), value: null, kind: "secondary" };
    if (p.status === "open-prev") {
      const issue = smartName("issue");
      return appDialog({
        title: t("entrySmartPrevTitle"), message: t("entrySmartPrevMsg", { key, state }),
        actions: [
          { label: t("entrySmartCloseIssue", { date: smartDateText(ui.smart.date) || "—", issue: issue.toLocaleLowerCase(currentLang === "en" ? "en" : "pl") }), value: "close-issue", kind: "primary" },
          { label: t("entrySmartIssueAnyway", { issue }), value: "issue-anyway", kind: "secondary" },
          { label: t("entrySmartNoteOnly"), value: "note", kind: "secondary" }, cancel],
      });
    }
    return appDialog({
      title: t("entrySmartCheckTitle"), message: t("entrySmartCheckMsg", { key, state }),
      actions: [{ label: t("entrySmartNoteOnly"), value: "note", kind: "primary" }, { label: t("entrySmartAllFields"), value: "fields", kind: "secondary" }, cancel],
    });
  }

  async function smartToReview() {
    const s = ui.smart;
    const row = swbEntry.rowAt(ui.target.rowIndex0);
    if (!row) return;
    s.resolve = null; // pytamy przy każdym podejściu — stan wiersza mógł się zmienić
    let p = swbEntry.smartPlan(row.rowIndex0, s.action, smartOpts(s));
    if (p.status === "open-prev" || p.status === "check") {
      const ans = await smartAsk(p, row);
      if (!ans) { /** @type {HTMLElement | null} */ (overlay.querySelector("#enReviewBtn"))?.focus(); return; }
      if (ans === "fields") { s.off = true; render(); return; }
      if (ans === "note") {
        const text = await appDialog({
          title: t("entrySmartNoteTitle"), message: t("entrySmartNoteMsg", { col: headers()[ui.keyCol], key: keyText(row) }),
          input: { label: t("entrySmartNoteLabel"), value: s.note || "" },
          actions: [{ label: t("entrySmartNoteSave"), value: true, kind: "primary" }, { label: t("entryCancel"), value: null, kind: "secondary" }],
        });
        if (!text || !String(text).trim()) { /** @type {HTMLElement | null} */ (overlay.querySelector("#enReviewBtn"))?.focus(); return; }
        s.note = String(text).trim();
        const n = smartNote(row.rowIndex0, s.note);
        ui.fields = {}; ui.notes = n.notes; ui.overwriteNotes = new Set(n.overwriteNotes); ui.overwrite = new Set();
        ui.smartLast = { action: s.action, note: true };
        reviewNow();
        return;
      }
      s.resolve = ans;
      p = swbEntry.smartPlan(row.rowIndex0, s.action, smartOpts(s));
    }
    if (p.status !== "ok") {
      const key = keyText(row);
      smartMsg(p.status === "not-out" ? t("entrySmartNotOut", { key, close: smartName("close") })
        : p.status === "full" ? t("entrySmartFullMsg", { key }) : p.status === "need-date" ? t("entrySmartNeedDate") : t("entrySmartCheckMsg", { key, state: cycleStateText(row, p) }));
      return;
    }
    ui.fields = { ...p.writes }; ui.notes = {}; ui.overwrite = new Set(); ui.overwriteNotes = new Set();
    ui.smartLast = { action: s.action, opts: smartOpts(s), writes: p.writes, cycle: p.cycle, closeCycle: p.closeCycle || null, note: false };
    reviewNow();
  }

  const focusField = (inputs, i) => { if (inputs[i]) { inputs[i].focus(); inputs[i].select?.(); } };

  function fieldDv(col) {
    const ref = ui.target && !ui.target.newRow ? ui.target.rowIndex0 : (swbEntry.lastDataRow() || {}).rowIndex0;
    if (!Number.isFinite(ref)) return null;
    try { return getCellDataValidation(currentSheetName, ref, currentStartCol + col); } catch { return null; }
  }

  function attachSuggest(input, col, next, onValue) {
    if (typeof createCellSuggestions !== "function") return null;
    const dv = fieldDv(col);
    const values = dv && dv.values.length ? dv.values : (ui.options.suggestions && typeof buildColumnSuggestions === "function" ? buildColumnSuggestions(col) : []);
    if (!values.length) return null;
    const api = createCellSuggestions(input, values, (v) => {
      input.value = v;
      if (onValue) onValue(v); else { ui.fields[col] = v; hint(col); }
      persistSoon(); next();
    },
      dv && dv.values.length ? {} : { variant: "soft", minChars: 1 });
    suggests.push(api);
    return api;
  }

  // podpowiedzi (lista z Excela albo wartości z kolumny) od fokusu do wyjścia z pola
  function wireSuggest(input, col, next, onValue) {
    let sug = null;
    input.addEventListener("focus", () => {
      if (sug || !(ui.options.suggestions || fieldDv(col))) return;
      sug = attachSuggest(input, col, next, onValue);
    });
    input.addEventListener("blur", () => setTimeout(() => {
      if (!sug || document.activeElement === input || (sug.isInteracting && sug.isInteracting())) return;
      const j = suggests.indexOf(sug);
      if (j >= 0) suggests.splice(j, 1);
      try { sug.destroy(); } catch { /* już zamknięta */ }
      sug = null;
    }, 0));
  }

  // Liczba w kolumnie liczb: ostrzeżenie, nie blokada — pod polem i w podglądzie (daty: dateNotes).
  // Kolumna w formacie daty, w której siedzą już pomyłki typu 5.01.1900, to nadal kolumna dat.
  const numberWarn = (col, parsedType, refIdx) => ui.options.typeHints && parsedType !== "formula" && parsedType !== "number" && profile(col).type === "number" && !isDateCell(col, refIdx);

  // ── Daty: pomyłki łatwe do przeoczenia ──
  // „5.12” to dla Excela liczba, więc kolumna dat pokazałaby 5.01.1900. W komórce na daty dopisujemy bieżący rok
  // i pokazujemy pełną datę; resztę ostrzegamy wszędzie tak samo (karta, Zdaj/Wydaj, kolejka, podgląd), bez blokady.
  const cycleSrc = () => (swbEntry.ready() ? swbEntry.cycleSource(cfg().roles) : null);
  function dateRole(col) {
    const s = cycleSrc(), p = s ? col - s.first : -1;
    const role = s && p >= 0 && p < s.count * s.span ? s.roles[p % s.span] : "";
    return role === "start" || role === "end" ? role : null;
  }
  const lastRef = () => (swbEntry.lastDataRow() || {}).rowIndex0 ?? currentHeaderRow;
  // data Zdaj/Wydaj tak, jak się zapisze (z rokiem)
  function smartDateText(v, year = ui.year) {
    const s = cycleSrc(), raw = String(v ?? "").trim();
    const d = s ? fullDate(s.first + s.roles.indexOf("end"), raw, lastRef(), year) : null;
    return d ? C.todayText(d) : raw;
  }
  // czy wpis tego typu nie pasuje do kolumny dat (kolumna bez dat, ale w formacie daty: tylko liczba)
  function notDate(col, type, refIdx) {
    if (type === "date" || type === "formula") return false;
    const byData = profile(col).type === "date" || !!dateRole(col);
    if (type !== "number") return ui.options.typeHints && byData;
    const code = typeof cfmtNumFmtAt === "function" ? cfmtNumFmtAt(refIdx, col) : "";
    return byData || (fcIsDateFormat(code) && !swbFillIsTimeFmt(code));
  }
  // Komórka na daty: ma format daty albo jest bez formatu w kolumnie dat. Format liczbowy, tekstowy i godzinowy zostaje w spokoju.
  function isDateCell(col, refIdx) {
    const code = typeof cfmtNumFmtAt === "function" ? cfmtNumFmtAt(refIdx, col) || "General" : "General";
    if (code !== "General") return fcIsDateFormat(code) && !swbFillIsTimeFmt(code);
    return profile(col).type === "date" || !!dateRole(col);
  }
  // Data bez roku („5.12”, „5 gru”) → data z rokiem kartki; null = to nie jest dzień i miesiąc
  function fullDate(col, raw, refIdx, year = ui.year) {
    const m = /^(\d{1,2})[.,/-](\d{1,2})\.?$/.exec(raw);
    if (!m && !/^\d{1,2}[\s.-]*\p{L}+\.?$/u.test(raw)) return null;
    if (!isDateCell(col, refIdx)) return null;
    const p = parseCellInput(m ? `${m[1]}.${m[2]}.${year}` : raw, refIdx, col);
    if (!p || p.type !== "date" || !(p.value instanceof Date)) return null;
    return m || p.value.getFullYear() === year ? p.value : new Date(year, p.value.getMonth(), p.value.getDate()); // „5 gru” czyta się z dzisiejszym rokiem
  }
  // Pola tak, jak pójdą do arkusza: daty bez roku dostają rok (w polu zostaje to, co wpisano)
  function withYears(fields, rowIndex0, year = ui.year) {
    const refIdx = Number.isInteger(rowIndex0) ? rowIndex0 : lastRef();
    return Object.fromEntries(Object.entries(fields || {}).map(([c, v]) => {
      const d = fullDate(Number(c), String(v ?? "").trim(), refIdx, year);
      return [c, d ? C.todayText(d) : v];
    }));
  }
  // Nowy rok: to, co wpisano bez roku w starym, dostaje na stałe tamten rok, więc zapis daje to, co pokazał podgląd,
  // a szkic z grudnia nie przeskakuje w styczniu o rok. Zapis i rysowanie idą przez sync(), pisanie w polu niżej.
  function freezeYears() {
    const from = ui.year, now = new Date().getFullYear();
    if (from === now) return false;
    const src = smartSrc(), pos = src ? dataPositions(src) : [];
    const dataCol = (/** @type {string} */ k) => (src && pos[k] !== undefined ? src.first + pos[k] : -1);
    const fix = (obj, /** @type {(k: string) => number} */ colOf = Number, row = null) => Object.keys(obj || {}).forEach((k) => {
      const c = colOf(k), d = c >= 0 ? fullDate(c, String(obj[k] ?? "").trim(), Number.isInteger(row) ? row : lastRef(), from) : null;
      if (d) obj[k] = C.todayText(d);
    });
    const fixSmart = (s) => {
      if (!s) return;
      ["date", "carried"].forEach((k) => { if (filledVal(s[k])) s[k] = smartDateText(s[k], from); });
      fix(s.data, dataCol);
    };
    const fixCard = (d, row) => { fix(d.fields, Number, row); fixSmart(d.smart); };
    const untouched = ui.cardStart && ui.cardStart === JSON.stringify(cardNow());
    const at = ui.target ? ui.target.rowIndex0 : null;
    if (filledVal(ui.keepDate)) ui.keepDate = smartDateText(ui.keepDate, from);
    fixCard(ui, at);
    if (ui.smartLast && !ui.smartLast.note) { fix(ui.smartLast.writes, Number, at); fixSmart(ui.smartLast.opts); }
    ui.drafts.forEach((d) => fixCard(d, d.lost ? null : d.target.rowIndex0));
    [ui.queue, ui.queueDraft].forEach((q) => {
      if (!q) return;
      fix(q.common); fix(q.walkCommon); fixSmart(q.smart);
      q.items.forEach((it) => {
        fix(it.vals, (k) => (k[0] === "f" ? Number(k.slice(1)) : dataCol(k.slice(1))), it.choice);
        if (it.card) fixCard(it.card, it.choice);
      });
    });
    Object.entries(ui.queueMeta || {}).forEach(([r, m]) => fix(m.writes, Number, Number(r)));
    ui.year = now;
    if (untouched) ui.cardStart = JSON.stringify(cardNow());
    return true;
  }
  // Zdania i wydania są z ostatnich dni, więc tam „daleko” to już ponad miesiąc; terminy w innych kolumnach: pół roku.
  const FAR_DAYS = 183, FAR_DAYS_CYCLE = 31;
  function farNote(col, d) {
    if ((d.getTime() - Date.now()) / 864e5 <= (dateRole(col) ? FAR_DAYS_CYCLE : FAR_DAYS)) return null;
    const back = new Date(d.getFullYear() - 1, d.getMonth(), d.getDate());
    return { kind: "future", text: t("entryWarnFuture"), fix: back.getMonth() === d.getMonth() ? C.todayText(back) : null };
  }
  // „Zapisze się jako” z rokiem, także gdy format komórki roku nie pokazuje
  const withYear = (text, d) => (text.includes(String(d.getFullYear())) ? text : C.todayText(d));
  function dateFix(col, raw, refIdx) {
    const m = /^(\d{1,2})[.,](\d{1,2})$/.exec(raw);
    const full = m ? `${m[1]}.${m[2]}.${ui.year}` : null;
    const p = full ? parseCellInput(full, refIdx, col) : null;
    return p && p.type === "date" ? full : null;
  }
  // „Zwykłe” lata: te z kolumny (bez skrajnych 5%, bo tam siedzą stare pomyłki) i bieżący, z małym zapasem
  function yearRange(col) {
    const role = dateRole(col), id = role ? "years" : `years${col}`;
    if (!ui.profiles.has(id)) {
      const cols = role ? headers().map((_, c) => c).filter((c) => dateRole(c)) : [col];
      const count = new Map();
      let n = 0;
      swbEntry.candidates().forEach((r) => cols.forEach((c) => {
        const v = r.values[c];
        if (v instanceof Date) { const y = v.getFullYear(); count.set(y, (count.get(y) || 0) + 1); n++; }
      }));
      const years = [...count.keys()].sort((a, b) => a - b);
      const at = (share) => { let k = 0; return years.find((y) => (k += count.get(y)) > n * share) ?? years[years.length - 1]; };
      const now = new Date().getFullYear();
      ui.profiles.set(id, [Math.min(now, at(0.05) ?? now) - 2, Math.max(now, at(0.95) ?? now) + 1]);
    }
    return ui.profiles.get(id);
  }
  // Uwagi do dat wpisywanych w jeden wiersz (null = nowy): kolumna → [{ kind, text, fix }]
  function dateNotes(fields, rowIndex0) {
    const out = new Map(), typed = new Map();
    const row = Number.isInteger(rowIndex0) ? swbEntry.rowAt(rowIndex0) : null;
    const refIdx = row ? rowIndex0 : lastRef();
    const add = (col, note) => out.set(col, [...(out.get(col) || []), note]);
    Object.keys(fields || {}).map(Number).forEach((col) => {
      const raw = String(fields[col] ?? "").trim();
      const full = raw ? fullDate(col, raw, refIdx) : null;
      if (full) {
        typed.set(col, full);
        add(col, { kind: "full", text: t("entryWillSave", { v: C.todayText(full) }), fix: null, year: String(full.getFullYear()) });
        const far = farNote(col, full);
        if (far) add(col, far);
        return;
      }
      const p = raw ? parseCellInput(raw, refIdx, col) : null;
      if (!p) return;
      typed.set(col, p.value);
      // plik z datami od 1904: sama liczba („5.12”) wraca jako data z 1904 r., a pomyłka jest ta sama
      const type = p.type === "date" && /^\d+([.,]\d+)?$/.test(raw) ? "number" : p.type;
      if (notDate(col, type, refIdx)) add(col, { kind: "type", text: t("entryTypeWarnDate"), fix: dateFix(col, raw, refIdx) });
      else if (p.value instanceof Date) {
        const y = p.value.getFullYear(), [lo, hi] = yearRange(col);
        if (y < lo || y > hi) add(col, { kind: "year", text: t("entryWarnYear", { y }), fix: null });
      }
    });
    const src = row && typed.size ? cycleSrc() : null;
    if (src) C.cyclesOfRow(row.values, src).forEach((c) => {
      if (!typed.has(c.end.col) && !typed.has(c.start.col)) return;
      const from = typed.has(c.start.col) ? typed.get(c.start.col) : c.start.v;
      const to = typed.has(c.end.col) ? typed.get(c.end.col) : c.end.v;
      if (from instanceof Date && to instanceof Date && to < from) {
        add(typed.has(c.end.col) ? c.end.col : c.start.col, { kind: "order", text: t("entryWarnOrder", { from: C.todayText(from), to: C.todayText(to), start: src.labels[src.roles.indexOf("start")], end: src.labels[src.roles.indexOf("end")] }), fix: null });
      }
    });
    return out;
  }
  const fixBtn = (v, attrs = "") => `<button class="btn btn-xs ghost en-date-fix" type="button" ${attrs} data-v="${esc(v)}">${esc(t("entryTypoFix", { v }))}</button>`;
  // opcja „ostrzegaj, gdy data nie wygląda na datę” wycisza to pod polem; podgląd przed zapisem ostrzega zawsze
  const notesHtml = (notes) => (notes || []).filter((n) => n.kind !== "type" || ui.options.typeHints).map((n) => `<span class="${n.kind === "full" ? "en-will" : "en-warn"}">${esc(n.text)}${n.fix ? ` ${fixBtn(n.fix)}` : ""}</span>`).join(" ");
  // w podglądzie pełna data stoi już przy zmianie; osobno tylko, gdy format komórki nie pokazuje roku
  const reviewNotes = (notes, after) => (notes || []).filter((n) => n.kind !== "full" || !after.includes(n.year));
  // Osoba, miejsce itd. przy Wydaj: ta sama podpowiedź literówki co na zwykłej karcie, ze słownikiem ze wszystkich
  // cykli naraz (kto brał dotąd tylko w cyklu 1, jest znany także w cyklu 3).
  const dataPositions = (src) => src.roles.map((r, p) => (r === "data" ? p : -1)).filter((p) => p >= 0);
  function dataFieldNotes(k, col, raw, rowIndex0) {
    const notes = dateNotes({ [col]: raw }, rowIndex0).get(col) || [];
    const src = ui.options.typoHints && filledVal(raw) ? smartSrc() : null;
    if (!src) return notes;
    const id = `data${k}`;
    if (!ui.profiles.has(id)) {
      const p = dataPositions(src)[k];
      ui.profiles.set(id, C.profileColumn(Array.from({ length: src.count }, (_, n) => columnValues(src.first + n * src.span + p)).flat()));
    }
    const { dictionary, known } = ui.profiles.get(id);
    const v = dictionary ? C.typoSuggest(String(raw).trim(), known) : null;
    return v ? [...notes, { kind: "typo", text: t("entryTypo", { v }), fix: v }] : notes;
  }
  // Uwagi pod polem (kolejka, Zdaj/Wydaj); „Popraw” wpisuje pełną datę i wraca do pola
  function drawNotes(box, input, notes) {
    if (!box) return;
    box.innerHTML = notesHtml(notes);
    box.querySelectorAll(".en-date-fix").forEach((b) => b.addEventListener("click", () => {
      input.value = /** @type {HTMLElement} */ (b).dataset.v;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.focus();
    }));
  }

  // Podpowiedź pod polem: jak się zapisze, ostrzeżenie o typie, literówka, nadpisanie.
  function hint(col) {
    const box = overlay.querySelector(`[data-en-col="${col}"] .en-preview`);
    if (!box) return;
    const raw = String(ui.fields[col] ?? "").trim();
    if (!raw) { box.innerHTML = ""; return; }
    const row = ui.target && !ui.target.newRow ? swbEntry.rowAt(ui.target.rowIndex0) : null;
    const refIdx = row ? row.rowIndex0 : ((swbEntry.lastDataRow() || {}).rowIndex0 ?? currentHeaderRow);
    const full = fullDate(col, raw, refIdx);
    const parsed = parseCellInput(full ? C.todayText(full) : raw, refIdx, col);
    const parts = [];
    if ((ui.options.typeHints || full) && parsed && parsed.type !== "formula") {
      const will = swbEntry.previewText(parsed, refIdx, col, raw);
      parts.push(`<span class="en-will">${esc(t("entryWillSave", { v: full ? withYear(will, full) : will }))}</span>`);
      if (numberWarn(col, parsed.type, refIdx)) parts.push(`<span class="en-warn">${esc(t("entryTypeWarnNumber"))}</span>`);
    }
    const notes = (dateNotes(ui.fields, row ? row.rowIndex0 : null).get(col) || []).filter((n) => n.kind !== "full");
    if (notes.length) parts.push(notesHtml(notes));
    if (ui.options.typoHints) {
      const p = profile(col);
      const sug = p.dictionary ? C.typoSuggest(raw, p.known) : null;
      if (sug) parts.push(`<span class="en-warn">${esc(t("entryTypo", { v: sug }))} <button class="btn btn-xs ghost en-typo-fix" type="button" data-v="${esc(sug)}">${esc(t("entryTypoFix", { v: sug }))}</button></span>`);
    }
    if (row) {
      const now = String(getDisplayValue(row, col) ?? "");
      if (now && now !== (parsed && parsed.value != null ? toDisplay(parsed.value) : raw)) parts.push(`<span class="en-over">${esc(t("entryOverwriteMark", { v: now }))}</span>`);
    }
    box.innerHTML = parts.join(" ");
    box.querySelectorAll(".en-typo-fix, .en-date-fix").forEach((b) => b.addEventListener("click", (e) => {
      const v = /** @type {HTMLElement} */ (e.currentTarget).dataset.v;
      const input = overlay.querySelector(`#enF${col}`);
      ui.fields[col] = v;
      if (input) { /** @type {HTMLInputElement} */ (input).value = v; /** @type {HTMLElement} */ (input).focus(); }
      hint(col); persistSoon();
    }));
  }

  function planInput() {
    return { target: ui.target, fields: withYears(ui.fields, ui.target.rowIndex0), overwrite: [...ui.overwrite], notes: { ...ui.notes }, overwriteNotes: [...ui.overwriteNotes] };
  }

  function toReview() {
    if (!targetsOk()) return;
    if (smartActive()) { smartToReview(); return; }
    ui.smartLast = null;
    reviewNow();
  }
  function reviewNow() {
    // zgoda na nadpisanie dotyczyła wartości z poprzedniego podglądu — inna wartość = pytamy od nowa
    const agreed = new Map(((ui.lastPlan && ui.lastPlan.changes) || []).map((c) => [`${c.kind}${c.col}`, c.raw]));
    swbEntry.plan(planInput()).changes.forEach((c) => { if (agreed.get(`${c.kind}${c.col}`) !== c.raw) (c.kind === "note" ? ui.overwriteNotes : ui.overwrite).delete(c.col); });
    ui.lastPlan = swbEntry.plan(planInput());
    const notes = dateNotes(ui.fields, ui.target.rowIndex0);
    const needsLook = ui.lastPlan.changes.some((c) => c.overwrite || (c.kind === "value" && (notes.get(c.col) || []).some((n) => n.kind !== "full"))) || unseenNote(smartWrites() ? ui.smart : null) || !ui.lastPlan.ok || !ui.lastPlan.changes.length;
    if (!ui.options.confirmStep && !needsLook) { doCommit(); return; }
    ui.step = 3;
    render();
  }

  // ── Krok 3: podgląd ──
  const ERR = { formula: "entryErrFormula", "dv-stop": "entryErrDvStop", "overwrite-not-allowed": "entryErrOverwrite", "not-real-col": "entryErrNotReal",
    "note-threaded": "entryErrNoteThreaded", merged: "entryErrMerged", "new-row-needs-value": "entryErrNewRowNeedsValue" };
  const GATE = new Set(["overwrite-not-allowed", "note-overwrite-not-allowed"]); // te pokazuje checkbox, nie komunikat
  function renderReview(stage, bar) {
    const p = ui.lastPlan = swbEntry.plan(planInput());
    const row = ui.target.newRow ? null : swbEntry.rowAt(ui.target.rowIndex0);
    const head = ui.target.newRow ? t("entryNewRow") : t("entryTargetExisting", { n: excelRow(ui.target.rowIndex0), key: keyText(row) });
    const notes = dateNotes(ui.fields, ui.target.rowIndex0);
    const kindOf = (e) => e.kind || "value";
    const errsOf = (c) => p.errors.filter((e) => e.col === c.col && kindOf(e) === c.kind && !GATE.has(e.reason));
    const items = p.changes.map((c) => {
      const isNote = c.kind === "note";
      const errs = errsOf(c).map((e) => `<div class="en-err" role="alert">${esc(t(ERR[e.reason] || "entryErrNotReal"))}</div>`).join("");
      const warns = isNote ? "" : p.warnings.filter((w) => w.col === c.col).map(() => `<div class="en-warn">${esc(t("entryWarnDv"))}</div>`).join("")
        + (numberWarn(c.col, c.parsedType, ui.target.rowIndex0 ?? lastRef()) ? `<div class="en-warn">${esc(t("entryTypeWarnNumber"))}</div>` : "")
        + reviewNotes(notes.get(c.col), c.after).map((n) => `<div class="${n.kind === "full" ? "en-will" : "en-warn"}">${esc(n.text)}${n.fix ? ` ${fixBtn(n.fix, `data-en-fix="${c.col}"`)}` : ""}</div>`).join("");
      const gateAttr = isNote ? "data-en-overwrite-note" : "data-en-overwrite";
      const gateOn = isNote ? ui.overwriteNotes.has(c.col) : ui.overwrite.has(c.col);
      const ow = c.overwrite ? `<label class="en-ow"><input type="checkbox" ${gateAttr}="${c.col}" ${gateOn ? "checked" : ""}> ${esc(t("entryOverwriteOk"))}</label>` : "";
      return `<li class="en-change${c.overwrite ? " is-overwrite" : ""}${isNote ? " is-note" : ""}">
        <div class="tr-field-label">${esc(headers()[c.col])}${isNote ? ` · ${esc(t("entryNote"))}` : ""}</div>
        <div class="en-diff"><span class="en-before${c.before ? "" : " is-empty"}">${esc(c.before || t("entryEmptyVal"))}</span><span aria-hidden="true">→</span><span class="en-after">${esc(c.after)}</span></div>
        ${ow}${errs}${warns}</li>`;
    }).join("");
    const blocked = p.errors.filter((e) => !GATE.has(e.reason) && !p.changes.some((c) => c.col === e.col && c.kind === kindOf(e)));
    const extra = blocked.map((e) => `<li class="en-change"><div class="tr-field-label">${esc(headers()[e.col] || "")}</div><div class="en-err" role="alert">${esc(t(ERR[e.reason] || "entryErrNotReal"))}</div></li>`).join("");
    const sl = smartActive() && ui.smartLast;
    const smartLine = !sl ? "" : `<p class="en-smart-state" id="enSmartCycle">${esc(sl.note ? t("entrySmartNoteLine")
      : t("entrySmartCycleLine", { action: smartName(sl.action), n: sl.cycle }) + (sl.closeCycle ? t("entrySmartCloseLine", { n: sl.closeCycle }) : ""))}</p>`;
    stage.innerHTML = `<div class="tr-card en-card">
      <div class="en-target-line"><span class="en-target-name">${esc(head)}</span></div>
      ${smartLine}
      ${dateNoteHtml()}
      <h2 class="en-review-title">${esc(t("entryReviewTitle"))}</h2>
      ${p.changes.length || blocked.length ? `<ul class="en-changes">${items}${extra}</ul>` : `<p class="en-nothing">${esc(t("entryNothing"))}</p>`}
    </div>`;
    bar.innerHTML = `<button class="btn ghost" id="enBackBtn" type="button">${esc(t("entryBack"))}</button><span class="en-keys"></span>
      <button class="btn" id="enCommitBtn" type="button" ${p.ok && p.changes.length ? "" : "disabled"}>${esc(ui.queue && ui.queue.mode === "walk" ? t("entryQCommitNext") : t("entryCommit"))}</button>`;
    bar.querySelector("#enBackBtn").addEventListener("click", () => { ui.step = 2; render(); });
    bar.querySelector("#enCommitBtn").addEventListener("click", doCommit);
    stage.querySelectorAll("[data-en-overwrite], [data-en-overwrite-note]").forEach((cb) => cb.addEventListener("change", () => {
      const isNote = cb.hasAttribute("data-en-overwrite-note");
      const col = Number(isNote ? cb.dataset.enOverwriteNote : cb.dataset.enOverwrite);
      const set = isNote ? ui.overwriteNotes : ui.overwrite;
      if (cb.checked) set.add(col); else set.delete(col);
      const q = swbEntry.plan(planInput());
      // zgoda dotyczy tego, co widać: arkusz zmieniony od narysowania podglądu = najpierw nowy podgląd
      if (JSON.stringify(swbEntry.expectOf(q)) !== JSON.stringify(swbEntry.expectOf(ui.lastPlan))) { dropConsent(); toast(t("entryStale"), "warning"); render(); return; }
      ui.lastPlan = q;
      bar.querySelector("#enCommitBtn").disabled = !(q.ok && q.changes.length);
    }));
    stage.querySelectorAll("[data-en-fix]").forEach((b) => b.addEventListener("click", () => fixInReview(Number(b.dataset.enFix), b.dataset.v)));
    const old = wireReviewDate(stage, reviewedDate(), () => { ui.overwrite = new Set(); redoSmart(); });
    // zła data: Enter poprawia ją jednym ruchem, dopiero następny zapisuje
    wireConsent(stage, bar);
    (stage.querySelector("[data-en-fix]") || consentBox(stage) || bar.querySelector("#enCommitBtn:not([disabled])") || bar.querySelector("#enBackBtn")).focus();
    live([old, ...p.changes.flatMap((c) => (c.kind === "value" && notes.get(c.col)) || []).filter((n) => n.kind !== "full").map((n) => n.text)].join(" "));
  }

  function fixInReview(col, v) {
    ui.overwrite.delete(col); // zgoda dotyczyła poprzedniej wartości
    const sl = smartActive() && ui.smartLast;
    if (!sl || sl.note) ui.fields[col] = v;
    else {
      const s = ui.smart;
      if (dateRole(col)) setSmartDate(s, v);
      else {
        const src = smartSrc(), pos = (col - src.first) % src.span;
        s.data[src.roles.slice(0, pos).filter((r) => r === "data").length] = v;
      }
      redoSmart();
    }
    render(); persistSoon();
  }
  function redoSmart() {
    const s = ui.smart, sl = ui.smartLast;
    sl.opts = { ...sl.opts, date: s.date, data: s.data };
    sl.writes = swbEntry.smartPlan(ui.target.rowIndex0, sl.action, sl.opts).writes;
    ui.fields = { ...sl.writes };
  }

  // Zgoda z klawiatury: fokus stoi na pierwszej potrzebnej zgodzie, spacja ją zaznacza, a Enter bez zgody
  // tylko przypomina, co zrobić — nigdy nie zgadza się sam. Po zgodzie Enter idzie do następnej, potem do „Wpisz”.
  const consentBox = (root) => /** @type {HTMLInputElement | null} */ (root.querySelector(".en-ow input:not(:checked)"));
  function wireConsent(stage, bar) {
    stage.querySelectorAll(".en-ow input").forEach((cb) => cb.addEventListener("keydown", (e) => {
      if (e.key !== "Enter" || swbMod(e)) return;
      e.preventDefault();
      if (e.repeat) return;
      if (!cb.checked) { live(t("entryOverwriteKeys")); return; }
      (consentBox(stage) || bar.querySelector("#enCommitBtn:not([disabled])") || bar.querySelector("#enBackBtn")).focus();
    }));
    const keys = bar.querySelector(".en-keys");
    if (keys && stage.querySelector(".en-ow input")) keys.textContent = t("entryOverwriteKeys");
  }

  // Zgoda na nadpisanie dotyczyła konkretnych wartości w konkretnym wierszu — po zmianie arkusza pytamy od nowa.
  function dropConsent() { ui.overwrite = new Set(); ui.overwriteNotes = new Set(); if (ui.queue) ui.queue.ow = false; }

  let committing = false;
  async function doCommit() {
    if (committing) return;
    committing = true;
    try {
      if (!targetsOk()) return;
      const sl = smartActive() && ui.smartLast;
      if (sl && !sl.note) {
        const again = swbEntry.smartPlan(ui.target.rowIndex0, sl.action, sl.opts);
        if (again.status !== "ok" || JSON.stringify(again.writes) !== JSON.stringify(sl.writes)) { toast(t("entryStale"), "warning"); ui.step = 2; render(); return; }
      }
      if (unseenNote(sl && !sl.note ? ui.smart : null)) { render(); return; }
      const input = planInput();
      if (ui.lastPlan) input.expect = swbEntry.expectOf(ui.lastPlan);
      const res = await swbEntry.commit(input);
      if (!res.ok) {
        if (res.reason === "stale") { toast(t("entryStale"), "warning"); dropConsent(); }
        else if (res.reason === "busy") toast(t("undoWaitFile"), "info");
        else if (res.reason === "filtered") toast(t("entryFilteredNow"), "warning");
        else if (res.reason === "guard") toast(t("entryNeedEdit"), "warning");
        else if (res.reason === "write-failed") toast(t("entryWriteFailed", { n: excelRow(res.rowIndex0) }), "error");
        if (res.reason === "write-failed") { afterCommit(res); return; }
        ui.step = 3;
        render();
        return;
      }
      afterCommit(res);
    } finally { committing = false; }
  }

  function afterCommit(res) {
    ui.logGroup = (ui.logGroup || 0) + 1; // jeden zapis = jedna grupa (Cofnij w „Ostatnich wpisach” cofa całą)
    const logRow = logWritten(res.rowIndex0);
    ui.profiles.clear();
    settleKeptDate();
    const card = swbEntry.lastCard();
    trackCard(card);
    toast(t("entryDone", { n: excelRow(res.rowIndex0) }), "success", {
      action: t("entryDoneUndo"),
      onAction: () => { if (swbEntry.undoCard(card)) toast(t("entryUndone"), "info"); else toast(t("entryUndoGone"), "info"); },
      action2: t("entryDoneShow"),
      onAction2: () => showInTable(logRow),
    });
    if (ui.queue && ui.queue.mode === "fix") { wrote([res.rowIndex0]); endQueueFix(); drawPanel(); return; }
    if (ui.queue && ui.queue.mode === "walk") {
      const it = ui.queue.items[ui.queue.pos];
      const q = ui.queue, was = it && it.choice;
      // cofnięta kartka z kolejki wraca do niewpisanych — inaczej kolejka mówiłaby „wpisana” o pustym wierszu
      if (it) trackCard(card, (off) => {
        it.state = off ? "pending" : "done"; q.done += off ? -1 : 1;
        // numer wpisanego wiersza szedł dalej za arkuszem (sync), więc wraca tylko wybór „nowy wiersz”
        if (was === "new") it.choice = off ? was : res.rowIndex0;
        if (ui.open && ui.queue === q && ui.step === "queue") render();
      });
      if (it) { it.state = "done"; it.choice = it.rowIndex0 = res.rowIndex0; delete it.card; }
      ui.queue.done = (ui.queue.done || 0) + 1;
      ui.notes = {}; ui.overwriteNotes = new Set(); ui.overwrite = new Set(); ui.target = null;
      if (ui.options.queueAutoNext) nextQueueItem(ui.queue.pos + 1);
      else { ui.step = "queue"; ui.queue.mode = null; render(); }
      persist({ draft: false });
      drawPanel();
      return;
    }
    ui.fields = pinnedFields();
    ui.notes = {};
    ui.overwriteNotes = new Set();
    ui.target = null;
    ui.query = "";
    ui.overwrite = new Set();
    ui.step = 1;
    persist({ draft: false });
    if (ui.open) { render(); drawPanel(); }
  }

  // ── Kolejka ────────────────────────────────────────────────────────────────
  // Jedna kolejka, dwa sposoby: pola wypełnione na ekranie kolejki są WSPÓLNE (idą do wszystkich),
  // reszta jest OSOBNA dla każdej pozycji. „Naraz” zapisuje same wspólne w istniejących wierszach
  // (jedno Cofnij), „po kolei” prowadzi kartą za kartą ze wspólnymi już wpisanymi.
  function openQueue(list) {
    if (stale()) return;
    const resolved = C.resolveList(list.items, swbEntry.searchRows(ui.keyCol), ui.keyCol, { foldCache: swbEntry.foldCache() });
    ui.queue = {
      items: resolved.map((x) => ({
        text: x.text, status: x.status, rowIndex0: Number.isInteger(x.rowIndex0) ? x.rowIndex0 : null, options: x.options || null,
        choice: x.status === "ok" ? x.rowIndex0 : x.status === "missing" ? ui.options.queueMissing : x.status === "same-row" ? "skip" : null,
        state: "pending", id: x.status === "ok" ? swbEntry.rowId(x.rowIndex0, ui.keyCol) : null,
      })),
      pos: -1, mode: null, common: (() => { const c = pinnedFields(); delete c[ui.keyCol]; return c; })(), dupes: list.dupes || [], done: 0, ow: false,
      action: "fields", smart: { date: null, data: {}, note: "" },
    };
    ui.list = null; ui.query = ""; ui.target = null; ui.queueDraft = null; ui.rebind = null;
    ui.step = "queue";
    render();
    persistNow();
  }

  // Kolejka z wyników zapytania: wiersze już znalezione — każda pozycja od razu „ok”.
  function openQueueRows(rowIdx) {
    if (stale()) return;
    const rows = rowIdx.map((r) => swbEntry.rowAt(r)).filter(Boolean);
    if (!rows.length) return;
    ui.queue = {
      items: rows.map((r) => ({ text: keyText(r) || t("entryRowN", { n: excelRow(r.rowIndex0) }), status: "ok", rowIndex0: r.rowIndex0, options: null, choice: r.rowIndex0, state: "pending", id: swbEntry.rowId(r.rowIndex0, ui.keyCol) })),
      pos: -1, mode: null, common: (() => { const c = pinnedFields(); delete c[ui.keyCol]; return c; })(), dupes: [], done: 0, ow: false,
      action: "fields", smart: { date: null, data: {}, note: "" },
    };
    ui.list = null; ui.query = ""; ui.target = null; ui.queueDraft = null; ui.rebind = null; ui.queryHits = null;
    ui.step = "queue";
    render();
    persistNow();
  }

  // zaznaczenie „naraz”: brak pola = zaznaczona (stare szkice kolejki)
  const pickable = (it) => Number.isInteger(it.choice) && it.state !== "done";
  const picked = (it) => pickable(it) && it.pick !== false;
  const activeItems = () => (ui.queue ? ui.queue.items.map((it, i) => ({ it, i })).filter(({ it }) => it.choice !== "skip" && it.choice !== null) : []);
  const commonFilled = () => !!ui.queue && Object.values(ui.queue.common || {}).some((v) => String(v ?? "").trim());

  // „Inne w każdym wierszu”: klucz pola „f<kolumna>” (zwykłe pola) albo „d<pozycja>” (osoba itp. przy Wydaj)
  const filledVal = (v) => String(v ?? "").trim() !== "";
  function perRowKeys() {
    const q = ui.queue;
    if (!q || !Array.isArray(q.perRow)) return [];
    if (qSmartOn()) return q.action === "issue" ? q.perRow.filter((k) => k[0] === "d") : [];
    const cols = new Set(ui.fieldOrder.filter((c) => ui.selected.has(c) && !isFormulaCol(c) && c !== ui.keyCol));
    return q.perRow.filter((k) => k[0] === "f" && cols.has(Number(k.slice(1))));
  }
  const rowVals = (it, prefix) => Object.fromEntries(perRowKeys().filter((k) => k[0] === prefix && it.vals && filledVal(it.vals[k])).map((k) => [Number(k.slice(1)), String(it.vals[k]).trim()]));
  const perRowFilled = () => !!ui.queue && ui.queue.items.some((it) => picked(it) && perRowKeys().some((k) => it.vals && filledVal(it.vals[k])));

  // znaczek wierszy z poprzednich rund „naraz” (wiersz zostaje w kolejce, domyślnie odznaczony)
  const gotHtml = (it) => (it.got && it.got.length ? `<span class="en-q-got">${esc(t("entryQGot", { list: it.got.join(", ") }))}</span>` : "");
  const untouched = () => (ui.queue ? ui.queue.items.filter((it) => pickable(it) && it.state === "pending" && !(it.got && it.got.length)).length : 0);

  function rowLabel(rowIndex0) {
    const row = swbEntry.rowAt(rowIndex0);
    const cols = tellingCols(1);
    const extra = row && cols.length ? ` · ${getDisplayValue(row, cols[0]) || "—"}` : "";
    return `${t("entryRowN", { n: excelRow(rowIndex0) })}${extra}`;
  }

  // ── Kolejka z akcją smart: każda pozycja dostaje decyzję dla SWOJEGO wiersza ──
  const qSmartOn = () => !!(ui.queue && ui.queue.action && ui.queue.action !== "fields" && smartSrc());
  function qSmart() { const q = ui.queue; q.smart = q.smart || { date: null, data: {}, note: "" }; if (q.smart.date === null) Object.assign(q.smart, { date: smartDefaultDate(), day: C.todayText(), carried: ui.keepDate, kept: filledVal(ui.keepDate) }); return q.smart; }
  // { p, base, needs } dla pozycji z wierszem; needs = wymaga wyboru (poprzedni otwarty / do sprawdzenia)
  function queueDecision(it) {
    const q = ui.queue, sm = qSmart();
    if (!Number.isInteger(it.choice) || it.state === "done") return null;
    const data = { ...sm.data, ...rowVals(it, "d") };
    const base = swbEntry.smartPlan(it.choice, q.action, { date: sm.date, data, roles: cfg().roles });
    // ręcznie wybrany cykl: zamiast decyzji smart (nadpisanie zajętej komórki pokaże podgląd)
    if (Number.isInteger(it.cycle)) return { p: swbEntry.smartPlan(it.choice, q.action, { date: sm.date, data, roles: cfg().roles, cycle: it.cycle }), base, needs: false, manual: true };
    const needs = base.status === "open-prev" || base.status === "check";
    // brak otwartego / wolnego cyklu: domyślnie pomijamy, ale można dopisać notatkę albo poprawić wiersz ręcznie
    const optional = base.status === "not-out" || base.status === "full";
    if (needs && it.resolve === undefined) it.resolve = base.status === "check" && cfg().anomalies === "skip" ? "skip" : null;
    if (optional && (it.resolve === undefined || it.resolve === null)) it.resolve = "skip";
    if (optional) return { p: base, base, needs: false, optional };
    if (!needs) return { p: base, base, needs };
    const r = it.resolve;
    const p = r && r !== "skip" && r !== "note" ? swbEntry.smartPlan(it.choice, q.action, { date: sm.date, data, resolve: r, roles: cfg().roles }) : base;
    return { p, base, needs };
  }
  // pozycje do zapisu „naraz” (pola per wiersz) + czy coś czeka na decyzję
  function queueSmartItems() {
    const q = ui.queue, sm = qSmart();
    const items = [], meta = {};
    let unresolved = false, needNote = false;
    q.items.forEach((it) => {
      if (!picked(it)) return;
      const d = queueDecision(it);
      if (!d) return;
      if (d.needs && it.resolve === null) { unresolved = true; return; }
      if ((d.needs || d.optional) && (it.resolve === "skip" || it.resolve === "fix")) return;
      if ((d.needs || d.optional) && it.resolve === "note") {
        if (!String(sm.note || "").trim()) { needNote = true; return; }
        const n = smartNote(it.choice, String(sm.note).trim());
        items.push({ rowIndex0: it.choice, fields: {}, notes: n.notes, overwriteNotes: n.overwriteNotes });
        meta[it.choice] = { note: true };
        return;
      }
      if (d.p.status !== "ok") return;
      items.push({ rowIndex0: it.choice, fields: { ...d.p.writes }, notes: {} });
      meta[it.choice] = { cycle: d.p.cycle, closeCycle: d.p.closeCycle || null, writes: d.p.writes };
    });
    return { items, meta, unresolved, needNote };
  }

  // „Cykl: auto / 1…8” — podgląd, gdzie smart wpisze, i ręczna zmiana
  function cycleSelectHtml(it, i, d) {
    const q = ui.queue;
    const cycles = d.base.cycles || [];
    const busy = (c) => String((q.action === "close" ? c.end : c.start).v ?? "").trim() !== "";
    const auto = !d.manual && d.p.status === "ok" ? t("entrySmartQAutoN", { n: d.p.cycle }) : t("entrySmartQAuto");
    return `<label class="en-q-cyc"><span>${esc(t("entrySmartQCycle"))}</span><span class="visually-hidden"> ${esc(it.text)}</span>
      <select class="en-select" data-en-q-cycle="${i}"><option value="" ${d.manual ? "" : "selected"}>${esc(auto)}</option>
      ${cycles.map((c) => `<option value="${c.n}" ${it.cycle === c.n ? "selected" : ""}>${esc(String(c.n) + (busy(c) ? ` · ${t("entrySmartQBusy")}` : ""))}</option>`).join("")}</select></label>`;
  }

  function queueSmartStatus(it, i) {
    const d = queueDecision(it);
    if (!d) return null;
    const row = swbEntry.rowAt(it.choice);
    const rowN = esc(t("entryRowN", { n: excelRow(it.choice) }));
    if (d.needs || d.optional) {
      const opts = (d.base.status === "open-prev" ? ["close-issue", "issue-anyway", "note", "fix", "skip"] : ["note", "fix", "skip"])
        .concat((d.base.cycles || []).map((c) => `c${c.n}`));
      const label = (v) => (v === "close-issue" ? t("entrySmartCloseIssue", { date: smartDateText(qSmart().date) || "—", issue: smartName("issue").toLocaleLowerCase(currentLang === "en" ? "en" : "pl") })
        : v === "issue-anyway" ? t("entrySmartIssueAnyway", { issue: smartName("issue") }) : v === "note" ? t("entrySmartNoteOnly")
          : v === "fix" ? t("entrySmartFix") : v[0] === "c" ? t("entrySmartQToCycle", { n: v.slice(1) }) : t("entryQSkipOpt"));
      const why = d.optional ? ` · ${t(d.base.status === "not-out" ? "entrySmartQNotOutShort" : "entrySmartQFullShort")}` : "";
      const after = it.resolve && it.resolve !== "skip" && it.resolve !== "note" && d.p.status === "ok" ? ` ${esc(t("entrySmartQOk", { col: headers()[smartCol(d.p, ui.queue.action)], n: d.p.cycle }))}` : "";
      return `<label class="en-q-st ${d.optional ? "is-miss" : "is-warn"}"><span data-en-q-smart="${i}">${rowN} · ${esc(cycleStateText(row, d.base))}${esc(why)}${after}</span>
        <select class="en-select" data-en-q-resolve="${i}">${d.optional ? "" : `<option value="" ${it.resolve === null ? "selected" : ""}>${esc(t("entrySmartQChoose"))}</option>`}
        ${opts.map((v) => `<option value="${v}" ${it.resolve === v ? "selected" : ""}>${esc(label(v))}</option>`).join("")}</select></label>`;
    }
    const p = d.p;
    const order = p.status === "ok" ? [...dateNotes(p.writes, it.choice).values()].flat().filter((n) => n.kind === "order") : [];
    if (p.status === "ok") return `<span class="en-q-st is-ok" data-en-q-smart="${i}">${rowN} ${esc(t("entrySmartQOk", { col: headers()[smartCol(p, ui.queue.action)], n: p.cycle }))}</span>${cycleSelectHtml(it, i, d)}${order.length ? `<div class="en-q-vals">${notesHtml(order)}</div>` : ""}`;
    const why = p.status === "not-out" ? t("entrySmartQNotOut") : p.status === "full" ? t("entrySmartQFull") : t("entrySmartQNeedDate");
    return `<span class="en-q-st is-miss" data-en-q-smart="${i}">${rowN} · ${esc(why)}</span>${d.manual ? cycleSelectHtml(it, i, d) : ""}`;
  }

  const perRowLabel = (k) => {
    const src = smartSrc();
    return k[0] === "f" ? headers()[Number(k.slice(1))] : src ? src.labels[dataPositions(src)[Number(k.slice(1))]] : k;
  };
  const itemVals = (it) => cardVals(it.card || {}).concat(Object.keys(it.vals || {}).filter((k) => filledVal(it.vals[k])).map((k) => `${perRowLabel(k)}: ${it.vals[k]}`));
  // lista pozycji (rysowana też po zmianie daty/akcji — bez przebudowy pól, fokus zostaje)
  function drawQueueList() {
    const q = ui.queue;
    const ul = overlay.querySelector("#enQList");
    if (!q || !ul) return;
    const smart = qSmartOn();
    const keys = perRowKeys();
    const src = smartSrc();
    const valsHtml = (it, i) => (!pickable(it) || !keys.length ? "" : `<div class="en-q-vals">${keys.map((k) => `<label class="en-q-val"><span>${esc(perRowLabel(k))}</span><span class="visually-hidden"> ${esc(it.text)}</span>
      <input class="en-input" data-en-q-val="${i}" data-key="${k}" type="text" autocomplete="off" spellcheck="false" enterkeyhint="next" value="${esc((it.vals && it.vals[k]) ?? "")}"></label><div class="en-preview"></div>`).join("")}</div>`);
    ul.innerHTML = q.items.map((it, i) => {
      const head = pickable(it)
        ? `<label class="en-q-pick"><input type="checkbox" data-en-q-pick="${i}" ${it.pick !== false ? "checked" : ""}><span class="en-q-text">${esc(it.text)}</span>${gotHtml(it)}</label>`
        : `<span class="en-q-text">${esc(it.text)}</span>${it.state === "done" ? `<span class="en-q-st is-ok">${esc(t("entryQDoneItem"))}</span>` : ""}`;
      if (it.state === "done") return `<li class="en-q-item is-done" data-en-q="${i}">${head}</li>`;
      let ctl = smart ? queueSmartStatus(it, i) : null;
      if (ctl) return `<li class="en-q-item" data-en-q="${i}">${head}${ctl}${valsHtml(it, i)}</li>`;
      if (it.status === "ok") ctl = `<span class="en-q-st is-ok">${esc(t("entryQOk", { n: excelRow(it.rowIndex0) }))}</span>`;
      else if (it.status === "ambiguous" || it.status === "lost") ctl = `<label class="en-q-st is-warn"><span class="visually-hidden">${esc(it.text)}: </span>${esc(t(it.status !== "lost" ? "entryQAmbiguous" : it.id ? "entryQLost" : "entryQOld"))}
        <select class="en-select" data-en-q-choose="${i}"><option value="">${esc(t("entryQChoose"))}</option>
        ${(it.options || []).filter((r) => !q.items.some((x) => x !== it && x.choice === r)).map((r) => `<option value="${r}" ${it.choice === r ? "selected" : ""}>${esc(rowLabel(r))}</option>`).join("")}
        <option value="find">${esc(t("entryQFind"))}</option>
        <option value="skip" ${it.choice === "skip" ? "selected" : ""}>${esc(t("entryQSkipOpt"))}</option></select></label>`
        + (!pickable(it) && itemVals(it).length ? `<div class="en-q-kept" data-en-q-kept="${i}">${esc(t("entryQKept", { list: itemVals(it).join(" · ") }))}</div>` : "");
      else if (it.status === "missing") ctl = `<label class="en-q-st is-miss">${esc(t("entryQMissing"))}
        <select class="en-select" data-en-q-missing="${i}"><option value="skip" ${it.choice !== "new" ? "selected" : ""}>${esc(t("entryQSkipOpt"))}</option>
        <option value="new" ${it.choice === "new" ? "selected" : ""}>${esc(t("entryQNewOpt"))}</option></select></label>`;
      else ctl = `<span class="en-q-st is-miss">${esc(t("entryQSameRow"))}</span>`;
      return `<li class="en-q-item" data-en-q="${i}">${head}${ctl}${valsHtml(it, i)}</li>`;
    }).join("");
    const valInputs = [...ul.querySelectorAll("[data-en-q-val]")];
    const dataCol = (k) => (k[0] === "f" ? Number(k.slice(1)) : src ? src.first + dataPositions(src)[Number(k.slice(1))] : -1);
    valInputs.forEach((input) => {
      const el = /** @type {HTMLInputElement} */ (input);
      const set = (v) => {
        const it = q.items[Number(el.dataset.enQVal)];
        it.vals = { ...(it.vals || {}), [el.dataset.key]: v };
        notes(); updateQueueButtons(); persistSoon();
      };
      const key = el.dataset.key, col = dataCol(key);
      const notes = () => drawNotes(el.closest("label")?.nextElementSibling, el, key[0] === "d" ? dataFieldNotes(Number(key.slice(1)), col, el.value, null) : dateNotes({ [col]: el.value }, null).get(col));
      notes();
      // Enter = to samo pole w następnym wierszu (szybkie wpisywanie w dół listy)
      const go = (back) => {
        const same = valInputs.filter((x) => /** @type {HTMLElement} */ (x).dataset.key === el.dataset.key);
        const next = same[same.indexOf(el) + (back ? -1 : 1)];
        if (next) /** @type {HTMLElement} */ (next).focus(); else /** @type {HTMLElement | null} */ (overlay.querySelector("#enQAll"))?.focus();
      };
      wireSuggest(el, dataCol(el.dataset.key), () => go(false), set);
      el.addEventListener("input", () => set(el.value));
      el.addEventListener("keydown", (e) => {
        if (e.key !== "Enter" || swbMod(e)) return;
        e.preventDefault();
        go(e.shiftKey);
      });
    });
    ul.querySelectorAll("[data-en-q-pick]").forEach((cb) => cb.addEventListener("change", () => {
      q.items[Number(/** @type {HTMLElement} */ (cb).dataset.enQPick)].pick = /** @type {HTMLInputElement} */ (cb).checked;
      updateQueueButtons(); persistSoon();
    }));
    ul.querySelectorAll("[data-en-q-choose]").forEach((sel) => sel.addEventListener("change", () => {
      const it = q.items[Number(/** @type {HTMLElement} */ (sel).dataset.enQChoose)];
      if (stale()) return;
      // dowolny wiersz: to samo szukanie co przy zwykłej kartce
      if (/** @type {HTMLInputElement} */ (sel).value === "find") { ui.rebind = { item: it }; ui.query = ""; ui.step = 1; render(); return; }
      it.choice = /** @type {HTMLInputElement} */ (sel).value === "" ? null : /** @type {HTMLInputElement} */ (sel).value === "skip" ? "skip" : Number(/** @type {HTMLInputElement} */ (sel).value);
      if (Number.isInteger(it.choice)) setChoice(it, it.choice);
      it.resolve = undefined;
      drawQueueList();
      /** @type {HTMLElement | null} */ (ul.querySelector(`[data-en-q-choose="${/** @type {HTMLElement} */ (sel).dataset.enQChoose}"]`))?.focus();
      updateQueueButtons(); persistSoon();
    }));
    ul.querySelectorAll("[data-en-q-missing]").forEach((sel) => sel.addEventListener("change", () => {
      q.items[Number(/** @type {HTMLElement} */ (sel).dataset.enQMissing)].choice = /** @type {HTMLInputElement} */ (sel).value === "new" ? "new" : "skip";
      updateQueueButtons(); persistSoon();
    }));
    ul.querySelectorAll("[data-en-q-cycle]").forEach((sel) => sel.addEventListener("change", () => {
      const i = Number(/** @type {HTMLElement} */ (sel).dataset.enQCycle);
      const v = /** @type {HTMLInputElement} */ (sel).value;
      q.items[i].cycle = v ? Number(v) : undefined;
      q.items[i].resolve = undefined;
      drawQueueList();
      /** @type {HTMLElement | null} */ (ul.querySelector(`[data-en-q-cycle="${i}"], [data-en-q-resolve="${i}"]`))?.focus();
      updateQueueButtons(); persistSoon();
    }));
    ul.querySelectorAll("[data-en-q-resolve]").forEach((sel) => sel.addEventListener("change", () => {
      const i = Number(/** @type {HTMLElement} */ (sel).dataset.enQResolve);
      if (/** @type {HTMLInputElement} */ (sel).value === "fix") { startQueueFix(i); return; }
      if (/^c\d+$/.test(/** @type {HTMLInputElement} */ (sel).value)) {
        q.items[i].cycle = Number(/** @type {HTMLInputElement} */ (sel).value.slice(1));
        drawQueueList();
        /** @type {HTMLElement | null} */ (ul.querySelector(`[data-en-q-cycle="${i}"]`))?.focus();
        updateQueueButtons(); persistSoon();
        return;
      }
      q.items[i].resolve = /** @type {HTMLInputElement} */ (sel).value === "" ? null : /** @type {HTMLInputElement} */ (sel).value;
      drawQueueList();
      /** @type {HTMLElement | null} */ (ul.querySelector(`[data-en-q-resolve="${i}"]`))?.focus();
      const note = overlay.querySelector("#enQNoteField");
      if (note) /** @type {HTMLElement} */ (note).hidden = !q.items.some((it) => it.resolve === "note");
      updateQueueButtons(); persistSoon();
    }));
  }

  // „Popraw ręcznie”: zwykła karta wiersza (wszystkie pola), po zapisie albo „Wróć” — z powrotem do kolejki,
  // a pozycja liczy się od nowa (np. dopisana data „od” = cykl otwarty = gotowa do Zdaj)
  function startQueueFix(i) {
    const q = ui.queue, it = q.items[i];
    if (!it || !Number.isInteger(it.choice) || stale()) return;
    q.pos = i; q.mode = "fix";
    ui.target = aimAt(it.choice);
    ui.fields = {}; ui.notes = {}; ui.overwrite = new Set(); ui.overwriteNotes = new Set();
    ui.smart = newSmart({ off: true }); ui.smartLast = null;
    ui.step = 2;
    openQueueCard(it);
  }
  // Karta pozycji kolejki: gdy była już zaczęta, wraca z tym, co w niej wpisano.
  function openQueueCard(it) {
    ui.cardStart = "";
    ui.from = it.card && it.status === "lost" ? it.text : "";
    if (it.card) {
      Object.assign(ui.fields, it.card.fields);
      ui.notes = { ...(it.card.notes || {}) };
      if (it.card.smart) ui.smart = newSmart(it.card.smart);
    }
    render();
    if (!it.card && ui.target) ui.cardStart = JSON.stringify(cardNow());
    persistNow();
  }
  function endQueueFix() {
    const q = ui.queue;
    const it = q && q.items[q.pos];
    if (it) { it.resolve = undefined; delete it.card; }
    q.mode = null; ui.target = null; ui.fields = {}; ui.notes = {}; ui.overwrite = new Set(); ui.overwriteNotes = new Set();
    ui.step = "queue";
    render(); persistNow();
  }

  // pole wspólne z przełącznikiem „Inne w każdym wierszu” (włączony = okienka przy wierszach, zamiast pola tutaj)
  function perRowField(key, label, id, inputHtml, col) {
    const on = (ui.queue.perRow || []).includes(key);
    return `<div class="tr-field en-field"${col !== undefined ? ` data-en-qcol="${col}"` : ""}>
      <div class="en-q-fhead"><label class="tr-field-label" ${on ? "" : `for="${id}"`}>${esc(label)}</label>
      <button class="btn btn-xs ghost en-q-perrow" type="button" data-en-q-perrow="${key}" aria-pressed="${on}">${esc(t("entryQPerRow"))}</button></div>
      ${on ? `<p class="en-hint">${esc(t("entryQPerRowHint"))}</p>` : `${inputHtml}<div class="en-preview"></div>`}</div>`;
  }

  function renderQueue(stage, bar) {
    const q = ui.queue;
    const src = smartSrc();
    if (!src) q.action = "fields";
    const smart = qSmartOn();
    const seg = !src ? "" : `<div class="en-seg en-seg-3" role="group" aria-label="${esc(t("entrySmartAction"))}">
        ${["fields", "close", "issue"].map((a) => `<button class="en-seg-btn" type="button" data-en-q-action="${a}" aria-pressed="${q.action === a}">${esc(a === "fields" ? t("entrySmartFieldsAction") : smartName(a))}</button>`).join("")}</div>`;
    let commonHtml;
    if (smart) {
      const sm = qSmart();
      const dataPos = dataPositions(src);
      const dateLabel = src.labels[src.roles.indexOf(q.action === "close" ? "end" : "start")];
      commonHtml = (q.action === "issue" ? dataPos.map((p, i) => perRowField(`d${i}`, src.labels[p], `enQSD${i}`,
          `<input class="en-input" id="enQSD${i}" data-en-q-smart-data="${i}" data-col="${src.first + p}" type="text" autocomplete="off" spellcheck="false" enterkeyhint="next" value="${esc(sm.data[i] ?? "")}">`)).join("") : "")
        + `${dateFieldHtml(sm, t("entrySmartDate", { col: dateLabel }), "enQSmartDate", 'data-en-q-smart-date enterkeyhint="done"')}
        <div class="tr-field en-field" id="enQNoteField" ${q.items.some((it) => it.resolve === "note") ? "" : "hidden"}><label class="tr-field-label" for="enQNote">${esc(t("entrySmartQNote"))}</label>
          <input class="en-input" id="enQNote" type="text" autocomplete="off" value="${esc(sm.note || "")}"></div>`;
    } else {
      // bez kolumny-klucza: wspólny klucz nadałby wszystkim wierszom ten sam numer/nazwisko
      const cols = ui.fieldOrder.filter((c) => ui.selected.has(c) && !isFormulaCol(c) && c !== ui.keyCol);
      commonHtml = cols.map((c) => perRowField(`f${c}`, headers()[c], `enQF${c}`,
        `<input class="en-input" id="enQF${c}" data-en-qf="${c}" type="text" autocomplete="off" spellcheck="false" enterkeyhint="next" value="${esc(q.common[c] ?? "")}">`, c)).join("");
    }
    stage.innerHTML = `<div class="tr-card en-card">
      <h2 class="en-review-title">${esc(tn("entryQTitle", q.items.length))}</h2>
      ${q.gone ? `<p class="en-warn">${esc(t("entryColGone", { list: q.gone.join(" · ") }))}</p>` : ""}
      ${q.items.some((it) => it.got) ? `<p class="en-hint" id="enQLeft">${esc(t("entryQLeft", { left: untouched(), n: q.items.length }))}</p>` : ""}
      ${q.dupes && q.dupes.length ? `<p class="en-hint">${esc(t("entryQueueDupes", { list: q.dupes.join(", ") }))}</p>` : ""}
      ${seg}
      ${q.items.filter(pickable).length >= 2 ? `<div class="en-q-picks" role="group" aria-label="${esc(t("entryQPickGroup"))}">
        ${["all", "none", "invert"].map((k) => `<button class="btn btn-xs ghost" type="button" data-en-q-pickall="${k}">${esc(t({ all: "entryQPickAll", none: "entryQPickNone", invert: "entryQPickInvert" }[k]))}</button>`).join("")}</div>` : ""}
      <ul class="en-q-list" id="enQList"></ul>
      <p class="en-warn" id="enQHint" hidden>${esc(t("entryQNeedChoice"))}</p>
      <h2 class="en-panel-title">${esc(t("entryQCommonTitle"))}</h2>
      ${commonHtml}
    </div>`;
    drawQueueList();
    stage.querySelectorAll("[data-en-q-perrow]").forEach((b) => b.addEventListener("click", () => {
      const key = /** @type {HTMLElement} */ (b).dataset.enQPerrow;
      const list = (q.perRow = Array.isArray(q.perRow) ? q.perRow : []);
      const k = list.indexOf(key);
      if (k >= 0) list.splice(k, 1);
      else {
        list.push(key);
        // wspólna wartość tego pola przestaje obowiązywać — nie wpisze się „po cichu”
        if (key[0] === "f") delete q.common[Number(key.slice(1))]; else if (q.smart) delete q.smart.data[Number(key.slice(1))];
      }
      render(); persistSoon();
      /** @type {HTMLElement | null} */ (overlay.querySelector(k >= 0 ? `[data-en-q-perrow="${key}"]` : `[data-en-q-val][data-key="${key}"]`) || overlay.querySelector(`[data-en-q-perrow="${key}"]`))?.focus();
    }));
    stage.querySelectorAll("[data-en-q-pickall]").forEach((b) => b.addEventListener("click", () => {
      const k = /** @type {HTMLElement} */ (b).dataset.enQPickall;
      q.items.forEach((it) => { if (pickable(it)) it.pick = k === "all" ? true : k === "none" ? false : it.pick === false; });
      drawQueueList(); updateQueueButtons(); persistSoon();
    }));
    stage.querySelectorAll("[data-en-q-action]").forEach((b) => b.addEventListener("click", () => {
      q.action = b.dataset.enQAction;
      q.items.forEach((it) => { it.resolve = undefined; it.cycle = undefined; });
      render(); persistSoon();
      /** @type {HTMLElement | null} */ (overlay.querySelector(`[data-en-q-action="${q.action}"]`))?.focus();
    }));
    stage.querySelectorAll("[data-en-q-smart-data]").forEach((input) => wireSuggest(input, Number(/** @type {HTMLElement} */ (input).dataset.col),
      () => /** @type {HTMLElement | null} */ (overlay.querySelector("#enQSmartDate"))?.focus(),
      () => input.dispatchEvent(new Event("input", { bubbles: true }))));
    stage.querySelectorAll("[data-en-q-smart-data], #enQSmartDate, #enQNote").forEach((input) => {
      input.addEventListener("input", () => {
        const sm = qSmart();
        if (input.id === "enQSmartDate") { setSmartDate(sm, input.value); drawDateNote(sm); }
        else if (input.id === "enQNote") sm.note = input.value;
        else sm.data[Number(input.dataset.enQSmartData)] = input.value;
        if (input.id !== "enQNote") drawQueueList();
        updateQueueButtons(); persistSoon();
      });
    });
    if (smart) wireDateField(qSmart(), stage.querySelector("#enQSmartDate"));
    // uwagi do dat pod polami wspólnymi (kolejność „od”/„do” zależy od wiersza — jest przy wierszu i w podglądzie)
    stage.querySelectorAll("[data-en-qf], [data-en-q-smart-data], #enQSmartDate").forEach((input) => {
      const col = input.id === "enQSmartDate" ? src.first + src.roles.indexOf(q.action === "close" ? "end" : "start") : Number(input.dataset.enQf ?? input.dataset.col);
      const pos = input.dataset.enQSmartData;
      const draw = () => drawNotes(input.nextElementSibling, input, pos !== undefined ? dataFieldNotes(Number(pos), col, input.value, null) : dateNotes({ [col]: input.value }, null).get(col));
      input.addEventListener("input", draw);
      draw();
    });
    bar.innerHTML = `<button class="btn ghost" id="enQCancel" type="button">${esc(t("entryQCancel"))}</button>
      <button class="btn ghost en-q-walk" id="enQWalk" type="button"></button>
      <button class="btn" id="enQAll" type="button"></button>`;
    const inputs = [...stage.querySelectorAll("[data-en-qf]")];
    inputs.forEach((input, i) => {
      const col = Number(input.dataset.enQf);
      let sug = null;
      input.addEventListener("focus", () => {
        if (sug || !(ui.options.suggestions || fieldDv(col))) return;
        sug = attachSuggest(input, col, () => focusField(inputs, i + 1), (v) => { q.common[col] = v; updateQueueButtons(); });
      });
      input.addEventListener("blur", () => setTimeout(() => {
        if (!sug || document.activeElement === input || (sug.isInteracting && sug.isInteracting())) return;
        const k = suggests.indexOf(sug);
        if (k >= 0) suggests.splice(k, 1);
        try { sug.destroy(); } catch { /* już zamknięta */ }
        sug = null;
      }, 0));
      input.addEventListener("input", () => { q.common[col] = input.value; updateQueueButtons(); persistSoon(); });
      input.addEventListener("keydown", (e) => { if (e.key === "Enter" && !e.ctrlKey && !e.metaKey) { e.preventDefault(); focusField(inputs, e.shiftKey ? i - 1 : i + 1); } });
    });
    bar.querySelector("#enQCancel").addEventListener("click", () => finishQueue());
    bar.querySelector("#enQWalk").addEventListener("click", () => {
      // wspólne wpisane teraz dochodzą do tych, które podsuwamy w kartach (walkCommon), a nie je zastępują
      q.walkCommon = { ...(q.walkCommon || {}), ...Object.fromEntries(Object.entries(q.common || {}).filter(([, v]) => String(v ?? "").trim())) };
      q.mode = "walk"; nextQueueItem(0);
    });
    bar.querySelector("#enQAll").addEventListener("click", () => { q.ow = false; ui.step = "queueReview"; render(); });
    updateQueueButtons();
  }

  function updateQueueButtons() {
    const q = ui.queue;
    const walk = /** @type {HTMLButtonElement} */ (overlay.querySelector("#enQWalk"));
    const all = /** @type {HTMLButtonElement} */ (overlay.querySelector("#enQAll"));
    if (!q || !walk || !all) return;
    const smart = qSmartOn();
    const si = smart ? queueSmartItems() : null;
    const unresolved = q.items.some((it) => it.choice === null) || !!(si && si.unresolved);
    const k = activeItems().filter(({ it }) => it.state !== "done").length;
    const m = si ? si.items.length : q.items.filter(picked).length;
    const noPick = m === 0 && q.items.some(pickable) && !q.items.some(picked);
    walk.textContent = t("entryQWalk", { n: k });
    all.textContent = t("entryQAll", { n: m });
    walk.disabled = unresolved || k === 0;
    all.disabled = unresolved || m === 0 || (!smart && !commonFilled() && !perRowFilled()) || !!(si && si.needNote);
    const hint = overlay.querySelector("#enQHint");
    const why = unresolved ? t(q.items.some((it) => it.choice === null) ? "entryQNeedChoice" : "entrySmartQNeedChoice") : si && si.needNote ? t("entrySmartQNeedNote")
      : noPick ? t("entryQNeedPick") : (!smart && m > 0 && !commonFilled() && !perRowFilled() ? t("entryQNeedCommon") : "");
    if (hint) { hint.textContent = why; /** @type {HTMLElement} */ (hint).hidden = !why; }
  }

  function queueProgressHtml() {
    const q = ui.queue;
    const act = activeItems();
    const at = act.findIndex(({ i }) => i === q.pos);
    const chips = q.items.map((it, i) => {
      const cls = i === q.pos ? " is-current" : it.state === "done" ? " is-done" : it.choice === "skip" || it.state === "skipped" ? " is-skip" : "";
      return `<button class="en-q-chip${cls}" type="button" data-en-q-jump="${i}" ${it.choice === "skip" || it.choice === null ? "disabled" : ""} aria-current="${i === q.pos ? "step" : "false"}">${esc(it.text)}</button>`;
    }).join("");
    return `<div class="en-q-progress"><span class="en-q-pos" id="enQProgress">${esc(t("entryQPos", { i: at + 1, n: act.length }))}</span>
      <div class="en-q-chips" role="list">${chips}</div></div>`;
  }

  function wireQueueWalk(stage) {
    stage.querySelector("#enQBack")?.addEventListener("click", () => {
      keepQueueCard();
      const q = ui.queue;
      q.items.forEach((it) => { it.pick = false; });
      q.common = {};
      q.mode = null; ui.target = null; ui.step = "queue"; render(); persistNow();
    });
    stage.querySelector("#enQSkip")?.addEventListener("click", () => {
      const it = ui.queue.items[ui.queue.pos];
      if (it && it.state !== "done") it.state = "skipped";
      nextQueueItem(ui.queue.pos + 1);
    });
    stage.querySelectorAll("[data-en-q-jump]").forEach((b) => b.addEventListener("click", () => startQueueItem(Number(b.dataset.enQJump))));
    stage.querySelector(".en-q-chip.is-current")?.scrollIntoView?.({ block: "nearest", inline: "center" });
  }

  function nextQueueItem(from) {
    const q = ui.queue;
    for (let i = from; i < q.items.length; i++) {
      const it = q.items[i];
      if (it.choice !== "skip" && it.choice !== null && it.state === "pending") { startQueueItem(i); return; }
    }
    finishQueue();
  }

  function startQueueItem(i) {
    keepQueueCard();
    const q = ui.queue;
    const it = q.items[i];
    if (!it || stale()) return;
    q.pos = i;
    q.mode = "walk";
    ui.target = it.choice === "new" ? { newRow: true } : aimAt(it.choice);
    ui.fields = { ...(q.walkCommon || q.common), ...(q.action === "fields" || !q.action ? rowVals(it, "f") : {}) };
    if (it.choice === "new") ui.fields[ui.keyCol] = it.text;
    ui.notes = {}; ui.overwrite = new Set(); ui.overwriteNotes = new Set();
    const sm = q.smart || {};
    ui.smart = q.action && q.action !== "fields" ? newSmart({ action: q.action, ...(q.keep && filledVal(ui.keepDate) ? { date: ui.keepDate, carried: ui.keepDate } : { date: sm.date ?? null, day: sm.day ?? null, carried: (sm.kept ? sm.date : sm.carried) ?? null }), data: { ...(sm.data || {}) } }) : newSmart({ off: true });
    ui.smartLast = null;
    ui.step = 2;
    openQueueCard(it);
  }

  function finishQueue() {
    const q = ui.queue;
    if (q && (q.done || 0) > 0) toast(t("entryQSummary", { done: q.done, skipped: q.items.length - q.done }), "success");
    ui.queue = null; ui.queueDraft = null; ui.target = null; ui.fields = pinnedFields(); ui.notes = {}; ui.query = "";
    ui.step = 1;
    render();
    persist({ draft: false });
  }

  // wejście planMany/commitMany kolejki: przy akcji smart pola per wiersz, inaczej wspólne.
  // typed = pola tak, jak je wpisano (z nich liczą się uwagi i poprawki); do arkusza idą daty z rokiem.
  function queueInput() {
    const q = ui.queue, smart = qSmartOn();
    const common = Object.fromEntries(Object.entries(q.common || {}).filter(([, v]) => filledVal(v)));
    const { items, meta = null } = smart ? queueSmartItems()
      : { items: q.items.filter(picked).map((it) => ({ rowIndex0: it.choice, fields: { ...common, ...rowVals(it, "f") }, notes: {} })) };
    const input = { items: items.map((x) => ({ ...x, fields: withYears(x.fields, x.rowIndex0) })), overwriteAll: smart ? false : q.ow };
    return { input, typed: new Map(items.map((x) => [x.rowIndex0, x.fields])), meta };
  }
  function renderQueueReview(stage, bar) {
    const q = ui.queue;
    const qi = queueInput();
    const targets = qi.input.items.map((x) => x.rowIndex0);
    const p = swbEntry.planMany(qi.input);
    ui.queuePlan = p;
    ui.queueMeta = qi.meta;
    const fixes = new Map(); // ta sama zła data w wielu wierszach = jeden przycisk na górze
    const heard = new Set();
    const rowsHtml = p.rows.map((r) => {
      const row = swbEntry.rowAt(r.rowIndex0);
      const notes = dateNotes(qi.typed.get(r.rowIndex0), r.rowIndex0);
      const warns = r.plan.changes.filter((c) => c.kind === "value").flatMap((c) => reviewNotes(notes.get(c.col), c.after).map((n) => {
        const raw = String(qi.typed.get(r.rowIndex0)[c.col]).trim();
        if (n.fix) fixes.set(`${qSmartOn() && dateRole(c.col) ? "date" : c.col}\t${raw}`, { col: c.col, raw, v: n.fix, text: n.text });
        if (n.kind !== "full") heard.add(n.text);
        return `<div class="${n.kind === "full" ? "en-will" : "en-warn"}">${esc(headers()[c.col])}: ${esc(n.text)}</div>`;
      })).join("");
      const changes = r.plan.changes.map((c) => `<div class="en-diff en-q-diff"><span class="tr-field-label">${esc(headers()[c.col])}</span>
        <span class="en-before${c.before ? "" : " is-empty"}">${esc(c.before || t("entryEmptyVal"))}</span><span aria-hidden="true">→</span><span class="en-after">${esc(c.after)}</span></div>`).join("");
      const errs = r.plan.errors.filter((e) => !GATE.has(e.reason)).map((e) => `<div class="en-err" role="alert">${esc(headers()[e.col] || "")}: ${esc(t(ERR[e.reason] || "entryErrNotReal"))}</div>`).join("");
      const ow = r.plan.changes.some((c) => c.overwrite);
      const mt = qi.meta && qi.meta[r.rowIndex0];
      const cyc = !mt ? "" : `<div class="en-smart-state">${esc(mt.note ? t("entrySmartNoteLine") : t("entrySmartCycleLine", { action: smartName(q.action), n: mt.cycle }) + (mt.closeCycle ? t("entrySmartCloseLine", { n: mt.closeCycle }) : ""))}</div>`;
      return `<li class="en-change en-q-row${ow ? " is-overwrite" : ""}"><div class="en-target-name">${esc(t("entryTargetExisting", { n: excelRow(r.rowIndex0), key: keyText(row) }))}</div>${cyc}
        ${changes || `<div class="en-hint">${esc(t("entryQNoChange"))}</div>`}${errs}${warns}</li>`;
    }).join("");
    const inSet = new Set(targets);
    const skipped = q.items.filter((it) => it.state !== "done" && !it.got && !(Number.isInteger(it.choice) && inSet.has(it.choice))).map((it) => it.text);
    const owCount = p.overwriteCount;
    stage.innerHTML = `<div class="tr-card en-card">
      <h2 class="en-review-title">${esc(tn("entryQReviewTitle", targets.length))}</h2>
      ${dateNoteHtml()}
      ${skipped.length ? `<p class="en-hint">${esc(t("entryQSkippedNote", { list: skipped.join(", ") }))}</p>` : ""}
      ${owCount ? `<label class="en-ow"><input type="checkbox" id="enQOverwrite" ${q.ow ? "checked" : ""}> ${esc(tn("entryQOverwrite", owCount))}</label>` : ""}
      ${fixes.size ? `<p class="en-warn" id="enQFixes">${esc([...new Set([...fixes.values()].map((f) => f.text))].join(" "))} ${[...fixes.keys()].map((k) => fixBtn(fixes.get(k).v, `data-en-q-fix="${esc(k)}"`)).join(" ")}</p>` : ""}
      <ul class="en-changes">${rowsHtml}</ul>
    </div>`;
    bar.innerHTML = `<button class="btn ghost" id="enBackBtn" type="button">${esc(t("entryBack"))}</button><span class="en-keys"></span>
      <button class="btn" id="enCommitBtn" type="button" ${p.ok ? "" : "disabled"}>${esc(t("entryCommit"))}</button>`;
    bar.querySelector("#enBackBtn").addEventListener("click", () => { ui.step = "queue"; render(); });
    bar.querySelector("#enCommitBtn").addEventListener("click", doCommitQueue);
    stage.querySelector("#enQOverwrite")?.addEventListener("change", (e) => {
      q.ow = e.target.checked;
      const pp = swbEntry.planMany({ ...queueInput().input, overwriteAll: q.ow });
      bar.querySelector("#enCommitBtn").disabled = !pp.ok;
    });
    stage.querySelectorAll("[data-en-q-fix]").forEach((b) => b.addEventListener("click", () => {
      const f = fixes.get(b.dataset.enQFix);
      const same = (v) => String(v ?? "").trim() === f.raw;
      const swap = (obj, k) => { if (obj && same(obj[k])) obj[k] = f.v; };
      if (qSmartOn()) {
        const pos = (f.col - smartSrc().first) % smartSrc().span;
        const k = smartSrc().roles.slice(0, pos).filter((r) => r === "data").length;
        if (dateRole(f.col)) setSmartDate(q.smart, f.v);
        else { swap(q.smart.data, k); q.items.forEach((it) => swap(it.vals, `d${k}`)); }
      } else { swap(q.common, f.col); q.items.forEach((it) => swap(it.vals, `f${f.col}`)); }
      q.ow = false;
      render(); persistSoon();
    }));
    const old = wireReviewDate(stage, reviewedDate(), () => { q.ow = false; });
    live([old, ...heard].join(" "));
    wireConsent(stage, bar);
    (stage.querySelector("[data-en-q-fix]") || consentBox(stage) || bar.querySelector("#enCommitBtn:not([disabled])") || bar.querySelector("#enBackBtn")).focus();
  }

  // Po „Wpisz wszystkim naraz”: zakończyć (domyślnie, Enter) albo uzupełnić resztę po kolei.
  function renderQueueAfter(stage, bar) {
    const q = ui.queue;
    const k = activeItems().filter(({ it }) => it.state === "pending").length;
    const left = untouched();
    const more = q.items.some(pickable);
    stage.innerHTML = `<div class="tr-card en-card">
      <h2 class="en-review-title">${esc(tn("entryQAfterTitle", q.series || 0))}</h2>
      <p class="en-hint">${esc(t(more ? "entryQAfterHintMore" : "entryQAfterHint"))}</p>
      ${left ? `<p class="en-hint" id="enQLeft">${esc(t("entryQLeft", { left, n: q.items.length }))}</p>` : ""}
      <ul class="en-q-list">${q.items.filter((it) => it.state === "pending" && it.choice !== "skip" && it.choice !== null).map((it) => `<li class="en-q-item"><span class="en-q-text">${esc(it.text)}</span>${gotHtml(it)}
        <span class="en-q-st">${esc(Number.isInteger(it.choice) ? t("entryRowN", { n: excelRow(it.choice) }) : t("entryQNewOpt"))}</span></li>`).join("")}</ul>
    </div>`;
    // główny przycisk: kolejna runda, dopóki są nietknięte; potem „Zakończ”
    bar.innerHTML = `<button class="btn ghost en-q-walk" id="enQAfterWalk" type="button" ${k ? "" : "disabled"}>${esc(t("entryQAfterWalk", { n: k }))}</button>
      ${more ? `<button class="btn${left ? "" : " ghost"}" id="enQAfterNext" type="button">${esc(t("entryQAfterNext"))}</button>` : ""}
      <button class="btn${left ? " ghost" : ""}" id="enQAfterEnd" type="button">${esc(t("entryQCancel"))}</button>`;
    // „po kolei” uzupełnia resztę zwykłymi polami (smart już wpisał swoje)
    bar.querySelector("#enQAfterWalk").addEventListener("click", () => { q.action = "fields"; q.mode = "walk"; nextQueueItem(0); });
    bar.querySelector("#enQAfterNext")?.addEventListener("click", () => { ui.step = "queue"; render(); persistNow(); });
    bar.querySelector("#enQAfterEnd").addEventListener("click", () => finishQueue());
    /** @type {HTMLElement} */ (bar.querySelector(left ? "#enQAfterNext" : "#enQAfterEnd")).focus();
  }

  async function doCommitQueue() {
    if (committing) return;
    committing = true;
    try {
      if (!targetsOk()) return;
      const q = ui.queue;
      const qi = queueInput();
      // decyzje smart liczone jeszcze raz na świeżych danych — inne niż w podglądzie = „stale”, nic nie piszemy
      if (qi.meta && JSON.stringify(qi.meta) !== JSON.stringify(ui.queueMeta)) { toast(t("entryStale"), "warning"); render(); return; }
      if (unseenNote(reviewedDate())) { render(); return; }
      const res = await swbEntry.commitMany({ ...qi.input, overwriteAll: q.ow, expect: ui.queuePlan ? ui.queuePlan.expect : null });
      if (!res.ok && res.reason !== "write-failed") {
        if (res.reason === "stale") { toast(t("entryStale"), "warning"); dropConsent(); }
        else if (res.reason === "busy") toast(t("undoWaitFile"), "info");
        else if (res.reason === "guard") toast(t("entryNeedEdit"), "warning");
        render();
        return;
      }
      if (res.reason === "write-failed") toast(t("entryWriteFailed", { n: res.failed.map((f) => excelRow(f.rowIndex0)).join(", ") }), "error");
      ui.logGroup = (ui.logGroup || 0) + 1;
      res.rows.forEach((r) => logWritten(r.rowIndex0));
      ui.profiles.clear();
      settleKeptDate();
      wrote(res.rows.map((r) => r.rowIndex0));
      const same = qi.input.items.length - res.rows.length; // wiersze, które już miały te wartości
      const prevGot = q.items.map((it) => it.got), prevState = q.items.map((it) => it.state);
      let done = [];
      const card = swbEntry.lastCard();
      // cofnięta runda: kolejka jak przed nią (znaczki „wpisano”, pominięte wracają)
      trackCard(card, (off) => {
        if (ui.queue !== q) return;
        if (!off) q.items.forEach((it, i) => { it.got = done[i].got; if (it.state === "pending") it.state = done[i].state; it.pick = done[i].pick; }); // ponowiona: znaczki jak po zapisie
        else q.items.forEach((it, i) => { it.got = prevGot[i]; if (it.state === "skipped" && prevState[i] === "pending") it.state = "pending"; it.pick = it.state === "pending" && !it.got; });
        if (ui.step === "queueAfter") ui.step = "queue";
        if (ui.open && !ui.target) render();
      });
      toast(same > 0 ? tn("entryQDoneAllSame", res.rows.length, { same }) : tn("entryQDoneAll", res.rows.length), "success", {
        action: t("entryDoneUndo"),
        onAction: () => {
          toast(t(swbEntry.undoCard(card) ? "entryUndone" : "entryUndoGone"), "info");
        },
      });
      // Kolejka zostaje: do wyboru „Zakończ” (jak dawniej) albo „po kolei” przez TE SAME wiersze, żeby dopisać
      // to, co różne — bez wpisywania listy od nowa. Wspólne już są w arkuszu, więc nie podsuwamy ich drugi raz.
      const series = new Set(qi.input.items.map((x) => x.rowIndex0));
      // zaznaczone, a niewpisane (np. smart „pomiń”) — pominięte; niezaznaczone czekają na „po kolei”
      q.items.forEach((it) => { if (it.state === "pending" && picked(it) && !series.has(it.choice)) it.state = "skipped"; });
      const gotCols = (fields) => Object.keys(fields || {}).filter((c) => String(fields[c] ?? "").trim()).map((c) => headers()[Number(c)]);
      const gotOf = new Map(qi.input.items.map((x) => [x.rowIndex0, Object.keys(x.fields).length ? gotCols(x.fields) : [t("entryQGotNote")]]));
      q.items.forEach((it) => {
        const g = Number.isInteger(it.choice) ? gotOf.get(it.choice) : null;
        if (g) it.got = [...new Set([...(it.got || []), ...g])];
        it.pick = it.state === "pending" && !it.got; // kolejna runda: zaznaczone tylko nietknięte
        it.resolve = undefined; it.cycle = undefined; it.vals = {};
      });
      done = q.items.map((it) => ({ got: it.got, state: it.state, pick: it.pick }));
      // akcja smart (Zdaj/Wydaj) i data zostają na kolejną rundę; „po kolei” przełącza na zwykłe pola
      q.common = {}; q.mode = null; q.pos = -1; q.series = series.size;
      ui.target = null; ui.query = "";
      ui.step = "queueAfter";
      persist({ draft: false });
      render();
      drawPanel();
    } finally { committing = false; }
  }

  // ── Otwieranie / zamykanie ──
  function setInert(on) {
    document.querySelectorAll(".app, .hero-overlay").forEach((el) => { if (on) el.setAttribute("inert", ""); else el.removeAttribute("inert"); });
  }
  async function requestWake() {
    try { if ("wakeLock" in navigator) { wakeLock = await navigator.wakeLock.request("screen"); wakeLock.addEventListener("release", () => { wakeLock = null; }); } } catch { /* ekran może zgasnąć */ }
  }

  async function open() {
    if (ui.open) return true;
    if (typeof workbook === "undefined" || !workbook || !currentSheetName || typeof currentDisplayModel === "undefined" || !currentDisplayModel) { toast(t("entryNoData"), "warning"); return false; }
    if (typeof swbIsEditMode === "function" && !swbIsEditMode()) { toast(t("entryNeedEdit"), "warning"); return false; }
    if (currentDisplayModel.mode !== "wide") { toast(t("entryNeedWide"), "warning"); return false; }
    if (typeof swbRowGrow !== "undefined" && swbRowGrow.filtered()) {
      const ans = await appDialog({
        title: t("entryFilterTitle"), message: t("entryFilterMsg"),
        actions: [{ label: t("entryFilterClear"), value: "clear", kind: "primary" }, { label: t("entryCancel"), value: null, kind: "secondary" }],
      });
      if (ans !== "clear") return false;
      resetFilterInputs();
      if (typeof quickSearchEl !== "undefined" && quickSearchEl) quickSearchEl.value = "";
      applyQuickSearch();
      if (swbRowGrow.filtered()) { toast(t("entryFilterStill"), "warning"); return false; }
    }
    if (typeof swbSheetOpsUi !== "undefined" && swbSheetOpsUi.isBusy()) { toast(t("undoWaitFile"), "info"); return false; }
    ui.returnFocus = document.activeElement;
    ui.profiles.clear();
    telling = null;
    if (ui.wb !== workbook) { ui.sessionLog = []; ui.logCards.clear(); } // inny plik (albo inna jego wersja): tamtych wpisów tu nie ma
    if (ui.scope !== scopeKey()) {
      if (ui.scope) ui.live.set(ui.scope, { queue: ui.queue || ui.queueDraft, wb: ui.wb, ops: ui.ops, at: ui.at });
      ui.target = null; ui.fields = {}; ui.step = 1; ui.queue = null; ui.sessionLog = []; ui.smart = null; ui.rebind = null;
      ui.scope = scopeKey(); ui.sheet = currentSheetName;
      restore();
      ui.keyCol = Number.isInteger(ui.keyColSaved) ? ui.keyColSaved : defaultKeyCol();
      if (ui.fresh === "") ui.fresh = settingsSig(settingsNow());
    }
    if (ui.rebind) { ui.rebind = null; ui.query = ""; } // „Wybierz wiersz” sprzed wyjścia: następny numer to może być już inna kartka
    dropConsent();
    sync();
    ui.open = true;
    ui.step = ui.queue ? (ui.queue.mode && ui.target ? ui.step : "queue") : (ui.target ? ui.step : 1);
    overlay.dataset.font = String(ui.font);
    shell();
    overlay.classList.remove("hidden");
    document.body.classList.add("en-active");
    setInert(true);
    requestWake();
    dayTimer = setInterval(dayTick, 20000); // nie jeden budzik na północ: uśpiony Mac by go przespał
    // dymki stoją nad dolnym paskiem, a ten w kolejce ma na telefonie kilka rzędów przycisków
    const bar = /** @type {HTMLElement} */ (overlay.querySelector("#enBar"));
    // dymek sprzed otwarcia stał na telefonie u góry i układał się w dół: tu miejsce jest nad paskiem, więc układamy stos od nowa
    new ResizeObserver(() => { document.body.style.setProperty("--en-bar", `${bar.offsetHeight}px`); layoutToasts(); }).observe(bar);
    ui.panel = null;
    secret.tell();
    render();
    if (typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") swbSessionResume.saveActiveSession();
    return true;
  }

  function close() {
    if (!ui.open) return;
    destroySuggests();
    clearInterval(dayTimer);
    ui.open = false;
    overlay.classList.add("hidden");
    document.body.classList.remove("en-active");
    layoutToasts();
    swbEntry.showTable();
    setInert(false);
    try { wakeLock?.release?.(); } catch { /* ignore */ }
    wakeLock = null;
    const back = ui.returnFocus;
    ui.returnFocus = null;
    persistNow();
    if (typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") swbSessionResume.saveActiveSession();
    if (back && document.contains(back) && back.getClientRects().length) back.focus();
    else if (document.body.classList.contains("rb-on")) document.getElementById("rbModeBtn")?.focus(); // wstążka: Wpisywanie w menu trybu
    else document.getElementById("moreMenuBtn")?.focus();
    // raz na sesję: kartki są w aplikacji, plik trzeba jeszcze zapisać
    const count = logged().length;
    if (!ui.reminded && count && typeof hasUnsavedChanges !== "undefined" && hasUnsavedChanges) {
      ui.reminded = true;
      toast(t("entryUnsaved"), "info", typeof swbSetChangedOnly === "function" ? { action: t("changedShowAction"), onAction: () => swbSetChangedOnly("all") } : undefined);
    } else if (count && typeof swbSetChangedOnly === "function" && count !== ui.announcedLog) {
      // kolejne wyjście z wpisanymi kartkami: sam skrót do zmienionych wierszy (Mateusz 2026-11-20)
      toast(t("changedAfterEntry"), "info", { action: t("changedShowAction"), onAction: () => swbSetChangedOnly("all") });
    }
    ui.announcedLog = count;
  }

  // Plik wczytany od nowa po operacji na arkuszu (sheet-ops-ui.js reopen): ops = przesunięcia wierszy i kolumn.
  // before = skoroszyt sprzed operacji — inny niż nasz oznacza, że numery i tak trzeba sprawdzić po treści.
  swbEntry.moved = (before, sheet, ops, renamed) => {
    if (renamed) {
      const store = loadStore(), from = scopeKey(renamed), to = scopeKey(sheet);
      if (store.scopes[from]) { store.scopes[to] = store.scopes[from]; delete store.scopes[from]; secret.forget(from); saveStore(store); }
      if (ui.scope === from) { ui.scope = to; ui.sheet = sheet; }
      ui.live.delete(from); ui.live.delete(to); // pod nową nazwą przesunięć nie śledziliśmy: sprawdzimy po treści
    }
    ui.live.forEach((x, scope) => {
      if (x.wb !== before) return;
      x.wb = workbook;
      if (scope === scopeKey(sheet)) x.ops.push(...(ops || []));
    });
    if (written.wb === before) {
      written.wb = workbook;
      written.list.forEach((x) => {
        if (x.sheet === renamed) x.sheet = sheet;
        if (x.sheet !== sheet) return;
        if (x.rowIndex0 >= 0) x.rowIndex0 = swbShiftIndex(x.rowIndex0, "row", ops || []);
        const c = swbShiftIndex(currentStartCol + x.col, "col", ops || []); // przesunięcia liczą od kolumny A
        x.col = c >= 0 ? c - currentStartCol : 0; // kolumny już nie ma: wiersz jest ten, więc pokazujemy jego początek
      });
    }
    if (!ui.scope || ui.wb !== before) return;
    ui.wb = workbook;
    if (ui.sheet === sheet) ui.ops.push(...(ops || []));
    if (ui.open) { dropConsent(); render(); }
  };

  // Klawisze: Esc i Ctrl/⌘+Enter tu; reszta zostaje w karcie (nie dochodzi do tabeli i Cofnij).
  document.addEventListener("keydown", (e) => {
    if (!ui.open) return;
    if (document.querySelector(".modal.app-dialog:not(.hidden)")) return; // okno nad kartą obsługuje się samo
    if (e.key === "Escape") {
      e.preventDefault(); e.stopPropagation();
      // najpierw zamyka się lista podpowiedzi pod polem, dopiero drugie Esc — karta
      const open = document.querySelectorAll(".cell-suggest:not(.hidden)");
      if (open.length) { open.forEach((b) => b.classList.add("hidden")); return; }
      if (ui.panel) { togglePanel(ui.panel); /** @type {HTMLElement | null} */ (overlay.querySelector("#enSettingsBtn"))?.focus(); return; }
      close(); return;
    }
    if (e.key === "Enter" && swbMod(e)) {
      e.preventDefault(); e.stopPropagation();
      if (ui.step === 2) toReview();
      else if (ui.step === 3) { const b = /** @type {HTMLButtonElement | null} */ (overlay.querySelector("#enCommitBtn")); if (b && !b.disabled) doCommit(); }
      else if (ui.step === "queueReview") { const b = /** @type {HTMLButtonElement | null} */ (overlay.querySelector("#enCommitBtn")); if (b && !b.disabled) doCommitQueue(); }
    }
  }, true);
  overlay.addEventListener("keydown", (e) => e.stopPropagation());
  // Stuknięcie obok zamyka listę podpowiedzi — na dotyku pole nie traci wtedy fokusu i lista zasłaniała kartę
  overlay.addEventListener("pointerdown", (e) => {
    if (e.target !== document.activeElement) document.querySelectorAll(".cell-suggest:not(.hidden)").forEach((b) => b.classList.add("hidden"));
  }, true);
  document.addEventListener("visibilitychange", () => {
    if (!ui.open) return;
    if (document.visibilityState === "hidden") persistNow(); // iOS potrafi zamknąć aplikację w tle bez ostrzeżenia
    else { dayTick(); if (!wakeLock) requestWake(); }
  });
  // wpisane po północy w sylwestra ma już nowy rok, a to, co stało na kartce wcześniej, stary
  overlay.addEventListener("input", () => { if (current()) freezeYears(); }, true);
  window.addEventListener("pagehide", () => { if (ui.open) persistNow(); });
  if (btn) btn.addEventListener("click", () => {
    open();
  });

  // Stan i haki dla Task 4 (pamięć) i testów.
  swbEntry.open = open;
  swbEntry.close = close;
  swbEntry.ui = ui;

  swbEntry.countWords = countWords;
  swbEntry.state = () => ({
    queue: ui.queue ? { items: ui.queue.items.map((x) => ({ text: x.text, status: x.status, choice: x.choice, state: x.state, pick: x.pick !== false, got: x.got ? x.got.slice() : null })), pos: ui.queue.pos, mode: ui.queue.mode, action: ui.queue.action, common: { ...ui.queue.common } } : null,
    open: ui.open, step: ui.step, target: ui.target ? { ...ui.target } : null, drafts: ui.drafts.map((d) => ({ ...d })), fields: { ...ui.fields },
    pinned: [...ui.pinned], keyCol: ui.keyCol, options: { ...ui.options }, sessionLog: ui.sessionLog.map((x) => ({ ...x })),
    fieldOrder: ui.fieldOrder.slice(), selected: [...ui.selected], notes: { ...ui.notes },
  });
  // Wejście programowe kolejki (przyszły skan stosu kart): lista tekstów → ekran kolejki.
  swbEntry.fillQueue = (texts) => {
    const seen = new Set();
    const items = [];
    const dupes = [];
    (texts || []).map((x) => String(x ?? "").trim()).filter(Boolean).forEach((x) => { const k = C.fold(x); if (seen.has(k)) dupes.push(x); else { seen.add(k); items.push(x); } });
    if (!items.length || !ui.open) return false;
    openQueue({ items, dupes });
    return true;
  };
  // fill() z silnika + przejście do kroku 2 (wejście programowe, np. przyszły skan karty)
  const engineFill = swbEntry.fill;
  swbEntry.fill = (input) => {
    const res = engineFill(input);
    if (input && input.target) {
      ui.target = input.target.newRow ? { newRow: true } : aimAt(input.target.rowIndex0);
      ui.fields = { ...((input && input.fields) || {}) };
      ui.overwrite = new Set();
      ui.step = 2;
      if (ui.open) render();
    }
    return res;
  };
})();

window.__entry = swbEntry;
