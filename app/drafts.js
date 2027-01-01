// @ts-check
// drafts.js — automatyczny szkic niezapisanej pracy + odzyskiwanie po zamknięciu aplikacji.
// Przeniesione z Documents Workbench (2026-10-01), ten sam model, inne „co zapisać”.
//
// iOS / Android potrafią zamknąć aplikację w tle (brak pamięci) bez żadnego zdarzenia
// „zamykam się”; na komputerze — awaria przeglądarki, prąd, restart. Wtedy niezapisane
// zmiany przepadały. Tu: szkic w IndexedDB (tylko na tym urządzeniu), przy następnym
// otwarciu karta „Niezapisana praca … [Przywróć] [Odrzuć]” na ekranie startowym.
//
// Co i kiedy:
//   - bajty pliku (originalFileBytes) — tylko gdy się zmieniły (otwarcie pliku),
//   - zmienione komórki (pendingEdits — to samo, co trafia do zapisu) + otwarty arkusz —
//     małe, ~1,5 s po zmianie i NATYCHMIAST przy przejściu w tło (visibilitychange/pagehide).
// Szkic znika: po zapisie, po „Odrzuć”, po otwarciu innego pliku (aplikacja pyta o porzucenie
// zmian), gdy nie ma już żadnej zmienionej komórki, i sam po 7 dniach. Każde okno/karta ma
// własny szkic; żyjące okna odpowiadają na BroadcastChannel i nie są pokazywane jako zgubiona
// praca. Uchwyt pliku (Chrome/Edge) też trafia do szkicu — chyba że oryginał na dysku zmienił
// się od czasu szkicu (wtedy „Zapisz” utworzy kopię).
//
// Plik z hasłem (office-password.js): bajty i całe `data` (zmiany, arkusz, widok) leżą zaszyfrowane tym samym hasłem,
// jawne są tylko nazwa, czas i liczba zmian. „Przywróć” pyta o hasło. Gdy szyfrowanie zawiedzie, szkicu nie ma.

const DRAFT_DB = "swb-drafts";
const DRAFT_STORE = "drafts"; // opis + zmienione komórki (małe, zapisywane często)
const DRAFT_BYTES = "bytes"; // bajty pliku (duże, zapisywane tylko gdy się zmieniły)
const DRAFT_MAX_AGE_MS = 7 * 24 * 60 * 60 * 1000; // prośba Mateusza: 7 dni
const DRAFT_DEBOUNCE_MS = 1500;
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const swbDrafts = (() => {
  let sessionId = newDraftId();
  let timer = 0;
  /** @type {Promise<any> | null} */
  let saving = null;
  /** @type {Uint8Array | null} */
  let storedBytes = null;
  /** @type {{ size: number, lastModified: number } | null} */
  let stamp = null; // { size, lastModified } oryginału na dysku, gdy szkic powstał
  let persistAsked = false;
  let entryInDraft = false;
  let sealing = 0; // numer ostatniego szyfrowanego szkicu: starszy, który skończył się później, nie może go nadpisać
  let sealWarned = 0;
  let failed = false; // ostatni szkic się nie zapisał
  let suspended = 0; // >0 = trwa przywracanie (handleFile nie kasuje szkicu)
  const channel = typeof BroadcastChannel === "function" ? new BroadcastChannel("swb-drafts") : null;

  function newDraftId() {
    return `s${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  }
  function editCount(edits) {
    return Object.values(edits || {}).reduce((n, cells) => n + Object.keys(cells || {}).length, 0);
  }

  // ── IndexedDB ──────────────────────────────────────────────────────────────
  /** @type {Promise<any> | null} */
  let dbPromise = null;
  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (typeof indexedDB === "undefined") { reject(new Error("no indexedDB")); return; }
        const req = indexedDB.open(DRAFT_DB, 1);
        req.onupgradeneeded = () => {
          req.result.createObjectStore(DRAFT_STORE, { keyPath: "id" });
          req.result.createObjectStore(DRAFT_BYTES);
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      }).catch((e) => { dbPromise = null; throw e; });
    }
    return dbPromise;
  }
  async function tx(mode, fn) {
    const d = await db();
    return new Promise((resolve, reject) => {
      const t = d.transaction([DRAFT_STORE, DRAFT_BYTES], mode);
      let result;
      Promise.resolve(fn(t.objectStore(DRAFT_STORE), t.objectStore(DRAFT_BYTES))).then((r) => { result = r; });
      t.oncomplete = () => resolve(result);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error);
    });
  }
  const reqP = (r) => new Promise((resolve, reject) => { r.onsuccess = () => resolve(r.result); r.onerror = () => reject(r.error); });
  const getRec = (id) => tx("readonly", async (s, b) => {
    const rec = await reqP(s.get(id));
    if (rec) rec.bytes = await reqP(b.get(id));
    return rec;
  });
  const allRecs = () => tx("readonly", (s) => reqP(s.getAll()));
  const delRec = (id) => tx("readwrite", (s, b) => { s.delete(id); b.delete(id); }).catch(() => {});

  /** @type {{ wb: any, seq: number, data: any } | null} */
  let restoring = null; // „Przywróć” w toku: arkusz jeszcze się wczytuje

  // ── zapis szkicu ───────────────────────────────────────────────────────────
  async function writeNow(leaving = document.visibilityState === "hidden") {
    clearTimeout(timer);
    timer = 0;
    failed = false;
    if (!originalFileBytes || !workbook) return;
    let withEntry = null; // edycje razem z niedokończonym wpisem w komórce (ui-controls.js)
    if (leaving) try { withEntry = swbOpenEntryEdits(); } catch (e) { console.error("Szkic bez otwartego wpisu", e); } // reszta zmian i tak idzie do szkicu
    if (withEntry) entryInDraft = true;
    if (!hasUnsavedChanges && !withEntry) return;
    const count = editCount(withEntry || pendingEdits) + (typeof swbLayoutEdit !== "undefined" ? swbLayoutEdit.count() : 0);
    if (!count && !swbStructureDirty && !swbSavedOver) { sealing++; await delRec(sessionId); storedBytes = null; return; } // np. cofnięte do stanu z pliku
    const bytes = originalFileBytes;
    const password = swbFilePassword;
    const wb = workbook;
    const id = sessionId;
    if (!stamp && currentFileHandle) {
      try { const f = await currentFileHandle.getFile(); stamp = { size: f.size, lastModified: f.lastModified }; } catch (_) { /* brak zgody — bez odcisku */ }
      if (workbook !== wb) return; // w tym czasie otwarto inny plik: jego danych nie wolno zapisać pod tym szkicem
    }
    // szukanie, filtry i sortowanie otwartego arkusza; błąd widoku nie może zabrać szkicu
    let view = null;
    try { view = structuredClone(swbViews.get(currentSheetName)); } catch (_) { /* szkic bez widoku */ }
    // „Przywróć” dopiero wczytuje arkusz: jego nazwa i widok są na razie tylko w poprzednim szkicu
    const wait = restoring && restoring.wb === workbook && sheetViewSeq < restoring.seq ? restoring.data : null;
    if (!wait) restoring = null;
    const savedHandle = currentFileHandle || (typeof swbPendingFileHandle !== "undefined" ? swbPendingFileHandle : null);
    const savedStamp = stamp || (typeof swbPendingFileStamp !== "undefined" ? swbPendingFileStamp : null);
    /** @type {any} */
    const rec = {
      id, fileName: currentFileName || "arkusz.xlsx", savedAt: Date.now(), stamp: savedStamp,
      // + wiersz nagłówka: bez tego arkusz po odzyskaniu wczytałby się z nagłówkiem w 1. wierszu
      data: {
        view, edits: withEntry || pendingEdits, layout: pendingLayout, sheet: currentSheetName || "", changes: count,
        isNew: currentFileIsNew, headerRow: headerRowEl?.value || "", autoHeader: !!autoHeaderRowEl?.checked,
        ...(wait && { view: wait.view, sheet: wait.sheet, headerRow: wait.headerRow, autoHeader: wait.autoHeader }),
        // anonimizacja „w miejscu” bez zapisu: po odzyskaniu zapis dalej czyści ślady
        anon: typeof swbAnon !== "undefined" ? swbAnon.draftState() : null,
      },
      handle: savedHandle,
    };
    const writeBytes = storedBytes !== bytes;
    let fileBytes = bytes;
    if (password !== null) {
      const job = ++sealing;
      const plain = swbPackData(rec.data); // od razu: zmiany w trakcie szyfrowania należą do następnego szkicu
      rec.data = { changes: count };
      try {
        rec.locked = await swbSeal(plain, password);
        if (writeBytes) fileBytes = await swbSeal(bytes, password);
      } catch (e) {
        log(`Szkic niezapisany, szyfrowanie nie powiodło się: ${e?.message || e}`, "warning");
        if (sealWarned !== swbFileId) toast(t("passwordDraftFailed"), "warning");
        sealWarned = swbFileId;
        if (job === sealing) failed = true;
        return;
      }
      if (job !== sealing) return; // nowszy szkic, zapis pliku albo inny plik
    }
    try {
      await tx("readwrite", (s, b) => {
        if (writeBytes) b.put(fileBytes, id);
        try { s.put(rec); } catch (_) { s.put({ ...rec, handle: null }); } // uchwytu nie da się zapisać — bez niego
      });
      storedBytes = bytes;
      if (!persistAsked) {
        persistAsked = true;
        navigator.storage?.persisted?.().then((p) => { if (!p) navigator.storage.persist?.(); }).catch(() => {});
      }
    } catch (e) {
      failed = true;
      if (typeof log === "function") log(`Szkic niezapisany: ${e?.message || e}`, "warning");
    }
  }

  // Dwa zapisy szkicu mogą trwać naraz (szyfrowanie). Czekanie na `saving` ma objąć oba, a nie skończyć się z pierwszym.
  function track(/** @type {Promise<any>} */ write) {
    const all = Promise.all([saving, write]).finally(() => { if (saving === all) saving = null; });
    saving = all;
  }
  function save(delay = DRAFT_DEBOUNCE_MS) {
    if (suspended) return;
    clearTimeout(timer);
    timer = setTimeout(() => track(writeNow()), delay);
  }
  function saveImmediately() {
    if (suspended) return;
    track(writeNow(true));
  }
  // Pole w komórce zamknięte: szkic zapisany w tle może mieć wpis porzucony przez Esc.
  function entryClosed() {
    if (!entryInDraft) return;
    entryInDraft = false;
    if (hasUnsavedChanges) save(); else dropOwn();
  }
  async function dropOwn() {
    const id = sessionId; // po otwarciu innego pliku sesja dostaje nowy numer, zanim skończy się czekanie
    clearTimeout(timer);
    timer = 0;
    sealing++;
    if (saving) await saving.catch(() => {});
    storedBytes = null;
    stamp = null;
    await delRec(id);
  }

  // ── odzyskiwanie ───────────────────────────────────────────────────────────
  function aliveIds(timeoutMs = 250) {
    if (!channel) return Promise.resolve(new Set());
    const ids = new Set();
    const onMsg = (e) => { if (e.data?.type === "alive" && e.data.id) ids.add(e.data.id); };
    channel.addEventListener("message", onMsg);
    channel.postMessage({ type: "who" });
    return new Promise((r) => setTimeout(() => { channel.removeEventListener("message", onMsg); r(ids); }, timeoutMs));
  }
  channel?.addEventListener("message", (e) => {
    const resuming = typeof swbSessionResume !== "undefined" && typeof swbSessionResume._isAutoResuming === "function" && swbSessionResume._isAutoResuming();
    if (e.data?.type === "who" && (workbook || resuming)) channel.postMessage({ type: "alive", id: sessionId });
  });

  /** @param {Set<string> | null} [precomputedAlive] */
  async function recoverable(precomputedAlive = null) {
    let recs;
    try { recs = await allRecs(); } catch (_) { return []; }
    const now = Date.now();
    const expired = recs.filter((r) => !r.savedAt || now - r.savedAt > DRAFT_MAX_AGE_MS);
    expired.forEach((r) => delRec(r.id));
    const alive = precomputedAlive instanceof Set ? precomputedAlive : await aliveIds();
    return recs
      .filter((r) => !expired.includes(r) && r.id !== sessionId && !alive.has(r.id))
      .sort((a, b) => b.savedAt - a.savedAt);
  }

  // Zmienione komórki z powrotem do skoroszytu — tak samo jak updateSheetCell (styl i format zostają).
  function applyEdits(edits) {
    Object.entries(edits || {}).forEach(([sheetName, cells]) => {
      const sheet = workbook?.Sheets[sheetName];
      if (!sheet) return;
      const applyValue = (ref, p) => {
        if (p === null || (p && p.clear)) {
          const prev = sheet[ref];
          if (prev && prev.c) sheet[ref] = { t: "z", c: prev.c }; // notatka z pliku zostaje
          else delete sheet[ref];
          return;
        }
        // nowa komórka (nowy wiersz pod danymi, row-grow.js): wygląd wiersza nad nią wraca z indeksem stylu
        if (p && Number.isInteger(p.xf) && typeof currentStyleIndexMap !== "undefined" && currentStyleIndexMap) {
          const styles = currentStyleIndexMap.get(sheetName) || new Map();
          currentStyleIndexMap.set(sheetName, styles);
          if (!styles.has(ref)) styles.set(ref, p.xf);
        }
        if (p && !("t" in p)) { // sam format — wartość z pliku zostaje (nakłada go cfmtOverlayRows)
          if (sheet[ref] && p.fmt && "numFmt" in p.fmt) sheet[ref].z = p.fmt.numFmt;
          return;
        }
        const prev = sheet[ref];
        const cell = p.t === "e" ? { v: p.err, t: "e", w: p.err } : { v: p.v, t: p.t };
        if (p.f) cell.f = p.f; // formuła wpisana w aplikacji (formula-calc.js)
        if (p.f && (p.v === null || p.v === undefined) && p.t !== "e") { cell.t = "s"; cell.v = ""; cell.w = t("formulaExcelWillCalc"); }
        if (p.f && typeof swbFormulaIsSpill === "function" && swbFormulaIsSpill(p.f)) cell.F = `${ref}:${ref}`; // lista rozleje się przy przeliczeniu
        if (prev && prev.s) cell.s = prev.s;
        if (prev && prev.z) cell.z = prev.z;
        if (prev && prev.c) cell.c = prev.c;
        if (p.fmt && "numFmt" in p.fmt) cell.z = p.fmt.numFmt;
        // wynik formuły leży w szkicu jako liczba w systemie dat pliku; w komórce daty ma znów być datą
        if (p.f && typeof p.v === "number" && fcIsDateFormat(cell.z)) fcStore(cell, p.v + (fcIs1904() && !fcDurationShift(cell.z) ? 1462 : 0));
        sheet[ref] = cell;
      };
      Object.entries(cells || {}).forEach(([ref, p]) => {
        applyValue(ref, p);
        // notatka dodana/zmieniona/usunięta w aplikacji (cell-notes.js)
        if (p && "note" in p && typeof swbNotesApplyToCell === "function") swbNotesApplyToCell(sheet, ref, p.note);
      });
    });
    // to, co pójdzie do zapisu — obiekty prosto ze szkicu (IndexedDB zachowuje daty)
    pendingEdits = {};
    Object.entries(edits || {}).forEach(([sn, cells]) => { Object.assign(pendingSheetEdits(sn), cells); });
    if (typeof bumpSheetDataStamp === "function") bumpSheetDataStamp();
    // formuły zależne od przywróconych komórek: indeks od nowa i pełne przeliczenie
    if (typeof swbFormulaReindex === "function") swbFormulaReindex();
  }

  async function restore(id, opts = {}) {
    const autoResume = !!opts.autoResume;
    const silent = !!opts.silent;
    /** @type {AbortSignal} */
    let signal = opts.signal || swbOpenStart();
    const cancelled = () => signal.aborted || !!(opts && typeof opts.isCancelled === "function" && opts.isCancelled());
    const rec = await swbWithin(getRec(id), SWB_OPEN_LIMITS.store, signal).catch((e) => { if (signal.aborted) return null; throw e; });
    if (cancelled()) return false;
    if (!rec?.bytes) { if (!silent) toast(t("draftGone"), "info"); renderRecovery(); return false; }
    if (rec.locked && autoResume) return false; // plik z hasłem nigdy nie wznawia się bez podania hasła
    const bytes = rec.bytes instanceof Uint8Array ? rec.bytes : new Uint8Array(rec.bytes);
    if (autoResume && bytes.byteLength > 30 * 1024 * 1024) return false; // duży szkic zostaje na karcie „Przywróć”
    if (!(await ensureXlsxLibs(!autoResume, signal))) { renderRecovery(); return false; }
    if (cancelled()) return false;
    let password;
    if (rec.locked) {
      const opened = await swbAskPassword(t("draftPasswordAsk", { name: rec.fileName }), (pw) => swbOfficeCrypt.run("decrypt", rec.locked, pw));
      if (!opened) { renderRecovery(); return false; } // szkic zostaje na liście
      signal = swbOpenStart(); // hasło podane teraz: ostatnia decyzja, nawet gdy pod oknem otworzył się inny plik (o niezapisane zmiany pytamy niżej)
      password = opened.password;
      rec.data = swbUnpackData(opened.value);
    }
    let handle = null;
    if (rec.handle) {
      try {
        const permPromise = autoResume
          ? (typeof rec.handle.queryPermission === "function" ? rec.handle.queryPermission({ mode: "readwrite" }) : Promise.resolve("prompt"))
          : (typeof rec.handle.requestPermission === "function" ? rec.handle.requestPermission({ mode: "readwrite" }) : Promise.resolve("prompt"));
        const perm = autoResume ? await swbWithin(permPromise, 3000, signal) : await permPromise;
        if (cancelled()) return false;
        if (perm === "granted") {
          const f = await swbWithin(rec.handle.getFile(), autoResume ? 3000 : SWB_OPEN_LIMITS.recent, signal);
          if (cancelled()) return false;
          if (rec.stamp && (f.size !== rec.stamp.size || f.lastModified !== rec.stamp.lastModified)) toast(t("draftOriginalChanged", { name: rec.fileName }), "warning");
          else handle = rec.handle;
        }
      } catch (_) { handle = null; }
    }
    if (cancelled()) return false;
    // W czasie pytania o hasło albo o zgodę na plik mógł się otworzyć inny plik, a niżej pytanie o jego zmiany jest wyłączone.
    if (id !== sessionId && !(await confirmDiscardChanges())) { renderRecovery(); return false; }
    if (cancelled()) return false;
    const keepHandle = autoResume && !handle && rec.handle ? rec.handle : null;
    const keepStamp = keepHandle && rec.stamp ? rec.stamp : null;
    const fileOpts = rec.stamp?.lastModified ? { type: XLSX_MIME, lastModified: rec.stamp.lastModified } : { type: XLSX_MIME };
    suspended++;
    try {
      if (!(await handleFile(new File([bytes], rec.fileName, fileOpts), handle, { signal, isNew: !!rec.data?.isNew, password, fromAutoResume: autoResume, keepHandle, keepStamp }))) return false;
      applyEdits(rec.data?.edits);
      if (rec.data?.layout && typeof swbLayoutEdit !== "undefined") swbLayoutEdit.restoreAll(rec.data.layout);
      if (rec.data?.anon && typeof swbAnon !== "undefined") swbAnon.restoreDraftState(rec.data.anon);
    } finally { suspended--; }
    sessionId = rec.id;
    storedBytes = null;
    stamp = handle ? rec.stamp : keepStamp;
    swbStructureDirty = true; // szkic mógł zawierać zmiany arkuszy (sheet-ops-ui.js) — są w bajtach, nie w edycjach
    setDirtyState(true);
    // otwarty wtedy arkusz — od razu z powrotem w tabeli
    const sheetName = rec.data?.sheet;
    if (sheetName && workbook?.Sheets[sheetName] && sheetSelect) {
      sheetSelect.value = sheetName;
      if (autoHeaderRowEl && typeof rec.data.autoHeader === "boolean") autoHeaderRowEl.checked = rec.data.autoHeader;
      if (headerRowEl && rec.data.headerRow) headerRowEl.value = rec.data.headerRow;
      if (rec.data.view) swbViews.set(sheetName, rec.data.view); // starsze szkice go nie mają
      loadBtn?.click();
      restoring = { wb: workbook, seq: sheetLoadSeq, data: rec.data };
    }
    if (!silent) toast(t("draftRestored", { name: rec.fileName }), "success");
    saveImmediately();
    renderRecovery();
    return true;
  }

  // „Odrzuć” bez pytania (kontrakt UX: operacja odwracalna → dymek z „Cofnij”). Karta znika
  // od razu, a szkic kasujemy dopiero, gdy dymek zgaśnie bez „Cofnij” — do tego czasu leży
  // nietknięty w IndexedDB (zamknięcie karty w tej chwili = szkic zostaje, bezpieczniej).
  const pendingDiscard = new Map(); // id → timer
  function discard(id, name) {
    if (pendingDiscard.has(id)) return;
    const timer = setTimeout(() => { pendingDiscard.delete(id); delRec(id).catch(() => {}); }, 6500);
    pendingDiscard.set(id, timer);
    renderRecovery();
    toast(t("draftDiscarded", { name }), "info", {
      action: t("undoAction"),
      duration: 6000,
      onAction: () => {
        clearTimeout(pendingDiscard.get(id));
        pendingDiscard.delete(id);
        renderRecovery();
      },
    });
  }

  // ── karta na ekranie startowym ─────────────────────────────────────────────
  function when(ts) {
    const d = new Date(ts);
    const loc = (typeof I18N !== "undefined" && I18N[currentLang]?.locale) || "pl-PL";
    const time = d.toLocaleTimeString(loc, { hour: "2-digit", minute: "2-digit" });
    const today = new Date();
    const y = new Date(); y.setDate(today.getDate() - 1);
    if (d.toDateString() === today.toDateString()) return t("draftToday", { time });
    if (d.toDateString() === y.toDateString()) return t("draftYesterday", { time });
    return `${d.toLocaleDateString(loc, { day: "numeric", month: "long" })}, ${time}`;
  }

  let renderJob = 0;
  async function renderRecovery() {
    const job = ++renderJob;
    const host = document.getElementById("draftRecovery");
    if (!host) return;
    if (workbook) { host.replaceChildren(); host.hidden = true; return; }
    const recs = (await recoverable()).filter((r) => !pendingDiscard.has(r.id));
    if (job !== renderJob || workbook) return;
    host.replaceChildren();
    host.hidden = !recs.length;
    recs.slice(0, 5).forEach((r) => {
      const card = document.createElement("div");
      card.className = "draft-card";
      card.setAttribute("role", "group");
      const head = Object.assign(document.createElement("div"), { className: "draft-head", textContent: t("draftTitle") });
      const name = Object.assign(document.createElement("div"), { className: "draft-name", textContent: r.fileName });
      const n = r.data?.changes || 0;
      const meta = Object.assign(document.createElement("div"), {
        className: "draft-meta",
        textContent: [t("draftChangedAt", { when: when(r.savedAt) }), n ? t("draftChanges", { count: n }) : "", r.data?.sheet ? t("draftSheet", { sheet: r.data.sheet }) : ""].filter(Boolean).join(" · "),
      });
      const actions = Object.assign(document.createElement("div"), { className: "draft-actions" });
      const ok = Object.assign(document.createElement("button"), { type: "button", className: "btn primary", textContent: t("draftRestore") });
      ok.addEventListener("click", async () => {
        ok.disabled = true;
        try { await restore(r.id); } catch (e) { log(String(e?.message || e), "error"); toast(t("draftRestoreFailed"), "error", { details: e?.message }); ok.disabled = false; }
      });
      const no = Object.assign(document.createElement("button"), { type: "button", className: "btn ghost", textContent: t("draftDiscard") }); // w Sheet „btn” jest wypełniony
      no.addEventListener("click", () => discard(r.id, r.fileName));
      actions.append(ok, no);
      card.append(head, name, meta, actions);
      host.append(card);
    });
    if (recs.length) host.append(Object.assign(document.createElement("p"), { className: "draft-note", textContent: t("draftNote") }));
  }

  // ── podpięcie pod aplikację ────────────────────────────────────────────────
  function init() {
    const origSetDirty = window.setDirtyState;
    window.setDirtyState = function setDirtyStateDrafts(isDirty, ...rest) {
      const r = origSetDirty.call(this, isDirty, ...rest);
      if (isDirty) save();
      else if (!suspended) dropOwn(); // zapisane / nowy plik
      if (!suspended && typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") {
        swbSessionResume.saveActiveSession();
      }
      return r;
    };
    const origHandleFile = window.handleFile;
    window.handleFile = async function handleFileDrafts(...args) {
      const signal = args[2]?.signal; // przerwany: człowiek otwiera już inny plik, więc o ten nie pytamy
      const r = await swbSheetOpsUi.openFile(async () => !signal?.aborted && (!!suspended || await confirmDiscardChanges(signal)), () => origHandleFile.apply(this, args));
      // Stary szkic kasuje setDirtyState(false) z udanego otwarcia; uszkodzony plik nie może go zabrać.
      if (r && !suspended) sessionId = newDraftId();
      renderRecovery();
      return r;
    };
    // ostatnia chwila przed ewentualnym zabiciem karty przez system
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") saveImmediately(); });
    window.addEventListener("pagehide", saveImmediately);
    renderRecovery();
  }

  return { init, save, saveImmediately, applyEdits, entryClosed, renderRecovery, restore, recoverable, _id: () => sessionId, _aliveIds: aliveIds,
    /** Czeka na trwające zapisy szkicu. false = ostatni się nie udał, więc zmian w szkicu nie ma. */
    _flush: () => Promise.resolve(saving).then(() => !failed) };
})();

// Inny plik przy niezapisanych zmianach: pytamy (dawniej Sheet podmieniał plik bez słowa —
// zmienione komórki przepadały; Documents Workbench pytał od zawsze). Od 2026-11-07 własne
// okno „Zapisz / Nie zapisuj / Anuluj” zamiast systemowego OK/Anuluj.
/** @param {AbortSignal} [signal] przerwany zamyka okno jak „Anuluj” */
async function confirmDiscardChanges(signal) {
  if (!workbook || !hasUnsavedChanges) return true;
  return appResolveUnsaved({ title: t("openDiscardTitle"), message: t("openDiscardWarn"), signal });
}

document.addEventListener("DOMContentLoaded", () => swbDrafts.init());
