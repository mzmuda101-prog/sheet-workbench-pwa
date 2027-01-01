// @ts-check
// session-resume.js — ciche automatyczne wznowienie aktywnej sesji po ubiciu PWA w tle
// (iOS / Android, item 130) oraz „Wrócić do B234?” przy ponownym ręcznym otwarciu pliku.
//
// Zasady bezpieczeństwa:
//   - Plik chroniony hasłem (swbFilePassword !== null) NIGDY nie zapisuje hasła ani migawki
//     sesji (żadnych nazw arkuszy ani komórek w localStorage).
//   - Starszy porzucony szkic o tej samej nazwie NIGDY nie wypiera nowszej zapisanej wersji
//     (dopasowanie szkicu wyłącznie po dokładnym draftId, nigdy po samej nazwie pliku).
//   - Bezpiecznik anty-pętlowy (SWB_RESUME_GUARD_KEY) ma właściciela (winId + token) oraz
//     blokadę Web Locks, więc drugie okno nie zdejmuje cudzego guarda ani nie przejmuje szkicu.
//   - Świadome „Wróć do plików” czyści migawkę i blokuje ponowny zapis podczas przeładowania.

const SWB_SESSIONS_KEY = "swb-sessions-v1";
const SWB_SESSIONS_MAX = 30;
const SWB_ACTIVE_SESSION_KEY = "swb-active-session-v1";
const SWB_WINDOW_ID_KEY = "swb-window-id-v1";
const SWB_WINDOW_SESSION_PREFIX = "swb-active-session-w-";
const SWB_RESUME_GUARD_KEY = "swb-resume-guard-v1";
const SWB_RESUME_TTL_MS = 12 * 60 * 60 * 1000;
const SWB_RESUME_MAX_BYTES = 30 * 1024 * 1024;

// Odczyt ?open=... synchronicznie przy wczytaniu modułu — zanim launch-files.js wyczyści URL przez replaceState.
const SWB_INITIAL_OPEN_PARAM = (() => {
  try { return new URLSearchParams(location.search).get("open") || ""; } catch { return ""; }
})();

const swbSessionResume = (() => {
  let fileKey = "";
  let timer = 0;
  let suppressSave = false;
  let autoResuming = false;
  let armGuard = () => {};

  /** @type {(() => void) | null} */
  let releaseDraftLock = null;
  let heldDraftLockId = "";

  const WINDOW_ID = (() => {
    try {
      let id = sessionStorage.getItem(SWB_WINDOW_ID_KEY);
      if (!id) {
        id = `w${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
        sessionStorage.setItem(SWB_WINDOW_ID_KEY, id);
      }
      return id;
    } catch {
      return `w${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
    }
  })();
  const OWN_SESSION_KEY = `${SWB_WINDOW_SESSION_PREFIX}${WINDOW_ID}`;

  const keyOf = (file) => (file && file.name ? `${file.name}|${file.size}|${file.lastModified}` : "");
  function load() {
    try { const m = JSON.parse(localStorage.getItem(SWB_SESSIONS_KEY) || "{}"); return m && typeof m === "object" ? m : {}; } catch { return {}; }
  }
  function store(map) {
    const keys = Object.keys(map).sort((a, b) => (map[b].at || 0) - (map[a].at || 0));
    keys.slice(SWB_SESSIONS_MAX).forEach((k) => delete map[k]);
    try { localStorage.setItem(SWB_SESSIONS_KEY, JSON.stringify(map)); } catch { /* bez pamięci */ }
  }
  function currentRef() {
    const a = typeof cfmtActiveCell === "function" ? cfmtActiveCell() : null;
    return a && a.ref ? a.ref : "";
  }
  function detectMode() {
    if (typeof swbEntry !== "undefined" && swbEntry?.ui?.open) return "entry";
    if (typeof trOverlayEl !== "undefined" && trOverlayEl && !trOverlayEl.classList.contains("hidden")) return "transcribe";
    return "sheet";
  }
  function readLS(key) {
    try { return localStorage.getItem(key); } catch { return null; }
  }
  function writeLS(key, val) {
    try { localStorage.setItem(key, val); } catch { /* bez pamięci */ }
  }
  function removeLS(key) {
    try { localStorage.removeItem(key); } catch { /* bez pamięci */ }
  }
  function parseJson(raw) {
    if (!raw) return null;
    try { return JSON.parse(raw); } catch { return null; }
  }

  // Trzyma blokadę Web Lock na aktywnym draftId — drugie okno (nawet przy zamrożonym/zablokowanym wątku) nie przejmie szkicu.
  function acquireDraftLock(draftId) {
    if (!draftId) {
      if (releaseDraftLock) { releaseDraftLock(); releaseDraftLock = null; heldDraftLockId = ""; }
      return Promise.resolve(true);
    }
    if (heldDraftLockId === draftId && releaseDraftLock) return Promise.resolve(true);
    if (releaseDraftLock) { releaseDraftLock(); releaseDraftLock = null; heldDraftLockId = ""; }
    if (typeof navigator === "undefined" || !navigator.locks || typeof navigator.locks.request !== "function") {
      return Promise.resolve(true);
    }
    return new Promise((resolve) => {
      try {
        navigator.locks.request(`swb-draft-lock-${draftId}`, { ifAvailable: true }, (lock) => {
          if (!lock) { resolve(false); return; }
          heldDraftLockId = draftId;
          resolve(true);
          return new Promise((done) => { releaseDraftLock = () => done(undefined); });
        }).catch(() => resolve(true));
      } catch {
        resolve(true);
      }
    });
  }

  function clearOwnGuard(token = "") {
    const g = parseJson(readLS(SWB_RESUME_GUARD_KEY));
    if (!g) return;
    if (token ? g.token === token : g.winId === WINDOW_ID) removeLS(SWB_RESUME_GUARD_KEY);
  }

  function clearSharedIfDeadOwner(shared) {
    if (!shared || !shared.winId || shared.winId === WINDOW_ID) return;
    if (typeof swbDrafts === "undefined" || typeof swbDrafts._aliveIds !== "function") return;
    const ownerWin = shared.winId;
    const ownerAt = shared.at;
    swbDrafts._aliveIds(150).then((alive) => {
      if (alive && alive.size > 0) return;
      const cur = parseJson(readLS(SWB_ACTIVE_SESSION_KEY));
      if (cur && cur.winId === ownerWin && cur.at === ownerAt) removeLS(SWB_ACTIVE_SESSION_KEY);
    }).catch(() => {});
  }

  function pruneStaleWindowSessions() {
    try {
      const now = Date.now();
      /** @type {string[]} */
      const stale = [];
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (!k || k === OWN_SESSION_KEY || !k.startsWith(SWB_WINDOW_SESSION_PREFIX)) continue;
        const rec = parseJson(readLS(k));
        if (!rec || typeof rec.at !== "number" || now - rec.at >= SWB_RESUME_TTL_MS || rec.at > now + 60000) {
          stale.push(k);
        }
      }
      stale.forEach((k) => removeLS(k));
    } catch { /* brak pamięci */ }
  }

  function clearActiveSession(preventResave = true, forceShared = false) {
    if (preventResave) suppressSave = true;
    removeLS(OWN_SESSION_KEY);
    const shared = parseJson(readLS(SWB_ACTIVE_SESSION_KEY));
    if (forceShared || !shared || shared.winId === WINDOW_ID || !shared.winId) {
      removeLS(SWB_ACTIVE_SESSION_KEY);
    } else {
      // Jeśli poprzednie okno-właściciel już nie żyje (np. ubite przed ?open=shared z hasłem), wyczyść też jego stary znacznik.
      clearSharedIfDeadOwner(shared);
    }
    clearOwnGuard();
    acquireDraftLock("");
  }

  function saveActiveSession(leaving = false) {
    if (suppressSave || autoResuming) return;
    if (!workbook || !currentFileName) return;
    // Plik z hasłem: NIGDY nie zapisuj migawki aktywnej sesji (hasła, nazwy arkusza ani komórki).
    if (typeof swbFilePassword !== "undefined" && swbFilePassword !== null) {
      clearActiveSession(false, false);
      return;
    }
    let hasOpenEntry = false;
    // Niedokończony wpis z otwartego pola komórki trafia do szkicu wyłącznie przy zejściu w tło (leaving === true).
    if (!hasUnsavedChanges && leaving) {
      try { hasOpenEntry = !!(typeof swbOpenEntryEdits === "function" && swbOpenEntryEdits()); } catch { /* ignore */ }
    }
    const isDraft = !!(hasUnsavedChanges || hasOpenEntry);
    const draftId = isDraft && typeof swbDrafts !== "undefined" ? swbDrafts._id() : "";
    const recentId = typeof swbRecent !== "undefined" ? swbRecent._current() : "";
    const fileSize = originalFileBytes ? originalFileBytes.byteLength : 0;

    // Limit 30 MB dotyczy zarówno czystej kopii, jak i cichego wznowienia szkicu (duży szkic zostaje na karcie „Przywróć”).
    if (fileSize > SWB_RESUME_MAX_BYTES || (!isDraft && !recentId)) {
      clearActiveSession(false, false);
      return;
    }
    if (draftId) acquireDraftLock(draftId);
    else acquireDraftLock("");

    const safeSheet = currentSheetName && workbook.Sheets && workbook.Sheets[currentSheetName] ? currentSheetName : "";
    const scrollTop = typeof tableWrapEl !== "undefined" && tableWrapEl ? Math.round(tableWrapEl.scrollTop) : 0;
    const scrollLeft = typeof tableWrapEl !== "undefined" && tableWrapEl ? Math.round(tableWrapEl.scrollLeft) : 0;
    const snap = {
      v: 1,
      winId: WINDOW_ID,
      at: Date.now(),
      source: isDraft ? "draft" : "recent",
      draftId,
      recentId,
      fileKey,
      fileName: currentFileName,
      fileSize,
      sheet: safeSheet,
      ref: safeSheet ? currentRef() : "",
      scrollTop,
      scrollLeft,
      mode: detectMode(),
    };
    const serialized = JSON.stringify(snap);
    writeLS(OWN_SESSION_KEY, serialized);
    writeLS(SWB_ACTIVE_SESSION_KEY, serialized);
  }

  function onRecentReady(recentId, fileId) {
    if (!recentId || fileId !== swbFileId || suppressSave) return;
    saveActiveSession(false);
  }

  function saveNow(leaving = false) {
    clearTimeout(timer);
    // Nazwa arkusza z pliku z hasłem to treść, więc jej nie pamiętamy. Tuż po podmianie pliku nazwa bywa jeszcze ze starego.
    if (swbFilePassword !== null) { clearActiveSession(false, false); return; }
    saveActiveSession(leaving);
    if (!fileKey || !workbook?.Sheets[currentSheetName]) return;
    const ref = currentRef();
    const map = load();
    map[fileKey] = { sheet: currentSheetName, ref, at: Date.now() };
    store(map);
  }
  const saveSoon = () => { if (!workbook) return; clearTimeout(timer); timer = setTimeout(() => saveNow(false), 1500); };

  const waitFor = (cond, ms = 12000) => new Promise((resolve) => {
    const t0 = performance.now();
    const tick = () => (cond() ? resolve(true) : performance.now() - t0 > ms ? resolve(false) : setTimeout(tick, 80));
    tick();
  });
  const tableReady = () => typeof currentDisplayModel !== "undefined" && currentDisplayModel && currentDisplayModel.rows && !!currentSheetName && document.body.getAttribute("aria-busy") !== "true";

  async function jumpTo(rec) {
    if (rec.sheet && rec.sheet !== currentSheetName && workbook?.Sheets[rec.sheet] && typeof sheetSelect !== "undefined" && sheetSelect) {
      sheetSelect.value = rec.sheet;
      loadBtn.click();
      await waitFor(() => currentSheetName === rec.sheet && tableReady());
    }
    if (rec.ref && typeof sheetEditUi !== "undefined" && sheetEditUi.goToRef) sheetEditUi.goToRef(rec.ref);
  }

  async function offer(key) {
    if (autoResuming) return;
    const rec = load()[key];
    if (!rec || !rec.sheet) return;
    if (!(await waitFor(tableReady, 6000))) return;
    if (fileKey !== key || autoResuming) return; // w międzyczasie inny plik albo ciche wznowienie
    if (!workbook?.Sheets[rec.sheet]) return;
    const sameSheet = rec.sheet === currentSheetName;
    if (sameSheet && (!rec.ref || rec.ref === currentRef())) return; // i tak jesteśmy w tym miejscu
    const multi = (workbook.SheetNames || []).length > 1;
    const where = rec.ref ? (multi ? `${rec.sheet} · ${rec.ref}` : rec.ref) : rec.sheet;
    toast(t("resumeAsk", { where }), "info", { action: t("resumeGo"), duration: 9000, onAction: () => jumpTo(rec) });
  }

  function readCandidateSnapshot() {
    const ownRaw = readLS(OWN_SESSION_KEY);
    const sharedRaw = readLS(SWB_ACTIVE_SESSION_KEY);
    if (ownRaw) {
      const own = parseJson(ownRaw);
      if (own && own.v === 1 && typeof own.at === "number") return { snap: own, fromOwn: true };
      removeLS(OWN_SESSION_KEY);
    }
    if (sharedRaw) {
      const shared = parseJson(sharedRaw);
      if (shared && shared.v === 1 && typeof shared.at === "number") return { snap: shared, fromOwn: false };
      removeLS(SWB_ACTIVE_SESSION_KEY);
    }
    return { snap: null, fromOwn: false };
  }

  /** @param {AbortSignal} signal przerwany, gdy człowiek sam zaczął otwierać plik (anuluje spóźnione auto-wznowienie) */
  async function runAutoResumeLocked(signal) {
    const isCancelled = () => signal.aborted || !!(/** @type {any} */ (window).__swbExternalLaunchPending);
    if (workbook || isCancelled()) return false;

    const { snap, fromOwn } = readCandidateSnapshot();
    if (!snap) return false;
    const clearCandidate = () => {
      removeLS(OWN_SESSION_KEY);
      if (!fromOwn || parseJson(readLS(SWB_ACTIVE_SESSION_KEY))?.winId === WINDOW_ID) {
        removeLS(SWB_ACTIVE_SESSION_KEY);
      }
    };

    const now = Date.now();
    if (now - snap.at >= SWB_RESUME_TTL_MS || snap.at > now + 60000) {
      clearCandidate();
      return false;
    }

    // Bezpiecznik anty-pętlowy: jeśli poprzednie wznowienie nie zdążyło się zakończyć (a blokada inflight jest wolna = nikt teraz nie ładuje), przerwij.
    if (readLS(SWB_RESUME_GUARD_KEY)) {
      removeLS(SWB_RESUME_GUARD_KEY);
      clearCandidate();
      if (typeof log === "function") log("Pominięto automatyczne wznowienie po wcześniejszym przerwaniu.", "warning");
      return false;
    }

    if (typeof snap.fileSize === "number" && snap.fileSize > SWB_RESUME_MAX_BYTES) {
      clearCandidate();
      return false;
    }

    // Jeśli to świeże okno (nie przeładowanie własnego), sprawdź czy inne żyjące okno ma już otwarty plik.
    /** @type {Set<string> | null} */
    let alive = null;
    if (typeof swbDrafts !== "undefined" && typeof swbDrafts._aliveIds === "function") {
      try {
        alive = await swbDrafts._aliveIds(180);
        if (isCancelled() || workbook) return false;
        if (!fromOwn && alive && alive.size > 0) return false;
      } catch { /* ignore */ }
    }

    const token = `g${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
    // Uzbraja go dopiero samo wczytywanie pliku (handleFileResume): ma chronić przed plikiem, który wywala aplikację,
    // a zamknięcie jej w trakcie czekania na sieć, pamięć albo plik nie może kasować sesji.
    armGuard = () => writeLS(SWB_RESUME_GUARD_KEY, JSON.stringify({ at: Date.now(), token, winId: WINDOW_ID, source: snap.source, fileName: snap.fileName || "" }));
    autoResuming = true;
    try {
      // Bez bibliotek nic się nie otworzy, ale sesja zostaje na następny start (tak samo przy milczącej pamięci, niżej).
      if (!(await ensureXlsxLibs(false, signal))) {
        clearOwnGuard(token);
        return false;
      }
      /** @type {any[]} */
      const drafts = typeof swbDrafts !== "undefined" && typeof swbDrafts.recoverable === "function"
        ? await swbWithin(swbDrafts.recoverable(alive), SWB_OPEN_LIMITS.store, signal)
        : [];
      if (isCancelled() || workbook) {
        clearOwnGuard(token);
        return false;
      }

      // Dopasowanie szkicu WYŁĄCZNIE po dokładnym draftId — nigdy po samej nazwie pliku!
      const matchingDraft = snap.draftId ? drafts.find((d) => d.id === snap.draftId) || null : null;

      let resumed = false;
      let resumedFromCopy = false;

      if (snap.source === "draft") {
        // Szkic ma pierwszeństwo: jeśli szkicu brak, jest zablokowany przez inne okno albo zaszyfrowany hasłem, NIE otwieramy starszej kopii.
        if (matchingDraft && !matchingDraft.locked) {
          const gotLock = await acquireDraftLock(matchingDraft.id);
          if (!gotLock || isCancelled() || workbook) {
            clearOwnGuard(token);
            return false;
          }
          resumed = await swbDrafts.restore(matchingDraft.id, { autoResume: true, silent: true, isCancelled, signal });
          if (resumed && !currentFileHandle && !currentFileIsNew) resumedFromCopy = true;
        }
      } else if (snap.source === "recent") {
        if (matchingDraft && !matchingDraft.locked) {
          const gotLock = await acquireDraftLock(matchingDraft.id);
          if (!gotLock || isCancelled() || workbook) {
            clearOwnGuard(token);
            return false;
          }
          resumed = await swbDrafts.restore(matchingDraft.id, { autoResume: true, silent: true, isCancelled, signal });
          if (resumed && !currentFileHandle && !currentFileIsNew) resumedFromCopy = true;
        } else if (typeof swbRecent !== "undefined" && typeof swbRecent.openForResume === "function") {
          const res = await swbRecent.openForResume(snap.recentId, snap.fileKey || "", { isCancelled, signal });
          if (res?.reason === "cancelled") {
            clearOwnGuard(token);
            return false;
          }
          resumed = !!res?.ok;
          resumedFromCopy = !!(res?.ok && res.fromCopy);
        }
      }

      if (isCancelled()) {
        clearOwnGuard(token);
        return false;
      }

      /** @type {any} */
      const activeWb = workbook;
      if (!resumed || !activeWb) {
        clearOwnGuard(token);
        clearCandidate();
        if (typeof swbDrafts !== "undefined") swbDrafts.renderRecovery();
        if (typeof swbRecent !== "undefined") swbRecent.render();
        return false;
      }

      // Zablokuj późny skok Excela (topLeftCell po 350 ms), jeśli przywracamy własną pozycję/przewinięcie.
      const hasSavedPos = !!(snap.ref || (snap.scrollTop || 0) > 0 || (snap.scrollLeft || 0) > 0);
      if (hasSavedPos && snap.sheet && typeof swbMarkExcelStartViewDone === "function") {
        swbMarkExcelStartViewDone(snap.sheet);
      }

      // Arkusz + tabela (nie klikaj loadBtn drugi raz, jeśli restore() właśnie ładuje ten sam arkusz)
      let readyOk = false;
      if (snap.sheet && activeWb.Sheets && activeWb.Sheets[snap.sheet] && sheetSelect) {
        const alreadyLoadingSame = sheetSelect.value === snap.sheet && document.body.getAttribute("aria-busy") === "true";
        if (currentSheetName !== snap.sheet || (!tableReady() && !alreadyLoadingSame)) {
          sheetSelect.value = snap.sheet;
          loadBtn.click();
        }
        readyOk = await waitFor(() => currentSheetName === snap.sheet && tableReady());
      } else if (!tableReady() && typeof openDefaultSheet === "function") {
        openDefaultSheet();
        readyOk = await waitFor(tableReady);
      } else {
        readyOk = Boolean(tableReady());
      }

      if (isCancelled()) {
        clearOwnGuard(token);
        return false;
      }
      if (!readyOk) {
        clearOwnGuard(token);
        clearCandidate();
        if (typeof log === "function") log("Automatyczne wznowienie przerwane: tabela nie zdążyła się wczytać.", "warning");
        return false;
      }

      // Pozycja komórki (cicho — bez toastu gdy wiersz ukryty przez filtr) i przewinięcia
      if (snap.ref && typeof sheetEditUi !== "undefined" && sheetEditUi.goToRef) {
        sheetEditUi.goToRef(snap.ref, { silent: true });
      }
      if (typeof tableWrapEl !== "undefined" && tableWrapEl && ((snap.scrollTop || 0) > 0 || (snap.scrollLeft || 0) > 0)) {
        const st = snap.scrollTop || 0;
        const sl = snap.scrollLeft || 0;
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        if (isCancelled()) { clearOwnGuard(token); return false; }
        tableWrapEl.scrollTop = st;
        tableWrapEl.scrollLeft = sl;
        if (typeof swbMarkExcelStartViewDone === "function") swbMarkExcelStartViewDone(currentSheetName);
      }

      // Aktywny tryb (Wpisywanie / Spisywanie)
      if (snap.mode === "entry" && typeof swbEntry !== "undefined" && typeof swbEntry.open === "function") {
        await swbEntry.open();
      } else if (snap.mode === "transcribe" && typeof openTranscribe === "function") {
        openTranscribe();
      }

      if (isCancelled()) {
        clearOwnGuard(token);
        return false;
      }

      if (resumedFromCopy && currentFileName) {
        toast(t("resumeFromCopy", { name: currentFileName }), "info", { duration: 6500 });
      }

      // Poczekaj na stabilizację (formuły + 2 klatki) zanim zdejmiesz bezpiecznik anty-pętlowy.
      if (typeof swbFormulaWhenIdle === "function") await swbFormulaWhenIdle(3000);
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      if (isCancelled()) { clearOwnGuard(token); return false; }

      clearOwnGuard(token);
      autoResuming = false;
      saveActiveSession(false);
      return true;
    } catch (e) {
      clearOwnGuard(token);
      // Pamięć przeglądarki nie odpowiedziała na czas: to nie znaczy, że sesji nie ma.
      if (e?.name !== "TimeoutError" && !isCancelled()) clearCandidate();
      if (typeof log === "function") log(`Automatyczne wznowienie nie powiodło się: ${e?.message || e}`, "warning");
      if (typeof swbDrafts !== "undefined") swbDrafts.renderRecovery();
      if (typeof swbRecent !== "undefined") swbRecent.render();
      return false;
    } finally {
      autoResuming = false;
    }
  }

  async function tryAutoResume() {
    if (workbook) return false;
    if (SWB_INITIAL_OPEN_PARAM === "file" || SWB_INITIAL_OPEN_PARAM === "shared") return false;
    if (/** @type {any} */ (window).__swbExternalLaunchPending) return false;
    const { signal } = swbOpening;
    if (typeof navigator !== "undefined" && navigator.locks && typeof navigator.locks.request === "function") {
      try {
        return await navigator.locks.request("swb-auto-resume-inflight", { ifAvailable: true }, async (lock) => {
          if (!lock) return false; // inne okno właśnie wznawia — nie ruszamy jego bezpiecznika ani znacznika
          return await runAutoResumeLocked(signal);
        });
      } catch {
        return await runAutoResumeLocked(signal);
      }
    }
    return await runAutoResumeLocked(signal);
  }

  function init() {
    if (typeof window.handleFile !== "function") return;
    const orig = window.handleFile;
    window.handleFile = async function handleFileResume(file, handle, opts, ...rest) {
      const fromAutoResume = !!(opts && typeof opts === "object" && opts.fromAutoResume);
      const signal = opts?.signal || (fromAutoResume ? swbOpening.signal : file ? swbOpenStart() : undefined);
      saveNow(false); // pozycja w poprzednim pliku, zanim go podmienimy
      suppressSave = false;
      if (fromAutoResume) armGuard();
      const r = await orig.call(this, file, handle, { ...opts, signal }, ...rest);
      if (r && workbook && currentFileName === (file && file.name)) {
        const key = keyOf(file);
        fileKey = key;
        if (swbFilePassword !== null) clearActiveSession(false, false);
        else saveActiveSession(false);
        if (key && !fromAutoResume && !autoResuming) offer(key);
      }
      return r;
    };
    document.addEventListener("keyup", saveSoon, true);
    document.addEventListener("pointerup", saveSoon, true);
    if (typeof tableWrapEl !== "undefined" && tableWrapEl) {
      tableWrapEl.addEventListener("scroll", saveSoon, { passive: true });
    }
    if (typeof sheetSelect !== "undefined" && sheetSelect) {
      sheetSelect.addEventListener("change", saveSoon);
    }
    // Aplikacja, która zdążyła zauważyć zamykanie, nie wisiała ani się nie wywaliła: bezpiecznik nie jest potrzebny.
    const leave = () => { saveNow(true); clearOwnGuard(); };
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") leave(); });
    window.addEventListener("pagehide", leave);
    pruneStaleWindowSessions();

    // Po zarejestrowaniu wszystkich owijek handleFile (drafts, session-resume, recent) spróbuj cicho wznowić sesję.
    setTimeout(() => { tryAutoResume(); }, 0);
  }

  return {
    init,
    saveNow,
    saveActiveSession,
    clearActiveSession,
    onRecentReady,
    tryAutoResume,
    _isAutoResuming: () => autoResuming,
    _windowId: () => WINDOW_ID,
    _load: load,
    _key: () => fileKey,
  };
})();

// po drafts.js (ten też owija handleFile przy DOMContentLoaded) — kolejność skryptów to gwarantuje
document.addEventListener("DOMContentLoaded", () => swbSessionResume.init());
