// @ts-check
// session-resume.js — ciche automatyczne wznowienie aktywnej sesji po ubiciu PWA w tle
// (iOS / Android, item 130) oraz „Wrócić do B234?” przy ponownym ręcznym otwarciu pliku.
//
// Zasady bezpieczeństwa:
//   - Plik chroniony hasłem (swbFilePassword !== null) NIGDY nie zapisuje hasła ani migawki
//     sesji (żadnych nazw arkuszy ani komórek w localStorage).
//   - Starsza kopia z „Ostatnio otwieranych” NIGDY nie nadpisuje nowszego szkicu (niezapisanych zmian).
//   - Bezpiecznik anty-pętlowy (SWB_RESUME_GUARD_KEY): zapisywany PRZED otwarciem, kasowany PO sukcesie.
//     Gdy poprzednia próba się wysypała (OOM / błąd / plik > 30 MB), wracamy czysto na ekran startowy.
//   - Świadome „Wróć do plików” czyści migawkę i blokuje ponowny zapis podczas przeładowania.

const SWB_SESSIONS_KEY = "swb-sessions-v1";
const SWB_SESSIONS_MAX = 30;
const SWB_ACTIVE_SESSION_KEY = "swb-active-session-v1";
const SWB_RESUME_GUARD_KEY = "swb-resume-guard-v1";
const SWB_RESUME_TTL_MS = 12 * 60 * 60 * 1000;
const SWB_RESUME_MAX_BYTES = 30 * 1024 * 1024;

const swbSessionResume = (() => {
  let fileKey = "";
  let timer = 0;
  let suppressSave = false;
  let autoResuming = false;
  let userOpening = false;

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

  function clearActiveSession(preventResave = true) {
    if (preventResave) suppressSave = true;
    removeLS(SWB_ACTIVE_SESSION_KEY);
    removeLS(SWB_RESUME_GUARD_KEY);
  }

  function saveActiveSession() {
    if (suppressSave || autoResuming) return;
    if (!workbook || !currentFileName) return;
    // Plik z hasłem: NIGDY nie zapisuj migawki aktywnej sesji (hasła, nazwy arkusza ani komórki).
    if (typeof swbFilePassword !== "undefined" && swbFilePassword !== null) {
      clearActiveSession(false);
      return;
    }
    let hasOpenEntry = false;
    try { hasOpenEntry = !!(typeof swbOpenEntryEdits === "function" && swbOpenEntryEdits()); } catch { /* ignore */ }
    const isDraft = !!(hasUnsavedChanges || hasOpenEntry);
    const draftId = isDraft && typeof swbDrafts !== "undefined" ? swbDrafts._id() : "";
    const recentId = typeof swbRecent !== "undefined" ? swbRecent._current() : "";
    const fileSize = originalFileBytes ? originalFileBytes.byteLength : 0;
    if (!isDraft && (!recentId || fileSize > SWB_RESUME_MAX_BYTES)) {
      removeLS(SWB_ACTIVE_SESSION_KEY);
      return;
    }
    const safeSheet = currentSheetName && workbook.Sheets && workbook.Sheets[currentSheetName] ? currentSheetName : "";
    const scrollTop = typeof tableWrapEl !== "undefined" && tableWrapEl ? Math.round(tableWrapEl.scrollTop) : 0;
    const scrollLeft = typeof tableWrapEl !== "undefined" && tableWrapEl ? Math.round(tableWrapEl.scrollLeft) : 0;
    const snap = {
      v: 1,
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
    writeLS(SWB_ACTIVE_SESSION_KEY, JSON.stringify(snap));
  }

  function onRecentReady(recentId, fileId) {
    if (!recentId || fileId !== swbFileId || suppressSave) return;
    saveActiveSession();
  }

  function saveNow() {
    clearTimeout(timer);
    // Nazwa arkusza z pliku z hasłem to treść, więc jej nie pamiętamy. Tuż po podmianie pliku nazwa bywa jeszcze ze starego.
    if (swbFilePassword !== null) { clearActiveSession(false); return; }
    saveActiveSession();
    if (!fileKey || !workbook?.Sheets[currentSheetName]) return;
    const ref = currentRef();
    const map = load();
    map[fileKey] = { sheet: currentSheetName, ref, at: Date.now() };
    store(map);
  }
  const saveSoon = () => { if (!workbook) return; clearTimeout(timer); timer = setTimeout(saveNow, 1500); };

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

  async function tryAutoResume() {
    if (workbook) return false;
    const openParam = new URLSearchParams(location.search).get("open");
    if (openParam === "file" || openParam === "shared") return false;

    const raw = readLS(SWB_ACTIVE_SESSION_KEY);
    if (!raw) return false;
    /** @type {any} */
    let snap = null;
    try { snap = JSON.parse(raw); } catch { removeLS(SWB_ACTIVE_SESSION_KEY); return false; }
    if (!snap || snap.v !== 1 || typeof snap.at !== "number") {
      removeLS(SWB_ACTIVE_SESSION_KEY);
      return false;
    }
    const now = Date.now();
    if (now - snap.at >= SWB_RESUME_TTL_MS || snap.at > now + 60000) {
      removeLS(SWB_ACTIVE_SESSION_KEY);
      return false;
    }

    // Bezpiecznik anty-pętlowy: jeśli poprzednie wznowienie nie zdążyło się zakończyć, nie ponawiaj.
    if (readLS(SWB_RESUME_GUARD_KEY)) {
      removeLS(SWB_RESUME_GUARD_KEY);
      removeLS(SWB_ACTIVE_SESSION_KEY);
      if (typeof log === "function") log("Pominięto automatyczne wznowienie po wcześniejszym przerwaniu.", "warning");
      return false;
    }

    if (snap.source === "recent" && typeof snap.fileSize === "number" && snap.fileSize > SWB_RESUME_MAX_BYTES) {
      removeLS(SWB_ACTIVE_SESSION_KEY);
      return false;
    }

    // Inne żyjące okno ma już otwarty plik — nie podbieraj jego sesji.
    if (typeof swbDrafts !== "undefined" && typeof swbDrafts._aliveIds === "function") {
      try {
        const alive = await swbDrafts._aliveIds(180);
        if (alive && alive.size > 0) return false;
      } catch { /* ignore */ }
    }
    if (workbook || userOpening) return false; // w międzyczasie użytkownik otworzył inny plik

    writeLS(SWB_RESUME_GUARD_KEY, JSON.stringify({ at: Date.now(), source: snap.source, fileName: snap.fileName || "" }));
    autoResuming = true;
    try {
      const drafts = typeof swbDrafts !== "undefined" && typeof swbDrafts.recoverable === "function"
        ? await swbDrafts.recoverable()
        : [];
      if (workbook || userOpening) {
        removeLS(SWB_RESUME_GUARD_KEY);
        return false;
      }
      const matchingDraft = (snap.draftId && drafts.find((d) => d.id === snap.draftId))
        || (snap.fileName && drafts.find((d) => d.fileName === snap.fileName))
        || null;

      let resumed = false;
      let resumedFromCopy = false;

      if (snap.source === "draft") {
        // Szkic ma pierwszeństwo: jeśli szkicu brak albo jest zaszyfrowany hasłem, NIGDY nie otwieramy starszej kopii.
        if (matchingDraft && !matchingDraft.locked) {
          resumed = await swbDrafts.restore(matchingDraft.id, { autoResume: true, silent: true });
        }
      } else if (snap.source === "recent") {
        if (matchingDraft) {
          // Nowszy szkic istnieje mimo migawki „recent” — nigdy go nie nadpisuj starszą kopią!
          if (!matchingDraft.locked) {
            resumed = await swbDrafts.restore(matchingDraft.id, { autoResume: true, silent: true });
          }
        } else if (typeof swbRecent !== "undefined" && typeof swbRecent.openForResume === "function") {
          const res = await swbRecent.openForResume(snap.recentId, snap.fileKey || "");
          resumed = !!res?.ok;
          resumedFromCopy = !!(res?.ok && res.fromCopy);
        }
      }

      /** @type {any} */
      const activeWb = workbook;
      if (!resumed || !activeWb) {
        removeLS(SWB_RESUME_GUARD_KEY);
        removeLS(SWB_ACTIVE_SESSION_KEY);
        if (typeof swbDrafts !== "undefined") swbDrafts.renderRecovery();
        if (typeof swbRecent !== "undefined") swbRecent.render();
        return false;
      }

      // Arkusz + tabela
      if (snap.sheet && activeWb.Sheets && activeWb.Sheets[snap.sheet] && sheetSelect) {
        if (currentSheetName !== snap.sheet || !tableReady()) {
          sheetSelect.value = snap.sheet;
          loadBtn.click();
          await waitFor(() => currentSheetName === snap.sheet && tableReady());
        }
      } else if (!tableReady() && typeof openDefaultSheet === "function") {
        openDefaultSheet();
        await waitFor(tableReady);
      }

      // Pozycja komórki i przewinięcia
      if (snap.ref && typeof sheetEditUi !== "undefined" && sheetEditUi.goToRef) {
        sheetEditUi.goToRef(snap.ref);
      }
      if (typeof tableWrapEl !== "undefined" && tableWrapEl && ((snap.scrollTop || 0) > 0 || (snap.scrollLeft || 0) > 0)) {
        const st = snap.scrollTop || 0;
        const sl = snap.scrollLeft || 0;
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
        tableWrapEl.scrollTop = st;
        tableWrapEl.scrollLeft = sl;
      }

      // Aktywny tryb (Wpisywanie / Spisywanie)
      if (snap.mode === "entry" && typeof swbEntry !== "undefined" && typeof swbEntry.open === "function") {
        await swbEntry.open();
      } else if (snap.mode === "transcribe" && typeof openTranscribe === "function") {
        openTranscribe();
      }

      if (resumedFromCopy && currentFileName) {
        toast(t("resumeFromCopy", { name: currentFileName }), "info", { duration: 6500 });
      }

      removeLS(SWB_RESUME_GUARD_KEY);
      autoResuming = false;
      saveActiveSession();
      return true;
    } catch (e) {
      removeLS(SWB_RESUME_GUARD_KEY);
      removeLS(SWB_ACTIVE_SESSION_KEY);
      if (typeof log === "function") log(`Automatyczne wznowienie nie powiodło się: ${e?.message || e}`, "warning");
      if (typeof swbDrafts !== "undefined") swbDrafts.renderRecovery();
      if (typeof swbRecent !== "undefined") swbRecent.render();
      return false;
    } finally {
      autoResuming = false;
    }
  }

  function init() {
    if (typeof window.handleFile !== "function") return;
    const orig = window.handleFile;
    window.handleFile = async function handleFileResume(file, ...rest) {
      if (!autoResuming) userOpening = true;
      saveNow(); // pozycja w poprzednim pliku, zanim go podmienimy
      suppressSave = false;
      try {
        const r = await orig.call(this, file, ...rest);
        if (r && workbook && currentFileName === (file && file.name)) {
          const key = keyOf(file);
          fileKey = key;
          if (swbFilePassword !== null) clearActiveSession(false);
          else saveActiveSession();
          if (key && !autoResuming) offer(key);
        }
        return r;
      } finally {
        if (!autoResuming) userOpening = false;
      }
    };
    document.addEventListener("keyup", saveSoon, true);
    document.addEventListener("pointerup", saveSoon, true);
    if (typeof tableWrapEl !== "undefined" && tableWrapEl) {
      tableWrapEl.addEventListener("scroll", saveSoon, { passive: true });
    }
    if (typeof sheetSelect !== "undefined" && sheetSelect) {
      sheetSelect.addEventListener("change", saveSoon);
    }
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") saveNow(); });
    window.addEventListener("pagehide", saveNow);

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
    _load: load,
    _key: () => fileKey,
  };
})();

// po drafts.js (ten też owija handleFile przy DOMContentLoaded) — kolejność skryptów to gwarantuje
document.addEventListener("DOMContentLoaded", () => swbSessionResume.init());
