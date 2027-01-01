// @ts-check
// recent-files.js — „Ostatnio otwierane” na ekranie startowym (audyt QoL 2026-11-06, ekran startowy).
//
// Safari (także aplikacja w Docku i iPhone) nie daje stronie trwałego dostępu do pliku na
// dysku, więc trzymamy LOKALNĄ KOPIĘ ostatnich plików w IndexedDB (tylko na tym urządzeniu,
// nic nie wychodzi z komputera). W Chrome/Edge zapamiętujemy też uchwyt pliku: klik otwiera
// wtedy aktualną wersję z dysku i „Zapisz” dalej nadpisuje oryginał. Bez zgody albo gdy plik nie
// odpowiada, otwiera się kopia: z datą i ostrzeżeniem, bez powiązania z plikiem („Zapisz” go nie
// nadpisze), a wpis na liście dalej prowadzi do prawdziwego pliku. Plik z hasłem leży tu zaszyfrowany.
//
// Po zapisie (w miejscu albo pobraniem) kopia na liście dostaje zapisaną wersję — inaczej
// w Safari „ostatni” plik otwierałby się sprzed zmian. Przykładowego pliku nie zapamiętujemy.
// Kopia ustawień (.json, app-settings.js) tej listy NIE obejmuje — to treść plików.

const RECENT_DB = "swb-recent";
const RECENT_META = "meta";
const RECENT_BYTES = "bytes";
const RECENT_MAX = 5;
const RECENT_MAX_BYTES = 30 * 1024 * 1024; // większy plik: bez kopii (w Chrome zostaje sam uchwyt)

const swbRecent = (() => {
  /** Otwarty plik (swbFileId) → numer jego wpisu, gdy wpis już jest zapisany. Zapis pliku A może skończyć się po otwarciu B albo zacząć
   * się, zanim wpis A powstanie, więc zapis czeka na wpis SWOJEGO pliku. Pliku pominiętego (przykład, nowy zeszyt) tu nie ma.
   * @type {Map<number, Promise<string>>} */
  const entries = new Map();
  let currentId = ""; // gotowy wpis otwartego pliku
  let currentFileId = 0; // swbFileId, do którego należy currentId
  let skipNext = false;
  /** Otwarte kopie (swbFileId) plików, których wpis dalej prowadzi do oryginału. @type {Set<number>} */
  const borrowed = new Set();

  // ── IndexedDB ──────────────────────────────────────────────────────────────
  /** @type {Promise<any> | null} */
  let dbPromise = null;
  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (typeof indexedDB === "undefined") { reject(new Error("no indexedDB")); return; }
        const req = indexedDB.open(RECENT_DB, 1);
        req.onupgradeneeded = () => {
          req.result.createObjectStore(RECENT_META, { keyPath: "id" });
          req.result.createObjectStore(RECENT_BYTES);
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
      const t = d.transaction([RECENT_META, RECENT_BYTES], mode);
      let result;
      Promise.resolve(fn(t.objectStore(RECENT_META), t.objectStore(RECENT_BYTES))).then((r) => { result = r; });
      t.oncomplete = () => resolve(result);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error);
    });
  }
  const reqP = (r) => new Promise((resolve, reject) => { r.onsuccess = () => resolve(r.result); r.onerror = () => reject(r.error); });
  const readList = () => tx("readonly", (s) => reqP(s.getAll()))
    .then((recs) => (recs || []).sort((a, b) => (b.openedAt || 0) - (a.openedAt || 0)));
  const list = () => readList().catch(() => []);
  const getBytes = (id) => tx("readonly", (s, b) => reqP(b.get(id)));
  const remove = (id) => tx("readwrite", (s, b) => { s.delete(id); b.delete(id); }).catch(() => {});

  const keyOf = (name, size, lastModified) => `${name}|${size}|${lastModified}`;
  const newId = () => `r${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;

  // Wpis na górę listy; ten sam plik (nazwa + rozmiar + data) nie dubluje się. Nadmiar precz.
  // `keep`: wpis, którego nie wolno wyrzucić jako nadmiaru (oryginał zapisywanej kopii).
  async function put(entry, bytes, allowClearHandle = false, keep = "") {
    const recs = await list();
    const same = recs.find((r) => r.id === entry.id || r.key === entry.key);
    if (same) {
      entry.id = same.id;
      if (!allowClearHandle && !entry.handle && same.handle) entry.handle = same.handle;
    }
    const drop = recs.filter((r) => r.id !== entry.id && r.id !== keep).slice(RECENT_MAX - (keep ? 2 : 1)).map((r) => r.id);
    await tx("readwrite", (s, b) => {
      s.put(entry);
      if (bytes) b.put(bytes, entry.id);
      else b.delete(entry.id);
      drop.forEach((id) => { s.delete(id); b.delete(id); });
    });
    return entry.id;
  }

  /** Wpis pliku `id` jest gotowy. */
  function ready(id, fileId) {
    if (fileId !== swbFileId) return; // w tym czasie mógł się otworzyć inny plik
    currentId = id;
    currentFileId = fileId;
    if (typeof swbSessionResume !== "undefined" && typeof swbSessionResume.onRecentReady === "function") {
      swbSessionResume.onRecentReady(id, fileId);
    }
  }

  async function record(file, handle, fileId, opts = {}) {
    // Otwarto kopię zamiast pliku: wpis zostaje nietknięty, z uchwytem i datą tej kopii.
    if (!handle && opts.keepRecentId && (opts.stale || opts.keepHandle)) {
      borrowed.add(fileId);
      ready(opts.keepRecentId, fileId);
      return opts.keepRecentId;
    }
    const keepHandle = handle || (opts && opts.keepHandle) || null;
    const size = file.size || 0;
    const copy = size <= RECENT_MAX_BYTES;
    if (!copy && !keepHandle) return ""; // nie będzie czym otworzyć
    const openedAt = Date.now(); // przed odczytem: duży plik czyta się dłużej niż mały otwarty zaraz po nim
    const bytes = copy ? new Uint8Array(await swbWithin(file.arrayBuffer(), SWB_OPEN_LIMITS.read)) : null;
    const entry = {
      id: (opts && opts.keepRecentId) || newId(),
      key: keyOf(file.name, size, file.lastModified),
      name: file.name,
      size,
      lastModified: file.lastModified || Date.now(),
      openedAt,
      handle: keepHandle,
      hasCopy: copy,
    };
    const id = await put(entry, bytes, false);
    if (!handle && entry.handle) borrowed.add(fileId); // szkic albo przeciągnięty plik: wpis prowadzi do oryginału, a otwarty jest bez uchwytu
    ready(id, fileId);
    return id;
  }

  // Zapis (saveWorkbook / „Zapisz jako…”): kopia na liście = zapisana wersja. Pobranie w
  // Safari to inny plik niż oryginał, więc stary uchwyt (Chrome) wtedy przestaje pasować.
  /** @param {string} name @param {Uint8Array | ArrayBuffer} data @param {FileSystemFileHandle | null} handle @param {number} fileId którego pliku to zapis (swbFileId z chwili „Zapisz”) */
  async function noteSaved(name, data, handle, fileId) {
    try {
      const id = await entries.get(fileId);
      if (!id || !data) return;
      const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
      const recs = await list();
      const prev = recs.find((r) => r.id === id);
      if (!prev) return;
      const now = Date.now();
      const copy = bytes.length <= RECENT_MAX_BYTES;
      // Zapisana kopia to osobny plik i osobny wpis, chyba że zapis poszedł jednak do oryginału.
      const apart = borrowed.has(fileId) && !(handle && prev.handle && await handle.isSameEntry(prev.handle));
      const saved = await put({
        ...prev,
        id: apart ? newId() : id,
        key: keyOf(name || prev.name, bytes.length, now),
        name: name || prev.name,
        size: bytes.length,
        lastModified: now,
        openedAt: fileId === swbFileId ? now : prev.openedAt, // otwarty jest już inny plik: to on zostaje u góry
        handle: handle || null,
        hasCopy: copy,
      }, copy ? bytes : null, true, apart ? id : "");
      borrowed.delete(fileId);
      if (apart) {
        entries.set(fileId, Promise.resolve(saved));
        ready(saved, fileId);
      }
    } catch (_) { /* lista to wygoda, nie warunek zapisu */ }
  }

  // ── otwieranie z listy ─────────────────────────────────────────────────────
  async function open(rec) {
    const signal = swbOpenStart();
    ensureXlsxLibs(false); // w tle: pytanie o zgodę musi paść od razu, bo stuknięcie wygasa po kilku sekundach
    const { handle } = rec;
    /** @type {File | null} */
    let file = null;
    let why = "recentCopy";
    if (handle) {
      try {
        if ((await handle.requestPermission({ mode: "readwrite" })) !== "granted") why = "recentCopyDenied";
        else if (!signal.aborted) {
          const busy = setLoading(true, t("loadingFile"), { mode: "file" });
          try { file = await swbReadHandle(handle, SWB_OPEN_LIMITS.recent, signal); } finally { endLoading(busy); }
        }
      } catch (e) { log(`Ostatnio otwierane: ${e?.message || e}`, "warning"); }
      if (signal.aborted) return false;
    }
    let stale = "";
    if (!file) {
      let bytes = null;
      try {
        if (rec.hasCopy) bytes = await swbWithin(getBytes(rec.id), SWB_OPEN_LIMITS.store, signal);
      } catch (e) {
        if (!signal.aborted) swbFileNoAnswer(rec.name, e);
        return false;
      }
      if (!bytes && handle) { swbFileNoAnswer(rec.name, "bez kopii w aplikacji"); return false; } // wpis zostaje: plik może wrócić
      if (!bytes) {
        toast(t("recentGone", { name: rec.name }), "warning");
        await remove(rec.id);
        render();
        return false;
      }
      if (handle) stale = t(why, { name: rec.name, time: when(rec.openedAt) });
      file = new File([bytes], rec.name, { type: typeof XLSX_MIME !== "undefined" ? XLSX_MIME : "", lastModified: rec.lastModified });
    }
    const ok = await handleFile(file, stale ? null : handle, stale ? { signal, stale, keepRecentId: rec.id } : { signal });
    if (ok && typeof openDefaultSheet === "function") openDefaultSheet();
    return ok;
  }

  // Ciche wznowienie ostatniego pliku (bez gestu użytkownika — nie wywołuje requestPermission).
  // Nie otwiera plików zaszyfrowanych hasłem i nie przekracza limitu kopii. Gdy pamięć przeglądarki milczy, rzuca TimeoutError.
  async function openForResume(id, fallbackKey = "", opts = {}) {
    const cancelled = () => !!(opts && typeof opts.isCancelled === "function" && opts.isCancelled());
    /** @type {AbortSignal | undefined} */
    const signal = opts.signal;
    /** @type {any[]} */
    const recs = await swbWithin(readList(), SWB_OPEN_LIMITS.store, signal);
    if (cancelled()) return { ok: false, reason: "cancelled" };
    const rec = (id ? recs.find((r) => r.id === id) : null) || (fallbackKey ? recs.find((r) => r.key === fallbackKey) : null);
    if (!rec) return { ok: false, reason: "missing" };
    if (rec.size > RECENT_MAX_BYTES && !rec.handle) return { ok: false, reason: "too-large" };
    if (!(await ensureXlsxLibs(false, signal))) return { ok: false, reason: "libs" };
    if (cancelled()) return { ok: false, reason: "cancelled" };
    /** @type {File | null} */
    let file = null;
    let handle = null;
    if (rec.handle && typeof rec.handle.queryPermission === "function") {
      try {
        const perm = await swbWithin(rec.handle.queryPermission({ mode: "readwrite" }), 3000, signal);
        if (cancelled()) return { ok: false, reason: "cancelled" };
        if (perm === "granted") {
          file = await swbReadHandle(rec.handle, SWB_OPEN_LIMITS.recent, signal, RECENT_MAX_BYTES);
          handle = rec.handle;
        }
      } catch (_) { file = null; handle = null; }
      if (cancelled()) return { ok: false, reason: "cancelled" };
    }
    if (file) {
      if (file.size > RECENT_MAX_BYTES) return { ok: false, reason: "too-large" };
      if (typeof swbIsEncryptedOffice === "function" && swbIsEncryptedOffice(new Uint8Array(await file.arrayBuffer()))) return { ok: false, reason: "encrypted" };
    } else {
      const rawBytes = rec.hasCopy ? await swbWithin(getBytes(rec.id), SWB_OPEN_LIMITS.store, signal) : null;
      if (cancelled()) return { ok: false, reason: "cancelled" };
      if (!rawBytes) return { ok: false, reason: "no-bytes" };
      const bytes = rawBytes instanceof Uint8Array ? rawBytes : new Uint8Array(rawBytes);
      if (bytes.byteLength > RECENT_MAX_BYTES) return { ok: false, reason: "too-large" };
      if (typeof swbIsEncryptedOffice === "function" && swbIsEncryptedOffice(bytes)) return { ok: false, reason: "encrypted" };
      file = new File([bytes], rec.name, { type: typeof XLSX_MIME !== "undefined" ? XLSX_MIME : "", lastModified: rec.lastModified });
    }
    if (cancelled()) return { ok: false, reason: "cancelled" };
    const keepHandle = !handle && rec.handle ? rec.handle : null;
    const keepStamp = keepHandle ? { size: rec.size, lastModified: rec.lastModified } : null;
    const ok = await handleFile(file, handle, { signal, fromAutoResume: true, keepHandle, keepStamp, keepRecentId: rec.id });
    if (!ok) return { ok: false, reason: "open-failed" };
    return { ok: true, fromCopy: !handle, name: rec.name };
  }

  // ── lista na ekranie startowym ─────────────────────────────────────────────
  function fmtSize(n) {
    const loc = (typeof I18N !== "undefined" && I18N[currentLang]?.locale) || "pl-PL";
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${Math.round(n / 1024)} KB`;
    return `${(n / 1024 / 1024).toLocaleString(loc, { maximumFractionDigits: 1 })} MB`;
  }
  function when(ts) {
    const d = new Date(ts);
    const loc = (typeof I18N !== "undefined" && I18N[currentLang]?.locale) || "pl-PL";
    const time = d.toLocaleTimeString(loc, { hour: "2-digit", minute: "2-digit" });
    const y = new Date(); y.setDate(y.getDate() - 1);
    if (d.toDateString() === new Date().toDateString()) return t("draftToday", { time });
    if (d.toDateString() === y.toDateString()) return t("draftYesterday", { time });
    return `${d.toLocaleDateString(loc, { day: "numeric", month: "long" })}, ${time}`;
  }

  // render() = pusty ekran (#recentFiles, tylko bez pliku); render(host) = inne miejsce (ekran Plik,
  // backstage.js) — tam lista jest też przy otwartym pliku.
  async function render(target) {
    const host = target || document.getElementById("recentFiles");
    if (!host) return;
    const job = host._recentJob = (host._recentJob || 0) + 1;
    const always = !!target;
    if (workbook && !always) { host.replaceChildren(); host.hidden = true; return; }
    const recs = await list();
    if (job !== host._recentJob || (workbook && !always)) return;
    const again = () => { render(); if (target) render(target); };
    host.replaceChildren();
    host.hidden = !recs.length;
    if (!recs.length) return;
    const head = Object.assign(document.createElement("div"), { className: "recent-head" });
    const capId = always ? `${host.id || "recent"}Cap` : "recentCap";
    const cap = Object.assign(document.createElement("div"), { className: "recent-cap", id: capId, textContent: t("recentTitle") });
    const clear = Object.assign(document.createElement("button"), { type: "button", className: "recent-clear", textContent: t("recentClear") });
    clear.addEventListener("click", async () => {
      const ok = await appConfirm(t("recentClearAsk"), { title: t("recentClearTitle"), okLabel: t("recentClear"), danger: true });
      if (!ok) return;
      await tx("readwrite", (s, b) => { s.clear(); b.clear(); }).catch(() => {});
      currentId = "";
      again();
    });
    head.append(cap, clear);
    const ul = Object.assign(document.createElement("ul"), { className: "recent-list" });
    ul.setAttribute("aria-labelledby", capId);
    recs.forEach((r) => {
      const li = Object.assign(document.createElement("li"), { className: "recent-item" });
      const btn = Object.assign(document.createElement("button"), { type: "button", className: "recent-open" });
      btn.append(
        Object.assign(document.createElement("span"), { className: "recent-name", textContent: r.name }),
        Object.assign(document.createElement("span"), { className: "recent-meta", textContent: `${when(r.openedAt)} · ${fmtSize(r.size)}` }),
      );
      btn.addEventListener("click", async () => {
        btn.disabled = true;
        try { await open(r); } catch (e) { log(String(e?.message || e), "error"); toast(t("recentOpenFailed"), "error", { details: e?.message }); }
        btn.disabled = false;
      });
      const del = Object.assign(document.createElement("button"), { type: "button", className: "recent-remove", textContent: "✕" });
      del.setAttribute("aria-label", t("recentRemove", { name: r.name }));
      del.title = t("recentRemove", { name: r.name });
      del.addEventListener("click", async () => {
        await remove(r.id);
        if (r.id === currentId) currentId = "";
        again();
      });
      li.append(btn, del);
      ul.append(li);
    });
    host.append(head, ul, Object.assign(document.createElement("p"), { className: "recent-note", textContent: t("recentNote") }));
  }

  // ── podpięcie pod aplikację ────────────────────────────────────────────────
  function init() {
    if (typeof window.handleFile !== "function") return;
    const orig = window.handleFile;
    window.handleFile = async function handleFileRecent(file, handle, opts, ...rest) {
      const skip = skipNext;
      skipNext = false;
      const r = await orig.call(this, file, handle, opts, ...rest);
      if (r && workbook && file && currentFileName === file.name) {
        currentId = "";
        currentFileId = 0;
        const openedFileId = swbFileId;
        if (!skip) {
          const entry = record(file, handle, openedFileId, opts && typeof opts === "object" ? opts : {});
          entries.set(openedFileId, entry);
          entry.then((id) => {
            if (!id && openedFileId === swbFileId && typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") {
              swbSessionResume.saveActiveSession();
            }
          }).catch(() => {
            if (openedFileId === swbFileId && typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") {
              swbSessionResume.saveActiveSession();
            }
          }).then(() => render());
        } else if (typeof swbSessionResume !== "undefined" && typeof swbSessionResume.saveActiveSession === "function") {
          // Plik pominięty (przykład / Nowy zeszyt): wyczyść migawkę poprzedniego pliku.
          swbSessionResume.saveActiveSession();
        }
      }
      render();
      return r;
    };
    render();
  }

  return { init, render, noteSaved, openForResume, skipNextOpen: () => { skipNext = true; }, _list: list, _current: () => (currentFileId === swbFileId ? currentId : ""), _ready: () => Promise.resolve(entries.get(swbFileId)).catch(() => "") };
})();

// po drafts.js i session-resume.js (te też owijają handleFile przy DOMContentLoaded)
document.addEventListener("DOMContentLoaded", () => swbRecent.init());
