// @ts-check
// app-frame.js — „rama ekranu” wokół tabeli (paczka B, makieta zaakceptowana 2026-09-27).
//
// Co tu jest i dlaczego:
// - Nagłówek pokazuje, CO jest otwarte: nazwę pliku i bieżący arkusz (na telefonie
//   przycisk z listą arkuszy, na desktopie zakładki przeniesione z dołu tabeli).
// - „Zapisz” na wierzchu: szary bez zmian, akcent + liczba zmian po edycji. Klik robi
//   dokładnie to, co „Zapisz” w panelu (albo „Zapisz jako…”, gdy nadpisanie oryginału
//   w tej przeglądarce jest niedostępne).
// - Menu ⋯: język, motyw, odświeżenie, inne aplikacje, stan PWA — rzadko używane rzeczy,
//   które dotąd zajmowały 7 miejsc w nagłówku.
// - „Narzędzia” (dawny „Filtry”) przy polu szukania, z liczbą działających filtrów.
// - Szukanie zawsze widoczne (dawny przełącznik „Szybkie szukanie” zniknął).
// - Pasek „Ostatnie” z historii zapytań (qs-history.js): klik = szukaj ponownie.
// - Bezpiecznik przepełnienia: rzędy o zmiennej długości (zakładki, pasek przycisków,
//   „Ostatnie”) nigdy nie wychodzą poza ekran — przewijają się w bok, a krawędź miękko
//   wygasa TYLKO wtedy, gdy faktycznie jest co przewinąć (zasada Mateusza).
// - Opcja „Pokaż uchwyt panelu” (Widok) — wąski uchwyt przy krawędzi zostaje domyślnie.

const PANEL_HANDLE_KEY = "swb-panel-handle-v1";
const RECENT_STRIP_MAX = 12;

// ── bezpiecznik przepełnienia ─────────────────────────────────────────────────
function attachOverflowFade(el) {
  if (!el || el._swbFade) return;
  el._swbFade = true;
  el.classList.add("overflow-fade");
  const sync = () => {
    const max = el.scrollWidth - el.clientWidth;
    el.classList.toggle("more-l", max > 1 && el.scrollLeft > 2);
    const moreR = max > 1 && el.scrollLeft < max - 2;
    if (moreR && !el.classList.contains("more-r") && el._swbNudgeRetry) el._swbNudgeRetry();
    el.classList.toggle("more-r", moreR);
  };
  // Pionowe kółko myszy przewija rząd w bok (Shift+kółko działa natywnie).
  el.addEventListener("wheel", (e) => {
    if (Math.abs(e.deltaY) <= Math.abs(e.deltaX)) return;
    if (el.scrollWidth <= el.clientWidth + 1) return;
    el.scrollLeft += e.deltaY;
    e.preventDefault();
  }, { passive: false });
  el.addEventListener("scroll", sync, { passive: true });
  scheduleOverflowNudge(el);
  if (typeof ResizeObserver === "function") new ResizeObserver(sync).observe(el);
  // Zmiana treści rzędu → odczyt szerokości raz na klatkę (w rAF), nie w mikrozadaniu
  // zaraz po mutacji: tam scrollWidth wymuszał synchroniczny układ CAŁEJ strony (z tabelą)
  // w środku pracy, która za chwilę i tak znów go unieważni — kilka razy na jedną akcję.
  let syncQueued = false;
  const syncSoon = () => {
    if (syncQueued) return;
    syncQueued = true;
    requestAnimationFrame(() => { syncQueued = false; sync(); });
  };
  if (typeof MutationObserver === "function") new MutationObserver(syncSoon).observe(el, { childList: true, subtree: true, characterData: true });
  el._swbFadeSync = sync;
  sync();
}

// Jednorazowe „drgnięcie” rzędu (Mateusz 2026-10-11): samo wygaszenie krawędzi bywało
// niezauważone. Gdy rząd pierwszy raz jest widoczny i ma coś schowane po prawej, przewija
// się płynnie o ~40 px i wraca. Maks. 3 razy na rząd (licznik w localStorage), nigdy po
// dotknięciu/kółku na rzędzie, nigdy przy prefers-reduced-motion. Testy automatyczne
// (navigator.webdriver) go nie dostają, chyba że włączą window.__swbNudgeTest.
const OVERFLOW_NUDGE_KEY = "swb-scroll-nudge-v1";
const OVERFLOW_NUDGE_MAX = 3;
let overflowNudgeNextAt = 0; // kilka rzędów naraz → drgają po kolei, nie jednocześnie
function overflowNudgeCounts() {
  try { return JSON.parse(localStorage.getItem(OVERFLOW_NUDGE_KEY) || "{}") || {}; } catch (_) { return {}; }
}
function scheduleOverflowNudge(el) {
  const key = el.id || String(el.className || "").split(/\s+/)[0];
  if (!key || typeof IntersectionObserver !== "function") return;
  if (navigator.webdriver && !window.__swbNudgeTest) return;
  if (typeof matchMedia === "function" && matchMedia("(prefers-reduced-motion: reduce)").matches) return;
  if ((overflowNudgeCounts()[key] || 0) >= OVERFLOW_NUDGE_MAX) return;
  let done = false;
  let visible = false;
  let timer = 0;
  const stop = () => { done = true; clearTimeout(timer); io.disconnect(); };
  el.addEventListener("pointerdown", stop, { once: true, passive: true });
  el.addEventListener("wheel", stop, { once: true, passive: true });
  const attempt = () => {
    clearTimeout(timer);
    if (done || !visible) return;
    const now = Date.now();
    const at = Math.max(now + 700, overflowNudgeNextAt);
    timer = setTimeout(() => {
      const room = el.scrollWidth - el.clientWidth;
      if (done || !visible || room < 24 || el.scrollLeft > 2) return; // nic schowanego — czekamy
      if (Date.now() < overflowNudgeNextAt - 50) { attempt(); return; } // inny rząd właśnie drga
      overflowNudgeNextAt = Date.now() + 1100;
      stop();
      const counts = overflowNudgeCounts();
      counts[key] = (counts[key] || 0) + 1;
      try { localStorage.setItem(OVERFLOW_NUDGE_KEY, JSON.stringify(counts)); } catch (_) { /* tryb prywatny */ }
      const dist = Math.min(40, room);
      el.scrollTo({ left: dist, behavior: "smooth" });
      setTimeout(() => { if (el.scrollLeft <= dist + 2) el.scrollTo({ left: 0, behavior: "smooth" }); }, 520);
    }, at - now);
  };
  const io = new IntersectionObserver((entries) => {
    visible = entries[entries.length - 1].isIntersecting;
    attempt();
  }, { threshold: 0.9 });
  io.observe(el);
  // rząd stał się przepełniony później (zmiana szerokości, nowe przyciski) — spróbuj znowu
  el._swbNudgeRetry = attempt;
}

const appFrame = (() => {
  const heroEl = document.querySelector(".hero");
  const heroTitleEl = document.getElementById("heroTitle");
  const heroSheetBtn = /** @type {HTMLButtonElement} */ (document.getElementById("heroSheetBtn"));
  const narrowMqSheet = typeof matchMedia === "function" ? matchMedia("(max-width: 768px)") : null;
  const heroSheetName = document.getElementById("heroSheetName");
  const heroTabsSlot = document.getElementById("heroTabsSlot");
  const heroSaveBtn = /** @type {HTMLButtonElement} */ (document.getElementById("heroSaveBtn"));
  const heroSaveCount = document.getElementById("heroSaveCount");
  const menuBtn = /** @type {HTMLButtonElement} */ (document.getElementById("appMenuBtn"));
  const menuEl = document.getElementById("appMenu");
  const buildEl = document.getElementById("appMenuBuild");
  const panelCountEl = document.getElementById("panelToggleCount");
  const recentStrip = document.getElementById("recentStrip");
  const recentSep = document.querySelector(".recent-sep");
  const handleOpt = /** @type {HTMLInputElement} */ (document.getElementById("showPanelHandle"));
  const tableActions = document.getElementById("tableActions");

  // ── nagłówek: plik + arkusz ────────────────────────────────────────────────
  const tablePanel = document.querySelector(".table-panel");
  function syncFile() {
    const hasFile = !!(typeof workbook !== "undefined" && workbook && currentFileName);
    if (heroEl) heroEl.classList.toggle("has-file", hasFile);
    // bez pliku pole szukania nie ma czego szukać — chowamy je (zostaje „Narzędzia”)
    if (tablePanel) tablePanel.classList.toggle("no-data", !hasFile);
    if (heroTitleEl) {
      heroTitleEl.textContent = hasFile ? currentFileName : "Sheet Workbench";
      if (hasFile) heroTitleEl.setAttribute("title", currentFileName); else heroTitleEl.removeAttribute("title");
    }
    const sheet = typeof currentSheetName === "string" ? currentSheetName : "";
    if (heroSheetBtn) {
      heroSheetBtn.hidden = !(hasFile && sheet);
      // lista arkuszy ma też „Nowy arkusz / Zmień nazwę / Usuń” — otwiera się i przy jednym arkuszu
      heroSheetBtn.disabled = !hasFile;
      heroSheetBtn.classList.toggle("is-multi", !!hasFile);
      if (heroSheetName) heroSheetName.textContent = sheet;
      heroSheetBtn.setAttribute("aria-label", `${t("heroSheetSwitch")}: ${sheet}`);
      if (hasFile) heroSheetBtn.setAttribute("aria-expanded", heroSheetBtn.getAttribute("aria-expanded") || "false");
      else heroSheetBtn.removeAttribute("aria-expanded");
    }
    syncSave();
  }

  // Zakładki arkuszy z dołu tabeli → do nagłówka (desktop; na telefonie slot jest
  // ukryty CSS-em, a arkusz zmienia przycisk z nazwą). Element zostaje ten sam, więc
  // cała obsługa (klik, klawiatura, aria-selected) działa bez zmian.
  function mountSheetTabs() {
    if (typeof sheetTabsEl === "undefined" || !sheetTabsEl || !heroTabsSlot) return;
    if (sheetTabsEl.parentElement !== heroTabsSlot) heroTabsSlot.appendChild(sheetTabsEl);
    attachOverflowFade(sheetTabsEl);
  }

  // Przełączanie arkusza: przycisk z nazwą pod tytułem pliku — na KAŻDEJ szerokości
  // (Mateusz: „na telefonie idealnie, zrób to też na innych”). Telefon: dotychczasowy
  // arkusz od dołu (openSheetPicker). Szerzej: mała lista tuż pod przyciskiem.
  const sheetMenu = document.createElement("div");
  sheetMenu.className = "app-menu sheet-menu";
  sheetMenu.id = "sheetMenu";
  sheetMenu.setAttribute("role", "listbox");
  sheetMenu.hidden = true;
  document.body.appendChild(sheetMenu);
  function sheetMenuItems() { return /** @type {HTMLElement[]} */ (Array.from(sheetMenu.querySelectorAll(".sheet-menu-item, .sheet-op-item"))); }
  function closeSheetMenu(returnFocus) {
    if (sheetMenu.hidden) return;
    sheetMenu.hidden = true;
    heroSheetBtn.setAttribute("aria-expanded", "false");
    if (returnFocus) heroSheetBtn.focus();
  }
  function openSheetMenu(focusCurrent) {
    const names = (typeof workbook !== "undefined" && workbook && workbook.SheetNames) || [];
    sheetMenu.setAttribute("aria-label", t("heroSheetSwitch"));
    sheetMenu.replaceChildren(...names.map((name) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "app-menu-item sheet-menu-item";
      b.setAttribute("role", "option");
      const current = name === currentSheetName;
      b.setAttribute("aria-selected", String(current));
      const label = document.createElement("span");
      label.className = "app-menu-item-text";
      label.textContent = name;
      label.title = name;
      const mark = document.createElement("span");
      mark.setAttribute("aria-hidden", "true");
      mark.textContent = current ? "✓" : "";
      b.append(label, mark);
      b.addEventListener("click", () => {
        closeSheetMenu(false);
        if (name === currentSheetName) return;
        sheetSelect.value = name;
        loadBtn.click();
      });
      return b;
    }));
    if (typeof swbSheetOpsUi !== "undefined") sheetMenu.append(...swbSheetOpsUi.menuActions(() => closeSheetMenu(false), "app-menu-item"));
    const r = heroSheetBtn.getBoundingClientRect();
    const vw = document.documentElement.clientWidth;
    const width = Math.min(300, vw - 16);
    sheetMenu.style.width = `${width}px`;
    sheetMenu.style.left = `${Math.round(Math.max(8, Math.min(vw - width - 8, r.left - 6)))}px`;
    // Przycisk na dolnym pasku (wstążka, etap 4): pod nim brak miejsca — lista otwiera się w górę
    const below = window.innerHeight - r.bottom - 24, above = r.top - 24;
    const up = below < 240 && above > below;
    sheetMenu.style.maxHeight = `${Math.max(160, up ? above : below)}px`;
    sheetMenu.style.top = `${Math.round(r.bottom + 6)}px`;
    sheetMenu.hidden = false;
    if (up) sheetMenu.style.top = `${Math.round(Math.max(8, r.top - 6 - sheetMenu.offsetHeight))}px`;
    heroSheetBtn.setAttribute("aria-expanded", "true");
    if (focusCurrent) {
      const cur = sheetMenu.querySelector('[aria-selected="true"]') || sheetMenuItems()[0];
      if (cur) /** @type {HTMLElement} */ (cur).focus();
    }
  }
  if (heroSheetBtn) {
    heroSheetBtn.addEventListener("click", (e) => {
      if (heroSheetBtn.disabled) return;
      if (narrowMqSheet && narrowMqSheet.matches) {
        if (typeof openSheetPicker === "function") openSheetPicker();
        return;
      }
      e.stopPropagation();
      if (sheetMenu.hidden) openSheetMenu(e.detail === 0); else closeSheetMenu(false);
    });
    document.addEventListener("pointerdown", (e) => {
      if (sheetMenu.hidden || sheetMenu.contains(/** @type {Node} */ (e.target)) || heroSheetBtn.contains(/** @type {Node} */ (e.target))) return;
      closeSheetMenu(false);
    });
    document.addEventListener("keydown", (e) => {
      if (sheetMenu.hidden) return;
      if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeSheetMenu(true); return; }
      if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
      const items = sheetMenuItems();
      if (!items.length) return;
      const i = items.indexOf(/** @type {HTMLElement} */ (document.activeElement));
      const next = items[i < 0 ? 0 : (i + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length];
      e.preventDefault();
      next.focus();
    }, true);
    window.addEventListener("resize", () => closeSheetMenu(false), { passive: true });
  }

  // Menu karty arkusza (Mateusz 2026-11-20): prawy klik albo przytrzymanie palcem na karcie → polecenia dla
  // TEGO arkusza (Ustaw jako arkusz startowy, Nowy, Zmień nazwę, Usuń) — ta sama lista co pod nazwą arkusza.
  function openSheetTabMenu(tab, name) {
    if (typeof swbSheetOpsUi === "undefined" || !name) return;
    const items = swbSheetOpsUi.menuActions(() => closeSheetMenu(false), "app-menu-item", name).filter((el) => !el.classList.contains("app-menu-sep"));
    const cap = document.createElement("div");
    cap.className = "app-menu-cap";
    cap.textContent = name;
    sheetMenu.setAttribute("aria-label", t("sheetTabMenu", { name }));
    sheetMenu.replaceChildren(cap, ...items);
    const r = tab.getBoundingClientRect();
    const vw = document.documentElement.clientWidth;
    const width = Math.min(280, vw - 16);
    sheetMenu.style.width = `${width}px`;
    sheetMenu.style.left = `${Math.round(Math.max(8, Math.min(vw - width - 8, r.left)))}px`;
    sheetMenu.style.maxHeight = "";
    sheetMenu.style.top = `${Math.round(r.bottom + 6)}px`;
    sheetMenu.hidden = false;
    // karty stoją na dole — menu otwiera się w górę, gdy pod nimi brak miejsca
    if (r.bottom + 6 + sheetMenu.offsetHeight > window.innerHeight - 8) sheetMenu.style.top = `${Math.round(Math.max(8, r.top - 6 - sheetMenu.offsetHeight))}px`;
    items[0]?.focus({ preventScroll: true });
  }
  if (typeof sheetTabsEl !== "undefined" && sheetTabsEl) {
    const tabOf = (e) => e.target.closest?.(".sheet-tab[data-sheet]");
    sheetTabsEl.addEventListener("contextmenu", (e) => {
      const tab = tabOf(e);
      if (!tab) return;
      e.preventDefault();
      openSheetTabMenu(tab, tab.dataset.sheet);
    });
    // iOS nie wysyła contextmenu przy przytrzymaniu — liczymy sami (0,5 s, bez przesunięcia palca)
    let hold = 0, holdXY = null, held = false;
    sheetTabsEl.addEventListener("pointerdown", (e) => {
      const tab = tabOf(e);
      held = false;
      if (!tab || e.pointerType === "mouse") return;
      holdXY = [e.clientX, e.clientY];
      clearTimeout(hold);
      hold = setTimeout(() => { held = true; openSheetTabMenu(tab, tab.dataset.sheet); }, 500);
    });
    const cancelHold = () => { clearTimeout(hold); holdXY = null; };
    sheetTabsEl.addEventListener("pointermove", (e) => { if (holdXY && Math.hypot(e.clientX - holdXY[0], e.clientY - holdXY[1]) > 8) cancelHold(); });
    sheetTabsEl.addEventListener("pointerup", cancelHold);
    sheetTabsEl.addEventListener("pointercancel", cancelHold);
    // po przytrzymaniu puszczenie palca nie przełącza arkusza
    sheetTabsEl.addEventListener("click", (e) => { if (held) { held = false; e.stopImmediatePropagation(); e.preventDefault(); } }, true);
  }

  // ── Zapisz ─────────────────────────────────────────────────────────────────
  function pendingCount() {
    if (typeof pendingEdits === "undefined" || !pendingEdits) return 0;
    let n = 0;
    Object.values(pendingEdits).forEach((m) => { if (m) n += Object.keys(m).length; });
    if (typeof swbLayoutEdit !== "undefined") n += swbLayoutEdit.count();
    return n;
  }
  function syncSave() {
    if (!heroSaveBtn) return;
    const hasFile = !!(typeof workbook !== "undefined" && workbook);
    heroSaveBtn.hidden = !hasFile;
    const dirty = hasFile && typeof hasUnsavedChanges !== "undefined" && !!hasUnsavedChanges;
    const n = dirty ? pendingCount() : 0;
    heroSaveBtn.classList.toggle("is-dirty", dirty);
    // zwinięty nagłówek (telefon) chowa „Zapisz” — kropka przy uchwycie zostaje widoczna
    document.getElementById("heroGrip")?.classList.toggle("has-unsaved", dirty);
    if (heroSaveCount) {
      heroSaveCount.hidden = !(dirty && n > 0);
      heroSaveCount.textContent = n > 99 ? "99+" : String(n);
    }
    heroSaveBtn.setAttribute("aria-label", dirty && n ? t("heroSaveDirty", { changes: formatUnsavedCount(n) }) : t("heroSave"));
  }
  if (heroSaveBtn) {
    heroSaveBtn.addEventListener("click", () => {
      const save = typeof saveBtn !== "undefined" ? saveBtn : null;
      const saveAs = typeof saveAsBtn !== "undefined" ? saveAsBtn : null;
      if (save && !save.disabled) save.click();
      else if (saveAs && !saveAs.disabled) saveAs.click();
    });
  }

  // ── menu ⋯ ─────────────────────────────────────────────────────────────────
  function menuItems() {
    return /** @type {HTMLButtonElement[]} */ (Array.from(menuEl.querySelectorAll("button, a[href]"))).filter((el) => !el.disabled && el.offsetParent !== null);
  }
  // Menu mieszka w <body>, nie w nagłówku: nagłówek ma backdrop-filter (to tworzy
  // własny układ odniesienia dla position:fixed) i na telefonie overflow:hidden
  // (zwijanie) — menu w środku byłoby przycięte. Pozycję liczymy z przycisku.
  if (menuEl && menuEl.parentElement !== document.body) document.body.appendChild(menuEl);
  function placeMenu() {
    const r = menuBtn.getBoundingClientRect();
    const vw = document.documentElement.clientWidth;
    const width = Math.min(260, vw - 16);
    menuEl.style.width = `${width}px`;
    menuEl.style.top = `${Math.round(r.bottom + 8)}px`;
    menuEl.style.left = `${Math.round(Math.max(8, Math.min(vw - width - 8, r.right - width)))}px`;
    menuEl.style.maxHeight = `${Math.max(160, window.innerHeight - r.bottom - 20)}px`;
  }
  function setMenuOpen(open, opts = {}) {
    if (!menuEl || !menuBtn) return;
    menuEl.hidden = !open;
    menuBtn.setAttribute("aria-expanded", String(open));
    if (open) {
      placeMenu();
      // wskaźnik PL/EN liczy się z offsetLeft przycisków — w ukrytym menu było 0
      if (typeof updateLangSwitchIndicator === "function") updateLangSwitchIndicator();
      if (typeof swbSyncVersionItem === "function") swbSyncVersionItem();
      else if (buildEl && typeof APP_BUILD_VERSION !== "undefined") buildEl.textContent = APP_BUILD_VERSION;
      if (opts.focusFirst) { const first = menuItems()[0]; if (first) first.focus(); }
    } else if (opts.returnFocus) {
      menuBtn.focus();
    }
  }
  if (menuBtn && menuEl) {
    menuBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      setMenuOpen(menuEl.hidden, { focusFirst: e.detail === 0 }); // klawiatura → fokus w menu
    });
    document.addEventListener("pointerdown", (e) => {
      if (menuEl.hidden) return;
      if (menuEl.contains(/** @type {Node} */ (e.target)) || menuBtn.contains(/** @type {Node} */ (e.target))) return;
      setMenuOpen(false);
    });
    // Esc zamyka menu ZAWSZE, gdy jest otwarte — także gdy fokus został na przycisku ⋯
    // (otwarcie myszką). Faza capture: wcześniej niż globalny Esc apki (odznaczanie itd.).
    document.addEventListener("keydown", (e) => {
      if (e.key !== "Escape" || menuEl.hidden) return;
      e.preventDefault();
      e.stopPropagation();
      setMenuOpen(false, { returnFocus: menuEl.contains(document.activeElement) || document.activeElement === menuBtn });
    }, true);
    menuEl.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
      const items = menuItems();
      const i = items.indexOf(/** @type {HTMLButtonElement} */ (document.activeElement));
      const next = items[(i + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length];
      if (next) { e.preventDefault(); next.focus(); }
    });
    window.addEventListener("resize", () => { if (!menuEl.hidden) placeMenu(); }, { passive: true });
    // Zmiana języka w menu → odśwież napisy tworzone tutaj.
    menuEl.querySelectorAll(".lang-button").forEach((b) => b.addEventListener("click", () => setTimeout(() => { renderRecent(); syncFile(); }, 0)));
    // Linki do innych aplikacji otwierają nową kartę — menu niech się zamknie.
    menuEl.querySelectorAll("a[href]").forEach((a) => a.addEventListener("click", () => setMenuOpen(false)));
  }

  // ── „Narzędzia”: liczba działających filtrów ───────────────────────────────
  function syncPanelCount() {
    if (!panelCountEl) return;
    const snap = typeof lastAppliedFilters !== "undefined" ? lastAppliedFilters : null;
    const n = (snap && (snap.filtering || snap.marking) && typeof afCollectChips === "function" && currentHeaders.length)
      ? afCollectChips().length
      : 0;
    panelCountEl.hidden = n === 0;
    panelCountEl.textContent = String(n);
  }

  // Pasek aktywnych filtrów (filter-bar.js) przelicza się po każdej zmianie filtrów —
  // tam też odświeżamy licznik przy „Narzędzia” i pasek „Ostatnie” (zależy od danych).
  if (typeof window.renderActiveFilters === "function") {
    const origRender = window.renderActiveFilters;
    window.renderActiveFilters = function renderActiveFiltersAndCount(...args) {
      const r = origRender.apply(this, args);
      syncPanelCount();
      if (recentStrip && recentStrip.hidden === (typeof currentHeaders !== "undefined" && currentHeaders.length > 0)) renderRecent();
      return r;
    };
  }

  // ── „Ostatnie” zapytania ───────────────────────────────────────────────────
  function renderRecent() {
    if (!recentStrip || typeof qsHistoryLoad !== "function") return;
    const hasData = typeof currentHeaders !== "undefined" && currentHeaders.length > 0;
    const h = qsHistoryLoad();
    const pinnedKeys = new Set(h.pinned.map(qsHistoryKey));
    const list = [
      ...h.pinned.map((e) => ({ e, pinned: true })),
      ...h.recent.filter((e) => !pinnedKeys.has(qsHistoryKey(e))).map((e) => ({ e, pinned: false })),
    ].slice(0, RECENT_STRIP_MAX);
    const show = hasData && list.length > 0;
    recentStrip.hidden = !show;
    if (recentSep) /** @type {HTMLElement} */ (recentSep).hidden = !show;
    if (!show) { recentStrip.replaceChildren(); return; }
    const frag = document.createDocumentFragment();
    const label = document.createElement("span");
    label.className = "recent-label";
    label.textContent = t("recentLabel");
    frag.appendChild(label);
    list.forEach(({ e, pinned }) => {
      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = pinned ? "recent-chip is-pinned" : "recent-chip";
      const glyph = e.neg ? "≠ " : (e.mode && e.mode !== "contains" && typeof QS_FLAG_GLYPH !== "undefined" ? `${QS_FLAG_GLYPH[e.mode] || ""} ` : "");
      chip.textContent = `${glyph}${e.q}`;
      chip.title = e.q;
      chip.addEventListener("click", () => {
        if (typeof qsHistoryApply !== "function") return;
        qsHistoryApply({ inputEl: quickSearchEl, liveEl: document.getElementById("qsLiveResults"), wrapEl: quickSearchWrap }, e);
      });
      frag.appendChild(chip);
    });
    recentStrip.replaceChildren(frag);
    attachOverflowFade(recentStrip);
  }
  // Każda zmiana historii (nowe zapytanie, przypięcie, usunięcie, czyszczenie) przechodzi
  // przez qsHistorySave() w qs-history.js — owijamy ten jeden punkt, żeby pasek był świeży.
  if (typeof window.qsHistorySave === "function") {
    const origSave = window.qsHistorySave;
    window.qsHistorySave = function qsHistorySaveAndRefresh(...args) {
      const r = origSave.apply(this, args);
      queueMicrotask(renderRecent);
      return r;
    };
  }

  // ── uchwyt panelu (opcja) ──────────────────────────────────────────────────
  function applyHandleOpt(show) {
    rootEl.classList.toggle("no-panel-handle", !show);
  }
  if (handleOpt) {
    let show = true;
    try { show = localStorage.getItem(PANEL_HANDLE_KEY) !== "0"; } catch (_) {}
    handleOpt.checked = show;
    applyHandleOpt(show);
    handleOpt.addEventListener("change", () => {
      applyHandleOpt(handleOpt.checked);
      try { localStorage.setItem(PANEL_HANDLE_KEY, handleOpt.checked ? "1" : "0"); } catch (_) {}
    });
  }

  // ── S6 (audyt QoL 2026-11-06): uchwyt na telefonie nie zasłania tabeli ─────
  // Zamknięty uchwyt stoi przy lewej krawędzi na środku ekranu — na 390 px wchodził na kolumnę
  // numerów wierszy. Na wąskim dotyku chowamy go (wysuwa się za krawędź) podczas przewijania
  // tabeli i edycji komórki, a wraca ~1,2 s po ostatnim ruchu. Ta sama droga jest zawsze pod
  // przyciskiem „Narzędzia” na pasku. Klasa siedzi na SAMYM uchwycie (nie na <html>), żeby
  // przewijanie nie przeliczało stylów całej strony.
  const handleEl = /** @type {HTMLButtonElement} */ (document.getElementById("panelHandle"));
  const phoneMq = typeof matchMedia === "function" ? matchMedia("(max-width: 768px) and (pointer: coarse)") : null;
  if (handleEl && phoneMq) {
    let quietTimer = 0;
    let editing = false;
    const setQuiet = (on) => { if (handleEl.classList.contains("is-quiet") !== on) handleEl.classList.toggle("is-quiet", on); };
    const onScroll = () => {
      if (!phoneMq.matches || rootEl.classList.contains("sidebar-open")) return;
      setQuiet(true);
      clearTimeout(quietTimer);
      quietTimer = setTimeout(() => { if (!editing) setQuiet(false); }, 1200);
    };
    const scroller = typeof tableWrapEl !== "undefined" ? tableWrapEl : document.getElementById("tableWrap");
    if (scroller) scroller.addEventListener("scroll", onScroll, { passive: true });
    document.addEventListener("focusin", (e) => {
      if (!phoneMq.matches) return;
      const el = e.target;
      editing = !!(el && /** @type {Element} */ (el).matches && /** @type {Element} */ (el).matches("input.cell-editor, #formulaInput, #quickSearch, #nameBox"));
      if (editing) { clearTimeout(quietTimer); setQuiet(true); }
    });
    document.addEventListener("focusout", () => {
      if (!editing) return;
      editing = false;
      clearTimeout(quietTimer);
      quietTimer = setTimeout(() => setQuiet(false), 400);
    });
  }

  // ── S10: przykłady na pustym ekranie („Co potrafisz zrobić po otwarciu?”) ──
  // Klik = przykładowy plik + od razu właściwa funkcja, żeby zobaczyć rezultat, a nie opis.
  const examples = document.getElementById("emptyExamples");
  if (examples) {
    examples.addEventListener("click", async (e) => {
      const b = /** @type {HTMLButtonElement | null} */ (/** @type {Element} */ (e.target).closest("[data-example]"));
      if (!b || b.disabled) return;
      b.disabled = true;
      try {
        if (!workbook || currentFileName !== t("sampleFileName")) await loadSampleFile(); // cudzy plik: confirmDiscardChanges zapyta
        const ok = await new Promise((resolve) => {
          const t0 = performance.now();
          const tick = () => (typeof currentDisplayModel !== "undefined" && currentDisplayModel && currentDisplayModel.rows && currentDisplayModel.rows.length ? resolve(true)
            : performance.now() - t0 > 8000 ? resolve(false) : setTimeout(tick, 80));
          tick();
        });
        if (!ok) return;
        const kind = b.dataset.example;
        if (kind === "open") {
          if (quickSearchEl) quickSearchEl.value = "@wtoku";
          applyQuickSearch();
        } else if (kind === "anon" && typeof swbAnon !== "undefined") {
          swbAnon.open();
        } else if (kind === "report" && typeof openReport === "function") {
          openReport();
        }
      } finally {
        b.disabled = false;
      }
    });
  }

  // ── status („120 wierszy • rekord N”): gdzie mieszka ──────────────────────
  // Szeroki ekran: w nagłówku, obok nazwy arkusza. Telefon: w nagłówku brakowało
  // miejsca („120 wie…”), a w pasku między 🔧 a ▾ była wolna luka — tam trafia
  // (pomysł Mateusza, 2026-09-28). Ten sam element (#status), tylko przenoszony.
  const heroMeta = document.querySelector(".hero-meta");
  const toolbarEl = document.querySelector(".table-toolbar");
  const toolbarToggleBtn = /** @type {HTMLButtonElement} */ (document.getElementById("toolbarToggle"));
  const narrowMq = narrowMqSheet;
  function placeStatus() {
    if (typeof statusEl === "undefined" || !statusEl || !heroMeta || !toolbarEl) return;
    const narrow = !!(narrowMq && narrowMq.matches);
    // telefon: pod tabelą, obok sum (rząd z szukaniem jest pełny: [szukaj][Aa][⚒][▾])
    const foot = document.getElementById("tableFoot");
    if (narrow && foot && statusEl.parentElement !== foot) foot.prepend(statusEl);
    else if (narrow && !foot && statusEl.parentElement !== toolbarEl) toolbarEl.insertBefore(statusEl, toolbarToggleBtn);
    if (!narrow && statusEl.parentElement !== heroMeta) heroMeta.appendChild(statusEl);
  }
  if (narrowMq) {
    if (typeof narrowMq.addEventListener === "function") narrowMq.addEventListener("change", placeStatus);
    else if (typeof narrowMq.addListener === "function") narrowMq.addListener(placeStatus);
  }

  // ── panel narzędzi OBOK tabeli (paczka C, ≥1024 px) ─────────────────────────
  // Poniżej 1024 px panel zostaje wysuwaną nakładką (jak dotąd). Od 1024 px staje obok:
  // tabela dostaje lewy margines = szerokość panelu (CSS, klasa sidebar-docked),
  // a panel (dalej position:fixed — własne przewijanie) ustawiamy na wysokości tabeli.
  // Otwarty/zamknięty — zapamiętane (tylko świadome kliknięcia, nie start aplikacji).
  const DOCK_KEY = "swb-panel-docked-open-v1";
  const dockMq = typeof matchMedia === "function" ? matchMedia("(min-width: 1024px)") : null;
  const sidebarNode = document.querySelector(".sidebar");
  const tablePanelNode = document.querySelector(".table-panel");
  let dockAnimTimer = 0;
  function isDocked() { return !!(dockMq && dockMq.matches); }
  function syncDock() {
    const docked = isDocked();
    rootEl.classList.toggle("sidebar-docked", docked);
    if (!sidebarNode) return;
    if (!docked) {
      rootEl.style.removeProperty("--dock-top");
      return;
    }
    // Zmienne na :root dziedziczy cały dokument — zapis tej samej wartości i tak unieważnia
    // style tysięcy elementów, więc piszemy tylko przy realnej zmianie.
    setRootVar("--sidebar-w", `${Math.round(sidebarNode.getBoundingClientRect().width) || 320}px`);
    if (tablePanelNode) {
      const top = Math.round(tablePanelNode.getBoundingClientRect().top + (window.scrollY || 0));
      setRootVar("--dock-top", `${top}px`);
    }
  }
  function setRootVar(name, value) {
    if (rootEl.style.getPropertyValue(name) !== value) rootEl.style.setProperty(name, value);
  }
  function dockedInitialOpen() {
    // niski ekran (telefon poziomo) — panel zasłaniałby tabelę, startuje zamknięty
    // iPad w pionie: panel to szuflada NAD ekranem — na starcie zasłaniał „Otwórz plik…”
    if (!isDocked() && sidebarIsDrawer() && matchMedia("(pointer: coarse)").matches) return false;
    if (!isDocked()) return typeof matchMedia === "function" && matchMedia("(min-width: 769px) and (min-height: 501px)").matches;
    // Pasek ikon (frame-compact.js): na starcie panel jest otwarty tylko wtedy, gdy
    // użytkownik go przypiął — inaczej tabela dostaje całą szerokość.
    try { return localStorage.getItem("swb-panel-pinned-v1") === "1" && localStorage.getItem(DOCK_KEY) !== "0"; } catch (_) { return false; }
  }
  // Świadome przełączenie (🔧, uchwyt, ✕ w panelu) — zapamiętaj przy dokowaniu.
  if (typeof window.toggleSidebar === "function") {
    const origToggle = window.toggleSidebar;
    window.toggleSidebar = function toggleSidebarAndRemember(...args) {
      const r = origToggle.apply(this, args);
      if (isDocked()) { try { localStorage.setItem(DOCK_KEY, isSidebarOpen() ? "1" : "0"); } catch (_) {} }
      return r;
    };
  }
  if (typeof window.setSidebarOpen === "function") {
    const origSet = window.setSidebarOpen;
    window.setSidebarOpen = function setSidebarOpenDocked(open, ...rest) {
      syncDock();
      // płynny margines tabeli tylko przy otwarciu/zamknięciu/przypięciu (zob. .dock-anim w app.css)
      if (isDocked()) {
        rootEl.classList.add("dock-anim");
        clearTimeout(dockAnimTimer);
        dockAnimTimer = setTimeout(() => rootEl.classList.remove("dock-anim"), 340);
      }
      const r = origSet.call(this, open, ...rest);
      // Szerokość tabeli zmienia się bez zmiany okna — przelicz pasek przewijania w bok
      // i metryki nagłówków po przejściu (transition marginesu ~300 ms).
      if (isDocked()) {
        setTimeout(() => {
          if (typeof syncHorizontalScrollbar === "function") syncHorizontalScrollbar();
          if (typeof syncFrozenHeaderMetrics === "function") syncFrozenHeaderMetrics();
          if (typeof swbVirt !== "undefined" && swbVirt.isActive()) swbVirt.update(true);
        }, 340);
      }
      return r;
    };
  }
  const closeBtn = /** @type {HTMLButtonElement} */ (document.getElementById("sidebarCloseBtn"));
  if (closeBtn) closeBtn.addEventListener("click", () => {
    if (typeof toggleSidebar === "function" && isSidebarOpen()) window.toggleSidebar();
    const back = /** @type {HTMLButtonElement} */ (document.getElementById("panelToggle"));
    if (back) back.focus();
  });
  if (dockMq) {
    const onDockChange = () => { syncDock(); if (typeof syncSidebarHandle === "function") syncSidebarHandle(); };
    if (typeof dockMq.addEventListener === "function") dockMq.addEventListener("change", onDockChange);
    else if (typeof dockMq.addListener === "function") dockMq.addListener(onDockChange);
  }
  window.addEventListener("resize", () => syncDock(), { passive: true });
  if (typeof ResizeObserver === "function" && heroEl) new ResizeObserver(() => syncDock()).observe(heroEl);
  // Panel zmienia szerokość sam (szersze sekcje analiz, jednym skokiem) — margines tabeli
  // przy przypiętym panelu musi nadążać, inaczej panel nachodził na tabelę.
  if (typeof ResizeObserver === "function" && sidebarNode) new ResizeObserver(() => {
    if (isDocked() && rootEl.classList.contains("sidebar-open")) syncDock();
  }).observe(sidebarNode);

  // ── „Znajdź ustawienie…” ───────────────────────────────────────────────────
  // Filtruje sekcje panelu po tekście (tytuł sekcji, etykiety pól, przyciski, opisy).
  // Pasujące sekcje rozwija, resztę chowa; po wyczyszczeniu przywraca poprzedni stan.
  const finder = /** @type {HTMLInputElement} */ (document.getElementById("sidebarFinder"));
  const finderClear = /** @type {HTMLButtonElement} */ (document.getElementById("sidebarFinderClear"));
  const finderEmpty = document.getElementById("sidebarFinderEmpty");
  const normTxt = (x) => String(x || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ł/g, "l");
  let finderSnapshot = null; // Map<details, open> sprzed szukania
  function sectionText(det) {
    if (det._swbFindText) return det._swbFindText;
    const parts = [det.textContent];
    det.querySelectorAll("[data-hint-pl],[data-hint-en],[placeholder],[aria-label]").forEach((el) => {
      parts.push(el.getAttribute("data-hint-pl") || "", el.getAttribute("data-hint-en") || "", el.getAttribute("placeholder") || "", el.getAttribute("aria-label") || "");
    });
    det._swbFindText = normTxt(parts.join(" "));
    return det._swbFindText;
  }
  function runFinder() {
    if (!finder || !sidebarNode) return;
    const q = normTxt(finder.value.trim());
    const panels = /** @type {HTMLDetailsElement[]} */ (Array.from(sidebarNode.querySelectorAll("details.panel")));
    if (finderClear) finderClear.hidden = !q;
    sidebarNode.querySelectorAll(".finder-hit").forEach((el) => el.classList.remove("finder-hit"));
    if (!q) {
      panels.forEach((d) => { d.hidden = false; });
      /** @type {NodeListOf<HTMLElement>} */ (sidebarNode.querySelectorAll(".sidebar-group")).forEach((g) => { g.hidden = false; });
      if (finderSnapshot) { finderSnapshot.forEach((open, d) => { d.open = open; }); finderSnapshot = null; }
      if (finderEmpty) finderEmpty.hidden = true;
      return;
    }
    if (!finderSnapshot) finderSnapshot = new Map(panels.map((d) => [d, d.open]));
    const words = q.split(/\s+/).filter(Boolean);
    let any = 0;
    panels.forEach((d) => {
      const txt = sectionText(d);
      const hit = words.every((w) => txt.includes(w));
      d.hidden = !hit;
      if (hit) {
        any++;
        d.open = true;
        // podświetl konkretne pola, które pasują (etykiety / przyciski)
        d.querySelectorAll("label, button, .field-subtitle, summary").forEach((el) => {
          if (words.every((w) => normTxt(el.textContent + " " + (el.getAttribute("data-hint-pl") || "")).includes(w))) el.classList.add("finder-hit");
        });
      }
    });
    /** @type {NodeListOf<HTMLElement>} */ (sidebarNode.querySelectorAll(".sidebar-group")).forEach((g) => {
      g.hidden = !g.querySelector("details.panel:not([hidden])");
    });
    if (finderEmpty) finderEmpty.hidden = any > 0;
  }
  if (finder) {
    finder.addEventListener("input", runFinder);
    finder.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && finder.value) { e.preventDefault(); e.stopPropagation(); finder.value = ""; runFinder(); }
      if (e.key === "Enter") {
        e.preventDefault();
        const hit = /** @type {HTMLElement | null} */ (sidebarNode.querySelector(".finder-hit:not(summary)") || sidebarNode.querySelector("details.panel:not([hidden]) summary"));
        if (hit) { hit.scrollIntoView({ block: "center" }); const f = hit.matches("label") ? hit.querySelector("input,select,textarea,button") : hit; if (f) /** @type {HTMLElement} */ (f).focus(); }
      }
    });
  }
  if (finderClear) finderClear.addEventListener("click", () => { finder.value = ""; runFinder(); finder.focus(); });
  // zmiana języka = inne teksty sekcji → wyczyść pamięć tekstów
  document.querySelectorAll(".lang-button").forEach((b) => b.addEventListener("click", () => {
    sidebarNode && /** @type {NodeListOf<any>} */ (sidebarNode.querySelectorAll("details.panel")).forEach((d) => { d._swbFindText = null; });
  }));

  // ── start ──────────────────────────────────────────────────────────────────
  // Szukanie zawsze widoczne: dawny „tryb szybkiego szukania” jest teraz stanem stałym.
  if (typeof setReadingMode === "function") setReadingMode(true);
  mountSheetTabs();
  placeStatus();
  syncDock();
  attachOverflowFade(tableActions);
  // telefon: Edycja/Podgląd · zoom · Widok · Więcej w jednym przewijanym rzędzie
  attachOverflowFade(document.getElementById("toolbarMain"));
  syncFile();
  renderRecent();

  return { syncFile, syncSave, syncPanelCount, renderRecent, setMenuOpen, syncDock, isDocked, dockedInitialOpen, runFinder };
})();
