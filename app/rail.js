// @ts-check
// rail.js — szyna paneli przy wstążce (etap 3; docs/WSTAZKA.md, plan 2026-11-18-wstazka-etap3.md).
//
// Przy wstążce (body.rb-on) pasek ikon #sidebarRail ma 4 przyciski: Filtry (z licznikiem), Sortowanie,
// Formuły, Sprawdzanie wartości — i każdy przycisk (szyny, karty, ekranu Plik) pokazuje w panelu bocznym
// JEDEN panel: z tytułem, pinezką (≥ 1024 px) i ×. Wysuwanie nad tabelę, przypinanie, Esc i klik obok
// robi dalej frame-compact.js / app-frame.js — tu tylko zawężamy, co widać.
// Bez wstążki (telefon) panel działa jak dotąd: grupy, zakładki, „Znajdź ustawienie…”.

const swbRail = (() => {
  const root = document.documentElement;
  const rail = document.getElementById("sidebarRail");
  const sidebar = document.querySelector(".sidebar");
  const titleEl = document.getElementById("rbPaneTitle");
  if (!rail || !sidebar || !titleEl) return null;
  const tr = (k) => (typeof t === "function" ? t(k) : k);
  const RAIL = {
    filters: { panels: ["panel-text-filters", "panel-date-filter", "panel-smart-filters"], title: "rbRail_filters" },
    sort: { panels: ["panel-sort-workbench"], title: "rbRail_sort" },
    formulas: { panels: ["panel-formula-workbench"], title: "rbRail_formulas" },
    check: { panels: ["panel-validation"], title: "rbRail_check" },
  };
  const btns = /** @type {HTMLButtonElement[]} */ (Array.from(rail.querySelectorAll(".rb-rail-btn[data-rb-rail]")));
  let current = null; // { key, panels, title }
  // Stopka „Filtruj / Reset filtrów” leży na końcu długiej grupy filtrów — na telefonie ~1700 px niżej
  // (testerzy AI 2026-12-11). Przy panelu Filtry wychodzi z przewijanej części na stały dół panelu;
  // position:sticky odpada (rozjeżdżał trafianie palcem na iOS, app.css przy .sidebar-top).
  const filtersFoot = document.querySelector("#group-filters .sidebar-group-foot");
  const filtersFootHome = filtersFoot ? filtersFoot.parentElement : null;
  let releaseTimer = 0;

  // etap 7c: telefon z plikiem (body.ph-on) — ten sam tryb jednego panelu, panel na cały ekran (CSS)
  const ribbonOn = () => document.body.classList.contains("rb-on") || document.body.classList.contains("ph-on");
  const isOpen = () => root.classList.contains("sidebar-open");
  const docked = () => typeof appFrame !== "undefined" && appFrame.isDocked && appFrame.isDocked();
  const panelTitle = (id) => document.getElementById(id)?.querySelector("summary .panel-title")?.textContent.trim() || "";

  function apply() {
    const on = !!current && ribbonOn();
    root.classList.toggle("rb-pane", on);
    root.classList.toggle("rb-pane-single", on && current.panels.length === 1);
    const set = new Set(on ? current.panels : []);
    sidebar.querySelectorAll("details.panel").forEach((d) => d.classList.toggle("rb-pane-on", set.has(d.id)));
    sidebar.querySelectorAll(".sidebar-group").forEach((g) => g.classList.toggle("rb-pane-group", !!g.querySelector("details.panel.rb-pane-on")));
    if (filtersFoot && filtersFootHome) {
      const pinned = on && current.key === "filters";
      if (pinned && filtersFoot.parentElement !== sidebar) sidebar.appendChild(filtersFoot);
      else if (!pinned && filtersFoot.parentElement !== filtersFootHome) filtersFootHome.appendChild(filtersFoot);
      filtersFoot.classList.toggle("sidebar-foot-pinned", pinned);
    }
    titleEl.hidden = !on;
    titleEl.textContent = on ? (current.title ? tr(current.title) : panelTitle(current.panels[0])) : "";
    syncButtons();
  }

  // stan otwarty na przyciskach szyny i na przyciskach wstążki otwierających panel
  function syncButtons() {
    const open = !!current && ribbonOn() && isOpen();
    root.classList.toggle("panel-beside", open && current.panels.includes("panel-charts")); // wykresy stoją obok tabeli: zaznacza się w niej dane i patrzy na wynik
    btns.forEach((b) => {
      const v = String(open && current.key === b.dataset.rbRail);
      b.setAttribute("aria-pressed", v);
      b.setAttribute("aria-expanded", v);
    });
    document.querySelectorAll(".rb-btn[data-rb-panel]").forEach((/** @type {HTMLElement} */ b) => {
      b.setAttribute("aria-expanded", String(open && current.panels.includes(b.dataset.rbPanel)));
    });
  }

  // Jeden panel (albo komplet z szyny) — otwiera panel boczny tą samą drogą co pasek ikon.
  const LAST_KEY = "swb-rb-pane-v1";
  function readLast() { try { return JSON.parse(localStorage.getItem(LAST_KEY) || "null"); } catch (_) { return null; } }
  function show(panels, { key = "", title = "" } = {}) {
    clearTimeout(releaseTimer);
    current = { key, panels, title };
    try { localStorage.setItem(LAST_KEY, JSON.stringify(current)); } catch (_) { /* prywatne okno */ }
    panels.forEach((id) => { const d = /** @type {HTMLDetailsElement | null} */ (document.getElementById(id)); if (d) d.open = true; });
    const group = document.getElementById(panels[0])?.closest(".sidebar-group")?.id;
    if (docked() && typeof frameCompact !== "undefined" && group) frameCompact.openGroup(group);
    else if (typeof setSidebarOpen === "function") setSidebarOpen(true);
    apply();
    const scroll = document.getElementById("sidebarScroll");
    if (scroll) scroll.scrollTop = 0;
  }

  function close() {
    if (docked() && typeof frameCompact !== "undefined") frameCompact.closeFlyout();
    else if (typeof setSidebarOpen === "function") setSidebarOpen(false);
  }

  btns.forEach((b) => b.addEventListener("click", () => {
    const k = b.dataset.rbRail;
    if (isOpen() && current?.key === k && !root.classList.contains("panel-pinned")) { close(); return; }
    show(RAIL[k].panels, { key: k, title: RAIL[k].title });
  }));

  // Zamknięty panel: tryb jednego panelu zdejmujemy po zjechaniu (inaczej panel zmienia treść w ruchu);
  // fokus wraca na przycisk szyny, jeśli był w panelu.
  let wasOpen = isOpen();
  new MutationObserver(() => {
    const open = isOpen();
    if (open) restoreLast();
    if (open === wasOpen) { apply(); return; }
    wasOpen = open;
    if (open) { apply(); return; }
    const key = current?.key;
    if (key && (sidebar.contains(document.activeElement) || document.activeElement === document.body)) {
      btns.find((b) => b.dataset.rbRail === key)?.focus();
    }
    syncButtons();
    clearTimeout(releaseTimer);
    releaseTimer = setTimeout(() => { if (!isOpen()) { current = null; apply(); } }, 320);
  }).observe(root, { attributes: true, attributeFilter: ["class"] });

  // Kod aplikacji otwiera sekcję sam (details.open = true, np. menu komórki → Narzędzia edycji) —
  // przy wstążce panel pokazuje wtedy właśnie ją. Sekcje z bieżącego zestawu (Filtry = 3) pomijamy.
  // Uzbrojony dopiero po pierwszym kliknięciu / klawiszu: Safari po załadowaniu wysyła „toggle” dla sekcji
  // otwartych w HTML (Widok, Plik i arkusz) — to nie jest intencja kodu, a przełączyłoby przypięty panel.
  let armed = false;
  const arm = () => { armed = true; };
  document.addEventListener("pointerdown", arm, { capture: true, once: true });
  document.addEventListener("keydown", arm, { capture: true, once: true });
  sidebar.addEventListener("toggle", (e) => {
    const d = /** @type {HTMLDetailsElement} */ (e.target);
    if (!armed || !ribbonOn() || !d.matches?.("details.panel") || !d.open) return;
    if (current && current.panels.includes(d.id)) return;
    if (!current && !isOpen()) return;
    const railKey = Object.keys(RAIL).find((k) => RAIL[k].panels.includes(d.id));
    show(railKey ? RAIL[railKey].panels : [d.id], railKey ? { key: railKey, title: RAIL[railKey].title } : {});
  }, true);

  // licznik filtrów — ten sam co przy 🔧 / starym pasku ikon
  const countSrc = document.getElementById("panelToggleCount");
  const countEl = document.getElementById("rbRailFilterCount");
  function syncCount() {
    if (!countSrc || !countEl) return;
    countEl.hidden = countSrc.hidden;
    countEl.textContent = countSrc.textContent;
    const b = btns.find((x) => x.dataset.rbRail === "filters");
    if (b) b.setAttribute("aria-label", countSrc.hidden ? tr("rbRail_filters") : `${tr("rbRail_filters")}, ${countSrc.textContent}`);
  }
  if (countSrc) new MutationObserver(syncCount).observe(countSrc, { attributes: true, childList: true, characterData: true, subtree: true });

  function labels() {
    btns.forEach((b) => {
      const txt = tr(RAIL[b.dataset.rbRail].title);
      b.setAttribute("aria-label", txt);
      b.dataset.hintPl = b.dataset.hintEn = txt;
    });
    syncCount();
    apply();
  }
  // 769–1023 px: szyna zaczyna się na wysokości tabeli (≥ 1024 liczy to app-frame przez --dock-top)
  function placeTop() {
    const tp = document.querySelector(".table-panel");
    if (tp && ribbonOn()) root.style.setProperty("--rb-rail-top", `${Math.round(tp.getBoundingClientRect().top)}px`);
  }
  window.addEventListener("resize", () => requestAnimationFrame(placeTop), { passive: true });
  requestAnimationFrame(placeTop);
  // wstążka znika (telefon) → panel wraca do zwykłego układu
  document.addEventListener("swb:ribbon", () => { if (!ribbonOn()) current = null; apply(); requestAnimationFrame(placeTop); });
  // PRZYPIĘTY panel otwarty bez wybranego panelu (po przeładowaniu; start bywa otwórz–zamknij–otwórz)
  // wraca do ostatnio oglądanego panelu; bez zapisu — cały panel, jak dawniej. Wysuwany panel otwierany
  // z kodu niczego nie zawęża (sekcję, którą kod otworzy, pokaże nasłuch „toggle” niżej).
  function restoreLast() {
    if (current || !ribbonOn() || !root.classList.contains("panel-pinned")) return;
    const last = readLast();
    if (last && last.panels?.every((id) => document.getElementById(id))) current = last;
  }
  if (isOpen()) restoreLast();
  labels();

  // pasek telefonu włącza się / wyłącza (ribbon.js placePhone) — jak przy wstążce
  document.addEventListener("swb:phone", () => { if (!ribbonOn()) current = null; apply(); });
  // Filtry (rząd Szukaj na telefonie) — ten sam zestaw co przycisk Filtry szyny
  function showKey(k) {
    if (!RAIL[k]) return;
    if (isOpen() && current?.key === k) { close(); return; }
    show(RAIL[k].panels, { key: k, title: RAIL[k].title });
  }
  return { show, showKey, close, labels, current: () => current };
})();
