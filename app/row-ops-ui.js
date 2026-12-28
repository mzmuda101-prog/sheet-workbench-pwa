// @ts-check
// row-ops-ui.js — wstawianie i usuwanie WIERSZY i KOLUMN arkusza (audyt testerów nr 13, etap 2;
// plan zaakceptowany przez Mateusza 2026-12-11: output/PLAN-wstawianie-wierszy.md).
//
// Gdzie (jedna funkcja — menu kontekstowe wolno powtarzać polecenia):
//   • wstążka, Narzędzia główne → Komórki: „Wstaw ▾” i „Usuń ▾” (ribbon.js ACTS rowOpsIns/rowOpsDel);
//   • menu komórki (prawy klik / przytrzymanie): wiersz powyżej / poniżej, usuń wiersz (filter-bar.js);
//   • menu numeru wiersza i litery kolumny (prawy klik / przytrzymanie) — jak w Excelu;
//   • Ctrl/⌘++ i Ctrl/⌘+−: całe wiersze / kolumny zaznaczone = od razu, inaczej małe menu wyboru
//     (odpowiednik okna „Wstaw” Excela).
// Jak: rdzeń app/row-ops.js na pliku z bieżącymi poprawkami → ciche ponowne wczytanie → krok Cofnij
// „cały plik” (sheet-ops-ui.js apply), w dymku przycisk Cofnij. Usuwanie bez okna potwierdzenia.
// Filtr (wyrocznia Excela, plan pkt 3): usuwamy dokładnie zaznaczone, widoczne wiersze arkusza;
// wstawianie działa normalnie. Sortowanie jest u nas tylko w widoku: „powyżej” = nad tym wierszem w pliku.
// Puste wiersze w środku danych tabela pokazuje zawsze; lista `kept` trzyma wstawione kolumny i wiersze
// za ostatnim wierszem z danymi, żeby zakres tabeli je obejmował (table.js buildRows, build-rows-core.js).

const swbRowOpsUi = (() => {
  // ── wstawione puste wiersze/kolumny do pokazania (0-based, indeksy arkusza) ──
  const keptBy = new Map(); // arkusz → { rows: Set, cols: Set }
  let keptFile = null;
  function keptMap() {
    if (keptFile !== (typeof currentFileName !== "undefined" ? currentFileName : null)) { keptBy.clear(); keptFile = currentFileName; }
    return keptBy;
  }
  function kept(sheet) {
    const e = keptMap().get(sheet);
    return e && (e.rows.size || e.cols.size) ? { rows: [...e.rows], cols: [...e.cols] } : null;
  }
  // shortcut: po Cofnij/Ponów lista nie wraca — najwyżej widać pusty wiersz, który i tak był w pliku
  function shiftKept(sheet, axis, kind, at, count) {
    const m = keptMap();
    if (!m.has(sheet)) m.set(sheet, { rows: new Set(), cols: new Set() });
    const e = m.get(sheet);
    const set = axis === "row" ? e.rows : e.cols;
    const a0 = at - 1, end0 = a0 + count - 1;
    const next = new Set();
    for (const v of set) {
      if (kind === "ins") next.add(v >= a0 ? v + count : v);
      else if (v < a0) next.add(v);
      else if (v > end0) next.add(v - count);
    }
    if (kind === "ins") for (let v = a0; v <= end0; v++) next.add(v);
    set.clear();
    next.forEach((v) => set.add(v));
  }

  // lista wraca, gdy wczytanie pliku po operacji się nie uda (sheet-ops-ui.js holdFile)
  function holdKept() {
    const copy = [...keptMap()].map(([k, e]) => /** @type {const} */ ([k, { rows: new Set(e.rows), cols: new Set(e.cols) }]));
    return () => { const m = keptMap(); m.clear(); copy.forEach(([k, e]) => m.set(k, e)); };
  }

  // ── co jest zaznaczone ───────────────────────────────────────────────────────
  // { rows: [indeksy arkusza 0-based, rosnąco], c0, c1 (kolumny arkusza 0-based), derived, wholeRows, wholeCols, viewCol }
  function target({ quiet = false } = {}) {
    const say = (k) => { if (!quiet) toast(t(k), "info"); return null; };
    if (typeof workbook === "undefined" || !workbook || !currentSheetName) return null;
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide") return say("roNotWide");
    const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
    let rows = [];
    let v0, v1;
    if (rect) {
      for (let i = rect.rowStart; i <= rect.rowEnd; i++) {
        const row = rect.model.rows[i];
        if (row && Number.isFinite(row.rowIndex0)) rows.push(row.rowIndex0);
      }
      v0 = rect.colMin; v1 = rect.colMax;
    } else if (focusedCellState) {
      const row = getRowByKey(focusedCellState.rowKey);
      if (row && Number.isFinite(row.rowIndex0)) rows.push(row.rowIndex0);
      v0 = v1 = focusedCellState.colIndex0;
    }
    rows = [...new Set(rows)].sort((a, b) => a - b);
    if (!rows.length) return say("fmtPickCell");
    const real = typeof swbRealHeaderCount === "function" ? swbRealHeaderCount() : currentDisplayModel.headers.length;
    const last = currentDisplayModel.headers.length - 1;
    return {
      rows,
      c0: currentStartCol + v0,
      c1: currentStartCol + Math.min(v1, real - 1),
      derived: v0 > real - 1,
      // bez zakresu: Shift+Spacja podświetla cały wiersz samym trybem zaznaczenia (table.js)
      wholeRows: rect ? rect.colMin === 0 && rect.colMax >= last : !isCellSelectionMode() && !isPreRowKey(focusedCellState.rowKey),
      wholeCols: !!rect && rect.rowStart === 0 && rect.rowEnd === rect.model.rows.length - 1 && rect.model.rows.length > 1,
      viewCol: v0,
    };
  }
  const runsOf = (rows) => { // ciągłe kawałki → [{ at (1-based), count }], od dołu
    const out = [];
    for (const r of rows) {
      const p = out[out.length - 1];
      if (p && p.at + p.count - 1 === r) p.count++;
      else out.push({ at: r + 1, count: 1 });
    }
    return out.reverse();
  };

  // ── operacja ─────────────────────────────────────────────────────────────────
  const REASON = { arraySplit: "roArraySplit", tableHeader: "roTableHeader", tableAllRows: "roTableAllRows", noRoom: "roNoRoom" };
  let busy = false;
  /** @param {"ins"|"del"} kind @param {"row"|"col"} axis @param {"before"|"after"} [side] */
  async function run(kind, axis, side = "before") {
    if (busy) return false;
    const tg = target();
    if (!tg) return false;
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return false;
    if (axis === "col" && tg.derived) { toast(t("roDerived"), "info"); return false; }
    let ops;
    if (axis === "row") {
      const n = tg.rows.length;
      if (kind === "ins") ops = [{ at: (side === "after" ? tg.rows[n - 1] + 1 : tg.rows[0]) + 1, count: n }];
      else ops = runsOf(tg.rows);
    } else {
      const n = tg.c1 - tg.c0 + 1;
      ops = [{ at: (kind === "ins" && side === "after" ? tg.c1 + 1 : tg.c0) + 1, count: n }];
    }
    const total = ops.reduce((s, o) => s + o.count, 0);
    const key = `${kind === "ins" ? "Ins" : "Del"}${axis === "row" ? "Rows" : "Cols"}`;
    const sheet = currentSheetName;
    const sel = { ...tg, ops, kind, axis, rowKey: `wide:${tg.rows[0]}` };
    busy = true;
    try {
      const ok = await swbSheetOpsUi.apply(async (zip) => {
        for (const o of ops) {
          const res = await swbRowOps.apply(zip, { sheet, axis, kind, at: o.at, count: o.count, newColumnBase: t("tableEmptyCol") });
          if (!res.ok) {
            const err = /** @type {any} */ (new Error(res.reason));
            err.i18nKey = REASON[res.reason] || "roFailed";
            err.i18nParams = { name: res.detail || "", ref: res.detail || "" };
            throw err;
          }
        }
        // dopiero po udanej operacji — ponowne wczytanie (w apply) rysuje już z nową listą
        for (const o of ops) shiftKept(sheet, axis, kind, o.at, o.count);
        return sheet;
      }, () => t(`roDone${key}`, { n: total }), {
        undo: t(`roStep${key}`, { n: total }),
        shift: ops.map((o) => ({ axis, kind, at: o.at, count: o.count })),
        anchor: kind === "ins" && axis === "row" ? { row: side === "after" ? tg.rows[tg.rows.length - 1] : tg.rows[0], after: side === "after" } : null,
        sel, // co zaznaczyć po Cofnij
        undoKey: "roUndone",
        redoKey: "roRedone",
        failKey: "roFailed",
        toast: () => undoToast(),
      });
      if (ok) reselect(sel);
      return ok;
    } finally {
      busy = false;
    }
  }
  // Cofnij w dymku działa tylko na TEN krok (jak przy „Formatuj jako tabelę”)
  function undoToast() {
    const step = undoStack[undoStack.length - 1];
    return {
      action: t("undoAction"),
      onAction: () => {
        if (typeof undoCloseStep === "function") undoCloseStep();
        if (undoStack[undoStack.length - 1] !== step || !undoLast()) toast(t("undoStepGone"), "info");
      },
    };
  }
  // Zaznaczenie po operacji: nowe wiersze/kolumny (jak Excel), po usunięciu — to, co weszło na ich miejsce.
  function reselect(sel) {
    try {
      const view = typeof swbSelView === "function" ? swbSelView() : currentDisplayModel;
      if (!view || !view.rows || !view.rows.length) return;
      const keyAt = (r0) => {
        const exact = view.rows.find((row) => row.rowIndex0 === r0); // w widoku posortowanym „pierwszy dalszy” to inny wiersz
        if (exact) return getRowSelectionKey(exact);
        if (sel.kind === "ins") return null; // nowego wiersza nie widać: sąsiad to cudze dane, pisanie by je nadpisało
        let best = null;
        for (const row of view.rows) {
          if (!Number.isFinite(row.rowIndex0)) continue;
          if (row.rowIndex0 >= r0) { best = row; break; }
          best = row;
        }
        return best ? getRowSelectionKey(best) : null;
      };
      const lastCol = (view.headers?.length || 1) - 1;
      const first = sel.ops.reduce((a, b) => (b.at < a.at ? b : a)); // najwyższy kawałek
      const { scrollTop, scrollLeft } = tableWrapEl;
      if (sel.axis === "row") {
        const k1 = keyAt(first.at - 1);
        const k2 = sel.kind === "ins" ? keyAt(first.at - 1 + first.count - 1) : k1;
        if (!k1 || !k2) { setSelectedCell("", -1); setFocusedCell("", -1); return; }
        if (sel.wholeRows && typeof swbSelectWholeRows === "function") {
          setFocusedCell(k1, 0, { scroll: true });
          tableWrapEl.scrollLeft = scrollLeft;
          swbSelectWholeRows(k1, k2);
        }
        else { setFocusedCell(k1, Math.min(sel.viewCol, lastCol), { scroll: true }); if (k2 !== k1) setSelectedCell(k2, Math.min(sel.viewCol, lastCol), { scroll: false }); }
      } else {
        const c = Math.max(0, Math.min(lastCol, first.at - 1 - currentStartCol));
        const c2 = sel.kind === "ins" ? Math.min(lastCol, c + first.count - 1) : c;
        const k = focusedCellState?.rowKey || (view.rows.some((row) => getRowSelectionKey(row) === sel.rowKey) ? sel.rowKey : getRowSelectionKey(view.rows[0]));
        setFocusedCell(k, c, { scroll: true });
        if (sel.wholeCols && typeof swbSelectWholeCols === "function") { tableWrapEl.scrollTop = scrollTop; swbSelectWholeCols(c, c2); }
        else if (c2 !== c) setSelectedCell(k, c2, { scroll: false });
      }
      if (typeof giveGridDomFocus === "function") giveGridDomFocus();
    } catch { /* zaznaczenie pomocnicze — operacja już się udała */ }
  }

  // ── pozycje menu ─────────────────────────────────────────────────────────────
  // Etykiety z liczbą, gdy zaznaczono więcej niż jeden wiersz/kolumnę.
  function items(which, tg = target({ quiet: true })) {
    const nr = tg ? tg.rows.length : 1;
    const nc = tg ? Math.max(1, tg.c1 - tg.c0 + 1) : 1;
    const lab = (one, many, n) => (n > 1 ? t(many, { n }) : t(one));
    const rowIns = [
      { id: "ins-row-above", label: lab("roInsRowAbove", "roInsRowsAbove", nr), ico: "rowAbove", run: () => run("ins", "row", "before") },
      { id: "ins-row-below", label: lab("roInsRowBelow", "roInsRowsBelow", nr), ico: "rowBelow", run: () => run("ins", "row", "after") },
    ];
    const colIns = [
      { id: "ins-col-left", label: lab("roInsColLeft", "roInsColsLeft", nc), ico: "colLeft", run: () => run("ins", "col", "before") },
      { id: "ins-col-right", label: lab("roInsColRight", "roInsColsRight", nc), ico: "colRight", run: () => run("ins", "col", "after") },
    ];
    const rowDel = { id: "del-row", label: lab("roDelRow", "roDelRows", nr), ico: "delRow", danger: true, run: () => run("del", "row") };
    const colDel = { id: "del-col", label: lab("roDelCol", "roDelCols", nc), ico: "delCol", danger: true, run: () => run("del", "col") };
    if (which === "ins") return [...rowIns, ...colIns];
    if (which === "del") return [rowDel, colDel];
    if (which === "rows") return [...rowIns, rowDel];
    if (which === "cols") return [...colIns, colDel];
    return [];
  }
  // dla menu komórki (filter-bar.js): te same pozycje w jego formacie { id, label, run }
  function cellMenuItems() {
    if (typeof swbIsEditMode === "function" && !swbIsEditMode()) return [];
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide") return [];
    return items("rows").map((it) => ({ id: it.id, label: it.label, run: () => { if (typeof closeCellMenu === "function") closeCellMenu(); it.run(); } }));
  }

  // ── własne małe menu (wstążka, numer wiersza, litera kolumny, skrót) ─────────
  const SVG = {
    rowAbove: '<rect x="3" y="12" width="18" height="8" rx="1"/><path d="M12 3v6M9 6h6"/>',
    rowBelow: '<rect x="3" y="4" width="18" height="8" rx="1"/><path d="M12 15v6M9 18h6"/>',
    colLeft: '<rect x="12" y="3" width="8" height="18" rx="1"/><path d="M3 12h6M6 9v6"/>',
    colRight: '<rect x="4" y="3" width="8" height="18" rx="1"/><path d="M15 12h6M18 9v6"/>',
    delRow: '<rect x="3" y="8" width="18" height="8" rx="1"/><path d="m10 10 4 4M14 10l-4 4"/>',
    delCol: '<rect x="8" y="3" width="8" height="18" rx="1"/><path d="m10 10 4 4M14 10l-4 4"/>',
  };
  let menuEl = null;
  let menuFrom = null; // przycisk/komórka, na które wraca fokus
  function ensureMenu() {
    if (menuEl) return menuEl;
    menuEl = document.createElement("div");
    menuEl.className = "app-menu ro-menu";
    menuEl.id = "rowOpsMenu";
    menuEl.setAttribute("role", "menu");
    menuEl.hidden = true;
    document.body.appendChild(menuEl);
    menuEl.addEventListener("keydown", (e) => {
      const list = /** @type {HTMLElement[]} */ (Array.from(menuEl.querySelectorAll("button")));
      const i = list.indexOf(/** @type {HTMLElement} */ (document.activeElement));
      if (e.key === "ArrowDown") { e.preventDefault(); list[(i + 1) % list.length]?.focus(); }
      else if (e.key === "ArrowUp") { e.preventDefault(); list[(i - 1 + list.length) % list.length]?.focus(); }
      else if (e.key === "Tab") closeMenu(false);
    });
    document.addEventListener("pointerdown", (e) => {
      if (!menuEl.hidden && !menuEl.contains(/** @type {Node} */ (e.target)) && !(menuFrom && menuFrom.contains && menuFrom.contains(/** @type {Node} */ (e.target)))) closeMenu(false);
    }, true);
    window.addEventListener("resize", () => closeMenu(false), { passive: true });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !menuEl.hidden) { e.preventDefault(); e.stopPropagation(); closeMenu(true); }
    }, true);
    return menuEl;
  }
  function closeMenu(refocus) {
    if (!menuEl || menuEl.hidden) return;
    swbMenuGuard = null;
    menuEl.hidden = true;
    if (menuFrom && menuFrom.getAttribute && menuFrom.hasAttribute("aria-expanded")) menuFrom.setAttribute("aria-expanded", "false");
    if (refocus && menuFrom && menuFrom.focus) menuFrom.focus({ preventScroll: true });
    menuFrom = null;
  }
  // at: element (menu pod nim) albo punkt { x, y } (prawy klik / palec)
  function openMenu(which, at, { from = null, keyboard = false } = {}) {
    const list = items(which);
    if (!list.length || typeof workbook === "undefined" || !workbook) return false;
    const m = ensureMenu();
    if (!m.hidden && menuFrom === (from || at) && at instanceof Element) { closeMenu(false); return false; }
    closeMenu(false);
    const restoreSelection = swbKeepSelection(() => closeMenu(true));
    m.setAttribute("aria-label", t(which === "del" || which === "delKey" ? "roMenuDelAria" : "roMenuInsAria"));
    m.replaceChildren(...list.map((it) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = `app-menu-item ro-mi ro-${it.id}${it.danger ? " is-danger" : ""}`;
      b.setAttribute("role", "menuitem");
      b.dataset.roOp = it.id;
      const s = document.createElementNS("http://www.w3.org/2000/svg", "svg");
      ["viewBox:0 0 24 24", "width:16", "height:16", "fill:none", "stroke:currentColor", "stroke-width:2", "stroke-linecap:round", "stroke-linejoin:round", "aria-hidden:true"]
        .forEach((p) => { const i = p.indexOf(":"); s.setAttribute(p.slice(0, i), p.slice(i + 1)); });
      s.innerHTML = SVG[it.ico];
      const txt = document.createElement("span");
      txt.className = "app-menu-item-text";
      txt.textContent = it.label;
      b.append(s, txt);
      b.addEventListener("click", () => { closeMenu(false); if (restoreSelection()) it.run(); });
      return b;
    }));
    m.hidden = false;
    menuFrom = from || (at instanceof Element ? at : null);
    if (menuFrom && menuFrom.hasAttribute && menuFrom.hasAttribute("aria-expanded")) menuFrom.setAttribute("aria-expanded", "true");
    // pozycja: pod przyciskiem (albo nad nim przy dolnej krawędzi — pasek na telefonie) / przy punkcie
    const vw = document.documentElement.clientWidth;
    const vh = window.innerHeight;
    const w = m.offsetWidth || 240;
    const h = m.offsetHeight || 200;
    let x, y;
    if (at instanceof Element) {
      const r = at.getBoundingClientRect();
      x = r.left;
      y = vh - r.bottom - 8 < h && r.top > vh - r.bottom ? r.top - h - 6 : r.bottom + 6;
    } else { x = at.x; y = at.y + 4 + h > vh - 8 ? Math.max(8, at.y - h - 4) : at.y + 4; }
    m.style.left = `${Math.round(Math.max(8, Math.min(vw - w - 8, x)))}px`;
    m.style.top = `${Math.round(Math.max(8, y))}px`;
    // fokus na pierwszej pozycji tylko z klawiatury (jak menu komórki) — palcem wyglądał na wybraną
    if (keyboard || (from && from.matches && from.matches(":focus-visible"))) /** @type {HTMLElement | null} */ (m.querySelector("button"))?.focus();
    return true;
  }

  // ── numer wiersza i litera kolumny: prawy klik / przytrzymanie ───────────────
  // Jak Excel: klik poza zaznaczeniem najpierw zaznacza ten wiersz (kolumnę), potem menu.
  function headTarget(el) {
    const td = el && el.closest ? el.closest("#dataTable tr[data-row-key] > td.row-head") : null;
    if (td) return { kind: "rows", el: td, key: /** @type {HTMLElement} */ (td.parentElement).dataset.rowKey };
    const th = el && el.closest ? el.closest("#dataTable thead tr.guide-row th.guide-cell") : null;
    if (th) return { kind: "cols", el: th, col: /** @type {HTMLTableCellElement} */ (th).cellIndex - 1 };
    return null;
  }
  function selectForHead(h) {
    const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
    if (h.kind === "rows") {
      const inSel = rect && rect.rowKeys.has(h.key) && rect.colMin === 0;
      if (!inSel && typeof swbSelectWholeRows === "function") swbSelectWholeRows(h.key, h.key);
    } else {
      const inSel = rect && h.col >= rect.colMin && h.col <= rect.colMax && rect.rowStart === 0;
      if (!inSel && typeof swbSelectWholeCols === "function") swbSelectWholeCols(h.col, h.col);
    }
  }
  function canEdit() {
    return typeof workbook !== "undefined" && !!workbook && !!currentDisplayModel && currentDisplayModel.mode === "wide"
      && (typeof swbIsEditMode !== "function" || swbIsEditMode());
  }
  function bindHeads() {
    const tableEl = document.getElementById("dataTable");
    if (!tableEl) return;
    tableEl.addEventListener("contextmenu", (e) => {
      const h = headTarget(swbTouchEl(e));
      if (!h || !canEdit()) return;
      e.preventDefault();
      selectForHead(h);
      openMenu(h.kind, { x: e.clientX, y: e.clientY });
    });
    // palec: przytrzymanie ~0,5 s bez ruchu (listenery passive — nie blokują przewijania)
    let timer = 0, sx = 0, sy = 0;
    const cancel = () => { if (timer) { clearTimeout(timer); timer = 0; } };
    tableEl.addEventListener("touchstart", (e) => {
      cancel();
      if (e.touches.length !== 1) return;
      const h = headTarget(swbTouchEl(e));
      if (!h || !canEdit()) return;
      sx = e.touches[0].clientX; sy = e.touches[0].clientY;
      timer = window.setTimeout(() => {
        timer = 0;
        selectForHead(h);
        if (openMenu(h.kind, { x: sx, y: sy }) && typeof suppressCellClickUntil !== "undefined") suppressCellClickUntil = Date.now() + 600;
        if (navigator.vibrate) { try { navigator.vibrate(10); } catch { /* bez wibracji */ } }
      }, 500);
    }, { passive: true });
    tableEl.addEventListener("touchmove", (e) => { const p = e.touches[0]; if (timer && p && Math.hypot(p.clientX - sx, p.clientY - sy) > 10) cancel(); }, { passive: true });
    tableEl.addEventListener("touchend", cancel, { passive: true });
    tableEl.addEventListener("touchcancel", cancel, { passive: true });
  }

  // ── Ctrl/⌘++ i Ctrl/⌘+− ───────────────────────────────────────────────────────
  function onKey(e) {
    if (!swbMod(e) || e.altKey || !canEdit()) return;
    const plus = e.key === "+" || e.code === "NumpadAdd" || (e.key === "=" && e.shiftKey);
    const minus = e.key === "-" || e.key === "−" || e.code === "NumpadSubtract";
    if (!plus && !minus) return;
    // pisanie w polu (edytor komórki, szukanie, okna) — skrót należy do pola / przeglądarki
    const a = /** @type {HTMLElement | null} */ (document.activeElement);
    if (a && (a.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName))) return;
    if (typeof activeCellEditor !== "undefined" && activeCellEditor) return;
    const tg = target({ quiet: true });
    if (!tg) return;
    e.preventDefault(); // zamiast powiększenia przeglądarki — jak w Excelu
    const kind = plus ? "ins" : "del";
    if (tg.wholeRows && !tg.wholeCols) { run(kind, "row"); return; }
    if (tg.wholeCols && !tg.wholeRows) { run(kind, "col"); return; }
    const cell = typeof findCellElement === "function" && focusedCellState ? findCellElement(focusedCellState) : null;
    openMenu(kind, cell || { x: window.innerWidth / 2, y: window.innerHeight / 3 }, { keyboard: true, from: cell });
  }

  function init() {
    bindHeads();
    document.addEventListener("keydown", onKey);
  }

  return { init, run, target, undoToast, reselect, kept, holdKept, items, cellMenuItems, openMenu, closeMenu };
})();

document.addEventListener("DOMContentLoaded", () => swbRowOpsUi.init());
