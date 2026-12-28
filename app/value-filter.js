// @ts-check
// value-filter.js — „Filtruj wartości…” z menu nagłówka kolumny: lista wartości z ptaszkami, jak autofiltr Excela.
//
// To nie jest drugi filtr, tylko jeszcze jeden warunek tego samego przebiegu (swbBuildRowFilter): widać go na pasku
// aktywnych filtrów, wchodzi do zapisanych widoków i idzie za kolumną przez swbViews (filter-bar.js). Warunki
// „Kolumna:="wartość"” z „Pokaż tylko takie / Ukryj takie” lista przejmuje: pokazuje je jako ptaszki, a po
// zatwierdzeniu znikają z pola szukania. Zapytanie tekstowe nie wystarcza na samą listę: psują je wartości
// z „&&”, cudzysłowem czy klamrą, a zwykłe szukanie w tym polu zdejmowałoby filtr kolumny.
//
// Stan: columnValueFilters (core.js), nazwa kolumny → { neg, vals: klucz → tekst z tabeli }.
//   neg = false: widać tylko te wartości; neg = true: widać wszystkie oprócz tych (nowa wartość też).
// Wartość = tekst, który widać w tabeli, bez różnicy wielkości liter i odstępów (jak lista w Excelu).
// Wiersze podsumowań nie są wartościami: lista ich nie liczy, a filtr kolumny je chowa.

/** @typedef {{ neg: boolean, vals: Map<string, string> }} SwbValueCond */

const SWB_VALUE_TAIL = 11; // tyle ostatnich znaków długiej wartości widać zawsze: nimi często się różnią
const swbValueLabel = (/** @type {any} */ shown) => String(shown ?? "").replace(/\s+/g, " ").trim();
const swbValueKey = (/** @type {any} */ shown) => swbValueLabel(shown).toLowerCase();

/** Dwa warunki naraz na tej samej kolumnie. @returns {SwbValueCond} */
function swbValueAnd(/** @type {SwbValueCond} */ a, /** @type {SwbValueCond} */ b) {
  if (a.neg && b.neg) return { neg: true, vals: new Map([...a.vals, ...b.vals]) };
  if (a.neg) [a, b] = [b, a];
  return { neg: false, vals: new Map([...a.vals].filter(([k]) => b.vals.has(k) !== b.neg)) };
}

/** Numery wierszy, które są samymi podsumowaniami (formula-calc.js). @returns {Set<number>} */
function swbTotalRowSet() {
  const maybe = new Set([...swbTotalCells()].map((k) => Math.floor(k / 16384)));
  return maybe.size ? new Set(baseRows.filter((r) => maybe.has(r.rowIndex0) && swbIsTotalRow(r)).map((r) => r.rowIndex0)) : maybe;
}

/** Czy wiersz przechodzi filtry wartości wszystkich kolumn (poza `except`); null = żadnego nie ma. */
function swbValueRowTest(except = "") {
  const rules = [...columnValueFilters].filter(([name]) => name !== except)
    .map(([name, cond]) => ({ col: currentHeaders.indexOf(name), cond, seen: new Map() })).filter((r) => r.col >= 0);
  if (!rules.length) return null;
  const totals = swbTotalRowSet();
  return (/** @type {any} */ row) => !totals.has(row.rowIndex0) && rules.every(({ col, cond, seen }) => {
    const shown = getDisplayValue(row, col);
    let ok = seen.get(shown);
    if (ok === undefined) seen.set(shown, ok = cond.vals.has(swbValueKey(shown)) !== cond.neg);
    return ok;
  });
}

// ── Warunki z „Pokaż tylko takie / Ukryj takie” w polu szukania ─────────────────

/** Części zapytania połączone „&&”; te, które są prostym warunkiem na jedną kolumnę, mają `name` i `cond`.
 * `typed` = także zapytanie wpisane, ale jeszcze niezatwierdzone. */
function swbQueryValueParts({ typed = false } = {}) {
  const q = searchQueryEl.value;
  if ((!typed && !lastAppliedFilters?.filtering) || quickSearchHighlightMode || quickSearchCellsMode || !filterOperatorsEl?.checked || filterNegateEl.checked
    || getNormalizedSelectValue(filterEmptyModeEl) !== "all" || /\|\|(?![^{]*\})/.test(q)) return [];
  return q.split(/&&(?![^{]*\})/).map((x) => x.trim()).filter(Boolean).map((text) => {
    const terms = (/^\{[^{}]*\}$/.test(text) ? text.slice(1, -1).split("||") : [text]).map((x) => x.trim().match(/^([^"]+?):(!?)="([^"]*)"$/));
    const key = terms[0] ? normalizeHeaderKey(terms[0][1]) : "";
    const name = currentHeaders.find((h) => normalizeHeaderKey(h) === key);
    if (!name || !terms.every((m) => m && normalizeHeaderKey(m[1]) === key && (terms.length === 1 || !m[2]))) return { text };
    return { text, name, cond: { neg: !!terms[0]?.[2], vals: new Map(terms.map((m) => [swbValueKey(m?.[3]), swbValueLabel(m?.[3])])) } };
  });
}

/** Kolumny, które teraz zawężają listę wierszy — nagłówek dostaje znaczek (table.js). @returns {Set<string>} */
function swbFilteredColumns() {
  return new Set([...columnValueFilters.keys(), ...swbQueryValueParts().flatMap((p) => p.name || [])]);
}

// Filtr pamięta tekst z tabeli, więc zmiana samego formatu (2 → 2,00) zostawiłaby go bez pasujących wierszy.
// Dlatego pamiętamy, w których wierszach stały wybrane wartości: ta sama liczba pod innym tekstem = ta sama
// wartość, a filtr dostaje nowy tekst. Działa dla każdej drogi zmiany formatu, także Cofnij i malarza formatów.
// shortcut: format, który skleja dwie wartości (2 i 2,001 → 2,00), zostawia po Cofnij obie w filtrze; da się to
// rozdzielić dopiero, gdy filtr będzie pamiętał liczby, a nie teksty.
/** @type {Map<string, Map<any, { shown: any, raw: any }>>} kolumna → wiersz → co w nim było */
let swbValueSeen = new Map();
function swbValuesFollowFormat() {
  const parts = swbQueryValueParts({ typed: true });
  const names = new Set([...columnValueFilters.keys(), ...parts.flatMap((p) => p.name || [])]);
  const seen = new Map();
  const pinned = swbPinnedNow();
  let moved = false;
  for (const name of names) {
    const col = currentHeaders.indexOf(name);
    if (col < 0) continue;
    const rawOf = (/** @type {any} */ row) => { const v = row.values?.[col]; return v instanceof Date ? v.getTime() : v; };
    const was = swbValueSeen.get(name);
    /** @type {Map<string, Map<string, string>>} */
    const to = new Map(); // dawny klucz → nowe klucze z tekstem
    if (was) for (const [row, x] of was) {
      const shown = getDisplayValue(row, col);
      if (shown === x.shown || !Object.is(rawOf(row), x.raw)) continue;
      const [a, b] = [swbValueKey(x.shown), swbValueKey(shown)];
      if (a !== b) to.set(a, (to.get(a) || new Map()).set(b, swbValueLabel(shown)));
    }
    const mine = parts.filter((p) => p.name === name);
    if (to.size) {
      const left = new Set(baseRows.map((row) => swbValueKey(getDisplayValue(row, col))));
      const follow = (/** @type {SwbValueCond} */ cond) => {
        const vals = new Map(cond.vals);
        to.forEach((next, a) => {
          if (!cond.vals.has(a)) return;
          next.forEach((label, b) => vals.set(b, label));
          if (!left.has(a)) vals.delete(a);
        });
        return { neg: cond.neg, vals };
      };
      const own = columnValueFilters.get(name);
      const gone = mine.filter((p) => [...(p.cond?.vals.keys() || [])].some((k) => to.has(k)));
      // warunek z pola szukania przechodzi do filtra kolumny, tak jak po otwarciu listy
      if (gone.length) {
        const query = swbQueryWithout(parts, gone);
        gone.forEach((p) => parts.splice(parts.indexOf(p), 1));
        searchQueryEl.value = query;
        syncQuickSearchInputs();
      }
      columnValueFilters.set(name, [...(own ? [own] : []), ...gone.map((p) => p.cond)].map(follow).reduce(swbValueAnd));
      moved = true;
    }
    const known = new Set([columnValueFilters.get(name), ...mine.map((p) => p.cond)].flatMap((c) => (c ? [...c.vals.keys()] : [])));
    const byText = new Map();
    const now = new Map();
    baseRows.forEach((row) => {
      const shown = getDisplayValue(row, col);
      let hit = byText.get(shown);
      if (hit === undefined) byText.set(shown, hit = known.has(swbValueKey(shown)));
      if (hit) now.set(row, { shown, raw: rawOf(row) });
    });
    seen.set(name, now);
  }
  swbValueSeen = seen;
  if (moved && pinned && swbPinnedRows) swbPinnedRows.key = JSON.stringify(vsFilterPart()); // te same wartości, więc wstawione wiersze zostają
}

/** Nowy filtr wartości kolumny; `cond` null = zdejmij. `query` = zapytanie bez przejętych warunków. */
function swbSetValueFilter(/** @type {string} */ name, /** @type {SwbValueCond | null} */ cond, /** @type {string} */ query) {
  if (cond && !(cond.neg && !cond.vals.size)) columnValueFilters.set(name, cond);
  else columnValueFilters.delete(name);
  if (query !== searchQueryEl.value) { searchQueryEl.value = query; syncQuickSearchInputs(); }
  afRerun();
}
const swbQueryWithout = (/** @type {any[]} */ parts, /** @type {any[]} */ gone) => (gone.length ? parts.filter((p) => !gone.includes(p)).map((p) => p.text).join(" && ") : searchQueryEl.value);

function swbClearColumnFilter(/** @type {string} */ name) {
  const parts = swbQueryValueParts({ typed: true });
  swbSetValueFilter(name, null, swbQueryWithout(parts, parts.filter((p) => p.name === name)));
}

/** „Kategoria = Jedzenie, Transport +3” — pasek filtrów i opis widoku. */
function swbValueFilterText(/** @type {string} */ name, /** @type {boolean} */ neg, /** @type {string[]} */ labels) {
  const shown = labels.slice(0, 3).map((x) => (x.length > 24 ? `${x.slice(0, 12)}…${x.slice(-SWB_VALUE_TAIL)}` : x) || t("cellMenuEmptyValue")).join(", ");
  return `${afShort(name, 28)} ${neg ? "≠" : "="} ${shown}${labels.length > 3 ? ` +${labels.length - 3}` : ""}`;
}

// ── Lista ───────────────────────────────────────────────────────────────────────

/** Wartości kolumny w wierszach, które przepuszczają POZOSTAŁE filtry, w kolejności sortowania (puste na końcu). */
function swbColumnValues(/** @type {string} */ name) {
  swbValuesFollowFormat();
  const col = currentHeaders.indexOf(name);
  const parts = swbQueryValueParts({ typed: true });
  /** @type {Map<string, { key: string, label: string, fold: string, n: number, sort: any }>} */
  const byKey = new Map();
  const byText = new Map();
  const totals = swbTotalRowSet();
  const entryOf = (/** @type {any} */ row) => {
    const shown = getDisplayValue(row, col);
    let e = byText.get(shown);
    if (!e) {
      const label = swbValueLabel(shown);
      const key = label.toLowerCase();
      e = byKey.get(key);
      if (!e) byKey.set(key, e = { key, label, fold: swbSearchFold(label), n: 0, sort: key ? swbSortKey((row.rawValues || row.values)[col], shown) : [SWB_SORT_BLANK, 0] });
      byText.set(shown, e);
    }
    return e;
  };
  const isData = (/** @type {any} */ row) => !totals.has(row.rowIndex0) && !(row.isDraftRow && row.values.every((/** @type {any} */ v) => v == null || v === ""));
  const data = baseRows.filter(isData);
  data.forEach(entryOf);
  // warunek ręcznie wpisany (np. inny zapis daty) może nie trafiać w żadną wartość z listy — zostaje w polu szukania
  const mine = parts.filter((p) => p.name === name && p.cond && [...p.cond.vals.keys()].every((k) => byKey.has(k)));
  const query = swbQueryWithout(parts, mine);
  /** @type {SwbValueCond} */
  let cond = columnValueFilters.get(name) || { neg: true, vals: new Map() };
  mine.forEach((p) => { if (p.cond) cond = swbValueAnd(cond, p.cond); });

  // „Zaznacz” i „Podświetl” nie chowają wierszy, więc nie zawężają listy. Filtry panelu liczą się też przed
  // „Filtruj”, bo „Filtruj” na liście włącza je razem z nią.
  const pass = !quickSearchHighlightMode && !quickSearchCellsMode && vsFilterPart()
    ? swbBuildRowFilter({ query1: query, preview: true, exceptValues: name }).rowPasses : swbValueRowTest(name);
  data.forEach((row) => { if (!pass || pass(row)) entryOf(row).n++; });
  const list = [...byKey.values()].filter((e) => e.n).sort((a, b) => swbCompareSortKeys(a.sort, b.sort));
  return { list, cond, query, skipped: totals.size };
}

/** @type {((opts?: { focus?: boolean }) => void) | null} */
let swbValuePanelClose = null; // zamknięcie otwartej listy (jest najwyżej jedna)

function swbOpenValueFilter(/** @type {string} */ name, { keyboard = false } = {}) {
  swbValuePanelClose?.();
  const col = currentHeaders.indexOf(name);
  if (col < 0 || !baseRows.length) { toast(t("vfNothing"), "info"); return; }
  if (typeof flushCellEditor === "function") flushCellEditor();
  const { list, cond, query, skipped } = swbColumnValues(name);
  const start = { neg: cond.neg, vals: new Map(cond.vals) };
  const draft = { neg: cond.neg, vals: new Map(cond.vals) };
  const coarse = matchMedia("(pointer: coarse)").matches;
  const rowH = coarse ? 44 : 36;
  const locale = currentLang === "en" ? "en-US" : "pl-PL";
  const fmt = (/** @type {number} */ n) => n.toLocaleString(locale);

  const make = (/** @type {string} */ tag, /** @type {string} */ cls, text = "") => {
    const el = document.createElement(tag);
    el.className = cls;
    if (text) el.textContent = text;
    return el;
  };
  const root = make("div", "vf");
  const panel = make("div", `vf-panel${keyboard ? "" : " vf-anim"}`);
  panel.setAttribute("role", "dialog");
  panel.setAttribute("aria-modal", "true");
  panel.tabIndex = -1; // kliknięcie w puste tło zostawia fokus w panelu, więc klawisze dalej są jego
  panel.setAttribute("aria-label", t("vfTitle", { name }));
  const search = /** @type {HTMLInputElement} */ (make("input", "vf-search"));
  search.type = "search";
  search.placeholder = t("vfSearch");
  search.setAttribute("aria-label", t("vfSearch"));
  search.autocomplete = "off";
  search.spellcheck = false;
  search.setAttribute("autocapitalize", "none");
  search.setAttribute("enterkeyhint", "done");
  const box = make("div", "vf-list");
  box.id = "vfList";
  box.tabIndex = 0;
  box.setAttribute("role", "listbox");
  box.setAttribute("aria-multiselectable", "true");
  box.setAttribute("aria-label", t("vfTitle", { name }));
  search.setAttribute("aria-controls", box.id);
  const sizer = make("div", "vf-sizer");
  box.appendChild(sizer);
  const status = make("div", "vf-status");
  status.setAttribute("role", "status");
  const cancelBtn = /** @type {HTMLButtonElement} */ (make("button", "btn ghost vf-btn", t("dlgCancel")));
  const okBtn = /** @type {HTMLButtonElement} */ (make("button", "btn primary vf-btn", t("vfApply")));
  cancelBtn.type = okBtn.type = "button";
  const foot = make("div", "vf-foot");
  foot.append(status, cancelBtn, okBtn);
  panel.append(make("div", "vf-title", name), search, box);
  if (skipped) panel.appendChild(make("div", "vf-note", t("vfTotals", { n: skipped })));
  panel.appendChild(foot);
  root.appendChild(panel);

  let shown = list; // wartości pasujące do pola szukania
  let active = 0;   // 0 = „Zaznacz wszystko”, dalej shown[active - 1]
  const isOn = (/** @type {any} */ e) => draft.vals.has(e.key) !== draft.neg;
  const isAll = () => draft.neg && !draft.vals.size;
  const setOn = (/** @type {any} */ e, /** @type {boolean} */ on) => { if (on !== draft.neg) draft.vals.set(e.key, e.label); else draft.vals.delete(e.key); };
  const only = (/** @type {any[]} */ entries) => { draft.neg = false; draft.vals = new Map(entries.map((e) => [e.key, e.label])); };
  // Jak w Excelu: szukanie przy nietkniętej liście znaczy „tylko znalezione”.
  const narrow = () => { if (search.value.trim() && isAll()) only(shown); };

  function toggle(/** @type {number} */ i) {
    narrow();
    if (i > 0) setOn(shown[i - 1], !isOn(shown[i - 1]));
    else {
      const on = !shown.every(isOn);
      if (shown === list) { draft.neg = on; draft.vals.clear(); } else shown.forEach((e) => setOn(e, on));
    }
    paint();
  }

  // Rysujemy tylko widoczne pozycje: kolumna z 60 tys. różnych wartości otwiera się tak samo jak krótka.
  function paint() {
    const first = Math.max(0, Math.floor(box.scrollTop / rowH) - 4);
    const last = Math.min(shown.length, Math.ceil((box.scrollTop + box.clientHeight) / rowH) + 4);
    sizer.style.height = `${(shown.length + 1) * rowH}px`;
    const rows = [];
    const picked = shown.reduce((n, e) => n + (isOn(e) ? 1 : 0), 0);
    for (let i = first; i <= last && shown.length; i++) {
      const e = i ? shown[i - 1] : null;
      const row = make("div", `vf-row${i === active ? " is-active" : ""}${e ? "" : " vf-all"}`);
      row.id = `vfOpt${i}`;
      row.dataset.i = String(i);
      row.setAttribute("role", "option");
      row.setAttribute("aria-setsize", String(shown.length + 1));
      row.setAttribute("aria-posinset", String(i + 1));
      row.setAttribute("aria-checked", e ? String(isOn(e)) : !picked ? "false" : picked === shown.length ? "true" : "mixed");
      row.style.top = `${i * rowH}px`;
      row.style.height = `${rowH}px`;
      const label = e ? e.label || t("vfEmpty") : t(shown === list ? "vfAll" : "vfAllFound");
      const text = make("span", `vf-text${e && !e.label ? " is-empty" : ""}`, label);
      if (label.length > 2 * SWB_VALUE_TAIL) { // za długi tekst ucina się w środku, więc widać początek i końcówkę
        text.classList.add("is-long");
        text.replaceChildren(make("span", "vf-head", label.slice(0, -SWB_VALUE_TAIL)), make("span", "vf-tail", label.slice(-SWB_VALUE_TAIL)));
      }
      text.dataset.hint = label.length > 30 ? label : "";
      row.append(make("span", "vf-box"), text);
      if (e) {
        const one = /** @type {HTMLButtonElement} */ (make("button", "vf-only", t("vfOnly")));
        one.type = "button";
        one.tabIndex = -1;
        one.setAttribute("aria-label", t("vfOnlyAria", { value: label }));
        row.append(one, make("span", "vf-n", fmt(e.n)));
      }
      rows.push(row);
    }
    if (!shown.length) rows.push(make("div", "vf-none", t("vfNoMatch")));
    sizer.replaceChildren(...rows);
    if (shown.length) box.setAttribute("aria-activedescendant", `vfOpt${active}`); else box.removeAttribute("aria-activedescendant");
    const on = isAll() && search.value.trim() ? shown : list.filter(isOn);
    okBtn.disabled = !on.length;
    status.textContent = on.length ? t("vfStatus", { n: fmt(on.length), total: fmt(list.length), rows: fmt(on.reduce((s, e) => s + e.n, 0)) }) : t("vfPickOne");
  }

  function go(/** @type {number} */ i) {
    active = Math.max(0, Math.min(shown.length, i));
    const y = active * rowH;
    if (y < box.scrollTop) box.scrollTop = y;
    else if (y + rowH > box.scrollTop + box.clientHeight) box.scrollTop = y + rowH - box.clientHeight;
    paint();
  }

  // Telefon: arkusz przy dolnej krawędzi WIDOCZNEGO obszaru, czyli nad klawiaturą. Szerzej: pod nagłówkiem kolumny.
  function place() {
    const vv = window.visualViewport;
    const vw = vv ? vv.width : window.innerWidth;
    const vh = vv ? vv.height : window.innerHeight;
    const [dx, dy] = vv ? [vv.offsetLeft, vv.offsetTop] : [0, 0];
    const sheet = vw <= 600;
    root.classList.toggle("vf-sheet", sheet);
    const head = swbHeaderTh(col)?.getBoundingClientRect();
    const want = (list.length + 1) * rowH;
    paint(); // napisy na miejscu, zanim zmierzymy wysokość
    box.style.height = "0px";
    const chrome = panel.offsetHeight;
    const room = sheet ? vh - 16 : Math.min(520, vh - 16);
    box.style.height = `${Math.max(rowH, Math.min(want, room - chrome))}px`;
    const h = panel.offsetHeight;
    const w = panel.offsetWidth;
    const x = sheet ? 8 : Math.max(8, Math.min(vw - w - 8, head ? head.left : 8));
    const y = sheet ? vh - h - 8 : Math.max(8, Math.min(vh - h - 8, head ? head.bottom + 4 : 8));
    panel.style.left = `${Math.round(x + dx)}px`;
    panel.style.top = `${Math.round(y + dy)}px`;
    go(active);
  }

  function close({ focus = true } = {}) {
    if (swbValuePanelClose !== close) return;
    swbValuePanelClose = null;
    swbMenuGuard = null;
    window.removeEventListener("resize", place);
    window.visualViewport?.removeEventListener("resize", place);
    window.visualViewport?.removeEventListener("scroll", place);
    root.remove();
    if (focus && !coarse) giveGridDomFocus();
  }
  function apply() {
    if (okBtn.disabled) return;
    narrow();
    close();
    const same = draft.neg === start.neg && draft.vals.size === start.vals.size && [...draft.vals.keys()].every((k) => start.vals.has(k));
    if (!same) swbSetValueFilter(name, draft, query);
  }

  search.addEventListener("input", () => {
    const q = swbSearchFold(swbValueLabel(search.value));
    shown = q ? list.filter((e) => (e.fold || swbSearchFold(t("vfEmpty"))).includes(q)) : list;
    box.scrollTop = 0;
    active = 0;
    paint();
  });
  box.addEventListener("scroll", paint, { passive: true });
  sizer.addEventListener("click", (e) => {
    const el = /** @type {HTMLElement} */ (e.target);
    const row = /** @type {HTMLElement | null} */ (el.closest(".vf-row"));
    if (!row) return;
    active = Number(row.dataset.i);
    if (el.closest(".vf-only")) { only([shown[active - 1]]); paint(); } else toggle(active);
  });
  cancelBtn.addEventListener("click", () => close());
  okBtn.addEventListener("click", apply);
  root.addEventListener("click", (e) => { if (e.target === root) close(); });
  root.addEventListener("contextmenu", (e) => { if (e.target !== search) e.preventDefault(); });
  root.addEventListener("keydown", (e) => {
    e.stopPropagation(); // klawisze listy nie sterują tabelą pod spodem
    const at = document.activeElement;
    const page = Math.max(1, Math.floor(box.clientHeight / rowH) - 1);
    const step = { ArrowDown: active + 1, ArrowUp: active - 1, PageDown: active + page, PageUp: active - page }[e.key];
    if (e.key === "Escape") { e.preventDefault(); close(); }
    else if (e.key === "Enter" && at !== cancelBtn) { e.preventDefault(); if (!e.isComposing) apply(); }
    else if (e.key === "Tab") {
      const stops = /** @type {HTMLElement[]} */ ([search, box, cancelBtn, okBtn]).filter((x) => x !== okBtn || !okBtn.disabled);
      e.preventDefault();
      const i = stops.indexOf(/** @type {HTMLElement} */ (at)); // -1: fokus na tle panelu
      stops[e.shiftKey ? (i <= 0 ? stops.length : i) - 1 : (i + 1) % stops.length].focus();
    } else if (step !== undefined) {
      e.preventDefault();
      if (at === search && e.key === "ArrowDown") { box.focus(); go(shown.length ? 1 : 0); }
      else if (at === box && active === 0 && e.key === "ArrowUp") search.focus();
      else if (at === box) go(step);
    } else if (at === box && (e.key === "Home" || e.key === "End")) { e.preventDefault(); go(e.key === "Home" ? 0 : shown.length); }
    else if (at === box && e.key === " ") { e.preventDefault(); if (shown.length) toggle(active); }
    else if (at === box && e.key.length === 1 && !swbMod(e) && !e.ctrlKey && !e.altKey) search.focus(); // pisanie od razu szuka
  });

  document.body.appendChild(root);
  swbValuePanelClose = close;
  const [wb, sheetName, rows] = [workbook, currentSheetName, baseRows];
  swbMenuGuard = { same: () => wb === workbook && sheetName === currentSheetName && rows === baseRows && currentHeaders[col] === name, close: () => close({ focus: false }) };
  place();
  window.addEventListener("resize", place);
  window.visualViewport?.addEventListener("resize", place);
  window.visualViewport?.addEventListener("scroll", place);
  box.focus({ preventScroll: true }); // nie pole szukania: na dotyku wysunęłoby klawiaturę
}
