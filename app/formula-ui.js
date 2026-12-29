// @ts-check
// formula-ui.js — pisanie formuł jak w Excelu.
//
// - Σ Autosumowanie (Alt+=): na pustej komórce proponuje =SUMA(blok liczb nad nią)
//   w edytorze — zatwierdzasz Enterem; na zaznaczonej kolumnie liczb wstawia sumę pod nią.
// - Wskazywanie: gdy piszesz formułę (w komórce albo w pasku formuły) i kursor stoi po
//   „=”, „(”, „;”, operatorze — klik/tap w komórkę wstawia jej adres, kolejny klik go
//   podmienia, Shift+klik robi zakres (B2:B9). Nie trzeba znać adresów na pamięć.
// - Podpowiedzi funkcji: po wpisaniu kilku liter lista pasujących (SUMA, SUMA.JEŻELI…)
//   ze składnią; ↑↓ + Tab/Enter wstawia „NAZWA(”. Wewnątrz nawiasu — podpowiedź argumentów.
// - fx = okno „Wstaw funkcję”: kategorie + szukajka, klik wstawia do paska formuły.

let swbFormulaPointingUntil = 0;
// Czy strzałka ma zostać w pisanej formule, zamiast ją zatwierdzić (openCellEditor w ui-controls.js): otwarta lista funkcji,
// adres wskazany przed chwilą, sama nazwa funkcji bez nawiasu albo miejsce, w którym formuła jest urwana.
/** @type {(input: HTMLInputElement) => boolean} */
let swbFormulaKeepsArrow = () => false;

(() => {
  if (typeof FormulaEngine === "undefined") return;
  const FE = FormulaEngine;
  const fxInput = /** @type {HTMLInputElement | null} */ (document.getElementById("formulaInput"));
  const sumBtn = document.getElementById("fmtSumBtn");
  const sumMore = document.getElementById("fmtSumMore");
  const fxBtn = document.getElementById("fxInsertBtn");
  const lang = () => (typeof currentLang === "string" ? currentLang : "pl");
  const fnLabel = (en) => (lang() === "pl" ? FE.PL_NAMES[en] || en : en);
  const ARG_EN = {
    liczba: "number", zakres: "range", kryterium: "criteria", wartość: "value", tekst: "text", tablica: "array",
    szukana: "lookup_value", tabela: "table", nr_kolumny: "col_index", nr_wiersza: "row_index", przybliżone: "approximate",
    warunek: "condition", jeśli_prawda: "value_if_true", jeśli_fałsz: "value_if_false", miejsca: "digits", dzielnik: "divisor",
    potęga: "power", data: "date", miesiące: "months", rok: "year", miesiąc: "month", dzień: "day", typ: "type",
    od: "start", do: "end", jednostka: "unit", święta: "holidays", start: "start", dni: "days", ile: "count", nowy: "new",
    stary: "old", które: "instance", razy: "times", separator: "delimiter", pomiń_puste: "ignore_empty", format: "format",
    szukany: "find", k: "k", logiczna: "logical", wyrażenie: "expression", wynik: "result", domyślnie: "default",
    nr: "index", kolejność: "order", istotność: "significance", wielokrotność: "multiple", dół: "bottom", góra: "top",
    suma_zakres: "sum_range", średnia_zakres: "average_range", maks_zakres: "max_range", min_zakres: "min_range",
    funkcja: "function", odwołanie: "reference", tablica_szukana: "lookup_array", tablica_wynikowa: "return_array",
    jeśli_brak: "if_not_found", tryb: "match_mode", kierunek: "search_mode", wektor: "vector", czas: "time",
    godz: "hour", min: "minute", sek: "second", wartość_jeśli_błąd: "value_if_error", wartość_jeśli_brak: "value_if_na",
    opcje: "options", stopa: "rate", liczba_rat: "nper", wa: "pv", wp: "fv", rata: "pmt",
    ogranicznik: "delimiter", wystąpienie: "instance_num", wielkość_liter: "match_mode", dopasuj_koniec: "match_end",
    ogr_kolumn: "col_delimiter", ogr_wierszy: "row_delimiter", wypełnij: "pad_with",
    wartości: "values", daty: "dates", okres: "per", koszt: "cost", wartość_rezydualna: "salvage",
    nr_okresu: "period", współczynnik: "factor", stopa_nom: "nominal_rate", stopa_efekt: "effect_rate",
    liczba_okresów: "npery", okres_pocz: "start_period", okres_końc: "end_period", stopa_fin: "finance_rate",
    stopa_reinw: "reinvest_rate", nazwa: "name", obliczenie: "calculation", parametr: "parameter",
    lambda: "lambda", wartość_pocz: "initial_value", wiersze: "rows", kolumny: "columns", argument: "argument",
    tekst_odw: "ref_text", wysokość: "height", szerokość: "width", typ_odw: "abs_num", arkusz: "sheet_text",
    nr_kol: "col_num", liczba_zawinięć: "wrap_count", według: "by_array", adres: "link_location", etykieta: "friendly_name",
    wzorzec: "pattern", zamiana: "replacement", sep_dzies: "decimal_separator", sep_grup: "group_separator",
    bez_przecinków: "no_commas", średnia: "mean", odch_stand: "standard_dev", skumulowany: "cumulative",
    prawdop: "probability", stopnie_swob: "deg_freedom", kwartyl: "quart", znane_y: "known_y", znane_x: "known_x",
    dane: "data_array", przedziały: "bins_array", data_pocz: "start_date", data_końc: "end_date", podstawa: "basis",
    metoda: "method", weekend: "weekend", tekst_czasu: "time_text", maks: "max", całkowite: "integer",
    macierz: "array", wybierane: "number_chosen", z_jedn: "from_unit", na_jedn: "to_unit",
    cz_rzecz: "real_num", cz_uroj: "i_num", przyrostek: "suffix", baza: "database", pole: "field", kryteria: "criteria",
    wartość_błędu: "error_val", typ_info: "info_type",
  };
  const foldAscii = (s) => String(s).normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/Ł/g, "L");
  // Prekompilowany indeks wszystkich ~498 funkcji (PL + EN + ASCII + kategoria) -> natychmiastowe podpowiedzi.
  // Funkcje z opisaną składnią (najczęstsze) idą pierwsze, reszta alfabetycznie.
  const catalogRank = new Map();
  let rankIdx = 0;
  (FE.CATALOG || []).forEach((row) => { if (!catalogRank.has(row[0])) catalogRank.set(row[0], rankIdx++); });
  const FN_INDEX = (FE.UI_FUNCTIONS || FE.ALL_FUNCTIONS || Object.keys(FE.PL_NAMES)).map((en) => {
    const pl = FE.PL_NAMES[en] || en;
    const catName = typeof FE.functionCategory === "function" ? FE.functionCategory(en) : "math";
    const hasSyn = typeof FE.catalogEntry === "function" && !!FE.catalogEntry(en);
    const rank = catalogRank.has(en) ? catalogRank.get(en) : (hasSyn ? 1000 : 2000);
    return { en, pl, plAscii: foldAscii(pl), cat: catName, rank };
  }).sort((a, b) => a.rank - b.rank || a.pl.localeCompare(b.pl, "pl"));
  function syntaxPartsOf(en) {
    const sep = lang() === "pl" ? "; " : ", ";
    const row = typeof FE.catalogEntry === "function" ? FE.catalogEntry(en) : FE.CATALOG.find((x) => x[0] === en);
    if (!row) return { name: fnLabel(en), args: ["…"], sep };
    let argsStr = row[2];
    if (!argsStr) return { name: fnLabel(en), args: [], sep };
    if (lang() !== "pl") {
      argsStr = argsStr.replace(/;/g, ",").replace(/[\p{L}_]+/gu, (w) => {
        const m = w.match(/^([\p{L}_]+?)(\d*)$/u);
        return m && ARG_EN[m[1]] ? ARG_EN[m[1]] + m[2] : w;
      });
    }
    const splitRe = lang() === "pl" ? /\s*;\s*/ : /\s*,\s*/;
    return { name: fnLabel(en), args: argsStr.split(splitRe).filter(Boolean), sep };
  }
  function syntaxOf(en) {
    const p = syntaxPartsOf(en);
    return `${p.name}(${p.args.join(p.sep)})`;
  }

  // ── aktywne pole formuły ───────────────────────────────────────────────────
  function activeFormulaInput() {
    const a = /** @type {HTMLInputElement | null} */ (document.activeElement);
    if (!a || a.tagName !== "INPUT") return null;
    if (!(a.classList.contains("cell-editor") || a === fxInput)) return null;
    return String(a.value).trimStart().startsWith("=") ? a : null;
  }
  const insertable = (before) => /(^\s*=|[=(,;+\-*/^&<>:%])\s*$/.test(before);
  const fnMatches = (entry, q, qa) => entry.en.startsWith(q) || entry.pl.startsWith(q) || entry.plAscii.startsWith(qa);
  // „=SUM” albo „=ŚRED” bez nawiasu; adres (LOG10), PRAWDA / FAŁSZ i nazwa zdefiniowana w pliku to już gotowa treść
  const endsWithFnName = (input) => {
    const q = currentWord(input)?.word.toUpperCase();
    if (!q || /^[A-Z]{1,3}\d+$/.test(q) || /^(TRUE|FALSE|PRAWDA|FAŁSZ)$/.test(q)) return false;
    if ((workbook?.Workbook?.Names || []).some((/** @type {any} */ n) => String(n.Name).toUpperCase() === q)) return false;
    return FN_INDEX.some((entry) => fnMatches(entry, q, foldAscii(q)));
  };
  swbFormulaKeepsArrow = (input) => input === activeFormulaInput()
    && ((items.length > 0 && boxInput === input) || point?.input === input || endsWithFnName(input) || (insertable(input.value) && !/%\s*$/.test(input.value)));
  function setInput(input, value, caret) {
    input.value = value;
    input.setSelectionRange(caret, caret);
    input.dispatchEvent(new Event("input", { bubbles: true }));
  }

  // ── wskazywanie komórek ────────────────────────────────────────────────────
  /** @type {{ input: HTMLInputElement, start: number, end: number, anchor: any } | null} */
  let point = null; // { input, start, end, anchor:{r,c}, sheet }
  function refFromTd(td) {
    const tr = td.parentElement;
    const key = tr && tr.dataset.rowKey;
    const col = parseInt(td.dataset.colIndex || "", 10);
    if (!key || !key.startsWith("wide:") || !Number.isFinite(col)) return null;
    const r = Number(key.slice(5));
    return { r, c: currentStartCol + col };
  }
  function onPointDown(e) {
    const input = activeFormulaInput();
    if (!input) return;
    const at = swbTouchEl(e); // palec obok pola formuły: Chrome przyciąga go do pola, adres miał być spod palca
    const td = at.closest && /** @type {HTMLElement | null} */ (at.closest("#dataTable tbody td"));
    if (!td || td.classList.contains("row-head") || td.contains(input)) return;
    const cell = refFromTd(td);
    if (!cell) return;
    const pos = input.selectionStart ?? input.value.length;
    const last = point && point.input === input && pos === point.end ? point : null; // dalszy ciąg tego samego wskazania
    if (!last && !insertable(input.value.slice(0, pos))) return;
    e.preventDefault();
    e.stopPropagation();
    swbFormulaPointingUntil = Date.now() + 600;
    swallowClick = true;
    let text = XLSX.utils.encode_cell(cell);
    let start = pos;
    if (last) {
      start = last.start;
      if (e.shiftKey && last.anchor) {
        const a = last.anchor;
        const r1 = Math.min(a.r, cell.r), r2 = Math.max(a.r, cell.r), c1 = Math.min(a.c, cell.c), c2 = Math.max(a.c, cell.c);
        text = r1 === r2 && c1 === c2 ? text : `${XLSX.utils.encode_cell({ r: r1, c: c1 })}:${XLSX.utils.encode_cell({ r: r2, c: c2 })}`;
      }
    }
    const v = input.value;
    const endOld = last ? last.end : pos;
    const next = v.slice(0, start) + text + v.slice(endOld);
    setInput(input, next, start + text.length);
    point = { input, start, end: start + text.length, anchor: last && e.shiftKey ? last.anchor : cell };
    td.classList.add("fx-pointed");
    setTimeout(() => td.classList.remove("fx-pointed"), 500);
    setTimeout(() => input.focus(), 0);
  }
  let swallowClick = false;
  document.addEventListener("pointerdown", onPointDown, true);
  document.addEventListener("mousedown", (e) => { if (swbFormulaPointingUntil > Date.now() && /** @type {HTMLElement} */ (e.target).closest && /** @type {HTMLElement} */ (e.target).closest("#dataTable tbody td")) { e.preventDefault(); e.stopPropagation(); } }, true);
  document.addEventListener("click", (e) => {
    if (!swallowClick) return;
    swallowClick = false;
    if (/** @type {HTMLElement} */ (e.target).closest && /** @type {HTMLElement} */ (e.target).closest("#dataTable tbody")) { e.preventDefault(); e.stopPropagation(); }
  }, true);
  // Każde pisanie (poza naszym wstawieniem) kończy „wskazywanie” — następny klik wstawia nowy adres.
  document.addEventListener("input", (e) => {
    if (point && e.target === point.input && e.isTrusted) point = null;
  }, true);

  // ── podpowiedzi funkcji ────────────────────────────────────────────────────
  const box = document.createElement("div");
  box.className = "fx-suggest";
  box.hidden = true;
  box.setAttribute("role", "listbox");
  box.addEventListener("pointerdown", (e) => {
    // Dotyk/klik w pasek składni nie odbiera fokusu polu formuły (klawiatura ekranowa zostaje)
    if (!/** @type {Element} */ (e.target).closest(".fx-suggest-item")) e.preventDefault();
  });
  document.body.appendChild(box);
  /** @type {HTMLInputElement | null} */
  let boxInput = null;
  let items = [];
  let sel = 0;
  let dismissedState = "";
  let lastRenderKey = "";

  function resolveFnName(raw) {
    let en = String(raw || "").replace(/^_xlfn\./i, "").toUpperCase();
    if (FE.EN_FROM_PL[en]) en = FE.EN_FROM_PL[en];
    return (FE.isEngineSupported ? FE.isEngineSupported(en) : FE.isKnownFunction(en)) ? en : null;
  }

  function currentWord(input) {
    const pos = input.selectionStart ?? input.value.length;
    const before = input.value.slice(0, pos);
    // Nie podpowiadaj nazwy funkcji w środku istniejącego tokena (np. klik między A i 1 w A1)
    if (/^[A-Za-z0-9À-ɏ_.]/.test(input.value.slice(pos, pos + 1))) return null;
    const m = before.match(/(^|[=(,;+\-*/^&<> ])([A-Za-zÀ-ɏ_][A-Za-z0-9À-ɏ_.]*)$/);
    if (!m) return null;
    // nie podpowiadaj w środku tekstu w cudzysłowie
    if (((before.match(/"/g) || []).length % 2) === 1) return null;
    return { word: m[2], start: pos - m[2].length, end: pos };
  }

  // Najgłębiej otwarta funkcja w pozycji kursora + indeks aktywnego argumentu (skan w przód —
  // działa też dla kursora w środku tekstu w cudzysłowie, np. „Tak” w JEŻELI(…; "Tak"; "Nie")).
  function openCall(input) {
    const s = String(input.value || "");
    const pos = Math.max(0, Math.min(input.selectionStart ?? s.length, s.length));
    const isPl = lang() === "pl";
    /** @type {Array<{ fn: string | null, argIdx: number }>} */
    const stack = [];
    let inStr = false;
    let inSheet = false;
    let braceDepth = 0;
    for (let i = 0; i < pos; i++) {
      const ch = s[i];
      if (!inSheet && ch === '"') {
        if (inStr && s[i + 1] === '"') { i++; continue; }
        inStr = !inStr;
        continue;
      }
      if (!inStr && ch === "'") {
        if (inSheet && s[i + 1] === "'") { i++; continue; }
        inSheet = !inSheet;
        continue;
      }
      if (inStr || inSheet) continue;
      if (ch === "{") { braceDepth++; continue; }
      if (ch === "}") { if (braceDepth > 0) braceDepth--; continue; }
      if (braceDepth > 0) continue;
      if (ch === "(") {
        const m = s.slice(0, i).match(/([A-Za-zÀ-ɏ_][A-Za-z0-9À-ɏ_.]*)$/);
        stack.push({ fn: m ? resolveFnName(m[1]) : null, argIdx: 0 });
      } else if (ch === ")") {
        if (stack.length) stack.pop();
      } else if (ch === ";" || ch === ",") {
        if (ch === "," && isPl && i > 0 && /\d/.test(s[i - 1]) && /\d/.test(s[i + 1] || "")) continue;
        if (stack.length) stack[stack.length - 1].argIdx++;
      }
    }
    for (let i = stack.length - 1; i >= 0; i--) {
      if (stack[i].fn) return { fn: /** @type {string} */ (stack[i].fn), argIdx: stack[i].argIdx };
    }
    // Kursor stoi na nazwie funkcji tuż przed „(” (np. klik w „SUMA” w „=SUMA(A1:A5)”)
    if (!inStr && !inSheet && braceDepth === 0) {
      let l = pos;
      let r = pos;
      while (l > 0 && /[A-Za-z0-9À-ɏ_.]/.test(s[l - 1])) l--;
      while (r < s.length && /[A-Za-z0-9À-ɏ_.]/.test(s[r])) r++;
      if (r > l && s[r] === "(") {
        const fn = resolveFnName(s.slice(l, r));
        if (fn) return { fn, argIdx: -1 };
      }
    }
    return null;
  }

  function buildSyntaxHint(call) {
    const p = syntaxPartsOf(call.fn);
    const hint = document.createElement("div");
    hint.className = "fx-suggest-hint";
    hint.dataset.fn = call.fn;
    hint.dataset.argIndex = String(call.argIdx);
    const fnEl = document.createElement("span");
    fnEl.className = "fx-hint-fn";
    fnEl.textContent = p.name;
    hint.append(fnEl, "(");
    const lastIsEllipsis = p.args.length > 0 && p.args[p.args.length - 1] === "…";
    let activeIdx = -1;
    if (call.argIdx >= 0 && p.args.length > 0) {
      if (call.argIdx < p.args.length) activeIdx = call.argIdx;
      else if (lastIsEllipsis) activeIdx = p.args.length - 1;
    }
    p.args.forEach((arg, idx) => {
      if (idx > 0) hint.append(p.sep);
      const isAct = idx === activeIdx;
      const el = document.createElement(isAct ? "strong" : "span");
      el.className = isAct ? "fx-hint-arg is-active" : "fx-hint-arg";
      el.textContent = arg;
      hint.append(el);
    });
    hint.append(")");
    return hint;
  }

  function place(input) {
    const r = input.getBoundingClientRect();
    const vv = window.visualViewport;
    const vvLeft = vv ? vv.offsetLeft : 0;
    const vvTop = vv ? vv.offsetTop : 0;
    const vw = vv ? vv.width : window.innerWidth;
    const vh = vv ? vv.height : window.innerHeight;
    const boxW = Math.min(box.offsetWidth || 320, Math.max(180, vw - 16));
    const boxH = box.offsetHeight || 40;
    const left = Math.max(vvLeft + 8, Math.min(r.left, vvLeft + vw - boxW - 8));
    const spaceBelow = vvTop + vh - r.bottom - 12;
    const spaceAbove = r.top - vvTop - 12;
    const flipAbove = spaceBelow < Math.min(boxH + 4, 120) && spaceAbove > spaceBelow;
    const top = flipAbove ? Math.max(vvTop + 8, r.top - boxH - 4) : r.bottom + 4;
    const maxH = flipAbove ? Math.max(80, r.top - top - 4) : Math.max(80, spaceBelow);
    box.style.left = `${Math.round(left)}px`;
    box.style.top = `${Math.round(top)}px`;
    box.style.maxHeight = `${Math.round(maxH)}px`;
  }
  function hide() { box.hidden = true; box.classList.remove("is-hint-only"); boxInput = null; items = []; lastRenderKey = ""; }
  function render(input, { suggest = false } = {}) {
    if (!input || !String(input.value).trimStart().startsWith("=")) { hide(); return; }
    const stateKey = `${input.value}|${input.selectionStart ?? ""}`;
    if (!suggest && dismissedState && dismissedState === stateKey) return;
    dismissedState = "";
    const w = suggest ? currentWord(input) : null;
    const call = openCall(input);
    items = [];
    if (w && w.word.length >= 1) {
      const q = w.word.toUpperCase();
      const qa = foldAscii(q);
      const isPl = lang() === "pl";
      const matched = [];
      for (let i = 0; i < FN_INDEX.length; i++) {
        const entry = FN_INDEX[i];
        if (fnMatches(entry, q, qa)) {
          matched.push(entry);
        }
      }
      matched.sort((a, b) => {
        const la = isPl ? a.pl : a.en;
        const lb = isPl ? b.pl : b.en;
        const pa = la.startsWith(q) || (isPl && a.plAscii.startsWith(qa)) ? 0 : 1;
        const pb = lb.startsWith(q) || (isPl && b.plAscii.startsWith(qa)) ? 0 : 1;
        if (pa !== pb) return pa - pb;
        return la.length - lb.length || la.localeCompare(lb);
      });
      items = matched.slice(0, 8).map((e) => e.en);
      if (items.length === 1 && fnLabel(items[0]) === q) items = [];
    }
    if (!items.length && !call) { hide(); return; }
    sel = Math.min(sel, Math.max(0, items.length - 1));
    const renderKey = `${call ? `${call.fn}:${call.argIdx}` : ""}|${items.join(",")}|${sel}|${lang()}`;
    if (!box.hidden && boxInput === input && renderKey === lastRenderKey) return;
    lastRenderKey = renderKey;
    box.replaceChildren();
    if (call) box.appendChild(buildSyntaxHint(call));
    if (items.length) {
      items.forEach((en, i) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "fx-suggest-item";
        b.setAttribute("role", "option");
        b.setAttribute("aria-selected", i === sel ? "true" : "false");
        const name = document.createElement("span");
        name.className = "fx-suggest-name";
        name.textContent = fnLabel(en);
        const syn = document.createElement("span");
        syn.className = "fx-suggest-syntax";
        syn.textContent = syntaxOf(en);
        b.append(name, syn);
        b.addEventListener("pointerdown", (e) => { e.preventDefault(); accept(i); });
        box.appendChild(b);
      });
    }
    boxInput = input;
    box.classList.toggle("is-hint-only", !items.length && !!call);
    box.hidden = false;
    place(input);
  }
  function accept(i) {
    const input = boxInput;
    if (!input || !items[i]) return;
    const w = currentWord(input);
    if (!w) return;
    const name = fnLabel(items[i]) + "(";
    const v = input.value;
    setInput(input, v.slice(0, w.start) + name + v.slice(w.end), w.start + name.length);
    sel = 0;
    render(input, { suggest: true });
    input.focus();
  }
  function syncCaretHint(input) {
    if (!input || !String(input.value).trimStart().startsWith("=")) { hide(); return; }
    render(input, { suggest: false });
  }
  document.addEventListener("input", (e) => {
    const input = /** @type {HTMLInputElement} */ (e.target);
    if (!(input && input.tagName === "INPUT" && (input.classList.contains("cell-editor") || input === fxInput))) return;
    if (!String(input.value).trimStart().startsWith("=")) { hide(); return; }
    render(input, { suggest: true });
  });
  document.addEventListener("focusin", (e) => {
    const input = /** @type {HTMLInputElement} */ (e.target);
    if (!(input && input.tagName === "INPUT" && (input.classList.contains("cell-editor") || input === fxInput))) return;
    dismissedState = "";
    if (!String(input.value).trimStart().startsWith("=")) { hide(); return; }
    syncCaretHint(input);
    // w tej klatce ktoś mógł już zacząć pisać: otwarta lista funkcji zostaje, bo bez niej strzałka zatwierdza formułę
    requestAnimationFrame(() => { if (document.activeElement === input) render(input, { suggest: items.length > 0 && boxInput === input }); });
  });
  const onPointerCaret = (e) => {
    const input = /** @type {HTMLInputElement} */ (e.target);
    if (!(input && input.tagName === "INPUT" && (input.classList.contains("cell-editor") || input === fxInput))) return;
    if (document.activeElement !== input) return;
    dismissedState = "";
    syncCaretHint(input);
  };
  document.addEventListener("click", onPointerCaret);
  document.addEventListener("mouseup", onPointerCaret);
  document.addEventListener("keyup", (e) => {
    const input = activeFormulaInput();
    if (!input) return;
    if (e.key === "ArrowLeft" || e.key === "ArrowRight" || e.key === "Home" || e.key === "End" || e.key === "PageUp" || e.key === "PageDown") {
      syncCaretHint(input);
    } else if ((e.key === "ArrowUp" || e.key === "ArrowDown") && !items.length) {
      syncCaretHint(input);
    }
  });
  document.addEventListener("selectionchange", () => {
    const input = activeFormulaInput();
    if (!input) return;
    const keepSuggest = items.length > 0 && boxInput === input;
    render(input, { suggest: keepSuggest });
  });
  // Klawisze listy idą PRZED obsługą edytora (Enter/Tab zatwierdzałyby komórkę).
  document.addEventListener("keydown", (e) => {
    if (box.hidden || !boxInput || e.target !== boxInput || !items.length) {
      if (!box.hidden && e.key === "Escape" && boxInput && e.target === boxInput) {
        // Sam dymek składni (bez otwartej listy autouzupełniania): schowaj dymek
        // i pozwól Esc normalnie anulować edycję formuły jednym naciśnięciem.
        dismissedState = `${boxInput.value}|${boxInput.selectionStart ?? ""}`;
        hide();
      }
      return;
    }
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      sel = (sel + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length;
      render(boxInput, { suggest: true });
    } else if (e.key === "Tab" || (e.key === "Enter" && !e.shiftKey)) {
      accept(sel);
    } else if (e.key === "Escape") {
      dismissedState = `${boxInput.value}|${boxInput.selectionStart ?? ""}`;
      hide();
    } else return;
    e.preventDefault();
    e.stopPropagation();
  }, true);
  document.addEventListener("focusout", (e) => {
    if (e.target === boxInput) setTimeout(() => { if (document.activeElement !== boxInput) hide(); }, 0);
  });
  const onViewportChange = () => { if (!box.hidden && boxInput) place(boxInput); };
  window.addEventListener("resize", onViewportChange, { passive: true });
  if (window.visualViewport) {
    window.visualViewport.addEventListener("resize", onViewportChange, { passive: true });
    window.visualViewport.addEventListener("scroll", onViewportChange, { passive: true });
  }

  // ── Autosumowanie ──────────────────────────────────────────────────────────
  const SUM_FNS = ["SUM", "AVERAGE", "COUNT", "MAX", "MIN"];
  function autoSum(fn) {
    if (typeof swbEditGuard === "function" && !swbEditGuard()) return;
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide" || !focusedCellState) { toast(t("autoSumNeedEmpty"), "info"); return; }
    const rect = typeof getSelectionRectangle === "function" ? getSelectionRectangle() : null;
    const multi = rect && (rect.rowCount > 1 || rect.colCount > 1);
    if (!multi) {
      const td = findCellElement(focusedCellState);
      const row = getRowByKey(focusedCellState.rowKey);
      if (!td || !row) return;
      const text = swbAutoSumFormula(fn, row.rowIndex0, currentStartCol + focusedCellState.colIndex0);
      if (!text) return;
      openCellEditor(td);
      const input = /** @type {HTMLInputElement | null} */ (td.querySelector("input.cell-editor"));
      if (!input) return;
      // kursor między nawiasami, gdy nic nie znaleziono — od razu można wskazać zakres
      const caret = text.endsWith("()") ? text.length - 1 : text.length;
      setInput(input, text, caret);
      input.focus();
      return;
    }
    // zakres: suma pod każdą kolumną zaznaczenia (wiersze muszą być ciągłe w arkuszu)
    const rows = [];
    for (let i = rect.rowStart; i <= rect.rowEnd; i++) { const r = rect.model?.rows[i]; if (r && Number.isFinite(r.rowIndex0)) rows.push(r.rowIndex0); }
    rows.sort((a, b) => a - b);
    if (!rows.length || rows[rows.length - 1] - rows[0] + 1 !== rows.length) { toast(t("autoSumNeedEmpty"), "info"); return; }
    const ws = workbook?.Sheets[currentSheetName];
    const below = rows[rows.length - 1] + 1;
    let added = 0;
    const name = fnLabel(fn);
    for (let col = rect.colMin; col <= rect.colMax; col++) {
      if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) continue;
      const absC = currentStartCol + col;
      const target = ws[XLSX.utils.encode_cell({ r: below, c: absC })];
      if (target && target.v !== undefined && target.v !== null && target.v !== "") continue; // nie nadpisujemy danych
      const a = XLSX.utils.encode_cell({ r: rows[0], c: absC });
      const b = XLSX.utils.encode_cell({ r: rows[rows.length - 1], c: absC });
      if (swbFormulaCommitAt(below, col, `=${name}(${a}:${b})`, { silent: true }) === "ok") added++;
    }
    if (!added) { toast(t("autoSumNeedEmpty"), "info"); return; }
    setDirtyState(true);
    if (typeof rebuildCurrentSheetData === "function") rebuildCurrentSheetData(); // nowy wiersz pod danymi
    const key = `wide:${below}`;
    if (currentDisplayModel.rows.some((r) => getRowSelectionKey(r) === key)) setFocusedCell(key, rect.colMin, { scroll: true });
    toast(t("autoSumDone", { count: added }), "success");
  }
  if (sumBtn) sumBtn.addEventListener("click", () => autoSum("SUM"));
  // lista funkcji pod ▾ — ten sam wygląd co menu obramowań
  const menu = document.createElement("div");
  menu.className = "app-menu fmt-pop fx-sum-menu";
  menu.hidden = true;
  menu.setAttribute("role", "menu");
  document.body.appendChild(menu);
  function closeSumMenu() {
    if (menu.hidden) return;
    menu.hidden = true;
    if (sumMore) sumMore.setAttribute("aria-expanded", "false");
  }
  function placeSumMenu() {
    if (!sumMore) return false;
    if (typeof swbPlacePopover === "function") {
      return swbPlacePopover(menu, sumMore, { align: "left", onClose: closeSumMenu });
    }
    const r = sumMore.getBoundingClientRect();
    menu.style.left = `${Math.max(8, Math.min(r.left - 40, window.innerWidth - 200))}px`;
    menu.style.top = `${r.bottom + 6}px`;
    return true;
  }
  if (sumMore) sumMore.addEventListener("click", (e) => {
    if (!menu.hidden) { closeSumMenu(); return; }
    menu.setAttribute("aria-label", t("autoSumPick"));
    menu.replaceChildren(...SUM_FNS.map((fn) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "app-menu-item";
      b.setAttribute("role", "menuitem");
      b.textContent = fnLabel(fn);
      b.addEventListener("click", () => { closeSumMenu(); autoSum(fn); });
      return b;
    }));
    menu.hidden = false;
    sumMore.setAttribute("aria-expanded", "true");
    if (!placeSumMenu()) return;
    const fromKbd = e.detail === 0 || document.documentElement.classList.contains("kbd-focus") || sumMore.matches(":focus-visible");
    if (fromKbd) /** @type {HTMLElement | null} */ (menu.querySelector("button"))?.focus();
  });
  menu.addEventListener("keydown", (e) => {
    if (menu.hidden) return;
    const items = /** @type {HTMLElement[]} */ (Array.from(menu.querySelectorAll('[role="menuitem"]')));
    if (!items.length) return;
    const i = items.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (e.key === "ArrowDown") { e.preventDefault(); e.stopPropagation(); items[i < 0 ? 0 : (i + 1) % items.length]?.focus(); }
    else if (e.key === "ArrowUp") { e.preventDefault(); e.stopPropagation(); items[i <= 0 ? items.length - 1 : i - 1]?.focus(); }
    else if (e.key === "Home") { e.preventDefault(); e.stopPropagation(); items[0]?.focus(); }
    else if (e.key === "End") { e.preventDefault(); e.stopPropagation(); items[items.length - 1]?.focus(); }
    else if (e.key === "Tab") { closeSumMenu(); }
  });
  document.addEventListener("pointerdown", (e) => {
    if (!menu.hidden && !menu.contains(/** @type {Node} */ (e.target)) && e.target !== sumMore && !sumMore?.contains(/** @type {Node} */ (e.target))) closeSumMenu();
  }, true);
  document.addEventListener("keydown", (e) => {
    if (menu.hidden) return;
    if (e.key === "Escape") {
      e.preventDefault();
      e.stopPropagation();
      closeSumMenu();
      sumMore?.focus();
      return;
    }
    if ((e.key === "ArrowDown" || e.key === "ArrowUp") && sumMore && (document.activeElement === sumMore || sumMore.contains(/** @type {Node} */ (document.activeElement)))) {
      const items = /** @type {HTMLElement[]} */ (Array.from(menu.querySelectorAll('[role="menuitem"]')));
      if (!items.length) return;
      e.preventDefault();
      e.stopPropagation();
      (e.key === "ArrowDown" ? items[0] : items[items.length - 1]).focus();
    }
  }, true);
  const repositionSum = () => { if (!menu.hidden) placeSumMenu(); };
  window.addEventListener("resize", repositionSum, { passive: true });
  window.visualViewport?.addEventListener("resize", repositionSum, { passive: true });
  document.addEventListener("swb:close-popovers", closeSumMenu);
  // Alt+= jak w Excelu (e.code — na polskiej klawiaturze Alt bywa AltGr przy literach, „=” jest bezpieczne)
  document.addEventListener("keydown", (e) => {
    if (!e.altKey || e.ctrlKey || e.metaKey || e.code !== "Equal") return;
    if (!focusedCellState || (typeof shouldIgnoreTableArrowNavigation === "function" && shouldIgnoreTableArrowNavigation())) return;
    e.preventDefault();
    autoSum("SUM");
  });

  // ── fx: Wstaw funkcję ──────────────────────────────────────────────────────
  const dlg = document.createElement("div");
  dlg.className = "app-menu fx-dialog";
  dlg.hidden = true;
  dlg.setAttribute("role", "dialog");
  document.body.appendChild(dlg);
  const CATS = ["all", "math", "stat", "fin", "logic", "lookup", "date", "text", "info", "eng", "db"];
  let cat = "all";
  function closeDlg(focusBack) {
    if (dlg.hidden) return;
    dlg.hidden = true;
    if (fxBtn) fxBtn.setAttribute("aria-expanded", "false");
    if (focusBack && fxBtn && fxBtn.offsetParent !== null) fxBtn.focus();
    document.dispatchEvent(new CustomEvent("swb:fx-dialog-closed"));
  }
  function placeDlg() {
    if (typeof swbPlacePopover === "function") {
      return swbPlacePopover(dlg, fxBtn, { align: "left", maxWidth: 420, minHeight: 180, fallbackCenter: true, onClose: () => closeDlg(false) });
    }
    if (!fxBtn) return false;
    const r = fxBtn.getBoundingClientRect();
    const w = Math.min(420, window.innerWidth - 16);
    dlg.style.width = `${w}px`;
    dlg.style.left = `${Math.max(8, Math.min(r.left, window.innerWidth - w - 8))}px`;
    dlg.style.top = `${r.bottom + 6}px`;
    dlg.style.maxHeight = `${Math.max(240, window.innerHeight - r.bottom - 20)}px`;
    return true;
  }
  // Fokus w pasku formuły, dopiero potem zamknięcie okna: na telefonie pasek widać tylko podczas edycji (ph-editing),
  // więc zamknięcie przed fokusem chowało go razem z wstawioną formułą. false = nie ma dokąd pisać.
  function focusFx() {
    if (!fxInput || fxInput.disabled || (typeof swbEditGuard === "function" && !swbEditGuard())) { closeDlg(false); return false; }
    if (document.body.classList.contains("ph-on")) document.body.classList.add("ph-editing");
    fxInput.focus();
    closeDlg(false);
    return true;
  }
  function insertFn(en) {
    if (!focusFx() || !fxInput) return;
    const name = fnLabel(en) + "(";
    const v = fxInput.value;
    if (!v.trimStart().startsWith("=")) {
      setInput(fxInput, "=" + name + ")", name.length + 1);
    } else {
      const pos = fxInput.selectionStart ?? v.length;
      setInput(fxInput, v.slice(0, pos) + name + ")" + v.slice(pos), pos + name.length);
    }
    render(fxInput);
  }
  window.swbInsertFormulaFunction = insertFn;
  window.swbFormulaSyntax = syntaxOf;
  function buildDlg() {
    dlg.setAttribute("aria-label", t("insertFunction"));
    const head = document.createElement("div");
    head.className = "fx-dialog-head";
    const title = document.createElement("div");
    title.className = "fx-dialog-title";
    title.textContent = t("insertFunction");
    const close = document.createElement("button");
    close.type = "button";
    close.className = "fx-act";
    close.textContent = "✕";
    close.setAttribute("aria-label", t("fmtFormulaCancel"));
    close.addEventListener("click", () => closeDlg(true));
    head.append(title, close);
    const search = document.createElement("input");
    search.type = "search";
    search.className = "fx-dialog-search";
    search.placeholder = t("insertFunctionSearch");
    search.setAttribute("aria-label", t("insertFunctionSearch"));
    const tabs = document.createElement("div");
    tabs.className = "fx-dialog-cats";
    const list = document.createElement("div");
    list.className = "fx-dialog-list";
    const hint = document.createElement("p");
    hint.className = "fx-dialog-hint";
    hint.textContent = t("fnInsertHint");
    const fill = () => {
      const q = search.value.trim().toUpperCase();
      const qa = foldAscii(q);
      const frag = document.createDocumentFragment();
      for (let i = 0; i < FN_INDEX.length; i++) {
        const entry = FN_INDEX[i];
        if (cat !== "all" && entry.cat !== cat) continue;
        if (q && !entry.en.includes(q) && !entry.pl.includes(q) && !entry.plAscii.includes(qa)) continue;
        const b = document.createElement("button");
        b.type = "button";
        b.className = "fx-dialog-item";
        const n = document.createElement("span");
        n.className = "fx-suggest-name";
        n.textContent = fnLabel(entry.en);
        const syn = document.createElement("span");
        syn.className = "fx-suggest-syntax";
        syn.textContent = syntaxOf(entry.en);
        b.append(n, syn);
        b.addEventListener("click", () => insertFn(entry.en));
        frag.appendChild(b);
      }
      list.replaceChildren(frag);
    };
    tabs.replaceChildren(...CATS.map((c) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "fx-cat";
      b.textContent = t(`fnCat_${c}`);
      b.setAttribute("aria-pressed", c === cat ? "true" : "false");
      b.addEventListener("click", () => {
        cat = c;
        tabs.querySelectorAll(".fx-cat").forEach((x) => x.setAttribute("aria-pressed", x === b ? "true" : "false"));
        fill();
      });
      return b;
    }));
    search.addEventListener("input", fill);
    search.addEventListener("keydown", (e) => {
      if (e.key === "Enter") { const first = /** @type {HTMLElement | null} */ (list.querySelector(".fx-dialog-item")); if (first) first.click(); e.preventDefault(); }
    });
    // ✦ Opisz słowami (formula-explain.js): formuła od AI, sprawdzona i wyjaśniona przed wstawieniem
    const writer = typeof swbFormulaWriterSection === "function" && typeof LocalAI !== "undefined"
      ? swbFormulaWriterSection((formula) => {
        if (!focusFx() || !fxInput) return;
        setInput(fxInput, formula, formula.length);
        render(fxInput);
      })
      : null;
    dlg.replaceChildren(head, ...(writer ? [writer] : []), search, tabs, list, hint);
    fill();
    if (typeof attachOverflowFade === "function") attachOverflowFade(tabs);
    return search;
  }
  if (fxBtn) fxBtn.addEventListener("click", () => {
    if (!dlg.hidden) { closeDlg(true); return; }
    const search = buildDlg();
    dlg.hidden = false;
    fxBtn.setAttribute("aria-expanded", "true");
    if (!placeDlg()) return;
    if (!matchMedia("(pointer: coarse)").matches) search.focus();
  });
  // Esc na document w fazie capture — zamyka okno także na dotyku (bez fokusu w polu szukania) i po kliku w nagłówek,
  // ale ustępuje pierwszeństwa Palecie poleceń i oknom modalnym otwartym wyżej.
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || dlg.hidden) return;
    const cp = document.getElementById("cmdPaletteBackdrop");
    if (cp && !cp.hidden) return;
    if (document.querySelector(".modal:not(.hidden)")) return;
    e.preventDefault();
    e.stopPropagation();
    closeDlg(true);
  }, true);
  document.addEventListener("pointerdown", (e) => {
    if (!dlg.hidden && !dlg.contains(/** @type {Node} */ (e.target)) && e.target !== fxBtn && !fxBtn?.contains(/** @type {Node} */ (e.target))) closeDlg(false);
  }, true);
  const repositionDlg = () => { if (!dlg.hidden) placeDlg(); };
  window.addEventListener("resize", repositionDlg, { passive: true });
  window.visualViewport?.addEventListener("resize", repositionDlg, { passive: true });
  document.addEventListener("swb:close-popovers", () => closeDlg(false));
})();
