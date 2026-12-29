// @ts-check
// cf-rules-ui.js — panel „Reguły kolorów” (karta Narzędzia główne, na telefonie dolne polecenia).
//
// Dodaje, zmienia i usuwa reguły formatowania warunkowego otwartego arkusza. Plik zmienia app/cf-rules.js, a zapis, Cofnij
// i szkic idą drogą „Formatuj jako tabelę” (sheet-ops-ui.js apply), z historią zachowaną jak przy wierszach i kolumnach.
// Zakres jak w Excelu: to, co zaznaczone. Przy filtrze tylko widoczne wiersze, więc reguła może mieć kilka kawałków.
// „Cały wiersz”: warunek patrzy na jedną kolumnę, a kolor dostają wszystkie kolumny tabeli.

const swbCfRulesUi = (() => {
  const body = document.getElementById("cfRulesBody");
  const panel = /** @type {HTMLDetailsElement | null} */ (document.getElementById("panel-color-rules"));
  // shortcut: tyle osobnych kawałków sprawdziliśmy w Excelu; więcej, gdy sprawdzimy więcej
  const MAX_RANGES = 2500;
  const MAX_DUP_ROWS = 100; // „powtórzone” w całym wierszu liczy każdy kawałek osobno, a wzór w Excelu ma limit 8192 znaków
  const KINDS = {
    cfGroupValue: ["gt", "lt", "between", "eq", "contains", "dup"],
    cfGroupDate: ["before", "after", "dbetween", "on", "past", ...Object.keys(swbCfRules.PERIODS)],
  };
  const TYPES = { colorScale: "Scale", dataBar: "Bar", iconSet: "Icons", expression: "Formula", top10: "Top", aboveAverage: "Average", timePeriod: "Date", uniqueValues: "Unique" };
  const SVG = {
    pencil: '<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/>',
    trash: '<path d="M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>',
  };
  /** @type {any} */ let editing = null; // reguła z listy, którą zmienia formularz
  let colPicked = false; // kolumnę z warunkiem wybrał człowiek: nie idzie już za zaznaczeniem
  let shownFor = ""; // plik, arkusz i język, dla których stoi formularz
  let shownList = "";
  let queued = false;

  /** @param {string} tag @param {Record<string, any>} [props] @param {...(Node | string)} kids @returns {any} */
  const el = (tag, props = {}, ...kids) => { const n = Object.assign(document.createElement(tag), props); n.append(...kids); return n; };
  const icon = (/** @type {string} */ name) => {
    const s = el("span", { className: "cf-ico", innerHTML: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${SVG[name]}</svg>` });
    return s.firstChild;
  };
  // Po kliknięciu, nie w jego trakcie: przycisk znikający z panelu wyglądał jak klik obok i panel się zamykał (bootstrap.js).
  const reform = (/** @type {any} */ rule) => setTimeout(() => {
    startForm(rule);
    byId("cfForm").scrollIntoView({ block: "nearest" });
    byId("cfKind").focus({ preventScroll: true });
  });
  const byId = (/** @type {string} */ id) => /** @type {any} */ (document.getElementById(id));
  const picked = (/** @type {string} */ name) => /** @type {HTMLInputElement | null} */ (body?.querySelector(`input[name="${name}"]:checked`))?.value || "";

  // ── reguły arkusza ───────────────────────────────────────────────────────────
  // Od najważniejszej, jak w Excelu. Dalszy ciąg paska danych z <extLst> to ta sama reguła, więc go nie pokazujemy.
  function rules() {
    /** @type {any[]} */
    const all = (currentCFRules?.get(currentSheetName) || []).flatMap((/** @type {any} */ b) => b.rules.map((/** @type {any} */ r) => ({ ...r, ranges: b.ranges })));
    const links = new Set(all.filter((r) => !r.x14 && r.link).map((r) => r.link));
    return all.filter((r) => !(r.x14 && links.has(r.link))).sort((a, b) => a.priority - b.priority || a.pos - b.pos);
  }
  const colorsOf = (/** @type {any} */ r) => r.dxf || (r.dxfId == null ? null : currentDxfs[r.dxfId]) || {};
  const hex = (/** @type {any} */ c) => String(c || "").replace("#", "").slice(-6).toUpperCase();
  const styleOf = (/** @type {any} */ r) => {
    const c = colorsOf(r);
    return c.borderColor ? "" : Object.keys(swbCfRules.STYLES).find((k) => hex(swbCfRules.STYLES[k].font) === hex(c.fontColor) && hex(swbCfRules.STYLES[k].fill) === hex(c.fillColor)) || "";
  };
  // Wpis jak w komórce, z dwiema różnicami: „1 000 000” to liczba (w komórce bywa numerem telefonu), a po apostrofie
  // tekst zostaje co do znaku, także pusty i ze spacją na końcu.
  function parse(/** @type {string} */ raw) {
    const text = raw.trim();
    if (text[0] === "'") return { value: raw.trimStart().slice(1), type: "string" };
    return parseInputValue(/^[-+]?\d{1,3}(?:\s\d{3})+$/.test(text) ? text.replace(/\s/g, "") : text);
  }
  // ── daty ─────────────────────────────────────────────────────────────────────
  const isoOf = (/** @type {Date} */ d) => [String(d.getFullYear()).padStart(4, "0"), String(d.getMonth() + 1).padStart(2, "0"), String(d.getDate()).padStart(2, "0")].join("-");
  const dayText = (/** @type {string} */ iso) => (currentLang === "en" ? iso : iso.split("-").reverse().join("."));
  const todayText = () => dayText(isoOf(new Date()));
  // Excel zapisuje datę w regule jako numer dnia (46385); pokazujemy ją jako datę, gdy w pierwszej wypełnionej komórce zakresu jest data.
  function overDates(/** @type {any[]} */ ranges, /** @type {number | undefined} */ col) {
    const ws = workbook?.Sheets[currentSheetName] || {};
    let left = 1000;
    for (const { s, e } of ranges) {
      for (let i = s.r; i <= e.r && left-- > 0; i++) {
        const cell = ws[XLSX.utils.encode_cell({ r: i, c: col ?? s.c })];
        if (cell?.v != null && cell.v !== "") return cell.v instanceof Date && !swbFillIsTimeFmt(cell.z);
      }
    }
    return false;
  }
  // Numer dnia jako data, ale tylko gdy z tej daty wróci ten sam numer: w systemie 1900 dzień 60 (29.02.1900) nie istnieje.
  function dayOf(/** @type {any} */ v) {
    const old = fcIs1904();
    if (!Number.isInteger(v) || v < (old ? 0 : 1) || v > (old ? 2957003 : 2958465)) return v;
    const d = fcSerialToDate(v + (old ? 1462 : 0));
    return fcFileSerial(d) === v ? d : v;
  }
  function told(/** @type {any} */ r) {
    const d = swbCfRules.describe(r);
    if (d && swbCfRules.needs(d.kind).dates) return { ...d, values: d.values.map((/** @type {string} */ v) => new Date(`${v}T00:00`)) };
    if (!d || !d.values.some(Number.isInteger) || !overDates(r.ranges, d.col)) return d;
    return { ...d, values: d.values.map(dayOf) };
  }
  // tekst, po którego wpisaniu w pole wyjdzie ta sama wartość (tekst „12” dostaje apostrof, jak w komórce)
  function shown(/** @type {any} */ v, /** @type {boolean} */ plain) {
    if (v instanceof Date) return dayText(isoOf(v));
    if (typeof v === "boolean") return v ? (currentLang === "en" ? "TRUE" : "PRAWDA") : (currentLang === "en" ? "FALSE" : "FAŁSZ");
    if (typeof v === "number") return currentLang === "en" ? String(v) : String(v).replace(".", ",");
    const back = plain ? null : parse(v);
    return plain || (back && back.type === "string" && back.value === v) ? v : `'${v}`;
  }
  function title(/** @type {any} */ r, /** @type {any} */ d) {
    if (!d) return t(`cfType${TYPES[r.type] || (/text|with|blanks|errors/i.test(r.type) ? "Text" : r.type === "cellIs" ? "Value" : "Other")}`);
    const [a, b] = d.values.map((/** @type {any} */ v) => (typeof v === "string" ? (currentLang === "en" ? `“${v}”` : `„${v}”`) : shown(v, true)));
    return t(`cfSay_${d.kind}`, { a, b });
  }
  function rangesText(/** @type {any[]} */ ranges) {
    const first = swbCfRules.sqrefOf(ranges.slice(0, 3)).split(" ").join(", ");
    return ranges.length > 3 ? t("cfRangesMore", { first, n: ranges.length - 3 }) : first;
  }
  const cellsIn = (/** @type {any[]} */ ranges) => ranges.reduce((n, g) => n + (g.e.r - g.s.r + 1) * (g.e.c - g.s.c + 1), 0);

  // ── zakres ───────────────────────────────────────────────────────────────────
  const runs = (/** @type {number[]} */ list) => {
    /** @type {[number, number][]} */
    const out = [];
    for (const n of list) { const last = out[out.length - 1]; if (last && last[1] === n - 1) last[1] = n; else out.push([n, n]); }
    return out;
  };
  const wholeRow = () => picked("cfPaint") === "row";
  const keepsPaint = () => (swbCfRules.describe(editing)?.col != null) === wholeRow();
  function dataRows() {
    let r1 = Infinity, r2 = -1;
    for (const row of baseRows) if (Number.isFinite(row?.rowIndex0)) { r1 = Math.min(r1, row.rowIndex0); r2 = Math.max(r2, row.rowIndex0); }
    return { r1, r2 };
  }
  /** @returns {{ ranges?: any[], why?: string }} */
  function scope(/** @type {string} */ mode) {
    const s = cellsOf(mode);
    return s.ranges && wholeRow() && byId("cfKind").value === "dup" && swbCfRules.rowRuns(swbCfRules.sqrefOf(s.ranges)).length > MAX_DUP_ROWS ? { why: "cfTooManyRows" } : s;
  }
  /** @returns {{ ranges?: any[], why?: string }} */
  function cellsOf(/** @type {string} */ mode) {
    if (mode === "keep" && keepsPaint()) return { ranges: editing.ranges };
    if (!currentDisplayModel || currentDisplayModel.mode !== "wide") return { why: "cfNotWide" };
    const lastCol = currentStartCol + swbRealHeaderCount() - 1;
    const tg = swbRowOpsUi.target({ quiet: true });
    if (mode === "keep") { // te same wiersze, ale z komórek na cały wiersz albo odwrotnie
      const [c1, c2] = wholeRow() ? [currentStartCol, lastCol] : [Number(byId("cfCol").value), Number(byId("cfCol").value)];
      /** @type {[number, number][]} */
      const rows = [];
      for (const { s, e } of editing.ranges.slice().sort((/** @type {any} */ a, /** @type {any} */ b) => a.s.r - b.s.r)) {
        const last = rows[rows.length - 1];
        if (last && s.r <= last[1] + 1) last[1] = Math.max(last[1], e.r); else rows.push([s.r, e.r]);
      }
      return { ranges: rows.map(([r1, r2]) => ({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } })) };
    }
    const from = wholeRow() ? [{ s: { c: currentStartCol }, e: { c: lastCol } }] : editing ? editing.ranges : tg ? [{ s: { c: tg.c0 }, e: { c: tg.c1 } }] : null;
    if (mode === "col" && from) {
      const { r1, r2 } = dataRows();
      if (r2 < 0) return { why: "cfNoRows" };
      if (!editing && !wholeRow() && tg?.derived) return { why: "roDerived" };
      const cols = new Set();
      for (const g of from) for (let c = g.s.c; c <= Math.min(g.e.c, lastCol); c++) cols.add(c);
      const ranges = runs([...cols].sort((a, b) => a - b)).map(([c1, c2]) => ({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } }));
      return ranges.length ? { ranges } : { why: "cfNoRows" };
    }
    if (!tg) return { why: "cfPick" };
    if (tg.derived && !wholeRow()) return { why: "roDerived" };
    const [c1, c2] = tg.wholeRows || wholeRow() ? [currentStartCol, lastCol] : [tg.c0, tg.c1];
    const merge = tg.rows.length === 1 && c1 === c2 && (currentMerges || []).find((/** @type {any} */ m) => m?.s && m.e && m.s.r <= tg.rows[0] && m.e.r >= tg.rows[0] && m.s.c <= c1 && m.e.c >= c1);
    if (merge) return { ranges: [{ s: { ...merge.s }, e: { ...merge.e } }] };
    const ranges = runs(tg.rows).map(([r1, r2]) => ({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } }));
    return ranges.length > MAX_RANGES ? { why: "cfTooMany" } : { ranges };
  }

  // ── wartości z formularza ────────────────────────────────────────────────────
  /** @returns {{ values?: any[], why?: string, at?: string }} */
  function readValues(/** @type {string} */ kind, /** @type {any[]} */ ranges) {
    const { count, dates } = swbCfRules.needs(kind);
    /** @type {any[]} */
    const values = [];
    for (const id of ["cfValue", "cfValue2"].slice(0, count)) {
      const text = byId(id).value;
      const p = kind === "contains" ? text && { value: text } : parse(text); // „zawiera” szuka też spacji, jak Excel
      if (!p) return { why: "cfNeedValue", at: id };
      if (kind === "contains") { values.push(p.value); continue; }
      // godzina to liczba w formacie godziny: „8:30” cicho dałoby regułę na 0,354…
      if (p.type === "formula" || p.type === "error") return { why: "cfNoFormula", at: id };
      if (/\d:\d/.test(text) && p.type !== "string") return { why: "cfNoTime", at: id };
      if (dates && p.type !== "date") return { why: "cfNeedDate", at: id };
      // „1/2” to dla Excela data; poza kolumną z datami chodzi o ten tekst, a nie o numer dnia
      if (p.type === "date" && !dates && !/\d{4}/.test(text) && !overDates(ranges, wholeRow() ? Number(byId("cfCol").value) : undefined)) {
        if (kind !== "eq") return { why: "cfNeedNumber", at: id };
        values.push(text.trim());
        continue;
      }
      if (p.type === "date") {
        if (p.value.getFullYear() < (fcIs1904() ? 1904 : 1900)) return { why: "cfNeedDate", at: id };
        values.push(dates ? isoOf(p.value) : fcFileSerial(p.value));
        continue;
      }
      if (kind !== "eq" && p.type !== "number") return { why: "cfNeedNumber", at: id };
      values.push(p.value);
    }
    if (count === 2) values.sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
    return { values };
  }
  function complain(/** @type {string} */ why = "", /** @type {string} */ at = "") {
    const box = byId("cfError");
    box.textContent = why ? t(why, { day: todayText() }) : "";
    box.classList.toggle("hidden", !why);
    ["cfValue", "cfValue2"].forEach((id) => (id === at ? byId(id).setAttribute("aria-invalid", "true") : byId(id).removeAttribute("aria-invalid")));
    if (at) byId(at).focus();
  }

  // ── zapis ────────────────────────────────────────────────────────────────────
  async function run(/** @type {any} */ change, /** @type {string} */ what) {
    if (swbSheetOpsUi.isBusy()) return false;
    const sheet = currentSheetName;
    return swbSheetOpsUi.apply((/** @type {any} */ zip) => swbCfRules.apply(zip, { sheet, ...change }).catch((err) => {
      if (/^cfRule/.test(err.message)) err.i18nKey = err.message;
      throw err;
    }), () => t(`cfDone${what}`), { undo: t(`cfStep${what}`), undoKey: "roUndone", redoKey: "roRedone", failKey: "cfFailed", stay: true, toast: () => swbRowOpsUi.undoToast() });
  }
  async function submit() {
    const kind = byId("cfKind").value;
    const mode = picked("cfScope");
    const where = scope(mode);
    const { values, why, at } = readValues(kind, where.ranges || []);
    if (why) { complain(why, at); return; }
    if (!where.ranges) { complain(where.why); return; }
    // zakres do końca danych rośnie po dopisaniu wiersza (row-grow.js), więc liczenie „powtórzonych” też;
    // jednowierszowy kawałek nie rośnie (xlsx-grow.js)
    const col = wholeRow() ? { col: Number(byId("cfCol").value), open: where.ranges.some((g) => g.e.r >= dataRows().r2 && (mode === "col" || g.e.r > g.s.r)) } : {};
    complain();
    const rule = editing;
    // nietknięty kolor zostaje ze stylem z pliku: Excel trzyma w nim też pogrubienie, przekreślenie i format liczby
    const style = rule && picked("cfStyle") === styleOf(rule) ? null : swbCfRules.STYLES[picked("cfStyle")];
    const change = rule
      ? { edit: { pos: rule.pos, sig: swbCfRules.sigOf(rule), kind, values, ...col, ...(mode === "keep" && keepsPaint() ? {} : { ranges: where.ranges }), ...(style ? { style } : {}) } }
      : { add: { ranges: where.ranges, kind, values, style, ...col } };
    if (!(await run(change, rule ? "Edit" : "Add"))) return;
    startForm(null);
    // na telefonie panel zasłania całą tabelę, a wynik jest w niej
    if (document.body.classList.contains("ph-on")) setSidebarOpen(false);
  }

  // ── formularz ────────────────────────────────────────────────────────────────
  const radio = (/** @type {string} */ name, /** @type {string} */ value, /** @type {string} */ cls, /** @type {boolean} */ checked, /** @type {any} */ face) =>
    el("label", { className: cls }, el("input", { type: "radio", name, value, checked }), face);
  function swatch(/** @type {string} */ value, /** @type {string} */ name, /** @type {any} */ c, /** @type {boolean} */ checked) {
    const face = el("span", { textContent: "Ab" });
    if (c.fillColor) face.style.background = c.fillColor;
    if (c.fontColor) face.style.color = c.fontColor;
    const label = radio("cfStyle", value, "cf-swatch", checked, face);
    label.firstChild.setAttribute("aria-label", name);
    label.dataset.hint = "";
    label.dataset.hintPl = label.dataset.hintEn = name;
    return label;
  }
  function startForm(/** @type {any} */ rule) {
    editing = rule;
    const d = rule && told(rule);
    const own = rule ? styleOf(rule) : "red";
    const row = d?.col != null;
    colPicked = !!rule;
    const field = (/** @type {string} */ id, /** @type {string} */ value) => el("label", { className: "field", id: `${id}Field` }, el("span", { id: `${id}Label` }),
      el("input", { id, type: "text", value, autocomplete: "off", spellcheck: false, enterKeyHint: "done" }));
    const value = (/** @type {number} */ i) => (d && d.values[i] != null ? shown(d.values[i], d.kind === "contains") : "");
    const kind = el("select", { id: "cfKind" }, ...Object.entries(KINDS).map(([group, list]) => el("optgroup", { label: t(group) }, ...list.map((k) => el("option", { value: k, textContent: t(`cfKind_${k}`) })))));
    kind.value = d ? d.kind : "gt";
    kind.addEventListener("change", () => { syncKind(); complain(); });
    const group = (/** @type {string} */ id, /** @type {string} */ label, /** @type {string} */ cls, /** @type {any[]} */ ...kids) => {
      const g = el("div", { className: cls }, ...kids);
      g.setAttribute("role", "radiogroup");
      g.setAttribute("aria-labelledby", id);
      return el("div", { className: "field" }, el("span", { id, textContent: t(label) }), g);
    };
    const form = el("form", { id: "cfForm", className: "stack", noValidate: true },
      el("div", { className: "field-subtitle", textContent: t(rule ? "cfEditTitle" : "cfNewTitle") }),
      group("cfPaintLabel", "cfPaintLabel", "cf-scope",
        radio("cfPaint", "cell", "cf-pill", !row, el("span", { textContent: t("cfPaintCell") })),
        radio("cfPaint", "row", "cf-pill", row, el("span", { textContent: t("cfPaintRow") }))),
      el("label", { className: "field", id: "cfColField" }, el("span", { textContent: t("cfColLabel") }), el("select", { id: "cfCol" })),
      group("cfScopeLabel", "cfScopeLabel", "cf-scope",
        ...(rule ? [radio("cfScope", "keep", "cf-pill", true, el("span", { textContent: t("cfScopeKeep") }))] : []),
        radio("cfScope", "sel", "cf-pill", !rule, el("span", { id: "cfScopeSel" })),
        radio("cfScope", "col", "cf-pill", false, el("span", { id: "cfScopeCol" }))),
      el("p", { id: "cfWhere", className: "cf-where" }),
      el("label", { className: "field" }, el("span", { textContent: t("cfKindLabel") }), kind),
      el("div", { className: "cf-values" }, field("cfValue", value(0)), field("cfValue2", value(1))),
      el("p", { id: "cfError", className: "cf-error hidden", role: "alert" }),
      group("cfStyleLabel", "cfStyleLabel", "cf-swatches",
        ...(rule && !own ? [swatch("", t("cfColorNow"), colorsOf(rule), true)] : []),
        ...Object.keys(swbCfRules.STYLES).map((k) => swatch(k, t(`cfColor_${k}`), { fontColor: `#${hex(swbCfRules.STYLES[k].font)}`, fillColor: `#${hex(swbCfRules.STYLES[k].fill)}` }, k === own))),
      el("div", { className: "cf-actions" },
        el("button", { className: "btn", type: "submit", id: "cfSubmit", textContent: t(rule ? "cfSave" : "cfAdd") }),
        ...(rule ? [el("button", { className: "btn ghost", type: "button", id: "cfCancel", textContent: t("cfCancel"), onclick: () => reform(null) })] : [])));
    form.addEventListener("submit", (/** @type {Event} */ e) => { e.preventDefault(); submit(); });
    form.addEventListener("change", (/** @type {any} */ e) => {
      if (e.target.id === "cfCol") colPicked = true;
      // nowa reguła całego wiersza zwykle dotyczy całej tabeli, a nie jednego zaznaczonego wiersza
      if (e.target.name === "cfPaint" && !editing) body?.querySelectorAll(`input[name="cfScope"]`).forEach((x) => { const i = /** @type {HTMLInputElement} */ (x); i.checked = i.value === (wholeRow() ? "col" : "sel"); });
      syncWhere();
    });
    form.addEventListener("input", () => complain()); // stary błąd znika od pierwszej poprawki
    byId("cfForm").replaceWith(form);
    syncCols(d?.col ?? rule?.ranges[0].s.c);
    syncKind();
    syncWhere();
    shownList = ""; // zaznaczenie zmienianej reguły na liście
    syncList();
  }
  function syncKind() {
    const kind = byId("cfKind").value;
    const { count, dates } = swbCfRules.needs(kind);
    byId("cfValueField").parentElement.classList.toggle("hidden", !count);
    byId("cfValue2Field").classList.toggle("hidden", count < 2);
    byId("cfValueLabel").textContent = t(count === 2 ? "cfFrom" : dates ? "cfDate" : kind === "contains" ? "cfText" : kind === "eq" ? "cfEqual" : "cfNumber");
    for (const id of ["cfValue", "cfValue2"]) byId(id).placeholder = dates ? todayText() : "";
    byId("cfValue2Label").textContent = t("cfTo");
  }
  const colText = (/** @type {number} */ c) => {
    const name = String(currentHeaders[c - currentStartCol] ?? "").trim();
    return name ? `${name} (${XLSX.utils.encode_col(c)})` : XLSX.utils.encode_col(c);
  };
  function syncCols(/** @type {number | undefined} */ want = undefined) {
    const box = byId("cfCol");
    const n = currentDisplayModel?.mode === "wide" ? swbRealHeaderCount() : 0;
    const cols = Array.from({ length: n }, (_, i) => currentStartCol + i);
    const now = want ?? (box.options.length ? Number(box.value) : currentStartCol);
    if (colPicked && !cols.includes(now)) cols.push(now); // reguła z Excela może patrzeć na kolumnę poza tabelą
    const names = cols.map(colText);
    if (names.join("\u0000") !== [...box.options].map((/** @type {any} */ o) => o.textContent).join("\u0000")) box.replaceChildren(...cols.map((c, i) => el("option", { value: c, textContent: names[i] })));
    const tg = colPicked ? null : swbRowOpsUi.target({ quiet: true });
    box.value = String(tg && !tg.wholeRows && cols.includes(tg.c0) ? tg.c0 : cols.includes(now) ? now : cols[0]);
  }
  function syncWhere() {
    const row = wholeRow();
    syncCols();
    byId("cfColField").classList.toggle("hidden", !row);
    byId("cfScopeSel").textContent = t(row ? "cfScopeSelRows" : "cfScopeSel");
    byId("cfScopeCol").textContent = t(row ? "cfScopeTable" : "cfScopeCol");
    const { ranges = [], why } = scope(picked("cfScope"));
    const box = byId("cfWhere");
    const n = row ? ranges.reduce((sum, g) => sum + g.e.r - g.s.r + 1, 0) : cellsIn(ranges);
    const text = why ? t(why) : t(row ? "cfWhereRows" : "cfWhere", { ranges: rangesText(ranges), n: n.toLocaleString(currentLang === "en" ? "en" : "pl") });
    if (box.textContent !== text) box.textContent = text;
    box.classList.toggle("is-off", !!why);
  }

  // ── lista ────────────────────────────────────────────────────────────────────
  function chip(/** @type {any} */ r) {
    const c = colorsOf(r);
    const n = el("span", { className: "cf-chip", textContent: r.colorScale ? "" : "Ab" });
    n.setAttribute("aria-hidden", "true");
    if (r.colorScale) n.style.background = `linear-gradient(90deg, ${r.colorScale.colors.filter(Boolean).join(", ")})`;
    else if (c.fillColor) n.style.background = c.fillColor;
    if (c.fontColor) n.style.color = c.fontColor;
    else if (c.fillColor) n.style.color = isLightColor(c.fillColor) ? "#000000" : "#FFFFFF";
    if (c.borderColor) n.style.boxShadow = `inset 0 0 0 2px ${c.borderColor}`;
    return n;
  }
  function row(/** @type {any} */ r) {
    const d = told(r);
    const name = title(r, d);
    const where = d?.col == null ? rangesText(r.ranges) : t("cfRowBy", { col: colText(d.col), ranges: rangesText(r.ranges) });
    const same = !!editing && editing.pos === r.pos;
    const button = (/** @type {string} */ ico, /** @type {string} */ key, /** @type {() => void} */ onclick) => {
      const b = el("button", { type: "button", className: `cf-act cf-${ico}`, onclick }, icon(ico));
      b.setAttribute("aria-label", t(key, { name, where }));
      b.dataset.hint = "";
      b.dataset.hintPl = b.dataset.hintEn = t(`${key}Short`);
      return b;
    };
    return el("li", { className: `cf-rule${same ? " is-editing" : ""}` }, chip(r),
      el("span", { className: "cf-text" }, el("span", { className: "cf-name", textContent: name }),
        el("span", { className: "cf-range", textContent: d ? where : `${where} · ${t(r.pivot ? "cfFromPivot" : "cfFromExcel")}` })),
      ...(d ? [button("pencil", "cfEditRule", () => reform(r))] : []),
      ...(r.pivot ? [] : [button("trash", "cfDelRule", () => remove(r))]));
  }
  async function remove(/** @type {any} */ r) {
    if (!(await run({ remove: { pos: r.pos, sig: swbCfRules.sigOf(r) } }, "Del"))) return;
    if (editing) startForm(null); // numery reguł się przesunęły
    syncList();
    if (document.activeElement === document.body) byId("cfKind").focus({ preventScroll: true }); // przycisk zniknął razem z regułą
  }
  function syncList() {
    const list = rules();
    const key = JSON.stringify([list.map((r) => [r.pos, swbCfRules.sigOf(r), r.dxfId, r.text, swbCfRules.sqrefOf(r.ranges)]), editing?.pos, currentHeaders, sheetDataStamp]); // dane mówią, czy próg pokazać jako datę
    if (key === shownList) return;
    shownList = key;
    byId("cfListTitle").textContent = list.length ? t("cfListTitle", { n: list.length }) : t("cfListEmpty");
    byId("cfList").replaceChildren(...list.map(row));
  }

  // ── całość ───────────────────────────────────────────────────────────────────
  function build() {
    if (!body) return;
    // .ods, .xlsb i .numbers to też ZIP, ale bez arkuszy w XML-u Excela
    const zip = originalFileBytes && originalFileBytes[0] === 0x50 && originalFileBytes[1] === 0x4b && !/^(?:ods|xlsb|numbers)$/i.test(workbook?.bookType || currentFileName.split(".").pop());
    editing = null;
    shownList = "";
    if (!workbook || !zip) {
      body.replaceChildren(el("p", { className: "cf-note", id: "cfNoFile", textContent: t(workbook ? "cfNotXlsx" : "cfNoFile") }));
      return;
    }
    body.replaceChildren(
      el("div", { className: "cf-note hidden", id: "cfHidden" }, el("span", { textContent: t("cfHidden") }),
        el("button", { type: "button", className: "btn ghost", textContent: t("cfShow"), onclick: () => showConditionalFormattingEl.click() })),
      el("form", { id: "cfForm" }),
      el("div", { className: "field-subtitle", id: "cfListTitle" }),
      el("ul", { className: "cf-list", id: "cfList" }));
    startForm(null);
  }
  function syncNow() {
    queued = false;
    if (!panel?.open || !isSidebarOpen()) return;
    const key = [swbFileId, currentSheetName, currentLang, !!workbook, originalFileBytes?.[0]].join("\u0000");
    if (key !== shownFor) { shownFor = key; build(); }
    if (!byId("cfForm")) return;
    byId("cfHidden").classList.toggle("hidden", showConditionalFormattingEl.checked);
    // zmieniana reguła zniknęła albo jest już inna (Cofnij, usunięte wiersze)
    if (editing) {
      const now = rules().find((r) => r.pos === editing.pos && r.dxfId === editing.dxfId && swbCfRules.sigOf(r) === swbCfRules.sigOf(editing));
      if (now) editing = now; else startForm(null);
    }
    syncWhere();
    syncList();
  }
  /** Zaznaczenie, arkusz albo język się zmienił; zamknięty panel nic nie liczy. */
  function sync() {
    if (queued || !panel?.open || !isSidebarOpen()) return;
    queued = true;
    requestAnimationFrame(syncNow);
  }
  if (panel) {
    panel.addEventListener("toggle", sync);
    new MutationObserver(sync).observe(document.documentElement, { attributes: true, attributeFilter: ["class"] });
    showConditionalFormattingEl.addEventListener("change", sync);
  }
  return { sync };
})();
