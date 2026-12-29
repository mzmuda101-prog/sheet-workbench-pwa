// @ts-check
// cf-rules.js — dodawanie, zmiana i usuwanie reguł kolorów (formatowanie warunkowe) w pliku .xlsx.
//
// Działa na paczce ZIP tekstowo, jak sheet-ops.js (test w Node: scripts/cf-rules-edit-test.js). Panel: cf-rules-ui.js.
// Zmieniamy tylko wskazaną regułę, resztę XML przepisujemy znak w znak:
//   • style (<dxf>) tylko dopisujemy na końcu albo bierzemy identyczny istniejący: reguły wskazują je numerem;
//   • nowa reguła staje na górze listy (priority 1), jak w Excelu; numery innych przesuwają się tylko do pierwszej
//     wolnej liczby, a ich kolejność się nie zmienia;
//   • regułę wskazuje numer elementu <cfRule> w arkuszu (`pos`, liczony tak samo w parseSheetCF) i jej treść (`sig`).

const swbCfRules = (() => {
  const { workbookInfo, util } = typeof swbSheetOps !== "undefined" ? swbSheetOps : require("./sheet-ops.js");
  const { read, write, relsOf, relsPathOf, dirOf, resolveTarget, decodeXml, escText, escAttr } = util;

  // Kolory do wyboru: trzy pierwsze jak gotowe zestawy Excela (jasne tło, ciemny tekst tego samego koloru).
  const STYLES = {
    red: { font: "FF9C0006", fill: "FFFFC7CE" },
    yellow: { font: "FF9C5700", fill: "FFFFEB9C" },
    green: { font: "FF006100", fill: "FFC6EFCE" },
    blue: { font: "FF1F4E79", fill: "FFBDD7EE" },
    violet: { font: "FF5B2C83", fill: "FFE4D3F2" },
  };

  // ── XML z pozycjami w tekście ────────────────────────────────────────────────
  const TAG = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([\w:.-]+)((?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)(\/?)>/g;
  /** @typedef {{ local: string, prefix: string, tag: string, start: number, openEnd: number, closeStart: number, end: number, kids: Node[] }} Node */
  /** @returns {Node[]} */
  function parse(/** @type {string} */ xml, from = 0) {
    /** @type {Node} */
    const root = { local: "", prefix: "", tag: "", start: from, openEnd: from, closeStart: xml.length, end: xml.length, kids: [] };
    const stack = [root];
    TAG.lastIndex = from;
    for (let m; (m = TAG.exec(xml));) {
      if (!m[2]) continue;
      const end = m.index + m[0].length;
      if (m[1]) {
        if (stack.length === 1) break; // zamknięcie elementu, w którego środku zaczęliśmy
        const node = /** @type {Node} */ (stack.pop()); // stos ma tu co najmniej dwa elementy
        node.closeStart = m.index;
        node.end = end;
        continue;
      }
      const i = m[2].indexOf(":");
      const node = { local: m[2].slice(i + 1), prefix: m[2].slice(0, i + 1), tag: m[0], start: m.index, openEnd: end, closeStart: end, end, kids: [] };
      stack[stack.length - 1].kids.push(node);
      if (!m[4]) stack.push(node);
    }
    return root.kids;
  }
  const all = (/** @type {Node[]} */ nodes, /** @type {string} */ local) => nodes.flatMap((n) => (n.local === local ? [n] : all(n.kids, local)));
  // atrybuty po kolei od początku znacznika: text="priority='1'" to wartość, nie atrybut
  const ATTR = /\s([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')/g;
  const attr = (/** @type {string} */ tag, /** @type {string} */ name) => {
    const m = [...tag.matchAll(ATTR)].find((x) => x[1] === name);
    return m ? decodeXml(m[2].slice(1, -1)) : null;
  };
  const isOn = (/** @type {string} */ tag, /** @type {string} */ name) => /^(?:1|true)$/.test(attr(tag, name) || "");
  const setAttr = (/** @type {string} */ tag, /** @type {string} */ name, /** @type {string | number} */ value) => (attr(tag, name) == null
    ? tag.replace(/\s*(\/?)>$/, (m, slash) => ` ${name}="${value}"${slash}>`)
    : tag.replace(ATTR, (m, n, old) => (n === name ? `${m.slice(0, -old.length)}"${value}"` : m)));
  // zmiany { start, end, text } na tekście; od końca, żeby pozycje się nie przesuwały
  const splice = (/** @type {string} */ xml, /** @type {{ start: number, end: number, text: string }[]} */ edits) => edits.slice()
    .sort((a, b) => b.start - a.start || b.end - a.end).reduce((s, e) => s.slice(0, e.start) + e.text + s.slice(e.end), xml);
  // koniec wiersza \r\n czytnik XML widzi jako \n: bez tego treść reguły różniła się od tej z panelu
  const textOf = (/** @type {string} */ xml, /** @type {Node} */ n) => decodeXml(xml.slice(n.openEnd, n.closeStart).replace(/\r\n?/g, "\n").replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, (m, s) => escText(s)));

  // ── arkusz: reguły w kolejności elementów ────────────────────────────────────
  function sheetTree(/** @type {string} */ xml) {
    const open = /<((?:[\w.-]+:)?)sheetData\b[^>]*?(\/?)>/.exec(xml);
    if (!open) throw new Error("brak danych arkusza");
    const close = `</${open[1]}sheetData>`;
    const dataEnd = open[2] ? open.index + open[0].length : xml.lastIndexOf(close) + close.length;
    const kids = parse(xml, dataEnd);
    const rules = all(kids, "conditionalFormatting").flatMap((block) => all(block.kids, "cfRule").map((node) => {
      const x14 = kids.every((k) => k !== block); // blok w <extLst>
      return {
        block, node, x14,
        type: attr(node.tag, "type") || "",
        priority: Number(attr(node.tag, "priority") || 0),
        formulas: node.kids.filter((k) => k.local === "formula" || k.local === "f").map((k) => textOf(xml, k)),
        // zwykła reguła paska danych wskazuje swój ciąg dalszy w <extLst> po identyfikatorze
        link: x14 ? attr(node.tag, "id") : all(node.kids, "id").map((k) => textOf(xml, k))[0] || null,
        operator: attr(node.tag, "operator") || "",
        timePeriod: attr(node.tag, "timePeriod") || "",
        pivot: isOn(block.tag, "pivot"),
      };
    }));
    // przedrostek z korzenia: ten z <sheetData> może obowiązywać tylko w nim
    return { prefix: /<((?:[\w.-]+:)?)worksheet[\s>]/.exec(xml)?.[1] ?? open[1], dataEnd, kids, rules };
  }
  // Bez zakresu: po dopisaniu wierszy rośnie w aplikacji osobno od pliku i dobra reguła byłaby odrzucana.
  const sigOf = (/** @type {{ type: string, priority: number, operator: string, formulas: string[], timePeriod?: string }} */ r) => JSON.stringify([r.type, r.priority, r.operator, r.formulas, r.timePeriod || ""]);

  // ── co mówi reguła ───────────────────────────────────────────────────────────
  // values: liczby, tekst, PRAWDA/FAŁSZ albo daty „2026-12-29” (rodzaje z DATE_VALUES). null = reguła, której panel nie umie zmienić („z Excela”).
  const NUM = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[-+]?\d+)?$/i;
  function literal(/** @type {string | undefined} */ f) {
    const s = String(f ?? "").trim();
    if (NUM.test(s)) return Number(s);
    if (/^(?:TRUE|FALSE)$/i.test(s)) return /^t/i.test(s);
    const m = /^"((?:[^"]|"")*)"$/.exec(s);
    return m ? m[1].replace(/""/g, '"') : null;
  }
  const toFormula = (/** @type {number | string | boolean} */ v) => (typeof v === "string" ? `"${v.replace(/"/g, '""')}"` : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v).replace("e", "E"));
  const searchFormula = (/** @type {string} */ text, /** @type {string} */ cell) => `NOT(ISERROR(SEARCH(${toFormula(text)},${cell})))`;
  const CELL_IS = { greaterThan: "gt", lessThan: "lt", between: "between", equal: "eq" };
  // Okresy Excela (timePeriod) z formułami, jakie sam zapisuje. Tydzień od niedzieli.
  /** @type {Record<string, (c: string) => string>} */
  const PERIODS = {
    today: (c) => `FLOOR(${c},1)=TODAY()`,
    yesterday: (c) => `FLOOR(${c},1)=TODAY()-1`,
    tomorrow: (c) => `FLOOR(${c},1)=TODAY()+1`,
    last7Days: (c) => `AND(TODAY()-FLOOR(${c},1)<=6,FLOOR(${c},1)<=TODAY())`,
    lastWeek: (c) => `AND(TODAY()-ROUNDDOWN(${c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${c},0)<(WEEKDAY(TODAY())+7))`,
    thisWeek: (c) => `AND(TODAY()-ROUNDDOWN(${c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${c},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
    nextWeek: (c) => `AND(ROUNDDOWN(${c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${c},0)-TODAY()<=(14-WEEKDAY(TODAY())))`,
    lastMonth: (c) => `AND(MONTH(${c})=MONTH(EDATE(TODAY(),0-1)),YEAR(${c})=YEAR(EDATE(TODAY(),0-1)))`,
    thisMonth: (c) => `AND(MONTH(${c})=MONTH(TODAY()),YEAR(${c})=YEAR(TODAY()))`,
    nextMonth: (c) => `AND(MONTH(${c})=MONTH(EDATE(TODAY(),0+1)),YEAR(${c})=YEAR(EDATE(TODAY(),0+1)))`,
  };
  // Data w regule to DATE(r,m,d), a nie numer dnia: znaczy to samo w plikach z datami od 1900 i od 1904 i da się ją przeczytać w Excelu.
  const dateFormula = (/** @type {string} */ iso) => `DATE(${iso.split("-").map(Number).join(",")})`;
  const DATE_VALUES = { before: 1, after: 1, dbetween: 2, on: 1 };
  /** Ile wartości ma rodzaj reguły i czy to daty („2026-12-29”). */
  const needs = (/** @type {string} */ kind) => ({ dates: !!DATE_VALUES[kind], count: DATE_VALUES[kind] ?? (kind === "between" ? 2 : /^(?:gt|lt|eq|contains)$/.test(kind) ? 1 : 0) });
  const toLiteral = (/** @type {any} */ v, /** @type {string} */ kind) => (v == null ? "" : DATE_VALUES[kind] ? dateFormula(v) : toFormula(v));
  function fromLiteral(/** @type {string} */ f, /** @type {string} */ kind) {
    if (!DATE_VALUES[kind]) return literal(f);
    const [, y, m, d] = (/^DATE\((\d+),(\d+),(\d+)\)$/.exec(f) || []).map(Number);
    // DATE(2026,13,1) to dla Excela styczeń 2027, a DATE(26,1,1) rok 1926: takiej daty formularz nie pokaże wiernie
    if (!(y >= 1900 && y <= 9999 && d <= 31) || new Date(Date.UTC(y, m - 1, d)).getUTCMonth() !== m - 1) return null;
    return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  }
  // Warunki jako wzór: c to komórka („D2”, a przy całym wierszu „$D2”), a i b to gotowe zapisy wartości.
  // Puste i teksty odpadają (dla Excela pusta jest „przed” każdą datą i „mniejsza” od każdej liczby, a tekst „większy”); godzina nie zmienia dnia.
  /** @typedef {Record<string, (c: string, a: string, b: string) => string>} Forms */
  /** @type {Forms} */
  const DATES = {
    before: (c, a) => `AND(ISNUMBER(${c}),${c}<${a})`,
    after: (c, a) => `AND(ISNUMBER(${c}),${c}>=${a}+1)`,
    dbetween: (c, a, b) => `AND(ISNUMBER(${c}),${c}>=${a},${c}<${b}+1)`,
    on: (c, a) => `AND(ISNUMBER(${c}),INT(${c})=${a})`,
    past: (c) => `AND(ISNUMBER(${c}),${c}<TODAY())`,
  };
  // Cały wiersz: każdy rodzaj reguły jest wzorem („powtórzone” składa dupFormula).
  /** @type {Forms} */
  const ROW_FORMS = {
    ...DATES,
    ...PERIODS,
    gt: (c, a) => `AND(ISNUMBER(${c}),${c}>${a})`,
    lt: (c, a) => `AND(ISNUMBER(${c}),${c}<${a})`,
    between: (c, a, b) => `AND(ISNUMBER(${c}),${c}>=${a},${c}<=${b})`,
    eq_number: (c, a) => `AND(ISNUMBER(${c}),${c}=${a})`,
    eq_boolean: (c, a) => `AND(ISLOGICAL(${c}),${c}=${a})`,
    eq_string: (c, a) => `${c}=${a}`,
    contains: (c, a) => `NOT(ISERROR(SEARCH(${a},${c})))`,
  };
  // „Powtórzone” w całym wierszu liczy tylko wiersze reguły, jak Excel dla samych komórek: nagłówek i reszta kolumny się nie wliczają.
  // open: reguła sięga końca danych, więc liczymy do końca arkusza i wiersze dopisane pod spodem też wchodzą.
  const LAST_ROW = 1048576;
  function dupFormula(/** @type {string} */ c, /** @type {string} */ sqref, /** @type {boolean} */ open) {
    const parts = rowRuns(sqref);
    if (open) parts[parts.length - 1][1] = LAST_ROW;
    const col = c.replace(/\d+/, "");
    return `AND(${c}<>"",${parts.map(([r1, r2]) => `COUNTIF(${col}$${r1}:${col}$${r2},${c})`).join("+")}>1)`;
  }
  // Czyta też starszy zapis z całą kolumną ($B:$B). Koniec bywa dalej niż zakres reguły, a początek zawsze jest jej pierwszym wierszem.
  function isDup(/** @type {string} */ f, /** @type {string} */ ref) {
    const [, col, line] = /** @type {RegExpExecArray} */ (/^\$([A-Z]+)(\d+)$/.exec(ref)); // ref składa describeFormula
    const one = `COUNTIF\\(\\$${col}(?:\\$\\d+)?:\\$${col}(?:\\$\\d+)?,\\$${col}${line}\\)`;
    const m = new RegExp(`^AND\\(\\$${col}${line}<>"",(${one}(?:\\+${one})*)>1\\)$`).exec(f);
    const from = m && /^COUNTIF\(\$[A-Z]+(?:\$(\d+))?:/.exec(m[1]);
    return !!from && (!from[1] || from[1] === line);
  }
  const condition = (/** @type {string} */ kind, /** @type {any[]} */ v, /** @type {string} */ c) => ROW_FORMS[kind === "eq" ? `eq_${typeof v[0]}` : kind](c, toLiteral(v[0], kind), toLiteral(v[1], kind));
  // Czyta wzór szablonami; czy to naprawdę ta reguła, rozstrzyga złożenie jej z powrotem.
  function describeFormula(/** @type {any} */ r) {
    if (!r.ranges?.length) return null;
    const f = String(r.formulas[0] ?? "");
    const cell = anchorOf(sqrefOf(r.ranges)), line = cell.replace(/[A-Z]+/, "");
    const cols = [...f.matchAll(/\$([A-Z]{1,3})(\d+)/g)].filter((m) => m[2] === line).map((m) => `$${m[1]}${line}`);
    for (const ref of [cell, ...new Set(cols)]) {
      // warunek „$D2” na samej kolumnie D koloruje komórki, a nie wiersze
      if (ref !== cell && r.ranges.every((/** @type {any} */ g) => g.s.c === colIndex(ref) && g.e.c === colIndex(ref))) continue;
      if (ref !== cell && isDup(f, ref)) return { kind: "dup", values: [], col: colIndex(ref) };
      for (const [form, make] of Object.entries(ref === cell ? DATES : ROW_FORMS)) {
        const kind = form.replace(/_.*/, "");
        const re = make(ref, "\u0001", "\u0002").replace(/[\\^$.*+?()[\]{}|]/g, "\\$&").replace(/[\u0001\u0002]/g, "([^]+)");
        const m = new RegExp(`^${re}$`).exec(f);
        if (!m) continue;
        /** @type {any[]} */
        const values = m.slice(1).map((x) => fromLiteral(x, kind));
        if (!values.includes(null) && condition(kind, values, ref) === f) return ref === cell ? { kind, values } : { kind, values, col: colIndex(ref) };
      }
    }
    return null;
  }
  /** @param {any} r reguła z parseSheetCF albo o tych samych polach @returns {{ kind: string, values: (number | string | boolean)[], col?: number } | null} col: kolumna z warunkiem, gdy reguła koloruje cały wiersz */
  function describe(r) {
    if (r.x14 || r.pivot || r.link) return null;
    if (r.type === "duplicateValues") return { kind: "dup", values: [] };
    if (r.type === "timePeriod") return PERIODS[r.timePeriod] ? { kind: r.timePeriod, values: [] } : null;
    if (r.type === "expression") return describeFormula(r);
    if (r.type === "cellIs") {
      const kind = CELL_IS[r.operator];
      const values = r.formulas.slice(0, kind === "between" ? 2 : 1).map(literal);
      if (!kind || values.length < (kind === "between" ? 2 : 1) || values.includes(null)) return null;
      return kind === "eq" || values.every((v) => typeof v === "number") ? { kind, values } : null;
    }
    if (r.type === "containsText" && r.text && String(r.formulas[0] || "").replace(/,\$?[A-Z]+\$?\d+\)\)\)$/i, "") === searchFormula(r.text, "").slice(0, -4)) return { kind: "contains", values: [r.text] };
    return null;
  }

  // ── zakresy { s: { r, c }, e: { r, c } } liczone od zera, jak w SheetJS ─────────
  const colName = (/** @type {number} */ c) => { let s = ""; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  const colIndex = (/** @type {string} */ ref) => [...ref.replace(/[^A-Z]/gi, "").toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const cellName = (/** @type {number} */ r, /** @type {number} */ c) => `${colName(c)}${r + 1}`;
  const rangeName = (/** @type {any} */ g) => (g.s.r === g.e.r && g.s.c === g.e.c ? cellName(g.s.r, g.s.c) : `${cellName(g.s.r, g.s.c)}:${cellName(g.e.r, g.e.c)}`);
  const sqrefOf = (/** @type {any[]} */ ranges) => ranges.map(rangeName).join(" ");
  // Formuła reguły liczy się od lewego górnego rogu całego obszaru (parseSheetCF). Bez liczby albo litery (A:A, 1:1) = od pierwszej.
  function anchorOf(/** @type {string} */ sqref) {
    const at = sqref.trim().split(/\s+/).map((ref) => /^\$?([A-Z]*)\$?(\d*)/i.exec(ref));
    return cellName(at.reduce((n, m) => Math.min(n, Number(m?.[2]) || 1), Infinity) - 1, at.reduce((n, m) => Math.min(n, Math.max(0, colIndex(m?.[1] || ""))), Infinity));
  }

  /** Wiersze zakresu jako rosnące kawałki [od, do] (od jedynki), bez powtórek. @returns {[number, number][]} */
  function rowRuns(/** @type {string} */ sqref) {
    /** @type {[number, number][]} */
    const out = [];
    const rows = sqref.trim().split(/\s+/).map((ref) => ref.split(":").map((x) => Number(x.replace(/\D+/g, "")))).map(([a, b = a]) => [Math.min(a, b) || 1, Math.max(a, b) || LAST_ROW]);
    for (const [r1, r2] of rows.sort((a, b) => a[0] - b[0])) {
      const last = out[out.length - 1];
      if (last && r1 <= last[1] + 1) last[1] = Math.max(last[1], r2); else out.push([r1, r2]);
    }
    return out;
  }

  function ruleXml(/** @type {string} */ p, /** @type {any} */ { kind, values, col, dxfId, priority, stop, sqref, open }) {
    const anchor = anchorOf(sqref);
    const head = (/** @type {string} */ type) => `<${p}cfRule type="${type}"${dxfId == null ? "" : ` dxfId="${dxfId}"`} priority="${priority}"${stop ? ' stopIfTrue="1"' : ""}`;
    const f = (/** @type {string} */ text) => `<${p}formula>${escText(text)}</${p}formula>`;
    if (col != null) {
      const c = `$${colName(col)}${anchor.replace(/[A-Z]+/, "")}`;
      return `${head("expression")}>${f(kind === "dup" ? dupFormula(c, sqref, open) : condition(kind, values, c))}</${p}cfRule>`;
    }
    if (kind === "dup") return `${head("duplicateValues")}/>`;
    if (PERIODS[kind]) return `${head("timePeriod")} timePeriod="${kind}">${f(condition(kind, values, anchor))}</${p}cfRule>`;
    if (DATES[kind]) return `${head("expression")}>${f(condition(kind, values, anchor))}</${p}cfRule>`;
    if (kind === "contains") return `${head("containsText")} operator="containsText" text="${escAttr(values[0])}">${f(searchFormula(values[0], anchor))}</${p}cfRule>`;
    const operator = Object.keys(CELL_IS).find((k) => CELL_IS[k] === kind);
    return `${head("cellIs")} operator="${operator}">${values.map((/** @type {any} */ v) => f(toFormula(v))).join("")}</${p}cfRule>`;
  }

  // ── style ────────────────────────────────────────────────────────────────────
  const NO_STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  const BEFORE_DXFS = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles"];
  /** Numer stylu o tych kolorach: identyczny z pliku albo dopisany na końcu. */
  function addDxf(/** @type {string} */ xml, /** @type {{ font: string, fill: string }} */ { font, fill }) {
    const root = parse(xml).find((n) => n.local === "styleSheet");
    if (!root) throw new Error("brak stylów");
    const p = root.prefix;
    const dxf = `<${p}dxf><${p}font><${p}color rgb="${font}"/></${p}font><${p}fill><${p}patternFill><${p}bgColor rgb="${fill}"/></${p}patternFill></${p}fill></${p}dxf>`;
    const list = root.kids.find((n) => n.local === "dxfs");
    if (!list) {
      const prev = root.kids.filter((n) => BEFORE_DXFS.includes(n.local)).pop();
      const at = prev ? prev.end : root.openEnd;
      return { xml: splice(xml, [{ start: at, end: at, text: `<${p}dxfs count="1">${dxf}</${p}dxfs>` }]), id: 0 };
    }
    const items = list.kids.filter((n) => n.local === "dxf");
    const same = items.findIndex((n) => xml.slice(n.start, n.end) === dxf);
    if (same >= 0) return { xml, id: same };
    const open = setAttr(list.tag, "count", items.length + 1);
    return {
      id: items.length,
      xml: list.tag.endsWith("/>")
        ? splice(xml, [{ start: list.start, end: list.end, text: `${open.replace(/\s*\/>$/, ">")}${dxf}</${list.prefix}dxfs>` }])
        : splice(xml, [{ start: list.start, end: list.openEnd, text: open }, { start: list.closeStart, end: list.closeStart, text: dxf }]),
    };
  }
  async function styleId(/** @type {any} */ zip, /** @type {any} */ info, /** @type {{ font: string, fill: string }} */ style) {
    const rel = info.rels.find((/** @type {any} */ r) => /\/styles$/.test(r.type));
    const path = rel ? resolveTarget("xl", rel.target) : "xl/styles.xml";
    let xml = await read(zip, path);
    if (xml == null) { // plik bez stylów (proste eksporty)
      xml = NO_STYLES;
      const ct = await read(zip, "[Content_Types].xml");
      if (!ct.includes(`"/${path}"`)) write(zip, "[Content_Types].xml", ct.replace(/<\/((?:[\w-]+:)?)Types>\s*$/, (/** @type {string} */ m, /** @type {string} */ p) => `<${p}Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${m}`));
      if (!rel) {
        let n = 1;
        while (info.rels.some((/** @type {any} */ r) => r.id === `rId${n}`)) n++;
        write(zip, "xl/_rels/workbook.xml.rels", info.relsXml.replace(/<\/((?:[\w-]+:)?)Relationships>\s*$/, (/** @type {string} */ m, /** @type {string} */ p) => `<${p}Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${m}`));
      }
    }
    const next = addDxf(xml, style);
    if (next.xml !== xml || !zip.file(path)) write(zip, path, next.xml);
    return next.id;
  }

  // ── zmiany w arkuszu ─────────────────────────────────────────────────────────
  // Elementy, po których stoi <conditionalFormatting> (kolejność ze schematu arkusza; zła = Excel „naprawia” plik).
  const BEFORE_CF = ["sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting"];
  function insertBlock(/** @type {any} */ tree, /** @type {string} */ sqref, /** @type {string} */ rule) {
    const prev = tree.kids.filter((/** @type {Node} */ n) => BEFORE_CF.includes(n.local)).pop();
    const at = prev ? prev.end : tree.dataEnd;
    return { start: at, end: at, text: `<${tree.prefix}conditionalFormatting sqref="${sqref}">${rule}</${tree.prefix}conditionalFormatting>` };
  }
  // Usuwa element, a z nim pojemniki, które zostałyby puste (pustych pojemników x14 Excel nie przyjmuje).
  function removeNodes(/** @type {string} */ xml, /** @type {Node[]} */ roots, /** @type {Set<Node>} */ gone) {
    /** @type {{ start: number, end: number, text: string }[]} */
    const edits = [];
    const walk = (/** @type {Node} */ n) => {
      if (gone.has(n)) return true;
      const kids = n.kids.filter((k) => k.local !== "sqref");
      const dead = kids.map(walk);
      return kids.length > 0 && dead.every(Boolean);
    };
    const mark = (/** @type {Node} */ n) => { if (walk(n)) edits.push({ start: n.start, end: n.end, text: "" }); else n.kids.forEach(mark); };
    roots.forEach(mark);
    return edits;
  }

  /**
   * Jedna zmiana reguł arkusza w paczce ZIP. Zwraca nazwę arkusza.
   * add: { ranges, kind, values, style, col?, open? }; edit: { pos, sig, ranges?, kind, values, style?, col?, open? } (bez ranges / style zostają obecne); remove: { pos, sig }
   * col: kolumna z warunkiem (od zera), gdy reguła ma kolorować cały wiersz zakresu, a nie samą komórkę.
   * open: zakres sięga końca danych, więc „powtórzone” ma objąć też wiersze dopisane pod nim.
   * @param {any} zip @param {{ sheet: string, add?: any, edit?: any, remove?: any }} change
   */
  async function apply(zip, { sheet, add, edit, remove }) {
    const info = await workbookInfo(zip);
    const path = info.sheets.find((/** @type {any} */ s) => s.name === sheet)?.path;
    const xml = path && await read(zip, path);
    if (!xml) throw new Error("brak arkusza");
    const tree = sheetTree(xml);
    const p = tree.prefix;
    if (add) {
      const dxfId = await styleId(zip, info, add.style);
      const used = new Set(tree.rules.map((r) => r.priority));
      let free = 1;
      while (used.has(free)) free++;
      const edits = tree.rules.filter((r) => r.priority >= 1 && r.priority < free)
        .map((r) => ({ start: r.node.start, end: r.node.openEnd, text: setAttr(r.node.tag, "priority", r.priority + 1) }));
      const sqref = sqrefOf(add.ranges);
      edits.push(insertBlock(tree, sqref, ruleXml(p, { ...add, dxfId, priority: 1, sqref })));
      write(zip, path, splice(xml, edits));
      if (tree.rules.some((r) => r.pivot)) await renumberPivots(zip, path, free);
      return sheet;
    }
    const ref = edit || remove;
    const rule = tree.rules[ref.pos];
    if (!rule || sigOf(rule) !== ref.sig) throw new Error("cfRuleGone");
    if (rule.pivot) throw new Error("cfRulePivot"); // tabela przestawna wskazuje swoje reguły numerem
    if (remove) {
      const gone = new Set([rule.node]);
      if (!rule.x14 && rule.link && !tree.rules.some((r) => r !== rule && !r.x14 && r.link === rule.link)) tree.rules.forEach((r) => { if (r.x14 && r.link === rule.link) gone.add(r.node); });
      const roots = tree.kids.filter((k) => k === rule.block || k.local === "extLst");
      write(zip, path, splice(xml, removeNodes(xml, roots, gone)));
      return sheet;
    }
    if (rule.x14 || rule.link) throw new Error("cfRuleGone");
    const oldSqref = attr(rule.block.tag, "sqref") || "";
    const sqref = edit.ranges ? sqrefOf(edit.ranges) : oldSqref;
    const text = ruleXml(p, {
      ...edit, priority: rule.priority, stop: isOn(rule.node.tag, "stopIfTrue"),
      dxfId: edit.style ? await styleId(zip, info, edit.style) : attr(rule.node.tag, "dxfId"),
      sqref,
    });
    const only = all(rule.block.kids, "cfRule").length === 1;
    const edits = sqref === oldSqref || only
      ? [{ start: rule.node.start, end: rule.node.end, text }]
      : [{ start: rule.node.start, end: rule.node.end, text: "" }, insertBlock(tree, sqref, text)];
    if (sqref !== oldSqref && only) edits.push({ start: rule.block.start, end: rule.block.openEnd, text: setAttr(rule.block.tag, "sqref", sqref) });
    write(zip, path, splice(xml, edits));
    return sheet;
  }
  async function renumberPivots(/** @type {any} */ zip, /** @type {string} */ sheetPath, /** @type {number} */ free) {
    for (const r of relsOf(await read(zip, relsPathOf(sheetPath)))) {
      const path = r.external || !/\/pivotTable$/.test(r.type) ? null : resolveTarget(dirOf(sheetPath), r.target);
      const xml = path && await read(zip, path);
      if (!xml) continue;
      const edits = all(parse(xml), "conditionalFormat").map((n) => ({ n, v: Number(attr(n.tag, "priority")) })).filter(({ v }) => v >= 1 && v < free)
        .map(({ n, v }) => ({ start: n.start, end: n.openEnd, text: setAttr(n.tag, "priority", v + 1) }));
      if (edits.length) write(zip, path, splice(xml, edits));
    }
  }

  // xml: czytnik XML z pozycjami w tekście, z niego korzystają też wykresy (charts-file.js)
  return { STYLES, PERIODS, needs, apply, describe, sigOf, sqrefOf, rowRuns, xml: { parse, all, attr, splice, textOf }, _sheetTree: sheetTree, _parse: parse };
})();

if (typeof module !== "undefined" && module.exports) module.exports = swbCfRules;
