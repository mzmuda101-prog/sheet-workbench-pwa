// @ts-check
// row-ops.js — wstawianie i usuwanie WIERSZY i KOLUMN w środku arkusza (audyt testerów nr 13,
// plan: output/PLAN-wstawianie-wierszy.md; 2026-12-11).
//
// Działa na SAMYM PLIKU (paczka ZIP w JSZip), tekstowo jak sheet-ops.js — bez DOMParsera, więc
// da się to sprawdzić w Node (scripts/row-ops-test.js). Aplikacja najpierw wpisuje bieżące poprawki
// do pliku w pamięci, woła tę operację i wczytuje wynik od nowa (krok Cofnij „cały plik”).
// Najpierw wszystko liczymy, zapisujemy dopiero na końcu: odmowa = plik nietknięty.
//
// Wyrocznia Excela (Mac, PL, 16.x, 2026-12-11; pliki w /private/tmp/swb-excel-check/rowops,
// porównanie w scripts/row-ops-test.js):
//   • odwołanie do komórki za miejscem wstawienia przesuwa się (też $A$1); zakres obejmujący
//     miejsce wstawienia rośnie (SUM(C2:C12), wstaw 5:6 → C2:C14), zaczynający się w nim — jedzie;
//     całe kolumny (C:C) przy wierszach bez zmian;
//   • usunięcie: odwołanie do usuniętej komórki → #REF! (z arkuszem: Dane!#REF!), zakres się kurczy,
//     usunięty w całości → #REF!; to samo nazwy, obszar wydruku, wykresy, inne arkusze;
//   • nowe wiersze dziedziczą wygląd wiersza POWYŻEJ (styl komórek, wysokość — bez ukrycia), nowe
//     kolumny — kolumny z LEWEJ (styl, szerokość — bez ukrycia); formatowanie warunkowe i listy
//     wyboru rosną także przy wstawieniu tuż POD/za swoim zakresem (dziedziczenie), formuły,
//     autofiltr, nazwy i tabele — nie; formuł do nowych wierszy Excel nie wpisuje;
//   • formatowanie warunkowe/listy: formuła względna liczona jest dla KAŻDEJ komórki osobno, a gdy
//     komórki przestają liczyć „to samo” (np. =G1<>"" dla wiersza powyżej), Excel dzieli regułę
//     na dwie (ins 5:6: „G2:G3 H5:H8” → „G2:G3 H8:H10” + „H7” z =H4<>"");
//   • formuła reguły i listy wyboru stoi względem lewego górnego rogu CAŁEGO obszaru (wszystkich zakresów),
//     także x14, a odwołanie za krawędzią arkusza zawija się (A1048576 w regule od A1 = „wiersz wyżej”);
//     pusty <x14:conditionalFormattings> = Excel nie otwiera pliku (2026-12-27, row-ops-oracle/cf-ranges.js);
//   • reguła na całej kolumnie albo całym wierszu zostaje cała, ale jej komórki przesuwają się jak inne
//     (A:A z =$B1="x", wstaw 5 → dalej A:A z =$B1="x"); 2026-12-28, tamże;
//   • zakres sięgający ostatniego wiersza/kolumny ($B$2:$B$1048576) w formule, regule i liście wyboru po
//     usunięciu dalej tam sięga, przesuwa się tylko początek (usuń 3:4: $B$5:$B$1048576 → $B$3:$B$1048576);
//     pojedyncza komórka B1048576 i scalenia jadą zwyczajnie (2026-12-29);
//   • scalenia rosną/kurczą się, notatki, hiperłącza, ukryte wiersze i wysokości jadą z komórkami;
//   • zablokowane okienka: wstawienie WEWNĄTRZ zablokowanego obszaru go powiększa (kolumna A przy
//     blokadzie B2 → C2), tuż za nim — bez zmian;
//   • tabela: rośnie przy wstawieniu w środek (także w wiersz sumy), kolumna wstawiona w tabelę =
//     „Kolumna1”; usunięcie wiersza sumy wyłącza go; kolumny tabeli usunięte w całości = bez tabeli;
//   • Excel ODMAWIA: rozcięcia formuły tablicowej (wstawienie w środek, usunięcie części) i usunięcia
//     wiersza z nagłówkiem tabeli. Usunięcie WSZYSTKICH wierszy danych tabeli Excel robi dziwnie
//     (zostawia jeden wiersz arkusza i czyści w nim tylko tabelę) — u nas odmowa (decyzja w planie).
// Bez wyroczni (rozsądne odwzorowanie): kolumna wyliczana tabeli wypełnia nowe wiersze (jak Excel
// w oknie), obrazy i wykresy na arkuszu jadą z komórkami, tabele przestawne (miejsce i źródło).

const swbRowOps = (() => {
  const SO = typeof swbSheetOps !== "undefined" ? swbSheetOps : (typeof require === "function" ? require("./sheet-ops.js") : null);
  const { attr, dropAttr, read, write, relsPathOf, dirOf, resolveTarget, relsOf, decodeXml, escText, escAttr, dropCalcChain } = SO.util;
  // setAttr dla całego znacznika („<c …>”) i dla samego ciągu atrybutów („ r="A1" s="2"”)
  function setAttr(s, name, value) {
    const re = new RegExp(`(\\s${name}=")[^"]*(")`);
    if (re.test(s)) return s.replace(re, (m, a, b) => a + value + b);
    return /\/?>\s*$/.test(s) ? s.replace(/\s*(\/?)>\s*$/, (m, sl) => ` ${name}="${value}"${sl}>`) : `${s} ${name}="${value}"`;
  }
  const MAX_R = 1048576;
  const MAX_C = 16384;
  const lower = (s) => String(s).toLocaleLowerCase("pl");

  // ── adresy ───────────────────────────────────────────────────────────────────
  function colNum(s) { let n = 0; for (const ch of String(s).toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function colName(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
  const cellText = (r, c) => `${colName(c)}${r}`;
  // "A1", "A1:B2", "A:B", "5:6" → { r1, c1, r2, c2 } (1-based) albo null
  function parseRange(s) {
    const t = String(s).replace(/\$/g, "").trim();
    let m = t.match(/^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/);
    if (m) {
      const r1 = +m[2], c1 = colNum(m[1]);
      const r2 = m[3] ? +m[4] : r1, c2 = m[3] ? colNum(m[3]) : c1;
      return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    }
    if ((m = t.match(/^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/))) return { r1: 1, r2: MAX_R, c1: colNum(m[1]), c2: colNum(m[2]) };
    if ((m = t.match(/^(\d+):(\d+)$/))) return { r1: +m[1], r2: +m[2], c1: 1, c2: MAX_C };
    return null;
  }
  const fmtRange = (q) => (q.r1 === q.r2 && q.c1 === q.c2 ? cellText(q.r1, q.c1) : `${cellText(q.r1, q.c1)}:${cellText(q.r2, q.c2)}`);
  const parseSqref = (s) => String(s || "").trim().split(/\s+/).filter(Boolean).map(parseRange).filter(Boolean);

  // ── operacja na osi ──────────────────────────────────────────────────────────
  // kind "ins": `count` nowych przed `at`; "del": usunięcie at..at+count-1 (1-based, wiersz albo kolumna)
  function makeOp(axis, kind, at, count) {
    const MAX = axis === "row" ? MAX_R : MAX_C;
    const end = at + count - 1;
    // pojedynczy indeks → nowy albo null (usunięty / wypadł za arkusz)
    const idx = (i) => (kind === "ins" ? (i >= at ? (i + count > MAX ? null : i + count) : i) : (i < at ? i : i > end ? i - count : null));
    // przedział [a, b] → nowy albo null; inherit = rośnie też, gdy kończy się tuż przed `at` (format z góry/lewej)
    const span = (a, b, inherit = false) => {
      if (a === 1 && b === MAX) return [a, b]; // całe kolumny/wiersze zostają całe
      if (kind === "ins") {
        if (a >= at) return a + count > MAX ? null : [a + count, Math.min(MAX, b + count)];
        if (b >= at || (inherit && b === at - 1)) return [a, Math.min(MAX, b + count)];
        return [a, b];
      }
      const na = a < at ? a : a > end ? a - count : at;
      const nb = b < at ? b : b > end ? b - count : at - 1;
      return na > nb ? null : [na, nb];
    };
    return { axis, kind, at, count, end, MAX, idx, span, row: axis === "row" };
  }
  function mapRect(q, op, inherit = false) {
    if (op.row) { const s = op.span(q.r1, q.r2, inherit); return s ? { ...q, r1: s[0], r2: s[1] } : null; }
    const s = op.span(q.c1, q.c2, inherit);
    return s ? { ...q, c1: s[0], c2: s[1] } : null;
  }
  function mapCell(r, c, op) {
    if (op.row) { const n = op.idx(r); return n == null ? null : { r: n, c }; }
    const n = op.idx(c);
    return n == null ? null : { r, c: n };
  }

  // ── odwołania w tekście formuły ──────────────────────────────────────────────
  // mapRefs(text, fn): fn(ref) → null (bez zmian) albo tekst nowego CIAŁA odwołania (prefiks arkusza
  // zostaje — jak Excel: Dane!#REF!). Tekst w cudzysłowie, odwołania strukturalne Tabela[...], błędy
  // #...! i nazwy (także funkcje typu LOG10) nie są odwołaniami.
  const IDC = /[\p{L}\p{N}_.\\?]/u;
  const ID_START = /[\p{L}_\\]/u;
  const CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/;
  const COLS_RE = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/;
  const ROWS_RE = /^(\$?)(\d+):(\$?)(\d+)/;
  const okCol = (c) => c >= 1 && c <= MAX_C;
  const okRow = (r) => r >= 1 && r <= MAX_R;
  function parseBody(s, i) {
    const rest = s.slice(i);
    let m = rest.match(CELL_RE);
    if (m) {
      const c1 = colNum(m[2]), r1 = +m[4];
      if (okCol(c1) && okRow(r1)) {
        if (m[5] != null) {
          const c2 = colNum(m[6]), r2 = +m[8];
          if (okCol(c2) && okRow(r2)) return { kind: "area", len: m[0].length, r1, c1, r2, c2, ar1: !!m[3], ac1: !!m[1], ar2: !!m[7], ac2: !!m[5] };
        }
        const len = m[1].length + m[2].length + m[3].length + m[4].length;
        return { kind: "cell", len, r1, c1, r2: r1, c2: c1, ar1: !!m[3], ac1: !!m[1], ar2: !!m[3], ac2: !!m[1] };
      }
    }
    if ((m = rest.match(COLS_RE))) {
      const c1 = colNum(m[2]), c2 = colNum(m[4]);
      if (okCol(c1) && okCol(c2)) return { kind: "cols", len: m[0].length, r1: 1, r2: MAX_R, c1, c2, ac1: !!m[1], ac2: !!m[3], ar1: true, ar2: true };
    }
    if ((m = rest.match(ROWS_RE))) {
      const r1 = +m[2], r2 = +m[4];
      if (okRow(r1) && okRow(r2)) return { kind: "rows", len: m[0].length, r1, r2, c1: 1, c2: MAX_C, ar1: !!m[1], ar2: !!m[3], ac1: true, ac2: true };
    }
    return null;
  }
  function fmtRef(q) {
    const cell = (r, c, ar, ac) => `${ac ? "$" : ""}${colName(c)}${ar ? "$" : ""}${r}`;
    if (q.kind === "cell") return cell(q.r1, q.c1, q.ar1, q.ac1);
    if (q.kind === "cols") return `${q.ac1 ? "$" : ""}${colName(q.c1)}:${q.ac2 ? "$" : ""}${colName(q.c2)}`;
    if (q.kind === "rows") return `${q.ar1 ? "$" : ""}${q.r1}:${q.ar2 ? "$" : ""}${q.r2}`;
    return `${cell(q.r1, q.c1, q.ar1, q.ac1)}:${cell(q.r2, q.c2, q.ar2, q.ac2)}`;
  }
  function closeBracket(s, i) { // indeks pasującego „]” (zagnieżdżenia, ' = znak dosłowny w nazwie kolumny)
    let depth = 0;
    for (let j = i; j < s.length; j++) {
      if (s[j] === "'") { j++; continue; }
      if (s[j] === "[") depth++;
      else if (s[j] === "]" && --depth === 0) return j;
    }
    return s.length - 1;
  }
  function mapRefs(text, fn) {
    const s = String(text);
    let out = "";
    let i = 0;
    let external = false; // [1]Arkusz!A1 — odwołanie do innego pliku
    while (i < s.length) {
      const ch = s[i];
      const prev = i ? s[i - 1] : "";
      if (ch === '"') {
        let j = i + 1;
        while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } break; } j++; }
        out += s.slice(i, j + 1); i = j + 1; continue;
      }
      if (ch === "[") {
        const j = closeBracket(s, i);
        // grupa na początku słowa, po której idzie nazwa arkusza z „!” = numer innego pliku
        if (!IDC.test(prev) && /^[^!'"()\s,;+\-*/&=<>^]*!/.test(s.slice(j + 1))) external = true;
        out += s.slice(i, j + 1); i = j + 1; continue;
      }
      if (ch === "#") {
        const m = s.slice(i).match(/^#[A-Za-z0-9/]+[!?]?/);
        const t = m ? m[0] : ch;
        out += t; i += t.length; continue;
      }
      // prefiks arkusza: 'Moje dane'!  albo  Dane!
      /** @type {string | null} */
      let sheet = null;
      let plen = 0;
      let threeD = false;
      if (ch === "'") {
        let j = i + 1;
        let name = "";
        while (j < s.length) { if (s[j] === "'") { if (s[j + 1] === "'") { name += "'"; j += 2; continue; } break; } name += s[j++]; }
        if (s[j] === "'" && s[j + 1] === "!") {
          sheet = name; plen = j + 2 - i;
          if (name.startsWith("[")) external = true;
          if (/:/.test(name.replace(/^\[[^\]]*\]/, ""))) threeD = true;
        }
      } else if (ID_START.test(ch) && !IDC.test(prev) && prev !== "$") {
        let j = i;
        while (j < s.length && IDC.test(s[j])) j++;
        if (s[j] === "!") {
          sheet = s.slice(i, j); plen = j + 1 - i;
          if (prev === ":" && i >= 2 && IDC.test(s[i - 2])) threeD = true; // Arkusz1:Arkusz3!A1
        }
      }
      const bodyAt = i + plen;
      const before = plen ? "" : prev;
      if (plen || (!IDC.test(before) && before !== "$" && before !== "]" && before !== "'")) {
        const ref = parseBody(s, bodyAt);
        const after = ref ? s[bodyAt + ref.len] || "" : "";
        if (ref && !IDC.test(after) && after !== "(" && after !== "[" && after !== "!" && after !== "$") {
          const raw = s.slice(bodyAt, bodyAt + ref.len);
          const rep = fn({ ...ref, sheet, external, threeD, raw });
          out += s.slice(i, bodyAt) + (rep == null ? raw : rep);
          i = bodyAt + ref.len;
          external = false;
          continue;
        }
      }
      if (plen) { out += s.slice(i, bodyAt); i = bodyAt; external = false; continue; }
      if (ID_START.test(ch) || /\d/.test(ch)) { // nazwa / funkcja / liczba — w całości
        let j = i;
        while (j < s.length && (IDC.test(s[j]) || (/\d/.test(ch) && /[eE]/.test(s[j - 1] || "") && /[+-]/.test(s[j])))) j++;
        out += s.slice(i, j); i = j; continue;
      }
      out += ch; i++;
    }
    return out;
  }

  const wrap = (v, max) => ((v - 1) % max + max) % max + 1;
  // Przesunięcie odwołań względnych (formuły wspólne, reguły formatowania): $ zostaje w miejscu.
  // wrapped: reguły zawijają odwołania za krawędzią arkusza, zwykłe formuły dają #REF!
  function shiftRel(text, dr, dc, wrapped = false) {
    if (!dr && !dc) return String(text);
    return mapRefs(text, (q) => {
      const n = { ...q };
      if (q.kind !== "cols") { if (!q.ar1) n.r1 += dr; if (!q.ar2) n.r2 += dr; }
      if (q.kind !== "rows") { if (!q.ac1) n.c1 += dc; if (!q.ac2) n.c2 += dc; }
      if (q.kind === "cell") { n.r2 = n.r1; n.c2 = n.c1; }
      if (wrapped) { n.r1 = wrap(n.r1, MAX_R); n.r2 = wrap(n.r2, MAX_R); n.c1 = wrap(n.c1, MAX_C); n.c2 = wrap(n.c2, MAX_C); }
      if ((q.kind !== "cols" && (!okRow(n.r1) || !okRow(n.r2))) || (q.kind !== "rows" && (!okCol(n.c1) || !okCol(n.c2)))) return "#REF!";
      return (n.r1 === q.r1 && n.r2 === q.r2 && n.c1 === q.c1 && n.c2 === q.c2) ? null : fmtRef(n);
    });
  }
  // Postać „względna” formuły w komórce (r, c): ta sama dla komórek liczących „to samo”.
  function relSig(text, r, c) {
    return mapRefs(text, (q) => {
      const R = (v, a) => (a ? `$${v}` : `[${wrap(v - r, MAX_R)}]`);
      const C = (v, a) => (a ? `$${v}` : `[${wrap(v - c, MAX_C)}]`);
      const sh = q.sheet == null ? "" : `${lower(q.sheet)}!`;
      return `${sh}{${q.kind}:R${R(q.r1, q.ar1)}C${C(q.c1, q.ac1)}:R${R(q.r2, q.ar2)}C${C(q.c2, q.ac2)}}`;
    });
  }

  // Początek i koniec odwołania na osi operacji: [[pozycja, czy z $], …]
  const axisEnds = (q, op) => (op.row ? [[q.r1, q.ar1], [q.r2, q.ar2]] : [[q.c1, q.ac1], [q.c2, q.ac2]]);
  // Czy odwołanie wskazuje arkusz operacji (bez prefiksu = arkusz, w którym stoi formuła).
  function hitsTarget(q, own, ctx) {
    if (q.external || q.threeD) return false;
    const sh = q.sheet == null ? own : q.sheet;
    return sh != null && lower(sh) === ctx.sheetLower;
  }
  // Tabela usunięta razem ze wszystkimi kolumnami: Tabela1[Ile] / Tabela1 → #REF! (wyrocznia: del-cKM).
  function killTables(text, dead) {
    const s = String(text);
    let out = "";
    let i = 0;
    while (i < s.length) {
      const ch = s[i];
      if (ch === '"') {
        let j = i + 1;
        while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } break; } j++; }
        out += s.slice(i, j + 1); i = j + 1; continue;
      }
      if (ch === "[") { const j = closeBracket(s, i); out += s.slice(i, j + 1); i = j + 1; continue; }
      if (ID_START.test(ch) && !IDC.test(i ? s[i - 1] : "")) {
        let j = i;
        while (j < s.length && IDC.test(s[j])) j++;
        if (dead.has(lower(s.slice(i, j))) && s[j] !== "(" && s[j] !== "!") {
          out += "#REF!";
          i = s[j] === "[" ? closeBracket(s, j) + 1 : j;
          continue;
        }
        out += s.slice(i, j); i = j; continue;
      }
      out += ch; i++;
    }
    return out;
  }
  // Formuła po operacji (zasady z wyroczni Excela u góry pliku).
  // cell: { from, to } — reguła: stare i nowe miejsce komórki na osi operacji.
  /** @param {string} text @param {any} own @param {any} ctx @param {{ from: number, to: number } | null} [cell] */
  function rewrite(text, own, ctx, cell = null) {
    const out = rewriteRefs(text, own, ctx, cell);
    return ctx.deadTables && ctx.deadTables.size ? killTables(out, ctx.deadTables) : out;
  }
  // Odległość odwołania od komórki reguły; ponad pół arkusza = zawinięte (A1 → A1048576 to „wiersz wyżej”).
  const ruleDist = (d, max) => (d > max / 2 ? d - max : d < -max / 2 ? d + max : d);
  /** @param {string} text @param {any} own @param {any} ctx @param {{ from: number, to: number } | null} [cell] */
  function rewriteRefs(text, own, ctx, cell = null) {
    const op = ctx.op;
    return mapRefs(text, (q) => {
      if (!hitsTarget(q, own, ctx)) return null;
      if (op.row ? q.kind === "cols" : q.kind === "rows") return null;
      const n = { ...q };
      const ends = axisEnds(q, op);
      if (cell) {
        // Za krawędzią arkusza jest pusto, więc takie odwołanie trzyma odległość (Excel psuje tu całą regułę: #REF!).
        // Gdy na końcu arkusza są dane (ctx.farData), to zwykłe odwołanie do prawdziwej komórki.
        const above = (/** @type {any[]} */ [v, abs]) => !abs && !ctx.farData && v - cell.from > op.MAX / 2;
        const below = (/** @type {any[]} */ [v, abs]) => !abs && op.kind === "ins" && op.idx(v) == null && (q.kind === "cell" || !ctx.farData); // spycha je za ostatni wiersz
        if (ends.some((e) => above(e) || below(e))) {
          const [a, b] = ends.map((e, i) => {
            const [v] = e, to = cell.to + ruleDist(v - cell.from, op.MAX);
            if (above(e)) return to < 1 || (op.kind === "ins" && to >= op.at && to <= op.end) ? wrap(to, op.MAX) : v;
            // drugi koniec zakresu jest zwykły: jedzie z komórką, a usunięty cofa się do najbliższej, która została
            return below(e) ? wrap(to, op.MAX) : op.idx(v) ?? (op.kind === "ins" ? op.MAX : wrap(i ? op.at - 1 : op.at, op.MAX));
          });
          if (op.row) { n.r1 = a; n.r2 = b; } else { n.c1 = a; n.c2 = b; }
          return fmtRef(n);
        }
      }
      if (q.kind === "cell") {
        const v = op.idx(op.row ? q.r1 : q.c1);
        if (v == null) return "#REF!";
        if (op.row) n.r1 = n.r2 = v; else n.c1 = n.c2 = v;
      } else {
        const [[a], [b]] = ends;
        const hi = Math.max(a, b), sp = op.span(Math.min(a, b), hi);
        if (!sp) return "#REF!";
        if (hi === op.MAX) sp[1] = hi; // zakres do końca arkusza dalej tam sięga
        if (a > b) sp.reverse(); // reguła może mieć zakres zapisany od końca (A5:A$2)
        if (op.row) { n.r1 = sp[0]; n.r2 = sp[1]; } else { n.c1 = sp[0]; n.c2 = sp[1]; }
      }
      return (n.r1 === q.r1 && n.r2 === q.r2 && n.c1 === q.c1 && n.c2 === q.c2) ? null : fmtRef(n);
    });
  }
  // Szybkie odsianie części, które na pewno nie wskazują arkusza operacji (bez jego nazwy w tekście).
  function mentions(xml, ctx) {
    const l = lower(xml);
    return l.includes(ctx.nameXmlLower) || l.includes(ctx.nameQuotedLower) || [...(ctx.deadTables || [])].some((t) => l.includes(t));
  }

  // ── reguły z zakresem i formułą względną (formatowanie warunkowe, listy wyboru) ──────────────
  // Formuły są względne do lewego górnego rogu CAŁEGO obszaru (jak czytnik i Excel). Każda komórka liczy swoją
  // wersję; dzielimy zakresy w miejscach, gdzie zmienia się los komórki albo odwołania, i grupujemy kawałki
  // o tej samej postaci względnej (Excel robi tak samo — patrz wyrocznia u góry).
  // Zwraca [{ rects, formulas }] — pusta tablica = wszystko usunięte.
  const corner = (rects) => ({ r: Math.min(...rects.map((q) => q.r1)), c: Math.min(...rects.map((q) => q.c1)) });
  function transformBlock(rects, formulas, own, ctx, inherit) {
    const op = ctx.op;
    if (!rects.length) return [];
    const moves = lower(own) === ctx.sheetLower;
    const from = corner(rects);
    const cuts = new Set();
    if (moves) { cuts.add(op.at); if (op.kind === "del") cuts.add(op.end + 1); }
    for (const f of formulas) {
      mapRefs(f, (q) => {
        if (!hitsTarget(q, own, ctx) || (op.row ? q.kind === "cols" : q.kind === "rows")) return null;
        for (const [v, abs] of axisEnds(q, op)) {
          if (abs) continue;
          const d = v - (op.row ? from.r : from.c);
          // skąd odwołanie: mija miejsce operacji, zawija się za krawędź, wypada za ostatni wiersz (także już zawinięte: ±MAX)
          for (const e of [d - op.MAX, d, d + op.MAX]) cuts.add(op.at - e).add(op.end + 1 - e).add(1 - e).add(op.MAX + 1 - op.count - e);
        }
        return null;
      });
    }
    const groups = new Map();
    rects.forEach((q, src) => {
      const lo = op.row ? q.r1 : q.c1, hi = op.row ? q.r2 : q.c2;
      const mine = [];
      const pts = [...cuts].filter((p) => p > lo && p <= hi).sort((x, y) => x - y);
      let s = lo;
      for (const p of [...pts, hi + 1]) {
        const e = p - 1;
        const segLo = s;
        s = p;
        let nlo = segLo, nhi = e;
        if (moves) {
          if (op.kind === "ins") {
            if (segLo >= op.at) { if (segLo + op.count > op.MAX) continue; nlo = segLo + op.count; nhi = Math.min(op.MAX, e + op.count); }
            if (inherit && e === op.at - 1) nhi = Math.min(op.MAX, e + op.count);
          } else {
            if (segLo >= op.at && segLo <= op.end) continue; // usunięty kawałek
            if (segLo > op.end) { nlo = segLo - op.count; nhi = e - op.count; }
          }
        }
        const oldR = op.row ? segLo : q.r1, oldC = op.row ? q.c1 : segLo;
        const at = { r: op.row ? nlo : q.r1, c: op.row ? q.c1 : nlo };
        const fs = formulas.map((f) => rewrite(shiftRel(f, oldR - from.r, oldC - from.c, true), own, ctx, { from: segLo, to: nlo }));
        const sig = fs.map((f) => relSig(f, at.r, at.c)).join("\u0001");
        mine.push({ nlo, nhi, sig, at, formulas: fs });
      }
      // cała kolumna (A1:A1048576) zostaje cała: nowe wiersze na początku i na końcu należą do skrajnych kawałków
      // zakres tylko do końca arkusza (B2:B1048576) dalej tam sięga, a jego początek jedzie z komórkami
      if (moves && lo < hi && hi === op.MAX && mine.length) { if (lo === 1) mine[0].nlo = 1; mine[mine.length - 1].nhi = op.MAX; }
      for (const { nlo, nhi, sig, at, formulas: fs } of mine) {
        if (!groups.has(sig)) groups.set(sig, { rects: [], formulas: fs, at });
        groups.get(sig).rects.push(op.row ? { r1: nlo, r2: nhi, c1: q.c1, c2: q.c2, src } : { r1: q.r1, r2: q.r2, c1: nlo, c2: nhi, src });
      }
    });
    return [...groups.values()].map((g) => {
      const out = []; // sąsiednie kawałki tego samego zakresu z powrotem w jeden
      for (const q of g.rects) {
        const p = out[out.length - 1];
        if (p && p.src === q.src && op.row && p.r2 + 1 === q.r1) p.r2 = q.r2;
        else if (p && p.src === q.src && !op.row && p.c2 + 1 === q.c1) p.c2 = q.c2;
        else out.push({ ...q });
      }
      const to = corner(out);
      return {
        rects: out,
        formulas: g.formulas.map((f, i) => {
          const text = shiftRel(f, to.r - g.at.r, to.c - g.at.c, true);
          return relSig(text, to.r, to.c) === relSig(formulas[i], to.r, to.c) ? formulas[i] : text; // to samo = zapis z pliku
        }),
      };
    });
  }
  const sqrefText = (rects) => rects.map(fmtRange).join(" ");

  // Element z formułami (<formula>, <formula1>, <xm:f>…) i zakresem → [{ xml, sqref }]: 0..n części.
  // formulaRe: elementy z formułą (grupa 1 otwarcie, 2 treść, 3 zamknięcie). Bez zmian = tekst z pliku co do znaku.
  function transformRule(xml, sqref, formulaRe, own, ctx, inherit) {
    const rects = parseSqref(sqref);
    const formulas = [...xml.matchAll(formulaRe)].map((m) => decodeXml(m[2]));
    return transformBlock(rects, formulas, own, ctx, inherit).map((g) => {
      let k = 0;
      const same = sqrefText(g.rects) === sqrefText(rects);
      return {
        sqref: same ? sqref : sqrefText(g.rects),
        xml: xml.replace(formulaRe, (m, open, body, close) => { const i = k++; return g.formulas[i] === formulas[i] ? m : `${open}${escText(g.formulas[i])}${close}`; }),
      };
    });
  }
  // Jeden blok formatowania warunkowego (zwykły albo x14). Każda reguła osobno: gdy formuła dzieli swoją regułę,
  // skala kolorów z tego samego bloku zostaje cała (podzielona liczyłaby progi osobno dla każdej części).
  function transformCF(el, sqref, setSqref, ruleRe, formulaRe, own, ctx, inherit) {
    const blocks = new Map();
    const rules = [...el.matchAll(ruleRe)];
    if (!rules.length) return el;
    for (const [rule] of rules) {
      // paski, ikony i skale (progi <x14:cfvo>) nie dzielą się: ich odwołania nie zależą od komórki
      transformRule(rule, sqref, /<x14:cfvo\b/.test(rule) ? /(?!)/g : formulaRe, own, ctx, inherit).forEach((part, i) => {
        // część podzielonej reguły dostaje kolejność tuż za nią (numery nadaje rewriteRules), a rozszerzenie zostaje w pierwszej
        const xml = i ? part.xml.replace(/(\spriority="\d+)(")/, `$1+${i}$2`).replace(/<extLst>[\s\S]*?<\/extLst>/, "") : part.xml;
        blocks.set(part.sqref, (blocks.get(part.sqref) || "") + xml);
      });
    }
    if (blocks.size === 1 && blocks.get(sqref) === rules.map(([rule]) => rule).join("")) return el; // co do znaku, z odstępami między regułami
    const head = el.slice(0, rules[0].index), end = rules[rules.length - 1], foot = el.slice(end.index + end[0].length);
    return [...blocks].map(([sq, body]) => {
      const out = head + body + foot;
      return sq === sqref ? out : setSqref(out, sq);
    }).join("");
  }

  // ── komórki arkusza ──────────────────────────────────────────────────────────
  function parseRows(inner) {
    const rows = [];
    let lastR = 0;
    for (const m of inner.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const ra = attr(m[1], "r");
      const r = ra ? +ra : lastR + 1;
      lastR = r;
      const cells = [];
      let lastC = 0;
      if (m[2]) {
        for (const cm of m[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
          const ref = attr(cm[1], "r");
          const c = ref ? colNum(ref.replace(/\d+$/, "").replace(/\$/g, "")) : lastC + 1;
          lastC = c;
          cells.push({ c, a: cm[1], inner: cm[2] ?? null, r });
        }
      }
      rows.push({ r, a: m[1], cells });
    }
    return rows;
  }
  const F_RE = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/;
  function cellFormula(cell) {
    if (!cell.inner) return null;
    const m = cell.inner.match(F_RE);
    if (!m) return null;
    return { a: m[1], text: m[2] != null ? decodeXml(m[2]) : "", t: attr(m[1], "t"), si: attr(m[1], "si"), ref: attr(m[1], "ref") };
  }
  // Wynik <v> zostaje: po wczytaniu aplikacja liczy wszystko od nowa (fullCalcOnLoad), a formuła, której nie
  // umie policzyć, zachowuje ostatni wynik z Excela zamiast pustego miejsca.
  function setCellFormula(cell, fAttrs, text) {
    const f = text == null || text === "" ? `<f${fAttrs}/>` : `<f${fAttrs}>${escText(text)}</f>`;
    cell.inner = cell.inner.replace(F_RE, () => f); // funkcja: „$1” w formule ($C$12) to nie grupa
  }

  // Formuły komórek arkusza `own` (cel albo inny): zwykłe, tablicowe i wspólne. posOf(r, c) → nowe
  // miejsce albo null (komórka usunięta); dla innych arkuszy — bez ruchu.
  function rewriteCells(rows, own, ctx, posOf) {
    const groups = new Map();
    const refErr = []; // zakresy formuł tablicowych, które dostały #REF! (stare miejsca)
    for (const row of rows) {
      for (const cell of row.cells) {
        const f = cellFormula(cell);
        if (!f) continue;
        if (f.t === "shared" && f.si != null) {
          if (!groups.has(f.si)) groups.set(f.si, { master: null, members: [] });
          const g = groups.get(f.si);
          g.members.push({ cell, f });
          if (f.text && f.ref != null && !g.master) g.master = { cell, f };
          continue;
        }
        const next = rewrite(f.text, own, ctx);
        let fa = f.a;
        if (f.t === "array" || f.t === "dataTable") {
          const q = f.ref && parseRange(f.ref);
          if (q && posOf) {
            const a = posOf(q.r1, q.c1), b = posOf(q.r2, q.c2);
            if (a && b) fa = setAttr(fa, "ref", fmtRange({ r1: a.r, c1: a.c, r2: b.r, c2: b.c }));
          }
        }
        if (next !== f.text || fa !== f.a) setCellFormula(cell, fa, next);
        // shortcut: wynik tablicy z nowym #REF! = #REF! (bez IFERROR wokół); Excel i tak przelicza przy otwarciu
        if (f.t === "array" && f.ref && next.includes("#REF!") && !f.text.includes("#REF!")) refErr.push(parseRange(f.ref));
      }
    }
    for (const q of refErr.filter(Boolean)) {
      for (const row of rows) {
        if (row.r < q.r1 || row.r > q.r2) continue;
        for (const cell of row.cells) {
          if (cell.c < q.c1 || cell.c > q.c2) continue;
          const v = "<v>#REF!</v>";
          cell.inner = cell.inner ? (/<v>[\s\S]*?<\/v>|<v\/>/.test(cell.inner) ? cell.inner.replace(/<v>[\s\S]*?<\/v>|<v\/>/, () => v) : cell.inner + v) : v;
          cell.a = setAttr(dropAttr(cell.a, "t"), "t", "e");
        }
      }
    }
    for (const g of groups.values()) {
      if (!g.master) continue; // uszkodzona grupa — zostawiamy
      const m0 = g.master.cell;
      const surv = [];
      for (const m of g.members) {
        const text = shiftRel(g.master.f.text, m.cell.r - m0.r, m.cell.c - m0.c);
        const np = posOf ? posOf(m.cell.r, m.cell.c) : { r: m.cell.r, c: m.cell.c };
        if (!np) continue;
        surv.push({ ...m, text, nt: rewrite(text, own, ctx), np });
      }
      if (!surv.length) continue;
      const changed = surv.some((m) => m.nt !== m.text) || surv.some((m) => m.np.r !== m.cell.r || m.np.c !== m.cell.c);
      if (!changed) continue;
      surv.sort((a, b) => a.np.r - b.np.r || a.np.c - b.np.c);
      const head = surv[0];
      const same = surv.every((m) => shiftRel(head.nt, m.np.r - head.np.r, m.np.c - head.np.c) === m.nt);
      if (same) {
        const box = { r1: Infinity, c1: Infinity, r2: 0, c2: 0 };
        for (const m of surv) { box.r1 = Math.min(box.r1, m.np.r); box.c1 = Math.min(box.c1, m.np.c); box.r2 = Math.max(box.r2, m.np.r); box.c2 = Math.max(box.c2, m.np.c); }
        for (const m of surv) {
          const fa = m === head ? setAttr(setAttr(m.f.a, "ref", fmtRange(box)), "si", m.f.si) : dropAttr(m.f.a, "ref");
          setCellFormula(m.cell, fa, m === head ? m.nt : "");
        }
      } else {
        // odwołania przestały się przesuwać razem — każda komórka dostaje własną formułę
        for (const m of surv) setCellFormula(m.cell, dropAttr(dropAttr(dropAttr(m.f.a, "t"), "si"), "ref"), m.nt);
      }
    }
  }

  function rowXml(row) {
    const cells = row.cells.map((c) => (c.inner == null || c.inner === "" ? `<c${c.a}/>` : `<c${c.a}>${c.inner}</c>`)).join("");
    return cells ? `<row${row.a}>${cells}</row>` : `<row${row.a}/>`;
  }

  // ── arkusz operacji: przeniesienie komórek, dziedziczenie wyglądu, elementy z zakresami ──────
  function refuse(reason, detail) { const e = /** @type {any} */ (new Error(reason)); e.rowOpsReason = reason; e.detail = detail; return e; }

  function moveCells(rows, ctx, extras) {
    const op = ctx.op;
    if (op.row) {
      const src = op.kind === "ins" ? rows.find((r) => r.r === op.at - 1) : null;
      const nextRow = op.kind === "ins" ? rows.find((r) => r.r === op.at) : null;
      const out = [];
      for (const row of rows) {
        const nr = op.idx(row.r);
        if (nr == null) continue;
        row.r = nr;
        row.a = setAttr(row.a, "r", String(nr));
        for (const c of row.cells) { c.r = nr; c.a = setAttr(c.a, "r", cellText(nr, c.c)); }
        out.push(row);
      }
      if (op.kind === "ins") {
        // nowe wiersze: wygląd wiersza powyżej (styl komórek, wysokość, styl wiersza) — bez ukrycia
        let ra = "";
        if (src) {
          ra = src.a.replace(/\s(?:r|spans|hidden|collapsed|x14ac:dyDescent)="[^"]*"/g, "");
          if (attr(ra, "outlineLevel") != null && attr(ra, "outlineLevel") !== attr(nextRow ? nextRow.a : "", "outlineLevel")) ra = dropAttr(ra, "outlineLevel");
        }
        const styled = src ? src.cells.filter((c) => { const s = attr(c.a, "s"); return s != null && s !== "0"; }) : [];
        for (let n = op.at; n < op.at + op.count; n++) {
          const row = { r: n, a: ` r="${n}"${ra}`, cells: styled.map((c) => ({ c: c.c, r: n, a: ` r="${cellText(n, c.c)}" s="${attr(c.a, "s")}"`, inner: null })) };
          if (row.cells.length || ra.trim()) out.push(row);
        }
      }
      out.sort((a, b) => a.r - b.r);
      rows.length = 0;
      rows.push(...out);
    } else {
      for (const row of rows) {
        const src = op.kind === "ins" ? row.cells.find((c) => c.c === op.at - 1) : null;
        const cells = [];
        for (const c of row.cells) {
          const nc = op.idx(c.c);
          if (nc == null) continue;
          c.c = nc;
          c.a = setAttr(c.a, "r", cellText(row.r, nc));
          cells.push(c);
        }
        const s = src ? attr(src.a, "s") : null;
        if (s != null && s !== "0") for (let n = op.at; n < op.at + op.count; n++) cells.push({ c: n, r: row.r, a: ` r="${cellText(row.r, n)}" s="${s}"`, inner: null });
        cells.sort((a, b) => a.c - b.c);
        row.cells = cells;
        row.a = dropAttr(row.a, "spans"); // stary zakres kolumn wiersza — opcjonalny, Excel przeliczy
      }
    }
    // nowe komórki: kolumna wyliczana tabeli, nagłówek nowej kolumny tabeli
    const cellAt = (r, c) => {
      let row = rows.find((x) => x.r === r);
      if (!row) { row = { r, a: ` r="${r}"`, cells: [] }; rows.push(row); rows.sort((a, b) => a.r - b.r); }
      let cell = row.cells.find((x) => x.c === c);
      if (!cell) { cell = { c, r, a: ` r="${cellText(r, c)}"`, inner: null }; row.cells.push(cell); row.cells.sort((a, b) => a.c - b.c); }
      return cell;
    };
    for (const f of extras.fills) { const cell = cellAt(f.r, f.c); cell.inner = `<f>${escText(f.f)}</f>`; cell.a = dropAttr(cell.a, "t"); }
    for (const h of extras.headers) { const cell = cellAt(h.r, h.c); cell.a = setAttr(dropAttr(cell.a, "t"), "t", "inlineStr"); cell.inner = `<is><t>${escText(h.text)}</t></is>`; }
  }

  // Kolumny (<cols>) przy wstawianiu/usuwaniu kolumn: nowa kolumna = szerokość z lewej, bez ukrycia.
  function rewriteCols(xml, op) {
    return xml.replace(/<cols>([\s\S]*?)<\/cols>/, (m, body) => {
      const per = new Map();
      for (const cm of body.matchAll(/<col\b([^>]*?)\/>/g)) {
        const a = cm[1];
        const lo = +(attr(a, "min") || 0), hi = +(attr(a, "max") || 0);
        const rest = dropAttr(dropAttr(a, "min"), "max");
        for (let c = lo; c <= hi && c <= MAX_C; c++) per.set(c, rest);
      }
      const next = new Map();
      for (const [c, a] of per) { const n = op.idx(c); if (n != null) next.set(n, a); }
      if (op.kind === "ins" && per.has(op.at - 1)) {
        const a = per.get(op.at - 1).replace(/\s(?:hidden|collapsed)="[^"]*"/g, "");
        for (let n = op.at; n < op.at + op.count; n++) next.set(n, a);
      }
      const keys = [...next.keys()].sort((a, b) => a - b);
      let out = "";
      for (let i = 0; i < keys.length;) {
        let j = i;
        while (j + 1 < keys.length && keys[j + 1] === keys[j] + 1 && next.get(keys[j + 1]) === next.get(keys[i])) j++;
        out += `<col min="${keys[i]}" max="${keys[j]}"${next.get(keys[i])}/>`;
        i = j + 1;
      }
      return out ? `<cols>${out}</cols>` : "";
    });
  }

  // Autofiltr (arkusza albo tabeli): zakres, numery kolumn filtrów, sortowanie.
  function rewriteAutoFilter(xml, op) {
    return xml.replace(/<autoFilter\b([^>]*?)(\/>|>([\s\S]*?)<\/autoFilter>)/, (m, a, tail, body) => {
      const q = parseRange(attr(a, "ref") || "");
      if (!q) return m;
      const nq = mapRect(q, op);
      if (!nq) return "";
      let na = setAttr(a, "ref", fmtRange(nq));
      if (body == null) return `<autoFilter${na}/>`;
      let nb = body;
      if (!op.row) {
        nb = nb.replace(/<filterColumn\b([^>]*?)(\/>|>[\s\S]*?<\/filterColumn>)/g, (fm, fa, rest) => {
          const col = q.c1 + +(attr(fa, "colId") || 0);
          const n = op.idx(col);
          if (n == null) return "";
          return `<filterColumn${setAttr(fa, "colId", String(n - nq.c1))}${rest}`;
        });
      }
      nb = rewriteSortState(nb, op);
      return `<autoFilter${na}>${nb}</autoFilter>`;
    });
  }
  function rewriteSortState(xml, op) {
    return xml.replace(/<sortState\b([^>]*?)(\/>|>([\s\S]*?)<\/sortState>)/, (m, a, tail, body) => {
      const q = parseRange(attr(a, "ref") || "");
      const nq = q && mapRect(q, op);
      if (!nq) return "";
      const na = setAttr(a, "ref", fmtRange(nq));
      if (body == null) return `<sortState${na}/>`;
      const nb = body.replace(/<sortCondition\b([^>]*?)\/>/g, (cm, ca) => {
        const cq = parseRange(attr(ca, "ref") || "");
        const ncq = cq && mapRect(cq, op);
        return ncq ? `<sortCondition${setAttr(ca, "ref", fmtRange(ncq))}/>` : "";
      });
      return nb.includes("<sortCondition") ? `<sortState${na}>${nb}</sortState>` : "";
    });
  }

  // Zablokowane okienka: wstawienie/usunięcie WEWNĄTRZ zablokowanego obszaru zmienia jego rozmiar.
  function rewritePane(xml, op) {
    return xml.replace(/<pane\b([^>]*?)\/>/, (m, a) => {
      if (!/^frozen/.test(attr(a, "state") || "")) return m;
      const key = op.row ? "ySplit" : "xSplit";
      const n = +(attr(a, key) || 0);
      if (!n) return m;
      let delta = 0;
      if (op.kind === "ins") { if (op.at <= n) delta = op.count; }
      else delta = -Math.max(0, Math.min(op.end, n) - op.at + 1);
      // shortcut: gdy usunięto CAŁY zablokowany obszar, blokada zostaje (Excel ją zdejmuje) — rzadkie
      if (!delta || n + delta < 1) return m;
      let na = setAttr(a, key, String(n + delta));
      const tl = parseRange(attr(a, "topLeftCell") || "");
      if (tl) na = setAttr(na, "topLeftCell", op.row ? cellText(Math.max(1, tl.r1 + delta), tl.c1) : cellText(tl.r1, Math.max(1, tl.c1 + delta)));
      return `<pane${na}/>`;
    });
  }

  function rewriteBreaks(xml, op) {
    const tag = op.row ? "rowBreaks" : "colBreaks";
    return xml.replace(new RegExp(`<${tag}\\b([^>]*?)>([\\s\\S]*?)<\\/${tag}>`), (m, a, body) => {
      const brks = [];
      for (const bm of body.matchAll(/<brk\b([^>]*?)\/>/g)) {
        const id = +(attr(bm[1], "id") || 0);
        const n = op.idx(id);
        if (n != null) brks.push(`<brk${setAttr(bm[1], "id", String(n))}/>`);
      }
      if (!brks.length) return "";
      return `<${tag}${setAttr(setAttr(a, "count", String(brks.length)), "manualBreakCount", String(brks.length))}>${brks.join("")}</${tag}>`;
    });
  }

  // Lista elementów z atrybutem ref/sqref (scalenia, hiperłącza, chronione zakresy, ignorowane błędy).
  function rewriteRefList(xml, outer, inner, refAttr, op, { countAttr = false, dropSingle = false } = {}) {
    return xml.replace(new RegExp(`<${outer}\\b([^>]*?)>([\\s\\S]*?)<\\/${outer}>`), (m, a, body) => {
      let count = 0;
      const nb = body.replace(new RegExp(`<${inner}\\b([^>]*?)(\\/>|>[\\s\\S]*?<\\/${inner}>)`, "g"), (im, ia, rest) => {
        const rects = parseSqref(attr(ia, refAttr) || "").map((q) => mapRect(q, op)).filter(Boolean)
          .filter((q) => !dropSingle || q.r1 !== q.r2 || q.c1 !== q.c2);
        if (!rects.length) return "";
        count++;
        return `<${inner}${setAttr(ia, refAttr, sqrefText(rects))}${rest}`;
      });
      if (!count) return "";
      return `<${outer}${countAttr ? setAttr(a, "count", String(count)) : a}>${nb}</${outer}>`;
    });
  }

  // Formatowanie warunkowe i listy wyboru (zwykłe i x14) jednego arkusza.
  function rewriteRules(xml, own, ctx) {
    const isTarget = lower(own) === ctx.sheetLower;
    const dropUid = (el) => el.replace(/\sxr:uid="[^"]*"/g, "");
    const dvParts = (el, sqref, setSqref, formulaRe) => transformRule(el, sqref, formulaRe, own, ctx, isTarget)
      .map((p, i) => { const e = p.sqref === sqref ? p.xml : setSqref(p.xml, p.sqref); return i ? dropUid(e) : e; }).join("");
    const tagSq = (tag) => (e, sq) => e.replace(new RegExp(`^<${tag}\\b[^>]*>`), (t) => setAttr(t, "sqref", sq));
    // <conditionalFormatting sqref=…> (bez x14 — te mają <xm:sqref>)
    let out = xml.replace(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/g, (el) => {
      // wartości progów skal/pasków (<cfvo val="$A$1">) — formuły bez względnych przesunięć
      el = el.replace(/(<cfvo\b[^>]*\sval=")([^"]*)(")/g, (m, a, v, b) => { const f = decodeXml(v), n = rewrite(f, own, ctx); return n === f ? m : a + escAttr(n) + b; });
      return transformCF(el, attr(el.match(/^<conditionalFormatting\b[^>]*>/)[0], "sqref") || "", tagSq("conditionalFormatting"),
        /<cfRule\b[^>]*?(?:\/>|>[\s\S]*?<\/cfRule>)/g, /(<formula(?:\s[^>]*[^>/])?>)([\s\S]*?)(<\/formula>)/g, own, ctx, isTarget);
    });
    // <dataValidations><dataValidation sqref=…>
    out = out.replace(/<dataValidations\b([^>]*)>([\s\S]*?)<\/dataValidations>/, (m, a, body) => {
      const nb = body.replace(/<dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/dataValidation>)/g, (el) => dvParts(el,
        attr(el.match(/^<dataValidation\b[^>]*>/)[0], "sqref") || "", tagSq("dataValidation"), /(<formula[12](?:\s[^>]*[^>/])?>)([\s\S]*?)(<\/formula[12]>)/g));
      const n = (nb.match(/<dataValidation\b/g) || []).length;
      return n ? `<dataValidations${setAttr(a, "count", String(n))}>${nb}</dataValidations>` : "";
    });
    // x14 (extLst): listy wyboru z innego arkusza, formatowanie warunkowe z paskami/ikonami, wykresy przebiegu
    const xmSq = (e) => (e.match(/<xm:sqref>([\s\S]*?)<\/xm:sqref>/) || [])[1] || "";
    const setXmSq = (e, sq) => e.replace(/<xm:sqref>[\s\S]*?<\/xm:sqref>/, `<xm:sqref>${sq}</xm:sqref>`);
    const XMF = /(<xm:f(?:\s[^>]*[^>/])?>)([\s\S]*?)(<\/xm:f>)/g; // [^>/]: pusty element z atrybutem (<xm:f …/>) nie jest otwarciem
    const plainF = (x) => x.replace(XMF, (m, o, f, c) => { const t = decodeXml(f), n = rewrite(t, own, ctx); return n === t ? m : o + escText(n) + c; });
    out = out.replace(/<x14:dataValidations\b([^>]*)>([\s\S]*?)<\/x14:dataValidations>/, (m, a, body) => {
      const nb = body.replace(/<x14:dataValidation\b[^>]*?(?:\/>|>[\s\S]*?<\/x14:dataValidation>)/g, (el) => dvParts(el, xmSq(el), setXmSq, XMF));
      const n = (nb.match(/<x14:dataValidation\b/g) || []).length;
      return n ? `<x14:dataValidations${setAttr(a, "count", String(n))}>${nb}</x14:dataValidations>` : "";
    });
    // podzielona reguła x14 zachowuje id w obu częściach (tak zapisuje Excel)
    out = out.replace(/<x14:conditionalFormatting\b[^>]*>[\s\S]*?<\/x14:conditionalFormatting>/g, (el) => transformCF(
      // progi jak <cfvo val> wyżej; domyślny pasek ma <x14:cfvo type="autoMin"/>, za którym stoi już następna reguła
      el.replace(/<x14:cfvo\b[^>]*?(?:\/>|>[\s\S]*?<\/x14:cfvo>)/g, plainF), xmSq(el), setXmSq,
      /<x14:cfRule\b[^>]*?(?:\/>|>[\s\S]*?<\/x14:cfRule>)/g, XMF, own, ctx, isTarget));
    out = numberSplitRules(out, ctx, own);
    out = out.replace(/<x14:sparkline>([\s\S]*?)<\/x14:sparkline>/g, (m, body) => {
      let nb = body.replace(XMF, (fm, o, f, c) => o + escText(rewrite(decodeXml(f), own, ctx)) + c);
      if (isTarget) {
        const rects = parseSqref(xmSq(nb)).map((q) => mapRect(q, ctx.op)).filter(Boolean);
        if (!rects.length) return "";
        nb = setXmSq(nb, sqrefText(rects));
      }
      return `<x14:sparkline>${nb}</x14:sparkline>`;
    });
    // grupa wykresów przebiegu bez wykresów ma jeszcze kolory (<x14:colorSeries>…), więc nie jest pusta
    if (out !== xml) out = out.replace(/<x14:sparklineGroup\b[^>]*>[\s\S]*?<\/x14:sparklineGroup>/g, (g) => (/<x14:sparkline>/.test(g) ? g : ""));
    // pustych pojemników x14 Excel nie przyjmuje (nie otwiera pliku)
    for (const tag of ["x14:sparklineGroups", "x14:conditionalFormattings", "ext", "extLst"]) {
      if (out !== xml) out = out.replace(new RegExp(`<${tag}(?:\\s[^>]*)?>\\s*</${tag}>`, "g"), "");
    }
    return out;
  }
  // Części podzielonych reguł (priority="5+1") dostają numery tuż za swoją regułą; dalsze reguły przesuwają się tylko
  // wtedy, gdy brakuje miejsca. Powtórzonego numeru Excel nie szanuje, a numer na końcu listy zmieniłby kolory.
  function numberSplitRules(xml, ctx, own) {
    const RE = /(<(?:x14:)?cfRule\b[^>]*?\spriority=")(\d+)(?:\+(\d+))?(")/g;
    const all = [...xml.matchAll(RE)].map((m) => [+m[2], +(m[3] || 0)]);
    if (!all.some(([, part]) => part)) return xml;
    const next = new Map();
    let last = -1;
    for (const [p, part] of all.sort((a, b) => a[0] - b[0] || a[1] - b[1])) {
      const key = `${p}+${part}`;
      if (!next.has(key)) next.set(key, last = Math.max(p, last + 1));
    }
    ctx.priorities.set(own, next);
    return xml.replace(RE, (m, a, p, part, b) => a + next.get(`${p}+${part || 0}`) + b);
  }
  // Tabela przestawna wskazuje swoje reguły numerem (<conditionalFormat priority>), więc dostaje te same nowe numery.
  async function renumberPivots(zip, sheet, ctx, writes) {
    const next = ctx.priorities.get(sheet.name);
    if (!next) return;
    for (const r of relsOf(await read(zip, relsPathOf(sheet.path)))) {
      const p = r.external || !/\/pivotTable$/.test(r.type) ? null : resolveTarget(dirOf(sheet.path), r.target);
      const xml = p && (writes.get(p) ?? await read(zip, p));
      if (xml) writes.set(p, xml.replace(/(<conditionalFormat\b[^>]*?\spriority=")(\d+)(")/g, (m, a, n, b) => a + (next.get(`${n}+0`) ?? n) + b));
    }
  }

  // Cały arkusz. extras: komórki do wpisania (kolumna wyliczana tabeli, nagłówki nowych kolumn tabeli).
  function processSheet(xml, own, ctx, isTarget, extras) {
    const op = ctx.op;
    const sd = xml.match(/<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/);
    let head = xml, tail = "", inner = "";
    if (sd) { head = xml.slice(0, sd.index); tail = xml.slice(sd.index + sd[0].length); inner = sd[1] || ""; }
    const rows = parseRows(inner);
    if (isTarget) {
      ctx.farData = rows.some((row) => row.cells.some((cell) => cell.inner && (op.row ? row.r : cell.c) > op.MAX / 2));
      // odmowy (przed jakąkolwiek zmianą)
      for (const row of rows) {
        for (const cell of row.cells) {
          if (op.kind === "ins" && (op.row ? row.r > op.MAX - op.count : cell.c > op.MAX - op.count)) throw refuse("noRoom");
          const f = cellFormula(cell);
          if (!f || (f.t !== "array" && f.t !== "dataTable") || !f.ref) continue;
          const q = parseRange(f.ref);
          if (!q) continue;
          const lo = op.row ? q.r1 : q.c1, hi = op.row ? q.r2 : q.c2;
          const split = op.kind === "ins" ? (op.at > lo && op.at <= hi) : (op.at <= hi && op.end >= lo && !(op.at <= lo && op.end >= hi));
          if (split) throw refuse("arraySplit", f.ref);
        }
      }
    }
    const posOf = isTarget ? (r, c) => mapCell(r, c, op) : null;
    rewriteCells(rows, own, ctx, posOf);
    if (isTarget) moveCells(rows, ctx, extras);
    const sdXml = sd ? `<sheetData>${rows.map(rowXml).join("")}</sheetData>` : "";
    let out = head + sdXml + tail;
    if (isTarget) {
      out = out.replace(/<dimension\b([^>]*?)\/>/, (m, a) => {
        const q = parseRange(attr(a, "ref") || "");
        const nq = q && mapRect(q, op);
        return `<dimension${setAttr(a, "ref", nq ? fmtRange(nq) : "A1")}/>`;
      });
      out = rewritePane(out, op);
      if (!op.row) out = rewriteCols(out, op);
      // autofiltr arkusza (nie ten w tabeli — tabele są w osobnych częściach)
      out = rewriteAutoFilter(out, op);
      out = rewriteSortState(out, op);
      out = rewriteRefList(out, "mergeCells", "mergeCell", "ref", op, { countAttr: true, dropSingle: true });
      out = rewriteRefList(out, "hyperlinks", "hyperlink", "ref", op);
      out = rewriteRefList(out, "protectedRanges", "protectedRange", "sqref", op);
      out = rewriteRefList(out, "ignoredErrors", "ignoredError", "sqref", op);
      out = rewriteBreaks(out, op);
    }
    return rewriteRules(out, own, ctx);
  }

  // ── tabele, notatki, rysunki, tabele przestawne arkusza operacji ─────────────
  function planTable(xml, ctx, newColumnBase, extras) {
    const op = ctx.op;
    const open = xml.match(/<table\b[^>]*>/);
    if (!open) return { xml };
    const q = parseRange(attr(open[0], "ref") || "");
    if (!q) return { xml };
    const name = decodeXml(attr(open[0], "displayName") || attr(open[0], "name") || "");
    const hdr = attr(open[0], "headerRowCount") === "0" ? 0 : 1;
    const tot = +(attr(open[0], "totalsRowCount") || 0);
    let t = xml;
    let nq;
    if (op.row) {
      if (op.kind === "del") {
        if (hdr && op.at <= q.r1 && op.end >= q.r1) throw refuse("tableHeader", name);
        const d1 = q.r1 + hdr, d2 = q.r2 - tot;
        if (d1 <= d2 && op.at <= d1 && op.end >= d2) throw refuse("tableAllRows", name);
      }
      nq = mapRect(q, op);
      if (op.kind === "del" && tot && op.at <= q.r2 && op.end >= q.r2) t = t.replace(/<table\b[^>]*>/, (tag) => dropAttr(tag, "totalsRowCount"));
      // nowe wiersze w środku tabeli: kolumna wyliczana dostaje formułę (jak Excel w oknie)
      if (op.kind === "ins" && op.at > q.r1 && op.at <= q.r2) {
        const cols = [...t.matchAll(/<tableColumn\b[^>]*?(?:\/>|>([\s\S]*?)<\/tableColumn>)/g)];
        cols.forEach((cm, i) => {
          const cf = cm[1] && cm[1].match(/<calculatedColumnFormula(?:\s[^>]*)?>([\s\S]*?)<\/calculatedColumnFormula>/);
          if (!cf || /\barray="1"/.test(cm[1])) return;
          for (let n = op.at; n < op.at + op.count; n++) extras.fills.push({ r: n, c: q.c1 + i, f: decodeXml(cf[1]) });
        });
      }
    } else {
      nq = mapRect(q, op);
      if (!nq) return { xml: null, name }; // wszystkie kolumny tabeli usunięte = bez tabeli
      const colsM = t.match(/<tableColumns\b([^>]*)>([\s\S]*?)<\/tableColumns>/);
      if (colsM) {
        let list = [...colsM[2].matchAll(/<tableColumn\b[^>]*?(?:\/>|>[\s\S]*?<\/tableColumn>)/g)].map((m) => m[0]);
        if (op.kind === "del") {
          list = list.filter((el, i) => { const c = q.c1 + i; return c < op.at || c > op.end; });
        } else if (op.at > q.c1 && op.at <= q.c2) {
          const names = new Set(list.map((el) => lower(decodeXml(attr(el, "name") || ""))));
          let maxId = 0;
          for (const el of list) maxId = Math.max(maxId, +(attr(el, "id") || 0));
          const added = [];
          let k = 1;
          for (let n = 0; n < op.count; n++) {
            while (names.has(lower(`${newColumnBase}${k}`))) k++;
            const nm = `${newColumnBase}${k}`;
            names.add(lower(nm));
            added.push(`<tableColumn id="${++maxId}" name="${escAttr(nm)}"/>`);
            if (hdr) extras.headers.push({ r: q.r1, c: op.at + n, text: nm });
          }
          list.splice(op.at - q.c1, 0, ...added);
        }
        t = t.replace(colsM[0], () => `<tableColumns${setAttr(colsM[1], "count", String(list.length))}>${list.join("")}</tableColumns>`);
      }
    }
    if (!nq) return { xml: null, name };
    t = t.replace(/<table\b[^>]*>/, (tag) => setAttr(tag, "ref", fmtRange(nq)));
    t = rewriteAutoFilter(t, op);
    // autofiltr tabeli to zawsze tabela bez wiersza sumy (wstawienie w wiersz sumy powiększa oba)
    const newTot = +(attr(t.match(/<table\b[^>]*>/)[0], "totalsRowCount") || 0);
    t = t.replace(/(<autoFilter\b[^>]*?\sref=")[^"]*(")/, (m, a, b) => a + fmtRange({ ...nq, r2: nq.r2 - newTot }) + b);
    t = rewriteSortState(t, op);
    t = t.replace(/(<(calculatedColumnFormula|totalsRowFormula)(?:\s[^>]*)?>)([\s\S]*?)(<\/\2>)/g, (m, o, tag, f, c) => o + escText(rewrite(decodeXml(f), ctx.sheetName, ctx)) + c);
    return { xml: t, name };
  }

  function rewriteComments(xml, op) { // legacy komentarze (notatki): <comment ref="C3">
    return xml.replace(/<comment\b([^>]*?)(?:\/>|>[\s\S]*?<\/comment>)/g, (m, a) => {
      const q = parseRange(attr(a, "ref") || "");
      const p = q && mapCell(q.r1, q.c1, op);
      if (!p) return "";
      return m.replace(/^<comment\b[^>]*>/, (tag) => setAttr(tag, "ref", cellText(p.r, p.c)));
    });
  }
  function rewriteThreaded(xml, op) {
    return xml.replace(/<threadedComment\b([^>]*?)(?:\/>|>[\s\S]*?<\/threadedComment>)/g, (m, a) => {
      const q = parseRange(attr(a, "ref") || "");
      const p = q && mapCell(q.r1, q.c1, op);
      if (!p) return "";
      return m.replace(/^<threadedComment\b[^>]*>/, (tag) => setAttr(tag, "ref", cellText(p.r, p.c)));
    });
  }
  function rewriteVml(xml, op) { // kształty notatek: <x:Row>/<x:Column> (od 0) i <x:Anchor>
    return xml.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
      const rm = shape.match(/<x:Row>\s*(\d+)\s*<\/x:Row>/), cm = shape.match(/<x:Column>\s*(\d+)\s*<\/x:Column>/);
      if (!rm || !cm) return shape;
      const p = mapCell(+rm[1] + 1, +cm[1] + 1, op);
      if (!p) return "";
      let out = shape.replace(/<x:Row>\s*\d+\s*<\/x:Row>/, `<x:Row>${p.r - 1}</x:Row>`).replace(/<x:Column>\s*\d+\s*<\/x:Column>/, `<x:Column>${p.c - 1}</x:Column>`);
      const dr = p.r - (+rm[1] + 1), dc = p.c - (+cm[1] + 1);
      out = out.replace(/(<x:Anchor>)([^<]*)(<\/x:Anchor>)/, (m, o, v, c) => {
        const n = v.split(",").map((x) => x.trim());
        if (n.length !== 8) return m;
        [0, 4].forEach((i) => { n[i] = String(Math.max(0, +n[i] + dc)); });
        [2, 6].forEach((i) => { n[i] = String(Math.max(0, +n[i] + dr)); });
        return o + "\n    " + n.join(", ") + c;
      });
      return out;
    });
  }
  // Obrazy i wykresy na arkuszu (xdr:from/xdr:to, od 0): „przesuń i zmień rozmiar z komórkami”.
  function rewriteDrawing(xml, op) {
    const pos0 = (v) => { // indeks od 0 → nowy (usunięte wiersze: przyklejone do miejsca usunięcia)
      const i = v + 1;
      if (op.kind === "ins") return i >= op.at ? Math.min(op.MAX, i + op.count) - 1 : v;
      return i < op.at ? v : i > op.end ? v - op.count : op.at - 1;
    };
    const tag = op.row ? "row" : "col";
    const posRe = new RegExp(`(<(?:\\w+:)?${tag}>)(\\d+)(<\\/(?:\\w+:)?${tag}>)`);
    return xml.replace(/<((?:\w+:)?)(twoCellAnchor|oneCellAnchor)\b([^>]*)>([\s\S]*?)<\/\1\2>/g, (m, p, kind, a, body) => {
      const edit = kind === "oneCellAnchor" ? "oneCell" : (attr(a, "editAs") || "twoCell");
      if (edit === "absolute") return m;
      const fromM = body.match(/<(?:\w+:)?from>[\s\S]*?<\/(?:\w+:)?from>/);
      if (!fromM) return m;
      const fv = +(fromM[0].match(posRe) || [])[2];
      const nf = pos0(fv);
      let nb = body.replace(fromM[0], () => fromM[0].replace(posRe, (x, o, v, c) => o + nf + c));
      nb = nb.replace(/<(?:\w+:)?to>[\s\S]*?<\/(?:\w+:)?to>/, (to) => to.replace(posRe, (x, o, v, c) => o + Math.max(nf, edit === "twoCell" ? pos0(+v) : +v + (nf - fv)) + c));
      return `<${p}${kind}${a}>${nb}</${p}${kind}>`;
    });
  }

  // ── całość ───────────────────────────────────────────────────────────────────
  /**
   * Wstawia (`kind: "ins"`) albo usuwa (`"del"`) `count` wierszy (`axis: "row"`) lub kolumn (`"col"`)
   * od `at` (1-based) w arkuszu `sheet`. Zwraca { ok: true } albo { ok: false, reason, detail }
   * — reason: noSheet, badArgs, noRoom, arraySplit, tableHeader, tableAllRows (plik bez zmian).
   * @param {any} zip
   * @param {{ sheet: string, axis: "row"|"col", kind: "ins"|"del", at: number, count?: number, newColumnBase?: string }} args
   */
  async function apply(zip, { sheet, axis, kind, at, count = 1, newColumnBase = "Kolumna" }) {
    const MAX = axis === "row" ? MAX_R : MAX_C;
    if (!(axis === "row" || axis === "col") || !(kind === "ins" || kind === "del") || !(at >= 1) || !(count >= 1) || at + count - 1 > MAX) return { ok: false, reason: "badArgs" };
    const info = await SO.workbookInfo(zip);
    const target = info.sheets.find((s) => s.name === sheet) || info.sheets.find((s) => lower(s.name) === lower(sheet));
    if (!target || !target.path || !zip.file(target.path)) return { ok: false, reason: "noSheet" };
    const op = makeOp(axis, kind, Math.floor(at), Math.floor(count));
    const ctx = {
      op, sheetName: target.name, sheetLower: lower(target.name),
      nameXmlLower: lower(escText(target.name)), nameQuotedLower: lower(escText(target.name.replace(/'/g, "''"))),
      deadTables: new Set(),
      priorities: new Map(), // arkusz → nowe numery reguł po podziale
      farData: false, // czy na końcu arkusza (druga połowa osi) są dane
    };
    const writes = new Map();
    const removes = new Set();
    const extras = { fills: [], headers: [] };
    try {
      // 1. części arkusza operacji (tabele najpierw — odmowy i komórki do wpisania)
      const relsPath = relsPathOf(target.path);
      let relsXml = await read(zip, relsPath);
      const rels = relsOf(relsXml);
      const partOf = (r) => resolveTarget(dirOf(target.path), r.target);
      let sheetXml = await read(zip, target.path);
      for (const r of rels) {
        if (r.external) continue;
        const p = partOf(r);
        const xml = await read(zip, p);
        if (xml == null) continue;
        if (/\/table$/.test(r.type)) {
          const res = planTable(xml, ctx, newColumnBase, extras);
          if (res.xml == null) { // tabela znika razem z kolumnami
            removes.add(p);
            ctx.deadTables.add(lower(res.name));
            relsXml = relsXml.replace(r.raw, "");
            sheetXml = sheetXml.replace(new RegExp(`<tablePart\\b[^>]*\\sr:id="${r.id}"[^>]*/>`), "");
          } else if (res.xml !== xml) writes.set(p, res.xml);
        } else if (/\/(comments|threadedComment|vmlDrawing)$/.test(r.type)) {
          const kind = r.type.replace(/^.*\//, "");
          const next = kind === "comments" ? rewriteComments(xml, op) : kind === "vmlDrawing" ? rewriteVml(xml, op) : rewriteThreaded(xml, op);
          // ostatnia notatka usunięta → bez pustych części (Excel i tak je wyrzuca przy zapisie)
          if (!new RegExp(kind === "comments" ? "<comment\\b" : kind === "vmlDrawing" ? "<v:shape\\b" : "<threadedComment\\b").test(next)) {
            removes.add(p);
            relsXml = relsXml.replace(r.raw, "");
            if (kind === "vmlDrawing") sheetXml = sheetXml.replace(new RegExp(`<legacyDrawing\\b[^>]*\\sr:id="${r.id}"[^>]*/>`), "");
          } else if (next !== xml) writes.set(p, next);
        }
        else if (/\/drawing$/.test(r.type)) writes.set(p, rewriteDrawing(xml, op));
        else if (/\/pivotTable$/.test(r.type)) {
          writes.set(p, xml.replace(/<location\b([^>]*?)\/>/, (m, a) => {
            const q = parseRange(attr(a, "ref") || "");
            const nq = q && mapRect(q, op);
            return nq ? `<location${setAttr(a, "ref", fmtRange(nq))}/>` : m;
          }));
        }
      }
      sheetXml = sheetXml.replace(/<tableParts\b([^>]*)>([\s\S]*?)<\/tableParts>/, (m, a, body) => {
        const n = (body.match(/<tablePart\b/g) || []).length;
        return n ? `<tableParts${setAttr(a, "count", String(n))}>${body}</tableParts>` : "";
      });
      writes.set(target.path, processSheet(sheetXml, target.name, ctx, true, extras));
      await renumberPivots(zip, target, ctx, writes);
      if (relsXml !== (await read(zip, relsPath))) writes.set(relsPath, relsXml);

      // 2. pozostałe arkusze: odwołania z nazwą arkusza operacji
      for (const s of info.sheets) {
        if (s === target || !s.path) continue;
        const xml = await read(zip, s.path);
        if (!xml || !mentions(xml, ctx)) continue;
        const next = processSheet(xml, s.name, ctx, false, { fills: [], headers: [] });
        if (next !== xml) writes.set(s.path, next);
        await renumberPivots(zip, s, ctx, writes);
      }
      // 3. nazwy, wykresy, tabele innych arkuszy, źródła tabel przestawnych, przeliczenie przy otwarciu
      let wb = info.wb.replace(/(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (m, o, f, c) => o + escText(rewrite(decodeXml(f), null, ctx)) + c);
      wb = /<calcPr\b/.test(wb)
        ? wb.replace(/<calcPr\b[^>]*?\/?>/, (tag) => setAttr(tag, "fullCalcOnLoad", "1"))
        : wb.replace(/<\/definedNames>|<\/externalReferences>(?![\s\S]*<\/definedNames>)|<\/sheets>(?![\s\S]*<\/(?:definedNames|externalReferences)>)/, (m) => `${m}<calcPr fullCalcOnLoad="1"/>`);
      if (wb !== info.wb) writes.set("xl/workbook.xml", wb);
      const parts = Object.keys(zip.files).filter((p) => !zip.files[p].dir && /^xl\/(charts|tables|pivotCache)\/[^/]+\.xml$/i.test(p) && !writes.has(p) && !removes.has(p));
      for (const p of parts) {
        const xml = await read(zip, p);
        if (!xml || !mentions(xml, ctx)) continue;
        let next = xml.replace(/(<((?:\w+:)?(?:f|calculatedColumnFormula|totalsRowFormula))(?:\s[^>]*)?>)([^<]*)(<\/\2>)/g, (m, o, tag, f, c) => o + escText(rewrite(decodeXml(f), null, ctx)) + c);
        next = next.replace(/<((?:\w+:)?)worksheetSource\b([^>]*?)\/>/g, (m, p0, a) => {
          const sh = attr(a, "sheet");
          if (sh == null || lower(decodeXml(sh)) !== ctx.sheetLower) return m;
          const q = parseRange(attr(a, "ref") || "");
          const nq = q && mapRect(q, op);
          return nq ? `<${p0}worksheetSource${setAttr(a, "ref", fmtRange(nq))}/>` : m;
        });
        if (next !== xml) writes.set(p, next);
      }
    } catch (err) {
      if (err && err.rowOpsReason) return { ok: false, reason: err.rowOpsReason, detail: err.detail };
      throw err;
    }
    // 4. zapis (dopiero teraz — odmowa wyżej zostawia plik nietknięty)
    for (const [p, xml] of writes) write(zip, p, xml);
    for (const p of removes) {
      zip.remove(p);
      const ct = await read(zip, "[Content_Types].xml");
      if (ct) write(zip, "[Content_Types].xml", ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${p.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*/>`), ""));
    }
    await dropCalcChain(zip);
    return { ok: true };
  }

  return { apply, mapRefs, rewrite: (text, own, sheet, axis, kind, at, count = 1) => rewrite(text, own, { op: makeOp(axis, kind, at, count), sheetName: sheet, sheetLower: lower(sheet) }), shiftRel, parseRange };
})();

if (typeof module !== "undefined" && module.exports) module.exports = swbRowOps;
