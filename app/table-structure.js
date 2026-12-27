// @ts-check
// table-structure.js — jedno rozpoznanie budowy tabeli: które kolumny to powtarzające się grupy (od, od2, od3…),
// które dotyczą całego wiersza i które to daty. Czysta funkcja bez DOM, test: scripts/table-structure-test.js.
//
// O grupach decydują nagłówki, nigdy wysokość wartości. Rodzaj danych (data, liczba, tekst) służy tylko do odrzucenia kolumny,
// która na pewno nie jest brakującym polem („Uwagi” to nie „do”). Gdy nagłówki nie rozstrzygają, wynik mówi, o co zapytać
// (asks), a kolumny zostają osobno. Aplikacja jeszcze z tego nie korzysta, więc nie ma tego pliku w index.html.
//
// Wynik:
//   groups  [{ id, cols: { pole: kolumna } }], puste, gdy trzeba zapytać,
//   guess   te same grupy, zanim padnie odpowiedź (pusty numer = kolumny bez numeru),
//   whole   kolumny całego wiersza obok swoich części („Data, Kwota” przy „Data_1, Kwota_1”),
//   dates   kolumny z datami,
//   dotted  kolumny typu „1.2.24”: daty albo numery wersji, liczone jako tekst,
//   asks    [{ kind, cols, group?, field? }], rodzaje:
//     whole    cols to całość czy pierwsza grupa,
//     missing  cols[0] to brakujące pole `field` grupy `group`,
//     extra    cols[0] zaczyna kolejną grupę,
//     same     cols to dwie nazwy jednego pola,
//     numbers  numery w nagłówkach nie idą po kolei („Netto 8, Netto 23”): grupy czy osobne kolumny,
//     years    kolumny z latami: razem czy osobno,
//     layout   grupy są nierówne albo przeplecione.
const SwbTableStructure = (() => {
  /** @typedef {{ c: number, field: string, id: number | null, how: string }} Column */
  /** @typedef {{ id: number | null, cols: Map<string, number> }} Group */
  /** @typedef {{ kind: string, cols: number[], group?: number, field?: string }} Ask */

  const MOST = 0.6; // tyle wypełnionych komórek musi być datą, żeby kolumna była kolumną dat
  // Słowa służą tylko do zadania pytania: „Razem” nad blokiem o tych samych nagłówkach to raczej suma pozostałych.
  const TOTAL_LABEL = /^(razem|suma|łącznie|ogółem|total|sum|gesamt|summe)(\s|$)/i;

  const ROMAN = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"]; // „Etap I, Etap II”

  const fieldOf = (/** @type {string} */ text) => text.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ł/g, "l").replace(/[\s_.:-]+/g, " ").trim();

  /** @returns {Column} */
  function readHeader(/** @type {unknown} */ header, /** @type {number} */ c) {
    const text = String(header ?? "").replace(/ \(\d+\)$/, "").trim(); // „od (2)” dopisuje aplikacja (makeHeadersUnique)
    if (/^(kolumna|column) ?\d+$/i.test(text)) return { c, field: "", id: null, how: "" }; // pusty nagłówek
    let m = /^(.*\p{L}.*?)[\s_.-]*((?:19|20)\d\d)$/u.exec(text);
    if (m) return { c, field: fieldOf(m[1]), id: Number(m[2]), how: "year" };
    m = /^((?:19|20)\d\d)[\s_.-]+(.*\p{L}.*)$/u.exec(text);
    if (m) return { c, field: fieldOf(m[2]), id: Number(m[1]), how: "year" };
    m = /^(.*\p{L}\D*?)[\s_.#-]*(\d{1,3})$/u.exec(text);
    if (m) return { c, field: fieldOf(m[1]), id: Number(m[2]), how: "end" };
    m = /^(.*\p{L}\D*?)[\s_]([IVX]+)$/u.exec(text);
    if (m && ROMAN.includes(m[2])) return { c, field: fieldOf(m[1]), id: ROMAN.indexOf(m[2]), how: "end" };
    m = /^(\p{L}{1,12})[\s_.-]{0,2}(\d{1,3})[\s_.:-]+(\D+)$/u.exec(text);
    if (m) return { c, field: `${fieldOf(m[1])}|${fieldOf(m[3])}`, id: Number(m[2]), how: "middle" };
    m = /^(\d{1,2})[\s_.:)-]+(\p{L}.*)$/u.exec(text);
    if (m) return { c, field: `|${fieldOf(m[2])}`, id: Number(m[1]), how: "start" };
    return { c, field: fieldOf(text), id: null, how: "" };
  }

  // Tekst jako data: "sure" = nic innego to nie jest (rok czterocyfrowy, „03-Jan-26”), "zero" = „05.05.26”, "maybe" = „1.2.24”,
  // "no" = „10.01.12”, czyli pewnie numer pozycji albo kod, bo zapisane tak daty mają dziś rok od 13 w górę.
  function textDate(/** @type {string} */ v) {
    if (/^\d{1,2}([-. /]\p{L}{3,12}\.?[-. /]\d{4}|-\p{L}{3}-\d\d)$/u.test(v)) return "sure";
    const iso = /^(\d{4})-(\d\d)-(\d\d)$/.exec(v);
    const m = iso ? [v, iso[3], iso[2], iso[1]] : /^(\d{1,2})[./-](\d{1,2})[./-](\d{4}|\d\d)$/.exec(v);
    if (!m) return "";
    const a = Number(m[1]), b = Number(m[2]);
    if (!a || !b || a > 31 || b > 31 || (a > 12 && b > 12)) return "";
    if (m[3].length === 4) return "sure";
    if (!v.includes(".") || b > 12) return "";
    return Number(m[3]) < 13 ? "no" : m[1][0] === "0" ? "zero" : "maybe";
  }

  // Rodzaj kolumny: date, number, text (bez żadnej cyfry), mixed (tekst z cyframi) albo "" (pusta).
  function readColumn(/** @type {unknown[][]} */ rows, /** @type {number} */ c, /** @type {(v: unknown, c: number) => boolean} */ isDate) {
    let n = 0, sure = 0, number = 0, digits = 0;
    const dotted = { zero: 0, maybe: 0, no: 0 };
    for (const row of rows) {
      const v = row[c];
      if (v === null || v === undefined || v === "") continue;
      n++;
      if (isDate(v, c)) { sure++; continue; }
      if (typeof v === "number") { number++; continue; }
      const text = String(v).trim();
      const d = textDate(text);
      if (d === "sure") sure++; else if (d) dotted[d]++;
      if (/\d/.test(text)) digits++;
    }
    // Jedna pewna data w kolumnie („05.03.26”) mówi, że reszta („12.11.26”) też nie jest numerem wersji.
    const maybe = dotted.zero + dotted.maybe + dotted.no;
    const dates = sure + (sure || (dotted.zero && !dotted.no) ? maybe : 0);
    const kind = !n ? "" : dates / n >= MOST ? "date" : number / n >= MOST ? "number" : digits || number || sure ? "mixed" : "text";
    return { kind, dotted: kind !== "date" && n > 0 && maybe / n >= MOST };
  }

  /**
   * @param {unknown[]} headers nagłówki kolumn, także z numerami dopisanymi przez aplikację
   * @param {unknown[][]} rows wartości wierszy
   * @param {{ isDate?: (v: unknown, c: number) => boolean, labels?: (string | null | undefined)[] }} [options]
   *   isDate: czy komórka jest datą (aplikacja zna formaty komórek, ta funkcja nie); labels: etykieta nad każdą kolumną (scalenie powtórzone nad wszystkimi swoimi)
   */
  function recognize(headers, rows, { isDate = (v) => v instanceof Date, labels = [] } = {}) {
    const all = headers.map(readHeader);
    const info = headers.map((_, c) => readColumn(rows, c, isDate));
    /** @type {Ask[]} */
    const asks = [];
    const ask = (/** @type {string} */ kind, /** @type {number[]} */ cols, more = {}) => {
      if (!asks.some((a) => a.kind === kind && a.cols.join() === cols.join())) asks.push({ kind, cols, ...more });
    };

    const count = new Map();
    all.forEach((x) => count.set(x.field, (count.get(x.field) || 0) + 1));
    let rep = all.filter((x) => x.field && count.get(x.field) > 1);
    // „Telefon 1, Telefon 2, Adres 1, Adres 2”: pole stoi obok siebie samego, więc to zwykłe kolumny, nie grupy.
    const beside = (/** @type {string} */ f) => rep.filter((x, i) => i && x.field === f && rep[i - 1].field === f).length;
    rep = rep.filter((x) => beside(x.field) * 2 < count.get(x.field));
    // Gdy inne pola mają numery, pole powtórzone bez żadnego numeru („Uwagi” na początku i na końcu) do grup nie należy.
    const numbered = new Set(rep.filter((x) => x.id !== null).map((x) => x.field));
    const plain = new Set(rep.map((x) => x.field).filter((f) => !numbered.has(f)));
    if (numbered.size > 1) {
      if (plain.size > 1) ask("layout", rep.filter((x) => plain.has(x.field)).map((x) => x.c));
      rep = rep.filter((x) => numbered.has(x.field));
    } else if (numbered.size && plain.size > 1) rep = rep.filter((x) => !numbered.has(x.field));
    const fields = [...new Set(rep.map((x) => x.field))];
    /** @type {Group[]} */
    let groups = [];
    /** @type {number[]} */
    let whole = [];
    if (fields.length > 1) {
      if (numbered.size > 1) byNumber(); else bySameNames();
      // „Termin, Kwota, Termin 2, Kwota”: numer ma tylko jedno z dwóch pól.
      if (groups.length && numbered.size === 1 && plain.size === 1) ask("layout", rep.map((x) => x.c));
    }

    function byNumber() {
      const ids = [...new Set(rep.map((x) => x.id))].sort((a, b) => (a ?? -1) - (b ?? -1));
      groups = ids.map((id) => ({ id, cols: new Map() }));
      for (const x of rep) {
        const { cols } = groups[ids.indexOf(x.id)];
        if (cols.has(x.field)) ask("layout", [cols.get(x.field), x.c]);
        else cols.set(x.field, x.c);
      }
      const nums = /** @type {number[]} */ (ids.filter((id) => id !== null));
      const bare = groups[0].id === null ? [...groups[0].cols.values()] : [];
      const wholeRow = () => { whole = bare; groups.shift(); };
      if (rep.some((x) => x.how === "year")) ask("years", rep.map((x) => x.c));
      else if (bare.length && nums[0] === 1) {
        // Sama „Kwota” albo „Data, Kwota” dopiero za grupami nie może być pierwszą grupą.
        if (bare.length === 1 || Math.min(...bare) > Math.max(...rep.filter((x) => x.id !== null).map((x) => x.c))) wholeRow();
        else ask("whole", bare);
      } else {
        const first = bare.length ? 2 : 1;
        const gaps = nums[nums.length - 1] - first + 1 - nums.length;
        // Jeden brakujący numer to usunięta grupa (Osoba, Osoba2, Osoba4). Inne numery bywają stawkami, progami albo jednostkami.
        if (nums[0] < first || gaps > 1 || (gaps === 1 && groups.length < 3)) ask("numbers", rep.map((x) => x.c));
      }
      if (asks.length) return;
      groups.forEach((g) => {
        const cs = [...g.cols.values()], lo = Math.min(...cs), hi = Math.max(...cs);
        if (rep.some((x) => x.c > lo && x.c < hi && !cs.includes(x.c))) ask("layout", cs);
      });
      // Dwa pola, które nigdy nie stoją w jednej grupie (Osoba…Osoba3, Prac. 4, Prac. 5), mogą być jednym polem.
      fields.forEach((a, i) => fields.slice(i + 1).forEach((b) => {
        if (fits(fieldKind(a), fieldKind(b)) && !groups.some((g) => g.cols.has(a) && g.cols.has(b))) ask("same", rep.filter((x) => x.field === a || x.field === b).map((x) => x.c));
      }));
      const last = groups[groups.length - 1];
      const how = rep.find((x) => x.id !== null)?.how;
      all.forEach((x) => {
        if (x.how !== how || x.id === null || count.get(x.field) > 1 || !info[x.c].kind) return;
        if (x.id === last.id + 1 && x.c > Math.min(...last.cols.values())) ask("extra", [x.c], { group: x.id });
      });
      if (!asks.length) findMissing();
      if (asks.length) return;
      // „Kwota2”, której nie ma w innych grupach, i tak należy do grupy 2: mówi to numer. Chyba że obok innej grupy stoi kolumna
      // tego samego rodzaju („Osoba, od, do, Prac. 2, od2, do2”): wtedy to może być to samo pole pod dwiema nazwami.
      const own = all.filter((x) => x.how === how && x.id !== null && count.get(x.field) === 1 && info[x.c].kind && groups.some((g) => g.id === x.id));
      own.forEach((x) => groups.forEach((g) => {
        const twin = g.id !== x.id && neighbours(g).find((y) => !own.includes(y) && fits(info[y.c].kind, info[x.c].kind));
        if (twin) ask("same", [twin.c, x.c].sort((a, b) => a - b));
      }));
      if (!asks.length) own.forEach((x) => groups.find((g) => g.id === x.id).cols.set(x.field, x.c));
    }

    function bySameNames() {
      const label = (/** @type {number} */ c) => String(labels[c] ?? "").trim();
      const runs = rep.map((x) => label(x.c)).filter((l, i, list) => l !== list[i - 1]);
      const labelled = runs.length > 1 && runs.every(Boolean) && new Set(runs).size === runs.length;
      let last = -1;
      rep.forEach((x, i) => {
        const pos = fields.indexOf(x.field);
        if (!i || (labelled ? label(x.c) !== label(rep[i - 1].c) : pos <= last)) groups.push({ id: groups.length + 1, cols: new Map() });
        const { cols } = groups[groups.length - 1];
        if (cols.has(x.field)) ask("layout", [cols.get(x.field), x.c]);
        cols.set(x.field, x.c);
        last = pos;
      });
      const inside = (/** @type {Group} */ g) => { const cs = [...g.cols.values()]; return Math.max(...cs) - Math.min(...cs) + 1 - cs.length; };
      if (groups.filter((g) => g.cols.size > 1 && !inside(g)).length < 2) {
        // „Data, Klient, Cena, Data, Uwagi, Cena” to zwykła tabela; przy trzech polach w grupie jedna obca kolumna to już wątpliwość.
        if (groups.every((g) => g.cols.size > 2 * inside(g))) ask("layout", rep.map((x) => x.c));
        else groups = [];
        return;
      }
      const full = groups.filter((g) => g.cols.size === fields.length);
      if (full.length * 2 < groups.length || groups.some((g) => g.cols.size === 1)) ask("layout", rep.map((x) => x.c));
      // „od, do, Osoba, od, do, Osoba, od, do”: grupa może zaczynać się od „od” albo od „Osoba”.
      else if (!labelled && groups[groups.length - 1].cols.size < fields.length && !isText(fields[0]) && fields.some(isText)) ask("layout", rep.map((x) => x.c));
      if (labelled) groups.forEach((g) => { const cs = [...g.cols.values()]; if (TOTAL_LABEL.test(label(cs[0]))) ask("whole", cs); });
      findMissing();
    }

    /** Rodzaj pola widać w dowolnej jego kolumnie: dalsze grupy bywają puste. */
    function fieldKind(/** @type {string} */ f) {
      return groups.map((g) => (g.cols.has(f) ? info[g.cols.get(f)].kind : "")).find(Boolean) || "";
    }
    function isText(/** @type {string} */ f) { return ["text", "mixed"].includes(fieldKind(f)); }
    function fits(/** @type {string} */ a, /** @type {string} */ b) { return !a || !b || a === b || a === "mixed" || b === "mixed"; }

    /** Wypełnione kolumny spoza grup, które stoją w grupie, tuż obok niej albo mają jej numer. */
    function neighbours(/** @type {Group} */ g) {
      const cs = [...g.cols.values()], lo = Math.min(...cs) - 1, hi = Math.max(...cs) + 1;
      return all.filter((x) => info[x.c].kind && !whole.includes(x.c) && !groups.some((o) => [...o.cols.values()].includes(x.c))
        && ((x.c >= lo && x.c <= hi) || (x.id !== null && x.id === g.id && x.how !== "year")));
    }

    // Grupa bez jednego pola to nic złego, chyba że w niej albo tuż obok stoi obca kolumna, która mogłaby tym polem być.
    function findMissing() {
      groups.forEach((g) => {
        const near = neighbours(g);
        fields.filter((f) => !g.cols.has(f)).forEach((f) => {
          const x = near.find((y) => fits(info[y.c].kind, fieldKind(f)));
          if (x) ask("missing", [x.c], { group: g.id ?? 1, field: f });
        });
      });
      // „Osoba, od, do, Zastępca, od2, do2”: z tej samej strony każdej grupy stoi kolumna tego samego rodzaju, którego grupy nie mają.
      // Tak samo „Osoba, od, do, Osoba2, od2, do”, gdzie przy drugim „do” zabrakło numeru.
      const free = (/** @type {number} */ c) => all[c] && all[c].id === null && info[c].kind && !groups.some((g) => [...g.cols.values()].includes(c))
        && (count.get(all[c].field) > 1 || !fields.some((f) => fits(fieldKind(f), info[c].kind)));
      for (const side of [-1, 1]) {
        const cs = groups.map((g) => (side < 0 ? Math.min(...g.cols.values()) : Math.max(...g.cols.values())) + side).filter(free);
        if (!asks.length && cs.length > 1 && cs.length * 2 >= groups.length && cs.every((c) => fits(info[c].kind, info[cs[0]].kind))) ask("same", cs);
      }
    }

    const plainGroups = () => groups.map((g) => ({ id: g.id, cols: Object.fromEntries(g.cols) }));
    const guess = plainGroups();
    // Pusta kolumna „do7” jest datą, bo „do” jest datą w innych grupach.
    const dates = headers.map((_, c) => c).filter((c) => info[c].kind === "date"
      || (!info[c].kind && groups.some((g) => [...g.cols].some(([f, k]) => k === c && fieldKind(f) === "date"))));
    return { groups: asks.length ? [] : guess, guess, whole: asks.length ? [] : whole, dates, dotted: headers.map((_, c) => c).filter((c) => info[c].dotted), asks };
  }

  return { recognize };
})();
if (typeof module !== "undefined") module.exports = SwbTableStructure;
