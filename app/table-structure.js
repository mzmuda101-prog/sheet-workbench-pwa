// @ts-check
// table-structure.js — jedno rozpoznanie budowy tabeli: które kolumny to powtarzające się grupy (od, od2, od3…),
// które dotyczą całego wiersza i które to daty. Czysta funkcja bez DOM, test: scripts/table-structure-test.js.
//
// Zasada: grupy wychodzą bez pytania tylko wtedy, gdy każda kolumna z numerem albo powtórzoną nazwą ma pewne miejsce
// (grupa albo cały wiersz), a między grupami nie stoi obca kolumna. Pilnuje tego jeden bilans kolumn na końcu, więc układ,
// którego funkcja nie zna, kończy się pytaniem (asks), a kolumny zostają osobno. Kolumna z numerem, którego nie ma obok innego
// numeru („Telefon 1”, „Kwota2” tylko w grupie 2), poza grupami zostaje osobno. Kolumna bez nagłówka i bez danych się nie liczy.
// O grupach decydują nagłówki. Rodzaj danych (data, liczba, tekst) tylko odrzuca kolumnę, która na pewno nie jest brakującym
// polem („Uwagi” to nie „do”), a wartości mogą tylko dołożyć pytanie „całość czy pierwsza grupa” (canDouble).
// Korzystają z tego Raport, panel „Podsumowanie miesięczne” i PDF, zawsze przez swbStructure() w analysis.js.
//
// Wynik:
//   groups  [{ id, cols: { pole: kolumna } }], puste, gdy trzeba zapytać,
//   guess   te same grupy, zanim padnie odpowiedź (pusty numer = kolumny bez numeru),
//   whole   kolumny całego wiersza obok swoich części („Kwota” przy „Kwota_1, Kwota_2”),
//   rows    guess jako tabela liczb: wiersz = grupa, pozycja = pole, wartość = kolumna albo -1 (tak zapisuje się też odpowiedź),
//   choices dwie najczęstsze odpowiedzi na pierwsze pytanie, w tym samym zapisie (null, gdy nie ma o co pytać),
//   series  kolumny poza grupami, które różni tylko numer („Kw1_Kwota, Kw2_Kwota”), bez lat,
//   near    kolumny z numerem którejś grupy, które do niej nie weszły („Telefon 1”),
//   dates   kolumny z datami,
//   dotted  kolumny typu „1.2.24” albo „04.01.20”: daty, numery wersji albo konta, liczone jako tekst,
//   asks    [{ kind, cols, group?, field? }], rodzaje:
//     whole    cols to całość czy pierwsza grupa,
//     missing  cols[0] to brakujące pole `field` grupy `group`,
//     same     cols to różne nazwy jednego pola,
//     place    cols nie mają pewnego miejsca: do której grupy należą, czy do całego wiersza,
//     numbers  numery w nagłówkach nie idą po kolei („Netto 8, Netto 23”): grupy czy osobne kolumny,
//     years    kolumny z latami albo miesiącami: razem czy osobno,
//     layout   grupy są nierówne, przeplecione albo różnią się tylko etykietą („Zakup”, „Sprzedaż”).
const SwbTableStructure = (() => {
  /** @typedef {{ c: number, field: string, id: number | null, how: string }} Column */
  /** @typedef {{ id: number | null, cols: Map<string, number> }} Group */
  /** @typedef {{ kind: string, cols: number[], group?: number, field?: string }} Ask */

  const MOST = 0.6; // tyle wypełnionych komórek musi być datą, żeby kolumna była kolumną dat
  const SURE = 0.8; // w tylu wierszach pierwsza liczba musi pokrywać resztę, żeby mogła być ich sumą (reszta to nadpłaty i błędy)
  const FEW = 3; // mniej wierszy z dalszą grupą to dopiero początek drugiego cyklu, chyba że to połowa tabeli
  const WHO = /\b(imie|nazwisko|osoba|pracownik|kto|opiekun|uzytkownik|person|employee|user|assignee)\b/;
  const ROMAN = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X"];

  const raised = (/** @type {string} */ text) => text.replace(/\d/g, (d) => "⁰¹²³⁴⁵⁶⁷⁸⁹"[Number(d)]); // cyfra, której readHeader nie weźmie za numer
  const fieldOf = (/** @type {string} */ text) => text.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ł/g, "l").replace(/[\s_.:-]+/g, " ").trim();

  // Aplikacja dopisuje „ (2)”, „ (3)” tylko do powtórzonej nazwy (makeHeadersUnique). Każda inna liczba w nawiasie jest z pliku.
  function ownNames(/** @type {unknown[]} */ headers) {
    const texts = headers.map((h) => String(h ?? "").trim());
    const seen = new Map();
    return texts.map((text) => {
      const m = /^(.*) \((\d+)\)$/.exec(text);
      const name = m && seen.get(m[1]) === Number(m[2]) - 1 && !texts.includes(`${m[1]} (1)`) ? m[1] : text;
      seen.set(name, (seen.get(name) || 0) + 1);
      return name;
    }).map((name, _, all) => (all.some((x) => /(?<![\p{L}\d])(m|CO)1(?![\p{L}\d])/iu.test(x)) ? name
      // Cyfra w „Powierzchnia m2” i „Emisja CO2” to jednostka, a nie numer grupy, chyba że w tabeli jest też „m1”.
      : name.replace(/(?<=[^\p{L}\d])[cdkm]?m[23](?![\p{L}\d])|(?<![\p{L}\d])CO2(?![\p{L}\d])/gu, raised)));
  }

  /** @returns {Column} */
  function readHeader(/** @type {string} */ name, /** @type {number} */ c) {
    if (/^(kolumna|column) ?\d+$/i.test(name)) return { c, field: "", id: null, how: "" }; // pusty nagłówek
    // W „Dawka 1 (500mg)” numerem jest tylko 1, więc cyfry jednostki zapisujemy jako ⁵⁰⁰.
    const unit = /\([^)]*\p{L}[^)]*\)/gu;
    if (/\d/.test(name.replace(unit, ""))) name = name.replace(unit, raised);
    const text = /\d/.test(name) ? name : name.replace(/(?<=^|[\s_])[IVX]+(?=$|[\s_.])/, (r) => (ROMAN.includes(r) ? String(ROMAN.indexOf(r)) : r)); // „Etap II koszt”
    const year = (/** @type {string} */ field, /** @type {string} */ period) => {
      const [y, month = 0] = period.split(/[./-]/).map(Number).sort((a, b) => b - a);
      return { c, field: fieldOf(field), id: y * 100 + month, how: "year" };
    };
    let m = /^(.*\p{L}.*?)[\s_.(-]*(?<!\d)((?:(?:0?[1-9]|1[0-2])[./-])?(?:19|20)\d\d|(?:19|20)\d\d-(?:0[1-9]|1[0-2]))\)?$/u.exec(text);
    if (m) return year(m[1], m[2]);
    m = /^((?:19|20)\d\d)[\s_.-]+(.*\p{L}.*)$/u.exec(text);
    if (m) return year(m[2], m[1]);
    m = /^(.*\p{L}\D*?)[\s_.#(-]*(\d{1,3})\)?$/u.exec(text);
    if (m) return { c, field: fieldOf(m[1]), id: Number(m[2]), how: "end" };
    m = /^(\p{L}\D*?)[\s_.#(-]*(\d{1,3})[\s_.:)-]+(\D+)$/u.exec(text);
    if (m) return { c, field: `${fieldOf(m[1])}|${fieldOf(m[3])}`, id: Number(m[2]), how: "middle" };
    m = /^(\d{1,2})[\s_.:)-]+(\p{L}.*)$/u.exec(text);
    if (m) return { c, field: `|${fieldOf(m[2])}`, id: Number(m[1]), how: "start" };
    return { c, field: fieldOf(text), id: null, how: "" };
  }

  // Tekst jako data: "sure" = nic innego to nie jest (rok czterocyfrowy, „03-Jan-26”), "maybe" = „1.2.24” albo „04.01.20”.
  function textDate(/** @type {string} */ v) {
    if (/^\d{1,2}([-. /]\p{L}{3,12}\.?[-. /]\d{4}|-\p{L}{3}-\d\d)$/u.test(v)) return "sure";
    const iso = /^(\d{4})-(\d\d)-(\d\d)$/.exec(v);
    const m = iso ? [v, iso[3], iso[2], iso[1]] : /^(\d{1,2})[./-](\d{1,2})[./-](\d{4}|\d\d)$/.exec(v);
    if (!m) return "";
    const a = Number(m[1]), b = Number(m[2]);
    if (!a || !b || a > 31 || b > 31 || (a > 12 && b > 12)) return "";
    if (m[3].length === 4) return "sure";
    return v.includes(".") && b <= 12 ? "maybe" : "";
  }

  // Rodzaj kolumny: date, number, text (nic nie zaczyna się cyfrą), mixed („2 dni”, „8:00”) albo "" (pusta).
  function readColumn(/** @type {unknown[][]} */ rows, /** @type {number} */ c, /** @type {(v: unknown, c: number) => boolean} */ isDate) {
    let n = 0, sure = 0, maybe = 0, number = 0, digits = 0;
    for (const row of rows) {
      const v = row[c];
      if (v === null || v === undefined || v === "") continue;
      n++;
      if (isDate(v, c)) { sure++; continue; }
      if (typeof v === "number") { number++; continue; }
      const text = String(v).trim();
      const d = textDate(text);
      if (d === "sure") sure++; else if (d) maybe++;
      if (/^\W?\d/.test(text)) digits++;
    }
    // Jedna pewna data w kolumnie mówi, że reszta („12.11.26”) też nie jest numerem wersji.
    const dates = sure ? sure + maybe : 0;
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
    const names = ownNames(headers);
    const info = headers.map((_, c) => readColumn(rows, c, isDate));
    /** @type {Ask[]} */
    const asks = [];
    const ask = (/** @type {string} */ kind, /** @type {Column[] | number[]} */ list, more = {}) => {
      const cols = list.map((x) => (typeof x === "number" ? x : x.c)).sort((a, b) => a - b);
      if (!asks.some((a) => a.kind === kind && a.cols.join() === cols.join())) asks.push({ kind, cols, ...more });
    };
    const fieldsOf = (/** @type {Column[]} */ list) => [...new Set(list.map((x) => x.field))];

    // Numer jest numerem grupy tylko wtedy, gdy to samo pole stoi też z innym numerem albo bez numeru. „Telefon 1”, „Powierzchnia m2”
    // i „IMIĘ I NAZWISKO” to zwykłe kolumny. „Etap data” obok „Etap 1 data” to to samo pole bez numeru.
    const full = names.map(fieldOf);
    const raw = names.map(readHeader);
    const spoken = (/** @type {Column} */ x) => x.field.replace("|", " ").trim();
    const numbers = raw.filter((x) => x.id !== null && raw.some((y) => (y.field === x.field ? y.id !== x.id : full[y.c] === spoken(x))));
    const withNumber = new Map(numbers.map((x) => [spoken(x), x.field]));
    let all = raw.map((x) => (!x.field || numbers.includes(x) ? x : { c: x.c, field: withNumber.get(full[x.c]) ?? full[x.c], id: null, how: "" }));
    const repeated = (/** @type {Column[]} */ list) => {
      const count = new Map();
      list.forEach((x) => count.set(x.field, (count.get(x.field) || 0) + 1));
      return list.filter((x) => x.field && count.get(x.field) > 1);
    };
    // „Budżet 2025, Budżet 2026” to jedno pole na dwa lata, więc zwykłe osobne kolumny. Rok nie jest też numerem grupy.
    if (fieldsOf(repeated(all).filter((x) => x.how === "year")).length < 2) {
      all = all.map((x) => (x.how === "year" ? { ...x, field: full[x.c], id: null, how: "" } : x));
    }
    const marked = new Set(repeated(all).map((x) => x.c));

    // „Telefon 1, Telefon 2, Adres 1, Adres 2”: pole stoi obok siebie samego, a nie obok innego pola o tym samym numerze,
    // więc to zwykłe kolumny, nie grupy.
    let rep = repeated(all);
    const next = (/** @type {Column} */ x, /** @type {(y: Column) => boolean} */ test) => rep.some((y) => Math.abs(y.c - x.c) === 1 && test(y));
    const series = fieldsOf(rep).length < 2 ? [] : fieldsOf(rep).filter((f) => {
      const own = rep.filter((x) => x.field === f);
      const beside = rep.filter((x, i) => i && x.field === f && rep[i - 1].field === f).length;
      return beside * 2 >= own.length && !own.every((x) => next(x, (y) => y.field !== f && y.id === x.id));
    });
    rep = rep.filter((x) => !series.includes(x.field));

    // „Rata 1, Data, Kwota, Rata 2, Data, Kwota”: pole bez numerów bierze numer od sąsiada, gdy wychodzi po jednym na grupę.
    // Tak samo kolumny z pustym nagłówkiem (po rozcaleniu), ale o nie pytamy zawsze.
    const numbered = rep.filter((x) => rep.some((y) => y.field === x.field && y.id !== null));
    const plain = rep.filter((x) => !numbered.includes(x));
    const blank = all.filter((x) => !x.field && info[x.c].kind);
    if (fieldsOf(rep).length === 1 && blank.length > 1) plain.push(...blank);
    const lent = fieldsOf(plain).flatMap((f) => {
      const own = plain.filter((x) => x.field === f);
      const left = own.map((x) => numbered.filter((y) => y.c < x.c).pop()?.id);
      const right = own.map((x) => numbered.find((y) => y.c > x.c)?.id);
      const all1 = (/** @type {(number | null | undefined)[]} */ ids) => !ids.includes(undefined) && new Set(ids).size === ids.length;
      const full = (/** @type {(number | null | undefined)[]} */ ids) => all1(ids) && ids.length === new Set(numbered.map((x) => x.id)).size;
      const ids = full(left) || (all1(left) && left.join() === right.join()) ? left : full(right) ? right : null;
      return ids ? own.map((x, i) => ({ ...x, id: ids[i] })) : [];
    });
    const byNumbers = fieldsOf([...numbered, ...lent]).length > 1;
    rep = (byNumbers ? [...numbered, ...lent] : plain).sort((a, b) => a.c - b.c);
    const fields = fieldsOf(rep);
    /** @type {Group[]} */
    let groups = [];
    /** @type {number[]} */
    let whole = [];
    /** @type {Group | null} */
    let opening = null; // pierwsza grupa, której ani numer, ani etykieta nie odróżnia od całości
    if (fields.length > 1) {
      if (byNumbers) byNumber(); else bySameNames();
      if (groups.length && fields.includes("")) ask("layout", rep);
      if (groups.length && !asks.length) checkLabels();
      if (groups.length && !asks.length) findPlaces();
      if (opening && !asks.length && canDouble()) ask("whole", [...opening.cols.values()]);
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
      const bare = groups[0].id === null ? groups[0].cols : new Map();
      if (rep.some((x) => x.how === "year")) ask("years", rep);
      else if (bare.size) {
        // Kolumna bez numeru dotyczy całego wiersza, gdy stoi sama przed grupami, a każda grupa ma swoją. Kilka takich kolumn to
        // pierwsza grupa, gdy numery idą od 2 i stoją przed nimi.
        const [f] = bare.keys();
        const lacking = bare.size === 1 && groups.find((g) => g.id !== null && !g.cols.has(f));
        const before = Math.max(...bare.values()) < Math.min(...rep.filter((x) => x.id !== null).map((x) => x.c));
        if (nums[0] === 1 && lacking) ask("missing", [bare.get(f)], { group: lacking.id, field: f });
        else if (nums[0] === 1 && bare.size === 1) {
          if (before) whole = [...bare.values()];
          groups.shift();
        } else if (nums[0] === 1 || (nums[0] === 2 && (bare.size === 1 || !before))) ask("whole", [...bare.values()]);
        else opening = groups[0];
      }
      const first = groups[0].id === null ? 2 : 1;
      const gaps = nums[nums.length - 1] - first + 1 - nums.length;
      // Jeden brakujący numer w środku to usunięta grupa (Osoba, Osoba2, Osoba4). Inne numery bywają stawkami, progami albo jednostkami.
      if (!asks.length && (nums[0] < first || (first === 1 && nums[0] > 1) || gaps > 1 || (gaps === 1 && groups.length < 3))) ask("numbers", rep.filter((x) => !whole.includes(x.c)));
      if (asks.length) return;
      groups.forEach((g) => {
        const cs = [...g.cols.values()], lo = Math.min(...cs), hi = Math.max(...cs);
        if (rep.some((x) => x.c > lo && x.c < hi && !cs.includes(x.c))) ask("layout", cs);
      });
      // Dwa pola, które nigdy nie stoją w jednej grupie: jedno pole pod dwiema nazwami (Osoba…Osoba3, Prac. 4) albo dwie różne serie.
      fields.forEach((a, i) => fields.slice(i + 1).forEach((b) => {
        if (groups.some((g) => g.cols.has(a) && g.cols.has(b))) return;
        if (fits(fieldKind(a), fieldKind(b))) ask("same", rep.filter((x) => x.field === a || x.field === b)); else ask("layout", rep);
      }));
      if (!asks.length) findMissing();
    }

    function bySameNames() {
      const runs = rep.map((x) => label(x.c)).filter((l, i, list) => l !== list[i - 1]);
      const labelled = runs.length > 1 && new Set(runs).size === runs.length;
      let last = -1;
      rep.forEach((x, i) => {
        const pos = fields.indexOf(x.field);
        if (!i || pos <= last || (labelled && label(x.c) !== label(rep[i - 1].c))) groups.push({ id: groups.length + 1, cols: new Map() });
        groups[groups.length - 1].cols.set(x.field, x.c);
        last = pos;
      });
      const inside = (/** @type {Group} */ g) => { const [lo, hi] = edges(g); return all.filter((x) => x.c > lo && x.c < hi && exists(x)).length - g.cols.size; };
      if (groups.filter((g) => g.cols.size > 1 && !inside(g)).length < 2) {
        // „Data, Klient, Cena, Data, Uwagi, Cena” to zwykła tabela; przy trzech polach w grupie jedna obca kolumna to już wątpliwość.
        if (groups.every((g) => g.cols.size > 2 * inside(g))) ask("layout", rep);
        else groups = [];
        return;
      }
      const complete = groups.filter((g) => g.cols.size === fields.length);
      // Dwie sąsiednie grupy bez wspólnego pola to raczej jedna z zamienioną kolejnością kolumn.
      const split = groups.some((g, i) => i && ![...g.cols.keys()].some((f) => groups[i - 1].cols.has(f)));
      if (complete.length * 2 < groups.length || split || groups.some((g) => g.cols.size === 1)) ask("layout", rep);
      // „od, do, Osoba, od, do, Osoba, od, do”: grupa może zaczynać się od „od” albo od „Osoba”.
      else if (!labelled && groups[groups.length - 1].cols.size < fields.length && !isText(fields[0]) && fields.some(isText)) ask("layout", rep);
      else opening = groups[0];
      findMissing();
    }

    // Etykiety „Wpłata 1, Wpłata 2” nad grupami mówią, że to kolejne części. Grupa bez numeru obok nich to raczej całość, a same
    // słowa („Zakup, Sprzedaż”, „Razem, Styczeń”) nie mówią, czy grupy wolno łączyć.
    function checkLabels() {
      const texts = groups.map((g) => [...new Set([...g.cols.values()].map(label).filter(Boolean))].join(" "));
      if (new Set(texts).size < 2) return;
      const heads = texts.map((l) => readHeader(l.replace(/^\d+$/, "nr $&"), 0));
      const other = groups.filter((_, i) => heads[i].id === null);
      if (heads.some((h) => h.how === "year")) ask("years", rep);
      else if (other.length && other.length < groups.length) ask("whole", other.flatMap((g) => [...g.cols.values()]));
      else if (other.length || heads.some((h, i) => h.id !== i + 1 || h.field !== heads[0].field)) ask("layout", rep);
      else opening = null;
    }

    // Kolumny grupy z jej obiema krawędziami: pierwsza kolumna przed grupą i pierwsza za nią.
    function edges(/** @type {Group} */ g) {
      const cs = [...g.cols.values()];
      return [Math.min(...cs) - 1, Math.max(...cs) + 1];
    }
    function label(/** @type {number} */ c) { return String(labels[c] ?? "").trim(); }
    /** Kolumna bez nagłówka i bez danych się nie liczy. Pusta z nagłówkiem („Prac. 3” w szablonie) tak. */
    function exists(/** @type {Column} */ x) { return x.field || info[x.c].kind; }
    function placed(/** @type {number} */ c) { return whole.includes(c) || groups.some((g) => [...g.cols.values()].includes(c)); }
    /** Rodzaj pola widać w dowolnej jego kolumnie: dalsze grupy bywają puste. */
    function fieldKind(/** @type {string} */ f) {
      return groups.map((g) => (g.cols.has(f) ? info[g.cols.get(f)].kind : "")).find(Boolean) || "";
    }
    function isText(/** @type {string} */ f) { return ["text", "mixed"].includes(fieldKind(f)); }
    function fits(/** @type {string} */ a, /** @type {string} */ b) { return !a || !b || a === b || a === "mixed" || b === "mixed"; }
    // Pierwsza para „Data, Kwota” przy „Data 2, Kwota 2, Data 3, Kwota 3” bywa całą fakturą. Pytamy, gdy choć jedna jej liczba
    // pokrywa resztę razem. Inna osoba w dalszej grupie mówi, że to osobny wpis. Status albo opis
    // tego nie mówi, bo całość i jej części też miewają różne.
    function canDouble() {
      const others = groups.filter((g) => g !== opening);
      const differ = (/** @type {string} */ f) => {
        const both = rows.flatMap((r) => others.filter((g) => g.cols.has(f)).map((g) => [r[opening.cols.get(f)], r[g.cols.get(f)]])).filter(([a, b]) => a && b);
        return both.length > 0 && both.filter(([a, b]) => a !== b).length * 2 >= both.length;
      };
      if (fields.some((f) => WHO.test(f) && fieldKind(f) === "text" && opening.cols.has(f) && differ(f))) return false;
      return fields.some((f) => {
        if (fieldKind(f) !== "number" || !opening.cols.has(f)) return false;
        const rest = others.filter((g) => g.cols.has(f)).map((g) => g.cols.get(f));
        const num = (/** @type {unknown} */ v) => (typeof v === "number" ? v : 0);
        const pairs = rows.map((r) => [num(r[opening.cols.get(f)]), rest.reduce((sum, c) => sum + num(r[c]), 0)]).filter(([, b]) => b);
        if (!pairs.length || (pairs.length < FEW && pairs.length * 2 < rows.filter((r) => num(r[opening.cols.get(f)])).length)) return false;
        return pairs.filter(([a, b]) => Math.abs(a) < Math.abs(b)).length <= pairs.length * (1 - SURE);
      });
    }

    // Grupa bez jednego pola to nic złego, chyba że w niej, tuż obok albo z jej numerem stoi obca kolumna, która mogłaby nim być.
    function findMissing() {
      groups.forEach((g) => {
        const [lo, hi] = edges(g);
        const near = all.filter((x) => exists(x) && !placed(x.c) && ((x.c >= lo && x.c <= hi) || (x.id !== null && x.id === g.id)));
        fields.filter((f) => !g.cols.has(f)).forEach((f) => {
          const x = near.find((y) => fits(info[y.c].kind, fieldKind(f)));
          if (x) ask("missing", [x], { group: g.id ?? 1, field: f });
        });
      });
    }

    // Bilans: kolumna z numerem albo powtórzoną nazwą, której nikt nie przydzielił, i obca kolumna między grupami.
    function findPlaces() {
      const lo = Math.min(...groups.map((g) => edges(g)[0])), hi = Math.max(...groups.map((g) => edges(g)[1]));
      const next = groups[groups.length - 1].id + 1; // „Data 3, Koszt 3” za dwiema grupami to pewnie trzecia
      // „Gwarancja 2” dopisana za „Koszt 2” ma numer ostatniej grupy, ale pierwsza takiego pola nie ma.
      const last = groups.find((g) => edges(g)[1] === hi).id;
      const added = (/** @type {number} */ c) => byNumbers && c >= hi && last !== null && raw.slice(hi, c + 1).every((y) => y.id === last);
      const lost = all.filter((x) => exists(x) && !placed(x.c) && (marked.has(x.c) || raw[x.c].id === next || (x.c > lo && x.c < hi) || added(x.c)));
      if (lost.length) ask("place", lost);
    }

    const guess = groups.map((g) => ({ id: g.id, cols: Object.fromEntries(g.cols) }));
    // Pusta kolumna „do7” jest datą, bo „do” jest datą w innych grupach.
    const dates = headers.map((_, c) => c).filter((c) => info[c].kind === "date"
      || (!info[c].kind && groups.some((g) => [...g.cols].some(([f, k]) => k === c && fieldKind(f) === "date"))));
    const table = groups.map((g) => fields.map((f) => g.cols.get(f) ?? -1));
    const held = new Set([...table.flat(), ...asks.flatMap((a) => a.cols)]);
    const loose = raw.filter((x) => x.field && x.id !== null && x.how !== "year" && !held.has(x.c));
    const alike = fieldsOf(loose).map((f) => loose.filter((x) => x.field === f)).filter((l) => new Set(l.map((x) => x.id)).size > 1).map((l) => l.map((x) => x.c));

    // Szybkie odpowiedzi na pierwsze pytanie: [kolumny należą do grup, kolumny zostają osobno]. „Całość” to zostawienie osobno.
    function answers() {
      if (!asks.length) return null;
      const { kind } = asks[0];
      // „Osoba, Uwagi, od, do” po „Osoba, od, do, Uwagi”: dwie sąsiednie części bez wspólnego pola to jedna grupa.
      if (kind === "layout" && !byNumbers) {
        return [table.reduce((/** @type {number[][]} */ out, g) => {
          const prev = out[out.length - 1];
          if (prev?.every((c, f) => c < 0 || g[f] < 0)) out[out.length - 1] = prev.map((c, f) => Math.max(c, g[f]));
          else out.push(g);
          return out;
        }, []), []];
      }
      if (["numbers", "years", "layout"].includes(kind)) {
        // „Netto” obok „Netto 8, Netto 23” i „Koszt” obok „Koszt 2025, Koszt 2026” to pewnie suma, więc „licz razem” jej nie dolicza.
        opening = groups[0];
        const total = kind !== "layout" && opening.id === null && groups.length > 2 && (kind === "years" || (canDouble() && [...opening.cols.keys()].every((f) => fieldKind(f) === "number")));
        return [total ? table.slice(1) : table, []];
      }
      const mine = asks.filter((a) => a.kind === kind);
      const asked = mine.flatMap((a) => a.cols);
      const without = table.map((g) => g.map((c) => (kind !== "same" && asked.includes(c) ? -1 : c)));
      if (kind === "whole") return [without, table];
      let filled = (kind === "same" ? table : without).map((g) => g.slice());
      if (kind === "same") {
        mine.forEach((a) => {
          const [keep, drop] = fields.map((_, i) => i).filter((i) => filled.some((g) => a.cols.includes(g[i])));
          if (drop !== undefined) filled.forEach((g) => { if (g[keep] < 0) { g[keep] = g[drop]; g[drop] = -1; } });
        });
      } else if (kind === "missing") mine.forEach((a) => { filled[Math.max(groups.findIndex((g) => g.id === a.group), 0)][fields.indexOf(a.field)] = a.cols[0]; });
      else {
        // Kolumna idzie do grupy ze swoim numerem, choćby nowej, a bez numeru do grupy, za którą stoi.
        const ids = groups.map((g) => g.id);
        asked.forEach((c) => {
          const { id } = raw[c];
          if (id === null || ids.includes(id) || ids.every((x) => x === null)) return;
          const at = ids.filter((x) => (x ?? 0) < id).length;
          ids.splice(at, 0, id);
          without.splice(at, 0, fields.map(() => -1));
        });
        const adds = asked.map((c) => ({ c, to: ids.includes(raw[c].id ?? NaN) ? ids.indexOf(raw[c].id) : Math.max(0, without.findLastIndex((g) => g.some((x) => x >= 0 && x < c))) }));
        // „Osoba, od, do, Prac. 2, od2, do2”: gdy grupę 2 otwiera „Prac. 2”, to w grupie 1 na tym samym miejscu stoi „Osoba”.
        const opener = (/** @type {number[]} */ g) => Math.min(...g.filter((c) => c >= 0)) - 1;
        const words = (/** @type {number} */ c) => names[c] && info[c].kind === "text" && !placed(c);
        if (adds.some(({ c, to }) => opener(without[to]) === c && words(c))) {
          without.forEach((g, to) => { const c = opener(g); if (Number.isFinite(c) && c >= 0 && words(c) && !asked.includes(c)) adds.push({ c, to }); });
        }
        const to = adds.find((x) => x.c === asks[0].cols[0])?.to ?? 0;
        asks[0].group = ids[to] ?? to + 1; // numer z nagłówka: po grupach 1, 2 i 4 trzecia to „grupa 4”
        filled = arrange(headers, info.map((x) => x.kind), without, adds);
      }
      return [filled, without];
    }
    return { groups: asks.length ? [] : guess, guess, rows: table, choices: answers(), series: alike, near: raw.filter((x) => x.id !== null && !held.has(x.c) && groups.some((g) => g.id === x.id)).map((x) => x.c), whole: asks.length ? [] : whole, dates, dotted: headers.map((_, c) => c).filter((c) => info[c].dotted), asks };
  }

  /**
   * Dołóż kolumny do grup: do pola o tej samej nazwie, tekst („Prac. 3” przy „Osoba, Osoba2”) do pola tekstowego, którego grupa nie ma,
   * a w nowej grupie („Data 3, Koszt 3” za „Etap 1 data, Etap 1 koszt…”) po kolei do pól tego samego rodzaju. Każda inna to osobne
   * pole, bo „Zaliczka3” to nie brakująca „Długość”.
   * @param {unknown[]} headers @param {string[]} kinds rodzaj każdej kolumny @param {number[][]} base @param {{ c: number, to: number }[]} adds
   */
  function arrange(headers, kinds, base, adds) {
    const names = ownNames(headers).map((h, c) => readHeader(h, c).field);
    const table = base.map((g) => g.slice());
    const fresh = (/** @type {number} */ to) => !base[to]?.some((c) => c >= 0);
    adds.slice().sort((a, b) => a.c - b.c).forEach(({ c, to }) => {
      while (table.length <= to) table.push((table[0] || []).map(() => -1));
      const free = table[0].map((_, f) => f).filter((f) => table[to][f] < 0);
      const members = (/** @type {number} */ f) => table.map((g) => g[f]).filter((x) => x >= 0);
      const named = (/** @type {number} */ f, /** @type {number} */ c) => members(f).some((x) => names[x] === names[c]);
      // Pole, które ma dostać inna dokładana kolumna, bo ma jego nazwę, na nią czeka.
      const alike = free.filter((i) => kinds[c] && members(i).some((x) => kinds[x] === kinds[c]) && !adds.some((a) => a.to === to && a.c !== c && named(i, a.c)));
      const f = free.find((i) => named(i, c)) ?? (["text", "mixed"].includes(kinds[c]) || fresh(to) ? alike[0] : undefined);
      if (f !== undefined) table[to][f] = c;
      else table.forEach((g, i) => g.push(i === to ? c : -1));
    });
    // Pole bez żadnej kolumny znika, a reszta stoi w kolejności z tabeli.
    const first = (/** @type {number} */ f) => Math.min(...table.map((g) => g[f]).filter((c) => c >= 0));
    const order = (table[0] || []).map((_, f) => f).filter((f) => first(f) < Infinity).sort((a, b) => first(a) - first(b));
    return table.map((g) => order.map((f) => g[f]));
  }

  return { recognize, arrange };
})();
if (typeof module !== "undefined") module.exports = SwbTableStructure;
