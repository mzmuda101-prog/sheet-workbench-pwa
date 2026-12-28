// Oczekiwane pola tabeli po szybkiej odpowiedzi na pytanie o układ, wyliczone z samych nagłówków i opisu w zestawie, bez kodu aplikacji.
// Korzysta z tego report-structure-playwright.js. Pole = lista kolumn, po jednej na grupę, -1 = grupa go nie ma.
const index = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const isCols = (s) => /^([A-Z]{1,2}|-)( ([A-Z]{1,2}|-))*$/.test(s);

/** Opis z zestawu → { fields, asks: [{ kind, cols, field, group }], dates, dotted }. */
function readWant(want) {
  const out = { fields: [], asks: [], dates: [], dotted: [] };
  want.split("; ").forEach((part) => {
    let m;
    if ((m = /^pyta (\S+) ([A-Z ]+?)(?: = (.*) w grupie (\d+))?$/.exec(part))) out.asks.push({ kind: m[1], cols: m[2].split(" ").map(index), field: m[3], group: Number(m[4]) });
    else if ((m = /^daty (.*)$/.exec(part)) && isCols(m[1])) out.dates = m[1].split(" ").map(index);
    else if ((m = /^kropki (.*)$/.exec(part))) out.dotted = m[1].split(" ").map(index);
    else if (!part.startsWith("całość ") && part !== "bez grup") {
      part.split(", ").forEach((f) => {
        const at = f.search(/ ([A-Z]{1,2}|-)( ([A-Z]{1,2}|-))*$/);
        out.fields.push(f.slice(at + 1).split(" ").map((s) => (s === "-" ? -1 : index(s))));
      });
    }
  });
  return out;
}

/** Nagłówek → pole i numer, zapisane tu po swojemu: „Kwota (2)”, „od2”, „Kw1_Plan”, „2024 plan”, „Stan 01.2026”. */
function header(h) {
  const clean = (s) => s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ł/g, "l").replace(/[\s_.:()#-]+/g, " ").trim();
  let m = /^(.*?\p{L}[^\d]*?)[\s_.(#-]*(\d[\d./-]*)\)?$/u.exec(h);
  if (m) return { field: clean(m[1]), no: m[2].split(/\D/).reverse().join("") * 1 };
  m = /^(\p{L}\D*?)[\s_.-]*(\d+)[\s_.:)-]+(\D+)$/u.exec(h);
  if (m) return { field: `${clean(m[1])} ${clean(m[3])}`, no: Number(m[2]) };
  m = /^(\d+)[\s_.:)-]+(\D+)$/u.exec(h);
  if (m) return { field: clean(m[2]), no: Number(m[1]) };
  return { field: clean(h), no: null };
}

/** Pola z nagłówków: numer mówi, która to grupa; przy samych powtórzonych nazwach kolejne wystąpienie. */
function fromHeaders(head) {
  const read = head.map(header);
  const byName = new Map();
  read.forEach((x, c) => { if (x.field) byName.set(x.field, [...(byName.get(x.field) || []), c]); });
  const many = [...byName.values()].filter((l) => l.length > 1);
  const numbers = [...new Set(many.flat().map((c) => read[c].no))].sort((a, b) => (a ?? -1) - (b ?? -1));
  if (numbers.length < 2) return many;
  return many.map((l) => numbers.map((no) => l.find((c) => read[c].no === no) ?? -1));
}

/** Tabele, w których nagłówki nie wystarczą: [pierwszy przycisk, drugi przycisk], wpisane ręcznie z nagłówków. */
const BY_HAND = {
  // „Kwota” za grupami nie jest częścią żadnej z nich.
  "Klient|Osoba|od|do|Osoba_1|od_1|do_1|Osoba_2|od_2|do_2|Kwota|Kwota_1|Kwota_2": ["E.H F.I G.J", "B.E.H C.F.I D.G.J"],
  "Region|Plan|Koszt|Plan2025|Koszt2025|Plan2026|Koszt2026|Kwota1|Uwagi|Kwota": ["D.F E.G", ""],
  "Region|Kw2_Plan|Netto|VAT|Netto 8|VAT 8|Netto 23|VAT 23|Kw2_Plan": ["E.G F.H", ""],
  "Typ|Koniec|Status|Kwota1|Plan|Koszt|Plan8|Koszt8|Plan23|Koszt23|Koniec|Kwota1": ["G.I H.J", ""],
  "Towar|Kwota|Kwota 1|Data 1|Kwota 5|Data 5": ["C.E D.F", ""],
  // Inna nazwa osoby w dalszej grupie.
  "Nr|Osoba|od|do|Osoba2|od2|do2|Opiekun 3|Status": ["B.E.H C.F.- D.G.-", "B.E C.F D.G"],
  "Klient|Osoba|od|do|Długość|Prac. 2|od2|do2|Długość2": ["B.F C.G D.H E.I", "C.G D.H E.I"],
  "Nr|Osoba|od|do|Długość|Prac. 2|od2|do2|Długość2": ["B.F C.G D.H E.I", "C.G D.H E.I"],
  "Data|Osoba 1|od 1|do 1|Oosba 2|od 2|do 2": ["B.E C.F D.G", "C.F D.G"],
  "Data|Osoba 1|od 1|do 1|Pracownik 2|od 2|do 2": ["B.E C.F D.G", "C.F D.G"],
  "Client|Visit 1 Date|Visit 1 Notes|Wizyta 2 Data|Wizyta 2 Uwagi|Visit 3 Date|Visit 3 Notes|Visit 4 Date|Visit 4 Notes": ["B.D.F.H C.E.G.I", "B.F.H C.G.I"],
  "Projekt|Etap 1 data|Etap 1 koszt|Etap 2 data|Etap 2 koszt|Data 3|Koszt 3": ["B.D.F C.E.G", "B.D C.E"],
  // Powtórzone nazwy, a w jednej z grup brakuje pola albo kolejność jest inna.
  "Nr.|Osoba|od|do|Długość|Osoba|od|do|Osoba|od|do|Długość": ["F.I G.J H.K -.L", "B.F.I C.G.J D.H.K E.-.L"],
  "Klient|Data|Kwota|Data|Wpłata|Data|Wpłata": ["B.D.F -.E.G", ""],
  "Osoba 1|Od 1|Do 1|Uwagi|Osoba 2|Od 2|Do 2|Uwagi|Osoba 3|Od 3|Do 3": ["A.E.I B.F.J C.G.K D.H.-", "A.E.I B.F.J C.G.K"],
  "Osoba|od|do|Suma|Osoba2|od2|do2|Kwota2": ["A.E B.F C.G D.- -.H", "A.E B.F C.G"],
  "Faktura|Kwota 1|Termin 1|Kwota|Kwota 2|Termin 2": ["B.E C.F D.-", "B.E C.F"],
  // Pusty nagłówek po rozcaleniu i cyfry rzymskie.
  "Klient|Rata 1||Rata 2||Rata 3|": ["B.D.F C.E.G", ""],
  "Pokój|Koszt||Koszt|": ["B.D C.E", ""],
  "PROJEKT|ETAP I KOSZT|ETAP I DATA|UWAGI I WNIOSKI|ETAP II KOSZT|ETAP II DATA": ["B.E C.F D.-", "B.E C.F"],
};

const rowsToFields = (text) => text.split(" ").filter(Boolean).map((f) => f.split(".").map((s) => (s === "-" ? -1 : index(s))));

/** Pola po szybkiej odpowiedzi: k = 0 pierwszy przycisk, 1 drugi. */
function answered(x, w, k) {
  const hand = BY_HAND[x.head.join("|")];
  if (hand) return rowsToFields(hand[k]);
  const { kind } = w.asks[0];
  if (k === 1 && ["numbers", "years", "layout"].includes(kind)) return []; // „osobne kolumny”
  let fields = fromHeaders(x.head);
  const asks = w.asks.filter((a) => a.kind === kind);
  const cols = asks.flatMap((a) => a.cols);
  // „Netto” obok „Netto 8, Netto 23” i „Koszt” obok „Koszt 2025, Koszt 2026” to suma: „licz razem” jej nie dolicza.
  if (kind === "years" || kind === "numbers") {
    if (fields.every((f) => f.filter((c) => c >= 0).length < 3) || fields.flat().every((c) => c < 0 || header(x.head[c]).no === null)) return fields;
    const all = (c) => x.rows.reduce((sum, r) => sum + (typeof r[c] === "number" ? r[c] : 0), 0);
    const bare = (f) => f.filter((c) => c >= 0 && header(x.head[c]).no === null);
    const rest = (f) => f.filter((c) => c >= 0 && header(x.head[c]).no !== null);
    const total = kind === "years" || fields.some((f) => bare(f).length && all(bare(f)[0]) && all(bare(f)[0]) >= rest(f).reduce((sum, c) => sum + all(c), 0));
    return fields.map((f) => (total ? rest(f) : f)).filter((f) => f.length > 1);
  }
  if (kind === "layout" || (k === 1 && ["same", "whole"].includes(kind))) return fields;
  if (kind === "same") {
    const mine = fields.filter((f) => f.some((c) => cols.includes(c)));
    return [...fields.filter((f) => !mine.includes(f)), mine[0].map((_, g) => Math.max(...mine.map((f) => f[g])))];
  }
  // „Całość” i „licz osobno”: pytane kolumny są poza grupami.
  fields = fields.map((f) => f.map((c) => (cols.includes(c) ? -1 : c))).filter((f) => f.some((c) => c >= 0));
  if (kind === "whole" || k === 1) return fields;
  const groups = Math.max(...fields.map((f) => f.length));
  if (kind === "missing") {
    // Pole i grupę podaje opis w zestawie („K = do w grupie 3”).
    asks.forEach((a) => {
      const f = fields.find((l) => l.some((c) => c >= 0 && header(x.head[c]).field === a.field.replace("|", " ")));
      const shift = fields.every((l) => l[0] < 0) && a.group < groups ? 1 : 0; // nagłówek bez numeru zajmował miejsce przed grupą 1
      f[a.group - 1 + shift] = a.cols[0];
    });
    return fields;
  }
  // „place”: grupa z numeru, a bez numeru ta, za którą kolumna stoi.
  cols.forEach((c) => {
    const { no } = header(x.head[c]);
    const starts = Array.from({ length: groups }, (_, g) => Math.min(...fields.map((f) => f[g]).filter((v) => v >= 0)));
    const g = no ? no - 1 : Math.max(0, starts.filter((v) => v < c).length - 1);
    const name = fields.find((f) => (f[g] ?? -1) < 0 && f.some((v) => v >= 0 && header(x.head[v]).field === header(x.head[c]).field));
    if (name) name[g] = c;
    else fields.push(Array.from({ length: Math.max(groups, g + 1) }, (_, i) => (i === g ? c : -1)));
  });
  return fields;
}

module.exports = { readWant, answered };
