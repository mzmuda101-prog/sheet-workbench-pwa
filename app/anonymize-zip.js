// @ts-check
// anonymize-zip.js — etap 2 anonimizacji: ślady danych POZA komórkami i test szczelności.
//
// Plik .xlsx trzyma kopie danych w wielu miejscach: zapamiętane wyniki formuł, stare teksty
// w sharedStrings (po podmianie komórki tekst zostaje w tabeli napisów), pamięć wykresów
// (c:strCache), pamięć tabel przestawnych, listy walidacji, hiperłącza (mailto:), notatki
// i ich autorzy, nagłówki/stopki wydruku, właściwości pliku (autor, firma), ścieżka do pliku
// (x15ac:absPath). swbAnonCleanZip przepisuje je tą samą sesją (spójnie z komórkami),
// a na końcu szuka oryginałów we WSZYSTKICH częściach pliku i zwraca raport.
//
// Kontrola śladów (swbAnonLocateLeaks) nie ufa czyszczeniu. Każda część trafia do jednej z grup: przeczytana w całości
// albo zgłoszona uwagą (obrazy, makra, nieznane pliki binarne). Nowe miejsce w pliku jest więc sprawdzane bez zmian w kodzie,
// a wyjątkiem są tylko nazwy (arkusze, zakresy, tabele, kolumny), które raport pokazuje osobno.
//
// Ten sam plik można zapisać różnie (apostrofy, <a></a>, spacje, UTF-16, prefiksy). Dlatego przed czyszczeniem swbAnonNormalizeZip
// sprowadza części do jednego zapisu (swbAnonCanonXml) — tego samego, który czyta kontrola. Wzorce niżej zakładają ten zapis.
// Tak samo szukana dana i przeszukiwany tekst przechodzą przez jedno swbAnonPlain.
//
// Używa pomocników z xlsx-patch.js (globalne): parseRelsList, resolvePartPath, relsRemove,
// removeLegacyDrawing, ctRemoveOverride, zipWriteUtf8Xml, forceRecalcOnLoad, dropCalcChain,
// resolveSheetPaths, escapeXmlText, sanitizeXmlText, decodeXmlEntitiesSimple.

const SWB_ANON_ZIP_DEFAULTS = {
  metadata: true, // autor, ostatnio zmodyfikowane, firma, menedżer, tytuł…, ścieżka pliku
  notes: "anonymize", // "anonymize" | "remove" | "keep"
  headersFooters: "anonymize", // "anonymize" | "clear" | "keep"
  formulaCache: true, // przepisz/wyczyść zapamiętane wyniki formuł (Excel przeliczy przy otwarciu)
  charts: true, // pamięć wykresów i teksty w rysunkach
  pivots: true, // pamięć tabel przestawnych (+ odświeżenie przy otwarciu)
  links: true, // hiperłącza, listy walidacji, stałe w formułach i nazwach
  sharedStrings: true, // nieużywane już teksty z tabeli napisów
};

// skróty HTML z pól tekstowych VML; w zwykłym XML ich nie ma
const SWB_ANON_HTML = { nbsp: "\u00a0", shy: "\u00ad", ndash: "\u2013", mdash: "\u2014", oacute: "ó", Oacute: "Ó" };
function swbAnonDecode(s) {
  const char = (all, code) => (code <= 0x10ffff ? String.fromCodePoint(code) : all); // błędny kod w jednej części nie może przerwać czyszczenia
  return decodeXmlEntitiesSimple(String(s).replace(/&#x([0-9a-f]+);/gi, (m, h) => char(m, parseInt(h, 16))).replace(/&#(\d+);/g, (m, d) => char(m, +d)).replace(/&(nbsp|shy|[nm]dash|[oO]acute);/g, (m, n) => SWB_ANON_HTML[n]));
}
function swbAnonEncodeText(s) {
  return escapeXmlText(sanitizeXmlText(s));
}
function swbAnonEncodeAttr(s) {
  return swbAnonEncodeText(s).replace(/"/g, "&quot;").replace(/\r/g, "&#13;").replace(/\n/g, "&#10;"); // goły znak nowej linii czyta się w atrybucie jak spacja
}

// Przepisuje treść elementów tekstowych (np. <t>, <c:v>, <a:t>) przez fn(tekst).
function swbAnonRewriteTextNodes(xml, tagRe, fn) {
  let count = 0;
  const out = xml.replace(tagRe, (all, open, body, close) => {
    if (!body) return all;
    const before = swbAnonDecode(body);
    const after = fn(before);
    if (after === before) return all;
    count++;
    return `${open}${swbAnonEncodeText(after)}${close}`;
  });
  return { xml: out, count };
}
// Przepisuje wartość atrybutu (np. <s v="…"/>, display="…").
function swbAnonRewriteAttr(xml, attrRe, fn) {
  let count = 0;
  const out = xml.replace(attrRe, (all, pre, val, post) => {
    const before = swbAnonDecode(val);
    const after = fn(before);
    if (after === before) return all;
    count++;
    return `${pre}${swbAnonEncodeAttr(after)}${post}`;
  });
  return { xml: out, count };
}
// Teksty w cudzysłowach wewnątrz formuły / listy walidacji ("a,b" albo "Jan Kowalski").
function swbAnonRewriteQuoted(text, fn, splitList) {
  return text.replace(/"((?:[^"]|"")*)"/g, (all, inner) => {
    const raw = inner.replace(/""/g, '"');
    const next = splitList ? raw.split(",").map((x) => { const t = x.trim(); const r = fn(t); return r === t ? x : x.replace(t, () => r); }).join(",") : fn(raw);
    return next === raw ? all : `"${next.replace(/"/g, '""')}"`;
  });
}

// Teksty reguł i filtrów: ta sama zamiana co w komórkach, więc reguła dalej wskazuje tę samą, już zmienioną osobę.
// Pusty tekst (metoda „Usuń”) zmieniłby warunek w „pasuje zawsze”, dlatego zostaje w nim etykieta `removed`.
function swbAnonLiterals(rewrite, removed) {
  const blank = (s) => /^[\s*?,;|]*$/.test(s);
  // wild: miejsce, w którym Excel czyta * i ? jako „dowolny tekst” — gwiazdki z maskowania muszą być tam dosłowne
  const one = (s, wild = false) => {
    const [, a, core, b] = wild ? s.match(/^([*?]*)([\s\S]*?)([*?]*)$/) : ["", "", s, ""];
    const out = rewrite(core);
    if (out === core) return s;
    if (blank(out) && !blank(core)) return a + removed + b;
    return a + (wild && !/[*?~]/.test(core) ? out.replace(/[*?~]/g, "~$&") : out) + b;
  };
  // Tekst w formule bywa listą („,Jan,Ewa,”): krótkie imiona znamy tylko jako całe pozycje, więc niezmienione próbujemy osobno.
  const text = (s, wild = false) => {
    const out = one(s, wild);
    const was = s.split(/([,;|])/), now = out.split(/([,;|])/);
    if (was.length < 2) return out;
    const same = was.length === now.length;
    return now.map((x, i) => {
      if (/^[,;|]$/.test(x)) return x;
      if (same && blank(x) && !blank(was[i])) return removed;
      const t = x.trim();
      return t && (same ? x === was[i] : was.includes(x)) ? x.replace(t, () => one(t, wild)) : x;
    }).join("");
  };
  const WILD_FN = /(?:^|[^A-Z.])(?:SEARCH|MATCH|XMATCH|[VHX]LOOKUP|COUNTIFS?|SUMIFS?|AVERAGEIFS?|MINIFS|MAXIFS)$/i;
  const formula = (s) => {
    const bare = s.replace(/"(?:[^"]|"")*"/g, (m) => "_".repeat(m.length));
    const inWildFn = (pos) => { // funkcja, której argumentem jest tekst na tej pozycji
      for (let i = pos - 1, depth = 0; i >= 0; i--) {
        if (bare[i] === ")") depth++;
        else if (bare[i] === "(" && depth-- === 0) return WILD_FN.test(bare.slice(0, i));
      }
      return false;
    };
    // „zaczyna się od”: LEFT(A1,8)="Kowalski" liczy znaki, więc długość idzie za nowym tekstem
    return s.replace(/((?:LEFT|RIGHT)\([^,()"]+,\s*)(\d+)(\)\s*=\s*)("(?:[^"]|"")*")|"(?:[^"]|"")*"/gi, (all, head, n, mid, lit, pos) => {
      const raw = (head ? lit : all).slice(1, -1).replace(/""/g, '"');
      const next = text(raw, !head && inWildFn(pos));
      if (next === raw) return all;
      return `${head ? head + (+n === raw.length ? next.length : n) + mid : ""}"${next.replace(/"/g, '""')}"`;
    });
  };
  return { one, text, formula };
}
// Reguły kolorów i listy wyboru (zwykłe i z rozszerzeń, pod dowolnym prefiksem): teksty w formułach i progach, „zawiera tekst”
// (text="…"), podpowiedzi i komunikaty. cut = lista wyboru skrócona, bo po zamianie nie mieściła się w limicie Excela.
function swbAnonCleanRules(xml, rewrite, removed) {
  let count = 0, cut = false;
  const lit = swbAnonLiterals(rewrite, removed);
  const run = (block, re, fn, attr) => { const r = (attr ? swbAnonRewriteAttr : swbAnonRewriteTextNodes)(block, re, fn); count += r.count; return r.xml; };
  const FORMULA = /(<(?:formula[12]?|[\w.-]+:f)(?:\s[^>]*)?>)([^<]*)(<\/(?:formula[12]?|[\w.-]+:f)>)/g;
  let out = xml.replace(/<((?:[\w.-]+:)?conditionalFormatting)\b[^>]*>[\s\S]*?<\/\1>/g, (b) => {
    const f = run(b, FORMULA, lit.formula);
    const p = run(f, /(<(?:[\w.-]+:)?cfvo\b[^>]*?\sval=")([^"]*)(")/g, lit.formula, true);
    return run(p, /(<(?:[\w.-]+:)?cfRule\b[^>]*?\stext=")([^"]*)(")/g, (s) => lit.one(s), true);
  });
  // lista wpisana wprost: osobno każda pozycja, bez powtórzeń i najwyżej 255 znaków (dłuższej starszy Excel nie przyjmuje)
  const list = (s) => {
    if (!/^"(?:[^"]|"")*"$/.test(s)) return lit.formula(s);
    const was = s.slice(1, -1).split(",");
    const now = was.map((x) => { const t = x.trim(), r = lit.one(t); return r === t ? x : x.replace(t, () => r); });
    if (now.every((x, i) => x === was[i])) return s;
    const uniq = now.filter((x, i) => now.findIndex((y) => y.trim().toLowerCase() === x.trim().toLowerCase()) === i);
    const items = uniq.length > 1 ? uniq.filter((x) => x.trim() !== removed) : uniq;
    while (items.length > 1 && items.join(",").length > 255) { items.pop(); cut = true; }
    return `"${items.join(",")}"`;
  };
  out = out.replace(/<((?:[\w.-]+:)?dataValidation)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/g, (b) => {
    let v = run(b, FORMULA, list);
    // dłuższej podpowiedzi ani komunikatu Excel nie przyjmuje: nie otwiera pliku (wyrocznia 2026-12-27)
    for (const [name, max] of /** @type {[string, number][]} */ ([["promptTitle", 32], ["errorTitle", 32], ["prompt", 255], ["error", 225]])) {
      v = run(v, new RegExp(`(^<[^>]*?\\s${name}=")([^"]*)(")`, "g"), (s) => { const n = rewrite(s); return n === s ? s : n.slice(0, max); }, true);
    }
    return v;
  });
  return { xml: out, count, cut };
}
// Zapamiętane filtry arkusza albo tabeli: wybrane wartości, „zawiera…”, własna kolejność sortowania.
function swbAnonCleanFilters(xml, rewrite, removed) {
  const lit = swbAnonLiterals(rewrite, removed);
  let count = 0;
  const run = (x, re, fn) => { const r = swbAnonRewriteAttr(x, re, fn); count += r.count; return r.xml; };
  let out = run(xml, /(<(?:[\w.-]+:)?filter\b[^>]*?\sval=")([^"]*)(")/g, (s) => lit.one(s));
  out = run(out, /(<(?:[\w.-]+:)?customFilter\b[^>]*?\sval=")([^"]*)(")/g, (s) => lit.one(s, true));
  out = run(out, /(<(?:[\w.-]+:)?sortCondition\b[^>]*?\scustomList=")([^"]*)(")/g, (s) => s.split(",").map((x) => lit.one(x)).join(","));
  return { xml: out, count };
}
// Do kontroli śladów: [dane (XML), nazwy (tekst)]. Nazwa arkusza albo kolumny w formule (Kowalski!A1) to nie dane, ale tekst w cudzysłowie,
// filtr, podpowiedź i opis już tak — nawet gdy brzmią tak samo jak nazwa arkusza.
function swbAnonSplitNames(xml) {
  let names = "";
  const split = (all, open, body, close) => {
    const text = swbAnonDecode(body), quoted = text.match(/"(?:[^"]|"")*"/g) || [];
    // "Kowal"&"ski", CONCAT("Kowal","ski"): sklejamy same napisy stojące obok siebie
    const glue = (part, re) => { for (const m of part.matchAll(re)) quoted.push(`"${m[0].match(/"(?:[^"]|"")*"/g).map((x) => x.slice(1, -1)).join("")}"`); };
    glue(text, /"(?:[^"]|"")*"(?:\s*&\s*"(?:[^"]|"")*")+/g);
    for (const m of text.matchAll(/(?:CONCAT(?:ENATE)?|TEXTJOIN)\(((?:[^()"]|"(?:[^"]|"")*")*)\)/gi)) glue(m[1], /"(?:[^"]|"")*"(?:\s*[&,;]\s*"(?:[^"]|"")*")+/g);
    names += `\u0001${text.replace(/"(?:[^"]|"")*"/g, " ")}`;
    return `${open}${swbAnonEncodeAttr(quoted.join(" "))}${close}`;
  };
  const data = xml.replace(/(<(?:formula[12]?|(?:[\w.-]+:)?f|calculatedColumnFormula|totalsRowFormula|definedName)(?:\s[^>]*)?>)([^<]*)(<\/)/g, split)
    .replace(/(<(?:[\w.-]+:)?cfvo\b[^>]*?\sval=")([^"]*)(")/g, split)
    .replace(/(\s(?:name|displayName|codeName|sheet|location)=")([^"]*)(")/g, (all, a, v, z) => { names += `\u0001${swbAnonDecode(v)}`; return a + z; });
  return [data, names];
}

async function swbAnonText(zip, path) {
  const f = zip.file(path);
  return f ? f.async("string") : null;
}
function swbAnonRelsPathOf(partPath) {
  const dir = partPath.slice(0, partPath.lastIndexOf("/"));
  return `${dir}/_rels/${partPath.slice(partPath.lastIndexOf("/") + 1)}.rels`;
}

// Jedna szukana dana jako kolejne kawałki wzorca, niezależnie od zapisu: „Jan Kowalski” = „jan.kowalski” = „Jan_Kowalski”,
// a numer (od 7 cyfr) = te same cyfry z dowolnymi odstępami, także z +48, PL albo podpisem („NIP5261040828”) z przodu.
function swbAnonTermUnits(term) {
  const chars = (x) => [...x.toLowerCase()].map((c) => c.replace(/[.*+?^${}()|[\]\\/]/, "\\$&"));
  if (term.replace(/\D/g, "").length < 7) {
    const words = term.split(/[\s\u2010-\u2015-]+/).filter(Boolean);
    return words.length ? words.flatMap((w, i) => (i ? ["[\\s._\\u2010-\\u2015-]+", ...chars(w)] : chars(w))) : chars(term);
  }
  // „12.3.1985”: siedem cyfr to za mało na goły numer, więc kreski albo kropki muszą być
  if (/^(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\.\d{1,2}\.\d{4})$/.test(term) && term.length === 9) return [...term].map((c) => (/\d/.test(c) ? c : "[\\s.\\/-]{1,3}"));
  const digits = term.replace(/[\s().\/\u2010-\u2015-]/g, "");
  const gap = "[\\s().\\/\\u2010-\\u2015-]{0,3}";
  return [...(/^\d+$/.test(digits) ? [`(?:\\p{L}{1,8}|(?:PL|\\+?48|0048)${gap})?`] : []), ...chars(digits).map((c, i) => (i ? gap + c : c))];
}
// Wspólne początki zapisane raz (kowal(?:ski|czyk)): przy tysiącach nazwisk szukanie jest wielokrotnie szybsze niż po liście słów.
function swbAnonUnitsPattern(list, from = 0) {
  let out = "";
  for (let i = from; ; i++) {
    const next = new Map();
    for (const u of list) if (u.length > i) next.set(u[i], [...(next.get(u[i]) || []), u]);
    const ends = list.some((u) => u.length === i);
    if (!next.size) return out;
    if (ends || next.size > 1) return `${out}(?:${[...next].map(([unit, rest]) => unit + swbAnonUnitsPattern(rest, i + 1)).join("|")})${ends ? "?" : ""}`;
    out += list[0][i];
  }
}
// Regex wycieków: oryginały jako całe słowa, bez wielkości liter.
function swbAnonLeakRegex(terms) {
  const list = [...new Set([...terms].filter((t) => typeof t === "string").map((t) => swbAnonPlain(t).trim()))].filter((t) => t.length >= 3).sort();
  if (!list.length) return null;
  const units = list.map(swbAnonTermUnits);
  // paczki po 400 — jedna ogromna alternatywa bywa wolna
  const out = [];
  for (let i = 0; i < units.length; i += 400) out.push(new RegExp(`(?<![\\p{L}\\p{N}])${swbAnonUnitsPattern(units.slice(i, i + 400))}(?![\\p{L}\\p{N}])`, "giu"));
  return out;
}
// Kody formatu nagłówka/stopki Excela („&B”, „&12”, „&"Arial,Bold"”, „&KFF0000”, kolor motywu „&K01+049”) — przyklejone do tekstu
// zasłaniały nazwisko przed wykrywaniem i testem wycieków („&BJan Kowalski”).
const SWB_ANON_HF_CODE_RE = /&(?:"[^"\u0001]*"|K(?:[0-9A-Fa-f]{6}|[0-9A-Fa-f]{2}[+-]\d{3})|\d+|[A-Za-z&])/g;
function swbAnonRewriteHeaderFooter(s, rewrite) {
  let out = "", pos = 0;
  for (const m of s.matchAll(SWB_ANON_HF_CODE_RE)) { out += rewrite(s.slice(pos, m.index)) + m[0]; pos = m.index + m[0].length; }
  return out + rewrite(s.slice(pos));
}
// Ten sam tekst bywa zapisany inaczej: %C5%84 w adresie, \u0144 w JSON, _x000a_ w Excelu, 4.4051401359E10, data z godziną,
// litera z osobnym ogonkiem (NFD), znaki niewidoczne (łącznik w środku słowa, odstęp zerowej szerokości, kierunek pisma).
function swbAnonPlain(s) {
  return s.replace(/(?:%[0-9a-f]{2})+/gi, (m) => { try { return decodeURIComponent(m); } catch { return m; } })
    .replace(/\\u([0-9a-f]{4})|_x([0-9a-f]{4})_/gi, (m, a, b) => String.fromCharCode(parseInt(a || b, 16)))
    .replace(/(?<![\p{L}\p{N}.])\d(?:\.\d+)?E\+?\d{1,2}(?![\p{L}\p{N}.])/giu, (m) => String(Number(m)))
    .replace(/(\d{4}-\d\d-\d\d)T(?=\d\d:\d\d)/g, "$1 ")
    .replace(/\p{Cf}/gu, "")
    .normalize("NFC");
}
function swbAnonLeaksIn(text, res) {
  if (!res || !text) return [];
  const found = new Set();
  const scan = (t) => res.forEach((re) => { re.lastIndex = 0; for (const m of t.matchAll(re)) found.add(m[0]); });
  const plain = swbAnonPlain(text);
  scan(plain);
  if (plain.includes("&")) {
    scan(plain.replace(SWB_ANON_HF_CODE_RE, " "));
    if (/(?:Header|Footer)>/.test(plain)) scan(plain.replace(SWB_ANON_HF_CODE_RE, "")); // „Kowal&Bski”
  }
  const paths = swbAnonPaths(plain);
  if (paths) scan(swbAnonNameWords(paths));
  return [...found];
}
// Ścieżki, adresy i nazwy plików w dowolnym tekście (C:\Users\JanKowalski\, https://…, JanKowalski.xlsx), bez adresów przestrzeni nazw XML.
function swbAnonPaths(s) {
  const out = s.match(/(?<![\p{L}\p{N}])(?:[a-z]:[\\/]|\\\\|(?:https?|ftp|file):\/\/(?!schemas\.|www\.w3\.|purl\.)|\/(?:Users|home)\/)[^"<>|\u0001\n]*/giu) || [];
  for (const m of s.matchAll(/\.(?:xls[xmb]?|csv|docx?|pdf|txt|accdb|mdb)\b/gi)) out.push(s.slice(Math.max(0, m.index - 120), m.index).split(/[\s"<>|\\/\u0001]/).pop());
  return out.join("\u0001");
}
// Nazwy z atrybutów name i displayName (tabela ma oba i bywają różne).
function swbAnonTagNames(xml, tags) {
  return (xml.match(new RegExp(`<(?:${tags})(?=\\s)[^>]*>`, "g")) || []).flatMap((tag) => [...tag.matchAll(/\s(?:name|displayName)="([^"]*)"/g)].map((m) => swbAnonDecode(m[1])));
}
// Nazwy i ścieżki pisze się bez odstępów: „TabelaKowalski”, „JanKowalski2024.xlsx”.
function swbAnonNameWords(s) {
  return `${s}\u0001${s.replace(/\p{Ll}(?=\p{Lu})/gu, "$& ").replace(/\d+/g, " ")}`;
}
// Deklaracja kodowania XML: [1] wszystko przed wartością, [2] wartość. Spacje wokół = są dozwolone.
const SWB_ANON_ENC_RE = /^([^<]*<\?xml[^>]*?\sencoding\s*=\s*)["']([\w.-]+)["']/i;
// Bajty części → tekst; null, gdy to nie jest tekst. unread.embedded: tekst jest, ale nie cały dało się odczytać (błędne bajty, PDF).
/** @param {Uint8Array} bytes @param {{ embedded?: boolean }} [unread] */
function swbAnonBytesText(bytes, unread = {}) {
  const [a, b, c] = bytes;
  let enc = (a === 0xff && b === 0xfe) || (a && b === 0) ? "utf-16le" : (a === 0xfe && b === 0xff) || (a === 0 && b) ? "utf-16be" : "";
  if (enc && !(a >= 0xfe || a === 0x3c || b === 0x3c)) return null; // UTF-16 bez znacznika musi zaczynać się od „<”
  if (!enc) {
    if (bytes.includes(0)) return null;
    enc = (new TextDecoder("latin1").decode(bytes.subarray(0, 200)).match(SWB_ANON_ENC_RE) || [])[2] || "utf-8";
    // znacznik BOM jest ważniejszy niż deklaracja, a „utf-16” przy tekście bez bajtów 0 to pomyłka programu, który zapisał plik
    if ((a === 0xef && b === 0xbb && c === 0xbf) || /^(?:utf-?16|ucs|iso-10646|unicode)/i.test(enc)) enc = "utf-8";
  }
  let text;
  try { text = new TextDecoder(enc, { fatal: true }).decode(bytes); } catch { unread.embedded = true; text = new TextDecoder().decode(bytes); }
  if (/^\s*(?:%PDF-|%!PS|\{\\rtf)|[\0-\x08\x0e-\x1f]/.test(text)) unread.embedded = true; // tekst w takim pliku bywa spakowany albo zakodowany
  return text;
}
// Jeden zapis XML dla czyszczenia i kontroli: CDATA jako zwykły tekst, atrybuty w cudzysłowach i bez gołego >, znaczniki bez zbędnych spacji,
// <Relationship …></Relationship> jako jeden znacznik. Treść się nie zmienia. notesToEnd (tylko do czytania): komentarze przeniesione na koniec.
function swbAnonCanonXml(xml, notesToEnd = true) {
  let notes = "";
  let out = xml;
  if (/<!|<\?(?!xml\s)/.test(out)) out = out.replace(/<!\[CDATA\[([\s\S]*?)\]\]>|<!--([\s\S]*?)-->|<\?(?!xml\s)([\s\S]*?)\?>/g, (m, data, note, pi) => {
    if (data !== undefined) return swbAnonEncodeText(data);
    if (!notesToEnd) return m;
    notes += `\u0001${swbAnonEncodeText(note ?? pi)}`;
    return "";
  });
  if (/=\s*'|\s=\s*"|=\s+"|="[^"<>]*>/.test(out)) out = out.replace(/<\w(?:[^<>"']|"[^"]*"|'[^']*')*>/g, (tag) => tag.replace(/(\s[\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (m, name, dq, sq) => `${name}="${(dq ?? sq.replace(/"/g, "&quot;")).replace(/>/g, "&gt;")}"`));
  if (/\s>/.test(out)) out = out.replace(/(<\/?[\w:.-]+(?:\s[^<>]*?[^\s/])?)\s+>/g, "$1>");
  if (/<\/(?:[\w.-]+:)?(?:Relationship|Override|Default)>/.test(out)) out = out.replace(/(<((?:[\w.-]+:)?(?:Relationship|Override|Default))\s[^<>]*[^<>/])>\s*<\/\2>/g, "$1/>");
  return out + notes;
}
// Cały plik w jednym zapisie, zanim ruszy czyszczenie. Bez tego wzorce nie widziały komórek w apostrofach i kasowały używane napisy.
// customXml zostaje bajt w bajt (Power Query czyta go w UTF-16), podpis cyfrowy też.
async function swbAnonNormalizeZip(zip) {
  for (const p of Object.keys(zip.files)) {
    if (zip.files[p].dir || !/\.(?:xml|rels|vml|psmdcp)$/i.test(p) || /^(?:customXml|_xmlsignatures)\//i.test(p)) continue;
    const bytes = await zip.file(p).async("uint8array"), seen = { embedded: false };
    const text = swbAnonBytesText(bytes, seen);
    if (text === null || seen.embedded) continue; // nie do końca czytelnej części nie przepisujemy, żeby jej nie zepsuć; zgłosi ją kontrola
    const recoded = bytes.includes(0) || !/^utf-8$/i.test((text.match(SWB_ANON_ENC_RE) || [])[2] || "utf-8");
    let out = swbAnonCanonXml(text, false);
    if (recoded) out = out.replace(SWB_ANON_ENC_RE, '$1"UTF-8"');
    for (const ns of /\.rels$/i.test(p) ? [SWB_ANON_RELS_NS] : p === "[Content_Types].xml" ? [SWB_ANON_TYPES_NS] : /^xl\//i.test(p) ? [SWB_ANON_MAIN_NS] : []) out = swbAnonUnprefix(out, ns) || out;
    if (recoded || out !== text) zipWriteUtf8Xml(zip, p, out);
  }
}
// Tekst tak, jak widać go na ekranie: kawałki jednego akapitu sklejone (<r><t>Kowal</t></r><r><t>ski</t></r>),
// akapity w osobnych wierszach, a wszystko inne rozdzielone znakiem, przez który żaden wzorzec nie przejdzie.
const SWB_ANON_RUN = "r|t|fld|font|span|b|i|u|s|em|strong|sub|sup"; // znaczniki kawałków: nie rozdzielają słowa
const SWB_ANON_RUN_RE = new RegExp(`^(?:${SWB_ANON_RUN})$`, "i"), SWB_ANON_HAS_RUN_RE = new RegExp(`<(?:[\\w.-]+:)?(?:${SWB_ANON_RUN})(?=[\\s/>])`, "i");
function swbAnonJoinedText(xml) {
  let out = "", format = "", inText = false;
  for (const m of xml.matchAll(/<(\/?)(?:[\w.-]+:)?([\w.-]+)(?:[^<>"']|"[^"]*"|'[^']*')*?(\/?)>|[^<]+|</g)) {
    const name = m[2];
    if (!name) {
      if (!format && (inText || !/^\s*\n\s*$/.test(m[0]))) out += m[0]; // sam odstęp z nową linią to wcięcie XML, nie tekst
      continue;
    }
    const closing = !!m[1], single = !!m[3];
    if (format) { if (closing && name === format) format = ""; continue; }
    if (/^(?:rPr|pPr|endParaRPr|proofErr)$/.test(name)) { if (!closing && !single) format = name; continue; }
    if (name === "t") inText = !closing && !single;
    if (SWB_ANON_RUN_RE.test(name)) continue;
    out += /^(?:p|br|div)$/i.test(name) ? "\n" : "\u0001";
  }
  return swbAnonDecode(out);
}
// Wszystko, co da się przeczytać w kawałku XML: znaczniki z atrybutami i osobno tekst sklejony z kawałków.
function swbAnonReadable(xml) {
  return swbAnonDecode(xml) + (SWB_ANON_HAS_RUN_RE.test(xml) ? `\u0001${swbAnonJoinedText(xml)}` : "");
}
/** @param {any} zip @param {string} path @param {{ embedded?: boolean }} [unread] */
async function swbAnonScanText(zip, path, unread = {}) {
  const f = zip.file(path);
  if (!f) return null;
  const text = swbAnonBytesText(await f.async("uint8array"), unread);
  if (text === null) unread.embedded = true;
  return swbAnonCanonXml(text ?? "");
}
const SWB_ANON_IMAGE_RE = /\.(?:png|jpe?g|gif|bmp|tiff?|webp|ico|emf|wmf|wdp|heic|avif)$/i;
// Dowolna część (także plik Office w środku i zapytania Power Query) → [{ label, found }]. unread: części, których nie da się odczytać,
// i licznik przeczytanych (parts).
async function swbAnonScanPart(bytes, label, res, unread, depth = 0) {
  if (SWB_ANON_IMAGE_RE.test(label)) { unread.images = true; return []; }
  const inside = async (/** @type {Uint8Array} */ data) => {
    const zip = await JSZip.loadAsync(data), out = [];
    for (const p of Object.keys(zip.files)) {
      if (zip.files[p].dir) continue;
      const parts = await swbAnonScanPart(await zip.file(p).async("uint8array"), `${label} › ${p}`, res, unread, depth + 1);
      out.push(...parts, { label: `${label} › ${p}`, found: swbAnonLeaksIn(swbAnonNameWords(p), res) });
    }
    return out;
  };
  if (bytes[0] === 0x50 && bytes[1] === 0x4b && depth < 4) {
    try { return await inside(bytes); } catch { unread.embedded = true; return []; }
  }
  const text = swbAnonBytesText(bytes, unread);
  if (text === null) {
    // ustawienia drukarki ma prawie każdy plik: to krótki zapis w UTF-16 z nazwą drukarki
    if (/printerSettings[^/]*\.bin$/i.test(label)) { unread.parts++; return swbAnonRawLeaks(bytes, res).map((found) => ({ label, found })); }
    if (bytes.length) unread.embedded = true;
    return [];
  }
  unread.parts++;
  const xml = swbAnonCanonXml(text), read = swbAnonReadable(xml);
  const names = /\.rels$|\.m$|(?:^|\/)connections\.xml$|\/queryTables\//i.test(label); // tu są głównie ścieżki i nazwy
  const out = [{ label, found: swbAnonLeaksIn(names ? swbAnonNameWords(read) : read, res) }];
  if (depth >= 4) return out;
  const bytesOf = (/** @type {string} */ b64) => { try { return Uint8Array.from(atob(b64.replace(/\s/g, "")), (c) => c.charCodeAt(0)); } catch { unread.embedded = true; return new Uint8Array(0); } };
  let rest = xml;
  for (const m of xml.matchAll(/<(?:[\w.-]+:)?DataMashup\b[^>]*>([^<]+)</g)) {
    rest = rest.replace(m[0], "<");
    out.push(...await swbAnonScanMashup(bytesOf(m[1]), label, res, unread, inside));
  }
  // inny długi zapis base64 (certyfikat, osadzony plik): w środku też mogą być dane
  for (const m of rest.matchAll(/[>"]([^<>"]{200,})(?=[<"])/g)) {
    const lines = m[1].trim().split(/\s+/);
    if (lines.every((x, i) => /^[\w+/-]+={0,2}$/.test(x) && (x.length >= 60 || (i && i === lines.length - 1)))) out.push(...await swbAnonScanPart(bytesOf(lines.join("").replace(/-/g, "+").replace(/_/g, "/")), label, res, unread, depth + 1));
  }
  return out;
}
// Tekst z bajtów o nieznanym układzie: jako UTF-8 i jako UTF-16 od parzystego i nieparzystego miejsca.
function swbAnonRawLeaks(bytes, res) {
  return [["utf-8", 0], ["utf-16le", 0], ["utf-16le", 1]].map(([enc, from]) => swbAnonLeaksIn(swbAnonDecode(new TextDecoder(/** @type {string} */ (enc)).decode(bytes.subarray(+from)).replace(/[^\p{L}\p{N}\p{P}\p{S}\p{Zs}]+/gu, "\u0001")), res));
}
// Zapytania Power Query (MS-QDEFF): wersja, a potem cztery części, każda z długością z przodu: pakiet z zapytaniami, uprawnienia, opis, powiązania.
// Archiwum bywa w pakiecie I w opisie, a JSZip otwarty na całości widzi tylko ostatnie — dlatego każda część osobno.
async function swbAnonScanMashup(data, label, res, unread, inside) {
  const out = [], view = new DataView(data.buffer, data.byteOffset, data.length);
  const raw = (/** @type {Uint8Array} */ x) => swbAnonRawLeaks(x, res).forEach((found) => out.push({ label, found }));
  let pos = 4, count = 0;
  while (count < 4 && pos + 4 <= data.length && pos + 4 + view.getUint32(pos, true) <= data.length) {
    const part = data.subarray(pos + 4, pos + 4 + view.getUint32(pos, true));
    pos += 4 + part.length;
    count++;
    const at = part.findIndex((x, i) => x === 0x50 && part[i + 1] === 0x4b && part[i + 2] === 3 && part[i + 3] === 4);
    raw(at < 0 ? part : part.subarray(0, at));
    if (at >= 0) try { out.push(...await inside(part.subarray(at))); } catch { unread.embedded = true; raw(part); }
  }
  if (count < 4 || pos !== data.length) { unread.embedded = true; raw(data.subarray(count ? pos : 0)); }
  return out;
}

// Części SpreadsheetML z prefiksem (OpenXML SDK: <x:sst><x:si>, <x:c>) → przestrzeń domyślna.
// Wszystkie wzorce czyszczenia i testu szczelności zakładają nazwy bez prefiksu — bez tego
// oryginały zostawały w sharedStrings, a test i tak pokazywał „czysto”. Deklaracja xmlns:x
// zostaje (mogą się do niej odwoływać inne miejsca); pomijamy część z inną przestrzenią domyślną.
const SWB_ANON_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const SWB_ANON_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships", SWB_ANON_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
function swbAnonUnprefix(xml, ns) {
  const m = xml.match(new RegExp(`\\bxmlns:([\\w.-]+)="${ns.replace(/[./]/g, "\\$&")}"`));
  if (!m) return null;
  const defaults = [...xml.matchAll(/\bxmlns="([^"]*)"/g)].map((d) => d[1]);
  if (defaults.some((d) => d !== ns)) return null;
  const p = m[1].replace(/\./g, "\\.");
  let out = xml.replace(new RegExp(`<(\\/?)${p}:`, "g"), "<$1");
  if (!defaults.length) out = out.replace(m[0], `xmlns="${ns}" ${m[0]}`);
  return out === xml ? null : out;
}
// session: sesja z SwbAnon.createSession (z wypełnioną pamięcią zamian), opts: jak wyżej,
// ctx: { personMethod, scopeSheets:Set|null }. Zwraca { bytes, report }.
async function swbAnonCleanZip(bytes, session, opts = {}, ctx = {}) {
  const o = { ...SWB_ANON_ZIP_DEFAULTS, ...opts };
  const zip = await JSZip.loadAsync(bytes);
  /** @type {{ cleaned: Record<string, number>, leaks: any[], warnings: string[], [k: string]: any }} */
  const report = { cleaned: {}, leaks: [], warnings: [] };
  const bump = (what, n = 1) => { if (n > 0) report.cleaned[what] = (report.cleaned[what] || 0) + n; };
  const rewrite = (s) => session.rewriteString(s);
  const removed = ctx.removedText || "[usunięto]";
  const personMethod = ctx.personMethod || session.methods.person || "pseudo";
  await swbAnonNormalizeZip(zip);
  const sheetPaths = await resolveSheetPaths(zip);
  // test szczelności nie może być „czysty”, gdy nie znalazł arkuszy, które plik wymienia
  const wbList = ((await swbAnonScanText(zip, "xl/workbook.xml")) || "").match(/<((?:[\w.-]+:)?sheets)\b[^>]*>[\s\S]*?<\/\1>/);
  const wbSheets = (wbList && wbList[0].match(/<(?:[\w.-]+:)?sheet(?=[\s/>])/g)) || [];
  if (wbSheets.length > Object.keys(sheetPaths).length) report.warnings.push("unresolvedSheets");
  const pathToSheet = Object.fromEntries(Object.entries(sheetPaths).map(([n, p]) => [p, n]));
  let ct = await swbAnonText(zip, "[Content_Types].xml");

  // ── autorzy (notatki, komentarze wątkowe) jako osoby: ta sama zamiana wszędzie ─────
  const authorOut = (name) => {
    const n = String(name || "").trim();
    if (!n) return n;
    const out = session.replaceText("person", n, personMethod === "keep" ? "pseudo" : personMethod);
    session.remember(n, out);
    return out;
  };

  // ── 1. właściwości pliku ─────────────────────────────────────────────
  if (o.metadata) {
    // części wskazane w _rels/.rels, bo programy nazywają je różnie („….psmdcp”, „Thumbnails/thumbnail.png”), i te pod zwykłą nazwą
    let rels = (await swbAnonText(zip, "_rels/.rels")) || "";
    const files = Object.keys(zip.files).filter((p) => !zip.files[p].dir);
    const root = parseRelsList(rels).map((r) => { const t = resolvePartPath("", swbAnonDecode(r.target)).toLowerCase(); return { ...r, path: files.find((p) => p.toLowerCase() === t) || t }; });
    const partsOf = (type, name) => new Set([...files.filter((p) => name.test(p)), ...root.filter((r) => !r.external && type.test(r.type)).map((r) => r.path)]);
    // z prefiksem dc:/cp: (Excel), ap: albo bez (System.IO.Packaging)
    const blank = async (paths, names) => {
      for (const p of paths) {
        const xml = await swbAnonText(zip, p);
        const out = xml && xml.replace(new RegExp(`<((?:[\\w.-]+:)?(?:${names}))(\\s[^>]*)?(?<!/)>[\\s\\S]*?</\\1>`, "g"), (all, tag, attrs) => `<${tag}${attrs || ""}></${tag}>`);
        if (out && out !== xml) { zipWriteUtf8Xml(zip, p, out); bump("metadata"); }
      }
    };
    await blank(partsOf(/\/core-properties$/i, /^docProps\/core\.xml$|\.psmdcp$/i), "creator|lastModifiedBy|title|subject|description|keywords|category|contentStatus|identifier");
    await blank(partsOf(/\/extended-properties$/i, /^docProps\/app\.xml$/i), "Company|Manager|HyperlinkBase");
    // własne właściwości, miniatura (obrazek pierwszej strony sprzed anonimizacji) i podpis cyfrowy (ma nazwisko, a po zmianie pliku i tak jest nieważny)
    const signature = partsOf(/\/digital-signature\/origin$/i, /^_xmlsignatures\//i);
    const drop = new Set([...partsOf(/\/(?:custom-properties|metadata\/thumbnail)$/i, /^docProps\/(?:custom\.xml|thumbnail\.\w+)$/i), ...signature]);
    for (const p of drop) {
      if (!zip.file(p)) continue;
      zip.remove(p);
      if (ct) ct = ctRemoveOverride(ct, `/${p}`);
      if (!signature.has(p)) bump("metadata");
    }
    if (signature.size) { zip.remove("_xmlsignatures"); bump("signature"); }
    const dead = root.filter((r) => drop.has(r.path));
    dead.forEach((r) => { rels = relsRemove(rels, r.id); });
    if (dead.length) zipWriteUtf8Xml(zip, "_rels/.rels", rels);
    // opis archiwum i pojedynczych plików w nim
    zip.comment = null;
    files.forEach((p) => { if (zip.files[p]) zip.files[p].comment = null; });
    let wb = await swbAnonText(zip, "xl/workbook.xml");
    if (wb) {
      const before = wb;
      wb = wb.replace(/<mc:AlternateContent\b[^>]*>(?:(?!<\/mc:AlternateContent>)[\s\S])*?absPath[\s\S]*?<\/mc:AlternateContent>/g, "")
        .replace(/<((?:\w+:)?absPath)\b[^>]*(?:\/>|>\s*<\/\1>)/g, "")
        .replace(/(<fileSharing\b[^>]*\buserName=")[^"]*(")/g, "$1$2");
      if (wb !== before) { zipWriteUtf8Xml(zip, "xl/workbook.xml", wb); bump("metadata"); }
    }
    // Pamięć tabeli przestawnej: refreshedBy = nazwa użytkownika, który ostatnio odświeżył.
    for (const p of Object.keys(zip.files)) {
      if (!/^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/i.test(p)) continue;
      const xml = await swbAnonText(zip, p);
      const out = xml && xml.replace(/(<pivotCacheDefinition\b[^>]*\brefreshedBy=")[^"]+(")/, "$1$2");
      if (out && out !== xml) { zipWriteUtf8Xml(zip, p, out); bump("metadata"); }
    }
    for (const p of Object.keys(zip.files)) {
      if (!/^xl\/persons\/[^/]+\.xml$/i.test(p)) continue;
      let xml = await swbAnonText(zip, p);
      const r = swbAnonRewriteAttr(xml, /(<(?:[\w]+:)?person\b[^>]*\bdisplayName=")([^"]*)(")/g, authorOut);
      xml = r.xml.replace(/(\buserId=")[^"]*(")/g, "$1$2").replace(/(\bproviderId=")[^"]*(")/g, "$1None$2");
      zipWriteUtf8Xml(zip, p, xml);
      bump("authors", r.count);
    }
  }

  // ── 2. arkusze: wyniki formuł, nagłówki/stopki, walidacja, hiperłącza, stałe w formułach ──
  for (const [sheetName, path] of Object.entries(sheetPaths)) {
    let xml = await swbAnonText(zip, path);
    if (!xml) continue;
    const before = xml;
    if (o.formulaCache) {
      let n = 0;
      xml = xml.replace(/<c(?=[\s>])([^>]*?)(?<!\/)>((?:(?!<\/c>)[\s\S])*?<f\b(?:(?!<\/c>)[\s\S])*?)<\/c>/g, (all, attrs, inner) => {
        const isStr = /\bt="(str|inlineStr)"/.test(attrs);
        if (!isStr) return all;
        const vm = inner.match(/<v\b[^>]*>([\s\S]*?)<\/v>/);
        if (!vm) return all;
        const v0 = swbAnonDecode(vm[1]);
        const v1 = rewrite(v0);
        if (v1 === v0) return all;
        n++;
        return `<c${attrs}>${inner.replace(vm[0], () => `<v>${swbAnonEncodeText(v1)}</v>`)}</c>`;
      });
      bump("formulaResults", n);
    }
    if (o.links) {
      // stałe tekstowe w formułach (=JEŻELI(A2="Jan Kowalski";…)) — zamiana spójna z komórkami
      let n = 0;
      xml = xml.replace(/(<f\b[^>]*>)([^<]+)(<\/f>)/g, (all, a, body, c) => {
        const f0 = swbAnonDecode(body);
        if (!f0.includes('"')) return all;
        const f1 = swbAnonRewriteQuoted(f0, rewrite, false);
        if (f1 === f0) return all;
        n++;
        return `${a}${swbAnonEncodeText(f1)}${c}`;
      });
      bump("formulaConstants", n);
      const rules = swbAnonCleanRules(xml, rewrite, removed);
      const filters = swbAnonCleanFilters(rules.xml, rewrite, removed);
      if (rules.cut) (report.cutLists = report.cutLists || []).push(sheetName);
      xml = filters.xml;
      bump("rules", rules.count);
      bump("filters", filters.count);
      const hl = swbAnonRewriteAttr(xml, /(<hyperlink\b[^>]*\b(?:display|tooltip)=")([^"]*)(")/g, rewrite);
      xml = hl.xml;
      bump("links", hl.count);
    }
    if (o.headersFooters !== "keep") {
      const r = swbAnonRewriteTextNodes(xml, /(<(?:odd|even|first)(?:Header|Footer)>)([\s\S]*?)(<\/(?:odd|even|first)(?:Header|Footer)>)/g, (s) => (o.headersFooters === "clear" ? "" : swbAnonRewriteHeaderFooter(s, (x) => (x ? rewrite(x) : x))));
      xml = r.xml;
      bump("headersFooters", r.count);
    }
    if (xml !== before) zipWriteUtf8Xml(zip, path, xml);

    // hiperłącza zewnętrzne (mailto:, ścieżki) w relacjach arkusza
    if (o.links) {
      const relsPath = swbAnonRelsPathOf(path);
      const rels = await swbAnonText(zip, relsPath);
      if (rels) {
        const r = swbAnonRewriteAttr(rels, /(<Relationship\b(?=[^>]*\bTargetMode="External")[^>]*?\bTarget=")([^"]*)(")/g, (s) => {
          const dec = (() => { try { return decodeURIComponent(s); } catch { return s; } })();
          const out = rewrite(dec.replace(/^mailto:/i, ""));
          return out === dec.replace(/^mailto:/i, "") ? s : (/^mailto:/i.test(dec) ? `mailto:${out}` : out);
        });
        if (r.count) { zipWriteUtf8Xml(zip, relsPath, r.xml); bump("links", r.count); }
      }
    }

    // notatki i komentarze wątkowe tego arkusza
    if (o.notes !== "keep") await swbAnonSheetNotes(zip, path, o.notes, rewrite, authorOut, bump, (x) => { ct = x(ct); });
    void sheetName;
  }

  // ── 3. tabela napisów: nieużywane teksty (zostały po podmianie komórek) → puste ──
  if (o.sharedStrings) {
    const sstPath = Object.keys(zip.files).find((p) => /^xl\/sharedStrings\.xml$/i.test(p));
    if (sstPath) {
      // ten sam odczyt komórek co w kontroli; gdy choć jeden arkusz albo numer napisu jest niejasny, napisy zostają (lepszy ślad w raporcie niż utrata tekstu)
      const used = new Set(), seen = { embedded: false };
      let sure = !report.warnings.includes("unresolvedSheets");
      for (const p of new Set([...Object.values(sheetPaths), ...Object.keys(zip.files).filter((x) => /^xl\/(?:work|dialog|macro)sheets\/[^/]+\.xml$/i.test(x))])) {
        const rest = swbAnonEachCell((await swbAnonScanText(zip, p, seen)) || "", (ref, attrs, inner) => {
          if (!/\bt="s"/.test(attrs)) return;
          const v = (inner.match(/<v\b[^>]*>\s*(\d+)\s*<\/v>/) || [])[1];
          if (v) used.add(+v); else if (/<(?:[\w.-]+:)?v\b/.test(inner)) sure = false;
        });
        if (/<(?:[\w.-]+:)?c(?=[\s/>])/.test(rest)) sure = false; // została komórka, której nie umiemy odczytać
      }
      let sst = await swbAnonText(zip, sstPath);
      let i = -1, blanked = 0;
      if (sure && !seen.embedded) sst = sst.replace(/<!--[\s\S]*?-->|<si\b[^>]*?(?:\/>|>[\s\S]*?<\/si>)/g, (si) => {
        if (si.startsWith("<!--")) return si;
        i++;
        if (used.has(i) || !si.replace(/<[^>]*>/g, "")) return si;
        blanked++;
        return "<si><t/></si>";
      });
      if (blanked) { zipWriteUtf8Xml(zip, sstPath, sst); bump("unusedStrings", blanked); }
    }
  }

  // ── 4. wykresy, rysunki, tabele przestawne, łącza zewnętrzne, nazwy ──────────
  for (const p of Object.keys(zip.files)) {
    if (zip.files[p].dir) continue;
    if (o.charts && /^xl\/(charts|drawings)\/[^/]+\.xml$/i.test(p)) {
      const xml = await swbAnonText(zip, p);
      const r = swbAnonRewriteTextNodes(xml, /(<(?:c:v|a:t)>)([^<]*)(<\/(?:c:v|a:t)>)/g, rewrite);
      // tekst alternatywny obrazka, kształtu i wykresu stoi w atrybutach
      let count = r.count;
      const out = r.xml.replace(/<(?:[\w.-]+:)?cNvPr\s[^<>]*>/g, (tag) => {
        const a = swbAnonRewriteAttr(tag, /(\s(?:descr|title)=")([^"]*)(")/g, rewrite);
        count += a.count;
        return a.xml;
      });
      if (count) { zipWriteUtf8Xml(zip, p, out); bump("charts", count); }
    } else if (o.pivots && /^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/i.test(p)) {
      // Pozycje pola (sharedItems) muszą być UNIKALNE (bez wielkości liter) — rekordy wskazują je
      // numerem. Dwie formy tej samej osoby („B. Bielak”, „Bogdan Bielak”) dostają ten sam
      // pseudonim, więc kolizję numerujemy; tabela i tak odświeży się przy otwarciu.
      let xml = await swbAnonText(zip, p);
      let count = 0;
      xml = xml.replace(/(<cacheField\b[^>]*>)([\s\S]*?)(<\/cacheField>)/g, (all, a, body, z) => {
        const r = swbAnonRewriteAttr(body, /(<s\b[^>]*?\bv=")([^"]*)(")/g, rewrite);
        if (!r.count) return all;
        count += r.count;
        const used = new Set();
        const out = r.xml.replace(/(<s\b[^>]*?\bv=")([^"]*)(")/g, (m, pre, enc, post) => {
          const base = swbAnonDecode(enc);
          let v = base, n = 2;
          while (used.has(v.toLowerCase())) v = `${base} (${n++})`;
          used.add(v.toLowerCase());
          return v === base ? m : `${pre}${swbAnonEncodeAttr(v)}${post}`;
        });
        return `${a}${out}${z}`;
      });
      if (count && !/\brefreshOnLoad=/.test(xml)) xml = xml.replace(/<pivotCacheDefinition\b/, '<pivotCacheDefinition refreshOnLoad="1"');
      if (count) { zipWriteUtf8Xml(zip, p, xml); bump("pivots", count); }
    } else if (o.pivots && /^xl\/pivotCache\/pivotCacheRecords\d*\.xml$/i.test(p)) {
      // w rekordach <s v> to wartości wpisane wprost (pola bez sharedItems) — powtórzenia wolno
      const xml = await swbAnonText(zip, p);
      const r = swbAnonRewriteAttr(xml, /(<s\b[^>]*?\bv=")([^"]*)(")/g, rewrite);
      if (r.count) { zipWriteUtf8Xml(zip, p, r.xml); bump("pivots", r.count); }
    } else if (o.pivots && /^xl\/pivotTables\/[^/]+\.xml$/i.test(p)) {
      // własne nazwy pozycji (n="…") też unikalne w obrębie pola
      let xml = await swbAnonText(zip, p);
      let count = 0;
      xml = xml.replace(/(<pivotField\b[^>]*>)([\s\S]*?)(<\/pivotField>)/g, (all, a, body, z) => {
        const used = new Set();
        const out = body.replace(/(<item\b[^>]*?\bn=")([^"]*)(")/g, (m, pre, enc, post) => {
          const base = rewrite(swbAnonDecode(enc));
          let v = base, n = 2;
          while (used.has(v.toLowerCase())) v = `${base} (${n++})`;
          used.add(v.toLowerCase());
          if (v === swbAnonDecode(enc)) return m;
          count++;
          return `${pre}${swbAnonEncodeAttr(v)}${post}`;
        });
        return `${a}${out}${z}`;
      });
      if (count) { zipWriteUtf8Xml(zip, p, xml); bump("pivots", count); }
    } else if (o.links && /^xl\/externalLinks\/[^/]+\.xml$/i.test(p)) {
      const xml = await swbAnonText(zip, p);
      const r = swbAnonRewriteTextNodes(xml, /(<v\b[^>]*>)([^<]*)(<\/v>)/g, rewrite);
      if (r.count) { zipWriteUtf8Xml(zip, p, r.xml); bump("links", r.count); }
    } else if (o.links && p === "xl/workbook.xml") {
      const xml = await swbAnonText(zip, p);
      const r = swbAnonRewriteTextNodes(xml, /(<definedName\b[^>]*>)([^<]*)(<\/definedName>)/g, (s) => swbAnonRewriteQuoted(s, rewrite, false));
      let out = r.xml, n = r.count;
      for (const name of ["comment", "description", "help", "statusBar", "customMenu"]) {
        const c = swbAnonRewriteAttr(out, new RegExp(`(<definedName\\b[^>]*?\\s${name}=")([^"]*)(")`, "g"), rewrite);
        out = c.xml; n += c.count;
      }
      // widok niestandardowy („Jan Kowalski — widok osobisty”): nazwy muszą zostać niepuste i różne
      const views = new Set();
      const v = swbAnonRewriteAttr(out, /(<customWorkbookView\b[^>]*?\sname=")([^"]*)(")/g, (s) => {
        const base = rewrite(s).trim() || removed;
        let uniq = base;
        for (let i = 2; views.has(uniq.toLowerCase()); i++) uniq = `${base} (${i})`;
        views.add(uniq.toLowerCase());
        return base === s.trim() && uniq === base ? s : uniq;
      });
      if (n + v.count) { zipWriteUtf8Xml(zip, p, v.xml); bump("links", n + v.count); }
    } else if (o.links && /^xl\/tables\/[^/]+\.xml$/i.test(p)) {
      const xml = await swbAnonText(zip, p);
      const f = swbAnonCleanFilters(xml, rewrite, removed);
      let named = f.xml;
      // podpis wiersza sumy i tekst alternatywny tabeli
      for (const re of [/(<tableColumn\b[^>]*?\stotalsRowLabel=")([^"]*)(")/g, /(<(?:[\w.-]+:)?table\b[^>]*?\saltText=")([^"]*)(")/g, /(<(?:[\w.-]+:)?table\b[^>]*?\saltTextSummary=")([^"]*)(")/g]) {
        const r = swbAnonRewriteAttr(named, re, rewrite);
        named = r.xml; f.count += r.count;
      }
      named = named.replace(/\stotalsRowLabel=""/g, "");
      const c = swbAnonRewriteTextNodes(named, /(<(?:calculatedColumnFormula|totalsRowFormula)\b[^>]*>)([^<]*)(<\/(?:calculatedColumnFormula|totalsRowFormula)>)/g, (s) => swbAnonRewriteQuoted(s, rewrite, false));
      if (f.count + c.count) { zipWriteUtf8Xml(zip, p, c.xml); bump("filters", f.count); bump("formulaConstants", c.count); }
    }
  }

  if (ct) zipWriteUtf8Xml(zip, "[Content_Types].xml", ct);
  await forceRecalcOnLoad(zip);
  await dropCalcChain(zip);

  // ── 5. tabele Excela: nazwa kolumny = tekst komórki nagłówka (inaczej Excel „naprawia” plik) ──
  bump("tablesSynced", await swbAnonSyncTables(zip, sheetPaths));

  // ── 6. test szczelności: oryginały w KAŻDEJ części tekstowej, z dokładnym miejscem ──
  const leakTerms = new Set([...(ctx.leakTerms || []), ...session.leakTerms]);
  // „Struktura” (nazwy zakresów, arkuszy, tabel i ich kolumn, nagłówki) to nie dane w komórkach —
  // pokazujemy ją osobno do sprawdzenia, a test szczelności liczy tylko resztę.
  const { located, unread } = await swbAnonLocateLeaks(zip, leakTerms, sheetPaths, ctx);
  report.partsChecked = unread.parts;
  report.leaks = located.filter((e) => !e.structural);
  report.structural = located.filter((e) => e.structural);
  if (unread.images || Object.keys(zip.files).some((p) => /^xl\/media\//i.test(p))) report.warnings.push("images");
  if (Object.keys(zip.files).some((p) => /^xl\/revisions\//i.test(p))) report.warnings.push("revisions");
  if (Object.keys(zip.files).some((p) => /^xl\/externalLinks\//i.test(p))) report.warnings.push("externalLinks");
  if (unread.embedded || Object.keys(zip.files).some((p) => /^xl\/(vbaProject\.bin|embeddings\/)/i.test(p))) report.warnings.push("embedded");
  if (unread.signature) report.warnings.push("signature");

  const out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  return { bytes: out, report };
}

// Teksty tabeli napisów (sharedStrings) jako tablica — do odczytu komórek t="s". rest: to, czego nie widać w komórkach.
async function swbAnonSharedStrings(zip, unread = {}) {
  const path = Object.keys(zip.files).find((p) => /^xl\/sharedStrings\.xml$/i.test(p));
  const xml = path ? await swbAnonScanText(zip, path, unread) : null;
  if (!xml) return { path: null, list: [], rest: "" };
  const list = [];
  let phonetic = "";
  const rest = xml.replace(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g, (m, body = "") => {
    const seen = body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, (r) => { phonetic += r; return ""; });
    list.push([...seen.matchAll(/<t\b[^>]*>([^<]*)<\/t>/g)].map((x) => swbAnonDecode(x[1])).join(""));
    return "";
  });
  return { path, list, rest: rest + phonetic };
}
// Tekst komórki z XML arkusza: <is> (inline), t="s" (sharedStrings), t="str" (wynik formuły), liczba.
function swbAnonCellText(attrs, inner, sst) {
  const t = (attrs.match(/\bt="([^"]+)"/) || [])[1] || "n";
  if (t === "inlineStr") return [...inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t\b[^>]*>([^<]*)<\/t>/g)].map((x) => swbAnonDecode(x[1])).join("");
  const v = (inner.match(/<v\b[^>]*>([^<]*)<\/v>/) || [])[1];
  if (v == null) return "";
  if (t === "s") return sst[+v] ?? "";
  return swbAnonDecode(v);
}
// Woła fn(adres, atrybuty, treść) dla każdej komórki; bez atrybutu r adres wynika z kolejności. Zwraca XML bez odczytanych komórek.
// Tylko <sheetData>: <c:item> w rozszerzeniach arkusza to nie komórka. Prefiks zostaje w arkuszu z obcą przestrzenią domyślną
// (swbAnonUnprefix go nie rusza), więc zdejmujemy go tu, do odczytu.
function swbAnonEachCell(xml, fn) {
  let row = 0, prev = null;
  return xml.replace(/<((?:[\w.-]+:)?)sheetData(?=[\s>])[^>]*(?<!\/)>[\s\S]*?<\/\1sheetData>/, (data, prefix) => (prefix ? data.replaceAll(`<${prefix}`, "<").replaceAll(`</${prefix}`, "</") : data).replace(/<row(?=[\s/>])([^>]*)>|<c(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (all, rowAttrs, attrs, inner) => {
    if (attrs === undefined) { row = Number((rowAttrs.match(/\br="(\d+)"/) || [])[1]) || row + 1; prev = null; return ""; }
    const ref = (attrs.match(/\br="([A-Z]+\d+)"/) || [])[1] || XLSX.utils.encode_cell({ r: Math.max(row, 1) - 1, c: prev ? XLSX.utils.decode_cell(prev).c + 1 : 0 });
    prev = ref;
    fn(ref, attrs, inner || "");
    return "";
  }));
}

// Tabele Excela: każda kolumna musi się nazywać dokładnie jak komórka nagłówka. Gdy zapis
// zmienił nagłówek (np. tabela poniżej wykrytego wiersza nagłówka arkusza), dostosuj nazwę
// kolumny i odwołania Tabela[Kolumna] w formułach. Zwraca liczbę poprawionych nazw.
async function swbAnonSyncTables(zip, sheetPaths) {
  const sst = (await swbAnonSharedStrings(zip)).list;
  const renames = []; // [stara, nowa]
  for (const path of Object.values(sheetPaths)) {
    const rels = await swbAnonText(zip, swbAnonRelsPathOf(path));
    if (!rels) continue;
    const sheetXml = await swbAnonScanText(zip, path); // tylko do odczytu, tak samo jak kontrola
    if (!sheetXml) continue;
    const texts = new Map();
    let loaded = false;
    const dir = path.slice(0, path.lastIndexOf("/"));
    for (const r of parseRelsList(rels)) {
      if (r.external || !/\/table$/i.test(r.type)) continue;
      const tp = resolvePartPath(dir, r.target);
      let txml = await swbAnonText(zip, tp);
      if (!txml) continue;
      const ref = (txml.match(/<table\b[^>]*\bref="([A-Z]+\d+):([A-Z]+\d+)"/) || []);
      const hdr = Number((txml.match(/<table\b[^>]*\bheaderRowCount="(\d+)"/) || [])[1] ?? 1);
      if (!ref[1] || hdr < 1) continue;
      if (!loaded) { swbAnonEachCell(sheetXml, (cref, attrs, inner) => texts.set(cref, swbAnonCellText(attrs, inner, sst))); loaded = true; }
      const start = XLSX.utils.decode_cell(ref[1]), end = XLSX.utils.decode_cell(ref[2]);
      const totals = /<table\b[^>]*\stotalsRowCount="[1-9]/.test(txml);
      const used = new Set();
      let i = 0, changed = false;
      txml = txml.replace(/(<tableColumn\b[^>]*?\sname=")([^"]*)(")([^>]*)/g, (all, a, nameEnc, b, rest) => {
        const old = swbAnonDecode(nameEnc);
        const cellText = texts.get(XLSX.utils.encode_cell({ r: start.r, c: start.c + i })) ?? "";
        const total = texts.get(XLSX.utils.encode_cell({ r: end.r, c: start.c + i }));
        i++;
        // podpis wiersza sumy musi być taki jak jego komórka
        if (totals && total && /\stotalsRowLabel="/.test(rest)) {
          const next = rest.replace(/(\stotalsRowLabel=")[^"]*(")/, (m, x, y) => x + swbAnonEncodeAttr(total) + y);
          if (next !== rest) { rest = next; changed = true; }
        }
        let want = String(cellText).replace(/\r?\n/g, "_x000a_");
        if (!want.trim() || want === old) { used.add(old.toLowerCase()); return a + nameEnc + b + rest; }
        let uniq = want, n = 2;
        while (used.has(uniq.toLowerCase())) uniq = `${want}${n++}`;
        used.add(uniq.toLowerCase());
        renames.push([old, uniq]);
        changed = true;
        return `${a}${swbAnonEncodeAttr(uniq)}${b}${rest}`;
      });
      if (changed) zipWriteUtf8Xml(zip, tp, txml);
    }
  }
  if (!renames.length) return 0;
  // odwołania strukturalne: Tabela[Stara], [#This Row],[Stara], [Stara]:[Inna]
  const esc = (x) => x.replace(/['#[\]]/g, "'$&");
  const fix = (f) => renames.reduce((acc, [o, n]) => acc.split(`[${esc(o)}]`).join(`[${esc(n)}]`), f);
  for (const p of Object.keys(zip.files)) {
    if (!/^xl\/(worksheets\/[^/]+|tables\/[^/]+|workbook)\.xml$/i.test(p)) continue;
    const xml = await swbAnonText(zip, p);
    const out = xml.replace(/(<(?:f|calculatedColumnFormula|totalsRowFormula|definedName)\b[^>]*>)([^<]*)(<\/(?:f|calculatedColumnFormula|totalsRowFormula|definedName)>)/g, (all, a, body, c) => {
      const f0 = swbAnonDecode(body);
      const f1 = fix(f0);
      return f1 === f0 ? all : `${a}${swbAnonEncodeText(f1)}${c}`;
    });
    if (out !== xml) zipWriteUtf8Xml(zip, p, out);
  }
  return renames.length;
}

// Gdzie dokładnie zostały oryginały. Zwraca listę wpisów:
// { kind, sheet?, label?, items:[{ term, refs:[{ ref, header, formula }] }] }
// oraz unread: { images, embedded, signature, parts } — czy są części, których nie dało się odczytać, i ile przeczytano.
// terms: szukane teksty i (typ number) krótkie liczby, których szukamy tylko w kopiach danych: pamięci tabel przestawnych i wykresów.
//  kind: "cells" (komórki arkusza), "sheetOther" (lista wyboru, nagłówek wydruku… w arkuszu),
//        "sheetName", "definedName", "tableName", "tableColumn", "appTitles", "part".
async function swbAnonLocateLeaks(zip, terms, sheetPaths, ctx = {}) {
  const res = swbAnonLeakRegex(terms), numbers = new Set([...terms].filter((t) => typeof t === "number"));
  const out = [], unread = { images: false, embedded: false, signature: false, parts: 0 };
  const sst = await swbAnonSharedStrings(zip, unread);
  if (sst.path) unread.parts++;
  const headerCells = ctx.headerCells || new Set();
  const protectedCells = ctx.protectedCells || new Set();
  const covered = new Set([sst.path, ...Object.values(sheetPaths)]);
  // nazwy w strukturze pliku: odwołanie do nazwy zakresu w liście wyboru (=porządkowi) to nie dane
  const structNames = new Set();
  const wbXml = (await swbAnonScanText(zip, "xl/workbook.xml", unread)) || "";
  [...wbXml.matchAll(/<(?:definedName|sheet)\b[^>]*\bname="([^"]*)"/g)].forEach((m) => structNames.add(swbAnonDecode(m[1]).toLowerCase()));
  for (const p of Object.keys(zip.files)) {
    if (!/^xl\/tables\/[^/]+\.xml$/i.test(p)) continue;
    const tx = await swbAnonScanText(zip, p);
    swbAnonTagNames(tx, "tableColumn|table").forEach((n) => structNames.add(n.toLowerCase()));
  }
  const quote = (x) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/'/g, "''?");
  const structRe = structNames.size ? new RegExp(`(?<![\\p{L}\\p{N}_\\]])(?:${[...structNames].filter(Boolean).sort((a, b) => b.length - a.length).map(quote).join("|")})(?![\\p{L}\\p{N}_])`, "giu") : null;
  // Nazwy z formuł i atrybutów bez nazw z tego pliku (raport wymienia je osobno, nie są danymi). Odwołanie do innego pliku zostaje całe,
  // nawet gdy folder nazywa się jak arkusz: '[C:\Users\Kowalski\a.xlsx]Arkusz1'!A1, [Kowalski.xlsx]Arkusz1!A1.
  const foreign = (/** @type {string} */ names) => {
    if (!structRe) return names;
    let text = "", pos = 0;
    for (const m of names.matchAll(/'(?:[^']|'')*'(?=!)|\[[^[\]]*\](?:[\p{L}\p{N}_.]+(?=!)|![\p{L}\p{N}_.\\]+)/gu)) {
      if (!m[0].includes("[")) continue;
      text += names.slice(pos, m.index).replace(structRe, "\u0001") + m[0];
      pos = m.index + m[0].length;
    }
    return text + names.slice(pos).replace(structRe, "\u0001");
  };
  const addItems = (entry, terms, refInfo) => {
    terms.forEach((term) => {
      let it = entry.items.find((x) => x.term.toLowerCase() === term.toLowerCase());
      if (!it) { it = { term, refs: [] }; entry.items.push(it); }
      if (refInfo) it.refs.push(refInfo);
    });
  };
  const push = (entry, terms) => { addItems(entry, terms); if (entry.items.length) out.push(entry); };
  const usedStrings = new Set();
  for (const [sheetName, path] of Object.entries(sheetPaths)) {
    const xml = await swbAnonScanText(zip, path, unread);
    if (!xml) continue;
    unread.parts++;
    /** @type {{ kind: string, sheet: string, items: any[] }} */
    const cellsEntry = { kind: "cells", sheet: sheetName, items: [] };
    const cells = []; // [adres, widoczny tekst, treść formuły i reszta komórki, czy ma formułę]
    const rest = swbAnonEachCell(xml, (ref, attrs, inner) => {
      const text = swbAnonCellText(attrs, inner, sst.list);
      if (/\bt="s"/.test(attrs)) usedStrings.add(Number((inner.match(/<v\b[^>]*>([^<]*)<\/v>/) || [])[1]));
      let hidden = inner.replace(/<v\b[^>]*>[^<]*<\/v>|<is\b[^>]*>([\s\S]*?)<\/is>/g, (m, is) => (is && is.match(/<rPh\b[\s\S]*?<\/rPh>/g) || []).join("")).trim();
      const hasFormula = /<f(?=[\s/>])/.test(hidden);
      if (hidden) {
        const [data, names] = swbAnonSplitNames(hidden);
        hidden = `${swbAnonJoinedText(data)}\u0001${foreign(names)}`;
      }
      if (text || hidden) cells.push([ref, text, hidden, hasFormula]);
    });
    // najpierw wszystkie komórki naraz (w czystym arkuszu na tym koniec), potem blokami, a pojedynczo tylko w bloku ze śladem
    const dirty = (/** @type {any[][]} */ part) => swbAnonLeaksIn(part.map((c) => `${c[1]}\u0001${c[2]}`).join("\u0001"), res).length > 0;
    const suspects = [];
    if (dirty(cells)) for (let i = 0; i < cells.length; i += 100) { const part = cells.slice(i, i + 100); if (dirty(part)) suspects.push(...part); }
    suspects.forEach(([ref, text, hidden, hasFormula]) => {
      const shown = swbAnonLeaksIn(text, res), inside = swbAnonLeaksIn(hidden, res);
      if (!shown.length && !inside.length) return;
      const key = `${sheetName}!${ref}`, header = headerCells.has(key) || protectedCells.has(key);
      addItems(cellsEntry, shown, { ref, header, formula: hasFormula });
      addItems(cellsEntry, inside.filter((t) => !shown.some((x) => x.toLowerCase() === t.toLowerCase())), { ref, header, inFormula: hasFormula });
    });
    // nagłówki osobno (struktura), dane osobno
    /** @type {{ kind: string, sheet: string, structural: boolean, items: any[] }} */
    const hdr = { kind: "cells", sheet: sheetName, structural: true, items: [] };
    cellsEntry.items = cellsEntry.items.filter((it) => {
      const data = it.refs.filter((r) => !r.header);
      const heads = it.refs.filter((r) => r.header);
      if (heads.length) hdr.items.push({ term: it.term, refs: heads });
      it.refs = data;
      return data.length > 0;
    });
    if (cellsEntry.items.length) out.push(cellsEntry);
    if (hdr.items.length) out.push(hdr);
    const [data, names] = swbAnonSplitNames(rest);
    const otherNames = swbAnonLeaksIn(swbAnonNameWords(foreign(names)), res);
    const otherStruct = swbAnonLeaksIn(swbAnonNameWords(names), res).filter((t) => !otherNames.some((x) => x.toLowerCase() === t.toLowerCase()));
    const otherData = [...swbAnonLeaksIn(swbAnonReadable(data), res), ...otherNames];
    if (otherData.length) { const e = { kind: "sheetOther", sheet: sheetName, items: [] }; addItems(e, otherData); out.push(e); }
    if (otherStruct.length) { const e = { kind: "sheetOther", sheet: sheetName, structural: true, items: [] }; addItems(e, otherStruct); out.push(e); }
  }
  const strays = (data, names) => [...swbAnonLeaksIn(swbAnonDecode(data), res), ...swbAnonLeaksIn(swbAnonNameWords(foreign(names)), res)];
  for (const p of Object.keys(zip.files).sort()) {
    const file = zip.files[p];
    // nazwa samej części („media/Jan Kowalski.png”) i jej opis w archiwum
    push({ kind: "part", label: p, items: [] }, swbAnonLeaksIn(`${swbAnonNameWords(p)}\u0001${file.comment || ""}`, res));
    if (file.dir || covered.has(p)) continue;
    if (numbers.size && /^xl\/(?:pivotCache|charts)\/[^/]+\.xml$/i.test(p)) {
      const values = [...(await swbAnonScanText(zip, p) || "").matchAll(/<n\b[^>]*?\sv="([^"]*)"|\s(?:min|max)Value="([^"]*)"|<(?:[\w.-]+:)?v>([^<]*)</g)].map((m) => Number(m[1] ?? m[2] ?? m[3]));
      push({ kind: "part", label: p, items: [] }, [...numbers].filter((n) => values.includes(n)).map(String));
    }
    if (p === "xl/workbook.xml") {
      unread.parts++;
      const raw = wbXml;
      const kinds = /** @type {[string, string[]][]} */ ([
        ["sheetName", [...raw.matchAll(/<sheet\b[^>]*\bname="([^"]*)"/g)].map((m) => swbAnonDecode(m[1]))],
        ["definedName", [...raw.matchAll(/<definedName\b[^>]*\bname="([^"]*)"/g)].map((m) => swbAnonDecode(m[1]))],
      ]);
      kinds.forEach(([kind, list]) => push({ kind, label: null, structural: true, items: [] }, list.flatMap((txt) => swbAnonLeaksIn(swbAnonNameWords(txt), res))));
      // treść i opisy nazw (comment, description, help…); Tabela3[mikrofony] to kolumna tabeli, nie dane
      const NAMES = /<definedName\b[^>]*>[^<]*<\/definedName>/g;
      const [data, names] = swbAnonSplitNames((raw.match(NAMES) || []).map((x) => x.replace(/\sname="[^"]*"/, "")).join(" "));
      push({ kind: "part", label: "definedNameValue", items: [] }, strays(data, names));
      push({ kind: "part", label: "customView", items: [] }, [...raw.matchAll(/<customWorkbookView\b[^>]*?\sname="([^"]*)"/g)].flatMap((m) => swbAnonLeaksIn(swbAnonDecode(m[1]), res)));
      // cała reszta: ścieżka pliku, „zarezerwował”, rozszerzenia
      const rest = raw.replace(NAMES, "").replace(/(<(?:sheet|customWorkbookView)\b[^>]*?\sname=")[^"]*/g, "$1");
      push({ kind: "part", label: p, items: [] }, swbAnonLeaksIn(swbAnonReadable(rest), res)); // ścieżki („C:\Users\JanKowalski”) dzieli na słowa swbAnonLeaksIn
      continue;
    }
    if (/^xl\/tables\/[^/]+\.xml$/i.test(p)) {
      unread.parts++;
      const raw = await swbAnonScanText(zip, p, unread) || "";
      const tname = swbAnonDecode((raw.match(/<table\b[^>]*\bdisplayName="([^"]*)"/) || [])[1] || p);
      push({ kind: "tableName", label: tname, structural: true, items: [] }, swbAnonTagNames(raw, "table").flatMap((n) => swbAnonLeaksIn(swbAnonNameWords(n), res)));
      push({ kind: "tableColumn", label: tname, structural: true, items: [] }, [...raw.matchAll(/<tableColumn\b[^>]*\bname="([^"]*)"/g)].flatMap((m) => swbAnonLeaksIn(swbAnonNameWords(swbAnonDecode(m[1])), res)));
      // filtr i formuły tabeli to dane, nie nazwy: dawniej nazwisko w zapamiętanym filtrze przechodziło jako „czysto”
      push({ kind: "part", label: p, items: [] }, strays(...swbAnonSplitNames(raw)));
      continue;
    }
    if (p === "docProps/app.xml") {
      // lista nazw arkuszy i zakresów to nazwy; firma, menedżer i reszta to dane
      let titles = "";
      unread.parts++;
      const rest = (await swbAnonScanText(zip, p, unread) || "").replace(/<((?:[\w.-]+:)?TitlesOfParts)\b[^>]*>[\s\S]*?<\/\1>/g, (m) => { titles += m; return ""; });
      push({ kind: "appTitles", label: p, structural: true, items: [] }, swbAnonLeaksIn(swbAnonDecode(titles), res));
      push({ kind: "part", label: p, items: [] }, swbAnonLeaksIn(swbAnonDecode(rest), res));
      continue;
    }
    // podpis ma certyfikat (base64) z nazwiskiem podpisującego: osobna uwaga zamiast „osadzonych obiektów”
    const signature = /^_xmlsignatures\//i.test(p);
    if (signature) unread.signature = true;
    for (const part of await swbAnonScanPart(await file.async("uint8array"), p, res, signature ? { parts: 0 } : unread)) push({ kind: "part", label: part.label, items: [] }, part.found);
  }
  push({ kind: "part", label: "ZIP", items: [] }, swbAnonLeaksIn(/** @type {any} */ (zip).comment, res));
  // teksty z sharedStrings bez żadnej komórki, zapis fonetyczny i dopiski
  if (sst.path) push({ kind: "part", label: sst.path, items: [] }, swbAnonLeaksIn(`${sst.list.filter((t, i) => !usedStrings.has(i)).join("\u0001")}\u0001${swbAnonReadable(sst.rest)}`, res));
  return { located: out, unread };
}

// Notatki (comments + VML) i komentarze wątkowe jednego arkusza.
async function swbAnonSheetNotes(zip, sheetPath, mode, rewrite, authorOut, bump, editCt) {
  const dir = sheetPath.slice(0, sheetPath.lastIndexOf("/"));
  const relsPath = swbAnonRelsPathOf(sheetPath);
  let rels = await swbAnonText(zip, relsPath);
  if (!rels) return;
  const list = parseRelsList(rels);
  let sheetXml = null;
  for (const r of list) {
    if (r.external) continue;
    const isComments = /\/comments$/i.test(r.type);
    const isThreaded = /\/threadedComment$/i.test(r.type);
    const isVml = /\/vmlDrawing$/i.test(r.type);
    if (!isComments && !isThreaded && !(isVml && mode === "remove")) continue;
    const p = resolvePartPath(dir, r.target);
    const f = zip.file(p);
    if (mode === "remove") {
      if (isVml) {
        // VML samych notatek (bez kontrolek formularza) usuwamy razem z notatkami
        const vml = f ? await f.async("string") : "";
        if (/ObjectType="(?!Note)/.test(vml)) continue;
        sheetXml = removeLegacyDrawing(sheetXml ?? (await swbAnonText(zip, sheetPath)));
      }
      let removed = 0;
      if (f) { removed = isComments ? ((await f.async("string")).match(/<comment\b/g) || []).length : isThreaded ? ((await f.async("string")).match(/<threadedComment\b/g) || []).length : 0; zip.remove(p); }
      rels = relsRemove(rels, r.id);
      editCt((ct) => (ct ? ctRemoveOverride(ct, `/${p}`) : ct));
      const sub = swbAnonRelsPathOf(p);
      if (zip.file(sub)) zip.remove(sub);
      bump("notesRemoved", removed);
      continue;
    }
    if (!f) continue;
    let xml = await f.async("string");
    if (isComments) {
      const a = swbAnonRewriteTextNodes(xml, /(<author>)([^<]*)(<\/author>)/g, authorOut);
      // tekst notatki bywa w kilku przebiegach; zaczyna się często od „Autor:” — przepisujemy każdy <t>
      const t = swbAnonRewriteTextNodes(a.xml, /(<t\b[^>]*>)([^<]*)(<\/t>)/g, rewrite);
      xml = t.xml;
      bump("authors", a.count);
      bump("notes", t.count);
    } else {
      const t = swbAnonRewriteTextNodes(xml, /(<(?:[\w]+:)?text>)([^<]*)(<\/(?:[\w]+:)?text>)/g, rewrite);
      xml = t.xml;
      bump("notes", t.count);
    }
    zipWriteUtf8Xml(zip, p, xml);
  }
  if (mode === "remove") {
    if (sheetXml !== null) zipWriteUtf8Xml(zip, sheetPath, sheetXml);
    if (parseRelsList(rels).length) zipWriteUtf8Xml(zip, relsPath, rels);
    else zip.remove(relsPath);
  }
}
