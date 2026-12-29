// cf-rules-edit-test.js — dodawanie, zmiana i usuwanie reguł kolorów w pliku (app/cf-rules.js) bez przeglądarki.
//   node scripts/cf-rules-edit-test.js          SEED=7 RUNS=2000 node scripts/cf-rules-edit-test.js
// TO NIE MOŻE SIĘ STAĆ:
// 1. Excel zgłasza uszkodzony plik: reguła w złym miejscu arkusza, zły licznik stylów, pusty pojemnik x14
//    (miejsce i liczniki sprawdza walidator Office, gdy jest .NET),
// 2. znika albo zmienia się choć znak w regule, której nikt nie ruszał (paski, ikony, skale, x14); zmienić się może tylko numer
//    kolejności, a sama kolejność nie,
// 3. styl istniejącej reguły zmienia się, znika albo zmienia numer (dopisujemy tylko na końcu),
// 4. zmienia się cokolwiek poza regułami: komórki, scalenia, listy wyboru, inne arkusze, pozostałe części pliku,
// 5. zmiana albo usunięcie trafia w inną regułę niż wskazana, także gdy plik ma już inne reguły niż panel,
// 6. liczba z przecinkiem trafia do pliku inaczej niż z kropką; tekst z &, <, ", ' psuje plik,
// 7. usunięcie paska danych zostawia jego połowę w <extLst>,
// 8. reguła tabeli przestawnej ma w niej inny numer niż w arkuszu.
const fs = require("fs");
const os = require("os");
const path = require("path");
const vm = require("vm");
const root = path.join(__dirname, "..");
const JSZip = require(path.join(root, "lib", "jszip.min.js"));
global.FormulaEngine = require("../app/formula-engine.js");
const C = require("../app/cf-rules.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const { DOMParser } = require("./mini-dom.js");

const fails = [];
const check = (name, ok, got) => { if (!ok) fails.push(name); console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${typeof got === "string" ? got : JSON.stringify(got)}`}`); };

// czytnik reguł aplikacji: panel bierze z niego numery reguł
const cellAt = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); let n = 0; for (const ch of m[1]) n = n * 26 + ch.charCodeAt(0) - 64; return { r: Number(m[2]) - 1, c: n - 1 }; };
const range = (ref) => { const [a, b] = ref.split(":"); return { s: cellAt(a), e: cellAt(b || a) }; };
const app = vm.createContext({ console, DOMParser, XLSX: { utils: { decode_range: range } }, colorFromStyleNode: (n) => n.rgb || null, currentTables: {} });
vm.runInContext(fs.readFileSync(path.join(root, "app", "conditional-formatting.js"), "utf8"), app);
const appRules = (xml) => app.parseSheetCF(xml, null).flatMap((b) => b.rules.map((r) => ({ ...r, ranges: b.ranges })));

const PERIODS = require("./cf-dates-excel.json").rules.filter((r) => r.name.startsWith("tp:"));
let seed = Number(process.env.SEED || 20261228);
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
const int = (n) => Math.floor(rnd() * n);
const pick = (list) => list[int(list.length)];
const some = (p) => rnd() < p;

// ── losowe pliki ──────────────────────────────────────────────────────────────
const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const XM = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"';
const guid = (n) => `{0000${String(n).padStart(4, "0")}-1111-4222-8333-444444444444}`;
const ref = () => { const c = int(6), r = int(20); return some(0.3) ? O.colName(c + 1) + (r + 1) : `${O.colName(c + 1)}${r + 1}:${O.colName(c + 1 + int(3))}${r + 1 + int(12)}`; };
const sqref = () => Array.from({ length: some(0.25) ? 2 + int(2) : 1 }, ref).join(" ");
function randomTail(p) {
  let pri = 0, id = 0;
  const next = () => { pri += some(0.2) ? 2 + int(3) : 1; return pri; };
  const ext = [];
  const plain = (sq) => pick([
    () => `<${p}cfRule type="cellIs" dxfId="${int(3)}" priority="${next()}" operator="${pick(["greaterThan", "lessThan", "equal", "notEqual"])}"><${p}formula>${pick(["5", "1.5", '"a &amp; b"', "$H$1", "TODAY()"])}</${p}formula></${p}cfRule>`,
    () => `<${p}cfRule type="cellIs" dxfId="${int(3)}" priority="${next()}" stopIfTrue="1" operator="between"><${p}formula>1</${p}formula><${p}formula>9</${p}formula></${p}cfRule>`,
    () => `<${p}cfRule type="expression" dxfId='${int(3)}' priority='${next()}'><${p}formula>A1&gt;"x > y"</${p}formula></${p}cfRule>`,
    () => `<${p}cfRule type="containsText" dxfId="1" priority="${next()}" operator="containsText" text="a > b"><${p}formula>NOT(ISERROR(SEARCH("a &gt; b",A1)))</${p}formula></${p}cfRule>`,
    () => `<${p}cfRule type="duplicateValues" dxfId="2" priority="${next()}"/>`,
    () => `<${p}cfRule type="colorScale" priority="${next()}"><${p}colorScale><${p}cfvo type="min"/><${p}cfvo type="max"/><${p}color rgb="FFFF0000"/><${p}color rgb="FF00FF00"/></${p}colorScale></${p}cfRule>`,
    () => `<${p}cfRule type="iconSet" priority="${next()}"><${p}iconSet iconSet="3Arrows"><${p}cfvo type="percent" val="0"/><${p}cfvo type="percent" val="33"/><${p}cfvo type="percent" val="67"/></${p}iconSet></${p}cfRule>`,
    () => {
      const g = guid(++id);
      ext.push(`<x14:conditionalFormatting ${XM}><x14:cfRule type="dataBar" id="${g}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>${sq}</xm:sqref></x14:conditionalFormatting>`);
      return `<${p}cfRule type="dataBar" priority="${next()}"><${p}dataBar><${p}cfvo type="min"/><${p}cfvo type="max"/><${p}color rgb="FF638EC6"/></${p}dataBar><${p}extLst><${p}ext ${X14} uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${g}</x14:id></${p}ext></${p}extLst></${p}cfRule>`;
    },
  ])();
  const blocks = Array.from({ length: int(5) }, () => { const sq = sqref(); return `<${p}conditionalFormatting sqref="${sq}">${Array.from({ length: 1 + int(3) }, () => plain(sq)).join(some(0.2) ? "\n  " : "")}</${p}conditionalFormatting>`; });
  for (let n = int(3); n > 0; n--) ext.push(`<x14:conditionalFormatting ${XM}><x14:cfRule type="expression" priority="${next()}" id="${guid(++id)}"><xm:f>A1=Inne!$A$1</xm:f><x14:dxf><${p}fill><${p}patternFill><${p}bgColor rgb="FF92D050"/></${p}patternFill></${p}fill></x14:dxf></x14:cfRule><xm:sqref>${sqref()}</xm:sqref></x14:conditionalFormatting>`);
  const exts = [
    ext.length ? `<${p}ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings>${ext.join("")}</x14:conditionalFormattings></${p}ext>` : "",
    some(0.3) ? `<${p}ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ${X14}><x14:dataValidations ${XM} count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Inne!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>Z1</xm:sqref></x14:dataValidation></x14:dataValidations></${p}ext>` : "",
  ].join("");
  return [
    some(0.3) ? `<${p}sheetProtection sheet="1" formatCells="0"/>` : "",
    some(0.4) ? `<${p}autoFilter ref="A1:F20"/>` : "",
    some(0.4) ? `<${p}mergeCells count="1"><${p}mergeCell ref="H1:I2"/></${p}mergeCells>` : "",
    some(0.2) ? `<${p}phoneticPr fontId="0" type="noConversion"/>` : "",
    blocks.join(""),
    some(0.4) ? `<${p}dataValidations count="1"><${p}dataValidation type="whole" allowBlank="1" sqref="Y1"><${p}formula1>1</${p}formula1><${p}formula2>5</${p}formula2></${p}dataValidation></${p}dataValidations>` : "",
    some(0.7) ? `<${p}pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` : "",
    exts ? `<${p}extLst>${exts}</${p}extLst>` : "",
  ].join("");
}
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
async function randomBook() {
  const p = some(0.15) ? "x:" : "";
  const zip = await JSZip.loadAsync(await O.book([{ name: "Dane & „spółka”".replace("&", "i"), tail: "" }, { name: "Drugi", tail: O.SETS.razem }]));
  let sheet = (await zip.file("xl/worksheets/sheet1.xml").async("string"));
  if (p) sheet = sheet.replace(NS, `xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`).replace(/<(\/?)(?=\w)/g, `<$1${p}`);
  if (some(0.1)) sheet = sheet.replace(new RegExp(`<${p}sheetData>[\\s\\S]*</${p}sheetData>`), `<${p}sheetData/>`);
  sheet = sheet.replace(`</${p}worksheet>`, `${randomTail(p)}</${p}worksheet>`);
  zip.file("xl/worksheets/sheet1.xml", sheet);
  let styles = await zip.file("xl/styles.xml").async("string");
  const used = /dxfId=/.test(sheet);
  if (!used) styles = pick([styles, styles.replace(/<dxfs[\s\S]*<\/dxfs>/, ""), styles.replace(/<dxfs[\s\S]*<\/dxfs>/, '<dxfs count="0"/>')]);
  if (some(0.4)) styles = styles.replace("</styleSheet>", `<tableStyles count="0" defaultTableStyle="TableStyleMedium2"/><extLst><ext uri="{46F421CA-312F-682f-3DD2-61675219B42D}" ${X14}><x14:dxfs count="1"><dxf><font><b/></font></dxf></x14:dxfs></ext></extLst></styleSheet>`);
  zip.file("xl/styles.xml", styles);
  return JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }));
}

// ── własne czytanie (nie z cf-rules.js) ───────────────────────────────────────
function facts(xml) {
  const rules = [];
  let rest = xml.replace(/<((?:\w+:)?)conditionalFormatting\b([^>]*)>([\s\S]*?)<\/\1conditionalFormatting>/g, (m, p, a, body) => {
    const sq = (a.match(/sqref="([^"]*)"/) || body.match(/<xm:sqref>([^<]*)/))[1];
    for (const b of body.match(/<(\w+:)?cfRule\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/\1cfRule>)/g) || []) rules.push({ sq, x14: p === "x14:", pri: Number((b.match(/priority=["'](\d+)/) || [0, 0])[1]), xml: b.replace(/ priority=["']\d+["']/, "") });
    return "";
  });
  for (const tag of ["x14:conditionalFormattings", "(?:x:)?ext", "(?:x:)?extLst"]) rest = rest.replace(new RegExp(`<(${tag})(?: [^>]*)?></\\1>`, "g"), "");
  return { rules, rest };
}
const key = (r) => `${r.x14}|${r.sq}|${r.xml}`;
const byPri = (rules) => rules.map((r, i) => ({ r, i })).filter(({ r }) => r.pri).sort((a, b) => a.r.pri - b.r.pri || a.i - b.i).map(({ r }) => key(r));
const dxfsOf = (xml) => { const m = xml.match(/<dxfs\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dxfs>)/); return { count: m ? Number((m[1].match(/count="(\d+)"/) || [])[1]) : null, list: m && m[2] ? m[2].match(/<dxf>[\s\S]*?<\/dxf>/g) || [] : [], rest: m ? xml.replace(m[0], "") : xml }; };
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const DAYS = ["2026-12-29", "2027-01-02", "1950-06-30", "2028-02-29"];
const day = (iso) => `DATE(${Number(iso.slice(0, 4))},${Number(iso.slice(5, 7))},${Number(iso.slice(8))})`;
const TEXTS = ["pilne", "a & b", 'z "cudzysłowem"', "<b>", "O'Neil", "żółć $1 $&", "x > y"];
function randomRule() {
  const kind = pick(["gt", "lt", "between", "eq", "eqText", "contains", "dup", "before", "after", "dbetween", "on", "past", "period"]);
  const num = () => pick([0, 5, -3, 12.5, 1000000, 0.1]);
  const text = pick(TEXTS);
  const [d1, d2] = [pick(DAYS), pick(DAYS)];
  const dated = {
    before: (at) => `AND(ISNUMBER(${at}),${at}<${day(d1)})`, after: (at) => `AND(ISNUMBER(${at}),${at}>=${day(d1)}+1)`, on: (at) => `AND(ISNUMBER(${at}),INT(${at})=${day(d1)})`,
    dbetween: (at) => `AND(ISNUMBER(${at}),${at}>=${day(d1)},${at}<${day(d2)}+1)`, past: (at) => `AND(ISNUMBER(${at}),${at}<TODAY())`,
  }[kind];
  if (dated) return { kind, values: kind === "past" ? [] : kind === "dbetween" ? [d1, d2] : [d1], expect: (p, at) => ["expression", [dated(at)]] };
  if (kind === "period") { // wzory okresów porównane z Excelem w scripts/cf-dates-excel.json
    const tp = pick(PERIODS);
    return { kind: tp.name.slice(3), values: [], period: tp.name.slice(3), expect: (p, at) => ["timePeriod", [tp.f[0].replace(/@/g, at)]] };
  }
  if (kind === "dup") return { kind, values: [], expect: (p) => ["duplicateValues", []] };
  if (kind === "contains") return { kind, values: [text], text, expect: (p, at) => ["containsText", [`NOT(ISERROR(SEARCH("${text.replace(/"/g, '""')}",${at})))`]] };
  if (kind === "eq" && some(0.3)) { const v = some(0.5); return { kind, values: [v], expect: () => ["cellIs", [v ? "TRUE" : "FALSE"]] }; }
  if (kind === "eqText") return { kind: "eq", values: [text], expect: () => ["cellIs", [`"${text.replace(/"/g, '""')}"`]] };
  const values = kind === "between" ? [num(), num()] : [num()];
  return { kind, values, expect: () => ["cellIs", values.map(String)] };
}
// Ta sama reguła dla całego wiersza: wzór z kolumną na sztywno ($AB5), także za Z i spoza kolorowanego zakresu.
function wholeRow(rule) {
  const col = pick([0, 2, 25, 26, 27, 702]);
  const name = `$${O.colName(col + 1)}`;
  const lit = (v) => (typeof v === "string" ? `"${v.replace(/"/g, '""')}"` : typeof v === "boolean" ? String(v).toUpperCase() : String(v));
  const [a, b] = rule.values;
  const own = {
    gt: (c) => `AND(ISNUMBER(${c}),${c}>${lit(a)})`, lt: (c) => `AND(ISNUMBER(${c}),${c}<${lit(a)})`, between: (c) => `AND(ISNUMBER(${c}),${c}>=${lit(a)},${c}<=${lit(b)})`,
    eq: (c) => (typeof a === "string" ? `${c}=${lit(a)}` : typeof a === "number" ? `AND(ISNUMBER(${c}),${c}=${lit(a)})` : `AND(ISLOGICAL(${c}),${c}=${lit(a)})`),
    // „powtórzone”: każdy ciągły kawałek wierszy reguły osobno; reguła do końca danych liczy do końca arkusza
    dup: (c, sq) => {
      const rows = new Set(sq.split(" ").map(range).flatMap((g) => Array.from({ length: g.e.r - g.s.r + 1 }, (_, i) => g.s.r + 1 + i)));
      const starts = [...rows].filter((r) => !rows.has(r - 1)).sort((x, y) => x - y), ends = [...rows].filter((r) => !rows.has(r + 1)).sort((x, y) => x - y);
      if (open) ends[ends.length - 1] = 1048576;
      return `AND(${c}<>"",${starts.map((r, i) => `COUNTIF(${name}$${r}:${name}$${ends[i]},${c})`).join("+")}>1)`;
    },
  }[rule.kind];
  const open = some(0.5);
  const formula = (at, sq) => { const c = `${name}${at.replace(/\D+/, "")}`; return own ? own(c, sq) : rule.expect(null, c)[1][0]; };
  return { kind: rule.kind, values: rule.values, col, open, expect: (p, at, sq) => ["expression", [formula(at, sq)]] };
}
const randomRanges = () => Array.from({ length: some(0.3) ? 2 + int(3) : 1 }, () => range(ref()));
const toRef = (g) => { const a = O.colName(g.s.c + 1) + (g.s.r + 1), b = O.colName(g.e.c + 1) + (g.e.r + 1); return a === b ? a : `${a}:${b}`; };

let failed = 0;
async function randomChange(n, keep) {
  const zip = await randomBook();
  const path1 = "xl/worksheets/sheet1.xml";
  const parts = Object.keys(zip.files).filter((f) => !zip.files[f].dir);
  const before = Object.fromEntries(await Promise.all(parts.map(async (f) => [f, await zip.file(f).async("string")])));
  const sheet = "Dane i „spółka”";
  const was = facts(before[path1]);
  const listed = appRules(before[path1]);
  const bad = (why) => { if (failed++ < 6) console.log(`✗ przebieg ${n}: ${why}\n   było: ${O.tailOf(before[path1])}\n   jest: ${O.tailOf(after?.[path1] || "")}`); return false; };
  let after = null;
  // numer reguły w aplikacji = numer elementu w pliku
  if (listed.some((r) => { const f = was.rules[r.pos]; return !f || f.x14 !== r.x14 || f.pri !== r.priority; })) return bad("inne numery reguł w czytniku");
  const own = listed.filter((r) => C.describe(r));
  const removable = listed.filter((r) => !(r.x14 && listed.some((q) => !q.x14 && q.link === r.link)));
  const op = pick(["add", "add", removable.length ? "remove" : "add", own.length ? "edit" : "add"]);
  const plain = randomRule();
  const rule = some(0.45) ? wholeRow(plain) : plain;
  const style = pick(Object.values(C.STYLES));
  const ranges = randomRanges();
  const target = op === "remove" ? pick(removable) : op === "edit" ? pick(own) : null;
  const change = { sheet };
  if (op === "add") change.add = { ranges, kind: rule.kind, values: rule.values, style, ...(rule.col != null && { col: rule.col, open: rule.open }) };
  if (op === "remove") change.remove = { pos: target.pos, sig: C.sigOf(target) };
  const newRange = op === "edit" && some(0.5), newStyle = op === "edit" && some(0.5);
  if (op === "edit") change.edit = { pos: target.pos, sig: C.sigOf(target), kind: rule.kind, values: rule.values, ...(rule.col != null && { col: rule.col, open: rule.open }), ...(newRange && { ranges }), ...(newStyle && { style }) };
  await C.apply(zip, change);
  const saved = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }));
  after = Object.fromEntries(await Promise.all(Object.keys(saved.files).filter((f) => !saved.files[f].dir).map(async (f) => [f, await saved.file(f).async("string")])));
  const now = facts(after[path1]);
  if (keep) keep.push({ op, buf: await zip.generateAsync({ type: "nodebuffer" }) });

  if (Object.keys(after).join() !== parts.join()) return bad("inne części pliku");
  if (parts.some((f) => f !== path1 && f !== "xl/styles.xml" && after[f] !== before[f])) return bad("zmieniona inna część pliku");
  if (now.rest.replace(/\s+/g, " ") !== was.rest.replace(/\s+/g, " ")) return bad("zmiana poza regułami");
  if (/<(x14:conditionalFormattings|(?:x:)?ext|(?:x:)?extLst|(?:x:)?conditionalFormatting|x14:conditionalFormatting)(?: [^>]*)?>\s*(?:<xm:sqref>[^<]*<\/xm:sqref>)?<\/\1>/.test(after[path1])) return bad("pusty pojemnik");
  const s0 = dxfsOf(before["xl/styles.xml"]), s1 = dxfsOf(after["xl/styles.xml"]);
  if (s0.list.some((x, i) => s1.list[i] !== x)) return bad("zmieniony albo przestawiony styl");
  if (s1.rest !== s0.rest) return bad("zmiana w stylach poza listą dxf");
  if (s1.list.length && s1.count !== s1.list.length) return bad("zły licznik stylów");
  if (op === "remove" && after["xl/styles.xml"] !== before["xl/styles.xml"]) return bad("usunięcie zmieniło style");

  // reguły nieruszane: ten sam tekst, zakres i kolejność
  const at = target ? was.rules[target.pos] : null;
  const others = was.rules.filter((r, i) => i !== target?.pos && !(op === "remove" && target.link && !target.x14 && r.x14 && r.xml.includes(target.link)));
  const fresh = now.rules.slice();
  for (const o of others) { const twin = fresh.findIndex((r) => key(r) === key(o) && r.pri === o.pri); const i = twin >= 0 ? twin : fresh.findIndex((r) => key(r) === key(o)); if (i < 0) return bad(`zmieniona cudza reguła ${key(o)}`); fresh.splice(i, 1); }
  if (fresh.length !== (op === "remove" ? 0 : 1)) return bad("zła liczba reguł");
  const mine = fresh[0];
  const order = byPri(now.rules).filter((k) => !mine || k !== key(mine));
  if (order.join("\n") !== byPri(others).filter((k) => !mine || k !== key(mine)).join("\n")) return bad("zmieniona kolejność reguł");
  if (!mine) return true;

  // nowa albo zmieniona reguła
  if (op === "add" && now.rules.some((r) => r !== mine && r.pri && r.pri <= mine.pri)) return bad("nowa reguła nie jest pierwsza");
  if (op === "edit" && mine.pri !== at.pri) return bad("zmiana reguły przestawiła kolejność");
  const wantSq = op === "add" || newRange ? ranges.map(toRef).join(" ") : at.sq;
  if (mine.sq !== wantSq) return bad(`zakres ${mine.sq} zamiast ${wantSq}`);
  const back = appRules(after[path1]).find((r) => r.pos === now.rules.indexOf(mine));
  const cells = wantSq.split(" ").map(range);
  const corner = toRef({ s: { r: Math.min(...cells.map((g) => g.s.r)), c: Math.min(...cells.map((g) => g.s.c)) }, e: { r: Math.min(...cells.map((g) => g.s.r)), c: Math.min(...cells.map((g) => g.s.c)) } });
  const [type, formulas] = rule.expect(null, corner, wantSq);
  if (back.type !== type || back.formulas.join("|") !== formulas.join("|") || (rule.text && back.text !== rule.text) || back.timePeriod !== (rule.period || "")) return bad(`treść ${mine.xml}`);
  if (formulas.some((f) => !mine.xml.includes(`formula>${esc(f)}<`))) return bad("zły zapis formuły");
  const said = C.describe(back);
  // warunek na tej samej jednej kolumnie, którą koloruje: to nie jest „cały wiersz”, więc reguła zostaje „z Excela”
  if (rule.col != null && cells.every((g) => g.s.c === rule.col && g.e.c === rule.col)) { if (said) return bad(`sama kolumna z warunkiem opisana jako cały wiersz: ${JSON.stringify(said)}`); }
  else if (!said || said.kind !== rule.kind || said.col !== rule.col || JSON.stringify(said.values) !== JSON.stringify(rule.values)) return bad(`panel czyta ${JSON.stringify(said)}`);
  const dxf = s1.list[back.dxfId];
  if (op === "add" || newStyle ? !(dxf.includes(style.font) && dxf.includes(style.fill)) : back.dxfId !== target.dxfId) return bad("zły kolor");
  if (op === "edit" && back.stopIfTrue !== target.stopIfTrue) return bad("zgubione „zatrzymaj”");
  return true;
}

const tailBook = async (tail) => JSZip.loadAsync(await O.book([{ name: "a", tail }]));
const sheetOf = (zip) => zip.file("xl/worksheets/sheet1.xml").async("string");
const ADD = { ranges: [range("A2:A9")], kind: "gt", values: [5], style: C.STYLES.red };
const thrown = async (fn) => { try { await fn(); return ""; } catch (e) { return e.message; } };

(async () => {
  const RUNS = Number(process.env.RUNS || 600);
  const kept = [];
  let good = 0;
  for (let n = 0; n < RUNS; n++) if (await randomChange(n, n < 40 ? kept : null).catch((e) => { if (failed++ < 6) console.log(`✗ przebieg ${n}: ${e.stack}`); return false; })) good++;
  check(`${RUNS} losowych plików: dodana, zmieniona albo usunięta jedna reguła, reszta bez zmian`, good === RUNS, `${RUNS - good} złych`);

  // pasek danych: druga połowa w <extLst> znika razem z regułą, a pojemniki nie zostają puste
  const bar = (id, sq) => [`<conditionalFormatting sqref="${sq}"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext ${X14} uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting>`,
    `<x14:conditionalFormatting ${XM}><x14:cfRule type="dataBar" id="${id}"><x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>${sq}</xm:sqref></x14:conditionalFormatting>`];
  const [b1, e1] = bar(guid(1), "A1:A9");
  let zip = await tailBook(`${b1}<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings>${e1}</x14:conditionalFormattings></ext></extLst>`);
  let list = appRules(await sheetOf(zip));
  await C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(list.find((r) => r.pos === 0)) } });
  check("usunięty pasek danych znika w całości", O.tailOf(await sheetOf(zip)) === "", O.tailOf(await sheetOf(zip)));

  // panel pokazuje stan sprzed zmiany pliku: reguła o innej treści zostaje
  zip = await tailBook(O.SETS.obok);
  list = appRules(await sheetOf(zip));
  const old = await sheetOf(zip);
  check("inna reguła pod tym numerem: odmowa", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(list.find((r) => r.pos === 1)) } })) === "cfRuleGone" && await sheetOf(zip) === old);
  check("reguły, której już nie ma: odmowa", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 7, sig: "" } })) === "cfRuleGone");

  // tabela przestawna: nowy numer w obu miejscach, a jej reguły nie da się usunąć
  zip = await tailBook('<conditionalFormatting pivot="1" sqref="B2:B5"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>');
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`);
  zip.file("xl/pivotTables/pivotTable1.xml", '<pivotTableDefinition><conditionalFormats count="1"><conditionalFormat priority="1"><pivotAreas count="0"/></conditionalFormat></conditionalFormats></pivotTableDefinition>');
  list = appRules(await sheetOf(zip));
  check("reguła tabeli przestawnej: bez usuwania", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(list[0]) } })) === "cfRulePivot" && !C.describe(list[0]));
  await C.apply(zip, { sheet: "a", add: ADD });
  check("reguła tabeli przestawnej: ten sam nowy numer w arkuszu i w tabeli", /pivot="1"[^>]*><cfRule[^>]*priority="2"/.test(await sheetOf(zip)) && (await zip.file("xl/pivotTables/pivotTable1.xml").async("string")).includes('<conditionalFormat priority="2">'));

  // plik bez stylów (proste eksporty)
  zip = await tailBook("");
  zip.remove("xl/styles.xml");
  zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml").async("string")).replace(/<Override PartName="\/xl\/styles.xml"[^>]*>/, ""));
  zip.file("xl/_rels/workbook.xml.rels", (await zip.file("xl/_rels/workbook.xml.rels").async("string")).replace(/<Relationship [^>]*styles.xml"\/>/, ""));
  await C.apply(zip, { sheet: "a", add: ADD });
  check("plik bez stylów dostaje style, wpis i odnośnik", (await zip.file("xl/styles.xml").async("string")).includes(C.STYLES.red.fill) && (await zip.file("[Content_Types].xml").async("string")).includes("styles+xml") && /styles" Target="styles.xml"/.test(await zip.file("xl/_rels/workbook.xml.rels").async("string")));
  kept.push({ op: "bez stylów", buf: await zip.generateAsync({ type: "nodebuffer" }) });

  // dziesięć zmian koloru tam i z powrotem nie mnoży stylów
  zip = await tailBook("");
  await C.apply(zip, { sheet: "a", add: ADD });
  for (let i = 0; i < 10; i++) { const r = appRules(await sheetOf(zip))[0]; await C.apply(zip, { sheet: "a", edit: { pos: 0, sig: C.sigOf(r), kind: "gt", values: [i], style: i % 2 ? C.STYLES.red : C.STYLES.blue } }); }
  check("zmiana koloru tam i z powrotem: dwa nowe style, nie jedenaście", dxfsOf(await zip.file("xl/styles.xml").async("string")).list.length === 5);

  // cudze zapisy XML: wartość udająca atrybut, przedrostki zadeklarowane w środku pliku, pivot="true", \r\n
  const odd = {};
  const TRICK = `<conditionalFormatting sqref="A1:A9"><cfRule type="containsText" dxfId="0" text="x priority='1' " priority='1' operator="containsText"><formula>NOT(ISERROR(SEARCH("x priority='1' ",A1)))</formula></cfRule></conditionalFormatting>`;
  zip = odd.apostrofy = await tailBook(TRICK);
  await C.apply(zip, { sheet: "a", add: ADD });
  check("tekst reguły z „priority='1'” zostaje, rośnie tylko prawdziwy numer", (await sheetOf(zip)).includes(`${TRICK.slice(0, TRICK.indexOf(" priority='1' operator"))} priority="2" operator`), O.tailOf(await sheetOf(zip)));
  const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  zip = odd.przedrostki = await tailBook("");
  const local = (await sheetOf(zip)).replace("<sheetData>", `<y:sheetData xmlns:y="${MAIN}">`).replace("</sheetData>", "</y:sheetData>").replace(/<(\/?)(row|c|v|is|t|f)(?=[ >/])/g, "<$1y:$2");
  zip.file("xl/worksheets/sheet1.xml", local);
  zip.file("xl/styles.xml", (await zip.file("xl/styles.xml").async("string")).replace(/<dxfs[\s\S]*<\/dxfs>/, `<q:dxfs xmlns:q="${MAIN}" count="0"/>`));
  await C.apply(zip, { sheet: "a", add: ADD });
  check("przedrostek tylko w <sheetData>: reguła bez niego", (await sheetOf(zip)).includes('</y:sheetData><conditionalFormatting sqref="A2:A9"><cfRule '), O.tailOf(await sheetOf(zip)));
  check("przedrostek tylko w pustym <dxfs/>: zamknięty tym samym", /<q:dxfs xmlns:q="[^"]*" count="1"><dxf>.*<\/dxf><\/q:dxfs>/.test(await zip.file("xl/styles.xml").async("string")), await zip.file("xl/styles.xml").async("string"));
  zip = await tailBook('<conditionalFormatting pivot="true" sqref="B2:B5"><cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="true" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>');
  list = appRules(await sheetOf(zip));
  check('pivot="true" i stopIfTrue="true" czytane jak "1"', list[0].pivot && list[0].stopIfTrue && await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(list[0]) } })) === "cfRulePivot");
  const cell5 = (op, f = "5") => `<conditionalFormatting sqref="B2:B5"><cfRule type="cellIs" dxfId="0" priority="1" operator="${op}"><formula>${f}</formula></cfRule></conditionalFormatting>`;
  zip = await tailBook(cell5("lessThan"));
  const gtRule = appRules(await sheetOf(await tailBook(cell5("greaterThan"))))[0];
  check("„większe” zamienione na „mniejsze” od tej samej liczby to już inna reguła", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(gtRule) } })) === "cfRuleGone");
  zip = await tailBook(cell5("equal", '"a\r\nb"'));
  check("koniec wiersza \\r\\n w regule jak w czytniku XML", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf({ ...gtRule, operator: "equal", formulas: ['"a\nb"'] }) } })) === "");
  zip = odd.brakStylow = await tailBook("");
  zip.remove("xl/styles.xml");
  for (const f of ["[Content_Types].xml", "xl/_rels/workbook.xml.rels"]) zip.file(f, (await zip.file(f).async("string")).replace("styles.xml", "wyglad.xml"));
  await C.apply(zip, { sheet: "a", add: ADD });
  check("brak pliku stylów pod nazwą z odnośnika: powstaje pod tą nazwą", !!zip.file("xl/wyglad.xml") && !zip.file("xl/styles.xml"));
  for (const [op, z] of Object.entries(odd)) kept.push({ op, buf: await z.generateAsync({ type: "nodebuffer" }) });
  if (process.env.KEEP) for (const [op, z] of Object.entries(odd)) fs.writeFileSync(path.join(process.env.KEEP, `cf-${op}.xlsx`), await z.generateAsync({ type: "nodebuffer" }));

  // które reguły panel umie zmienić
  const say = (rule) => C.describe(appRules(`<worksheet><sheetData/><conditionalFormatting sqref="A1">${rule}</conditionalFormatting></worksheet>`)[0]);
  const is = (op, ...f) => `<cfRule type="cellIs" operator="${op}" priority="1">${f.map((x) => `<formula>${x}</formula>`).join("")}</cfRule>`;
  const wz = (f) => `<cfRule type="expression" priority="1"><formula>${f}</formula></cfRule>`;
  const read = [[is("equal", "&quot;a&quot;&quot;b&quot;"), 'eq|["a\\"b"]'], [is("equal", "TRUE"), "eq|[true]"], [is("greaterThan", "-1.5E3"), "gt|[-1500]"], [is("greaterThan", "$B$1"), "null"], [is("greaterThan", "&quot;a&quot;"), "null"],
    [is("notEqual", "5"), "null"], [is("between", "1"), "null"], [is("lessThan", "TODAY()"), "null"], ['<cfRule type="containsText" operator="containsText" text="ala" priority="1"><formula>NOT(ISERROR(SEARCH($C$1,A1)))</formula></cfRule>', "null"],
    ['<cfRule type="uniqueValues" priority="1"/>', "null"], ['<cfRule type="timePeriod" timePeriod="thisMonth" priority="1"><formula>1</formula></cfRule>', "thisMonth|[]"], ['<cfRule type="timePeriod" timePeriod="inny" priority="1"/>', "null"],
    [wz("AND(ISNUMBER(A1),A1&lt;DATE(2026,12,29))"), 'before|["2026-12-29"]'], [wz("AND(ISNUMBER(A1),A1&lt;TODAY())"), "past|[]"], [wz("AND(ISNUMBER(B1),B1&lt;TODAY())"), "null"], [wz("AND(ISNUMBER(A1),A1&lt;DATE(2026,12,29),B1=1)"), "null"], [wz("A1&lt;TODAY()"), "null"],
    [wz("$D1=&quot;Pilne&quot;"), 'eq|["Pilne"]'], [wz("$D2=&quot;Pilne&quot;"), "null"], [wz("$D$1=&quot;Pilne&quot;"), "null"], [wz("$D1&gt;1000"), "null"], [wz("AND(ISNUMBER($AB1),$AB1&gt;1000)"), "gt|[1000]"], [wz("OR($D1=&quot;a&quot;,$D1=&quot;b&quot;)"), "null"],
    [wz("$D1=&quot;a&quot;&amp;&quot;b&quot;"), "null"], [wz("$D1=&quot;$D1&quot;"), 'eq|["$D1"]'],
    // daty, których nie ma w kalendarzu, i rok sprzed 1900 (Excel dodaje do niego 1900)
    ...["2026,13,1", "2026,1,366", "2026,0,5", "2026,2,30", "2026,1,0", "26,1,1", "10000,1,1", "0,1,1"].map((d) => [wz(`AND(ISNUMBER(A1),A1&lt;DATE(${d}))`), "null"]),
    [wz("AND(ISNUMBER(A1),A1&lt;DATE(1904,1,1))"), 'before|["1904-01-01"]'], [wz("AND(ISNUMBER(A1),A1&lt;DATE(9999,12,31))"), 'before|["9999-12-31"]'], [wz("AND(ISNUMBER(A1),A1&lt;DATE(2028,2,29))"), 'before|["2028-02-29"]'],
    // „powtórzona”: nowy zapis, starszy z całą kolumną, kilka kawałków; „drugie i kolejne” to inna reguła
    [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($D:$D,$D1)&gt;1)"), "dup|[]"], [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($D$1:$D$1048576,$D1)&gt;1)"), "dup|[]"], [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($D$1:$D$4,$D1)+COUNTIF($D$8:$D$9,$D1)&gt;1)"), "dup|[]"],
    [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($D$1:$D1,$D1)&gt;1)"), "null"], [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($D$5:$D$9,$D1)&gt;1)"), "null"], [wz("AND($D1&lt;&gt;&quot;&quot;,COUNTIF($E$1:$E$9,$D1)&gt;1)"), "null"]].filter(([x, want]) => { const d = say(x); return (d ? `${d.kind}|${JSON.stringify(d.values)}` : "null") !== want; });
  check("reguły ze wzorem albo innego typu zostają „z Excela”", !read.length, read);

  const D2 = [range("D2:D10")];
  check("„$D2” na samej kolumnie D to nie cały wiersz, a na A:D tak", !C.describe({ type: "expression", formulas: ['$D2="Pilne"'], ranges: D2 }) && C.describe({ type: "expression", formulas: ['$D2="Pilne"'], ranges: [range("A2:D10")] })?.col === 3);

  // „dziś” i „wczoraj” bez wzoru różnią się tylko nazwą okresu
  const period = (tp) => `<conditionalFormatting sqref="A1:A9"><cfRule type="timePeriod" dxfId="0" priority="1" timePeriod="${tp}"/></conditionalFormatting>`;
  zip = await tailBook(period("yesterday"));
  const [todayRule] = appRules(await sheetOf(await tailBook(period("today")))), [yesterdayRule] = appRules(await sheetOf(zip));
  check("„dziś” zamienione na „wczoraj” to już inna reguła", await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(todayRule) } })) === "cfRuleGone" && await thrown(() => C.apply(zip, { sheet: "a", remove: { pos: 0, sig: C.sigOf(yesterdayRule) } })) === "");

  const V = require("./ooxml-validate.js");
  if (!V.available()) console.log("  (bez .NET: walidator Office pominięty)");
  else {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "cf-edit-"));
    const files = kept.map(({ op, buf }, i) => { const f = path.join(dir, `${i}-${op}.xlsx`); fs.writeFileSync(f, buf); return f; });
    const errs = V.validate(files).filter((r) => !r.ok).map((r) => [path.basename(r.file), r.error || r.errors.slice(0, 2).map(V.short)]);
    check(`walidator Office: ${files.length} plików bez błędów`, !errs.length, JSON.stringify(errs).slice(0, 1500));
    fs.rmSync(dir, { recursive: true });
  }
  if (fails.length) { console.error(`✗ zmiana reguł kolorów: ${fails.length} nie przeszło`); process.exit(1); }
  console.log("✓ zmiana reguł kolorów w pliku");
})();
