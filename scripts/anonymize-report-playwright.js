// anonymize-report-playwright.js — co mówi raport anonimizacji w oknie (app/anonymize-ui.js), od otwarcia pliku do kopii.
//   node scripts/anonymize-report-playwright.js      ENGINE=webkit MOBILE=1 (telefon 390 px)      OUT=folder: zrzuty raportów
// TO NIE MOŻE SIĘ STAĆ:
// 1. zielone „czysto”, gdy nazwisko zostało w formule, w notatce w kawałkach albo w nazwie arkusza,
// 2. zielone „czysto” bez zastrzeżenia, gdy pliku nie dało się przeczytać w całości (obrazy),
// 3. kopia po niezapisanym przebiegu „w otwartym pliku” nie szuka danych z tamtego przebiegu,
// 4. czysty plik przestaje być zgłaszany jako czysty,
// 5. zielone „czysto” w kopii po odzyskanym szkicu (danych z poprzedniej sesji apka już nie zna), przy łączach do innych plików, podpisie albo historii zmian,
// 6. ciche „Zapisano”, gdy po zapisie „w otwartym pliku” nazwisko zostało w nazwie arkusza albo części pliku nie dało się przeczytać,
// 7. nazwisko w nazwie zapisanego pliku bez słowa w raporcie.
const playwright = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const path = require("path");
const JSZip = require(path.join(__dirname, "..", "lib", "jszip.min.js"));
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium", MOBILE = !!process.env.MOBILE, OUT = process.env.OUT;
const tag = `${ENGINE}${MOBILE ? "-390" : ""}`;

// Plik jak z Excela; edit(zip) dokłada miejsca, których SheetJS nie zapisze.
async function file(name, { sheet = "Klienci", formula, note, edit } = {}) {
  const ws = XLSX.utils.aoa_to_sheet([["Imię i nazwisko", "Telefon", "Kwota"], ["Jan Kowalski", "600 123 456", 100], ["Anna Nowak", "501 222 333", 200], ["Ewa Mazur", "512 345 678", 300]]);
  if (formula) { ws.D2 = { t: "n", v: 1, f: formula }; ws["!ref"] = "A1:D4"; }
  if (note) ws.C2.c = [{ a: "Biuro", t: note }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheet);
  const zip = await JSZip.loadAsync(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  if (edit) await edit(zip);
  return { name: `${name}.xlsx`, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await zip.generateAsync({ type: "nodebuffer" }) };
}

(async () => {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const ctx = await browser.newContext({ serviceWorkers: "block", ...(MOBILE ? { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 } : { viewport: { width: 1280, height: 900 } }) });
  await ctx.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.removeItem("swb-anon-prefs-v1"); });
  const page = await ctx.newPage(), errors = [], fails = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  const check = (name, ok, got) => { console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${JSON.stringify(got)}`}`); if (!ok) fails.push(name); };
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    ensureXlsxLibs(false);
    window.showSaveFilePicker = async (o) => ({ name: o.suggestedName, createWritable: async () => ({ write: async () => {}, close: async () => {} }) });
    // na telefonie (bez okna zapisu) kopia idzie przez link pobierania
    HTMLAnchorElement.prototype.click = new Proxy(HTMLAnchorElement.prototype.click, { apply(fn, a, args) { if (!a.download) Reflect.apply(fn, a, args); } });
  });

  const open = async (f) => {
    await page.evaluate(() => { swbAnon.close(); setDirtyState(false); });
    await page.setInputFiles("#fileInput", f);
    await page.waitForFunction((n) => currentFileName === n && document.getElementById("sheetSelect")?.options?.length > 0, f.name, { timeout: 30000 });
    await page.evaluate(() => loadBtn.click());
    await page.waitForFunction(() => baseRows?.length > 0 && workbook?.SheetNames.length > 0, null, { timeout: 20000 });
  };
  // zwraca to, co widać w raporcie: zielony wiersz, ostrzeżenia, całość
  const anonymize = async (out, { traces = {}, only } = {}) => {
    await page.evaluate(() => swbAnon.open({ scope: "file" }));
    await page.evaluate(([traces, only]) => {
      const st = swbAnon.state;
      st.traces = { ...SWB_ANON_ZIP_DEFAULTS, ...traces };
      for (const t of Object.keys(st.methods)) st.methods[t] = !only || only === t ? SwbAnon.DEFAULT_METHODS[t] : "keep";
    }, [traces, only]);
    await page.click("#anonScanBtn");
    await page.waitForFunction(() => swbAnon.state.plan?.changes.length > 0, null, { timeout: 30000 });
    await page.evaluate((o) => document.querySelector(`#anonModal input[name="anonOut"][value="${o}"]`).click(), out);
    await page.click("#anonRunBtn");
    await page.waitForFunction(() => document.getElementById("anonReport")?.isConnected, null, { timeout: 60000 });
    return page.evaluate(() => {
      const box = document.getElementById("anonReport"), text = (c) => [...box.querySelectorAll(c)].map((e) => e.textContent).filter((t) => /Test szczelności/.test(t)).join(" | ");
      box.querySelectorAll("details").forEach((d) => { d.open = true; });
      return { green: text(".anon-ok"), warn: text(".anon-warn"), all: box.innerText, wide: box.scrollWidth > box.clientWidth + 1 };
    });
  };
  const shot = async (name) => { if (OUT) await (await page.$("#anonReport")).screenshot({ path: path.join(OUT, `raport-${name}-${tag}.png`) }); };

  await open(await file("czysty"));
  let r = await anonymize("copy");
  check("czysty plik: zielone „czysto”", /w żadnej części pliku/.test(r.green) && !r.warn, r);
  await shot("czysty");

  await open(await file("arkusz", { sheet: "Karta Kowalski" }));
  r = await anonymize("copy");
  check("nazwisko w nazwie arkusza: ostrzeżenie zamiast „czysto”", !r.green && /nadal są w nazwach lub nagłówkach/.test(r.warn) && /Nazwy arkuszy/.test(r.all), r);
  check("raport mieści się na szerokość", !r.wide, r);
  await shot("nazwy");

  await open(await file("notatka", { note: "Kowalski dzwonił", edit: async (z) => { const p = Object.keys(z.files).find((x) => /comments?\d*\.xml$/i.test(x)); const x = await z.file(p).async("string"); z.file(p, x.replace(/<t\b[^>]*>Kowalski dzwonił<\/t>/, "<t>Kowal</t></r><r><t>ski dzwonił</t>")); } }));
  r = await anonymize("copy");
  check("nazwisko w notatce rozcięte na kawałki: ślad", !r.green && /Notatki i komentarze[\s\S]*Kowalski/.test(r.all), r);

  await open(await file("formula", { formula: 'IF(A2="Jan Kowalski",1,0)' }));
  r = await anonymize("copy", { traces: { links: false } });
  check("nazwisko w formule (czyszczenie łączy wyłączone): ślad z adresem", !r.green && /Jan Kowalski[^\n]*D2 \(w formule\)/.test(r.all), r);
  await shot("formula");
  r = await anonymize("copy");
  check("to samo z czyszczeniem: czysto", /w żadnej części pliku/.test(r.green) && !r.warn, r);

  await open(await file("obraz", { edit: async (z) => z.file("xl/media/image1.png", Buffer.from([137, 80, 78, 71, 0])) }));
  r = await anonymize("copy");
  check("plik z obrazem: bez zielonego, z zastrzeżeniem", !r.green && /w sprawdzonych częściach/.test(r.all) && /obrazy/.test(r.all), r);
  await shot("obraz");

  // pierwszy przebieg „w otwartym pliku” zamienia osoby, drugi (kopia) tylko telefony; notatki zostają z wyboru
  await open(await file("dwa", { note: "Zapytać: Jan Kowalski" }));
  await anonymize("inplace", { traces: { notes: "keep" }, only: "person" });
  await page.waitForFunction(() => swbAnonPendingCleanup);
  r = await anonymize("copy", { traces: { notes: "keep" }, only: "phone" });
  check("kopia po przebiegu „w otwartym pliku” szuka też danych z tamtego przebiegu", !r.green && /Notatki i komentarze[\s\S]*Jan Kowalski/.test(r.all), r);
  const toast = await page.evaluate(async () => { await swbAnon.cleanOnSave(new Uint8Array(originalFileBytes)); return swbAnon.lastReport.leaks.length; });
  check("zapis po tym samym przebiegu też to zgłasza", toast > 0, toast);

  // co mówią dymki po zapisie „w otwartym pliku”
  const saveToasts = () => page.evaluate(async () => {
    const said = [], real = window.toast;
    window.toast = (m, kind) => { said.push(`${kind}: ${m}`); };
    try { await swbAnon.cleanOnSave(await buildPatchedXlsx(originalFileBytes, pendingEdits, buildSheetFormulaMaps(), {})); await new Promise((ok) => setTimeout(ok, 700)); } finally { window.toast = real; }
    return said;
  });
  await open(await file("w miejscu", { sheet: "Karta Kowalski" }));
  await anonymize("inplace");
  let said = await saveToasts();
  check("zapis: nazwisko w nazwie arkusza daje ostrzeżenie", said.length === 1 && /^warning: .*nazwach/.test(said[0]), said);
  said = await saveToasts();
  check("zapis: to samo ostrzeżenie nie wraca przy każdym zapisie", !said.length, said);
  await open(await file("w miejscu obraz", { edit: async (z) => z.file("xl/media/image1.png", Buffer.from([137, 80, 78, 71, 0])) }));
  await anonymize("inplace");
  said = await saveToasts();
  check("zapis: obrazy dają ostrzeżenie", said.length === 1 && /^warning: .*obrazy/.test(said[0]), said);
  await open(await file("w miejscu czysty"));
  await anonymize("inplace");
  said = await saveToasts();
  check("zapis czystego pliku: bez ostrzeżeń", !said.length, said);

  // szkic odzyskany po zamknięciu karty: pamięć zamian przepadła
  await open(await file("szkic", { note: "Zapytać: Jan Kowalski" }));
  await anonymize("inplace", { traces: { notes: "keep" }, only: "person" });
  await page.evaluate(() => { const d = JSON.parse(JSON.stringify(swbAnon.draftState())); swbAnonPendingCleanup = null; swbAnon.restoreDraftState(d); });
  r = await anonymize("copy", { traces: { notes: "keep" }, only: "phone" });
  check("kopia po odzyskanym szkicu: bez zielonego, z uwagą", !r.green && /odzyskanego szkicu/.test(r.all), r);
  await shot("szkic");
  said = await saveToasts();
  check("zapis po odzyskanym szkicu: ostrzeżenie", said.some((x) => /^warning: .*szkic/.test(x)), said);

  for (const [name, part, re] of [["łącza", "xl/externalLinks/externalLink1.xml", /łącza do innych plików/], ["historia", "xl/revisions/revisionLog1.xml", /historię zmian/]]) {
    await open(await file(name, { edit: async (z) => z.file(part, "<a/>") }));
    r = await anonymize("copy");
    check(`${name}: bez zielonego, z uwagą`, !r.green && re.test(r.all), r);
  }
  const signed = async (z) => { z.file("_xmlsignatures/sig1.xml", "<Signature/>"); };
  await open(await file("podpis", { edit: signed }));
  r = await anonymize("copy", { traces: { metadata: false } });
  check("podpis cyfrowy, który zostaje: bez zielonego, z uwagą", !r.green && /podpis cyfrowy/.test(r.all), r);
  r = await anonymize("copy");
  check("podpis cyfrowy usunięty: czysto", !!r.green && /podpis cyfrowy/.test(r.all), r);

  await open(await file("Umowa Jan Kowalski"));
  r = await anonymize("copy");
  check("nazwisko w nazwie zapisanej kopii: ostrzeżenie", !r.green && /Nazwa pliku zawiera/.test(r.all) && /Jan Kowalski/.test(r.all), r);
  await shot("nazwa-pliku");
  await open(await file("UmowaKowalski2024"));
  r = await anonymize("inplace");
  check("nazwisko w nazwie otwartego pliku: ostrzeżenie przed zapisem", /Nazwa pliku zawiera/.test(r.all), r);

  check("bez błędów strony", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ anonymize-report (${tag}): ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ anonymize-report (${tag})`);
})().catch((e) => { console.error("✗", e); process.exit(1); });
