// broken-file-playwright.js — uszkodzony plik albo zwykły tekst nazwany .xlsx.
//
// Dawniej: uszkodzony plik wczytywał się „pomyślnie” z częścią komórek albo pusty, tekst nazwany .xlsx
// też, a poprzednio otwarty plik tracił niezapisane zmiany, bajty do zapisu i szkic. Teraz: zrozumiały
// komunikat, a otwarty plik, jego zmiany, szkic i zapis zostają nietknięte.
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/). ENGINE=webkit, VIEW=phone (390 px).
const { chromium, webkit } = require("playwright");
const path = require("path");
const JSZip = require("../lib/jszip.min.js");
const XLSX = require("../lib/xlsx.full.min.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const PHONE = process.env.VIEW === "phone";
const SHOTS = process.env.SHOTS || "";
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const SHEET1 = "xl/worksheets/sheet1.xml";
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

function goodBook(first, rows = 200) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Imię", "Kwota"], ...Array.from({ length: rows }, (_, i) => [`${first} ${i + 1}`, i + 1])]), "Dane");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Drugi"], [5]]), "Drugi");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx", compression: true, bookSST: true }));
}
// Zmienia bajty spakowanych danych jednej części (jak przerwane pobieranie albo zły nośnik).
function damagePart(zipBytes, name, at, len) {
  const out = Buffer.from(zipBytes);
  for (let i = 0; i + 30 < out.length; i++) {
    if (out.readUInt32LE(i) !== 0x04034b50) continue;
    const n = out.readUInt16LE(i + 26);
    if (out.toString("utf8", i + 30, i + 30 + n) !== name) continue;
    const data = i + 30 + n + out.readUInt16LE(i + 28);
    for (let k = 0; k < len; k++) out[data + at + k] ^= 0x5a;
    return out;
  }
  throw new Error(`brak części ${name}`);
}
async function repack(zipBytes, change) {
  const zip = await JSZip.loadAsync(zipBytes);
  await change(zip);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

const DAMAGED = /uszkodzon/i;
const NOT_EXCEL = /nie jest plik/i;
async function brokenFiles() {
  const g = goodBook("Osoba");
  return [
    ["plik ucięty w połowie", g.subarray(0, g.length >> 1), DAMAGED],
    ["zepsute dane arkusza", damagePart(g, SHEET1, 300, 40), DAMAGED],
    ["jeden zmieniony bajt w arkuszu", damagePart(g, SHEET1, 700, 1), DAMAGED],
    ["zepsute teksty", damagePart(g, "xl/sharedStrings.xml", 200, 20), DAMAGED],
    ["zepsuty spis arkuszy", damagePart(g, "xl/workbook.xml", 60, 20), DAMAGED],
    ["arkusz urwany w połowie XML", await repack(g, async (z) => { const x = await z.file(SHEET1).async("string"); z.file(SHEET1, x.slice(0, x.length >> 1)); }), DAMAGED],
    ["brak pliku jednego z arkuszy", await repack(g, (z) => { z.remove("xl/worksheets/sheet2.xml"); }), DAMAGED],
    ["zwykły tekst", Buffer.from("To jest notatka.\nA nie arkusz, choć ma przecinki.\n"), NOT_EXCEL],
    ["strona HTML", Buffer.from("<html><body><table><tr><td>1</td></tr></table></body></html>"), NOT_EXCEL],
    ["PDF", Buffer.from(`%PDF-1.7\n${"0 obj <<>> endobj\n".repeat(40)}%%EOF`), NOT_EXCEL],
    ["pusty plik (0 B)", Buffer.alloc(0), /pusty/i],
    ["zip bez skoroszytu (np. Word)", await (async () => { const z = new JSZip(); z.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'); z.file("word/document.xml", "<w:document/>"); return z.generateAsync({ type: "nodebuffer" }); })(), DAMAGED],
  ];
}

const draft = (page) => page.evaluate(async () => {
  await swbDrafts._flush();
  return new Promise((resolve) => {
    const r = indexedDB.open("swb-drafts", 1);
    r.onsuccess = () => {
      const q = r.result.transaction("drafts", "readonly").objectStore("drafts").getAll();
      q.onsuccess = () => { resolve(q.result.map((d) => ({ name: d.fileName, edits: JSON.stringify(d.data.edits) }))); r.result.close(); };
    };
    r.onerror = () => resolve(null);
  });
});
const state = (page) => page.evaluate(() => ({
  name: currentFileName, title: document.getElementById("fileNameText")?.textContent, sheets: workbook?.SheetNames.join(), a2: workbook?.Sheets?.Dane?.A2?.v,
  dirty: hasUnsavedChanges, edits: JSON.stringify(pendingEdits), bytes: originalFileBytes?.length, rows: document.querySelectorAll("#dataTable tbody tr[data-row-key]").length,
  shown: document.querySelector('#dataTable tbody tr[data-row-index="1"] td[data-col-index="1"]')?.textContent.trim(), busy: document.body.getAttribute("aria-busy"),
}));
const settledTable = (page) => page.waitForFunction(() => !!currentDisplayModel && document.body.getAttribute("aria-busy") !== "true" && document.querySelectorAll("#dataTable tbody tr[data-row-key]").length > 0, null, { timeout: 15000 });

// Otwiera plik polem wyboru i czeka, aż handleFile się skończy. Zwraca dymki z tego otwarcia.
async function open(page, name, buffer) {
  await page.evaluate(() => { window.__toasts = []; window.__opens = 0; fileInput.value = ""; });
  await page.setInputFiles("#fileInput", { name, mimeType: XLSX_MIME, buffer });
  await page.waitForFunction(() => window.__opens > 0 || document.querySelector(".app-dialog-unsaved"), null, { timeout: 20000 });
  const asked = await page.evaluate(() => !!document.querySelector(".app-dialog-unsaved"));
  if (asked) await page.locator(".app-dialog-unsaved button", { hasText: /^Nie zapisuj$/ }).click();
  await page.waitForFunction(() => window.__opens > 0, null, { timeout: 20000 });
  return { asked, toasts: await page.evaluate(() => window.__toasts) };
}

async function run() {
  const browser = await (ENGINE_NAME === "webkit" ? webkit : chromium).launch({ headless: true });
  const errors = [];
  const newPage = async (opts = {}) => {
    const context = await browser.newContext({ serviceWorkers: "block", acceptDownloads: true, locale: "pl-PL", viewport: PHONE ? { width: 390, height: 844 } : { width: 1280, height: 900 }, hasTouch: PHONE });
    await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.setItem("excel-workbench-lang", "pl"); });
    if (opts.noWasm) await context.route("**/sheet-core.wasm*", (r) => r.abort());
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.waitForFunction(() => typeof window.handleFile === "function" && window.handleFile.name !== "handleFile");
    await page.evaluate(() => {
      document.getElementById("heroSplash")?.remove();
      const realToast = window.toast;
      window.toast = function (text, kind, ...rest) { window.__toasts?.push({ text, kind }); return realToast.call(this, text, kind, ...rest); };
      const realOpen = window.handleFile;
      window.handleFile = async function (...args) { try { return await realOpen.apply(this, args); } finally { window.__opens = (window.__opens || 0) + 1; } };
    });
    return page;
  };
  const files = await brokenFiles();

  // ── 1. nic nie jest otwarte: komunikat i dalej ekran startowy ──────────────
  let page = await newPage();
  for (const [what, bytes, want] of files.filter((_, i) => [1, 7].includes(i))) {
    const { toasts } = await open(page, "zestawienie.xlsx", bytes);
    const s = await state(page);
    check(`ekran startowy, ${what}: komunikat, nic się nie „wczytało”`, toasts.length === 1 && toasts[0].kind === "error" && want.test(toasts[0].text) && !s.name && !s.sheets, { toasts, s });
  }
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, `broken-start-${ENGINE_NAME}${PHONE ? "-phone" : ""}.png`) });

  // ── 2. otwarty plik z niezapisaną zmianą zostaje nietknięty ────────────────
  await open(page, "praca.xlsx", goodBook("Praca"));
  await settledTable(page);
  await page.evaluate(() => {
    const td = document.querySelector('#dataTable tbody tr[data-row-index="1"] td[data-col-index="1"]');
    setFocusedCell(td.parentElement.dataset.rowKey, 1, { scroll: false });
    openCellEditor(td);
  });
  await page.fill("input.cell-editor", "777");
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => hasUnsavedChanges && document.querySelector('#dataTable tbody tr[data-row-index="1"] td[data-col-index="1"]')?.textContent.trim() === "777");
  await page.evaluate(() => swbDrafts.saveImmediately());
  const before = await state(page);
  const draftBefore = await draft(page);
  check("przygotowanie: zmiana w arkuszu, w tabeli i w szkicu", before.shown === "777" && before.dirty && before.edits.includes("777") && draftBefore.length === 1 && draftBefore[0].edits.includes("777"), { before, draftBefore });
  for (const [what, bytes, want] of files) {
    // ta sama nazwa co otwarty plik: uszkodzona kopia pobrana drugi raz
    const { asked, toasts } = await open(page, "praca.xlsx", bytes);
    const after = await state(page);
    const errToasts = toasts.filter((x) => x.kind === "error");
    check(`${what}: pyta o zmiany i mówi, co jest nie tak`, asked && errToasts.length === 1 && want.test(errToasts[0].text) && !toasts.some((x) => x.kind === "success"), toasts);
    check(`${what}: otwarty plik i zmiana nietknięte`, JSON.stringify(after) === JSON.stringify(before), { before, after });
    const d = await draft(page);
    check(`${what}: szkic zostaje`, d.length === 1 && d[0].edits.includes("777"), d);
  }
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, `broken-open-${ENGINE_NAME}${PHONE ? "-phone" : ""}.png`) });

  // ── 3. zapis po nieudanych otwarciach: dotychczasowy plik ze zmianą ────────
  const saved = await page.evaluate(async () => Array.from(await buildPatchedXlsx(originalFileBytes, pendingEdits, buildSheetFormulaMaps(), { grow: null, layout: pendingLayout })));
  const back = XLSX.read(Buffer.from(saved), { type: "buffer" }).Sheets.Dane;
  check("zapisany plik: zmiana i reszta danych na miejscu", back.B2?.v === 777 && back.A2?.v === "Praca 1" && back.A201?.v === "Praca 200" && back.B201?.v === 200, { B2: back.B2, A2: back.A2, A201: back.A201 });

  // ── 4. dobry plik otwiera się dalej, a szkic poprzedniego znika ────────────
  const next = await open(page, "nowy.xlsx", goodBook("Nowa", 50));
  await settledTable(page);
  const s4 = await state(page);
  check("dobry plik po uszkodzonym otwiera się normalnie", next.toasts.some((x) => x.kind === "success") && s4.name === "nowy.xlsx" && s4.a2 === "Nowa 1" && !s4.dirty && s4.edits === "{}", { next, s4 });
  check("porzucone zmiany poprzedniego pliku nie zostają w szkicu", (await draft(page)).length === 0, await draft(page));
  await page.context().close();

  // ── 5. zapasowy czytnik (bez WebAssembly) nie jest łagodniejszy ────────────
  page = await newPage({ noWasm: true });
  for (const [what, bytes, want] of files.filter((_, i) => i !== 5)) { // XML urwany, ale z dobrą sumą: tylko czytnik WASM
    const { toasts } = await open(page, "zestawienie.xlsx", bytes);
    check(`czytnik zapasowy, ${what}: komunikat`, toasts.length === 1 && toasts[0].kind === "error" && want.test(toasts[0].text) && !(await state(page)).name, toasts);
  }
  const plain = await open(page, "dobry.xlsx", goodBook("Osoba", 20));
  check("czytnik zapasowy: dobry plik się otwiera", plain.toasts.some((x) => x.kind === "success"), plain.toasts);
  await browser.close();

  check("brak błędów strony", !errors.length, errors);
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : ` → ${JSON.stringify(r.detail)?.slice(0, 700)}`}`));
  console.log(`\n${ENGINE_NAME}${PHONE ? " telefon" : ""}: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
}
run().catch((e) => { results.filter((r) => !r.ok).forEach((r) => console.log(`✗ ${r.name}`)); console.error("✗", e); process.exit(1); });
