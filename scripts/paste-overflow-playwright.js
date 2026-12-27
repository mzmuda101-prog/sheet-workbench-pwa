// paste-overflow-playwright.js — wklejanie nie gubi komórek po cichu (testerzy AI 2026-12-11, AUDYT nr 2).
//
// Błąd: blok 3×2 wycięty w „Dane” i wklejony w „Raport” (2 kolumny, kursor w B) — wkleiła się
// tylko 1 kolumna, dymek mówił „Wklejono komórek: 3”, a wycięte źródło zostało bez słowa.
//
// Co musi być prawdą:
//   1. kopia wychodząca poza ostatnią kolumnę tabeli: arkusz dokłada kolumny i nic nie ginie
//      (od v1.16.13, jak w Excelu; wcześniej wklejał, co się mieści, i ostrzegał),
//   2. wycięte w innym arkuszu i wklejone tutaj: wkleja się jako kopia, a dymek mówi wprost,
//      że źródło zostało (przenoszenie działa w obrębie arkusza) — źródło nietknięte.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

function fixture() {
  const dane = XLSX.utils.aoa_to_sheet([["Nazwa", "Ilość", "Cena"], ["a", 1, 10], ["b", 2, 20], ["c", 3, 30]]);
  const raport = XLSX.utils.aoa_to_sheet([["Kto", "Co"], ["x", "y"], ["z", "w"], ["", ""]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, dane, "Dane");
  XLSX.utils.book_append_sheet(wb, raport, "Raport");
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "pov-")), "paste-overflow.xlsx");
  fs.writeFileSync(file, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  return file;
}

(async () => {
  const file = fixture();
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block" });
  await ctx.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    window.__toasts = [];
  });
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL);
  await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    const orig = window.toast;
    window.toast = (msg, type, opts) => { window.__toasts.push(String(msg)); return orig(msg, type, opts); };
  });
  await page.setInputFiles("#fileInput", file);
  await page.waitForFunction(() => Array.isArray(baseRows) && baseRows.length > 0 && currentSheetName === "Dane", null, { timeout: 30000 });
  await page.evaluate(() => sheetEditUi.setMode("edit"));
  await page.waitForFunction(() => !!currentDisplayModel && !!document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 20000 });
  await page.waitForTimeout(400);
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };

  const select = (r1, c1, r2, c2) => page.evaluate(([r1, c1, r2, c2]) => {
    const key = (r) => getRowSelectionKey(baseRows.find((x) => x.rowIndex0 === r));
    setSelectionKind("cell", { repaint: false });
    setFocusedCell(key(r1), c1, { scroll: false });
    if (r2 !== r1 || c2 !== c1) setSelectedCell(key(r2), c2, { scroll: false });
  }, [r1, c1, r2, c2]);
  const toSheet = (name) => page.evaluate(async (n) => {
    sheetSelect.value = n; loadBtn.click();
    const t0 = performance.now();
    while ((currentSheetName !== n || document.body.getAttribute("aria-busy") === "true") && performance.now() - t0 < 15000) await new Promise((r) => setTimeout(r, 50));
    await new Promise((r) => setTimeout(r, 600));
  }, name);
  const cell = (sheet, ref) => page.evaluate(([s, r]) => (workbook.Sheets[s][r] ? workbook.Sheets[s][r].v : null), [sheet, ref]);

  // 1. kopia Dane!A2:C3 (2×3) → Raport!B2 — kolumny C i D dochodzą same
  await select(1, 0, 2, 2);
  await page.evaluate(() => copySelectionToClipboard({ quiet: true }));
  await toSheet("Raport");
  await page.evaluate(() => { window.__toasts = []; });
  await select(1, 1, 1, 1);
  await page.evaluate(() => pasteClipboardToSelection({ source: "app" }));
  await page.waitForTimeout(300);
  const cols1 = await page.evaluate(() => currentHeaders.length);
  const REFS = ["B2", "C2", "D2", "B3", "C3", "D3"];
  const got1 = await page.evaluate((refs) => refs.map((r) => workbook.Sheets.Raport[r]?.v ?? null), REFS);
  ok("1. dołożone kolumny, wszystkie 6 komórek", cols1 === 4 && got1.join() === "a,1,10,b,2,20", [cols1, got1]);

  // zapis i ponowne otwarcie w drugiej karcie: to samo w pliku i na ekranie
  const saved = path.join(path.dirname(file), "zapisany.xlsx");
  fs.writeFileSync(saved, Buffer.from(await page.evaluate(async () => Array.from(new Uint8Array(await buildOutputBytes("xlsx"))))));
  const page2 = await ctx.newPage();
  page2.on("pageerror", (e) => errors.push(e.message));
  await page2.goto(APP_URL);
  await page2.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page2.setInputFiles("#fileInput", saved);
  await page2.waitForFunction(() => Array.isArray(baseRows) && baseRows.length > 0 && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 30000 });
  await page2.evaluate(() => { sheetSelect.value = "Raport"; loadBtn.click(); });
  await page2.waitForFunction(() => currentSheetName === "Raport" && document.body.getAttribute("aria-busy") !== "true" && document.querySelectorAll("#dataTable tbody tr[data-row-key]").length >= 2, null, { timeout: 15000 });
  await page2.waitForTimeout(500);
  const back = await page2.evaluate((refs) => refs.map((ref) => {
    const { r, c } = XLSX.utils.decode_cell(ref);
    return document.querySelector(`#dataTable tr[data-row-key$=":${r}"] td[data-col-index="${c}"]`)?.textContent.trim();
  }), REFS);
  ok("1. po zapisie i ponownym otwarciu to samo", back.join() === "a,1,10,b,2,20", back);
  await page2.close();

  // 2. wytnij Dane!A4:B4 → wklej w Raport!A3
  await toSheet("Dane");
  await select(3, 0, 3, 1);
  await page.evaluate(() => cutSelectionToClipboard());
  await toSheet("Raport");
  await page.evaluate(() => { window.__toasts = []; });
  await select(2, 0, 2, 0);
  await page.evaluate(() => pasteClipboardToSelection({ source: "app" }));
  await page.waitForTimeout(300);
  const t2 = await page.evaluate(() => window.__toasts.slice());
  ok("2. wklejone jako kopia (Raport!A3 = c)", (await cell("Raport", "A3")) === "c", await cell("Raport", "A3"));
  ok("2. źródło nietknięte (Dane!A4 = c)", (await cell("Dane", "A4")) === "c", await cell("Dane", "A4"));
  ok("2. dymek mówi, że to kopia i źródło zostało", t2.some((m) => /kopi/i.test(m) && /arkusz/i.test(m)), t2);

  if (errors.length) fails.push("błędy strony: " + errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ paste-overflow (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ paste-overflow (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
