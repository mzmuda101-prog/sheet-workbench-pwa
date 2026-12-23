// transcribe-end-playwright.js — Spisywanie: koniec listy widać w karcie (testerzy AI 2026-12-11,
// docs/AUDYT-TESTERZY.md nr 12). Dawniej po ostatnim brakującym wierszu karta przeskakiwała na
// następny (już spisany), a o końcu mówił tylko dymek u góry, zasłaniający Postęp/Pola/×.
//
// Co musi być prawdą (telefon 390 px):
//   1. pominięty wiersz spisany jako ostatni — karta zostaje na nim (bez przeskoku),
//   2. w karcie pasek „Wszystko spisane — 4 z 4” z przyciskiem „Zakończ”, bez dymka u góry,
//   3. „Zakończ” zamyka Spisywanie.

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: ENGINE === "chromium" });
  await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.removeItem("excel-workbench-transcribe"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => ensureXlsxLibs(false));
  await page.waitForFunction(() => typeof buildRows === "function" && window.__transcribe);
  await page.evaluate(() => {
    const ws = { A1: { t: "s", v: "Osoba" }, B1: { t: "s", v: "Licznik" } };
    ["Ala", "Bartek", "Cezary", "Dorota"].forEach((n, i) => { ws["A" + (i + 2)] = { t: "s", v: n }; ws["B" + (i + 2)] = { t: "n", v: i + 1, w: String(i + 1) }; });
    ws["!ref"] = "A1:B5";
    workbook = { SheetNames: ["Arkusz"], Sheets: { Arkusz: ws }, Props: {} };
    currentFileName = "spis.xlsx";
    sheetSelect.replaceChildren();
    const opt = document.createElement("option"); opt.value = "Arkusz"; opt.textContent = "Arkusz";
    sheetSelect.appendChild(opt); sheetSelect.value = "Arkusz";
    document.getElementById("headerRow").value = "1";
    document.getElementById("autoHeaderRow").checked = false;
    document.getElementById("loadBtn").click();
  });
  await page.waitForFunction(() => typeof baseRows !== "undefined" && baseRows.length === 4, null, { timeout: 15000 });
  await sleep(300);
  await page.evaluate(() => {
    window.__toasts = [];
    const orig = window.toast;
    window.toast = (m, ty, o) => { window.__toasts.push(String(m)); return orig(m, ty, o); };
    window.__transcribe.open();
  });
  await sleep(300);
  // Ala ✓, Bartek pominięty (dalej), Cezary ✓, Dorota ✓, wróć do Bartka i ✓ (scenariusz testera)
  await page.evaluate(() => {
    const T = window.__transcribe;
    T.mark();          // Ala → Bartek
    T.go(1);           // pomiń Bartka → Cezary
    T.mark();          // Cezary → Dorota
    T.mark();          // Dorota (ostatni)
    T.go(-2);          // wróć do Bartka
    T.mark();          // Bartek — ostatni brakujący
  });
  await sleep(300);
  const st = await page.evaluate(() => ({ s: window.__transcribe.state(), banner: document.querySelector(".tr-all-done")?.textContent.trim() || null, toasts: window.__toasts.slice() }));
  ok("1. ostatni spisany wiersz zostaje w karcie (bez przeskoku)", st.s.done === 4 && st.s.pos === 1, st.s);
  ok("2. pasek „Wszystko spisane — 4 z 4” w karcie", /4 z 4/.test(st.banner || ""), st.banner);
  ok("2. bez dymka „Wszystko spisane” u góry", !st.toasts.some((m) => /Wszystko spisane/.test(m)), st.toasts);
  await page.evaluate(() => [...document.querySelectorAll(".tr-all-done button")][0]?.click());
  await sleep(400);
  const open = await page.evaluate(() => window.__transcribe.state().open);
  ok("3. „Zakończ” zamyka Spisywanie", open === false, open);

  if (errors.length) fails.push(errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ transcribe-end (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ transcribe-end (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });
