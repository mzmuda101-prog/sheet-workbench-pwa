// paste-cells-playwright.js — kopiowanie i wklejanie jak w Excelu (zwiad 2026-12-22: B3, B20).
//   node scripts/paste-cells-playwright.js     ENGINE=webkit …     MOBILE=1 ENGINE=webkit … (390×844)
//
// Błędy: skopiowana formuła wklejała się jako stara liczba; tabela z innego programu lądowała jednym
// napisem w jednej komórce nowego arkusza, a pod danymi wklejał się tylko pierwszy wiersz.

const pw = require("playwright");
const fs = require("fs");
const os = require("os");
const path = require("path");
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const MOD = "ControlOrMeta";

const fails = [];
const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}`); if (!cond) fails.push(`${name} — ${JSON.stringify(got)}`); };

function budgetFile() {
  const ws = XLSX.utils.aoa_to_sheet([["Opis", "Typ", "Kwota", "Razem", "Stawka"], ["Czynsz", "stały", 100, null, 2], ["Zakupy", "jedzenie", 200, null, null], ["Prąd", "stały", 300, null, null], ["Kino", "inne", 400, null, null]]);
  ws.D2 = { t: "n", v: 410, f: "C2*2*$E$2+Inny!A2" };
  const other = XLSX.utils.aoa_to_sheet([["X"], [10], [20], [30], [40]]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  XLSX.utils.book_append_sheet(wb, other, "Inny");
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "paste-")), "budzet.xlsx");
  fs.writeFileSync(file, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  return file;
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({
    viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { isMobile: true, hasTouch: true } : {}),
    serviceWorkers: "block", locale: "pl-PL", timezoneId: "Europe/Warsaw",
  });
  // schowek w pamięci strony: ten sam w Chromium i WebKit, bez pytania o zgodę
  await ctx.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    window.__clip = ""; window.__toasts = [];
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: async (x) => { window.__clip = String(x); },
      readText: async () => { if (window.__deny) throw new Error("odmowa"); return window.__clip; },
    } });
  });
  const errors = [];
  const start = async (file) => {
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL);
    await page.evaluate(() => {
      document.getElementById("heroSplash")?.remove();
      const orig = window.toast;
      window.toast = (msg, ...rest) => { window.__toasts.push(String(msg)); return orig(msg, ...rest); };
    });
    if (file) await page.setInputFiles("#fileInput", file);
    else await page.locator("#emptyNewBtn").click();
    await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th") && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 30000 });
    await page.waitForTimeout(700);
    const td = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return page.locator(`#dataTable tr[data-row-key$=":${r}"] td[data-col-index="${c}"]`).first(); };
    const h = {
      page, td,
      clip: (text) => page.evaluate((x) => { window.__clip = x; }, text),
      // komórka z danymi, pusta komórka pod danymi (blada siatka) albo pusty nagłówek
      async click(ref, opts) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        if (await td(ref).count()) await td(ref).click(opts);
        else if (r === 0) await page.locator(`#dataTable tr.header-row th[data-col-index="${c}"]`).click(opts);
        else {
          await page.locator("#dataTable tbody.ghost-body tr", { has: page.locator(`.ghost-head:text-is("${r + 1}")`) }).locator(`td[data-ghost-col="${c}"]`).click(opts);
          await page.waitForSelector("input.cell-editor"); // pole otwiera się w następnej klatce
        }
        await page.waitForTimeout(150);
      },
      // ⌘V: w otwartym polu przeglądarka daje zdarzenie „paste” z treścią schowka, w siatce działa skrót aplikacji
      async paste() {
        const inField = await page.evaluate(() => {
          const el = document.activeElement;
          if (!el || el.tagName !== "INPUT") return false;
          const data = new DataTransfer();
          data.setData("text/plain", window.__clip);
          const e = new Event("paste", { bubbles: true, cancelable: true });
          Object.defineProperty(e, "clipboardData", { value: data });
          if (el.dispatchEvent(e)) document.execCommand("insertText", false, window.__clip.replace(/[\r\n]+/g, " "));
          return true;
        });
        if (!inField) await page.keyboard.press(`${MOD}+v`);
        await page.waitForTimeout(450);
      },
      async key(k) { await page.keyboard.press(k); await page.waitForTimeout(350); },
      get: (...refs) => page.evaluate((list) => list.map((a) => { const x = workbook.Sheets[currentSheetName][a]; return !x || x.v == null || x.v === "" ? null : x.f ? `=${x.f}→${x.v}` : x.v instanceof Date ? `${x.v.getFullYear()}-${x.v.getMonth() + 1}-${x.v.getDate()}` : x.v; }), refs),
      shown: async (ref) => (await td(ref).count()) ? (await td(ref).innerText()).trim() : null,
      cols: () => page.evaluate(() => currentHeaders.length),
      lastRow: () => page.evaluate(() => Math.max(currentHeaderRow, ...baseRows.map((r) => r.rowIndex0 + 1))),
      toasts: () => page.evaluate(() => window.__toasts.splice(0).join(" | ")),
      saved: async () => XLSX.read(Buffer.from(await page.evaluate(async () => Array.from(new Uint8Array(await buildOutputBytes("xlsx"))))), { cellFormula: true, cellDates: true }),
    };
    return h;
  };
  const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  const file = budgetFile();
  const parts = [];

  // ── A. nowy arkusz: tabela z banku w A1 i w A2 ───────────────────────────────
  const bank = "Data\tKod\tOpis\tKwota\tUdział\tF\tG\tH\tI\tJ\r\n20.12.2026\t007\tCzynsz\t-1 234,56 zł\t50%\tf\tg\th\ti\tj\r\n21.12.2026\t61109010140000071219812874\t\"Opis w\ndwóch \"\"liniach\"\"\"\t0,5\t5%\tf\tg\th\ti\tj2\r\n";
  parts.push(async () => {
    const a = await start();
    await a.clip(bank);
    const cols0 = await a.cols();
    await a.click("A1");
    await a.paste();
    const wantA = ["Data", "Kod", "Kwota", "J", "2026-12-20", "007", -1234.56, 0.5, "61109010140000071219812874", 'Opis w\ndwóch "liniach"', "j2"];
    const readA = () => a.get("A1", "B1", "D1", "J1", "A2", "B2", "D2", "E2", "B3", "C3", "J3");
    ok("A. nowy arkusz, A1: każda wartość w swojej komórce, liczby i daty rozpoznane, kody bez strat", eq(await readA(), wantA), await readA());
    ok("A. dołożone kolumny widać w tabeli (nagłówek J, komórka J3)", (await a.cols()) === 10 && (await a.shown("J3")) === "j2" && (await a.page.locator('#dataTable tr.header-row th[data-col-index="9"]').innerText()).includes("J"), [await a.cols(), await a.shown("J3")]);
    ok("A. kwota i nagłówki wyglądają jak wpisane", /-1.234,56.zł/.test(await a.shown("D2")) && await a.page.evaluate(() => currentHeaders[3]) === "Kwota", [await a.shown("D2")]);
    const fileA = (await a.saved()).Sheets;
    const wsA = Object.values(fileA)[0];
    ok("A. zapisany plik ma to samo", wsA.D2?.v === -1234.56 && wsA.B2?.v === "007" && wsA.J3?.v === "j2" && wsA.A1?.v === "Data" && wsA.A2?.v instanceof Date, [wsA.D2, wsA.B2, wsA.J3, wsA.A2]);
    await a.key(`${MOD}+z`);
    ok("A. jedno Cofnij: pusto, bez dołożonych kolumn i wierszy", (await readA()).every((x) => x === null) && (await a.cols()) === cols0 && !(await a.shown("A3")), [await readA(), await a.cols(), await a.lastRow()]);
    await a.key(`${MOD}+Shift+z`);
    ok("A. Ponów przywraca wszystko, także na ekranie", eq(await readA(), wantA) && (await a.cols()) === 10 && (await a.shown("J3")) === "j2", [await readA(), await a.cols()]);
  });

  parts.push(async () => {
    const a = await start();
    await a.clip("a1\t10\na2\t20\na3\t30");
    await a.click("A2");
    await a.paste();
    ok("A. nowy arkusz, A2: wiersze i kolumny osobno", eq(await a.get("A2", "B2", "A3", "B3", "A4", "B4"), ["a1", 10, "a2", 20, "a3", 30]) && (await a.shown("B4")) === "30", await a.get("A2", "B2", "A4", "B4"));
    // przycisk „Wklej” po kliknięciu w pustą komórkę (pole otwarte) i bez zgody na schowek
    await a.click("C7");
    await a.page.evaluate(() => document.querySelector('[data-rb-act="paste"]').click());
    await a.page.waitForTimeout(450);
    ok("A. przycisk Wklej w pustej komórce wkleja tabelę", eq(await a.get("C7", "D7", "C9", "D9"), ["a1", 10, "a3", 30]), await a.get("C7", "D7", "C9", "D9"));
    await a.toasts();
    await a.page.evaluate(() => { window.__deny = true; document.querySelector('[data-rb-act="paste"]').click(); });
    await a.page.waitForTimeout(300);
    const deny = await a.toasts();
    ok("A. bez dostępu do schowka przycisk mówi dlaczego", /schowka/i.test(deny), deny);
    await a.page.evaluate(() => { window.__deny = false; });
  });

  // ── B. formuły ──────────────────────────────────────────────────────────────
  parts.push(async () => {
    const a = await start(file);
    await a.click("D2");
    await a.key(`${MOD}+c`);
    ok("B. inny program dostaje wynik, nie formułę", await a.page.evaluate(() => window.__clip) === "410", await a.page.evaluate(() => window.__clip));
    await a.click("D3");
    await a.paste();
    ok("B. wklejona formuła: względne przesunięte, $ i inny arkusz zachowane", eq(await a.get("D3"), ["=C3*2*$E$2+Inny!A3→820"]) && (await a.shown("D3")) === "820", await a.get("D3"));
    await a.click("D4");
    if (!MOBILE) await a.key(`${MOD}+Shift+v`);
    else await a.page.evaluate(() => pasteClipboardToSelection({ mode: "values" }));
    ok("B. Wklej same wartości: wynik bez formuły", eq(await a.get("D4"), [410]), await a.get("D4"));
    // jedna formuła na zaznaczony zakres, potem pod danymi (nowy wiersz)
    await a.click("D3");
    await a.key(`${MOD}+c`);
    await a.click("D4");
    await a.key("Shift+ArrowDown");
    await a.paste();
    ok("B. jedna formuła na zakres", eq(await a.get("D4", "D5"), ["=C4*2*$E$2+Inny!A4→1230", "=C5*2*$E$2+Inny!A5→1640"]), await a.get("D4", "D5"));
    const savedB = (await a.saved()).Sheets.Dane;
    ok("B. formuły w zapisanym pliku", savedB.D3?.f === "C3*2*$E$2+Inny!A3" && savedB.D3?.v === 820, savedB.D3);
    // wytnij i wklej pod danymi: bez przesuwania
    await a.click("D3");
    await a.key(`${MOD}+x`);
    await a.click("D8");
    await a.paste();
    ok("B. wytnij i wklej: formuła bez zmian, źródło puste", eq(await a.get("D3", "D8"), [null, "=C3*2*$E$2+Inny!A3→820"]) && (await a.shown("D8")) === "820", [await a.get("D3", "D8"), await a.shown("D8")]);
    await a.key(`${MOD}+z`);
    ok("B. Cofnij po wycięciu wraca do źródła", eq(await a.get("D3", "D8"), ["=C3*2*$E$2+Inny!A3→820", null]), await a.get("D3", "D8"));

  });

  // ── C. pod danymi i za ostatnią kolumną ─────────────────────────────────────
  parts.push(async () => {
    const a = await start(file);
    await a.clip("n1\tx\t1\nn2\tx\t2\nn3\tx\t3");
    await a.click("A6");
    await a.paste();
    ok("C. pod danymi: wszystkie wiersze", eq(await a.get("A6", "C6", "A7", "C7", "A8", "C8"), ["n1", 1, "n2", 2, "n3", 3]) && (await a.shown("C8")) === "3", await a.get("A6", "A7", "A8", "C8"));
    await a.key(`${MOD}+z`);
    ok("C. jedno Cofnij zdejmuje wiersze", eq(await a.get("A6", "C6", "A7", "A8"), [null, null, null, null]) && (await a.lastRow()) <= 6, [await a.get("A6", "C6", "A7", "A8"), await a.lastRow()]);
    await a.click("E4");
    await a.paste();
    ok("C. za ostatnią kolumną i wierszem: arkusz rośnie", eq(await a.get("E4", "G4", "E6", "G6"), ["n1", 1, "n3", 3]) && (await a.cols()) === 7 && (await a.shown("G6")) === "3", [await a.get("E4", "G4", "E6", "G6"), await a.cols()]);
    await a.key(`${MOD}+z`);
    ok("C. Cofnij zdejmuje kolumny", (await a.cols()) === 5 && eq(await a.get("G4", "E6"), [null, null]), await a.cols());

    // ── D. prawdziwa edycja tekstu ──────────────────────────────────────────────
    await a.td("A3").dblclick();
    await a.page.waitForSelector("input.cell-editor");
    await a.page.evaluate(() => document.querySelector("input.cell-editor").setSelectionRange(6, 6));
    await a.paste();
    const typed = await a.page.evaluate(() => document.querySelector("input.cell-editor")?.value || "");
    ok("D. edycja tekstu: wklejenie trafia do tekstu", /^Zakupyn1/.test(typed), typed);
    await a.page.keyboard.press("Escape");
    await a.page.waitForTimeout(200);

  });

  // ── E. filtr i sortowanie ───────────────────────────────────────────────────
  parts.push(async () => {
    const a = await start(file);
    await a.page.evaluate(() => { searchQueryEl.value = "stały"; applyFilterBtn.click(); });
    await a.page.waitForTimeout(500);
    await a.toasts();
    await a.clip("f1\nf2");
    await a.click("A2");
    await a.paste();
    const tE = await a.toasts();
    ok("E. filtr: tylko widoczne wiersze, ukryty nietknięty, komunikat", eq(await a.get("A2", "A3", "A4"), ["f1", "Zakupy", "f2"]) && /ukryte/i.test(tE), [await a.get("A2", "A3", "A4"), tE]);
    await a.clip("g1\ng2\ng3");
    await a.click("A2");
    await a.paste();
    const tE2 = await a.toasts();
    ok("E. filtr i za duża tabela: nic nie wklejone, powód", eq(await a.get("A2", "A3", "A4", "A6"), ["f1", "Zakupy", "f2", null]) && /filtr/i.test(tE2), [await a.get("A2", "A3", "A4", "A6"), tE2]);
    await a.click("A2");
    await a.key(`${MOD}+x`);
    await a.page.evaluate(() => { const r = currentDisplayModel.rows.find((x) => x.rowIndex0 === 3); setFocusedCell(getRowSelectionKey(r), 1); });
    // blok 2-wierszowy wycięty z ciągłych wierszy nie może wejść na ukryty wiersz 3
    const moved = await a.page.evaluate(() => swbMoveBlock({ r1: 3, r2: 4, c1: 0, c2: 0 }, -2, 1));
    const tE3 = await a.toasts();
    ok("E. przeniesienie na ukryty wiersz: odmowa z powodem", moved === false && /filtr/i.test(tE3) && eq(await a.get("B2", "B3"), ["stały", "jedzenie"]), [moved, tE3, await a.get("B2", "B3")]);
    await a.page.evaluate(() => { swbCancelCut(); searchQueryEl.value = ""; applyFilterBtn.click(); setPrimarySort("Kwota", "desc"); sortRows(); renderActiveTable(); });
    await a.page.waitForTimeout(500);
    await a.clip("s1\ns2\ns3");
    await a.click("A3");
    await a.paste();
    ok("E. sortowanie: widoczne wiersze po kolei, reszta pod danymi", eq(await a.get("A2", "A3", "A4", "A5", "A6"), ["s2", "s1", "f2", "Kino", "s3"]), await a.get("A2", "A3", "A4", "A5", "A6"));
  });

  // ── G. wycięte w jednym arkuszu, wklejone w innym: formuła dalej czyta stare miejsce ──
  parts.push(async () => {
    const a = await start(file);
    await a.click("D2");
    await a.key(`${MOD}+x`);
    await a.page.evaluate(() => { sheetSelect.value = "Inny"; loadBtn.click(); });
    await a.page.waitForFunction(() => currentSheetName === "Inny" && currentHeaders[0] === "X" && document.body.getAttribute("aria-busy") !== "true");
    await a.page.waitForTimeout(500);
    await a.click("A5");
    await a.paste();
    ok("G. wytnij do innego arkusza: odwołania bez przesuwania, z nazwą arkusza", eq(await a.get("A5"), ["=Dane!C2*2*Dane!$E$2+Inny!A2→410"]), await a.get("A5"));
  });

  // ── F. inny plik ────────────────────────────────────────────────────────────
  parts.push(async () => {
    const a = await start(file);
    await a.click("D2");
    await a.key(`${MOD}+c`);
    await a.page.evaluate(() => { currentFileName = "inny.xlsx"; });
    await a.toasts();
    await a.click("D3");
    await a.paste();
    const tF = await a.toasts();
    ok("F. do innego pliku formuła z obcym arkuszem wkleja wynik i mówi o tym", eq(await a.get("D3"), [410]) && /innego pliku/i.test(tF), [await a.get("D3"), tF]);
  });

  // ── H. formuła w nowym wierszu, Cofnij i jeszcze raz: wynik ma być widać, a wiersz nie może zniknąć ──
  parts.push(async () => {
    const a = await start(file);
    const typeIn = async () => { await a.click("A6"); await a.page.keyboard.type("=C2*2"); await a.key("Enter"); await a.key("Escape"); };
    await typeIn();
    await a.key(`${MOD}+z`);
    await typeIn();
    ok("H. wpisana ponownie po Cofnij: wynik widać", (await a.shown("A6")) === "200", [await a.shown("A6"), await a.get("A6")]);
    await a.key(`${MOD}+z`);
    await a.click("D2");
    await a.key(`${MOD}+c`);
    for (let i = 0; i < 2; i++) {
      if (i) await a.key(`${MOD}+z`);
      await a.click("D6");
      await a.paste();
    }
    ok("H. wklejona ponownie po Cofnij: wynik widać", (await a.shown("D6")) === "0" && eq(await a.get("D6"), ["=C6*2*$E$2+Inny!A6→0"]), [await a.shown("D6"), await a.get("D6")]);
  });

  await Promise.all(parts.map((run) => run())); // osobne strony, więc mogą iść razem
  if (errors.length) fails.push("błędy strony: " + errors.join(" | "));
  await browser.close();
  const tag = `${ENGINE}${MOBILE ? " 390" : ""}`;
  if (fails.length) { console.log(`❌ paste-cells (${tag}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ paste-cells (${tag}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
