// typing-safe-playwright.js — żaden znak wpisany z klawiatury nie ginie i nie trafia do innej komórki,
// także gdy w połowie wpisu coś przerysowuje tabelę (wynik formuły z tła, filtr, zmiana rozmiaru okna…).
//   node scripts/typing-safe-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
//   SERIE=20 — więcej losowych serii (seria = 30 wpisów w każdym tempie), SEED=7 — inne losowanie
// 1. zdarzenie dokładnie w połowie wpisu, 2. pasek formuły, Wpisywanie i składanie znaków, 3. serie co 30, 60 i 90 ms.

const pw = require("playwright");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const SERIE = Number(process.env.SERIE || 1);
const LABEL = `bezpieczne pisanie (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const VIEW = MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 };
const ROWS = 900;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000 * SERIE).unref();

function fixture() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga", "Tlo", "Suma"], ...Array.from({ length: ROWS }, (_, i) => [i + 1, "ABC"[i % 3], 5, 5, 5, 10])]);
  for (let r = 2; r <= ROWS + 1; r++) {
    if (r <= 200) ws[`E${r}`] = { t: "n", v: 5, f: `INDIRECT("C${r}")` }; // ADR.POŚR liczy Worker, wynik przychodzi w trakcie pisania
    ws[`F${r}`] = { t: "n", v: 10, f: `C${r}+D${r}` };
  }
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kat", "Stawka", "Trzecia"], ...Array.from({ length: 60 }, (_, i) => [`K${i}`, 7, 7])]), "Inny");
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

async function open(browser) {
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: VIEW, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(20000);
  page.errors = [];
  page.on("pageerror", (e) => page.errors.push(e.stack || e.message));
  await page.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-derived-columns", JSON.stringify([{ name: "Razy3", expr: "[Kwota]*3" }, { name: "Stawka", expr: 'WYSZUKAJ([Kat];"Inny";"Kat";"Stawka")' }]));
  });
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  await load(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    window.T = {
      pick(ref) { setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(ref), { scroll: true }); giveGridDomFocus(); },
      v: (ref, sheet = "Dane") => workbook.Sheets[sheet][ref]?.v ?? null,
      focus: () => focusedCellState && XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 + currentStartCol }),
      field: () => activeCellEditor && activeCellEditor.input.isConnected ? activeCellEditor.input.value : null,
      shown: (ref) => { const [k, c] = at(ref); return findCellElement({ rowKey: k, colIndex0: c })?.textContent ?? null; },
      frames: (n) => new Promise((done) => { const step = () => (n-- ? requestAnimationFrame(step) : done()); step(); }),
    };
  });
  return page;
}
async function load(page, name = "pisanie.xlsx") {
  await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(fixture()) });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
}
const press = async (page, text, delay = 0) => { for (const ch of text) { await page.keyboard.press(ch); if (delay) await page.waitForTimeout(delay); } };

// ── 1. zdarzenie w połowie wpisu ─────────────────────────────────────────────
// Wpis „10”, zdarzenie, dopisane „37”, Enter. Ma być 1037 w tej komórce i kursor niżej.
const EVENTS = {
  "wynik formuły z tła (Worker)": async (page, r) => { // wpis wyżej uruchamia przeliczenie, wynik wraca już przy następnym
    await page.evaluate(async (ref) => { await swbFormulaWhenIdle(15000); await T.frames(2); }, `E${r - 1}`);
  },
  "tabela rysowana od nowa": (page) => page.evaluate(() => renderActiveTable()),
  "dane arkusza zbudowane od nowa": (page) => page.evaluate(() => rebuildCurrentSheetData()),
  "odświeżenie widoku i paneli": (page) => page.evaluate(async () => { scheduleViewRefresh({ table: true, analyses: true, formula: true, filterBadge: true }); await T.frames(3); }),
  "filtr i sortowanie odświeżone w tle": (page) => page.evaluate(async () => { swbRefreshRows(); renderActiveTable(); await T.frames(2); }),
  "suma w dolnym pasku": (page) => page.evaluate(async () => { updateCellStats(); await T.frames(2); }),
  "zapis szkicu": (page) => page.evaluate(async () => { await swbDrafts.save(); await T.frames(2); }),
  "powrót aplikacji z tła": (page) => page.evaluate(async () => {
    for (const state of ["hidden", "visible"]) {
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => state });
      document.dispatchEvent(new Event("visibilitychange"));
      await T.frames(2);
    }
    delete document.visibilityState;
    window.dispatchEvent(new PageTransitionEvent("pageshow", { persisted: true }));
    await T.frames(2);
  }),
  "zmiana rozmiaru okna": async (page) => {
    await page.setViewportSize({ width: VIEW.width - 60, height: VIEW.height - 200 });
    await page.evaluate(() => T.frames(4));
    await page.setViewportSize(VIEW);
    await page.evaluate(() => T.frames(4));
  },
  "klawiatura ekranowa (niskie okno)": async (page) => {
    await page.setViewportSize({ width: VIEW.width, height: 420 });
    await page.evaluate(() => T.frames(6));
  },
  "inna gęstość wierszy": (page) => page.evaluate(async () => { frameCompact.setDensity(document.documentElement.dataset.density === "compact" ? "comfortable" : "compact", { save: false }); await T.frames(2); }),
};

async function midEntry(page) {
  let r = 10;
  for (const [name, event] of Object.entries(EVENTS)) {
    r += 3;
    await page.evaluate((ref) => T.pick(ref), `C${r - 1}`);
    await press(page, "8");
    await page.keyboard.press("Enter");
    await press(page, "10");
    await event(page, r);
    const mid = await page.evaluate(() => T.field());
    await press(page, "37");
    await page.keyboard.press("Enter");
    const got = await page.evaluate(([a, b, c]) => [T.v(a), T.v(b), T.v(c), T.focus()], [`C${r - 1}`, `C${r}`, `C${r + 1}`]);
    ok(`${name}: 10|37 → 1037, pole otwarte przez cały wpis`, mid === "10" && JSON.stringify(got) === JSON.stringify([8, 1037, 5, `C${r + 1}`]), { mid, got });
    if (name.startsWith("klawiatura")) await page.setViewportSize(VIEW);
    await settled(page);
    await fresh(page, name, r);
  }
}
// ADR.POŚR i zwykła suma liczą z wpisanej komórki; na ekran wchodzą po chwili, więc czekamy na skutek
async function fresh(page, name, r, v = 1037) {
  const read = ([a, want]) => { const got = [`E${a}`, `F${a}`].map((ref) => [T.v(ref), Number(String(T.shown(ref)).replace(/\s/g, ""))]); return want === undefined ? got : got.every((x, i) => x[0] === want + i * 5 && x[1] === want + i * 5); };
  await page.waitForFunction(read, [r, v], { timeout: 6000 }).catch(() => {});
  ok(`${name}: po wpisie wyniki formuł świeże w danych i na ekranie`, await page.evaluate(read, [r, v]), await page.evaluate(read, [r]));
}

// ── 2. inne miejsca i sposoby pisania ────────────────────────────────────────
async function otherWays(page) {
  const start = async (ref) => { await page.evaluate((x) => T.pick(x), ref); };
  const vals = (...refs) => page.evaluate((list) => [...list.map((x) => T.v(x)), T.focus()], refs);
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const draw = () => page.evaluate(async () => { renderActiveTable(); rebuildCurrentSheetData(); await T.frames(2); });

  await start("C60"); await press(page, "107"); await page.keyboard.press("ArrowLeft"); await draw(); await press(page, "3"); await page.keyboard.press("Enter");
  let got = await vals("C60", "C61");
  ok("kursor w środku wpisu zostaje na miejscu", same(got, [1037, 5, "C61"]), got);

  await start("C62"); await page.keyboard.press("F2");
  await page.waitForFunction(() => activeCellEditor?.input.selectionStart === 1); // kursor na koniec wchodzi po chwili
  await draw(); await press(page, "7"); await page.keyboard.press("Enter");
  got = await vals("C62");
  ok("poprawianie istniejącej wartości (F2) nie zaczyna od nowa", same(got, [57, "C63"]), got);

  await start("C64"); await press(page, "99"); await draw(); await page.keyboard.press("Escape");
  await settled(page); got = await vals("C64");
  ok("Esc po odłożonym rysowaniu: komórka bez zmian", got[0] === 5 && await page.evaluate(() => T.field() === null && T.shown("C64") === "5"), got);

  // polskie litery: pierwsza prosto na siatce (Option / AltGr), reszta w polu
  await start("B66");
  await page.evaluate(() => (document.activeElement || document.body).dispatchEvent(new KeyboardEvent("keydown", { key: "ż", code: "KeyZ", altKey: true, bubbles: true, cancelable: true })));
  await page.keyboard.insertText("ół"); await draw(); await page.keyboard.insertText("ć"); await page.keyboard.press("Enter");
  got = await vals("B66", "B67");
  ok("polskie litery", same(got, ["żółć", "ABC"[65 % 3], "B67"]), got);

  // Tab, Enter i Shift+strzałki tuż po wpisie, z rysowaniem przed każdym drugim znakiem
  await start("C70");
  for (const [text, key] of [["1001", "Tab"], ["1002", "Enter"], ["1003", "Shift+ArrowRight"], ["1004", "Shift+ArrowDown"], ["1005", "Shift+Tab"], ["1006", "Shift+Enter"]]) {
    await press(page, text.slice(0, 2)); await page.evaluate(() => { renderActiveTable(); }); await press(page, text.slice(2)); await page.keyboard.press(key);
  }
  got = await vals("C70", "D70", "C71", "D71", "D72", "C72", "C73");
  ok("Tab, Enter i Shift+strzałki tuż po wpisie", same(got, [1001, 1002, 1003, 1004, 1005, 1006, 5, "C71"]), got);
  for (const [text, key] of [["11", "ArrowDown"], ["12", "ArrowDown"], ["13", "ArrowDown"]]) { await press(page, text); await page.keyboard.press("Enter"); await page.keyboard.press(key); }
  got = await vals("C71", "C72", "C73", "C74", "C75");
  ok("Enter i strzałka tuż po nim", same(got, [11, 1006, 12, 5, 13, "C77"]), got);

  // wejście w inną komórkę myszą albo palcem i od razu następny wpis. Człowiek trzyma przycisk ok. 90 ms: wynik formuły
  // przychodził w tym czasie, kliknięcie przepadało, a „2048” nadpisywało 1037
  await start("C78"); await press(page, "10"); await draw(); await press(page, "37");
  const at = async (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); const cell = page.locator(`#dataTable tr[data-row-key="wide:${r}"] > td[data-col-index="${c}"]`); await cell.scrollIntoViewIfNeeded(); const b = await cell.boundingBox(); return [b.x + b.width / 3, b.y + b.height / 2]; };
  const [x, y] = await at("D79");
  if (MOBILE) await page.touchscreen.tap(x, y);
  else { await page.mouse.move(x, y); await page.mouse.down(); await page.waitForTimeout(90); await page.mouse.up(); }
  await page.waitForFunction(() => T.focus() === "D79", null, { timeout: 2000 }).catch(() => {});
  await press(page, "2048"); await page.keyboard.press("Enter");
  got = await vals("C78", "D79");
  ok("kliknięcie innej komórki po wpisie i od razu następny wpis", same(got, [1037, 2048, "D80"]), got);
  await fresh(page, "kliknięcie innej komórki", 78);

  // polecenie z przycisku, który zostawia fokus w polu, dalej zapisuje wpis od razu
  await start("C80"); await press(page, "44");
  await page.evaluate(() => { const b = document.querySelector("#rbCmds button, #sheetRibbon button, button"); b.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true })); renderActiveTable(); });
  got = await vals("C80");
  ok("polecenie z przycisku zapisuje otwarty wpis", got[0] === 44 && await page.evaluate(() => T.field() === null), got);

  // przełączenie do innej aplikacji: okno traci fokus, pole dalej jest aktywne
  await start("C82"); await press(page, "10");
  await page.evaluate(async () => {
    activeCellEditor.input.dispatchEvent(new FocusEvent("blur"));
    Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
    document.dispatchEvent(new Event("visibilitychange"));
    window.__naBoku = T.v("C82"); // system może zamknąć aplikację w tle: wpis musi już być w arkuszu
    delete document.visibilityState;
    document.dispatchEvent(new Event("visibilitychange"));
    await T.frames(2);
  });
  await press(page, "37"); await page.keyboard.press("Enter");
  got = [await page.evaluate(() => window.__naBoku), ...await vals("C82", "C83")];
  ok("przejście do innej aplikacji i powrót w połowie wpisu", same(got, [10, 1037, 5, "C83"]), got);

  // daleko przewinięta tabela: znak wraca do swojej komórki, a przerwany wpis jest dalej tym samym wpisem
  const far = () => page.evaluate(async () => { tableWrapEl.scrollTop = tableWrapEl.scrollHeight; tableWrapEl.dispatchEvent(new Event("scroll")); await T.frames(4); });
  await start("C84"); await far(); await press(page, "1037"); await page.keyboard.press("Enter");
  got = await vals("C84"); ok("pisanie po przewinięciu daleko od zaznaczonej komórki", same(got, [1037, "C85"]), got);
  await start("C86"); await press(page, "10"); await far(); await press(page, "37"); await page.keyboard.press("Enter");
  got = await vals("C86"); ok("przewinięcie daleko w połowie wpisu", same(got, [1037, "C87"]), got);

  // pasek formuły
  await start("C90"); if (MOBILE) await page.keyboard.press("F2"); // na telefonie pasek formuły widać dopiero przy edycji
  await page.click("#formulaInput"); await page.keyboard.press("ControlOrMeta+a"); await press(page, "10"); await draw();
  await page.evaluate(async () => { swbFormulaTouched("Dane", 49, 2); await swbFormulaWhenIdle(15000); await T.frames(2); });
  await press(page, "37"); await page.keyboard.press("Enter");
  got = await vals("C90", "C91"); ok("pasek formuły", same(got, [1037, 5, "C91"]), got);
  await fresh(page, "pasek formuły", 90);

  // składanie znaków (IME) — tylko Chromium pozwala je zagrać z zewnątrz
  if (ENGINE === "chromium") {
    const cdp = await page.context().newCDPSession(page);
    await start("B92"); await page.keyboard.press("F2"); await page.keyboard.press("ControlOrMeta+a");
    await cdp.send("Input.imeSetComposition", { text: "に", selectionStart: 1, selectionEnd: 1 }); await draw();
    await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
    await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", key: "Enter", code: "Enter", windowsVirtualKeyCode: 229 });
    await cdp.send("Input.insertText", { text: "日本" });
    const mid = await page.evaluate(() => T.field());
    await page.keyboard.press("Enter");
    got = [mid, ...await vals("B92", "B93")];
    ok("składanie znaków (IME): Enter wybiera znak, dopiero następny kończy wpis", same(got, ["日本", "日本", "ABC"[91 % 3], "B93"]), got);
  }

  // Wpisywanie: pole kartki
  await page.evaluate(() => window.__entry.open());
  await page.waitForSelector("#enTargetInput");
  await page.evaluate(() => document.getElementById("enSettingsBtn").click());
  await page.selectOption("#enKeyCol", "0"); // wiersz szukany po „Nr”
  await page.evaluate(() => document.getElementById("enSettingsBtn").click());
  await page.click("#enTargetInput");
  await press(page, "9"); await draw(); await press(page, "5"); await page.keyboard.press("Enter");
  await page.waitForFunction(() => window.__entry.state().step === 2);
  if (await page.$("#enSmartOff")) await page.click("#enSmartOff");
  await page.click("#enF2"); await page.keyboard.press("ControlOrMeta+a"); await press(page, "10"); await draw();
  await EVENTS["powrót aplikacji z tła"](page); await EVENTS["zmiana rozmiaru okna"](page);
  await page.evaluate(async () => { swbFormulaTouched("Dane", 49, 2); await swbFormulaWhenIdle(15000); await T.frames(2); });
  await press(page, "37");
  got = await page.evaluate(() => { const s = window.__entry.state(); return [s.target.rowIndex0 + 1, document.getElementById("enF2").value, s.fields[2]]; });
  ok("Wpisywanie: pole kartki w trakcie przerysowań", same(got, [96, "1037", "1037"]), got);
  await page.evaluate(() => window.__entry.close());
  await page.waitForSelector("#entryOverlay", { state: "hidden" });
  await settled(page);

  // inny arkusz i inny plik w trakcie wpisu: wpis nie może trafić pod ten sam adres gdzie indziej
  await start("C98"); await press(page, "77");
  await page.evaluate(() => { sheetSelect.value = "Inny"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Inny" && currentDisplayModel.headers.includes("Trzecia")); await settled(page);
  got = await page.evaluate(() => [T.v("C98"), T.v("C98", "Inny"), T.field()]);
  ok("zmiana arkusza w trakcie wpisu: wpis zostaje w swoim arkuszu", same(got, [77, null, null]), got);
  await start("C20"); await press(page, "66");
  await page.evaluate(() => { setDirtyState(false); window.__wb = workbook; });
  await page.evaluate(() => { const f = activeCellEditor.input; f.focus(); });
  await load(page, "drugi.xlsx");
  got = await page.evaluate(() => [workbook !== window.__wb, T.v("C20"), T.v("C20", "Inny"), T.field()]);
  ok("inny plik otwarty w trakcie wpisu: wpis nie wchodzi do nowego pliku", same(got, [true, 5, 7, null]), got);
}

// Wynik formuły czeka na koniec przewijania. Zegar Safari bywa zaokrąglony, licznik odpalał się wtedy „za wcześnie”
// i wynik nie wchodził na ekran wcale. Tu zegar strony chodzi co 100 ms, więc za wczesny licznik jest pewny.
async function idleAlways(page) {
  const lost = await page.evaluate(async () => {
    const real = performance.now.bind(performance);
    let missing = 0;
    performance.now = () => Math.floor(real() / 100) * 100;
    for (let i = 0; i < 4; i++) {
      let came = false;
      swbVirt.onIdle(() => {}); // stan początkowy bez zaległych
      tableWrapEl.dispatchEvent(new Event("scroll"));
      swbVirt.onIdle(() => { came = true; });
      tableWrapEl.dispatchEvent(new Event("scroll"));
      for (const end = real() + 1500; !came && real() < end;) await new Promise((r) => setTimeout(r, 20));
      if (!came) missing++;
    }
    delete performance.now;
    return missing;
  });
  ok("wynik czekający na koniec przewijania zawsze wchodzi na ekran", lost === 0, { nieDoszło: lost });
}

// ── 3. serie w tempie człowieka i szybciej ───────────────────────────────────
// Każda strona to inne tempo i inny ciąg: losowe liczby, przerwy, Enter / Tab / Shift+Enter, w tle Worker, filtr, rozmiar.
const rng = (s) => () => { s = (s + 0x6D2B79F5) | 0; let t = Math.imul(s ^ (s >>> 15), 1 | s); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
async function series(page, delay, seed) {
  const rand = rng(seed), want = new Map();
  let r = 3 + Math.floor(rand() * 20), col = "C";
  await page.evaluate((ref) => T.pick(ref), `C${r}`);
  await page.evaluate((s) => { // zdarzenia z tła lecą własnym tempem, niezależnie od klawiszy
    const jobs = [() => scheduleViewRefresh({ table: true, analyses: true }), () => { swbRefreshRows(); renderActiveTable(); }, () => updateCellStats(), () => swbDrafts.save(), () => rebuildCurrentSheetData()];
    let i = s; window.__tlo = setInterval(() => jobs[i++ % jobs.length](), 170);
  }, seed);
  for (let k = 0; k < 30; k++) {
    const v = 1000 + Math.floor(rand() * 9000);
    want.set(`${col}${r}`, v);
    await press(page, String(v), delay);
    const key = col === "C" ? (rand() < 0.4 ? "Tab" : "Enter") : (rand() < 0.3 ? "Shift+Tab" : "Enter");
    await page.keyboard.press(key);
    if (key === "Tab") col = "D"; else if (key === "Shift+Tab") { col = "C"; r++; await page.keyboard.press("ArrowDown"); } else { r++; if (col === "D") col = "C"; }
    await page.waitForTimeout([0, 20, delay, 130, 300][Math.floor(rand() * 5)]);
  }
  await page.evaluate(() => clearInterval(window.__tlo));
  await settled(page);
  return page.evaluate((list) => {
    const m = new Map(list), bad = [];
    for (let row = 2; row <= 100; row++) for (const c of "CD") { const got = T.v(c + row), exp = m.get(c + row) ?? 5; if (got !== exp) bad.push([c + row, exp, got]); }
    for (let row = 2; row <= 100; row++) { const c = T.v("C" + row), d = T.v("D" + row); if (T.v("E" + row) !== c || T.v("F" + row) !== c + d) bad.push([`formuły ${row}`, c, T.v("E" + row), T.v("F" + row)]); }
    return bad;
  }, [...want]);
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await open(browser);
  if (process.env.TYLKO !== "serie") {
    await midEntry(page);
    await idleAlways(page);
    await otherWays(page);
  }
  ok("bez błędów strony", !page.errors.length, page.errors);
  await page.context().close();
  const seed0 = Number(process.env.SEED || 1);
  let typed = 0;
  for (let s = 0; s < SERIE; s++) {
    await Promise.all([30, 60, 90].map(async (delay) => {
      const p = await open(browser);
      const bad = await series(p, delay, seed0 + s * 10 + delay);
      typed += 30;
      ok(`seria co ${delay} ms (ziarno ${seed0 + s * 10 + delay}): 30 wpisów w swoich komórkach, formuły świeże`, !bad.length && !p.errors.length, { bad: bad.slice(0, 6), ile: bad.length, bledy: p.errors });
      await p.context().close();
    }));
  }
  console.log(`wpisów w seriach: ${typed}`);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });
