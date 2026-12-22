// touch-safety-playwright.js — bezpieczny dotyk na iPhonie i iPadzie (zwiad 2026-12-22: B13, B14, B21, B22, B4, B5).
//   node scripts/touch-safety-playwright.js     ENGINE=webkit …
//
// Błędy: przy niskich wierszach stuknięcie wiersz niżej otwierało menu poprzedniej komórki, a „Usuń wiersz” usuwał
// inny wiersz niż w tytule menu; „×” zasłaniał „Σ”; iPad nie pokazywał nazwy arkusza i miał przyciski 24–28 px;
// „Zapisz jako” bez marginesów i z „_edited” dla nowego pliku; Shift+Spacja, a potem ⌘+ / ⌘− pytało o wiersz.

const pw = require("playwright");
const fs = require("fs");
const os = require("os");
const path = require("path");
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const fails = [];
const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}`); if (!cond) fails.push(`${name} — ${JSON.stringify(got)}`); };

const NAMES = ["Czynsz", "Zakupy", "Prąd", "Kino", "Gaz", "Woda", "Auto", "Dom", "Pies", "Kot"];
function lowRowsFile() {
  const rows = [["Opis", "Typ", "Kwota"], ...NAMES.map((n, i) => [n, `t${i}`, (i + 1) * 100])];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!rows"] = rows.map(() => ({ hpt: 15 })); // 20 px, domyślna wysokość wiersza w Excelu
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Budżet");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["X"], [1]]), "Inny");
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "touch-")), "niski.xlsx");
  fs.writeFileSync(file, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  return file;
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const file = lowRowsFile();
  const errors = [];

  async function open(w, h, touch, withFile = true) {
    const ctx = await browser.newContext({ viewport: { width: w, height: h }, ...(touch ? { isMobile: true, hasTouch: true } : {}), serviceWorkers: "block", locale: "pl-PL" });
    await ctx.addInitScript(() => {
      localStorage.setItem("introPlayed", "true");
      for (const k of ["showOpenFilePicker", "showSaveFilePicker"]) { delete Window.prototype[k]; delete window[k]; } // jak Safari
    });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL);
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    if (withFile) await page.setInputFiles("#fileInput", file);
    else await page.locator("#emptyNewBtn").click();
    const ready = () => page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th") && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 30000 });
    await ready();
    await page.waitForTimeout(500);
    const box = (sel) => page.locator(sel).first().boundingBox();
    const td = (row, col) => `#dataTable tr[data-row-key$=":${row - 1}"] td[data-col-index="${col}"]`;
    return {
      ctx, page, box, td, ready,
      // dwa stuknięcia w tę samą komórkę w 420 ms to edycja — stąd odstęp
      tap: async (sel, fx = 0.5) => { const b = await box(sel); await page.touchscreen.tap(b.x + b.width * fx, b.y + b.height / 2); await page.waitForTimeout(450); },
      state: () => page.evaluate(() => ({ cell: focusedCellState && `${+focusedCellState.rowKey.split(":")[1] + 1}:${focusedCellState.colIndex0}`, menu: document.querySelector("#cellMenu:not(.hidden) .cell-menu-head")?.textContent || null })),
      names: () => page.evaluate(() => baseRows.map((r) => String(r.values[0] ?? "")).filter(Boolean)),
      select: (row, col) => page.evaluate(([r, c]) => { setSelectionKind("cell"); setFocusedCell(`wide:${r - 1}`, c, { scroll: false }); }, [row, col]),
      waitRows: (n) => page.waitForFunction((k) => baseRows.filter((r) => String(r.values[0] ?? "")).length === k, n, { timeout: 8000 }).catch(() => {}),
      small: (sels) => page.evaluate((list) => list.flatMap((s) => [...document.querySelectorAll(s)]).filter((e) => e.getClientRects().length)
        .map((e) => { const r = e.getBoundingClientRect(); return { id: e.id || e.className, w: Math.round(r.width), h: Math.round(r.height), out: r.left < 0 || r.right > innerWidth + 0.5 }; })
        .filter((r) => r.w < 36 || r.h < 36 || r.out), sels),
    };
  }
  const without = (...gone) => NAMES.filter((n) => !gone.includes(n));
  const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  async function phoneAndTablet(w, h) {
    const T = await open(w, h, true);
    const { page, td } = T;
    const at = `${w} px`;

    // ── B13: stuknięcie zaznacza komórkę spod palca ──
    const hits = [];
    for (const [from, to, fx] of [[[3, 1], [4, 1], 0.5], [[4, 1], [5, 1], 0.93], [[5, 0], [6, 0], 0.4], [[6, 2], [7, 2], 0.3]]) {
      await T.select(...from);
      await T.tap(td(...to), fx);
      const s = await T.state();
      if (s.cell !== to.join(":") || s.menu) hits.push([from, to, fx, s]);
    }
    ok(`${at}: stuknięcie wiersz niżej (także w polu uchwytu) zaznacza tę komórkę, bez menu poprzedniej`, !hits.length, hits);
    await T.tap(td(7, 2), 0.3);
    ok(`${at}: drugie stuknięcie w zaznaczoną komórkę dalej otwiera jej menu`, /600/.test((await T.state()).menu || ""), await T.state());

    // ── menu działa na komórce z tytułu, choć zaznaczenie się zmieniło ──
    await T.select(3, 0);
    await T.tap(td(3, 0), 0.4);
    const title = (await T.state()).menu;
    await T.select(4, 0);
    await page.locator("#cellMenu .cmi-del-row").tap();
    await T.waitRows(9);
    ok(`${at}: „Usuń wiersz” usuwa wiersz z tytułu menu`, /Zakupy/.test(title || "") && eq(await T.names(), without("Zakupy")), [title, await T.names()]);

    // ── uchwyt dalej daje się złapać palcem i rozciąga zaznaczenie ──
    await page.waitForTimeout(400);
    await T.select(3, 0);
    await page.waitForTimeout(100);
    const range = await page.evaluate(() => {
      const el = document.querySelector(".fill-handle:not(.sel-start)");
      const b = el.getBoundingClientRect();
      const x = b.left + b.width / 2, y = b.top + b.height / 2;
      const grab = document.elementFromPoint(x, y) === el && b.width >= 36;
      const ev = (type, dy) => (type === "pointerdown" ? el : window).dispatchEvent(new PointerEvent(type, { pointerId: 7, pointerType: "touch", button: 0, clientX: x - 12, clientY: y + dy, bubbles: true, cancelable: true }));
      ev("pointerdown", 0); ev("pointermove", 20); ev("pointermove", 45); ev("pointerup", 45);
      const r = getSelectionRectangle();
      return { grab, rows: r && r.rowCount };
    });
    ok(`${at}: uchwyt zaznaczania ma 36 px i rozciąga zakres`, range.grab && range.rows >= 3, range);

    // ── B14 i B22 ──
    await T.select(4, 0);
    await T.tap(td(5, 1), 0.3);
    await page.evaluate(() => document.getElementById("scrollTopFab").classList.add("is-visible"));
    const over = await page.evaluate(() => {
      const r = (id) => document.getElementById(id).getBoundingClientRect();
      const foot = r("tableFoot");
      return { x: r("clearSelectionFab").bottom, top: r("scrollTopFab").bottom, foot: foot.top, seen: document.getElementById("clearSelectionFab").classList.contains("is-visible") };
    });
    ok(`${at}: „×” i „Do góry” stoją nad dolnym paskiem (nie na Σ)`, over.seen && over.x <= over.foot && over.top <= over.foot, over);
    const bar = w > 768
      ? ["#rbFileBtn", ".rb-r1 .rb-nudge", "#cmdPaletteBtn", "#rbModeBtn", "#heroSaveBtn", ".rb-r1 #appMenuBtn", ".rb-r1 .rb-search", "#nlqOpenBtn", "#qsMoreBtn", "#heroSheetBtn"]
      : ["#nlqOpenBtn", "#qsMoreBtn", ".ph-top button"];
    const small = await T.small(bar);
    ok(`${at}: przyciski górnego paska i szukania mają co najmniej 36 px i mieszczą się w oknie`, !small.length && await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), small);

    if (w > 768) {
      // ── B21: nazwa arkusza i przejście do innego ──
      const label = () => page.evaluate(() => { const b = document.querySelector("#heroSheetBtn .hero-sheet-name"); const r = b.getBoundingClientRect(); return r.width > 20 && r.right < innerWidth ? b.textContent.trim() : null; });
      const before = await label();
      await page.locator("#heroSheetBtn").tap();
      await page.locator(".sheet-menu [role=option], .sheet-menu .sheet-menu-item").filter({ hasText: "Inny" }).first().tap();
      await page.waitForFunction(() => currentSheetName === "Inny", null, { timeout: 8000 }).catch(() => {});
      await page.waitForTimeout(300);
      ok(`${at}: widać nazwę bieżącego arkusza i da się przejść do innego`, before === "Budżet" && (await label()) === "Inny", [before, await label()]);
    }
    await T.ctx.close();
  }

  async function narrowBars(w) {
    const T = await open(w, 1024, true);
    const small = await T.small(w > 768 ? [".rb-r1 button"] : ["#nlqOpenBtn", "#qsMoreBtn", ".ph-top button"]);
    // karty wstążki przewijają się w bok (z podpowiedzią „+3”), więc mogą wystawać poza swój pasek
    const bad = small.filter((s) => !/rb-tab/.test(s.id));
    ok(`${w} px: górny pasek 36 px, bez ucinania`, !bad.length && await T.page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), bad);
    await T.ctx.close();
  }

  async function desktop() {
    const D = await open(1280, 860, false);
    const { page } = D;
    const dens = await page.evaluate(() => ["rbFileBtn", "heroSaveBtn", "appMenuBtn"].map((id) => Math.round(document.getElementById(id).getBoundingClientRect().height)));
    ok("komputer: gęstość górnego paska bez zmian (26, 28, 28 px)", eq(dens, [26, 28, 28]), dens);

    // ── menu numeru wiersza i litery kolumny też pamiętają swój cel ──
    await page.locator('#dataTable tr[data-row-key$=":3"] > td.row-head').click({ button: "right" });
    await D.select(7, 0);
    await page.locator("#rowOpsMenu .ro-del-row").click();
    await D.waitRows(9);
    ok("komputer: menu numeru wiersza usuwa ten wiersz mimo zmiany zaznaczenia", eq(await D.names(), without("Prąd")), await D.names());
    await page.waitForTimeout(400);
    await page.locator("#dataTable thead tr.guide-row th.guide-cell").nth(1).click({ button: "right" });
    await D.select(3, 0);
    await page.locator("#rowOpsMenu .ro-del-col").click();
    await page.waitForFunction(() => !currentHeaders.includes("Typ"), null, { timeout: 8000 }).catch(() => {});
    const heads = await page.evaluate(() => currentHeaders.slice(0, 2));
    ok("komputer: menu litery kolumny usuwa tę kolumnę", eq(heads, ["Opis", "Kwota"]), heads);
    await page.waitForTimeout(400);
    await page.locator('#dataTable tr.header-row th[data-col-index="1"]').click({ button: "right" });
    await D.select(3, 0);
    await page.locator("#cellMenu .cmi-hdr-sort-desc").click();
    await page.waitForTimeout(400);
    const first = await page.locator("#dataTable tbody tr[data-row-key] td[data-col-index='0']").first().innerText();
    ok("komputer: menu nagłówka sortuje swoją kolumnę", first.trim() === "Kot", first);
    await D.ctx.close();

    // ── B5 ──
    const S = await open(1280, 860, false);
    await S.page.locator(S.td(4, 0)).click();
    await S.page.keyboard.press("Shift+Space");
    await S.page.keyboard.press("ControlOrMeta+-");
    await S.waitRows(9);
    ok("Shift+Spacja, ⌘−: od razu usuwa zaznaczony wiersz", eq(await S.names(), without("Prąd")), await S.names());
    await S.page.waitForTimeout(400);
    await S.page.locator(S.td(4, 0)).click();
    await S.page.keyboard.press("Shift+Space");
    await S.page.keyboard.press("ControlOrMeta+Shift+=");
    await S.page.waitForFunction(() => workbook.Sheets[currentSheetName].A5?.v === "Kino", null, { timeout: 8000 }).catch(() => {});
    const ins = await S.page.evaluate(() => [workbook.Sheets[currentSheetName].A4?.v ?? "", workbook.Sheets[currentSheetName].A5?.v, document.querySelector("#rowOpsMenu:not([hidden])") ? "menu" : ""]);
    ok("Shift+Spacja, ⌘+: od razu wstawia wiersz nad zaznaczonym", eq(ins, ["", "Kino", ""]), ins);
    await S.ctx.close();
  }

  // ── B4 ──
  async function saveAs() {
    const N = await open(390, 844, true, false);
    const { page } = N;
    const askOn = async (page) => {
      await page.evaluate(() => { saveWorkbookAs(); });
      await page.waitForSelector("#saveAsModal:not(.hidden)");
      await page.waitForTimeout(300);
      return page.evaluate(() => {
        const m = document.querySelector("#saveAsModal .modal-content").getBoundingClientRect(), i = document.getElementById("saveAsNameInput").getBoundingClientRect();
        return { name: saveAsNameInputEl.value, left: Math.round(i.left - m.left), right: Math.round(m.right - i.right) };
      });
    };
    const ask = () => askOn(page);
    const fresh = await ask();
    ok("Zapisz jako: marginesy i nazwa nowego skoroszytu bez „_edited”", fresh.left >= 12 && fresh.right >= 12 && /^Zeszyt\d+\.xlsx$/.test(fresh.name), fresh);
    await page.locator("#cancelSaveAsModal").tap();
    // niezapisany nowy skoroszyt odzyskany po odświeżeniu to dalej nowy plik
    const { r, c } = await page.evaluate(() => ({ r: currentHeaderRow, c: currentStartCol }));
    await page.evaluate(async ([row, col]) => {
      updateSheetCell(row, col, "abc");
      setDirtyState(true);
      await swbDrafts.saveImmediately();
      await swbDrafts._flush();
    }, [r, c]);
    await page.reload();
    await page.locator("#draftRecovery .draft-card .btn.primary").first().tap();
    await page.waitForFunction(() => currentDisplayModel && /^Zeszyt/.test(currentFileName) && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 15000 });
    const back = await ask();
    ok("Zapisz jako: odzyskana wersja robocza nowego skoroszytu też bez „_edited”", back.name === fresh.name, back);
    await N.ctx.close();

    const K = await open(390, 844, true);
    const known = await askOn(K.page);
    ok("Zapisz jako: plik z dysku dalej dostaje kopię „_edited”", known.name === "niski_edited.xlsx", known);
    await K.ctx.close();
  }

  await Promise.all([phoneAndTablet(390, 844), phoneAndTablet(820, 1180), desktop()]);
  await Promise.all([narrowBars(768), narrowBars(1024), saveAs()]);
  ok("bez błędów JS", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`\nFAIL (${ENGINE}) ${fails.length}:\n${fails.join("\n")}`); process.exit(1); }
  console.log(`OK (${ENGINE})`);
})().catch((e) => { console.error(e); process.exit(1); });
