// touch-safety-playwright.js — bezpieczny dotyk na iPhonie i iPadzie (zwiad 2026-12-22: B13, B14, B21, B22, B4, B5).
//   node scripts/touch-safety-playwright.js     ENGINE=webkit …
//
// Błędy: przy niskich wierszach stuknięcie wiersz niżej otwierało menu poprzedniej komórki, a „Usuń wiersz” usuwał
// inny wiersz niż w tytule menu; „×” zasłaniał „Σ”; iPad nie pokazywał nazwy arkusza i miał przyciski 24–28 px;
// „Zapisz jako” bez marginesów i z „_edited” dla nowego pliku; Shift+Spacja, a potem ⌘+ / ⌘− pytało o wiersz.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const fails = [];
const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}`); if (!cond) fails.push(`${name} — ${JSON.stringify(got)}`); };

// Przejścia CSS w mierzonych elementach skończone: przycisk albo okno w pół ruchu ma inny rozmiar i miejsce.
const still = (page, sels) => page.waitForFunction((q) => !document.getAnimations().some((a) => a.playState === "running" && Number.isFinite(Number(a.effect?.getComputedTiming().endTime))
  && [.../** @type {NodeListOf<Element>} */ (document.querySelectorAll(q))].some((el) => el.contains(/** @type {any} */ (a.effect).target) || /** @type {any} */ (a.effect).target?.contains(el))), sels.join(","), { timeout: 15000 });

const NAMES = ["Czynsz", "Zakupy", "Prąd", "Kino", "Gaz", "Woda", "Auto", "Dom", "Pies", "Kot"];
const MIXED = Array.from({ length: 12 }, (_, i) => [`R${i + 1}`, (i + 1) % 3 ? "a" : "b", ((i + 1) * 37) % 101]);
const LONG_NAME = "Zestawienie kosztów 2026 Q4 ABC"; // 31 znaków, najwięcej w Excelu
function lowRowsFile(body = NAMES.map((n, i) => [n, `t${i}`, (i + 1) * 100]), sheet = "Budżet") {
  const rows = [["Opis", "Typ", "Kwota"], ...body];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!rows"] = rows.map(() => ({ hpt: 15 })); // 20 px, domyślna wysokość wiersza w Excelu
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheet);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["X"], [1]]), "Inny");
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "touch-")), "niski.xlsx");
  fs.writeFileSync(file, XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  return file;
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const file = lowRowsFile();
  const errors = [];

  async function open(w, h, touch, /** @type {boolean | string} */ withFile = true) {
    const ctx = await browser.newContext({ viewport: { width: w, height: h }, ...(touch ? { isMobile: true, hasTouch: true } : {}), serviceWorkers: "block", locale: "pl-PL" });
    await ctx.addInitScript(() => {
      localStorage.setItem("introPlayed", "true");
      for (const k of ["showOpenFilePicker", "showSaveFilePicker"]) { delete Window.prototype[k]; delete window[k]; } // jak Safari
    });
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL);
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    if (withFile) await page.setInputFiles("#fileInput", withFile === true ? file : withFile);
    else await page.locator("#emptyNewBtn").click();
    // Po wczytaniu pliku i po operacji na wierszach strona robi przejście (vt-scene): przeglądarka pokazuje wtedy obraz strony,
    // więc stuknięcie i elementFromPoint nie trafiają w tabelę. Na serwerze CI trwało dłużej niż stała przerwa.
    const ready = async () => {
      await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th") && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 30000 });
      await settled(page);
    };
    await ready();
    const box = (sel) => page.locator(sel).first().boundingBox();
    const td = (row, col) => `#dataTable tr[data-row-key$=":${row - 1}"] td[data-col-index="${col}"]`;
    return {
      ctx, page, box, td, ready,
      // dwa stuknięcia w tę samą komórkę w 420 ms to edycja — stąd odstęp
      tap: async (sel, fx = 0.5) => { const b = await box(sel); await page.touchscreen.tap(b.x + b.width * fx, b.y + b.height / 2); await page.waitForTimeout(450); await settled(page); },
      state: () => page.evaluate(() => ({ cell: focusedCellState && `${+focusedCellState.rowKey.split(":")[1] + 1}:${focusedCellState.colIndex0}`, menu: document.querySelector("#cellMenu:not(.hidden) .cell-menu-head")?.textContent || null })),
      names: () => page.evaluate(() => baseRows.map((r) => String(r.values[0] ?? "")).filter(Boolean)),
      select: (row, col) => page.evaluate(([r, c]) => { setSelectionKind("cell"); setFocusedCell(`wide:${r - 1}`, c, { scroll: false }); }, [row, col]),
      waitRows: async (n) => {
        await page.waitForFunction((k) => baseRows.filter((r) => String(r.values[0] ?? "")).length === k, n, { timeout: 8000 }).catch(() => {});
        await ready(); // operacja na wierszach wczytuje plik od nowa — tabela stoi w miejscu dopiero po niej
      },
      small: async (sels) => (await still(page, sels), page.evaluate((list) => list.flatMap((s) => [...document.querySelectorAll(s)]).filter((e) => e.getClientRects().length)
        .map((e) => { const r = e.getBoundingClientRect(); return { id: e.id || e.className, w: Math.round(r.width), h: Math.round(r.height), out: r.left < 0 || r.right > innerWidth + 0.5 }; })
        .filter((r) => r.w < 36 || r.h < 36 || r.out), sels)),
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
    await settled(page);
    await T.select(3, 0);
    await settled(page);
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
    await still(page, ["#scrollTopFab", "#clearSelectionFab"]);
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
      await T.ready();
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
    await settled(page);
    await page.locator("#dataTable thead tr.guide-row th.guide-cell").nth(1).click({ button: "right" });
    await D.select(3, 0);
    await page.locator("#rowOpsMenu .ro-del-col").click();
    await page.waitForFunction(() => !currentHeaders.includes("Typ"), null, { timeout: 8000 }).catch(() => {});
    const heads = await page.evaluate(() => currentHeaders.slice(0, 2));
    ok("komputer: menu litery kolumny usuwa tę kolumnę", eq(heads, ["Opis", "Kwota"]), heads);
    await settled(page);
    await page.locator('#dataTable tr.header-row th[data-col-index="1"]').click({ button: "right" });
    await D.select(3, 0);
    await page.locator("#cellMenu .cmi-hdr-sort-desc").click();
    await settled(page);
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
    await settled(S.page);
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
      await settled(page);
      await still(page, ["#saveAsModal .modal-content"]);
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
      swbSessionResume.clearActiveSession(true, true); // ten test sprawdza ręczną kartę „Przywróć”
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

  // ── zakres i jego menu, gdy widok się zmieni (⌘⇧X = reset filtrów, ⌘⌥R = reset sortowania) ──
  async function changedView() {
    const V = await open(1280, 860, false, lowRowsFile(MIXED));
    const { page } = V;
    const td = (name) => page.locator("#dataTable tbody tr[data-row-key]").filter({ has: page.locator(`td[data-col-index="0"]:text-is("${name}")`) }).locator('td[data-col-index="0"]');
    const view = () => page.evaluate(() => currentDisplayModel.rows.map((r) => String(r.values[0] ?? "")));
    const filter = (q) => page.evaluate((v) => { quickSearchEl.value = v; for (const el of [filterOperatorsEl, quickSearchOperatorsEl]) el.checked = true; searchQueryEl.value = v; applyQuickSearch(); }, q);
    const rows = (n) => page.waitForFunction((k) => currentDisplayModel.rows.length === k, n, { timeout: 5000 }).catch(() => {});
    const range = async (names) => { await td(names[0]).click(); await td(names[names.length - 1]).click({ modifiers: ["Shift"] }); };
    const sel = () => page.evaluate(() => { const r = getSelectionRectangle(); return r ? r.model.rows.slice(r.rowStart, r.rowEnd + 1).map((x) => x.values[0]) : [getRowByKey(focusedCellState?.rowKey)?.values[0]]; });
    const menu = () => page.locator("#cellMenu:not(.hidden), #rowOpsMenu:not([hidden])").count();
    const byFilter = { set: async () => { await filter('Typ:="b"'); await rows(4); }, reset: async () => { await page.keyboard.press("ControlOrMeta+Shift+x"); await rows(12); } };
    const bySort = {
      set: async () => { await page.evaluate(() => swbHeaderSort("Kwota", "desc")); await settled(page); },
      reset: async () => { await page.keyboard.press("ControlOrMeta+Alt+r"); await page.waitForFunction(() => currentDisplayModel.rows[0].values[0] === "R1", null, { timeout: 5000 }).catch(() => {}); },
    };
    for (const [what, how] of /** @type {[string, typeof byFilter][]} */ ([["filtr", byFilter], ["sortowanie", bySort]])) {
      for (const from of ["komórki", "numeru wiersza"]) {
        await how.set();
        const picked = (await view()).slice(1, 4);
        await range(picked);
        if (from === "numeru wiersza") await page.evaluate(() => swbSelectWholeRows(focusedCellState.rowKey, selectedCellState.rowKey));
        const cell = td(picked[1]);
        await (from === "komórki" ? cell : cell.locator("xpath=../td[contains(@class,'row-head')]")).click({ button: "right" });
        await page.evaluate(() => renderActiveTable()); // zwykłe odświeżenie niczego nie zamyka
        const before = [await menu(), await sel()];
        await how.reset();
        const after = [await menu(), await sel()];
        ok(`${what}, menu ${from}: zmiana widoku zamyka menu, zakres nie obejmuje obcych wierszy`, eq(before, [1, picked]) && after[0] === 0 && after[1].every((n) => picked.includes(n)), [picked, before, after]);
        await page.keyboard.press("Escape");
        await page.waitForTimeout(550); // tyle po prawym kliku siatka połyka kliknięcia (suppressCellClickUntil)
      }
    }
    // filtr zawęża zakres pod otwartym menu: „Usuń wiersze (5)” też już nie jest prawdą
    await range(["R2", "R3", "R4", "R5", "R6"]);
    await td("R3").click({ button: "right" });
    await filter('Typ:="b"');
    await rows(4);
    ok("włączony filtr też zamyka menu zakresu", (await menu()) === 0, await menu());
    await page.waitForTimeout(550);
    // samo zaznaczenie, bez menu
    for (const [key, name] of [["Delete", "Delete"], ["ControlOrMeta+x", "⌘X"], ["ControlOrMeta+-", "⌘−"]]) {
      await byFilter.set();
      await range(["R3", "R6", "R9"]);
      if (key.endsWith("-")) await page.evaluate(() => swbSelectWholeRows(focusedCellState.rowKey, selectedCellState.rowKey));
      await byFilter.reset();
      await page.keyboard.press(key);
      await settled(page);
      if (key.endsWith("-") && await menu()) await page.locator("#rowOpsMenu .ro-del-row").click();
      if (key === "ControlOrMeta+x") await page.waitForFunction(() => swbCutSource, null, { timeout: 5000 }).catch(() => {});
      else await page.waitForFunction(() => baseRows.filter((r) => String(r.values[0] ?? "")).length < 12, null, { timeout: 8000 }).catch(() => {});
      await V.ready();
      const left = await page.evaluate(() => { const cut = swbCutSource; return baseRows.filter((r) => !cut || r.rowIndex0 < cut.r1 || r.rowIndex0 > cut.r2).map((r) => String(r.values[0] ?? "")).filter(Boolean); });
      const hit = MIXED.map((r) => r[0]).filter((n) => !left.includes(String(n)));
      ok(`po zmianie filtra ${name} rusza tylko to, co było zaznaczone`, hit.length === 1 && hit[0] === "R3", hit);
      await page.keyboard.press(key === "ControlOrMeta+x" ? "Escape" : "ControlOrMeta+z");
      await page.waitForFunction(() => !swbCutSource && baseRows.filter((r) => String(r.values[0] ?? "")).length === 12, null, { timeout: 8000 }).catch(() => {});
      await V.ready();
    }
    // ── menu nagłówka po Cofnij wstawienia kolumny ──
    await page.locator("#dataTable thead tr.guide-row th.guide-cell").nth(1).click({ button: "right" });
    await page.locator("#rowOpsMenu .ro-ins-col-left").click();
    await page.waitForFunction(() => currentHeaders[2] === "Typ", null, { timeout: 5000 });
    await V.ready();
    await page.locator('#dataTable tr.header-row th[data-col-index="2"]').click({ button: "right" });
    const opened = await menu();
    await page.keyboard.press("ControlOrMeta+z");
    await page.waitForFunction(() => currentHeaders[1] === "Typ", null, { timeout: 5000 });
    await V.ready();
    ok("Cofnij zamyka menu nagłówka, którego kolumna się przesunęła", opened === 1 && (await menu()) === 0, [opened, await menu()]);
    await V.ctx.close();
  }

  // ── stuknięcie tuż pod otwartym polem edycji (Chrome przyciąga palec do pola) ──
  async function besideEditor() {
    const T = await open(820, 1180, true);
    const { page, td } = T;
    const edit = async (text) => { await page.evaluate(() => { if (!swbIsEditMode()) sheetEditUi.setMode("edit"); }); await T.select(4, 1); await page.evaluate(() => openCellEditor(findCellElement(focusedCellState))); await settled(page); await page.keyboard.type(text); };
    await edit("NOWE");
    await T.tap(td(5, 1), 0.4);
    const s = await page.evaluate(() => [focusedCellState?.rowKey, !!activeCellEditor, workbook.Sheets[currentSheetName].B4?.v]);
    ok("stuknięcie pod polem edycji zapisuje wpis i zaznacza stukniętą komórkę", eq(s, ["wide:4", false, "NOWE"]), s);
    await edit("=");
    await T.tap(td(5, 1), 0.4);
    const f = await page.evaluate(() => activeCellEditor?.input.value);
    ok("przy pisaniu formuły to samo stuknięcie wstawia adres komórki", f === "=B5", f);
    await page.keyboard.press("Escape");
    // Android: contextmenu po przytrzymaniu niesie przyciągnięty element, a współrzędne spod palca
    for (const type of ["touch", "pen"]) {
      await T.select(4, 1);
      const b = await T.box(td(5, 1));
      const head = await page.evaluate(([x, y, pointerType]) => {
        findCellElement(focusedCellState).dispatchEvent(new PointerEvent("contextmenu", { bubbles: true, cancelable: true, clientX: x, clientY: y, pointerType: String(pointerType) }));
        const text = document.querySelector("#cellMenu:not(.hidden) .cell-menu-head")?.textContent;
        closeCellMenu();
        return text;
      }, [b.x + b.width * 0.4, b.y + b.height / 2, type]);
      ok(`contextmenu (${type}) otwiera menu komórki spod palca`, /t3/.test(head || ""), head);
    }
    await T.ctx.close();
  }

  // ── długa nazwa arkusza nie wypycha powiększenia poza panel ──
  async function longSheetName() {
    const L = await open(820, 1180, true, lowRowsFile(undefined, LONG_NAME));
    const { page } = L;
    const bad = [];
    for (const lang of ["pl", "en"]) {
      await page.evaluate((l) => applyLanguage(l), lang);
      for (const [w, h] of [[769, 1024], [820, 1180], [834, 1112], [844, 390], [1024, 768]]) {
        await page.setViewportSize({ width: w, height: h });
        await settled(page);
        await still(page, ["#tableFoot", "#zoomOutBtn", "#zoomInBtn"]);
        const r = await page.evaluate(() => {
          const edge = Math.min(...["#tableFoot", ".table-panel"].map((s) => document.querySelector(s).getBoundingClientRect().right));
          const name = document.getElementById("heroSheetBtn").getBoundingClientRect();
          return { name: Math.round(name.width), out: ["zoomOutBtn", "zoomInBtn"].filter((id) => {
            const b = document.getElementById(id).getBoundingClientRect();
            return !b.width || b.right > edge;
          }) };
        });
        if (r.out.length || r.name < 72) bad.push([lang, w, r]);
      }
    }
    ok("długa nazwa arkusza: „−” i „+” powiększenia w całości w panelu (769–1024 px, pl i en)", !bad.length, bad);
    await L.ctx.close();
  }

  // ONLY=widok,pole puszcza wybrane części
  const parts = { telefon: () => phoneAndTablet(390, 844), ipad: () => phoneAndTablet(820, 1180), komputer: desktop, widok: changedView, paski: () => Promise.all([narrowBars(768), narrowBars(1024)]), zapis: saveAs, pole: besideEditor, nazwa: longSheetName };
  const run = (...names) => Promise.all(names.filter((n) => !process.env.ONLY || process.env.ONLY.split(",").includes(n)).map((n) => parts[n]()));
  await run("telefon", "ipad", "komputer", "widok");
  await run("paski", "zapis", "pole", "nazwa");
  ok("bez błędów JS", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`\nFAIL (${ENGINE}) ${fails.length}:\n${fails.map((f) => `✗ (${ENGINE}) ${f}`).join("\n")}`); process.exit(1); }
  console.log(`OK (${ENGINE})`);
})().catch((e) => { console.error(e); process.exit(1); });
