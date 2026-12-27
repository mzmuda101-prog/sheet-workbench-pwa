// edit-leftovers-playwright.js — po Cofnij, wypełnianiu i przerwanym wpisie nic nie zostaje ani nie skacze.
//   node scripts/edit-leftovers-playwright.js     ENGINE=webkit …
// 1. telefon: górny pasek ma stałą wysokość przy Cofnij i Ponów, a stuknięcie w najniższy wiersz w połowie wpisu trafia;
// 2. dane przebudowane w trakcie przeciągania uchwytu: ekran pokazuje to, co w arkuszu;
// 3. ukrycie aplikacji w połowie wpisu i Esc (oraz szybkie Cofnij formuły): bez formatu daty, bez „zmienionego” wiersza,
//    a dymek o formułach w nowym wierszu dopiero po zatwierdzeniu.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `ślady po edycji (${ENGINE})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// D = ADR.POŚR (cały skoroszyt liczy Worker), E = data z formuły w formacie Ogólnym
function fixture() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kwota", "Data", "Tlo", "Nazajutrz", "Suma"], ...Array.from({ length: 40 }, (_, i) => [i + 1, 5, new Date(Date.UTC(2026, 2, 1 + (i % 28))), 5, 46094, 10])], { cellDates: true, dateNF: "yyyy-mm-dd" });
  for (let r = 2; r <= 41; r++) {
    ws[`D${r}`] = { t: "n", v: 5, f: `INDIRECT("B${r}")` };
    ws[`E${r}`] = { t: "n", v: 46082 + ((r - 2) % 28) + 1, f: `C${r}+1` };
    ws[`F${r}`] = { t: "n", v: 10, f: `B${r}*2` };
  }
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
}

async function open(browser, context) {
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...context })).newPage();
  page.setDefaultTimeout(20000);
  page.on("pageerror", (e) => ok("bez błędów na stronie", false, e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  await page.setInputFiles("#fileInput", { name: "Budżet domowy.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: fixture() });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    window.toasts = [];
    const shown = toast;
    toast = (msg, ...rest) => { window.toasts.push(msg); return shown(msg, ...rest); };
    window.T = {
      pick(ref) { setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(ref), { scroll: true }); giveGridDomFocus(); },
      v: (ref) => workbook.Sheets.Dane[ref]?.v ?? null,
      focus: () => XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 + currentStartCol }),
      td: (ref) => { const [rowKey, colIndex0] = at(ref); return findCellElement({ rowKey, colIndex0 }); },
      async hideAndBack() {
        Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
        document.dispatchEvent(new Event("visibilitychange"));
        await swbDrafts._flush();
        delete document.visibilityState;
        document.dispatchEvent(new Event("visibilitychange"));
      },
      trace: (ref) => ({ f: workbook.Sheets.Dane[ref].f, format: workbook.Sheets.Dane[ref].z ?? null, edit: pendingEdits.Dane?.[ref] ?? null, shown: T.td(ref).textContent }),
    };
  });
  return page;
}
const enter = async (page, ref, text) => { await page.evaluate((r) => T.pick(r), ref); await page.keyboard.type(text); await page.keyboard.press("Enter"); await settled(page); };

async function phoneBar(browser, width) {
  const page = await open(browser, { viewport: { width, height: 844 }, hasTouch: true, isMobile: true });
  const bar = () => page.evaluate(() => {
    const top = document.getElementById("phTop");
    const seen = [...top.querySelectorAll("button")].map((b) => b.getBoundingClientRect()).filter((r) => r.width);
    return { h: Math.round(top.getBoundingClientRect().height), table: Math.round(tableWrapEl.getBoundingClientRect().top), fits: seen.every((r) => r.left >= 0 && r.right <= innerWidth), redo: !!document.getElementById("redoBtn").getClientRects().length };
  });
  const start = await bar();
  await enter(page, "B5", "2086");
  const typed = await bar();
  await page.evaluate(() => undoLast());
  await settled(page);
  const undone = await bar();
  await page.evaluate(() => redoLast());
  await settled(page);
  const redone = await bar();
  const all = [start, typed, undone, redone];
  ok(`telefon ${width} px: pasek i tabela stoją w miejscu przy wpisie, Cofnij i Ponów`, undone.redo && all.every((b) => b.h === start.h && b.table === start.table), all);
  ok(`telefon ${width} px: przyciski paska mieszczą się na ekranie`, all.every((b) => b.fits), all);

  await page.evaluate(() => { undoLast(); });
  await settled(page);
  await page.evaluate(() => T.pick("B6"));
  await page.keyboard.type("5441");
  const low = await page.evaluate(() => { // najniższa kwota, którą da się stuknąć
    let best = null;
    for (const td of document.querySelectorAll('#dataTable tbody tr[data-row-key] > td[data-col-index="1"]')) {
      const b = td.getBoundingClientRect(), x = b.x + b.width / 3, y = b.y + b.height / 2;
      if (td.contains(document.elementFromPoint(x, y))) best = { ref: `B${Number(td.parentElement.dataset.rowKey.split(":")[1]) + 1}`, x, y };
    }
    return best;
  });
  await page.touchscreen.tap(low.x, low.y);
  await page.waitForFunction(() => T.v("B6") === 5441);
  await settled(page);
  const focus = await page.evaluate(() => T.focus());
  await page.keyboard.type("4");
  await page.keyboard.press("Enter");
  await settled(page);
  const got = await page.evaluate((ref) => [T.v("B6"), T.v(ref)], low.ref);
  ok(`telefon ${width} px: po Cofnij stuknięcie w najniższy wiersz trafia, a cyfry idą do niego`, focus === low.ref && got.join() === "5441,4", { low, focus, got });
  await page.context().close();
}

// „Ponów” i „Zapisz 12” naraz: najszerszy pasek
async function phoneBarFull(browser, width, locale) {
  const page = await open(browser, { viewport: { width, height: 568 }, hasTouch: true, isMobile: true, locale });
  for (let r = 3; r <= 15; r++) await page.evaluate((ref) => { const { r: row, c } = XLSX.utils.decode_cell(ref); writeCellFromInput(currentDisplayModel, getRowByKey(`wide:${row}`), c - currentStartCol, "8"); setDirtyState(true); }, `B${r}`);
  await page.evaluate(() => undoLast());
  await settled(page);
  const got = await page.evaluate(() => ({
    out: [...document.querySelectorAll("#phTop button")].filter((b) => b.getClientRects().length).map((b) => [b.id, Math.round(b.getBoundingClientRect().right)]).filter(([, x]) => x > innerWidth),
    redo: !!document.getElementById("redoBtn").getClientRects().length, changes: Number(document.getElementById("heroSaveCount").textContent), name: document.getElementById("phName").offsetWidth, page: document.documentElement.scrollWidth, wide: innerWidth, h: document.getElementById("phTop").offsetHeight }));
  ok(`telefon ${width} px (${locale}), kilkanaście zmian i Ponów: menu na ekranie, strona nie jeździ w bok`, got.redo && got.changes >= 10 && !got.out.length && got.page <= width && got.wide === width && got.name > 0 && got.h === 45, got);
  if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${ENGINE}-${width}-${locale}.png` });
  await page.context().close();
}

async function fillWhileRebuilt(page) {
  await enter(page, "B5", "77");
  await page.evaluate(() => T.pick("B5"));
  const place = () => page.evaluate(() => { // uchwyt stoi na rogu zaznaczonej komórki
    const box = (el) => el?.getClientRects()[0];
    const h = box(document.querySelector(".fill-handle:not(.sel-start)")), c = box(T.td("B5")), t = box(T.td("B9"));
    return h && Math.abs(h.x + h.width / 2 - c.right) < 12 && Math.abs(h.y + h.height / 2 - c.bottom) < 12 ? { h: [h.x + h.width / 2, h.y + h.height / 2], t: [t.x + t.width / 2, t.y + t.height / 2] } : null;
  });
  let at = null;
  while (!(at = await place())) await page.evaluate(() => new Promise(requestAnimationFrame));
  await page.mouse.move(...at.h);
  await page.mouse.down();
  await page.mouse.move(at.t[0], (at.h[1] + at.t[1]) / 2, { steps: 3 });
  await page.evaluate(() => rebuildCurrentSheetData());
  await page.mouse.move(...at.t, { steps: 3 });
  await page.mouse.up();
  await settled(page);
  const got = await page.evaluate(() => ["B6", "B9", "F9"].map((r) => [T.v(r), T.td(r).textContent]));
  ok("wypełnianie uchwytem mimo przebudowy danych: ekran = arkusz", JSON.stringify(got) === JSON.stringify([[77, "77"], [77, "77"], [154, "154"]]), got);
  const same = await page.evaluate(() => currentDisplayModel.rows.every((r) => baseRows.includes(r)));
  ok("po wypełnieniu tabela stoi na bieżących wierszach", same);
}

// System nie przysłał puszczenia: następny ruch myszy bez przycisku kończy przeciąganie, nic się nie wypełnia, a tabela rysuje zaległe.
async function fillReleaseLost(page) {
  await page.evaluate(() => T.pick("B12"));
  await settled(page);
  const at = await page.evaluate(() => { const mid = (el) => { const b = el.getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2]; }; return { h: mid(document.querySelector(".fill-handle:not(.sel-start)")), t: mid(T.td("B14")) }; });
  await page.evaluate(() => {
    window.eat = (e) => e.stopImmediatePropagation();
    for (const type of ["pointerup", "mouseup"]) window.addEventListener(type, window.eat, true);
  });
  await page.mouse.move(...at.h);
  await page.mouse.down();
  await page.mouse.move(...at.t, { steps: 3 });
  const held = await page.evaluate(() => { const was = swbFillHandle.dragging; workbook.Sheets.Dane.B20.v = 321; delete workbook.Sheets.Dane.B20.w; bumpSheetDataStamp(); rebuildCurrentSheetData(); return was; });
  await page.mouse.up();
  await page.evaluate(() => { for (const type of ["pointerup", "mouseup"]) window.removeEventListener(type, window.eat, true); });
  await page.mouse.move(at.t[0] + 5, at.t[1] + 5);
  const drawn = await page.waitForFunction(() => T.td("B20").textContent === "321", null, { timeout: 4000 }).then(() => true, () => false);
  const got = await page.evaluate(() => ({ dragging: swbFillHandle.dragging, b: ["B13", "B14"].map(T.v), shown: T.td("B20").textContent }));
  ok("zgubione puszczenie uchwytu nie zatrzymuje rysowania i niczego nie wypełnia", held && drawn && !got.dragging && got.b.join() === "5,5", { held, ...got });
}

async function hiddenEntry(page) {
  const retype = async (ref, text) => { await page.evaluate((r) => T.pick(r), ref); await page.keyboard.press("F2"); await page.keyboard.press("ControlOrMeta+a"); await page.keyboard.insertText(text); };
  const idle = async () => { await page.evaluate(() => swbFormulaWhenIdle(15000)); await settled(page); };
  const before = await page.evaluate(() => T.trace("E12"));
  await retype("E12", "=C3");
  await page.evaluate(() => T.hideAndBack());
  await page.keyboard.press("Escape");
  await idle();
  const after = await page.evaluate(() => T.trace("E12"));
  ok("ukrycie w połowie formuły i Esc: komórka bez śladu", before.format === null && JSON.stringify(after) === JSON.stringify(before), { before, after });
  ok("ukrycie i Esc: wiersz nie jest „zmieniony”", await page.evaluate(() => !swbChangedSinceOpen.get("Dane")?.has(11)));

  const was = await page.evaluate(() => T.trace("E15"));
  await retype("E15", "=C3");
  await page.evaluate(() => { activeCellEditor.commit(); undoLast(); }); // zanim Worker odpowie
  await idle();
  const undone = await page.evaluate(() => T.trace("E15"));
  ok("szybkie Cofnij formuły: bez formatu daty", JSON.stringify(undone) === JSON.stringify(was), { was, undone });
  await page.evaluate(() => { redoLast(); });
  await idle();
  const redone = await page.evaluate(() => T.trace("E15"));
  ok("Ponów tej formuły: format daty jak po zwykłym wpisie", redone.f === "C3" && /y/.test(redone.format || ""), redone);

  await page.evaluate(() => { window.toasts.length = 0; T.pick("B41"); });
  await page.keyboard.press("Enter");
  await page.keyboard.type("5");
  await page.evaluate(() => T.hideAndBack());
  const early = await page.evaluate(() => [...window.toasts]);
  await page.keyboard.press("Enter");
  await idle();
  const late = await page.evaluate(() => ({ toasts: window.toasts, sum: T.v("F42") }));
  ok("nowy wiersz: dymek o formułach dopiero po zatwierdzeniu", early.length === 0 && late.toasts.length === 1 && late.sum === 10, { early, late });
}

(async () => {
  const browser = await pw[ENGINE].launch();
  for (const width of [390, 320]) await phoneBar(browser, width);
  for (const [width, locale] of [[320, "pl-PL"], [320, "en-US"], [390, "pl-PL"]]) await phoneBarFull(browser, width, locale);
  const page = await open(browser, { viewport: { width: 1280, height: 860 } });
  await fillWhileRebuilt(page);
  await fillReleaseLost(page);
  await hiddenEntry(page);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko dobrze`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e); process.exit(1); });
