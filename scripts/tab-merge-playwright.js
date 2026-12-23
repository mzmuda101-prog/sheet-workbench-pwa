// tab-merge-playwright.js — Tab na zaznaczonej komórce idzie do komórki obok i nie gubi pisania; zakres i wpis na scaleniach.
//   node scripts/tab-merge-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     PART=tab | wpis | zakres (bez tego wszystkie)

const pw = require("playwright");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const PART = process.env.PART || "";
const part = (name) => !PART || PART === name;
const LABEL = `Tab i scalenia (${ENGINE}${MOBILE ? ", 390 px" : ""}${PART ? `, ${PART}` : ""})`;
const fails = [];
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

const book = (sheets) => {
  const wb = XLSX.utils.book_new();
  for (const [name, ws] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, ws, name);
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
};
const grid = (rows, merges = []) => {
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga", "E", "F"], ...Array.from({ length: rows }, (_, i) => [i + 1, "ABC"[i % 3], 5, 5, 5, 5])]);
  ws["!merges"] = merges.map((x) => XLSX.utils.decode_range(x));
  for (const m of ws["!merges"]) for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) delete ws[XLSX.utils.encode_cell({ r, c })];
  return ws;
};
const MERGES = ["A10:F10", "C14:D17", "E20:F22"];

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    const enc = (s) => s && XLSX.utils.encode_cell({ r: Number(s.rowKey.split(":")[1]), c: s.colIndex0 + currentStartCol });
    window.T = {
      pick(ref, kind = "cell") {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind(kind, { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref) => { const x = workbook.Sheets[currentSheetName][ref]; return x?.f ? `=${x.f}` : x?.v ?? null; },
      at: () => enc(focusedCellState),
      // gdzie stoi fokus strony: adres komórki, "body" albo "poza"
      dom: () => { const a = document.activeElement; if (a === document.body) return "body"; return a.matches("#dataTable tr[data-row-key] > td") ? enc({ rowKey: a.parentElement.dataset.rowKey, colIndex0: Number(a.dataset.colIndex) }) : "poza"; },
      box: () => { const r = getSelectionRectangle(); return r && XLSX.utils.encode_range({ s: { r: r.model.rows[r.rowStart].rowIndex0, c: r.colMin }, e: { r: r.model.rows[r.rowEnd].rowIndex0, c: r.colMax } }); },
      cells: () => Object.fromEntries(Object.entries(workbook.Sheets[currentSheetName]).filter(([k, x]) => k[0] !== "!" && x.v != null && x.v !== "").map(([k, x]) => [k, x.v])),
    };
  });
  const load = async (name, sheets) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: book(sheets) });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
  };
  const pick = (ref, kind) => page.evaluate(([r, k]) => T.pick(r, k), [ref, kind]);
  const press = async (...keys) => { for (const k of keys) await page.keyboard.press(k); };
  const where = () => page.evaluate(() => [T.at(), T.dom()]);
  const v = (...refs) => page.evaluate((list) => list.map((r) => T.v(r)), refs);
  const cells = () => page.evaluate(() => T.cells());
  const changed = (a, b) => Object.keys({ ...a, ...b }).filter((k) => a[k] !== b[k]).sort();
  const undo = async () => { await page.evaluate(() => { undoLast(); }); await settled(page); };

  // ── Tab na zaznaczonej komórce ──
  if (part("tab")) {
    await load("tab.xlsx", { Dane: grid(29, MERGES), Drugi: grid(5) });
    for (const [from, keys, want] of [
      ["B4", ["Tab"], "C4"], ["B4", ["Tab", "Tab"], "D4"], ["C4", ["Shift+Tab"], "B4"], ["C4", ["Tab", "Shift+Tab"], "C4"],
      ["E4", ["Tab", "Tab", "Tab"], "F4"], ["B4", ["Shift+Tab", "Shift+Tab"], "A4"],
      ["B15", ["Tab"], "C14"], ["B15", ["Tab", "Tab"], "E15"], ["E15", ["Shift+Tab", "Shift+Tab"], "B15"], ["A10", ["Tab"], "A10"],
      ["B4", ["Tab", "Tab", "Enter"], "B5"], ["B4", ["Tab", "ArrowDown", "Enter"], "C6"],
    ]) {
      await pick(from); await press(...keys);
      ok(`${from} ${keys.join(", ")}`, await where(), [want, want]);
    }
    await pick("E5"); await press("Tab", "Tab", "7", "7", "Enter");
    ok("ostatnia kolumna: pisanie po Tab trafia w zaznaczoną komórkę, nowej kolumny nie ma", [await v("F5", "G5"), await page.evaluate(() => currentHeaders.length)], [[77, null], 6]);
    await pick("B6", "row"); await press("Tab");
    ok("Edycja, zaznaczony wiersz: Tab schodzi na komórkę obok", [await where(), await page.evaluate(() => selectionKind)], [["C6", "C6"], "cell"]);
    await pick("B7"); await page.evaluate(() => document.activeElement.blur()); await press("Tab");
    ok("fokus spadł z tabeli na stronę: Tab dalej idzie po komórkach", await where(), ["C7", "C7"]);
    // wyjście: Esc, potem Tab albo Shift+Tab, jednym skokiem
    for (const key of ["Tab", "Shift+Tab"]) {
      await pick("C8"); await press("Escape");
      ok(`Esc przed ${key}: nic nie jest zaznaczone`, await where(), [null, "body"]);
      await press(key);
      ok(`Esc, ${key}: fokus poza tabelą`, await where(), [null, "poza"]);
      await press(key === "Tab" ? "Shift+Tab" : "Tab");
      ok(`powrót po Esc, ${key}: ta sama komórka`, await where(), ["C8", "C8"]);
    }
    await page.evaluate(() => { sheetEditUi.setMode("view"); }); await pick("C9", "row"); await press("Tab");
    ok("Podgląd, zaznaczony wiersz: Tab wychodzi z tabeli", (await where())[1], "poza");
    await page.evaluate(() => { sheetEditUi.setMode("edit"); });
    // przycisk ma fokus: Tab zostaje przy przyciskach
    await pick("C9"); await page.evaluate(() => { [...document.querySelectorAll("button")].find((b) => b.offsetParent && !b.disabled).focus(); }); await press("Tab");
    ok("fokus na przycisku: Tab nie rusza komórki", (await where())[0], "C9");
    // filtr, sortowanie i drugi arkusz
    await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
    await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
    await pick("B6"); await press("Tab", "4", "2", "Tab", "4", "3", "Enter");
    ok("filtr: wpisy przez Tab w swoim wierszu", [await v("C6", "D6"), (await where())[0]], [[42, 43], "B9"]);
    ok("czytnik ekranu: tabela ma nazwę i opis klawiszy", await page.evaluate(() => { const g = document.getElementById("dataTable"); return [g.getAttribute("role"), !!g.getAttribute("aria-label"), document.getElementById(g.getAttribute("aria-describedby")).textContent.includes("Esc")]; }), ["grid", true, true]);
  }

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `ok — ${LABEL}`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.message}`); process.exit(1); });
