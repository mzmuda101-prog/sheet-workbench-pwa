// row-density-playwright.js — gęstość wierszy naprawdę zmienia ich wysokość, także w pliku z własnymi wysokościami, i nie rusza pliku.
//   node scripts/row-density-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     SHOTS=katalog (zrzuty każdej opcji)
// Błąd (nagranie z 2026-12): wysokość z pliku wygrywała z gęstością, więc Wygodna, Standardowa i Kompaktowa dawały to samo.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const SHOTS = process.env.SHOTS || "";
const LABEL = `gęstość wierszy (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const TALL = 48; // wiersze 6, 20 i 300: trzy linie zawiniętego tekstu
const fails = [];
const ok = (name, good, got) => {
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// Wys: 600 wierszy z wysokością w pliku (nowy silnik); Bez: 600 bez wysokości; Male: 60 wierszy z wysokością i scaleniem (stary silnik)
async function fixture() {
  const wb = XLSX.utils.book_new();
  const add = (name, n, pt, tall = []) => {
    const ws = XLSX.utils.aoa_to_sheet([["Uwagi", "Nr", "Opis"], ...Array.from({ length: n }, (_, i) => [tall.includes(i + 2) ? "Żyrafagj Śliwkagj Ćwiklagj" : "x", i + 1, `Pozycja ${i + 1}`])]);
    if (pt) ws["!rows"] = Array.from({ length: n + 1 }, (_, i) => ({ hpt: tall.includes(i + 1) ? TALL : pt }));
    ws["!cols"] = [{ wch: 9 }, { wch: 6 }, { wch: 18 }];
    if (name === "Male") { ws["!merges"] = [XLSX.utils.decode_range("C10:C12")]; delete ws.C11; delete ws.C12; }
    XLSX.utils.book_append_sheet(wb, ws, name);
  };
  add("Wys", 600, 20, [6, 20, 300]);
  add("Bez", 600, 0);
  add("Male", 60, 20, [6]);
  add("Ukryty", 40, 0);
  wb.Sheets.Ukryty["!rows"] = Object.assign([], { 20: { hidden: true } });
  // biblioteka nie zapisuje „Zawijaj tekst”: styl 1 z zawijaniem dopisany wprost
  const zip = await JSZip.loadAsync(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  const styles = await zip.file("xl/styles.xml").async("string");
  zip.file("xl/styles.xml", styles.replace(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/, '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>'));
  for (const [file, rows] of [["sheet1", [6, 20, 300]], ["sheet3", [6]]]) {
    let xml = await zip.file(`xl/worksheets/${file}.xml`).async("string");
    for (const r of rows) xml = xml.replace(new RegExp(`<c r="A${r}"(?: s="\\d+")?`), `<c r="A${r}" s="1"`);
    zip.file(`xl/worksheets/${file}.xml`, xml);
  }
  return zip.generateAsync({ type: "nodebuffer" });
}
async function heightsInFile(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const out = {};
  for (const f of ["sheet1", "sheet2", "sheet3"]) {
    const xml = await zip.file(`xl/worksheets/${f}.xml`).async("string");
    out[f] = [...xml.matchAll(/<row\b[^>]*>/g)].filter((m) => /\sht="/.test(m[0])).map((m) => `${m[0].match(/\sr="(\d+)"/)[1]}:${Number(m[0].match(/\sht="([^"]+)"/)[1])}`);
  }
  return out;
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) });
  const page = await ctx.newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const file = await fixture();
  const load = async (name) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: file });
    await page.waitForFunction(() => workbook !== window.__before && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
  };
  const sheet = async (name) => {
    await page.evaluate((n) => { sheetSelect.value = n; loadBtn.click(); }, name);
    await page.waitForFunction((n) => currentSheetName === n && tableWrapEl.dataset.renderedSheet === n && document.querySelector("#dataTable tbody tr[data-row-key]"), name);
    await settled(page);
  };
  const density = async (d) => { await page.evaluate((v) => frameCompact.setDensity(v), d); await settled(page); };
  const shot = async (name) => {
    if (!SHOTS) return;
    await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
    await page.screenshot({ path: `${SHOTS}/${ENGINE}${MOBILE ? "-390" : ""}-${name}.png` });
  };
  const h = (row) => page.evaluate((r) => document.querySelector(`#dataTable tbody tr[data-row-index="${r - 1}"]`)?.getBoundingClientRect().height ?? 0, row);
  // trzy linie zawiniętego tekstu a miejsce w wierszu, w px (odstęp linii „normal” liczony z narysowanych linii)
  const lines = () => page.evaluate(() => {
    const b = document.querySelector('#dataTable tbody tr[data-row-index="5"] .wrap-clip');
    const range = document.createRange(); range.selectNodeContents(b);
    const tops = [...new Set([...range.getClientRects()].map((r) => Math.round(r.top)))];
    return { count: tops.length, need: 3 * ((tops[tops.length - 1] - tops[0]) / (tops.length - 1)), room: b.parentElement.clientHeight };
  });
  const NAMES = { "": "Wygodna", standard: "Standardowa", compact: "Kompaktowa" };
  const near = (a, b, tol) => Math.abs(a - b) <= tol;
  await load("gestosc.xlsx");

  // 1. trzy różne wysokości, w proporcji do pliku
  for (const name of ["Wys", "Bez", "Male"]) {
    await sheet(name);
    const got = {};
    for (const d of ["standard", "", "compact"]) {
      await density(d);
      got[NAMES[d]] = { row: await h(3), tall: await h(6), lines: name === "Bez" ? null : await lines() };
      await shot(`${name}-${NAMES[d]}`);
    }
    const { Wygodna: w, Standardowa: s, Kompaktowa: k } = got;
    ok(`${name}: Wygodna ok. 40% wyższa, Kompaktowa ok. 20% niższa od Standardowej`, near(w.row / s.row, 1.38, 0.06) && near(k.row / s.row, 0.82, 0.04), got);
    if (name === "Bez") continue;
    ok(`${name}: Standardowa = wysokości z pliku`, s.row === 20 && s.tall === TALL, got);
    ok(`${name}: wysoki wiersz zostaje proporcjonalnie wyższy`, near(w.tall / s.tall, 1.4, 0.03) && near(k.tall / s.tall, 0.82, 0.03), got);
    ok(`${name}: trzy linie zawiniętego tekstu mieszczą się w każdej gęstości`, [w, s, k].every((x) => x.lines.count >= 2 && x.lines.need <= x.lines.room + 1), got);
  }
  await sheet("Wys");
  for (const zoom of ["0.75", "1.1"]) {
    await page.evaluate((z) => { zoomLevelEl.value = z; zoomLevelEl.dispatchEvent(new Event("change", { bubbles: true })); }, zoom);
    const r = [];
    for (const d of ["compact", "standard", ""]) { await density(d); r.push(await h(3)); }
    ok(`powiększenie ${zoom}: gęstości dalej się różnią`, r[1] / r[0] > 1.12 && r[2] / r[1] > 1.3, r);
  }

  // 2. menu: 110% widać, wybrana ma ptaszek, fokus klawiatury zostaje
  await page.evaluate(() => { if (typeof swbRibbon !== "undefined" && swbRibbon?.isOn()) swbRibbon.select("view"); });
  await page.evaluate(() => document.getElementById("zoomNowBtn").click());
  const menu = () => page.evaluate(() => {
    const opts = [...document.querySelectorAll("#zoomMenu .density-opt")];
    return { zoom: document.querySelector("#zoomMenu .zoom-cap-now")?.textContent, checks: opts.map((o) => !!o.querySelector(".density-check")), aria: opts.map((o) => o.getAttribute("aria-checked")), auto: opts[0].querySelector("small")?.textContent, focus: opts.indexOf(document.activeElement) };
  });
  let m = await menu();
  ok("menu: aktualne 110%, choć nie ma takiego przycisku", m.zoom === "110%", m);
  await page.evaluate(() => { const o = document.querySelectorAll("#zoomMenu .density-opt")[3]; o.focus(); o.click(); });
  await settled(page);
  m = await menu();
  ok("menu: ptaszek tylko przy wybranej, fokus zostaje na niej", JSON.stringify(m.checks) === "[false,false,false,true]" && m.aria[3] === "true" && m.focus === 3, m);
  await shot("menu");
  await page.keyboard.press("Escape");
  await page.evaluate(() => { zoomLevelEl.value = "1"; zoomLevelEl.dispatchEvent(new Event("change", { bubbles: true })); });

  // 3. po zmianie człowiek zostaje przy tym samym wierszu
  const firstRow = () => page.evaluate(() => {
    const top = Math.max(...[...theadEl.querySelectorAll("tr.guide-row > th:first-child, tr.header-row > th:first-child")].map((x) => x.getBoundingClientRect().bottom));
    const tr = [...tbodyEl.querySelectorAll("tr[data-row-key]")].find((x) => x.getBoundingClientRect().bottom > top + 1);
    return { row: Number(tr.dataset.rowIndex) + 1, off: Math.round(tr.getBoundingClientRect().top - top) };
  });
  const activeOff = () => page.evaluate(() => { const tr = document.querySelector(`#dataTable tr[data-row-key="${focusedCellState.rowKey}"]`); return tr ? Math.round(tr.getBoundingClientRect().top - tableWrapEl.getBoundingClientRect().top) : null; });
  for (const [name, y] of [["Wys", 6000], ["Bez", 6000], ["Male", 250]]) {
    await sheet(name);
    await density("standard");
    await page.evaluate((v) => { setFocusedCell(null); setSelectedCell(null); tableWrapEl.scrollTop = v; }, y);
    await settled(page);
    const start = await firstRow();
    const seen = [];
    for (const d of ["", "compact", "standard"]) { await density(d); await page.waitForFunction(() => !swbVirt.isScrolling()); await settled(page); seen.push(await firstRow()); }
    ok(`${name}: pierwszy widoczny wiersz zostaje`, start.row > 10 && seen.every((x) => x.row === start.row && near(x.off, start.off, 8)), { start, seen });
    await page.evaluate((r) => { const row = currentDisplayModel.rows.find((x) => x.rowIndex0 === r); setFocusedCell(getRowSelectionKey(row), 1); setSelectedCell(getRowSelectionKey(row), 1); }, start.row + 4);
    const a0 = await activeOff();
    const as = [];
    for (const d of ["", "compact", "standard"]) { await density(d); as.push(await activeOff()); }
    if (name === "Wys") { // na samej górze tabeli też (przy rosnących wierszach jest z czego przewinąć)
      await density("compact");
      await page.evaluate(() => { tableWrapEl.scrollTop = 0; const k = getRowSelectionKey(currentDisplayModel.rows[7]); setFocusedCell(k, 1); setSelectedCell(k, 1); });
      await settled(page);
      const t0 = await activeOff();
      const ts = [];
      for (const d of ["standard", ""]) { await density(d); ts.push(await activeOff()); }
      ok("góra tabeli: zaznaczony wiersz nie ucieka", ts.every((x) => x !== null && near(x, t0, 8)), { t0, ts });
      await density("standard");
    }
    ok(`${name}: aktywny wiersz stoi w miejscu`, a0 !== null && as.every((x) => x !== null && near(x, a0, 8)), { a0, as });
  }

  // 4. plik nie wie o gęstości; przeciągnięty wiersz zapisuje się w mierze pliku
  const save = async () => heightsInFile(Buffer.from(await page.evaluate(async () => Array.from(await buildOutputBytes("xlsx")))));
  const before = await heightsInFile(file);
  await sheet("Wys");
  await page.evaluate(() => { sheetEditUi.setMode("edit"); tableWrapEl.scrollTop = 0; });
  await density("");
  await page.locator('#dataTable tbody tr[data-row-index="1"] td[data-col-index="0"]').dblclick();
  await page.locator("input.cell-editor").fill("nowy");
  await page.keyboard.press("Enter");
  await settled(page);
  let saved = await save();
  ok("zapis w Wygodnej po edycji komórki: wysokości wierszy jak w pliku", before.sheet1.length === 601 && JSON.stringify(saved) === JSON.stringify(before), { sheet1: saved.sheet1.slice(0, 7), sheet2: saved.sheet2.length });
  const dragMoves = async (row, moves) => {
    await page.evaluate(({ row, moves }) => {
      const g = document.querySelector(`#dataTable tbody tr[data-row-index="${row - 1}"] .row-resizer`);
      const r = g.getBoundingClientRect();
      const ev = (type, y) => g.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 1, clientX: r.left + 5, clientY: y }));
      ev("pointerdown", r.top); moves.forEach((dy) => ev("pointermove", r.top + dy)); ev("pointerup", r.top + (moves.at(-1) || 0));
    }, { row, moves });
    await settled(page);
  };
  const drag = (row, dy) => dragMoves(row, [dy]);
  const h0 = await h(4);
  await drag(4, 28);
  ok("przeciągnięcie w Wygodnej: wiersz ma na ekranie tyle, ile przeciągnięto", near(await h(4), h0 + 28, 1), { h0, now: await h(4) });
  saved = await save();
  const want = before.sheet1.map((x) => (x.startsWith("4:") ? "4:40" : x));
  ok("przeciągnięcie w Wygodnej: do pliku idzie 40 pt, reszta bez zmian", JSON.stringify(saved.sheet1) === JSON.stringify(want), saved.sheet1.slice(0, 6));
  await density("standard");
  ok("przeciągnięty wiersz też zmienia się z gęstością", near(await h(4), 40, 1), await h(4));
  await page.evaluate(() => undoLast());
  await settled(page);
  ok("Cofnij: wysokość z pliku", (await h(4)) === 20 && JSON.stringify((await save()).sheet1) === JSON.stringify(before.sheet1), await h(4));

  // 4b. najmniejszy ruch, najniższy wiersz i kliknięcie bez ruchu: ekran i plik mówią to samo
  const zoomTo = async (z) => { await page.evaluate((v) => { zoomLevelEl.value = v; zoomLevelEl.dispatchEvent(new Event("change", { bubbles: true })); }, z); await settled(page); };
  const dirty = () => page.evaluate(() => hasUnsavedChanges);
  const clean = () => page.evaluate(() => setDirtyState(false));
  const again = async (name) => { await sheet("Male"); await sheet(name); };
  await density("");
  await zoomTo("1.5");
  await clean();
  const px0 = await h(8);
  await drag(8, 1);
  const px1 = await h(8);
  await again("Wys");
  ok("Wygodna 150%, ruch o 1 px: trafia do pliku i zostaje po powrocie", px1 === px0 + 1 && (await dirty()) && near(await h(8), px1, 0.5), { px0, px1, back: await h(8), dirty: await dirty() });
  await zoomTo("1"); // zostaje Wygodna: w Standardowej niżej niż 19 px i tak nie pozwala tekst
  await drag(9, -40);
  const low = await h(9);
  await again("Wys");
  ok("wiersz ściągnięty do najniższego: po powrocie ta sama wysokość, w pliku też", near(low, await h(9), 0.5) && (await save()).sheet1.includes("9:18"), { low, back: await h(9) });
  await density("standard");
  const spurious = [];
  await drag(10, 21);
  for (const [d, z] of [["compact", "0.75"], ["compact", "0.9"], ["standard", "0.75"], ["", "0.9"]]) {
    await density(d); await zoomTo(z);
    for (const moves of [[], [0], [6, 0]]) {
      await clean();
      const was = await h(10);
      await dragMoves(10, moves);
      if ((await dirty()) || (await h(10)) !== was) spurious.push([d, z, moves, was, await h(10)]);
    }
  }
  await density("standard"); await zoomTo("1");
  for (const px of [30, 34, 47]) { // zaokrąglenia zależą od wysokości
    await page.evaluate((v) => { manualRowHeights[10] = v; renderActiveTable(); }, px);
    await density("compact"); await zoomTo("0.75"); await clean(); await dragMoves(11, []);
    if (await dirty()) spurious.push(["compact 0.75", px]);
    await density("standard"); await zoomTo("1");
  }
  ok("kliknięcie uchwytu bez ruchu: plik nietknięty", !spurious.length, spurious);

  // 5. Automatyczna: mysz = Standardowa, dotyk = Wygodna, arkusz z własnymi wysokościami = jak w pliku; menu mówi, co wybrała
  await density("auto");
  const auto = async () => page.evaluate(() => { document.getElementById("zoomNowBtn").click(); const x = document.querySelector("#zoomMenu .density-opt small").textContent; document.getElementById("zoomNowBtn").click(); return x; });
  const touchOnly = await page.evaluate(() => !matchMedia("(any-pointer: fine)").matches);
  ok("Automatyczna, plik z wysokościami: teraz Standardowa", (await auto()) === "teraz Standardowa" && (await h(3)) === 20, await auto());
  await sheet("Bez");
  const plain = [await auto(), await h(3)];
  ok(`Automatyczna, bez wysokości (${touchOnly ? "dotyk" : "mysz"})`, touchOnly ? plain[0] === "teraz Wygodna" && plain[1] > 29 : plain[0] === "teraz Standardowa" && near(plain[1], 24, 1), plain);
  await page.evaluate(() => sheetEditUi.setMode("edit"));
  await drag(3, 30);
  await sheet("Ukryty");
  ok("Automatyczna, w pliku tylko ukryty wiersz: jak bez wysokości", near(await h(3), plain[1], 1), await h(3));
  await sheet("Bez");
  ok("Automatyczna: przeciągnięty jeden wiersz nie zagęszcza arkusza po powrocie", near(await h(5), plain[1], 1), { now: await h(5), plain });
  await page.evaluate(() => { setFocusedCell(getRowSelectionKey(currentDisplayModel.rows[8]), 1, { scroll: true }); return swbRowOpsUi.run("ins", "row", "before"); });
  await page.waitForFunction(() => !swbSheetOpsUi.isBusy());
  await settled(page);
  ok("także po wstawieniu wiersza (plik wczytany od nowa)", near(await h(5), plain[1], 1), { now: await h(5), plain });
  if (MOBILE) ok("telefon testowy ma sam dotyk", touchOnly, touchOnly);

  // 6. filtr, puste wiersze pod danymi, inny plik
  await density("");
  await sheet("Male");
  const ghost = await page.evaluate(() => document.querySelector("#dataTable tbody.ghost-body tr")?.getBoundingClientRect().height);
  ok("puste wiersze pod danymi mają wysokość z gęstości", near(ghost, 28, 1), ghost);
  await page.evaluate(() => { searchQueryEl.value = "Pozycja 4"; filtersCommitted = true; applyFilters(); setPrimarySort(currentHeaders[1], "desc"); sortRows(); renderActiveTable(); });
  await settled(page);
  const filtered = await page.evaluate(() => [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].map((x) => [Number(x.dataset.rowIndex) + 1, x.getBoundingClientRect().height]));
  ok("filtr i sortowanie: wysokości dalej z gęstości", filtered.length > 3 && filtered.every(([, v]) => v === 28), filtered);
  await load("drugi.xlsx");
  ok("inny plik: wybrana gęstość zostaje", (await h(3)) === 28, await h(3));

  ok("bez błędów strony", errors.length === 0, errors);
  await browser.close();
  console.log(fails.length ? `❌ ${LABEL}: ${fails.length} nie przeszło` : `✅ ${LABEL}: wszystko przeszło`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e); process.exit(1); });
