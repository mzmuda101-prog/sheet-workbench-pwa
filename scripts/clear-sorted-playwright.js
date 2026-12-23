// clear-sorted-playwright.js — „Wyczyść zawartość” w posortowanym / przefiltrowanym arkuszu.
//
// Zgłoszenie (2026-12-18, testy koła poleceń): arkusz posortowany po Statusie, zaznaczone komórki
// „Nie zaczęte”, Wyczyść → część komórek dalej pokazywała „Nie zaczęte”. Przyczyna: każdy render
// tabeli sortował wiersze od nowa, więc wyczyszczone (teraz puste) wiersze uciekały na koniec, a na
// ich miejsce wjeżdżały kolejne „Nie zaczęte”. Dane czyszczone były dobrze, tylko widok się przestawiał
// (a zaznaczenie obejmowało potem inne wiersze, więc drugie Delete czyściłoby nie to, co user wybrał).
// Excel sortuje raz: po edycji wiersze zostają na miejscach, aż user sam posortuje ponownie.
//
// Co musi być prawdą (próbka ?sample=300, kolumna C = Status), w trzech widokach:
// sortowanie, filtr „Pokaż tylko takie” i ukrycie wierszy „Ukryj takie”:
//   1. w danych zmieniają się DOKŁADNIE zaznaczone komórki (nic poza nimi),
//   2. te same komórki na ekranie są puste (wiersze nie zmieniły miejsc),
//   3. zaznaczenie obejmuje dalej te same wiersze,
//   4. Cofnij przywraca wszystkie wartości,
//   5. ponowne sortowanie (klik nagłówka) układa wiersze od nowa.
// Przy zapamiętanej kolejności (po pierwszej edycji) wiersze zostają na miejscach także po:
//   6. edycji z edytora komórki, Wypełnij w dół, Cofnij i Ponów, wklejeniu,
//   7. zmianie nazwy kolumny sortowania (odświeżenie, nie nowe sortowanie),
//   8. dopisaniu wiersza („Nowy wiersz” trafia na koniec) i jego cofnięciu,
//   9. zmianie arkusza i powrocie (od v1.16.14 każdy arkusz pamięta swój widok razem z kolejnością wierszy, jak Excel),
//  10. przewinięte okno nowego silnika (3000 wierszy): Delete w połowie listy czyści dokładnie zaznaczone,
//      a widok zostaje przy tych wierszach,
//  11. sortowanie i filtr w przewiniętym arkuszu to nowy układ: widok wraca na górę.
// ENGINE=webkit — Safari.

const pw = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const settled = require("./table-settled");
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));
// przerwa + „tabela narysowana”: na zajętym serwerze sama przerwa bywa za krótka
const rest = async (page, ms) => { await sleep(ms); await settled(page); };
const STATUS = 2;
const N = 6;

async function open(browser, rows = 300) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1440, height: 900 } });
  if (ENGINE === "chromium") await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL + "?sample=" + rows, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
  await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); document.querySelectorAll(".toast").forEach((t) => t.remove()); });
  await rest(page, 400);
  return { context, page, errors };
}

// Wartości całego arkusza bez formuł (ref → v; KPI nad nagłówkiem liczą Statusy, więc się zmieniają) i pierwsze wiersze tbody (klucz + tekst kolumny Status).
const sheetSnap = (page) => page.evaluate(() => {
  const s = workbook.Sheets[currentSheetName]; const o = {};
  for (const k in s) if (k[0] !== "!" && !s[k].f) { const v = s[k].v; o[k] = v === undefined ? null : v instanceof Date ? "D" + v.getTime() : v; } // daty jako liczba: nowy obiekt Date ≠ zmiana
  return o;
});
const domRows = (page, n) => page.evaluate(({ n, col }) => [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].slice(0, n)
  .map((tr) => ({ key: tr.dataset.rowKey, text: (tr.querySelector(`td[data-col-index="${col}"]`)?.textContent || "").trim() })), { n, col: STATUS });
const td = (key) => `#dataTable tbody tr[data-row-key="${key}"] td[data-col-index="${STATUS}"]`;
const selKeys = (page) => page.evaluate(() => { const r = getSelectionRectangle(); return r ? [...r.rowKeys] : []; });
const refOf = (key) => `C${Number(key.split(":")[1]) + 1}`;

// Zaznacz pierwsze N komórek Statusu (klik + Shift+klik) i wyczyść podaną drogą.
async function selectAndClear(page, via) {
  const before = await domRows(page, N);
  await page.click(td(before[0].key));
  await page.click(td(before[N - 1].key), { modifiers: ["Shift"] });
  if (via === "menu") {
    await page.click(td(before[1].key), { button: "right" });
    await page.waitForSelector('#cellMenu .cmi-clear', { timeout: 5000 }).catch(() => {});
    const clicked = await page.evaluate(() => {
      const b = document.querySelector('#cellMenu .cmi-clear');
      if (b) { /** @type {HTMLElement} */ (b).click(); return true; }
      return false;
    });
    if (!clicked) throw new Error("brak pozycji „Wyczyść zawartość” w menu komórki");
  } else {
    await page.keyboard.press("Delete");
  }
  await rest(page, 700); // przeliczenie formuł (KPI nad nagłówkiem liczy Statusy) i jego render
  return before;
}

async function scenario(page, name, via, failures) {
  const ok = (what, cond, got) => { if (!cond) failures.push(`${name}: ${what} — dostałem: ${JSON.stringify(got)}`); };
  const snap0 = await sheetSnap(page);
  const before = await selectAndClear(page, via);
  const want = before.filter((r) => r.text).map((r) => refOf(r.key));
  const snap1 = await sheetSnap(page);
  const changed = Object.keys(snap0).filter((k) => /^C\d+$/.test(k) && snap0[k] !== snap1[k]).sort();
  const otherChanged = Object.keys(snap0).filter((k) => !/^C\d+$/.test(k) && snap0[k] !== snap1[k]);
  ok("1. w danych zmienione dokładnie zaznaczone komórki", want.length >= 2 && JSON.stringify(changed) === JSON.stringify([...want].sort()) && !otherChanged.length, { want, changed, otherChanged: otherChanged.slice(0, 5) });
  const after = await domRows(page, N);
  ok("2. na ekranie te same wiersze i są puste", after.every((r, i) => r.key === before[i].key && r.text === ""), { before, after });
  const keys = await selKeys(page);
  ok("3. zaznaczenie obejmuje te same wiersze", JSON.stringify(keys) === JSON.stringify(before.map((r) => r.key)), { keys });
  await page.keyboard.press("ControlOrMeta+z");
  await rest(page, 500);
  const snap2 = await sheetSnap(page);
  const notBack = Object.keys(snap0).filter((k) => snap0[k] !== snap2[k]);
  ok("4. Cofnij przywraca wszystkie wartości", !notBack.length, notBack.slice(0, 8));
  const undone = await domRows(page, N);
  ok("4. po Cofnij te same wiersze z wartościami", undone.every((r, i) => r.key === before[i].key && r.text === before[i].text), undone);
}

// Klucze wszystkich wierszy widoku i wartości Statusu (cała lista, nie tylko okno w DOM).
const modelOrder = (page) => page.evaluate(() => currentDisplayModel.rows.map(getRowSelectionKey));
const statusOf = (page, keys) => page.evaluate(({ keys, col }) => keys.map((k) => { const r = currentDisplayModel.rows.find((x) => getRowSelectionKey(x) === k); return r ? String(r.values[col] ?? "") : null; }), { keys, col: STATUS });
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const selectRange = async (page, k1, k2, col = STATUS) => {
  await page.click(`#dataTable tbody tr[data-row-key="${k1}"] td[data-col-index="${col}"]`);
  await page.click(`#dataTable tbody tr[data-row-key="${k2}"] td[data-col-index="${col}"]`, { modifiers: ["Shift"] });
};

// 6–9: edycje przy zapamiętanej kolejności (próbka 300, sort po Statusie rosnąco).
async function heldEdits(browser, failures, allErrors) {
  const { context, page, errors } = await open(browser);
  const ok = (what, cond, got) => { if (!cond) failures.push(`pamięć kolejności: ${what} — dostałem: ${JSON.stringify(got)}`); };
  await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
  await rest(page, 600);
  const top = (await domRows(page, 10)).map((r) => r.key);

  // 6a. edytor komórki: górny wiersz dostaje „W trakcie” (w sortowaniu powinien zjechać niżej)
  const order0 = await modelOrder(page);
  await page.dblclick(td(top[0]));
  await page.waitForSelector(`${td(top[0])} input.cell-editor`, { timeout: 5000 });
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("W trakcie");
  await page.keyboard.press("Enter");
  await rest(page, 700);
  ok("6. edytor komórki: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 8));
  ok("6. edytor komórki: wartość wpisana", same(await statusOf(page, [top[0]]), ["W trakcie"]), await statusOf(page, [top[0]]));

  // 6b. Wypełnij w dół (Ctrl+D) na 6 górnych: wszystkie „W trakcie”, wiersze na miejscach
  await selectRange(page, top[0], top[5]);
  await page.keyboard.press("ControlOrMeta+d");
  await rest(page, 700);
  ok("6. Wypełnij w dół: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 8));
  ok("6. Wypełnij w dół: wartości", (await statusOf(page, top.slice(0, 6))).every((v) => v === "W trakcie"), await statusOf(page, top.slice(0, 6)));

  // 6c. Cofnij i Ponów
  await page.keyboard.press("ControlOrMeta+z");
  await rest(page, 600);
  ok("6. Cofnij: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 8));
  ok("6. Cofnij: wartości wróciły", same(await statusOf(page, top.slice(1, 6)), Array(5).fill("Nie zaczęte")), await statusOf(page, top.slice(0, 6)));
  await page.keyboard.press("ControlOrMeta+Shift+z");
  await rest(page, 600);
  ok("6. Ponów: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 8));
  ok("6. Ponów: wartości", (await statusOf(page, top.slice(0, 6))).every((v) => v === "W trakcie"), await statusOf(page, top.slice(0, 6)));

  // 6d. wklejenie: kopia górnej komórki („W trakcie”) na wiersze 7–9
  await page.click(td(top[0]));
  await page.keyboard.press("ControlOrMeta+c");
  await rest(page, 200);
  await selectRange(page, top[6], top[8]);
  await page.keyboard.press("ControlOrMeta+v");
  await rest(page, 900);
  ok("6. wklejenie: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 10));
  ok("6. wklejenie: wartości", (await statusOf(page, top.slice(6, 9))).every((v) => v === "W trakcie"), await statusOf(page, top.slice(6, 9)));

  // 7. zmiana nazwy kolumny sortowania: odświeżenie, nie nowe sortowanie
  await page.click(`#dataTable thead tr.header-row th[data-col-index="${STATUS}"]`, { button: "right" });
  await page.waitForSelector("#cellMenu .cmi-hdr-rename", { timeout: 5000 });
  await page.click("#cellMenu .cmi-hdr-rename");
  await rest(page, 200);
  await page.keyboard.type("Stan");
  await page.keyboard.press("Enter");
  await rest(page, 700);
  const ren = await page.evaluate(() => ({ h: currentHeaders[2], sort: multiSortState.map((r) => r.col) }));
  ok("7. nazwa kolumny zmieniona, sort idzie za nią", ren.h === "Stan" && same(ren.sort, ["Stan"]), ren);
  ok("7. zmiana nazwy kolumny: wiersze na miejscach", same(await modelOrder(page), order0), (await modelOrder(page)).slice(0, 8));

  // 8. „Nowy wiersz”: zapamiętane wiersze na miejscach, nowy na końcu; Cofnij wpisu też nie przestawia
  await page.click("#addRowBtn");
  await rest(page, 400);
  await page.keyboard.type("999");
  await page.keyboard.press("Enter");
  await rest(page, 800);
  const grown = await modelOrder(page);
  // Enter w nowym wierszu dokłada kolejny pusty szkic (row-grow.js) — oba są nowe i leżą na końcu
  const added = grown.slice(order0.length);
  ok("8. nowy wiersz: dawne wiersze na miejscach, nowe na końcu", same(grown.slice(0, order0.length), order0) && added.length >= 1 && added.every((k) => !order0.includes(k)), { len: grown.length, tail: grown.slice(-3) });
  await page.keyboard.press("Escape");
  await page.keyboard.press("ControlOrMeta+z");
  await rest(page, 800);
  const undone = await modelOrder(page);
  ok("8. Cofnij nowego wiersza: dawne wiersze na miejscach", same(undone.slice(0, order0.length), order0), { len: undone.length, head: undone.slice(0, 6) });

  // 9. zmiana arkusza i powrót: ta sama kolejność co przed wyjściem
  const left = await modelOrder(page);
  const tabs = page.locator("#sheetTabs [role=tab], #sheetTabs button");
  await tabs.filter({ hasText: "Podsumowanie" }).first().click();
  await rest(page, 800);
  await tabs.filter({ hasText: "Obieg zadań" }).first().click();
  await rest(page, 1200);
  const back = await page.evaluate(() => ({ sort: multiSortState.map((r) => r.col), sheet: currentSheetName }));
  ok("9. zmiana arkusza i powrót: sortowanie i kolejność wierszy bez zmian", back.sheet === "Obieg zadań" && same(back.sort, ["Stan"]) && same(await modelOrder(page), left), back);

  allErrors.push(...errors);
  await context.close();
}

// 10. przewinięte okno nowego silnika (wirtualne przewijanie, 3000 wierszy)
async function scrolledWindow(browser, failures, allErrors) {
  const { context, page, errors } = await open(browser, 3000);
  const ok = (what, cond, got) => { if (!cond) failures.push(`przewinięte okno: ${what} — dostałem: ${JSON.stringify(got)}`); };
  await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
  await rest(page, 600);
  const info = await page.evaluate(() => ({ n: currentDisplayModel.rows.length, virt: typeof swbVirt !== "undefined" && swbVirt.isActive() }));
  ok("arkusz ma ponad 1000 wierszy i działa nowy silnik", info.n > 1000 && info.virt, info);
  // przewiń do połowy listy (granica „Nie zaczęte” / „W trakcie” leży wcześniej — tu same „W trakcie”/„Zamknięte”)
  await page.evaluate(() => { tableWrapEl.scrollTop = tableWrapEl.scrollHeight / 2; });
  await rest(page, 700);
  const order0 = await modelOrder(page);
  const vis = await page.evaluate((col) => {
    const wrap = tableWrapEl.getBoundingClientRect();
    return [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].filter((tr) => { const r = tr.getBoundingClientRect(); return r.top > wrap.top + 120 && r.bottom < wrap.bottom - 60; })
      .map((tr) => ({ key: tr.dataset.rowKey, text: (tr.querySelector(`td[data-col-index="${col}"]`)?.textContent || "").trim() }));
  }, STATUS);
  const pick = vis.slice(2, 2 + N);
  const pos0 = pick.map((r) => order0.indexOf(r.key));
  ok("okno w połowie listy", pick.length === N && pos0[0] > 1000 && pick.every((r) => r.text), { pos0, pick });
  const snap0 = await sheetSnap(page);
  await selectRange(page, pick[0].key, pick[N - 1].key);
  const y0 = await page.evaluate((k) => Math.round(document.querySelector(`#dataTable tbody tr[data-row-key="${k}"]`).getBoundingClientRect().top), pick[0].key);
  await page.keyboard.press("Delete");
  await rest(page, 800);
  const snap1 = await sheetSnap(page);
  const changed = Object.keys(snap0).filter((k) => snap0[k] !== snap1[k]).sort();
  const want = pick.map((r) => refOf(r.key)).sort();
  ok("w danych zmienione dokładnie zaznaczone komórki", same(changed, want), { want, changed });
  ok("wiersze na miejscach", same(await modelOrder(page), order0), null);
  const after = await page.evaluate(({ keys, col }) => keys.map((k) => (document.querySelector(`#dataTable tbody tr[data-row-key="${k}"] td[data-col-index="${col}"]`)?.textContent ?? "brak").trim()), { keys: pick.map((r) => r.key), col: STATUS });
  ok("na ekranie te komórki są puste", after.every((t) => t === ""), after);
  const y1 = await page.evaluate((k) => Math.round(document.querySelector(`#dataTable tbody tr[data-row-key="${k}"]`)?.getBoundingClientRect().top ?? -1), pick[0].key);
  // do pół wiersza: silnik po edycji mierzy wysokości od nowa (różnice kilku px), dawniej widok skakał na górę listy
  ok("widok nie przeskoczył (zaznaczony wiersz w tym samym miejscu ekranu)", Math.abs(y1 - y0) <= 12, { y0, y1 });
  await page.keyboard.press("ControlOrMeta+z");
  await rest(page, 600);
  const snap2 = await sheetSnap(page);
  ok("Cofnij przywraca wszystko", Object.keys(snap0).every((k) => snap0[k] === snap2[k]), null);

  // 11. sortowanie i filtr to nowy układ: widok wraca na górę listy (jak przed pamięcią kolejności)
  const atTop = () => page.evaluate(() => {
    const first = document.querySelector("#dataTable tbody tr[data-row-key]");
    return { top: Math.round(tableWrapEl.scrollTop), first: first && first.dataset.rowKey, want: getRowSelectionKey(currentDisplayModel.rows[0]) };
  });
  const scrollMid = async () => { await page.evaluate(() => { tableWrapEl.scrollTop = tableWrapEl.scrollHeight / 2; }); await rest(page, 700); };
  // Z aktywną komórką, bo tak wygląda zwykłe użycie: do v1.16.18 widok zostawał wtedy w środku albo na końcu listy.
  await scrollMid();
  await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
  await rest(page, 900);
  const sortTop = await atTop();
  ok("11. sortowanie w przewiniętym arkuszu wraca na górę", sortTop.top < 50 && sortTop.first === sortTop.want, sortTop);
  await scrollMid();
  const midKey = await page.evaluate((col) => { const w = tableWrapEl.getBoundingClientRect(); const tr = [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].find((t) => { const r = t.getBoundingClientRect(); return r.top > w.top + 150 && t.querySelector(`td[data-col-index="${col}"]`)?.textContent.trim(); }); return tr && tr.dataset.rowKey; }, STATUS);
  await page.click(td(midKey), { button: "right" });
  await page.waitForSelector("#cellMenu .cmi-hide", { timeout: 5000 });
  await page.click("#cellMenu .cmi-hide");
  await rest(page, 900);
  const filterTop = await atTop();
  ok("11. filtr (Ukryj takie) w przewiniętym arkuszu wraca na górę", filterTop.top < 50 && filterTop.first === filterTop.want, filterTop);
  await scrollMid();
  await page.evaluate(() => { quickSearchEl.value = "Nowak"; commitQuickSearch(); });
  await rest(page, 900);
  const searchTop = await atTop();
  ok("11. szukanie w przewiniętym arkuszu wraca na górę", searchTop.top < 50 && searchTop.first === searchTop.want, searchTop);
  allErrors.push(...errors);
  await context.close();
}

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const failures = [];
  const allErrors = [];

  // ── sortowanie po Statusie (klik nagłówka): „Nie zaczęte” na górze ──
  {
    const { context, page, errors } = await open(browser);
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await rest(page, 600);
    const top = await domRows(page, N);
    if (!top.every((r) => r.text === "Nie zaczęte")) failures.push("sort: na górze nie ma samych „Nie zaczęte” — " + JSON.stringify(top));
    await scenario(page, "sort + menu komórki", "menu", failures);
    await scenario(page, "sort + Delete", "delete", failures);
    // 5. po wyczyszczeniu ponowne sortowanie (klik = odwrotny kierunek, drugi klik = rosnąco) układa od nowa
    await selectAndClear(page, "delete");
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await rest(page, 400);
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await rest(page, 600);
    const resorted = await page.evaluate((col) => currentDisplayModel.rows.slice(0, 40).map((r) => String(r.values[col] ?? "")), STATUS);
    const firstEmpty = resorted.indexOf("");
    ok5(failures, firstEmpty === -1 || resorted.slice(firstEmpty).every((v) => v === ""), resorted);
    allErrors.push(...errors);
    await context.close();
  }

  // ── filtr „Pokaż tylko takie” (Nie zaczęte) i „Ukryj takie” (Zamknięte) + sort po Zadaniu malejąco ──
  for (const [label, hide, value] of [["filtr Pokaż tylko takie", false, "Nie zaczęte"], ["Ukryj takie", true, "Zamknięte"]]) {
    const { context, page, errors } = await open(browser);
    const key = await page.evaluate(({ col, value }) => getRowSelectionKey(currentDisplayModel.rows.find((r) => r.values[col] === value)), { col: STATUS, value });
    await page.click(td(key), { button: "right" });
    await page.waitForSelector(`#cellMenu .cmi-${hide ? "hide" : "show"}`, { timeout: 5000 });
    await page.click(`#cellMenu .cmi-${hide ? "hide" : "show"}`);
    await rest(page, 600);
    await page.click('#dataTable thead th[data-sort-header][data-col-index="1"]');
    await page.click('#dataTable thead th[data-sort-header][data-col-index="1"]');
    await rest(page, 600);
    await scenario(page, label, "menu", failures);
    allErrors.push(...errors);
    await context.close();
  }

  await heldEdits(browser, failures, allErrors);
  await scrolledWindow(browser, failures, allErrors);

  await browser.close();
  if (allErrors.length) failures.push("błędy strony: " + allErrors.join(" | "));
  if (failures.length) {
    console.error(`clear-sorted (${ENGINE}): BŁĘDY\n  - ` + failures.join("\n  - "));
    process.exit(1);
  }
  console.log(`clear-sorted (${ENGINE}): OK — Wyczyść po sortowaniu, filtrze, ukryciu i w przewiniętym oknie czyści dokładnie zaznaczone komórki; po edycjach, wklejeniu, wypełnianiu, Cofnij/Ponów, zmianie nazwy kolumny i nowym wierszu wiersze zostają na miejscach`);
}

function ok5(failures, cond, got) {
  if (!cond) failures.push("5. ponowne sortowanie po wyczyszczeniu: puste nie są na końcu — " + JSON.stringify(got));
}

run().catch((e) => { console.error(e); process.exit(1); });
