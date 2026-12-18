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
// ENGINE=webkit — Safari.

const pw = require("playwright");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));
const STATUS = 2;
const N = 6;

async function open(browser) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1440, height: 900 } });
  await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
  await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); document.querySelectorAll(".toast").forEach((t) => t.remove()); });
  await sleep(400);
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
  await sleep(700); // przeliczenie formuł (KPI nad nagłówkiem liczy Statusy) i jego render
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
  await sleep(500);
  const snap2 = await sheetSnap(page);
  const notBack = Object.keys(snap0).filter((k) => snap0[k] !== snap2[k]);
  ok("4. Cofnij przywraca wszystkie wartości", !notBack.length, notBack.slice(0, 8));
  const undone = await domRows(page, N);
  ok("4. po Cofnij te same wiersze z wartościami", undone.every((r, i) => r.key === before[i].key && r.text === before[i].text), undone);
}

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const failures = [];
  const allErrors = [];

  // ── sortowanie po Statusie (klik nagłówka): „Nie zaczęte” na górze ──
  {
    const { context, page, errors } = await open(browser);
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await sleep(600);
    const top = await domRows(page, N);
    if (!top.every((r) => r.text === "Nie zaczęte")) failures.push("sort: na górze nie ma samych „Nie zaczęte” — " + JSON.stringify(top));
    await scenario(page, "sort + menu komórki", "menu", failures);
    await scenario(page, "sort + Delete", "delete", failures);
    // 5. po wyczyszczeniu ponowne sortowanie (klik = odwrotny kierunek, drugi klik = rosnąco) układa od nowa
    await selectAndClear(page, "delete");
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await sleep(400);
    await page.click(`#dataTable thead th[data-sort-header][data-col-index="${STATUS}"]`);
    await sleep(600);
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
    await sleep(600);
    await page.click('#dataTable thead th[data-sort-header][data-col-index="1"]');
    await page.click('#dataTable thead th[data-sort-header][data-col-index="1"]');
    await sleep(600);
    await scenario(page, label, "menu", failures);
    allErrors.push(...errors);
    await context.close();
  }

  await browser.close();
  if (allErrors.length) failures.push("błędy strony: " + allErrors.join(" | "));
  if (failures.length) {
    console.error(`❌ clear-sorted (${ENGINE}):\n  - ` + failures.join("\n  - "));
    process.exit(1);
  }
  console.log(`✅ clear-sorted (${ENGINE}): Wyczyść po sortowaniu, filtrze i ukryciu czyści dokładnie zaznaczone komórki, wiersze zostają na miejscach, Cofnij przywraca`);
}

function ok5(failures, cond, got) {
  if (!cond) failures.push("5. ponowne sortowanie po wyczyszczeniu: puste nie są na końcu — " + JSON.stringify(got));
}

run().catch((e) => { console.error(e); process.exit(1); });
