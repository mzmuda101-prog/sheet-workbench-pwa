// filter-bar-playwright.js — pasek „co teraz filtruje" + menu komórki („Pokaż tylko takie").
//
// Co musi być prawdą (liczby porównujemy z NIEZALEŻNYM przeliczeniem w teście):
//   1. bez filtrów pasek jest ukryty,
//   2. prawy klik na komórce → menu z nazwą kolumny i wartością,
//   3. „Pokaż tylko takie" = wiersze, w których CAŁA komórka tej kolumny równa się wartości,
//      a zapytanie w szybkim szukaniu to czytelne „Kolumna:="wartość"",
//   4. „Ukryj takie" w innej kolumnie DOKLEJA się przez && (zawężanie jak w Accessie),
//   5. pasek pokazuje „Widać X z Y" i pigułkę; × zdejmuje filtr, „Wyczyść" zdejmuje wszystko,
//   6. pusta komórka → „Pokaż tylko puste",
//   7. Shift+F10 otwiera menu z klawiatury (fokus na 1. pozycji, ↓ = 2.), Esc zamyka i oddaje fokus,
//   8. przytrzymanie palcem otwiera menu i NIE otwiera edytora komórki (klik połknięty),
//   9. w konsoli brak błędów.
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE === "webkit" ? webkit : chromium;

// Plik zawsze ten sam. Dawniej test brał losowy arkusz (gen-stress-test.js) i o wyniku decydowało, jaka osoba wypadła
// w pierwszym wierszu. Teraz trudne wartości są tu na stałe i KAŻDA przechodzi przez „Pokaż tylko takie”.
const PEOPLE = ["Jan Kowalski", "jan kowalski", "Jan  Kowalski", "Anna Nowak-Wiśniewska", "Żaneta Źródłowska", "A",
  "Osoba z bardzo długą nazwą która przekracza normalną szerokość kolumny w tabeli excela", "Anna Nowak", null];
const PROJECTS = ["Alpha", "Beta", "Gamma", "Alpha"], STATUSES = ["Aktywny", "Zakończony", "aktywny", "Wstrzymany", "AKTYWNY"];
const ROWS = Array.from({ length: 180 }, (_, i) => [PEOPLE[i % 9], PROJECTS[i % 4], STATUSES[i % 5], ["Styczeń", "Luty", "Marzec"][i % 3], 2022 + (i % 4), i * 10]);
const book = () => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Osoba", "Projekt", "Status", "Miesiąc", "Rok", "Kwota"], ...ROWS]), "Dane");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
};

async function run() {
  const browser = await ENGINE.launch({ headless: true });
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport: { width: 1280, height: 900 },
    hasTouch: true, // potrzebne do symulacji przytrzymania; mysz dalej działa
  });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => { try { ensureXlsxLibs && ensureXlsxLibs(false); } catch {} });
  await page.setInputFiles("#fileInput", { name: "filtry.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: book() });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 15000 });
  await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });
  await page.waitForFunction(() => !document.getAnimations().some((a) => a.playState === "running" && Number.isFinite(a.effect.getComputedTiming().endTime)));
  await settled(page);

  const failures = [];
  const report = {};
  const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

  // czekamy na stan, nie na zegar; gdy nie nadejdzie, sprawdzenie zaraz potem pokaże, co jest zamiast niego
  const until = (f, arg) => page.waitForFunction(f, arg, { timeout: 5000 }).catch(() => {});
  const menuOpen = () => until(() => !document.getElementById("cellMenu").classList.contains("hidden"));
  const filtered = async () => { await until(() => !document.getElementById("activeFilters").classList.contains("hidden")); await settled(page); };
  const unfiltered = async () => { await until(() => document.getElementById("activeFilters").classList.contains("hidden")); await settled(page); };
  const stripHidden = () => page.evaluate(() => document.getElementById("activeFilters").classList.contains("hidden"));
  ok("1. bez filtrów pasek ukryty", await stripHidden(), "widoczny");

  // Niezależne liczenie: ile wierszy ma w kolumnie `col` dokładnie `val` (bez wielkości liter; kilka spacji = jedna, jak w szukaniu).
  const countEq = (conds) => page.evaluate((conds) => baseRows.filter((r) => conds.every(({ col, val, not }) => {
    const norm = (x) => String(x ?? "").replace(/\s+/g, " ").trim().toLowerCase();
    const idx = currentHeaders.map((h, i) => (String(h).trim().toLowerCase() === String(col).trim().toLowerCase() ? i : -1)).filter((i) => i >= 0);
    const hit = idx.some((i) => norm(getDisplayValue(r, i)) === norm(val));
    return not ? !hit : hit;
  })).length, conds);

  // Pierwsza komórka kolumny z wartością `want` (albo pusta / jakakolwiek niepusta). Najpierw przewinięcie, a miejsce mierzymy
  // dopiero po narysowaniu: tabela dorysowuje wiersze w trakcie przewijania.
  const pickCell = async (col, wantEmpty = false, want = null) => {
    const cell = await page.evaluate(({ col, wantEmpty, want }) => {
      const row = currentDisplayModel.rows.find((r) => {
        const v = String(getDisplayValue(r, col) ?? "").trim();
        return want !== null ? v === want : wantEmpty ? v === "" : v !== "";
      });
      if (!row) return null;
      const rowKey = getRowSelectionKey(row);
      setFocusedCell(rowKey, col, { scroll: true });
      return { rowKey, col, header: currentDisplayModel.headers[col], value: String(getDisplayValue(row, col) ?? "").trim() };
    }, { col, wantEmpty, want });
    if (!cell) return null;
    await settled(page);
    return { ...cell, ...await page.evaluate(({ rowKey, col }) => {
      const r = findCellElement({ rowKey, colIndex0: col }).getBoundingClientRect();
      return { x: r.left + Math.min(r.width / 2, 40), y: r.top + r.height / 2 };
    }, cell) };
  };

  // 2. prawy klik — po kolei każda osoba z listy
  for (const person of PEOPLE.filter(Boolean)) {
    const c0 = await pickCell(0, false, person);
    report.c0 = c0;
    ok(`jest komórka „${person}”`, !!c0, c0);
    if (!c0) continue;
    await page.mouse.click(c0.x, c0.y, { button: "right" });
    await menuOpen();
    const menu = await page.evaluate(() => ({
      visible: !document.getElementById("cellMenu").classList.contains("hidden"),
      head: document.querySelector("#cellMenu .cell-menu-head")?.textContent || "",
      items: [...document.querySelectorAll("#cellMenu .cell-menu-item")].map((b) => b.textContent),
    }));
    report.menu = menu;
    ok("2. prawy klik otwiera menu z kolumną i wartością", menu.visible && menu.head.replace(/\s+/g, " ").includes(c0.value.replace(/\s+/g, " ").slice(0, 10))
      // menu jak w Excelu (2026-10-31): Wytnij/Kopiuj/… + „Pokaż tylko takie”/„Ukryj takie” + notatka na końcu
      && menu.items.includes("Pokaż tylko takie") && menu.items.includes("Ukryj takie") && /notatk|note/i.test(menu.items[menu.items.length - 1]), menu);

    // 3. Pokaż tylko takie
    await page.click("#cellMenu .cmi-show");
    await filtered();
    const after = await page.evaluate(() => ({ n: viewRows.length, q: quickSearchEl.value, ops: filterOperatorsEl.checked }));
    const exp = await countEq([{ col: c0.header, val: c0.value }]);
    report.showOnly = { ...after, expected: exp };
    ok("3. Pokaż tylko takie = dokładna równość w kolumnie", after.n === exp && exp > 0, report.showOnly);
    ok("3. zapytanie jest czytelne: Kolumna:=\"wartość\"", after.q === `${c0.header}:="${c0.value.replace(/\s+/g, " ")}"` && after.ops, after.q);

    // 5a. pasek widoczny z liczbą
    const strip = await page.evaluate(() => ({
      hidden: document.getElementById("activeFilters").classList.contains("hidden"),
      text: document.getElementById("activeFilters").textContent,
      chips: document.querySelectorAll("#activeFilters .af-chip").length,
    }));
    report.strip = strip;
    ok("5. pasek pokazuje „Widać X z Y” i pigułkę", !strip.hidden && strip.chips === 1 && strip.text.includes(String(exp)), strip);

    // 4. Ukryj takie w kolumnie 1 (wśród już przefiltrowanych) → doklejone &&
    const c1 = await pickCell(1);
    report.c1 = c1;
    if (c1) {
      await page.mouse.click(c1.x, c1.y, { button: "right" });
      await menuOpen();
      await page.click("#cellMenu .cmi-hide");
      await until(() => /≠/.test(document.getElementById("activeFilters").textContent)); await settled(page);
      const both = await page.evaluate(() => ({ n: viewRows.length, q: quickSearchEl.value }));
      const exp2 = await countEq([{ col: c0.header, val: c0.value }, { col: c1.header, val: c1.value, not: true }]);
      report.combined = { ...both, expected: exp2 };
      ok("4. Ukryj takie dokleja się przez &&", both.n === exp2 && both.q.includes("&&") && both.q.includes(`${c1.header}:!="${c1.value}"`), report.combined);
    }

    // 5b. × zdejmuje filtr
    await page.click("#activeFilters .af-chip .af-remove");
    await unfiltered();
    const cleared = await page.evaluate(() => ({ n: viewRows.length, total: baseRows.length, q: quickSearchEl.value }));
    ok("5. × zdejmuje filtr szukania", cleared.n === cleared.total && cleared.q === "" && await stripHidden(), cleared);
  }

  // 6. pusta komórka
  let emptyCol = -1;
  let ce = null;
  for (let c = 0; c < 12 && !ce; c++) { ce = await pickCell(c, true); if (ce) emptyCol = c; }
  report.empty = ce;
  if (ce) {
    await page.mouse.click(ce.x, ce.y, { button: "right" });
    await menuOpen();
    const label = await page.evaluate(() => document.querySelector("#cellMenu .cmi-show")?.textContent);
    await page.click("#cellMenu .cmi-show");
    await filtered();
    const n = await page.evaluate(() => viewRows.length);
    const exp = await countEq([{ col: ce.header, val: "" }]);
    ok("6. pusta komórka → „Pokaż tylko puste”", /pust|empty/i.test(label || "") && n === exp && exp > 0, { label, n, exp, emptyCol });
    // „Wyczyść" = reset wszystkich filtrów
    await page.click("#activeFilters .af-clear-all");
    await unfiltered();
    const all = await page.evaluate(() => viewRows.length === baseRows.length);
    ok("5. „Wyczyść” zdejmuje wszystko", all && await stripHidden(), all);
  }

  // 7. klawiatura: Shift+F10
  const ck = await pickCell(2);
  if (ck) {
    await page.mouse.click(ck.x, ck.y);
    await until(() => document.activeElement?.closest?.("td[data-col-index]"));
    await page.keyboard.press("Shift+F10");
    await menuOpen();
    const kb = await page.evaluate(() => ({
      visible: !document.getElementById("cellMenu").classList.contains("hidden"),
      // fokus na PIERWSZEJ pozycji menu (jak Shift+F10 w Excelu), ↓ = następna
      focused: document.activeElement === document.querySelector("#cellMenu .cell-menu-item"),
    }));
    await page.keyboard.press("ArrowDown");
    const second = await page.evaluate(() => document.activeElement === document.querySelectorAll("#cellMenu .cell-menu-item")[1]);
    await page.keyboard.press("Escape");
    await until(() => document.getElementById("cellMenu").classList.contains("hidden"));
    const back = await page.evaluate(() => ({
      closed: document.getElementById("cellMenu").classList.contains("hidden"),
      inGrid: !!document.activeElement?.closest?.("td[data-col-index]"),
    }));
    report.keyboard = { kb, second, back };
    ok("7. Shift+F10 → menu z fokusem, ↓ chodzi, Esc zamyka i oddaje fokus", kb.visible && kb.focused && second && back.closed && back.inGrid, report.keyboard);
  }

  // 8. przytrzymanie palcem (TouchEvent) — menu tak, edytor nie
  const ct = await pickCell(3);
  if (ct) {
    // najpierw zaznacz komórkę, żeby następny tap byłby „drugim tapem" (edycja na dotyku)
    await page.mouse.click(ct.x, ct.y);
    await until(() => document.activeElement?.closest?.("td[data-col-index]"));
    await page.evaluate(({ x, y }) => {
      // Zwykły Event z polem `touches` — desktopowy WebKit nie ma konstruktora Touch,
      // a handler czyta tylko target i touches[0].clientX/Y.
      const el = document.elementFromPoint(x, y);
      const fake = (type, touches) => {
        const ev = new Event(type, { bubbles: true, cancelable: true });
        Object.defineProperty(ev, "touches", { value: touches });
        return ev;
      };
      el.dispatchEvent(fake("touchstart", [{ clientX: x, clientY: y }]));
      window.__lpEl = el; window.__lpFake = fake;
    }, ct);
    await menuOpen(); // samo przyjdzie po 520 ms trzymania
    const lp = await page.evaluate(() => {
      const el = window.__lpEl;
      el.dispatchEvent(window.__lpFake("touchend", []));
      el.click(); // syntetyczny klik po puszczeniu palca
      return {
        menu: !document.getElementById("cellMenu").classList.contains("hidden"),
        editor: !!document.querySelector("input.cell-editor"),
      };
    });
    report.longPress = lp;
    ok("8. przytrzymanie otwiera menu i nie otwiera edytora", lp.menu && !lp.editor, lp);
    await page.keyboard.press("Escape");
  }

  ok("9. brak błędów w konsoli", errors.length === 0, errors);
  await browser.close();

  console.log(JSON.stringify(report, null, 2));
  if (failures.length) {
    console.log("\n✗ " + failures.length + " błędów:\n✗ " + failures.join("\n✗ "));
    process.exit(1);
  }
  console.log("\n✅ filter-bar: wszystko OK");
}

run().catch((e) => { console.error(e); process.exit(1); });
