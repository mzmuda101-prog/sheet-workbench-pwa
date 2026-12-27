// row-height-fixed-playwright.js — WYSOKOŚĆ WIERSZA Z PLIKU JEST STAŁA, jak w Excelu (2026-12-15).
// Błąd: „Obieg terenów” (wszystkie wiersze ht=14.25 customHeight=1) — w wąskiej kolumnie dat ze stylem
// „Zawijaj tekst” data łamała się na 2 linie i wiersz tabeli HTML rósł (25 px zamiast 19 px), nieregularnie.
// Model Excela:
//   1. liczby i daty nigdy się nie zawijają (zawijanie dotyczy tylko tekstu),
//   2. wiersz z własną wysokością ma dokładnie tę wysokość — zawinięty tekst się ucina, nie podnosi wiersza,
//   3. wiersz bez własnej wysokości z zawiniętym tekstem dalej rośnie (autodopasowanie),
//   5. za wąska data / procent → ### (wyrocznia Excela: daty, PRAWDA/FAŁSZ, liczby w formacie innym niż
//      Ogólny); mieszcząca się data, tekst i liczba w formacie Ogólny — bez ###,
//   6. po edycji zawiniętej komórki długim tekstem wiersz dalej ma wysokość z pliku,
//   4. to samo w nowym silniku (wirtualne przewijanie) i w starym (virt=0).
// Fixture: scripts/fixtures/make-row-heights.py (test sam go generuje, gdy brak pliku)
//   node scripts/row-height-fixed-playwright.js    ENGINE=webkit …    MOBILE=1 …    VIRT=0 …

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const fs = require("fs");
const { spawnSync } = require("child_process");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const VIRT = process.env.VIRT === "0" ? "?virt=0" : "";
const FILE = path.join(__dirname, "fixtures", "row-heights.xlsx");
const PY = process.env.PYTHON || path.join(__dirname, "..", ".venv", "bin", "python");

// plik testowy (*.xlsx poza gitem) — generowany, gdy go brak
if (!fs.existsSync(FILE)) {
  const py = spawnSync(PY, ["-I", path.join(__dirname, "fixtures", "make-row-heights.py")], { encoding: "utf8" });
  if (py.status !== 0) throw new Error("openpyxl: " + py.stderr);
}

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const ctx = await browser.newContext({
    serviceWorkers: "block",
    viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 },
    ...(MOBILE && ENGINE !== "firefox" ? { hasTouch: true, isMobile: ENGINE === "chromium" } : {}),
  });
  await ctx.addInitScript(() => {
    if (sessionStorage.getItem("__rhInit")) return;
    sessionStorage.setItem("__rhInit", "1");
    localStorage.clear();
    localStorage.setItem("introPlayed", "true");
  });
  const p = await ctx.newPage();
  const errors = [];
  p.on("pageerror", (e) => errors.push(e.message));
  await p.goto(APP_URL + VIRT, { waitUntil: "load" });
  await p.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
  await p.setInputFiles("#fileInput", FILE);
  await p.waitForFunction(() => typeof baseRows !== "undefined" && baseRows.length > 0, null, { timeout: 30000 });

  const open = (name) => p.evaluate(async (name) => {
    sheetSelect.value = name; loadBtn.click();
    const fr = () => new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
    for (let k = 0; k < 100 && currentSheetName !== name; k++) await new Promise((res) => setTimeout(res, 100));
    await new Promise((res) => setTimeout(res, 600)); await fr();
  }, name);
  // wysokości narysowanych wierszy (numer wiersza arkusza -> px) i liczba linii tekstu w komórce
  const measure = () => p.evaluate(() => {
    const lines = (td) => {
      const rg = document.createRange(); rg.selectNodeContents(td);
      return new Set([...rg.getClientRects()].filter((r) => r.width > 0).map((r) => Math.round(r.top))).size;
    };
    return [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].slice(0, 60).map((tr) => ({
      row: +tr.dataset.rowIndex + 1,
      h: Math.round(tr.getBoundingClientRect().height),
      want: parseFloat(tr.style.height) || 0, // wysokość nadana z pliku (× powiększenie tabeli)
      dateLines: lines(tr.querySelector('td[data-col-index="1"]')),
    }));
  });

  // 1–2, 4: arkusz ze stałą wysokością (ht=14.25 pt)
  await open("Stałe");
  const fixed = await measure();
  const hs = [...new Set(fixed.map((r) => r.h))];
  ok("2. wszystkie wiersze z ht=14.25 mają jedną wysokość (bez wyższych z długim opisem)", hs.length === 1, hs);
  const off = fixed.filter((r) => !r.want || Math.abs(r.h - r.want) > 1).map((r) => [r.row, r.h, r.want]);
  ok("2. każdy wiersz ma dokładnie wysokość z pliku (ht=14.25 × powiększenie)", off.length === 0, off.slice(0, 6));
  const wrappedDates = fixed.filter((r) => r.dateLines > 1).map((r) => r.row);
  ok("1. data w wąskiej kolumnie z „Zawijaj tekst” nie łamie się na linie", wrappedDates.length === 0, wrappedDates.slice(0, 8));
  const virt = await p.evaluate(() => typeof swbVirt !== "undefined" && swbVirt.isActive());
  ok(`4. silnik: ${VIRT ? "stary (virt=0)" : "nowy (wirtualny)"}`, VIRT ? !virt : virt, virt);

  // 6: edycja wpisuje tekst prosto w komórkę — wiersz nie może urosnąć
  const editTd = p.locator('#dataTable tbody tr[data-row-index="5"] td[data-col-index="2"]');
  await editTd.dblclick();
  await p.waitForTimeout(300);
  await p.keyboard.press("ControlOrMeta+a");
  await p.keyboard.type("nowy bardzo długi tekst w zawiniętej komórce do ucięcia");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(800);
  const afterEdit = await measure();
  const e6 = afterEdit.find((r) => r.row === 6);
  ok("6. po edycji długim tekstem wiersz ma dalej wysokość z pliku", !!e6 && Math.abs(e6.h - e6.want) <= 1, e6);

  // 3: arkusz bez własnych wysokości — długi zawinięty opis podnosi wiersz 4
  await open("Auto");
  const auto = await measure();
  const r4 = auto.find((r) => r.row === 4);
  const r3 = auto.find((r) => r.row === 3);
  ok("3. wiersz bez ht z długim zawiniętym tekstem rośnie (autodopasowanie)", !!(r4 && r3 && r4.h > r3.h + 8), { r3, r4 });

  // 5: ### jak w Excelu
  await open("Hash");
  const hash = await p.evaluate(() => {
    const tr = document.querySelector("#dataTable tbody tr[data-row-key]");
    return [0, 1, 2, 3, 4].map((i) => {
      const td = tr.querySelector(`td[data-col-index="${i}"]`);
      return { cls: td.classList.contains("cell-hash"), marks: td.dataset.hash || "", shown: getComputedStyle(td, "::before").content };
    });
  });
  ok("5. za wąska data → ###", hash[0].cls && /^#+$/.test(hash[0].marks) && hash[0].shown.includes("#"), hash[0]);
  ok("5. mieszcząca się data — bez ###", !hash[1].cls, hash[1]);
  ok("5. tekst nigdy nie daje ###", !hash[2].cls, hash[2]);
  ok("5. za wąski procent → ###", hash[3].cls && /^#+$/.test(hash[3].marks), hash[3]);
  ok("5. liczba w formacie Ogólny — bez ###", !hash[4].cls, hash[4]);

  ok("bez błędów strony", errors.length === 0, errors);
  await browser.close();
  const tag = `${ENGINE}${MOBILE ? " 390px" : ""}${VIRT ? " virt=0" : ""}`;
  if (fails.length) {
    console.log(`❌ row-height-fixed (${tag}): ${fails.length} błędów`);
    fails.forEach((f) => console.log("  ✗", f));
    process.exit(1);
  }
  console.log(`✅ row-height-fixed (${tag}): wszystko OK`);
}

run().catch((e) => { console.error(e); process.exit(1); });
