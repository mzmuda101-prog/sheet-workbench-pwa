// formula-uncached-playwright.js — formuły zapisane BEZ wyniku liczą się przy otwarciu
// (testerzy AI 2026-12-11, AUDYT nr 3).
//
// Pliki ze skryptów (openpyxl i podobne) mają w komórce samą formułę, bez <v>. Excel liczy je
// przy otwarciu; apka pokazywała 0 (np. =C2-B2 przy 1190 i 1200 → 0 zamiast −10).
//
// Co musi być prawdą:
//   1. =C2-B2 → −10 w komórce i na ekranie,
//   2. =SUM(B2:C3) → 5000, formuła z innego arkusza (=Plan!D2*2) → −20 (zależne też),
//   3. formuły z zapisanym wynikiem zostają bez zmian (cache z pliku).

const pw = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawnSync } = require("child_process");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const VENV_PY = path.join(__dirname, "..", ".venv/bin/python");
const PY = fs.existsSync(VENV_PY) ? VENV_PY : "python3";

function fixture() {
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "fun-")), "bez-wynikow.xlsx");
  const py = spawnSync(PY, ["-I", "-c", `
import sys
from openpyxl import Workbook
wb = Workbook(); ws = wb.active; ws.title = "Plan"
ws.append(["Miesiąc", "Plan", "Wykonanie", "Różnica", "Suma"])
ws.append(["styczeń", 1200, 1190, "=C2-B2", "=SUM(B2:C3)"])
ws.append(["luty", 1300, 1310, "=C3-B3", None])
r = wb.create_sheet("Raport")
r.append(["Podwójna różnica"])
r.append(["=Plan!D2*2"])
wb.save(sys.argv[1])
`, file], { encoding: "utf8" });
  if (py.status !== 0) throw new Error(py.stderr);
  return file;
}

(async () => {
  const file = fixture();
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block" });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", file);
  await page.waitForFunction(() => Array.isArray(baseRows) && baseRows.length > 0 && !!document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await page.waitForTimeout(500);
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const v = (sheet, ref) => page.evaluate(([s, r]) => (workbook.Sheets[s][r] ? workbook.Sheets[s][r].v : null), [sheet, ref]);
  const shown = (r, c) => page.evaluate(([r, c]) => document.querySelector(`#dataTable tr[data-row-key="wide:${r}"] td[data-col-index="${c}"]`)?.textContent.trim() ?? null, [r, c]);

  ok("1. =C2-B2 w komórce = -10", (await v("Plan", "D2")) === -10, await v("Plan", "D2"));
  ok("1. … i na ekranie", /^[-−]10$/.test(await shown(1, 3)), await shown(1, 3));
  ok("2. =SUM(B2:C3) = 5000", (await v("Plan", "E2")) === 5000, await v("Plan", "E2"));
  ok("2. formuła w innym arkuszu (=Plan!D2*2) = -20", (await v("Raport", "A2")) === -20, await v("Raport", "A2"));

  if (errors.length) fails.push("błędy strony: " + errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ formula-uncached (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ formula-uncached (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
