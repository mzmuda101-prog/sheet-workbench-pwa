// date-short-pl-playwright.js — krótka data jak w polskim Excelu (testerzy AI 2026-12-11, AUDYT nr 4).
//
// Wyrocznia Excela (Mac, system PL, 2026-12-11):
//   format wbudowany 14 („m/d/yy” w pliku) → „11.12.2026”, lokalnie „d.mm.rrrr” (1.05.2026 bez zera),
//   format wbudowany 22 („m/d/yy h:mm”)    → „1.05.2026 08:30”, lokalnie „d.mm.rrrr gg:mm”,
//   „11.12.2026” wpisane w komórkę Ogólny  → data w formacie 14, czyli „11.12.2026”.
// Błąd: apka pokazywała format 14 po amerykańsku („12/11/26”), a datę wpisaną w komórkę Ogólny
// (siatka, Wpisywanie) jako „11-12-26”.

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
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "dsp-")), "daty.xlsx");
  const py = spawnSync(PY, ["-I", "-c", `
import sys, datetime
from openpyxl import Workbook
wb = Workbook(); ws = wb.active; ws.title = "D"
ws.append(["Data", "Z godziną", "Pusta"])
ws.append([datetime.datetime(2026, 12, 11), datetime.datetime(2026, 5, 1, 8, 30), None])
ws.append([datetime.datetime(2026, 5, 1), None, None])
ws["A2"].number_format = "mm-dd-yy"   # openpyxl: wbudowany 14
ws["A3"].number_format = "mm-dd-yy"
ws["B2"].number_format = "m/d/yy h:mm" # wbudowany 22
wb.save(sys.argv[1])
`, file], { encoding: "utf8" });
  if (py.status !== 0) throw new Error(py.stderr);
  return file;
}

(async () => {
  const file = fixture();
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", file);
  await page.waitForFunction(() => Array.isArray(baseRows) && baseRows.length > 0 && !!document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await page.waitForTimeout(300);
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const shown = (r, c) => page.evaluate(([r, c]) => {
    const td = document.querySelector(`#dataTable tr[data-row-key="wide:${r}"] td[data-col-index="${c}"]`);
    return td ? td.textContent.trim() : null;
  }, [r, c]);

  ok("1. format 14 z pliku: 11.12.2026", (await shown(1, 0)) === "11.12.2026", await shown(1, 0));
  ok("1. format 14: dzień bez zera (1.05.2026)", (await shown(2, 0)) === "1.05.2026", await shown(2, 0));
  ok("1. format 22 z pliku: 1.05.2026 08:30", (await shown(1, 1)) === "1.05.2026 08:30", await shown(1, 1));

  // 2. „11.12.2026” wpisane w pustą komórkę Ogólny (C2)
  const typed = await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const row = baseRows.find((r) => r.rowIndex0 === 1);
    const res = writeCellFromInput(swbSelView(), row, 2, "11.12.2026");
    return [res, getDisplayValue(row, 2)];
  });
  ok("2. data wpisana w komórkę Ogólny: 11.12.2026", typed[0] === "ok" && typed[1] === "11.12.2026", typed);

  if (errors.length) fails.push("błędy strony: " + errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ date-short-pl (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ date-short-pl (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
