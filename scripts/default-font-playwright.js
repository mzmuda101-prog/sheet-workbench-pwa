// default-font-playwright.js — jawna czcionka RÓWNA domyślnej czcionce skoroszytu rysuje się jak
// komórka bez stylu (testerzy AI 2026-12-11, docs/AUDYT-TESTERZY.md nr 10). Komórki wklejone i zapisane
// dostawały styl z jawnym „Calibri” i stos zastępczy (Candara/Optima na Macu), a reszta kolumny —
// czcionkę aplikacji; w Excelu obie wyglądają tak samo. Inna czcionka (Arial) dalej ma swój stos.

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawnSync } = require("child_process");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const VENV_PY = path.join(__dirname, "..", ".venv/bin/python");
const PY = fs.existsSync(VENV_PY) ? VENV_PY : "python3";

(async () => {
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "dft-")), "czcionki.xlsx");
  const py = spawnSync(PY, ["-I", "-c", `
import sys
from openpyxl import Workbook
from openpyxl.styles import Font
wb = Workbook(); ws = wb.active; ws.title = "A"
ws.append(["Nazwa"]); ws.append(["bez stylu"]); ws.append(["Calibri jawnie"]); ws.append(["Arial"]); ws.append(["Calibri pogrubione"])
ws["A3"].font = Font(name="Calibri", size=11)
ws["A4"].font = Font(name="Arial", size=11)
ws["A5"].font = Font(name="Calibri", size=11, bold=True)
wb.save(sys.argv[1])
`, file], { encoding: "utf8" });
  if (py.status !== 0) throw new Error(py.stderr);
  const browser = await playwright[ENGINE].launch();
  const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1200, height: 800 } });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", file);
  await page.waitForFunction(() => document.querySelectorAll("#dataTable tbody tr[data-row-key]").length >= 4, null, { timeout: 30000 });
  await page.waitForTimeout(300);
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const fam = (r) => page.evaluate((r) => { const td = document.querySelector(`#dataTable tr[data-row-key="wide:${r}"] td[data-col-index="0"]`); return td ? { inline: td.style.fontFamily, used: getComputedStyle(td).fontFamily, w: getComputedStyle(td).fontWeight } : null; }, r);
  const plain = await fam(1), cal = await fam(2), ari = await fam(3), calB = await fam(4);
  ok("1. jawne Calibri (= domyślna) jak komórka bez stylu", cal && plain && cal.used === plain.used && !cal.inline, { plain, cal });
  ok("2. pogrubione Calibri: ta sama rodzina, pogrubienie zostaje", calB && calB.used === plain.used && Number(calB.w) >= 600, calB);
  ok("3. Arial ma własny stos", ari && /Helvetica|Arial/.test(ari.used) && ari.used !== plain.used, ari);
  if (errors.length) fails.push(errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ default-font (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ default-font (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
