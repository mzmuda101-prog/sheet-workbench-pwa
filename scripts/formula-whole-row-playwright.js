// formula-whole-row-playwright.js — cały wiersz jako jeden z argumentów, np. SUMA(1:1;B2). W pliku i po angielsku argumenty
// oddziela przecinek, a parser brał go za część liczby („1,B2”), więc formuła z pliku nigdy się nie przeliczała.
//   node scripts/formula-whole-row-playwright.js     ENGINE=webkit …

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `formuła z całym wierszem (${ENGINE})`;
let bad = 0;
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) bad++;
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 60000).unref();

// A1:C1 = 1, 2, 3; B2 = 10; formuły w kolumnie D niżej, z wynikiem zapisanym w pliku
const FORMULAS = { D3: ["SUM(1:1,B2)", 16], D4: ["SUM($1:$1,B2)", 16], D5: ["SUM(1:2,B2)", 26], D6: ["SUM(Dane!1:1,B2)", 16], D7: ["SUM(B2,1:1)", 16], D8: ["SUM(1:1)+B2", 16] };
const ws = XLSX.utils.aoa_to_sheet([[1, 2, 3], [null, 10]]);
for (const [ref, [f, v]] of Object.entries(FORMULAS)) ws[ref] = { t: "n", f, v };
ws["!ref"] = "A1:D8";
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, "Dane");
const FILE = XLSX.write(wb, { type: "base64", bookType: "xlsx" });

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL" })).newPage();
  await page.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  const got = await page.evaluate(async (b64) => {
    await ensureXlsxLibs(true);
    await handleFile(new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], "wiersz.xlsx"));
    openDefaultSheet();
    const s = workbook.Sheets.Dane;
    const set = async (/** @type {string} */ ref, /** @type {number} */ v) => {
      const at = XLSX.utils.decode_cell(ref);
      s[ref] = { t: "n", v };
      swbFormulaTouched("Dane", at.r, at.c);
      await swbFormulaWhenIdle();
      return Object.fromEntries(["D3", "D4", "D5", "D6", "D7", "D8"].map((r) => [r, s[r].v]));
    };
    await swbFormulaWhenIdle();
    return { row: await set("B1", 100), cell: await set("B2", 50) };
  }, FILE);
  ok("zmiana komórki w całym wierszu przelicza formuły z pliku", got.row, { D3: 114, D4: 114, D5: 124, D6: 114, D7: 114, D8: 114 });
  ok("zmiana drugiego argumentu też", got.cell, { D3: 154, D4: 154, D5: 204, D6: 154, D7: 154, D8: 154 });
  const read = await page.evaluate(() => {
    const can = (/** @type {string} */ f, /** @type {"pl" | "en"} */ lang) => { try { return !!FormulaEngine.parse(f, { lang }); } catch { return false; } };
    return [can("=SUMA(1:1;B2)", "pl"), can("=SUM(1:1,B2)", "en"), can("=SUMA(1:1,5)", "pl")];
  });
  ok("po polsku „1:1;B2” działa, a „1:1,5” (przecinek dziesiętny) dalej jest błędem", read, [true, true, false]);
  await browser.close();
  console.log(bad ? `✗ ${LABEL}` : `✅ ${LABEL}`);
  process.exit(bad ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e.message); process.exit(1); });
