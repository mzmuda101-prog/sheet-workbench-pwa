// sheet-switch-playwright.js — przełączenie arkusza pokazuje dane i kolory TEGO arkusza, także gdy nagłówki są takie same („Styczeń”, „Luty”).
//   node scripts/sheet-switch-playwright.js     ENGINE=webkit …     VIRT=0 (stary silnik tabeli)
// TO NIE MOŻE SIĘ STAĆ: po kliknięciu karty „Luty” w tabeli stoją wiersze albo kolory reguł ze „Styczeń”.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const O = require("./row-ops-oracle/cf-ranges.js");
const settled = require("./table-settled.js");

const ENGINE = process.env.ENGINE || "chromium";
const VIRT = process.env.VIRT || "1";
const LABEL = `przełączanie arkuszy o tych samych nagłówkach (${ENGINE}, virt=${VIRT})`;
const APP_URL = `${process.env.APP_URL || "http://127.0.0.1:4175/"}?virt=${VIRT}`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 60000).unref();

const N = 60;
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
const data = (word) => `<sheetData><row r="1">${txt("A1", "Klient")}${txt("B1", "Status")}</row>${Array.from({ length: N }, (_, i) => i + 2).map((r) => `<row r="${r}">${txt(`A${r}`, `${word} ${r}`)}${txt(`B${r}`, r % 2 ? "tak" : "nie")}</row>`).join("")}</sheetData>`;
const tail = (word) => `<conditionalFormatting sqref="A2:B${N + 1}"><cfRule type="expression" dxfId="0" priority="1"><formula>$B2="${word}"</formula></cfRule></conditionalFormatting>`;

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } })).newPage();
  page.setDefaultTimeout(15000);
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  const buffer = await O.book([{ name: "Styczeń", tail: tail("tak"), data: data("Firma S") }, { name: "Luty", tail: tail("nie"), data: data("Firma L") }]);
  await page.setInputFiles("#fileInput", { name: "miesiace.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
  await page.waitForFunction(() => currentFileName === "miesiace.xlsx" && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'));
  await settled(page);
  // [pierwsze słowo komórki, czy wiersz ma kolor] wierszy na ekranie
  const seen = () => page.evaluate(() => [...document.querySelectorAll('#dataTable tbody tr[data-row-key^="wide:"]')].slice(0, 12).map((tr) => { const td = tr.querySelector('td[data-col-index="0"]'); return [td.textContent.trim(), td.classList.contains("cell-has-fill")]; }));
  for (const [name, word, odd] of [["Styczeń", "Firma S", 1], ["Luty", "Firma L", 0], ["Styczeń", "Firma S", 1]]) {
    if ((await page.evaluate(() => currentSheetName)) !== name) {
      await page.locator(`.sheet-tab[data-sheet="${name}"]`).first().click();
      await page.waitForFunction((n) => currentSheetName === n && document.body.getAttribute("aria-busy") !== "true", name);
      await settled(page);
    }
    const rows = await seen();
    ok(`„${name}”: własne dane i kolory`, rows.length === 12 && rows.every(([text, fill], i) => text === `${word} ${i + 2}` && fill === ((i + 2) % 2 === odd)), rows.slice(0, 3));
  }
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });
