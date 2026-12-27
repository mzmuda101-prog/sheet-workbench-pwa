// cf-rules-move-playwright.js — reguły kolorów w aplikacji: wstaw kolumnę → zapis → Cofnij → zapis, potem przeniesienie kolumny.
// Reguła „B2:B9 E2:E5” stoi względem B2. Po wstawieniu kolumny kolory jadą z komórkami, a po Cofnij plik ma te same reguły co do znaku.
//   node scripts/cf-rules-move-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     SHOT=katalog (zrzuty)
const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `reguły kolorów po zmianie kolumn (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 120000).unref();

const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const RULES = '<conditionalFormatting sqref="B2:B9 E2:E5"><cfRule type="expression" dxfId="0" priority="1"><formula>b2=&quot;x&quot;</formula></cfRule></conditionalFormatting>'
  + '<conditionalFormatting sqref="C2:C9"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>'
  + `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="3" id="{0000000E-1111-4222-8333-444444444444}"><xm:f>D2=Inne!$A$1</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FF00B0F0"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>D2:D9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
const HEAD = ["Kto", "Rano", "Suma", "Noc", "Popołudnie"];
const isX = (r, c) => (c === 2 && r % 2 === 0) || (c === 5 && r % 3 === 0) || (c === 4 && r === 7);
const text = (ref, t) => `<c r="${ref}" t="inlineStr"><is><t>${t}</t></is></c>`;
const data = `<sheetData><row r="1">${HEAD.map((h, i) => text(`${O.colName(i + 1)}1`, h)).join("")}</row>${Array.from({ length: 8 }, (_, i) => i + 2).map((r) => `<row r="${r}">${text(`A${r}`, `Osoba ${r}`)}${[2, 3, 4, 5].map((c) => (c === 3 ? `<c r="C${r}"><v>${r * 10}</v></c>` : text(`${O.colName(c)}${r}`, isX(r, c) ? "x" : "-"))).join("")}</row>`).join("")}</sheetData>`;

(async () => {
  const buffer = await O.book([{ name: "Dyżury", tail: RULES, data }]);
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.setInputFiles("#fileInput", { name: "dyzury.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
  await page.waitForFunction(() => !!document.querySelector('#dataTable tbody tr[data-row-key="wide:1"]'));
  await settled(page);
  await page.evaluate(() => sheetEditUi.setMode("edit"));
  await settled(page);

  const settle = async () => {
    await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy());
    await settled(page);
  };
  const saved = async () => {
    const bytes = await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; });
    const zip = await JSZip.loadAsync(Buffer.from(bytes));
    return O.tailOf(await zip.file("xl/worksheets/sheet1.xml").async("string"));
  };
  // adresy pokolorowanych komórek na ekranie: „B2 zielony” → [B2, …]
  const painted = () => page.evaluate(() => {
    const out = { green: [], blue: [] };
    document.querySelectorAll('#dataTable tbody tr[data-row-key^="wide:"]').forEach((tr) => {
      const r = Number(/** @type {HTMLElement} */ (tr).dataset.rowKey.split(":")[1]);
      tr.querySelectorAll("td[data-col-index]").forEach((td) => {
        const el = /** @type {HTMLElement} */ (td), bg = getComputedStyle(el).backgroundColor, ref = XLSX.utils.encode_cell({ r, c: Number(el.dataset.colIndex) });
        if (bg === "rgb(146, 208, 80)") out.green.push(ref);
        if (bg === "rgb(0, 176, 240)") out.blue.push(ref);
      });
    });
    return `${out.green.join(" ")} | ${out.blue.join(" ")}`;
  });
  const shot = (name) => (process.env.SHOT ? page.screenshot({ path: `${process.env.SHOT}/${MOBILE ? "390" : "desktop"}-${name}.png` }) : null);
  const columnOp = async (col, id) => {
    await page.locator(`#dataTable tbody tr[data-row-key="wide:2"] td[data-col-index="${col}"]`).click();
    if (MOBILE) await page.evaluate((id) => swbRowOpsUi.items("cols").find((x) => x.id === id).run(), id);
    else { await page.locator(`#ribbon [data-rb-act="${id.startsWith("ins") ? "rowOpsIns" : "rowOpsDel"}"]`).first().click(); await page.click(`#rowOpsMenu .ro-${id}`); }
    await settle();
  };
  const undo = async () => { await page.keyboard.press("ControlOrMeta+z"); await settle(); };

  const start = await painted();
  ok("po otwarciu kolory z obu zakresów i z reguły x14", start === "B2 E3 B4 B6 B8 | D7", start);
  await shot("1-przed");
  await columnOp(3, "ins-col-left"); // przed „Noc”: między zakresami B i E
  const after = await painted();
  ok("po wstawieniu kolory zostają przy komórkach", after === "B2 F3 B4 B6 B8 | E7", after);
  const file = await saved();
  ok("zapisany plik: jedna reguła dla obu zakresów, paski i x14 na miejscu", file.includes('sqref="B2:B9 F2:F5"') && file.includes("<formula>b2=&quot;x&quot;</formula>") && file.includes('sqref="C2:D9"') && file.includes("<dataBar>") && file.includes("<xm:f>E2=Inne!$A$1</xm:f>") && file.includes("<xm:sqref>E2:E9</xm:sqref>"), file);
  await shot("2-po-wstawieniu");
  await undo();
  ok("Cofnij: reguły w pliku te same co do znaku", (await saved()) === RULES, await saved());
  ok("Cofnij: kolory jak na początku", (await painted()) === start, await painted());

  await columnOp(3, "del-col"); // usunięcie kolumny z regułą x14: bez pustego pojemnika, z którym Excel nie otwiera pliku
  const gone = await saved();
  ok("po usunięciu kolumny z regułą x14 nie zostaje pusty pojemnik", !gone.includes("x14:") && gone.includes('sqref="B2:B9 D2:D5"'), gone);
  await undo();
  ok("Cofnij po usunięciu: reguły te same co do znaku", (await saved()) === RULES, await saved());

  await page.evaluate(() => swbMoveBlock({ r1: 0, r2: 8, c1: 4, c2: 4 }, 0, 2)); // „Popołudnie” z E do G
  await settle();
  ok("przeniesienie kolumny nie rusza reguł w pliku", (await saved()) === RULES, await saved());
  ok("bez błędów na stronie", !errors.length, errors);

  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });
