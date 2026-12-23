// narrow-cells-playwright.js — WĄSKIE KOLUMNY OBOK SIEBIE, zwężane co 0,5 px (app/cell-spill.js).
//   node scripts/narrow-cells-playwright.js        ENGINE=webkit node scripts/narrow-cells-playwright.js
//
// Pilnuje:
//   1. dwie sąsiednie liczby nigdy nie wyglądają jak jedna: odstęp większy niż spacja tysięcy albo ###
//      (tak samo daty zapisane samymi cyframi);
//   2. zwykła data z 4,5 px zapasu i więcej jest widoczna cała, nie ### (wyrocznia Excela 2026-12-22).

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

async function run() {
  const browser = await playwright[ENGINE].launch();
  const fails = [];
  const check = (name, ok, detail) => {
    console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : ` — ${JSON.stringify(detail)}`}`);
    if (!ok) fails.push(name);
  };
  const p = await browser.newPage({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
  p.setDefaultTimeout(20000);
  await p.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const errors = [];
  p.on("pageerror", (e) => errors.push(e.message));
  await p.goto(APP_URL, { waitUntil: "load" });
  await p.evaluate(async () => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(true);
    const n = (v, z) => ({ t: "n", v, z });
    const num = "#,##0", date = "yyyy-mm-dd hh:mm:ss", digits = "yyyymmddhhmmss";
    const ws = XLSX.utils.aoa_to_sheet([["A", "B", "C", "D", "E", "F", "G", "szeroka"]]);
    for (const r of [2, 3, 4]) {
      Object.assign(ws, { [`A${r}`]: n(123456789012, num), [`B${r}`]: n(345678901234, num), [`C${r}`]: n(567890123456, num),
        [`D${r}`]: n(46278.5, date), [`E${r}`]: n(46279.5, date), [`F${r}`]: n(46278.5, digits), [`G${r}`]: n(46279.5, digits) });
    }
    ws["!ref"] = "A1:H4";
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Obok");
    if (await handleFile(new File([XLSX.write(wb, { type: "array", bookType: "xlsx" })], "obok.xlsx", { type: XLSX_MIME }))) openDefaultSheet();
  });
  await p.waitForFunction(() => currentSheetName === "Obok" && document.querySelector('#dataTable tbody tr[data-row-index="2"] td[data-col-index="6"]'), null, { timeout: 20000 });
  const narrow = await p.evaluate(async () => {
    const frame = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const cells = () => [...document.querySelectorAll('#dataTable tbody tr[data-row-index="2"] td[data-col-index]')].slice(0, 7);
    await document.fonts.ready;
    const cx = document.createElement("canvas").getContext("2d");
    const cs = getComputedStyle(cells()[0]);
    cx.font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
    const textW = cells().map((td) => cx.measureText(td.textContent).width);
    const out = { texts: cells().map((td) => td.textContent), space: cx.measureText("\u00a0").width, glued: [], narrowest: 99, hashedNumbers: 0, badDates: [] };
    for (let spare = 2; spare <= 12; spare += 0.5) {
      textW.forEach((w, i) => { manualColumnWidths[i] = w + spare; });
      manualColumnWidths[7] = 900; // tabela szersza niż okno, więc wąskie kolumny się nie rozciągają
      renderActiveTable();
      swbSpill.invalidate();
      await frame();
      const now = cells().map((td) => {
        const range = document.createRange();
        range.selectNodeContents(td);
        const b = range.getBoundingClientRect();
        return { hash: td.classList.contains("cell-hash"), cut: td.scrollWidth > td.clientWidth, left: b.left, right: b.right, w: td.getBoundingClientRect().width };
      });
      now.forEach((c, i) => {
        out.narrowest = Math.min(out.narrowest, c.w - textW[i]);
        const isDate = i === 3 || i === 4;
        if (!isDate && c.hash) out.hashedNumbers++;
        if (isDate && spare >= 4.5 && (c.hash || c.cut)) out.badDates.push([spare, i, c]);
        const next = now[i + 1];
        if (next && i !== 2 && i !== 3 && i !== 4 && !c.hash && !next.hash && next.left - c.right < out.space * 1.4) out.glued.push([spare, i, next.left - c.right]);
      });
    }
    return out;
  });
  check("kolumny są naprawdę wąskie", narrow.narrowest < 3, narrow.narrowest);
  check("liczby obok siebie nigdy nie wyglądają jak jedna (odstęp > spacja albo ###)", narrow.hashedNumbers > 0 && !narrow.glued.length, narrow);
  check("daty z 4,5 px zapasu i więcej widać w całości", !narrow.badDates.length, narrow);

  check("bez błędów strony", !errors.length, errors);
  await browser.close();
  console.log(fails.length ? `\n✗ ${fails.length} błędów (${ENGINE})` : `\nOK (${ENGINE})`);
  process.exit(fails.length ? 1 : 0);
}

run().catch((e) => { console.error(`✗ ${e.stack}`); process.exit(1); });
