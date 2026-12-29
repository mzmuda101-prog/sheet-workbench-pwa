// toolbar-audit-playwright.js — testy regresji Paczki 1 audytu paska narzędzi, palet kolorów,
// pozycjonowania nakładek, zapisu .xlsx i Cofnij/Ponów (K-1..K-4, P-2..P-5, P-7, D-1, D-3).
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/). ENGINE=webkit — Safari.

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const JSZip = require("../lib/jszip.min.js");
const fs = require("fs");
const os = require("os");
const path = require("path");
const tableSettled = require("./table-settled");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const ENGINE = ENGINE_NAME === "webkit" ? webkit : chromium;
const MOD = process.platform === "darwin" ? "Meta" : "Control";

// Próbka .xlsx z domyślnym tekstem (theme=1, auto=1, fontId=0) oraz scaloną komórką A6:B7.
async function buildSampleXlsx() {
  const xml = (body) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`;
  const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const zip = new JSZip();
  zip.file("[Content_Types].xml", xml(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    + "</Types>",
  ));
  zip.file("_rels/.rels", xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`));
  zip.file("xl/workbook.xml", xml(`<workbook ${main} xmlns:r="${rel}"><sheets><sheet name="Test" sheetId="1" r:id="rId1"/></sheets></workbook>`));
  zip.file("xl/_rels/workbook.xml.rels", xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`));
  // fontId 0 = domyślny; fontId 1 = pogrubiony z theme="1" (domyślny kolor z importu); fontId 2 = kursywa z auto="1"
  zip.file("xl/styles.xml", xml(
    `<styleSheet ${main}>`
    + '<fonts count="3">'
    + '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    + '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    + '<font><i/><sz val="11"/><color auto="1"/><name val="Calibri"/></font>'
    + "</fonts>"
    + '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + '<cellXfs count="3">'
    + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + "</cellXfs></styleSheet>",
  ));
  const str = (r, v, s = 0) => `<c r="${r}"${s ? ` s="${s}"` : ""} t="inlineStr"><is><t>${v}</t></is></c>`;
  const num = (r, v) => `<c r="${r}"><v>${v}</v></c>`;
  zip.file("xl/worksheets/sheet1.xml", xml(
    `<worksheet ${main}><dimension ref="A1:D8"/><sheetData>`
    + `<row r="1">${str("A1", "Nazwa")}${str("B1", "Opis")}${str("C1", "Kwota")}${str("D1", "Uwagi")}</row>`
    + `<row r="2">${str("A2", "Wiersz 2")}${str("B2", "Tekst B2", 1)}${num("C2", 10)}${str("D2", "Domyslny", 2)}</row>`
    + `<row r="3">${str("A3", "Wiersz 3")}${str("B3", "Tekst B3")}${num("C3", 20)}${str("D3", "Uwaga 3")}</row>`
    + `<row r="4">${str("A4", "Wiersz 4")}${str("B4", "Tekst B4")}${num("C4", 30)}${str("D4", "Uwaga 4")}</row>`
    + `<row r="5">${str("A5", "Wiersz 5")}${str("B5", "Tekst B5")}${num("C5", 40)}${str("D5", "Uwaga 5")}</row>`
    + `<row r="6">${str("A6", "Scalona A6:B7")}${num("C6", 50)}${str("D6", "Uwaga 6")}</row>`
    + `<row r="7">${num("C7", 60)}${str("D7", "Uwaga 7")}</row>`
    + `<row r="8">${str("A8", "Koniec")}${str("B8", "B8")}${num("C8", 70)}${str("D8", "Uwaga 8")}</row>`
    + '</sheetData><mergeCells count="1"><mergeCell ref="A6:B7"/></mergeCells></worksheet>',
  ));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

function hexToRgb(hex) {
  const h = hex.replace(/^#/, "");
  return `rgb(${parseInt(h.slice(0, 2), 16)}, ${parseInt(h.slice(2, 4), 16)}, ${parseInt(h.slice(4, 6), 16)})`;
}

async function openXlsx(page, filePath) {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs(false); } catch {} });
  await page.setInputFiles("#fileInput", filePath);
  await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 0, null, { timeout: 20000 });
  await page.evaluate(() => { if (!currentHeaders.length) loadBtn.click(); });
  await page.waitForFunction(() => currentHeaders.length > 0 && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 20000 });
  await tableSettled(page);
  await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });
}

(async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "swb-toolbar-audit-"));
  const sampleFile = path.join(tmpDir, "sample.xlsx");
  fs.writeFileSync(sampleFile, await buildSampleXlsx());

  const failures = [];
  const ok = (name, cond, detail) => {
    console.log(`${cond ? "✓" : "✗"} [${ENGINE_NAME}] ${name}${cond ? "" : ` — ${JSON.stringify(detail)}`}`);
    if (!cond) failures.push(`${name}: ${JSON.stringify(detail)}`);
  };

  const browser = await ENGINE.launch({ headless: true });
  try {
    // ── 1. Desktop 1440×900: paleta, 30 kolorów, Malarz, round-trip .xlsx, klawiatura, Cofnij/Ponów, Podgląd ──
    {
      const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1440, height: 900 }, reducedMotion: "reduce" });
      await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
      const page = await ctx.newPage();
      const errors = [];
      page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
      page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

      await openXlsx(page, sampleFile);
      await page.evaluate(() => { sheetEditUi.setMode("edit"); setFocusedCell("wide:1", 0, { scroll: true }); });
      await tableSettled(page);

      // D-1: brak duplikatów w CFMT_PALETTE, data-hint zamiast title, widoczna ramka w ciemnym motywie
      const pal = await page.evaluate(() => {
        const list = [...CFMT_PALETTE];
        const uniq = new Set(list).size;
        return { len: list.length, uniq, list };
      });
      ok("D-1: 30 unikalnych kolorów w CFMT_PALETTE", pal.len === 30 && pal.uniq === 30, { len: pal.len, uniq: pal.uniq });

      // Otwórz paletę koloru tekstu w ciemnym motywie i sprawdź atrybuty oraz ramkę #000000
      await page.evaluate(() => { applyThemePref("dark", false); });
      await page.click("#fmtColorMore");
      await page.waitForSelector("#fmtPop:not([hidden]) .fmt-pop-swatch");
      const popAttrs = await page.evaluate(() => {
        const sw = [...document.querySelectorAll("#fmtPop .fmt-pop-swatch")];
        const popBg = getComputedStyle(document.getElementById("fmtPop")).backgroundColor;
        const firstBorder = getComputedStyle(sw[0]).borderTopColor;
        return {
          count: sw.length,
          anyTitle: sw.some((b) => b.hasAttribute("title")),
          allHaveHints: sw.every((b) => b.hasAttribute("data-hint") && b.dataset.hintPl && b.dataset.hintEn && b.dataset.hintPl !== `#${b.dataset.color}`),
          popBg,
          firstBorder,
        };
      });
      ok("D-1: 30 kafelków ma data-hint (PL/EN) i zero natywnych title", popAttrs.count === 30 && !popAttrs.anyTitle && popAttrs.allHaveHints, popAttrs);
      ok("D-1: czarny kafelek ma widoczną ramkę w trybie ciemnym", popAttrs.firstBorder !== popAttrs.popBg && popAttrs.firstBorder !== "rgba(0, 0, 0, 0)", popAttrs);
      await page.keyboard.press("Escape");

      // Czytelność importowanego pliku w trybie ciemnym (domyślny tekst z fontId=0, theme=1, auto=1)
      const darkRead = await page.evaluate(() => {
        const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
        const lum = (css) => {
          cx.clearRect(0, 0, 1, 1); cx.fillStyle = css; cx.fillRect(0, 0, 1, 1);
          const [r, g, b] = cx.getImageData(0, 0, 1, 1).data;
          const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; };
          return 0.2126 * f(r) + 0.7152 * f(g) + 0.722 * 0 + 0.0722 * f(b);
        };
        const ratio = (sel) => {
          const td = document.querySelector(sel);
          const s = getComputedStyle(td);
          const bg = getComputedStyle(tableWrapEl).backgroundColor;
          const l1 = lum(s.color), l2 = lum(bg);
          return { ratio: (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05), inlineColor: td.style.color };
        };
        return {
          a2: ratio('tbody tr[data-row-key="wide:1"] td[data-col-index="0"]'),
          b2Theme: ratio('tbody tr[data-row-key="wide:1"] td[data-col-index="1"]'),
          d2Auto: ratio('tbody tr[data-row-key="wide:1"] td[data-col-index="3"]'),
        };
      });
      ok("Ciemny motyw: importowany domyślny tekst (font0, theme=1, auto=1) czytelny >= 4.5:1 i bez fałszywego inline color",
        darkRead.a2.ratio >= 4.5 && darkRead.b2Theme.ratio >= 4.5 && darkRead.d2Auto.ratio >= 4.5
        && !darkRead.a2.inlineColor && !darkRead.b2Theme.inlineColor && !darkRead.d2Auto.inlineColor, darkRead);

      await page.evaluate(() => { applyThemePref("light", false); });

      // K-3: wszystkie 30 kafelków koloru tekstu (w tym #000000 i #FFFFFF) — 1:1 na ekranie i pendingEdits, bez ruszania tła
      await page.evaluate(() => { setFocusedCell("wide:1", 3, { scroll: true }); }); // D2
      const fontMismatches = [];
      for (const hex of pal.list) {
        await page.click("#fmtColorMore");
        await page.click(`#fmtPop .fmt-pop-swatch[data-color="${hex}"]`);
        const got = await page.evaluate((h) => {
          const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="3"]');
          return {
            color: td?.style.color || "",
            bg: td?.style.background || td?.style.backgroundColor || "",
            swatch: document.getElementById("fmtColorSwatch")?.style.background || "",
            pendColor: pendingEdits[currentSheetName]?.D2?.fmt?.color || "",
          };
        }, hex);
        const want = hexToRgb(hex);
        if (got.color !== want || got.bg !== "" || got.pendColor !== hex || !got.swatch.includes(want)) {
          fontMismatches.push({ hex, want, got });
        }
      }
      ok("K-3: wszystkie 30 kafelków koloru tekstu (w tym #000000 i #FFFFFF) spójne 1:1 na ekranie i w pendingEdits", fontMismatches.length === 0, fontMismatches.slice(0, 3));

      // K-3 Malarz formatów dla #000000 i #FFFFFF bez tła
      const painterRes = {};
      for (const hex of ["000000", "FFFFFF"]) {
        await page.evaluate(() => { setFocusedCell("wide:2", 3, { scroll: true }); }); // D3
        await page.click("#fmtColorMore");
        await page.click(`#fmtPop .fmt-pop-swatch[data-color="${hex}"]`);
        await page.click("#fmtPainterBtn");
        await page.click('tbody tr[data-row-key="wide:3"] td[data-col-index="3"]'); // D4
        await tableSettled(page);
        painterRes[hex] = await page.evaluate(() => {
          const td = document.querySelector('tbody tr[data-row-key="wide:3"] td[data-col-index="3"]');
          return { color: td?.style.color || "", pend: pendingEdits[currentSheetName]?.D4?.fmt?.color || "" };
        });
      }
      ok("K-3: Malarz formatów zachowuje kolor tekstu #000000 i #FFFFFF bez wypełnienia",
        painterRes["000000"].color === "rgb(0, 0, 0)" && painterRes["000000"].pend === "000000"
        && painterRes["FFFFFF"].color === "rgb(255, 255, 255)" && painterRes["FFFFFF"].pend === "FFFFFF", painterRes);

      // Wszystkie 30 kafelków wypełnienia (w tym #000000 i #FFFFFF) — 1:1 na ekranie i w pendingEdits
      await page.evaluate(() => { setFocusedCell("wide:4", 3, { scroll: true }); }); // D5
      const fillMismatches = [];
      for (const hex of pal.list) {
        await page.click("#fmtFillMore");
        await page.click(`#fmtPop .fmt-pop-swatch[data-color="${hex}"]`);
        const got = await page.evaluate(() => {
          const td = document.querySelector('tbody tr[data-row-key="wide:4"] td[data-col-index="3"]');
          return {
            bg: td?.style.backgroundColor || td?.style.background || "",
            swatch: document.getElementById("fmtFillSwatch")?.style.background || "",
            pendFill: pendingEdits[currentSheetName]?.D5?.fmt?.fill || "",
          };
        });
        const want = hexToRgb(hex);
        if (!got.bg.includes(want) || got.pendFill !== hex || !got.swatch.includes(want)) {
          fillMismatches.push({ hex, want, got });
        }
      }
      ok("Wszystkie 30 kafelków wypełnienia (w tym #000000 i #FFFFFF) spójne 1:1 na ekranie i w pendingEdits", fillMismatches.length === 0, fillMismatches.slice(0, 3));

      // D-3 & P-3: nawigacja strzałkami w #fmtPop, .fx-sum-menu i Escape na .fx-dialog po kliku w nagłówek
      await page.focus("#fmtColorMore");
      await page.keyboard.press("Enter");
      await page.waitForSelector("#fmtPop:not([hidden])");
      const popNav = await page.evaluate(() => document.activeElement?.className || "");
      await page.keyboard.press("ArrowDown"); // na 1. kafelek
      await page.keyboard.press("ArrowRight"); // na 2. kafelek (#FFFFFF)
      const sw2 = await page.evaluate(() => document.activeElement?.dataset?.color || "");
      await page.keyboard.press("ArrowDown"); // rząd niżej (kolumna 2 -> idx 11 = FF0000)
      const sw12 = await page.evaluate(() => document.activeElement?.dataset?.color || "");
      await page.keyboard.press("Escape");
      ok("D-3: nawigacja strzałkami po siatce #fmtPop", popNav.includes("fmt-pop-auto") && sw2 === "FFFFFF" && sw12 === "FF0000", { popNav, sw2, sw12 });

      await page.focus("#fmtSumMore");
      await page.keyboard.press("Enter");
      await page.waitForSelector(".fx-sum-menu:not([hidden])");
      const sumFirst = await page.evaluate(() => document.activeElement?.textContent || "");
      await page.keyboard.press("ArrowDown");
      const sumSecond = await page.evaluate(() => document.activeElement?.textContent || "");
      await page.keyboard.press("ArrowUp");
      const sumBack = await page.evaluate(() => document.activeElement?.textContent || "");
      await page.keyboard.press("Escape");
      const sumClosed = await page.evaluate(() => !!document.querySelector(".fx-sum-menu")?.hidden);
      ok("D-3: fokus i nawigacja strzałkami w .fx-sum-menu", !!sumFirst && !!sumSecond && sumFirst !== sumSecond && sumBack === sumFirst && sumClosed, { sumFirst, sumSecond, sumBack, sumClosed });

      const fxAriaInit = await page.evaluate(() => {
        const b = document.getElementById("fxInsertBtn");
        return { haspopup: b?.getAttribute("aria-haspopup"), expanded: b?.getAttribute("aria-expanded") };
      });
      await page.click("#fxInsertBtn");
      await page.waitForSelector(".fx-dialog:not([hidden])");
      const fxAriaOpen = await page.getAttribute("#fxInsertBtn", "aria-expanded");
      await page.click(".fx-dialog .fx-dialog-title");
      await page.keyboard.press("Escape");
      const fxAfterEsc = await page.evaluate(() => ({
        hidden: !!document.querySelector(".fx-dialog")?.hidden,
        expanded: document.getElementById("fxInsertBtn")?.getAttribute("aria-expanded"),
      }));
      ok("P-3: #fxInsertBtn ma aria-haspopup=dialog, synchronizuje aria-expanded i zamyka się Esc po kliku w nagłówek",
        fxAriaInit.haspopup === "dialog" && fxAriaInit.expanded === "false" && fxAriaOpen === "true" && fxAfterEsc.hidden && fxAfterEsc.expanded === "false",
        { fxAriaInit, fxAriaOpen, fxAfterEsc });

      // P-4 & K-4: Cofnij/Ponów zachowuje zakres + fokus w siatce; Podgląd blokuje Ctrl/⌘+Z i Ctrl/⌘+Shift+Z
      await openXlsx(page, sampleFile);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        setFocusedCell("wide:1", 0, { scroll: true }); // A2
        setSelectedCell("wide:3", 2, { scroll: false }); // C4
        giveGridDomFocus();
      });
      await page.click('#formatRibbon [data-fmt="b"]');
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      const afterUndo = await page.evaluate(() => {
        const rect = getSelectionRectangle();
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="0"]');
        return {
          rect: rect ? `${rect.rowStart}:${rect.rowEnd},${rect.colMin}:${rect.colMax}` : null,
          inTable: !!document.activeElement?.closest?.("#dataTable"),
          activeTag: document.activeElement?.tagName,
          weight: td ? getComputedStyle(td).fontWeight : null,
        };
      });
      ok("P-4: kliknięcie #undoBtn zachowuje zakres A2:C4 i oddaje fokus siatce",
        afterUndo.rect === "0:2,0:2" && afterUndo.inTable && Number(afterUndo.weight) < 700, afterUndo);

      await page.click("#redoBtn");
      await tableSettled(page);
      const afterRedo = await page.evaluate(() => {
        const rect = getSelectionRectangle();
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="0"]');
        return {
          rect: rect ? `${rect.rowStart}:${rect.rowEnd},${rect.colMin}:${rect.colMax}` : null,
          inTable: !!document.activeElement?.closest?.("#dataTable"),
          activeTag: document.activeElement?.tagName,
          weight: td ? getComputedStyle(td).fontWeight : null,
        };
      });
      ok("P-4: kliknięcie #redoBtn zachowuje zakres A2:C4 i oddaje fokus siatce (nie BODY)",
        afterRedo.rect === "0:2,0:2" && afterRedo.inTable && Number(afterRedo.weight) >= 700, afterRedo);

      // K-4: Podgląd blokuje Ctrl/⌘+Z oraz Ctrl/⌘+Shift+Z
      await page.evaluate(() => sheetEditUi.setMode("view"));
      await tableSettled(page);
      const beforeViewUndo = await page.evaluate(() => ({ undo: undoStack.length, redo: redoStack.length }));
      await page.keyboard.press(`${MOD}+z`);
      await page.keyboard.press(`${MOD}+Shift+z`);
      await tableSettled(page);
      const afterViewUndo = await page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="0"]');
        return { undo: undoStack.length, redo: redoStack.length, weight: td ? getComputedStyle(td).fontWeight : null };
      });
      ok("K-4: w trybie Podgląd Ctrl/⌘+Z i Ctrl/⌘+Shift+Z nic nie zmieniają",
        afterViewUndo.undo === beforeViewUndo.undo && afterViewUndo.redo === beforeViewUndo.redo && Number(afterViewUndo.weight) >= 700,
        { beforeViewUndo, afterViewUndo });

      // K-2, K-3, P-5: Round-trip .xlsx (#000000 fill, #FFFFFF fill, #000000/#FFFFFF text, scalona A6:B7 outer border)
      await openXlsx(page, sampleFile);
      await page.evaluate(() => sheetEditUi.setMode("edit"));
      // A2: czarne wypełnienie (#000000)
      await page.evaluate(() => setFocusedCell("wide:1", 0, { scroll: true }));
      await page.click("#fmtFillMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="000000"]');
      // A3: białe wypełnienie (#FFFFFF)
      await page.evaluate(() => setFocusedCell("wide:2", 0, { scroll: true }));
      await page.click("#fmtFillMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="FFFFFF"]');
      // B2: czarny tekst (#000000) bez tła
      await page.evaluate(() => setFocusedCell("wide:1", 1, { scroll: true }));
      await page.click("#fmtColorMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="000000"]');
      // B3: biały tekst (#FFFFFF) bez tła
      await page.evaluate(() => setFocusedCell("wide:2", 1, { scroll: true }));
      await page.click("#fmtColorMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="FFFFFF"]');
      // A6:B7 (scalona komórka): obramowanie zewnętrzne
      await page.evaluate(() => setFocusedCell("wide:5", 0, { scroll: true }));
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(2)"); // outer
      await tableSettled(page);

      const savedB64 = await page.evaluate(async () => {
        const u8 = await buildOutputBytes("xlsx");
        let s = "";
        for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000));
        return btoa(s);
      });
      const savedFile = path.join(tmpDir, "roundtrip.xlsx");
      const savedBuf = Buffer.from(savedB64, "base64");
      fs.writeFileSync(savedFile, savedBuf);

      // Sprawdź surowy XML zapisanego pliku (podkomórki scalenia A6, B6, A7, B7 + kolory w styles.xml)
      const savedZip = await JSZip.loadAsync(savedBuf);
      const sheetXml = await savedZip.file("xl/worksheets/sheet1.xml").async("string");
      const stylesXml = await savedZip.file("xl/styles.xml").async("string");
      const cellXfsBlock = (stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || "";
      const xfs = [...cellXfsBlock.matchAll(/<xf\b([^>]*)(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[1]);
      const borders = [...stylesXml.matchAll(/<border\b[^>]*>[\s\S]*?<\/border>/g)].map((m) => m[0]);
      const cellBorderSides = (ref) => {
        const m = sheetXml.match(new RegExp(`<c\\s+r="${ref}"[^>]*\\bs="(\\d+)"`));
        if (!m) return null;
        const xf = xfs[Number(m[1])] || "";
        const bm = xf.match(/\bborderId="(\d+)"/);
        const b = borders[bm ? Number(bm[1]) : 0] || "";
        return ["top", "bottom", "left", "right"].filter((side) => new RegExp(`<${side}\\s+style="[^"]+"`).test(b));
      };
      const xmlBorders = { A6: cellBorderSides("A6"), B6: cellBorderSides("B6"), A7: cellBorderSides("A7"), B7: cellBorderSides("B7") };
      ok("P-5: zapisany .xlsx ma krawędzie zewnętrzne scalenia A6:B7 na wszystkich 4 podkomórkach (A6, B6, A7, B7)",
        JSON.stringify(xmlBorders.A6) === JSON.stringify(["top", "left"])
        && JSON.stringify(xmlBorders.B6) === JSON.stringify(["top", "right"])
        && JSON.stringify(xmlBorders.A7) === JSON.stringify(["bottom", "left"])
        && JSON.stringify(xmlBorders.B7) === JSON.stringify(["bottom", "right"]), xmlBorders);

      // Ponowne otwarcie zapisanego .xlsx — sprawdzenie round-trip na ekranie
      await openXlsx(page, savedFile);
      const rt = await page.evaluate(() => {
        const at = (r, c) => {
          const td = document.querySelector(`tbody tr[data-row-key="wide:${r}"] td[data-col-index="${c}"]`);
          return td ? {
            bg: td.style.backgroundColor || td.style.background,
            color: td.style.color,
            bt: td.style.borderTop,
            bb: td.style.borderBottom,
            bl: td.style.borderLeft,
            br: td.style.borderRight,
          } : null;
        };
        return { A2: at(1, 0), A3: at(2, 0), B2: at(1, 1), B3: at(2, 1), A6: at(5, 0) };
      });
      ok("K-2: czarne wypełnienie (#000000) przeżywa zapis i ponowne otwarcie .xlsx",
        !!rt.A2 && rt.A2.bg.includes("rgb(0, 0, 0)") && rt.A2.color === "rgb(255, 255, 255)", rt.A2);
      ok("K-2: białe wypełnienie (#FFFFFF) przeżywa zapis i ponowne otwarcie .xlsx",
        !!rt.A3 && rt.A3.bg.includes("rgb(255, 255, 255)") && rt.A3.color === "rgb(0, 0, 0)", rt.A3);
      ok("K-3: kolor tekstu #000000 i #FFFFFF bez tła przeżywa zapis i ponowne otwarcie .xlsx",
        rt.B2?.color === "rgb(0, 0, 0)" && rt.B3?.color === "rgb(255, 255, 255)", { B2: rt.B2, B3: rt.B3 });
      ok("P-5: scalona komórka A6:B7 po ponownym otwarciu .xlsx rysuje wszystkie 4 krawędzie",
        !!(rt.A6?.bt && rt.A6?.bb && rt.A6?.bl && rt.A6?.br), rt.A6);
      ok("Desktop: zero błędów JS/konsoli", errors.length === 0, errors);
      await page.close();
      await ctx.close();
    }

    // ── 2. Tablet 820×1180 (touch): zwijanie wstążki zamyka popowery, Escape na .fx-dialog dotykiem ──
    {
      const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 820, height: 1180 }, hasTouch: true, isMobile: true, reducedMotion: "reduce" });
      await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
      const page = await ctx.newPage();
      const errors = [];
      page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
      page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

      await openXlsx(page, sampleFile);
      await page.evaluate(() => { sheetEditUi.setMode("edit"); swbRibbon.setShow("pin"); setFocusedCell("wide:1", 0, { scroll: true }); });
      await tableSettled(page);

      // P-2: zwinięcie wstążki / zmiana karty / zmiana układu zamyka #fmtPop i .fx-sum-menu (nie skaczą do (8,6))
      await page.tap("#fmtColorMore");
      await page.waitForSelector("#fmtPop:not([hidden])");
      await page.evaluate(() => swbRibbon.setShow("tabs"));
      await tableSettled(page);
      const popAfterTabs = await page.evaluate(() => document.getElementById("fmtPop").hidden);
      ok("P-2 (tablet): swbRibbon.setShow('tabs') zamyka otwarty #fmtPop", popAfterTabs, popAfterTabs);

      await page.evaluate(() => swbRibbon.setShow("pin"));
      await tableSettled(page);
      await page.tap("#fmtColorMore");
      await page.waitForSelector("#fmtPop:not([hidden])");
      await page.evaluate(() => swbRibbon.select("data"));
      const popAfterSelect = await page.evaluate(() => document.getElementById("fmtPop").hidden);
      ok("P-2 (tablet): swbRibbon.select('data') zamyka otwarty #fmtPop", popAfterSelect, popAfterSelect);

      await page.evaluate(() => swbRibbon.select("home"));
      await page.tap("#fmtSumMore");
      await page.waitForSelector(".fx-sum-menu:not([hidden])");
      await page.evaluate(() => swbRibbon.setShow("tabs"));
      const sumAfterTabs = await page.evaluate(() => document.querySelector(".fx-sum-menu").hidden);
      ok("P-2 (tablet): swbRibbon.setShow('tabs') zamyka otwarte .fx-sum-menu", sumAfterTabs, sumAfterTabs);

      // P-3 (tablet touch): Escape zamyka .fx-dialog nawet bez fokusu wewnątrz
      await page.evaluate(() => swbRibbon.setShow("pin"));
      await page.tap("#fxInsertBtn");
      await page.waitForSelector(".fx-dialog:not([hidden])");
      const fxRect = await page.evaluate(() => {
        const r = document.querySelector(".fx-dialog").getBoundingClientRect();
        return { top: r.top, bottom: r.bottom, left: r.left, right: r.right, vw: window.innerWidth, vh: window.innerHeight };
      });
      ok("Tablet 820×1180: .fx-dialog mieści się w viewport", fxRect.top >= 0 && fxRect.left >= 0 && fxRect.right <= fxRect.vw && fxRect.bottom <= fxRect.vh, fxRect);
      await page.keyboard.press("Escape");
      const fxClosedTouch = await page.evaluate(() => document.querySelector(".fx-dialog").hidden && document.getElementById("fxInsertBtn").getAttribute("aria-expanded") === "false");
      ok("P-3 (tablet touch): Escape zamyka .fx-dialog otwarty dotykiem", fxClosedTouch, fxClosedTouch);
      ok("Tablet: zero błędów JS/konsoli", errors.length === 0, errors);
      await page.close();
      await ctx.close();
    }

    // ── 3. Telefon 390×844 (touch): wszystkie popowery z #phBottom, #phSheet i #phTop mieszczą się w viewport ──
    {
      const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, reducedMotion: "reduce" });
      await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
      const page = await ctx.newPage();
      const errors = [];
      page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
      page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

      await openXlsx(page, sampleFile);
      await page.evaluate(() => { sheetEditUi.setMode("edit"); setFocusedCell("wide:1", 0, { scroll: true }); });
      await tableSettled(page);

      const checkPopoverInBounds = async (btnSel, popSel, label) => {
        await page.evaluate((sel) => {
          const el = document.querySelector(sel);
          el?.scrollIntoView({ inline: "center", block: "nearest" });
        }, btnSel);
        await page.tap(btnSel);
        await page.waitForSelector(`${popSel}:not([hidden])`);
        const box = await page.evaluate(({ btnSel, popSel }) => {
          const r = document.querySelector(popSel).getBoundingClientRect();
          const b = document.querySelector(btnSel).getBoundingClientRect();
          return {
            top: Math.round(r.top), bottom: Math.round(r.bottom), left: Math.round(r.left), right: Math.round(r.right),
            w: Math.round(r.width), h: Math.round(r.height),
            btnTop: Math.round(b.top), btnRight: Math.round(b.right),
            vw: window.innerWidth, vh: window.innerHeight,
          };
        }, { btnSel, popSel });
        const inside = box.top >= 0 && box.left >= 0 && box.right <= box.vw && box.bottom <= box.vh && box.h > 40 && box.w > 80;
        ok(label, inside, box);
        await page.keyboard.press("Escape");
        return box;
      };

      await checkPopoverInBounds("#fmtColorMore", "#fmtPop", "K-1 (telefon #phBottom): paleta koloru tekstu w granicach 390×844");
      await checkPopoverInBounds("#fmtFillMore", "#fmtPop", "K-1 (telefon #phBottom): paleta wypełnienia w granicach 390×844");
      await checkPopoverInBounds("#fmtBorderBtn", "#fmtPop", "K-1 (telefon #phBottom): paleta obramowań w granicach 390×844");
      await checkPopoverInBounds("#fmtSumMore", ".fx-sum-menu", "K-1 (telefon #phBottom): menu Autosumowania w granicach 390×844");

      // P-7: #rbModeMenu w #phTop pozycjonowane od viewportu (wyrównane do #rbModeBtn lub przy lewym marginesie 8 px, gdy menu szersze)
      const modeBox = await checkPopoverInBounds("#rbModeBtn", "#rbModeMenu", "P-7 (telefon #phTop): #rbModeMenu w granicach 390×844");
      const modeAligned = modeBox.w <= modeBox.btnRight - 8 ? Math.abs(modeBox.right - modeBox.btnRight) <= 4 : modeBox.left === 8;
      ok("P-7 (telefon #phTop): #rbModeMenu wyrównane względem #rbModeBtn i krawędzi viewportu", modeAligned && modeBox.top >= 40, modeBox);

      // K-1 z otwartego arkusza kart #phSheet
      await page.tap("#phTabBtn");
      await page.waitForSelector("#phSheet:not([hidden])");
      await checkPopoverInBounds("#fmtColorMore", "#fmtPop", "K-1 (telefon #phSheet): paleta koloru tekstu w granicach 390×844");
      await checkPopoverInBounds("#fmtSumMore", ".fx-sum-menu", "K-1 (telefon #phSheet): menu Autosumowania w granicach 390×844");

      ok("Telefon: zero błędów JS/konsoli", errors.length === 0, errors);
      await page.close();
      await ctx.close();
    }
  } finally {
    await browser.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }

  console.log(failures.length ? `\n✗ ${failures.length} porażek (${ENGINE_NAME})` : `\nOK: wszystkie testy Paczki 1 przeszły (${ENGINE_NAME})`);
  process.exit(failures.length ? 1 : 0);
})().catch((e) => {
  console.error(`✗ ${e.stack}`);
  process.exit(1);
});
