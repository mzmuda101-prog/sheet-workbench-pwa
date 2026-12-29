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

// Próbka .xlsx z domyślnym tekstem (theme=1, auto=1, fontId=0, indexed=64/65), ciemnym nagłówkiem
// z białym tekstem rgb=FFFFFFFF, dwoma scaleniami A6:B7 i C6:D7 oraz drugim arkuszem z pre-row A1:C1.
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
    + '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    + "</Types>",
  ));
  zip.file("_rels/.rels", xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`));
  zip.file("xl/workbook.xml", xml(`<workbook ${main} xmlns:r="${rel}"><sheets><sheet name="Test" sheetId="1" r:id="rId1"/><sheet name="Tytul" sheetId="2" r:id="rId2"/></sheets></workbook>`));
  zip.file("xl/_rels/workbook.xml.rels", xml(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>`
    + `<Relationship Id="rId2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/>`
    + `<Relationship Id="rId3" Type="${rel}/styles" Target="styles.xml"/>`
    + "</Relationships>",
  ));
  // fontId 0 = domyślny; 1 = theme=1; 2 = auto=1; 3 = indexed=64; 4 = indexed=65; 5 = biały rgb=FFFFFFFF na ciemnym tle
  zip.file("xl/styles.xml", xml(
    `<styleSheet ${main}>`
    + '<fonts count="6">'
    + '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    + '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
    + '<font><i/><sz val="11"/><color auto="1"/><name val="Calibri"/></font>'
    + '<font><sz val="11"/><color indexed="64"/><name val="Calibri"/></font>'
    + '<font><sz val="11"/><color indexed="65"/><name val="Calibri"/></font>'
    + '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
    + "</fonts>"
    + '<fills count="3">'
    + '<fill><patternFill patternType="none"/></fill>'
    + '<fill><patternFill patternType="gray125"/></fill>'
    + '<fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/><bgColor indexed="64"/></patternFill></fill>'
    + "</fills>"
    + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + '<cellXfs count="6">'
    + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    + '<xf numFmtId="0" fontId="5" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    + "</cellXfs></styleSheet>",
  ));
  const str = (r, v, s = 0) => `<c r="${r}"${s ? ` s="${s}"` : ""} t="inlineStr"><is><t>${v}</t></is></c>`;
  const num = (r, v) => `<c r="${r}"><v>${v}</v></c>`;
  zip.file("xl/worksheets/sheet1.xml", xml(
    `<worksheet ${main}><dimension ref="A1:E8"/><sheetData>`
    + `<row r="1">${str("A1", "Nazwa")}${str("B1", "Opis")}${str("C1", "Kwota")}${str("D1", "Uwagi")}${str("E1", "Dod")}</row>`
    + `<row r="2">${str("A2", "Wiersz 2")}${str("B2", "GrupaX", 1)}${num("C2", 10)}${str("D2", "Domyslny", 2)}${str("E2", "Sys64", 3)}</row>`
    + `<row r="3">${str("A3", "Wiersz 3")}${str("B3", "InnaB3")}${num("C3", 90)}${str("D3", "Uwaga 3")}${str("E3", "Sys65", 4)}</row>`
    + `<row r="4">${str("A4", "Wiersz 4")}${str("B4", "GrupaX")}${num("C4", 30)}${str("D4", "Uwaga 4")}${str("E4", "BialyNaCiemnym", 5)}</row>`
    + `<row r="5">${str("A5", "Wiersz 5")}${str("B5", "Tekst B5")}${num("C5", 20)}${str("D5", "Uwaga 5")}${str("E5", "Zwykly")}</row>`
    + `<row r="6">${str("A6", "Scalona A6:B7")}${num("C6", 50)}${str("D6", "Scalona D6:E7")}</row>`
    + `<row r="7">${num("C7", 60)}</row>`
    + `<row r="8">${str("A8", "Koniec")}${str("B8", "B8")}${num("C8", 70)}${str("D8", "Uwaga 8")}${str("E8", "Koniec E")}</row>`
    + '</sheetData><mergeCells count="2"><mergeCell ref="A6:B7"/><mergeCell ref="D6:E7"/></mergeCells></worksheet>',
  ));
  zip.file("xl/worksheets/sheet2.xml", xml(
    `<worksheet ${main}><dimension ref="A1:C4"/><sheetData>`
    + `<row r="1">${str("A1", "Tytul raportu")}</row>`
    + `<row r="2">${str("A2", "KolA")}${str("B2", "KolB")}${str("C2", "KolC")}</row>`
    + `<row r="3">${str("A3", "Alfa")}${num("B3", 100)}${str("C3", "OK")}</row>`
    + `<row r="4">${str("A4", "Beta")}${num("B4", 200)}${str("C4", "OK")}</row>`
    + '</sheetData><mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells></worksheet>',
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
          firstAriaLabel: sw[0]?.getAttribute("aria-label") || "",
          popBg,
          firstBorder,
        };
      });
      ok("D-1: 30 kafelków ma data-hint (PL/EN), nazwę w aria-label i zero natywnych title",
        popAttrs.count === 30 && !popAttrs.anyTitle && popAttrs.allHaveHints && popAttrs.firstAriaLabel.includes("Czarny") && popAttrs.firstAriaLabel.includes("#000000"), popAttrs);
      ok("D-1: czarny kafelek ma widoczną ramkę w trybie ciemnym", popAttrs.firstBorder !== popAttrs.popBg && popAttrs.firstBorder !== "rgba(0, 0, 0, 0)", popAttrs);
      await page.keyboard.press("Escape");

      // Czytelność importowanego pliku w trybie ciemnym (domyślny tekst: fontId=0, theme=1, auto=1, indexed=64, indexed=65)
      const darkRead = await page.evaluate(() => {
        const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
        const lum = (css) => {
          cx.clearRect(0, 0, 1, 1); cx.fillStyle = css; cx.fillRect(0, 0, 1, 1);
          const [r, g, b] = cx.getImageData(0, 0, 1, 1).data;
          const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; };
          return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b);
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
          e2Idx64: ratio('tbody tr[data-row-key="wide:1"] td[data-col-index="4"]'),
          e3Idx65: ratio('tbody tr[data-row-key="wide:2"] td[data-col-index="4"]'),
        };
      });
      ok("Ciemny motyw + indexed=64/65: importowany domyślny tekst czytelny >= 4.5:1 i bez fałszywego inline color",
        darkRead.a2.ratio >= 4.5 && darkRead.b2Theme.ratio >= 4.5 && darkRead.d2Auto.ratio >= 4.5
        && darkRead.e2Idx64.ratio >= 4.5 && darkRead.e3Idx65.ratio >= 4.5
        && !darkRead.a2.inlineColor && !darkRead.b2Theme.inlineColor && !darkRead.d2Auto.inlineColor
        && !darkRead.e2Idx64.inlineColor && !darkRead.e3Idx65.inlineColor, darkRead);

      // Pkt 1 (indexed=64): po nadaniu #000000 tła tekst dostaje biały kontrast rgb(255, 255, 255)
      await page.evaluate(() => setFocusedCell("wide:1", 4, { scroll: true })); // E2 (indexed=64)
      await page.click("#fmtFillMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="000000"]');
      const idx64BlackBg = await page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="4"]');
        return { bg: td?.style.backgroundColor || td?.style.background || "", color: td?.style.color || "" };
      });
      ok("indexed=64 + czarne tło #000000: tekst dostaje biały kontrast rgb(255, 255, 255)",
        idx64BlackBg.bg.includes("rgb(0, 0, 0)") && idx64BlackBg.color === "rgb(255, 255, 255)", idx64BlackBg);

      // Pkt 2: wyłączenie „Pokaż wypełnienia” (cellStyleShowFills = false) nie chowa białego tekstu z ciemnego nagłówka
      const disabledFillContrast = await page.evaluate(() => {
        const cx = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
        const lum = (css) => {
          cx.clearRect(0, 0, 1, 1); cx.fillStyle = css; cx.fillRect(0, 0, 1, 1);
          const [r, g, b] = cx.getImageData(0, 0, 1, 1).data;
          const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; };
          return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b);
        };
        const tdBefore = document.querySelector('tbody tr[data-row-key="wide:3"] td[data-col-index="4"]'); // E4
        const beforeColor = tdBefore?.style.color || "";
        cellStyleShowFills = false;
        renderActiveTable();
        const tdAfter = document.querySelector('tbody tr[data-row-key="wide:3"] td[data-col-index="4"]');
        const s = getComputedStyle(tdAfter);
        const bg = getComputedStyle(tableWrapEl).backgroundColor;
        const l1 = lum(s.color), l2 = lum(bg);
        const ratio = (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
        const afterInline = tdAfter?.style.color || "";
        cellStyleShowFills = true;
        renderActiveTable();
        return { beforeColor, afterInline, ratio };
      });
      ok("Wyłączenie „Pokaż wypełnienia”: biały tekst z ciemnego nagłówka E4 ma kontrast >= 4.5:1",
        disabledFillContrast.beforeColor === "rgb(255, 255, 255)" && disabledFillContrast.afterInline === "" && disabledFillContrast.ratio >= 4.5,
        disabledFillContrast);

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
      // Fokus przesunięty poza paletę i kotwicę (na #fmtSize): ArrowDown nie kradnie fokusu do #fmtPop
      await page.focus("#fmtSize");
      await page.keyboard.press("ArrowDown");
      const stayedOutOfPop = await page.evaluate(() => !document.getElementById("fmtPop").contains(document.activeElement));
      await page.keyboard.press("Escape");
      ok("D-3: nawigacja strzałkami po siatce #fmtPop (i brak kradzieży strzałek z #fmtSize)",
        popNav.includes("fmt-pop-auto") && sw2 === "FFFFFF" && sw12 === "FF0000" && stayedOutOfPop, { popNav, sw2, sw12, stayedOutOfPop });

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

      // P-3 + Paleta poleceń (⌘/Ctrl+K) nad .fx-dialog: pierwsze Escape zamyka Paletę, dopiero drugie zamyka .fx-dialog
      await page.click("#fxInsertBtn");
      await page.waitForSelector(".fx-dialog:not([hidden])");
      await page.keyboard.press(`${MOD}+k`);
      await page.waitForSelector("#cmdPaletteBackdrop:not([hidden])");
      await page.keyboard.press("Escape");
      const escLayer1 = await page.evaluate(() => ({
        cpHidden: !!document.getElementById("cmdPaletteBackdrop")?.hidden,
        fxHidden: !!document.querySelector(".fx-dialog")?.hidden,
      }));
      await page.keyboard.press("Escape");
      const escLayer2 = await page.evaluate(() => !!document.querySelector(".fx-dialog")?.hidden);
      ok("P-3: Escape przy Palecie poleceń nad .fx-dialog zamyka najpierw Paletę, potem .fx-dialog",
        escLayer1.cpHidden && !escLayer1.fxHidden && escLayer2, { escLayer1, escLayer2 });

      // P-4 & K-4: Cofnij/Ponów zachowuje zakres + fokus w siatce; Podgląd blokuje osobno Z, Shift+Z i klik/wywołanie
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

      // K-4: stwórz stan z oboma stosami niepustymi (undo=1, redo=1) i testuj każdy skrót OSOBNO w Podglądzie
      await page.click('#formatRibbon [data-fmt="i"]');
      await tableSettled(page);
      await page.click("#undoBtn"); // teraz undo=1 (bold), redo=1 (italic)
      await tableSettled(page);
      await page.evaluate(() => sheetEditUi.setMode("view"));
      await tableSettled(page);
      const readStacks = () => page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="0"]');
        const cs = td ? getComputedStyle(td) : null;
        return { undo: undoStack.length, redo: redoStack.length, weight: cs ? Number(cs.fontWeight) : 0, italic: cs?.fontStyle || "" };
      });
      const st0 = await readStacks();
      await page.keyboard.press(`${MOD}+z`);
      await tableSettled(page);
      const stAfterZ = await readStacks();
      ok("K-4: w trybie Podgląd Ctrl/⌘+Z osobno nic nie zmienia",
        st0.undo === 1 && st0.redo === 1 && stAfterZ.undo === 1 && stAfterZ.redo === 1 && stAfterZ.weight >= 700 && stAfterZ.italic !== "italic",
        { st0, stAfterZ });
      await page.keyboard.press(`${MOD}+Shift+z`);
      await tableSettled(page);
      const stAfterShiftZ = await readStacks();
      ok("K-4: w trybie Podgląd Ctrl/⌘+Shift+Z osobno nic nie zmienia",
        stAfterShiftZ.undo === 1 && stAfterShiftZ.redo === 1 && stAfterShiftZ.weight >= 700 && stAfterShiftZ.italic !== "italic",
        { st0, stAfterShiftZ });
      const directUndoRes = await page.evaluate(() => undoRedo("undo"));
      const stAfterCall = await readStacks();
      ok("K-4: w trybie Podgląd wywołanie undoRedo zwraca false i nie rusza stosów",
        directUndoRes === false && stAfterCall.undo === 1 && stAfterCall.redo === 1, { directUndoRes, stAfterCall });

      // P-4 (rozszerzone): Cofnij po sortowaniu, po zdjęciu filtra, zmiana poza zaznaczeniem,
      // ukryta podkomórka scalenia (dolna/prawa krawędź) i inny arkusz
      await openXlsx(page, sampleFile);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        setFocusedCell("wide:1", 0, { scroll: true }); // A2
        setSelectedCell("wide:3", 1, { scroll: false }); // B4 (wiersze wide:1,2,3)
      });
      await page.click('#formatRibbon [data-fmt="b"]');
      await tableSettled(page);
      // Posortuj kolumnę C rosnąco (10, 20, 30, 90) — między wide:1 (10) a wide:3 (30) wpada OBCY wiersz wide:4 (20)
      await page.click('#dataTable thead th[data-sort-header][data-col-index="2"]');
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      const afterSortUndo = await page.evaluate(() => {
        const rect = getSelectionRectangle();
        return { rectRows: rect ? [...rect.rowKeys] : null, focus: focusedCellState?.rowKey || null };
      });
      ok("P-4: Cofnij po sortowaniu nie wciąga obcego wiersza wide:4 w zakres",
        afterSortUndo.rectRows === null || !afterSortUndo.rectRows.includes("wide:4"),
        afterSortUndo);

      // Cofnij po zdjęciu filtra: filtr "GrupaX" zostawia wide:1 i wide:3 (ukrywa wide:2 pośrodku), zaznacz 2 widoczne, zdejmij filtr
      await openXlsx(page, sampleFile);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        quickSearchActionEl.value = "filter";
        quickSearchEl.value = "GrupaX";
        commitQuickSearch();
      });
      await page.waitForFunction(() => currentDisplayModel.rows.length === 2, null, { timeout: 10000 });
      await tableSettled(page);
      await page.evaluate(() => {
        setFocusedCell("wide:1", 0, { scroll: true });
        setSelectedCell("wide:3", 0, { scroll: false }); // tylko wide:1 i wide:3 (wide:2 ukryty!)
      });
      await page.click('#formatRibbon [data-fmt="i"]');
      await tableSettled(page);
      await page.evaluate(() => {
        quickSearchEl.value = "";
        commitQuickSearch();
      });
      await page.waitForFunction(() => currentDisplayModel.rows.length > 2, null, { timeout: 10000 });
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      const afterFilterUndo = await page.evaluate(() => {
        const rect = getSelectionRectangle();
        return { rectRows: rect ? [...rect.rowKeys] : null, focus: focusedCellState?.rowKey || null };
      });
      ok("P-4: Cofnij po zdjęciu filtra nie wciąga wcześniej ukrytego wiersza wide:2",
        afterFilterUndo.rectRows === null || !afterFilterUndo.rectRows.includes("wide:2"), afterFilterUndo);

      // Cofnij zmiany poza zaznaczeniem
      await page.evaluate(() => {
        setFocusedCell("wide:1", 0, { scroll: true });
        setSelectedCell("wide:2", 1, { scroll: false }); // A2:B3
        updateSheetCell(7, 3, { value: "ZmianaD8", type: "string" }); // D8 (poza zakresem!)
        renderActiveTable();
      });
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      const afterOutsideUndo = await page.evaluate(() => ({
        rect: getSelectionRectangle() ? true : false,
        focus: focusedCellState,
      }));
      ok("P-4: Cofnij zmiany poza zaznaczeniem (D8) skupia się na D8 zamiast starego zakresu",
        !afterOutsideUndo.rect && afterOutsideUndo.focus?.rowKey === "wide:7" && afterOutsideUndo.focus?.colIndex0 === 3,
        afterOutsideUndo);

      // Cofnij/Ponów dolnej i prawej krawędzi scalenia A6:B7: fokus zostaje w tabeli na kotwicy A6 (nie ukryte A7/B6), kolejne B pogrubia A6
      await page.evaluate(() => setFocusedCell("wide:5", 0, { scroll: true })); // A6:B7
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(4)"); // bottom -> changes na A7, B7
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      const afterMergeBottomUndo = await page.evaluate(() => ({
        focus: focusedCellState,
        inTable: !!document.activeElement?.closest?.("#dataTable"),
      }));
      await page.click('#formatRibbon [data-fmt="b"]');
      await tableSettled(page);
      const mergeBoldAnchor = await page.evaluate(() => ({
        a6Bold: !!pendingEdits[currentSheetName]?.A6?.fmt?.b,
        a7Bold: !!pendingEdits[currentSheetName]?.A7?.fmt?.b,
      }));
      ok("P-4: Cofnij dolnej krawędzi scalenia A6:B7 zostawia fokus na kotwicy A6 (nie ukrytym A7) i B formatuje A6",
        afterMergeBottomUndo.focus?.rowKey === "wide:5" && afterMergeBottomUndo.focus?.colIndex0 === 0
        && afterMergeBottomUndo.inTable && mergeBoldAnchor.a6Bold && !mergeBoldAnchor.a7Bold,
        { afterMergeBottomUndo, mergeBoldAnchor });

      // Prawa krawędź scalenia + Cofnij + Ponów
      await page.evaluate(() => setFocusedCell("wide:5", 0, { scroll: true }));
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(7)"); // right -> changes na B6, B7
      await tableSettled(page);
      await page.click("#undoBtn");
      await tableSettled(page);
      await page.click("#redoBtn");
      await tableSettled(page);
      const afterMergeRightRedo = await page.evaluate(() => ({
        focus: focusedCellState,
        inTable: !!document.activeElement?.closest?.("#dataTable"),
      }));
      ok("P-4: Cofnij/Ponów prawej krawędzi scalenia A6:B7 utrzymuje kotwicę A6 i fokus w tabeli",
        afterMergeRightRedo.focus?.rowKey === "wide:5" && afterMergeRightRedo.focus?.colIndex0 === 0 && afterMergeRightRedo.inTable,
        afterMergeRightRedo);

      // Cofnięcie kroku z innego arkusza nie zapisuje w redoStack zaznaczenia z bieżącego arkusza
      await page.evaluate(() => {
        // Zrób zmianę na Test bez step.selection (symulacja kroku z innego arkusza)
        const s = undoStack[undoStack.length - 1];
        if (s) s.selection = null;
        sheetSelect.value = "Tytul";
        loadBtn.click();
      });
      await page.waitForFunction(() => currentSheetName === "Tytul", null, { timeout: 10000 });
      await tableSettled(page);
      await page.evaluate(() => {
        setFocusedCell("wide:2", 0, { scroll: true });
        setSelectedCell("wide:3", 1, { scroll: false });
        undoLast();
      });
      const crossSheetSel = await page.evaluate(() => redoStack[redoStack.length - 1]?.selection ?? null);
      ok("P-4: Cofnięcie kroku z innego arkusza nie powoduje wycieku zaznaczenia z bieżącego arkusza",
        crossSheetSel === null, { crossSheetSel });

      // P-5 (rozszerzone): cała kolumna / cały wiersz ze scaleniem, pre-row, Malarz formatów i Gumka
      await openXlsx(page, sampleFile);
      await page.evaluate(() => sheetEditUi.setMode("edit"));
      // Cała kolumna A (wiersze 0..last, kolumna 0..0) przy scaleniu A6:B7 -> nie rozlewa się na kolumnę B
      await page.evaluate(() => {
        const rows = swbSelView().rows;
        setSelectionKind("cell", { repaint: false });
        setFocusedCell(getRowSelectionKey(rows[0]), 0, { scroll: false });
        setSelectedCell(getRowSelectionKey(rows[rows.length - 1]), 0, { scroll: false });
      });
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(1)"); // all
      await tableSettled(page);
      const colOnlyKeys = await page.evaluate(() => Object.keys(pendingEdits[currentSheetName] || {}));
      ok("P-5: obramowanie całej kolumny A ze scaleniem A6:B7 nie rozlewa się na kolumnę B",
        colOnlyKeys.length > 0 && colOnlyKeys.every((ref) => /^A\d+$/.test(ref)), colOnlyKeys);

      // Cały wiersz 6 (wide:5, kolumny 0..4) przy scaleniu A6:B7 -> nie rozlewa się na wiersz 7
      await openXlsx(page, sampleFile);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        const maxCol = swbSelView().headers.length - 1;
        setSelectionKind("cell", { repaint: false });
        setFocusedCell("wide:5", 0, { scroll: false });
        setSelectedCell("wide:5", maxCol, { scroll: false });
      });
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(1)"); // all
      await tableSettled(page);
      const rowOnlyKeys = await page.evaluate(() => Object.keys(pendingEdits[currentSheetName] || {}));
      ok("P-5: obramowanie całego wiersza 6 ze scaleniem A6:B7 nie rozlewa się na wiersz 7",
        rowOnlyKeys.length > 0 && rowOnlyKeys.every((ref) => /^[A-E]6$/.test(ref)), rowOnlyKeys);

      // P-5 (kopia/wytnij zakresu ze scaleniem vs kopia pojedynczej scalonej komórki):
      // wielokomórkowy zakres A6:B7 na zwykłe komórki -> 4 rogi mają po 2 krawędzie (bez linii w środku);
      // kopia pojedynczej scalonej komórki A6 -> zwykła komórka dostaje wszystkie 4 krawędzie.
      await openXlsx(page, sampleFile);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        setFocusedCell("wide:5", 0, { scroll: true }); // A6:B7
      });
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(2)"); // outer
      await tableSettled(page);
      const readCellSides = (cells) => page.evaluate((list) => {
        const domSides = (rKey, col) => {
          const td = document.querySelector(`tbody tr[data-row-key="${rKey}"] td[data-col-index="${col}"]`);
          if (!td) return null;
          return [
            td.style.borderTop ? "top" : null,
            td.style.borderBottom ? "bottom" : null,
            td.style.borderLeft ? "left" : null,
            td.style.borderRight ? "right" : null,
          ].filter(Boolean);
        };
        const pendSides = (ref) => {
          const b = pendingEdits[currentSheetName]?.[ref]?.fmt?.border || {};
          return ["top", "bottom", "left", "right"].filter((s) => b[s] && b[s].style && b[s].style !== "none");
        };
        return Object.fromEntries(list.map(([ref, rKey, col]) => [ref, { dom: domSides(rKey, col), pend: pendSides(ref) }]));
      }, cells);

      // Kopia pojedynczej scalonej komórki A6 -> E5 (wszystkie 4 krawędzie)
      await page.evaluate(async () => {
        setFocusedCell("wide:5", 0, { scroll: true });
        await copySelectionToClipboard({ quiet: true });
        setFocusedCell("wide:4", 4, { scroll: true }); // E5
        await pasteClipboardToSelection({ source: "app" });
      });
      await tableSettled(page);
      const singleMergeCopy = await readCellSides([["E5", "wide:4", 4]]);
      ok("P-5: kopia pojedynczej scalonej komórki A6:B7 na zwykłą E5 daje wszystkie 4 krawędzie",
        JSON.stringify(singleMergeCopy.E5.dom) === JSON.stringify(["top", "bottom", "left", "right"])
        && JSON.stringify(singleMergeCopy.E5.pend) === JSON.stringify(["top", "bottom", "left", "right"]),
        singleMergeCopy);

      // Kopia zakresu A6:B7 (2x2) na zwykłe komórki C2:D3 -> 4 rogi po 2 krawędzie (bez linii w środku)
      await page.evaluate(async () => {
        setFocusedCell("wide:5", 0, { scroll: true });
        setSelectedCell("wide:6", 1, { scroll: false }); // zakres A6:B7
        await copySelectionToClipboard({ quiet: true });
        setFocusedCell("wide:1", 2, { scroll: true }); // C2
        await pasteClipboardToSelection({ source: "app" });
      });
      await tableSettled(page);
      const copyRangeMerge = await readCellSides([
        ["C2", "wide:1", 2], ["D2", "wide:1", 3], ["C3", "wide:2", 2], ["D3", "wide:2", 3],
      ]);
      const cornersMatch = (res, tl, tr, bl, br) =>
        JSON.stringify(res[tl].dom) === JSON.stringify(["top", "left"])
        && JSON.stringify(res[tl].pend) === JSON.stringify(["top", "left"])
        && JSON.stringify(res[tr].dom) === JSON.stringify(["top", "right"])
        && JSON.stringify(res[tr].pend) === JSON.stringify(["top", "right"])
        && JSON.stringify(res[bl].dom) === JSON.stringify(["bottom", "left"])
        && JSON.stringify(res[bl].pend) === JSON.stringify(["bottom", "left"])
        && JSON.stringify(res[br].dom) === JSON.stringify(["bottom", "right"])
        && JSON.stringify(res[br].pend) === JSON.stringify(["bottom", "right"]);
      ok("P-5: kopia zakresu ze scaleniem A6:B7 na zwykłe C2:D3 daje po 2 krawędzie na 4 rogach (bez linii w środku)",
        cornersMatch(copyRangeMerge, "C2", "D2", "C3", "D3"), copyRangeMerge);

      // Wytnij zakres A6:B7 (2x2) na zwykłe komórki C4:D5 -> 4 rogi po 2 krawędzie (bez linii w środku)
      await page.evaluate(async () => {
        setFocusedCell("wide:5", 0, { scroll: true });
        setSelectedCell("wide:6", 1, { scroll: false }); // zakres A6:B7
        await cutSelectionToClipboard();
        setFocusedCell("wide:3", 2, { scroll: true }); // C4
        await pasteClipboardToSelection({ source: "app" });
      });
      await tableSettled(page);
      const cutRangeMerge = await readCellSides([
        ["C4", "wide:3", 2], ["D4", "wide:3", 3], ["C5", "wide:4", 2], ["D5", "wide:4", 3],
      ]);
      ok("P-5: wycięcie zakresu ze scaleniem A6:B7 na zwykłe C4:D5 daje po 2 krawędzie na 4 rogach (bez linii w środku)",
        cornersMatch(cutRangeMerge, "C4", "D4", "C5", "D5"), cutRangeMerge);

      // K-2, K-3, P-5: Round-trip .xlsx (#000000 fill, #FFFFFF fill, #000000/#FFFFFF text, scalona A6:B7 outer,
      // Malarz z A6:B7 na zwykłą E5 i scaloną C6:D7, Gumka na A6:B7, oraz pre-row A1:C1 na arkuszu Tytul)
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

      // Malarz z A6:B7 na zwykłą komórkę E5 -> wszystkie 4 krawędzie
      await page.click("#fmtPainterBtn");
      await page.click('tbody tr[data-row-key="wide:4"] td[data-col-index="4"]'); // E5
      await tableSettled(page);
      const paintedPlain = await page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:4"] td[data-col-index="4"]');
        return { bt: td?.style.borderTop, bb: td?.style.borderBottom, bl: td?.style.borderLeft, br: td?.style.borderRight };
      });
      ok("P-5: Malarz z A6:B7 na zwykłą komórkę E5 przenosi wszystkie 4 krawędzie",
        !!(paintedPlain.bt && paintedPlain.bb && paintedPlain.bl && paintedPlain.br), paintedPlain);

      // Malarz z A6:B7 na inne scalenie D6:E7 -> rozkłada krawędzie na D6, E6, D7, E7
      await page.evaluate(() => setFocusedCell("wide:5", 0, { scroll: true }));
      await page.click("#fmtPainterBtn");
      await page.click('tbody tr[data-row-key="wide:5"] td[data-col-index="3"]'); // D6:E7
      await tableSettled(page);

      // Arkusz Tytul: scalony nagłówek pre-row A1:C1 -> obramowanie outer
      await page.evaluate(() => { sheetSelect.value = "Tytul"; loadBtn.click(); });
      await page.waitForFunction(() => currentSheetName === "Tytul", null, { timeout: 10000 });
      await tableSettled(page);
      await page.evaluate(() => setFocusedCell("pre:0", 0, { scroll: true }));
      await page.click("#fmtBorderBtn");
      await page.click("#fmtPop .fmt-pop-border:nth-child(2)"); // outer na pre:0 A1:C1
      await tableSettled(page);
      const preRowBeforeSave = await page.evaluate(() => {
        const td = document.querySelector('#dataTable thead tr.pre-row td.cell-merged');
        return td ? { bt: td.style.borderTop, bb: td.style.borderBottom, bl: td.style.borderLeft, br: td.style.borderRight } : null;
      });
      ok("P-5: scalony tytuł pre-row A1:C1 rysuje wszystkie 4 krawędzie po nałożeniu outer",
        !!(preRowBeforeSave?.bt && preRowBeforeSave?.bb && preRowBeforeSave?.bl && preRowBeforeSave?.br), preRowBeforeSave);

      // Wróć na Test przed zapisem
      await page.evaluate(() => { sheetSelect.value = "Test"; loadBtn.click(); });
      await page.waitForFunction(() => currentSheetName === "Test", null, { timeout: 10000 });
      await tableSettled(page);

      const saveCurrentTo = async (fileName) => {
        const b64 = await page.evaluate(async () => {
          const u8 = await buildOutputBytes("xlsx");
          let s = "";
          for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000));
          return btoa(s);
        });
        const outPath = path.join(tmpDir, fileName);
        const buf = Buffer.from(b64, "base64");
        fs.writeFileSync(outPath, buf);
        return { outPath, buf };
      };
      const readXmlBorders = async (buf, sheetPath, refs) => {
        const savedZip = await JSZip.loadAsync(buf);
        const sheetXml = await savedZip.file(sheetPath).async("string");
        const stylesXml = await savedZip.file("xl/styles.xml").async("string");
        const cellXfsBlock = (stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || "";
        const xfs = [...cellXfsBlock.matchAll(/<xf\b([^>]*)(?:\/>|>[\s\S]*?<\/xf>)/g)].map((m) => m[1]);
        const borders = [...stylesXml.matchAll(/<border\b[^>]*>[\s\S]*?<\/border>/g)].map((m) => m[0]);
        const cellBorderSides = (ref) => {
          const m = sheetXml.match(new RegExp(`<c\\s+r="${ref}"[^>]*\\bs="(\\d+)"`));
          if (!m) return [];
          const xf = xfs[Number(m[1])] || "";
          const bm = xf.match(/\bborderId="(\d+)"/);
          const b = borders[bm ? Number(bm[1]) : 0] || "";
          return ["top", "bottom", "left", "right"].filter((side) => new RegExp(`<${side}\\s+style="[^"]+"`).test(b));
        };
        return Object.fromEntries(refs.map((r) => [r, cellBorderSides(r)]));
      };

      const { outPath: savedFile, buf: savedBuf } = await saveCurrentTo("roundtrip.xlsx");
      const xmlBorders = await readXmlBorders(savedBuf, "xl/worksheets/sheet1.xml", ["A6", "B6", "A7", "B7", "D6", "E6", "D7", "E7"]);
      ok("P-5: zapisany .xlsx ma krawędzie zewnętrzne scalenia A6:B7 na wszystkich 4 podkomórkach (A6, B6, A7, B7)",
        JSON.stringify(xmlBorders.A6) === JSON.stringify(["top", "left"])
        && JSON.stringify(xmlBorders.B6) === JSON.stringify(["top", "right"])
        && JSON.stringify(xmlBorders.A7) === JSON.stringify(["bottom", "left"])
        && JSON.stringify(xmlBorders.B7) === JSON.stringify(["bottom", "right"]), xmlBorders);
      ok("P-5: Malarz z A6:B7 na scalenie D6:E7 zapisuje krawędzie na D6, E6, D7, E7 w .xlsx",
        JSON.stringify(xmlBorders.D6) === JSON.stringify(["top", "left"])
        && JSON.stringify(xmlBorders.E6) === JSON.stringify(["top", "right"])
        && JSON.stringify(xmlBorders.D7) === JSON.stringify(["bottom", "left"])
        && JSON.stringify(xmlBorders.E7) === JSON.stringify(["bottom", "right"]), xmlBorders);
      const xmlPreBorders = await readXmlBorders(savedBuf, "xl/worksheets/sheet2.xml", ["A1", "B1", "C1"]);
      ok("P-5: zapisany .xlsx ma krawędzie scalenia pre-row A1:C1 na A1, B1, C1",
        JSON.stringify(xmlPreBorders.A1) === JSON.stringify(["top", "bottom", "left"])
        && JSON.stringify(xmlPreBorders.B1) === JSON.stringify(["top", "bottom"])
        && JSON.stringify(xmlPreBorders.C1) === JSON.stringify(["top", "bottom", "right"]), xmlPreBorders);

      // Ponowne otwarcie zapisanego .xlsx — sprawdzenie round-trip na ekranie, zmiana wypełnienia na B2 i Gumka na A6:B7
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
        return { A2: at(1, 0), A3: at(2, 0), B2: at(1, 1), B3: at(2, 1), A6: at(5, 0), D6: at(5, 3) };
      });
      ok("K-2: czarne wypełnienie (#000000) przeżywa zapis i ponowne otwarcie .xlsx",
        !!rt.A2 && rt.A2.bg.includes("rgb(0, 0, 0)") && rt.A2.color === "rgb(255, 255, 255)", rt.A2);
      ok("K-2: białe wypełnienie (#FFFFFF) przeżywa zapis i ponowne otwarcie .xlsx",
        !!rt.A3 && rt.A3.bg.includes("rgb(255, 255, 255)") && rt.A3.color === "rgb(0, 0, 0)", rt.A3);
      ok("K-3: kolor tekstu #000000 i #FFFFFF bez tła przeżywa zapis i ponowne otwarcie .xlsx",
        rt.B2?.color === "rgb(0, 0, 0)" && rt.B3?.color === "rgb(255, 255, 255)", { B2: rt.B2, B3: rt.B3 });
      ok("P-5: scalona komórka A6:B7 i D6:E7 po ponownym otwarciu .xlsx rysują wszystkie 4 krawędzie",
        !!(rt.A6?.bt && rt.A6?.bb && rt.A6?.bl && rt.A6?.br && rt.D6?.bt && rt.D6?.bb && rt.D6?.bl && rt.D6?.br), { A6: rt.A6, D6: rt.D6 });

      // Zachowanie jawnego koloru tekstu z pliku (B2 = #000000) po nałożeniu i zdjęciu wypełnienia (commit b6444a0)
      await page.evaluate(() => setFocusedCell("wide:1", 1, { scroll: true })); // B2
      await page.click("#fmtFillMore");
      await page.click('#fmtPop .fmt-pop-swatch[data-color="FFFF00"]');
      await page.click("#fmtFillMore");
      await page.click("#fmtPop .fmt-pop-auto"); // Brak wypełnienia
      const b2AfterFillToggle = await page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:1"] td[data-col-index="1"]');
        return { color: td?.style.color || "", bg: td?.style.backgroundColor || td?.style.background || "" };
      });
      ok("K-3: jawny kolor tekstu #000000 z pliku zostaje po nałożeniu i zdjęciu wypełnienia",
        b2AfterFillToggle.color === "rgb(0, 0, 0)" && b2AfterFillToggle.bg === "", b2AfterFillToggle);

      // Gumka (#fmtClearBtn) na scalonej komórce A6:B7 usuwa wszystkie 4 krawędzie na ekranie i w XML
      await page.evaluate(() => setFocusedCell("wide:5", 0, { scroll: true })); // A6:B7
      await page.click("#fmtClearBtn");
      await tableSettled(page);
      const a6AfterClear = await page.evaluate(() => {
        const td = document.querySelector('tbody tr[data-row-key="wide:5"] td[data-col-index="0"]');
        return { bt: td?.style.borderTop || "", bb: td?.style.borderBottom || "", bl: td?.style.borderLeft || "", br: td?.style.borderRight || "" };
      });
      const { buf: clearedBuf } = await saveCurrentTo("cleared.xlsx");
      const xmlAfterClear = await readXmlBorders(clearedBuf, "xl/worksheets/sheet1.xml", ["A6", "B6", "A7", "B7"]);
      ok("P-5: Gumka (#fmtClearBtn) na scalonej A6:B7 czyści wszystkie 4 krawędzie na ekranie i w XML",
        !a6AfterClear.bt && !a6AfterClear.bb && !a6AfterClear.bl && !a6AfterClear.br
        && xmlAfterClear.A6.length === 0 && xmlAfterClear.B6.length === 0 && xmlAfterClear.A7.length === 0 && xmlAfterClear.B7.length === 0,
        { a6AfterClear, xmlAfterClear });

      // Ponowne otwarcie arkusza Tytul: pre-row A1:C1 dalej rysuje wszystkie 4 krawędzie
      await page.evaluate(() => { sheetSelect.value = "Tytul"; loadBtn.click(); });
      await page.waitForFunction(() => currentSheetName === "Tytul", null, { timeout: 10000 });
      await tableSettled(page);
      const preRowReopened = await page.evaluate(() => {
        const td = document.querySelector('#dataTable thead tr.pre-row td.cell-merged');
        return td ? { bt: td.style.borderTop, bb: td.style.borderBottom, bl: td.style.borderLeft, br: td.style.borderRight } : null;
      });
      ok("P-5: scalony tytuł pre-row A1:C1 po ponownym otwarciu .xlsx rysuje wszystkie 4 krawędzie",
        !!(preRowReopened?.bt && preRowReopened?.bb && preRowReopened?.bl && preRowReopened?.br), preRowReopened);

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
      await page.keyboard.press("Escape"); // zamknij #phSheet

      // Pkt 5 (telefon 390×844): „Wstaw funkcję” z Palety poleceń (gdy #fxInsertBtn jest ukryte) otwiera się i mieści się w viewport, także po resize
      const fxPhonePal = await page.evaluate(() => {
        document.getElementById("fxInsertBtn")?.click();
        const dlg = document.querySelector(".fx-dialog");
        const r1 = dlg?.getBoundingClientRect();
        window.dispatchEvent(new Event("resize"));
        const r2 = dlg?.getBoundingClientRect();
        return {
          hidden: !!dlg?.hidden,
          r1: r1 ? { top: Math.round(r1.top), bottom: Math.round(r1.bottom), left: Math.round(r1.left), right: Math.round(r1.right), w: Math.round(r1.width), h: Math.round(r1.height) } : null,
          r2: r2 ? { top: Math.round(r2.top), bottom: Math.round(r2.bottom), left: Math.round(r2.left), right: Math.round(r2.right), w: Math.round(r2.width), h: Math.round(r2.height) } : null,
          vw: window.innerWidth, vh: window.innerHeight,
        };
      });
      ok("Telefon 390×844: .fx-dialog otwarte z Palety poleceń (ukryta kotwica) pozostaje otwarte i w granicach także po resize",
        !fxPhonePal.hidden && !!fxPhonePal.r1 && !!fxPhonePal.r2
        && fxPhonePal.r1.top >= 0 && fxPhonePal.r1.left >= 0 && fxPhonePal.r1.right <= fxPhonePal.vw && fxPhonePal.r1.bottom <= fxPhonePal.vh && fxPhonePal.r1.h > 100
        && fxPhonePal.r2.top >= 0 && fxPhonePal.r2.left >= 0 && fxPhonePal.r2.right <= fxPhonePal.vw && fxPhonePal.r2.bottom <= fxPhonePal.vh && fxPhonePal.r2.h > 100,
        fxPhonePal);

      // Pkt 5: sheetEditUi.setMode("view") zamyka .fx-dialog, #fmtPop i .fx-sum-menu
      await page.evaluate(() => sheetEditUi.setMode("view"));
      const fxClosedByView = await page.evaluate(() => !!document.querySelector(".fx-dialog")?.hidden);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        setFocusedCell("wide:1", 0, { scroll: true });
        document.querySelector("#fmtColorMore")?.scrollIntoView({ inline: "center", block: "nearest" });
      });
      await page.tap("#fmtColorMore");
      await page.waitForSelector("#fmtPop:not([hidden])");
      await page.evaluate(() => sheetEditUi.setMode("view"));
      const popClosedByView = await page.evaluate(() => !!document.getElementById("fmtPop")?.hidden);
      await page.evaluate(() => {
        sheetEditUi.setMode("edit");
        setFocusedCell("wide:1", 0, { scroll: true });
        document.querySelector("#fmtSumMore")?.scrollIntoView({ inline: "center", block: "nearest" });
      });
      await page.tap("#fmtSumMore");
      await page.waitForSelector(".fx-sum-menu:not([hidden])");
      await page.evaluate(() => sheetEditUi.setMode("view"));
      const sumClosedByView = await page.evaluate(() => !!document.querySelector(".fx-sum-menu")?.hidden);
      ok("Telefon 390×844: przełączenie na Podgląd zamyka .fx-dialog, #fmtPop i .fx-sum-menu",
        fxClosedByView && popClosedByView && sumClosedByView, { fxClosedByView, popClosedByView, sumClosedByView });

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
