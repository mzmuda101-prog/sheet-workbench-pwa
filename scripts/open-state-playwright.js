// Stany „otwarte / zamknięte” przycisków menu, list i paneli: aria-expanded, Escape, drugie kliknięcie, fokus.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const assert = (c, m) => { console.log((c ? "ok " : "✗ ") + m); if (!c) process.exitCode = 1; };
(async () => {
  for (const phone of [false, true]) {
    const b = await pw[phone ? "webkit" : "chromium"].launch();
    {
      const ctx = await b.newContext({ viewport: phone ? { width: 390, height: 844 } : { width: 1440, height: 900 }, hasTouch: phone, isMobile: phone, serviceWorkers: "block" });
      await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
      const p = await ctx.newPage();
      const errs = []; p.on("pageerror", (e) => errs.push(e.message));
      await p.goto(APP_URL + "?sample=60");
      await p.evaluate(() => { document.getElementById("heroSplash")?.remove(); document.getElementById("loadSampleBtn")?.click(); });
      await p.waitForSelector("#dataTable tbody tr[data-row-key]");
      await p.waitForTimeout(2500);
      await p.evaluate(() => { setSidebarOpen(false); document.querySelectorAll(".toast").forEach((t) => t.remove()); });
      const x = (s) => p.locator(s).first().getAttribute("aria-expanded");
      const act = async (s) => { await p.locator(s).first()[phone ? "tap" : "click"](); await p.mouse.move(700, 880).catch(() => {}); await p.waitForTimeout(500); };
      const esc = async () => { await p.keyboard.press("Escape"); await p.waitForTimeout(500); };
      const tag = `${phone ? "telefon" : "komputer"}`;
      const cycle = async (s) => {
        await act(s); assert(await x(s) === "true", `${tag} ${s} otwarty`);
        await esc(); assert(await x(s) === "false", `${tag} ${s} Escape`);
        await act(s); await act(s); assert(await x(s) === "false", `${tag} ${s} drugie klikniecie`);
      };
      if (!phone) {
        // bez zaznaczonej komórki pasek formatu jest wyłączony
        await p.locator("#dataTable tbody tr[data-row-key] td").nth(3).click(); await p.waitForTimeout(300);
        for (const s of ["#fmtColorMore", "#fmtFillMore", "#fmtBorderBtn", "#fmtSumMore", "[data-rb-act=rowOpsDel]", "#rbOptsBtn", "#rbModeBtn"]) await cycle(s);
        await cycle("[data-rb-act=rowOpsIns]");
        const pb = "[data-rb-panel=panel-color-rules]";
        await act(pb); assert(await x(pb) === "true", `${tag} panel otwarty`);
        await act(pb); assert(await x(pb) === "false", `${tag} panel drugie klikniecie`);
        await act(pb); await esc(); assert(await x(pb) === "false", `${tag} panel Escape`);
        await p.click("#rbFileBtn"); await p.click('[data-bs-sec="export"]'); await p.click("#exportCsvBtn"); await p.waitForTimeout(400); await esc();
        assert(await p.evaluate(() => document.activeElement !== document.body), `${tag} eksport: fokus nie na BODY`);
      } else {
        await cycle("#phTabBtn");
        await cycle("#qsMoreBtn");
        await act("#heroSheetBtn"); assert(await x("#heroSheetBtn") === "true", `${tag} arkusze otwarte`);
        await esc(); assert(await x("#heroSheetBtn") === "false", `${tag} arkusze Escape`);
      }
      assert(!errs.length, `${tag} brak bledow ${errs.join(";")}`);
      await ctx.close();
    }
    await b.close();
  }
})();
