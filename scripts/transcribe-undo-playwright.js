// transcribe-undo-playwright.js — Spisywanie: „Cofnij ostatni” cofa tylko ostatnie odhaczenie i wraca do tego wiersza.
// ENGINE=chromium|webkit, MOBILE=1 (390 px, dotyk).
const pw = require("playwright");
require("./evaluate-reply.cjs");
const settled = require("./table-settled");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const ENGINE = process.env.ENGINE || (MOBILE ? "webkit" : "chromium");
const failures = [];
const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext(MOBILE
    ? { serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 }
    : { serviceWorkers: "block", viewport: { width: 1280, height: 860 } });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  page.setDefaultTimeout(8000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  const file = await page.evaluate(async () => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(false);
    const wb = XLSX.utils.book_new(), rows = [["Nr", "Osoba", "Miejsce"]];
    for (let n = 1; n <= 60; n++) rows.push([n, `Osoba ${n}`, `Miejsce ${n % 7}`]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Lista");
    return XLSX.write(wb, { type: "base64", bookType: "xlsx" });
  });
  await page.setInputFiles("#fileInput", { name: "lista.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(file, "base64") });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await settled(page);
  await page.evaluate(() => document.getElementById("transcribeBtn").click());
  await page.waitForFunction(() => window.__transcribe.state().open);

  const st = () => page.evaluate(() => { const s = window.__transcribe.state(); return { pos: s.pos, done: s.done, undo: s.undoVisible, label: document.getElementById("trUndoBtn").textContent, turbo: s.turbo }; });
  const doneIs = (n) => page.waitForFunction((x) => window.__transcribe.state().done === x, n);
  const mark = async () => { const n = (await st()).done; await page.click("#trMarkBtn"); await doneIs(n + 1); };
  const start = await st();
  ok("na początku nie ma czego cofać", !start.undo, start);
  await page.keyboard.press("Backspace"); ok("Backspace bez odhaczenia nic nie robi", (await st()).done === start.done, await st());

  await mark(); await mark(); await mark();
  const three = await st();
  ok("po odhaczeniu jest „Cofnij ostatni”", three.undo && /Cofnij ostatni/.test(three.label), three);
  const box = await page.evaluate(() => {
    const meta = document.querySelector(".tr-meta"), b = document.getElementById("trUndoBtn").getBoundingClientRect(), m = meta.getBoundingClientRect();
    const hit = (dy) => document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2 + dy)?.id === "trUndoBtn";
    const others = [...meta.children].filter((e) => e.id !== "trUndoBtn" && e.getClientRects().length).map((e) => e.getBoundingClientRect());
    return { w: innerWidth, left: b.left, right: b.right, overflow: meta.scrollWidth > meta.clientWidth, bottom: b.bottom <= m.bottom + 1, target: hit(-17) && hit(17), overlap: others.some((o) => o.left < b.right - 1 && o.right > b.left + 1 && o.top < b.bottom - 1 && o.bottom > b.top + 1), oneLine: b.height < 50 };
  });
  ok("przycisk mieści się i nie zachodzi na sąsiadów", box.left >= 0 && box.right <= box.w && !box.overflow && !box.overlap && box.oneLine, box);
  if (MOBILE) ok("cel dotykowy co najmniej 36 px", box.target, box);

  await page.click("#trUndoBtn"); await doneIs(start.done + 2);
  const one = await st();
  ok("cofa jeden wiersz i wraca do niego", one.pos === three.pos - 1 && !one.undo, one);
  ok("fokus wraca na „Spisane i dalej”", await page.evaluate(() => document.activeElement?.id === "trMarkBtn"), null);
  await page.keyboard.press("Backspace"); ok("drugie cofnięcie nie rusza wcześniejszych", (await st()).done === start.done + 2, await st());

  await mark(); await page.keyboard.press("Backspace"); await doneIs(start.done + 2);
  ok("Backspace cofa ostatni i wraca", (await st()).pos === one.pos, await st());
  await mark(); await page.keyboard.press("ControlOrMeta+z"); await doneIs(start.done + 2);
  ok("⌘Z / Ctrl+Z cofa ostatni i wraca", (await st()).pos === one.pos, await st());

  // odhaczony ręcznie znacznikiem i odznaczony z powrotem: „Cofnij” nie ma już czego cofać
  await page.click("#trMarkChip"); await doneIs(start.done + 3); ok("znacznik też da się cofnąć", (await st()).undo, await st());
  await page.click("#trMarkChip"); await doneIs(start.done + 2); ok("odznaczony ręcznie znika z „Cofnij”", !(await st()).undo, await st());

  // „Ukryj spisane”: cofnięty wiersz wraca na ekran
  await page.evaluate(() => document.getElementById("trHideDone").click());
  const hiddenPos = (await st()).pos, card = () => page.textContent("#trCard"), before = await card();
  await mark(); ok("ukrywanie: następny wiersz", (await card()) !== before, null);
  await page.click("#trUndoBtn"); await doneIs(start.done + 2);
  ok("ukrywanie: ten sam wiersz z powrotem", (await st()).pos === hiddenPos && (await card()) === before, await st());

  // seria z przytrzymania: „Cofnij N” cofa całą
  await page.focus("#trMarkBtn"); await page.keyboard.down(" ");
  await page.waitForFunction((n) => window.__transcribe.state().done >= n + 4, start.done + 2);
  await page.keyboard.up(" "); await page.waitForFunction(() => !window.__transcribe.state().turbo);
  const burst = await st(), size = burst.done - start.done - 2;
  ok("po serii przycisk mówi, ile cofnie", new RegExp(`Cofnij ${size}$`).test(burst.label), burst);
  await page.keyboard.press("Backspace"); await doneIs(start.done + 2);
  ok("seria cofnięta w całości", (await st()).pos === hiddenPos, await st());

  // usunięty albo zaimportowany postęp: „Cofnij” nie ma już swojego odhaczenia i nie zdejmuje cudzego
  await page.evaluate(() => document.getElementById("trHideDone").click());
  const none = async (name) => { const n = (await st()).done; ok(`${name}: „Cofnij” znika`, !(await st()).undo, await st()); await page.keyboard.press("Backspace"); ok(`${name}: Backspace nic nie zdejmuje`, (await st()).done === n, await st()); };
  await mark(); await page.evaluate(() => trDeleteScope(trScope)); await doneIs(0); await none("usunięty zapis arkusza");
  await mark(); await page.evaluate(() => trClearAllScopes()); await doneIs(0); await none("usunięte wszystkie zapisy");
  await mark(); await mark();
  await page.evaluate(() => { const s = trLoadStore(); s.scopes["inny.xlsx::Lista"] = JSON.parse(JSON.stringify(s.scopes[trScope])); trSaveStore(s); trImportFromScope("inny.xlsx::Lista"); });
  await none("import postępu");

  // licznik poprzedniej serii (12 s) nie podmienia tego, co cofnie bieżąca
  const burstOf = async (n) => { const from = (await st()).done; await page.focus("#trMarkBtn"); await page.keyboard.down(" "); await page.waitForFunction((x) => window.__transcribe.state().done >= x, from + n); return from; };
  await page.evaluate(() => { const real = window.setTimeout; window.__late = null; window.setTimeout = (fn, ms, ...a) => { if (ms === 12000) { const id = real(() => {}, 1e8); window.__late = { id, fn, live: true }; return id; } return real(fn, ms, ...a); }; const clear = window.clearTimeout; window.clearTimeout = (id) => { if (window.__late && window.__late.id === id) window.__late.live = false; clear(id); }; });
  await burstOf(3); await page.keyboard.up(" "); await page.waitForFunction(() => !window.__transcribe.state().turbo && window.__late);
  const base = await burstOf(3); await page.evaluate(() => { if (window.__late.live) window.__late.fn(); }); // czas starego licznika minął w trakcie serii
  await page.keyboard.up(" "); await page.waitForFunction(() => !window.__transcribe.state().turbo);
  await page.keyboard.press("Backspace"); await page.waitForFunction(() => !window.__transcribe.state().undoVisible);
  ok("druga seria cofa się w całości mimo starego licznika", (await st()).done === base, { base, now: await st() });

  ok("bez błędów JS", !errors.length, errors);
  await browser.close();
}

run().catch((e) => failures.push(String(e.message).split("\n").slice(0, 3).join(" "))).then(() => {
  const label = `transcribe-undo (${ENGINE}${MOBILE ? ", telefon" : ""})`;
  if (failures.length) { console.log(`❌ ${label}`); failures.forEach((f) => console.log("  ✗ " + f)); process.exit(1); }
  console.log(`✅ ${label}: wszystko przeszło`);
});
