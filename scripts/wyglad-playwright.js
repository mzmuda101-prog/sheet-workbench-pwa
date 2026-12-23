// wyglad-playwright.js — nierówności, które widać gołym okiem, zmierzone (przegląd wyglądu 2026-12-23).
// Uruchom z serwerem na APP_URL; ENGINE=webkit — Safari.
const playwright = require("playwright");
require("./evaluate-reply.cjs");
const settled = require("./table-settled.js");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

const LONG = "Bardzo długi tekst komórki, który na pewno nie mieści się w swojej kolumnie i wystaje";

async function open(browser, viewport, touch, file = true) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport, hasTouch: touch, isMobile: touch });
  await context.addInitScript(() => { localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  await page.goto(APP_URL + "?sample=60", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  if (file) {
    await page.evaluate(() => document.getElementById("loadSampleBtn").click());
    await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await settled(page);
    await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  }
  return { context, page };
}
const rects = (page, sels) => page.evaluate((list) => list.map((s) => {
  const r = document.querySelector(s).getBoundingClientRect();
  return { l: r.left, r: r.right, t: r.top, b: r.bottom, w: r.width, h: r.height };
}), sels);
const near = (a, b, tol = 0.6) => Math.abs(a - b) <= tol;

(async () => {
  const browser = await playwright[ENGINE].launch();
  let bad = 0;
  const check = (name, ok, detail) => { if (!ok) bad++; console.log(`${ok ? "✓" : "✗"} [${ENGINE}] ${name}${ok ? "" : ` ${JSON.stringify(detail)}`}`); };

  for (const width of [390, 320]) {
    const { context, page } = await open(browser, { width, height: width === 390 ? 844 : 568 }, true);
    const [top, bottom, wrap, field, ask, more, foot, tabs] = await rects(page, ["#phTop", "#phBottom", ".table-wrap", "#quickSearchWrap", "#nlqOpenBtn", "#qsMoreBtn", "#heroSheetBtn", "#phTabBtn"]);
    check(`${width}: górny pasek i rząd poleceń od krawędzi do krawędzi`, top.l === 0 && top.t === 0 && near(top.r, width) && bottom.l === 0 && near(bottom.r, width) && near(bottom.b, page.viewportSize().height, 1), { top, bottom });
    check(`${width}: tabela ma równe boki`, near(wrap.l, width - wrap.r) && near(field.l, wrap.l), { wrap, field });
    check(`${width}: przyciski w „Szukaj” na środku pola`, [ask, more].every((b) => near(b.t - field.t, field.b - b.b) && b.t - field.t >= 2), { field, ask, more });
    check(`${width}: karty arkuszy nie stykają się z tabelą ani z poleceniami`, foot.t - wrap.b >= 3.5 && bottom.t - foot.b >= 3.5, { wrap, foot, bottom, tabs });

    await page.tap("#rbModeBtn");
    const [menu] = await rects(page, ["#rbModeMenu"]);
    check(`${width}: menu trybu ma odstęp z obu stron`, menu.l >= 7.5 && width - menu.r >= 7.5, menu);
    await page.keyboard.press("Escape");

    await page.tap("#nlqOpenBtn");
    await page.waitForFunction(() => document.getElementById("nlqBtn")?.getClientRects().length);
    const POP = "#quickSearchPopup";
    const out = await page.evaluate(() => {
      const box = document.querySelector(".quick-search-popup-box"), p = box.getBoundingClientRect();
      const rect = (s) => [...box.querySelectorAll(s)].map((e) => e.getBoundingClientRect());
      const wide = [...box.querySelectorAll("button, input, label, .nlq-row")].filter((e) => { const r = e.getBoundingClientRect(); return r.width && !e.closest(".smart-chips") && (r.left < p.left || r.right > p.right); }).map((e) => e.id || e.className);
      const rows = [rect(".nlq-row"), rect(".qs-field input"), rect("[role=radio]").slice(0, 2), rect("[role=radio]").slice(2), rect("#qsAllSheetsPopup, #quickSearchPopupColumnsBtn, .qs-operators-toggle"), rect("#quickSearchPopupBtn")];
      const nlq = document.getElementById("nlqInput"), ctx = document.createElement("canvas").getContext("2d");
      ctx.font = getComputedStyle(nlq).font;
      return {
        l: p.left, r: p.right, wide, hint: [ctx.measureText(nlq.placeholder).width, nlq.clientWidth],
        rows: rows.map((r) => ({ l: Math.min(...r.map((x) => x.left)), r: Math.max(...r.map((x) => x.right)), h: Math.min(...r.map((x) => x.height)), w: r.map((x) => x.width), t: r.map((x) => x.top) })),
        flags: rect(".qs-flag").map((r) => { const x = r.left + r.width / 2, y = r.top + r.height / 2, on = (d) => document.elementFromPoint(x, y + d)?.className.includes("qs-flag"); return { x, tall: on(-20) && on(20) }; }),
      };
    });
    check(`${width}: w oknie „Szukaj w tabeli” nic nie wystaje za okno ani za ekran`, out.l >= 0 && out.r <= width && !out.wide.length, out);
    check(`${width}: okno szukania — rzędy mają równe krawędzie, kafle równe szerokości i co najmniej 44 px`, out.rows.every((r) => near(r.l, out.rows[0].l) && near(r.r, out.rows[0].r) && r.h >= 43.5 && r.w.every((w) => near(w, r.w[0])) && r.t.every((t) => near(t, r.t[0]))), out.rows);
    check(`${width}: okno szukania — podpowiedź mieści się w polu`, out.hint[0] <= out.hint[1], out.hint);
    check(`${width}: znaczki ≠ = a… .* równo rozstawione, pole dotyku co najmniej 40 px`, out.flags.length === 4 && out.flags.every((f, i, a) => f.tall && (!i || near(f.x - a[i - 1].x, a[1].x - a[0].x))), out.flags);
    // podpisy pod znaczkami: mieszczą się w swoich 36 px, pole nie rośnie, a na tekst zostaje miejsce; czytnik ma pełne nazwy
    for (const lang of ["en", "pl"]) {
      await page.evaluate((l) => applyLanguage(l), lang);
      const caps = await page.evaluate(() => {
        const input = document.getElementById("quickSearchPopupInput"), c = getComputedStyle(input), ctx = document.createElement("canvas").getContext("2d");
        const text = (font, s) => { ctx.font = font; return ctx.measureText(s).width; };
        return {
          field: input.offsetHeight, room: input.clientWidth - parseFloat(c.paddingLeft) - parseFloat(c.paddingRight), need: text(c.font, input.placeholder),
          flags: [...document.querySelectorAll("#qsFlagsPopup .qs-flag")].map((b) => { const a = getComputedStyle(b, "::after"); return { short: b.dataset.short, shown: a.content.includes(b.dataset.short), w: text(a.font, b.dataset.short), box: b.clientWidth, name: b.getAttribute("aria-label") }; }),
        };
      });
      const names = { pl: ["Nie|Odwróć", "Równe|Dokładnie", "Start|Zaczyna się", "Wzór|Regex"], en: ["Not|Invert", "Equal|Exact", "Start|Starts with", "Regex|Regex"] }[lang];
      check(`${width} ${lang}: podpisy pod znaczkami mieszczą się, pole ma 44 px i miejsce na tekst`, caps.field === 44 && caps.room >= caps.need && caps.flags.every((f, i) => f.shown && f.w <= f.box && `${f.short}|${f.name}` === names[i]), caps);
    }
    // podpisy grup: widoczne, bliżej swojej grupy niż poprzedniej, i są jej nazwą dla czytnika
    for (const [role, name] of [["radiogroup", "Co zrobić z wynikami"], ["group", "Gdzie i jak szukać"]]) {
      const g = page.locator(POP).getByRole(role, { name, exact: true });
      const gap = await page.evaluate(([n]) => {
        const cap = [...document.querySelectorAll("#quickSearchPopup .qs-cap")].find((c) => c.textContent === n), r = cap.getBoundingClientRect();
        const tiles = [...document.querySelectorAll("#quickSearchPopup :is(.qs-field input, .seg-group button, .qs-where > :not(.qs-cap))")].map((e) => e.getBoundingClientRect());
        return [r.height, r.top - Math.max(...tiles.filter((t) => t.bottom <= r.top + 1).map((t) => t.bottom)), Math.min(...tiles.filter((t) => t.top >= r.bottom - 1).map((t) => t.top)) - r.bottom];
      }, [name]);
      check(`${width}: podpis „${name}” należy do swojej grupy`, await g.count() === 1 && gap[0] >= 12 && gap[1] > gap[2] && gap[2] >= 3, gap);
    }
    const high = await page.evaluate(() => document.querySelector(".quick-search-popup-box").offsetHeight);
    check(`${width}: okno szukania z podpisami urosło najwyżej o 28 px (było 398)`, high <= 426, high);
    // przytrzymanie pokazuje nazwę i nic nie włącza; stuknięcie zaraz potem działa (przycisk, znaczek, przełącznik w etykiecie)
    const hold = (sel, ms, real = 0) => page.evaluate(async ([s, wait, finger]) => {
      const el = document.querySelector(s), r = el.getBoundingClientRect(), hint = document.getElementById("cursorHint");
      const state = () => el.getAttribute("aria-pressed") ?? String(el.querySelector("input").checked);
      const fire = (type, at) => {
        const e = new PointerEvent(type, { bubbles: true, cancelable: true, pointerType: "touch", isPrimary: true, clientX: r.left + 9, clientY: r.top + 9 });
        if (at) Object.defineProperty(e, "timeStamp", { value: at });
        el.dispatchEvent(e);
        return e.timeStamp;
      };
      const before = state();
      const down = fire("pointerdown");
      await new Promise((done) => setTimeout(done, wait));
      const shown = hint.classList.contains("is-visible");
      fire("pointerup", finger && down + finger); // finger: palec leżał krócej, niż strona była zacięta
      el.click();
      return { shown, changed: state() !== before, left: hint.classList.contains("is-visible") };
    }, [sel, ms, real]);
    for (const sel of [`${POP} [data-qs-flag=equals]`, "#qsAllSheetsPopup", `${POP} .qs-operators-toggle`]) {
      const long = await hold(sel, 750), tap = await hold(sel, 60), back = await hold(sel, 60), jam = await hold(sel, 750, 80), undo = await hold(sel, 60);
      check(`${width}: ${sel} — przytrzymanie tylko pokazuje nazwę, stuknięcie włącza`, long.shown && !long.changed && !long.left && !tap.shown && tap.changed && back.changed, { long, tap, back });
      check(`${width}: ${sel} — krótkie stuknięcie działa, choć strona się zacięła`, jam.changed && undo.changed, { jam, undo });
    }
    // każdy znaczek i kafel po włączeniu wygląda inaczej niż wyłączony
    const same = [];
    for (const sel of [...["negate", "equals", "starts_with", "regex"].map((f) => `[data-qs-flag=${f}]`), ...["highlight", "cells", "filter-cells", "filter"].map((v) => `[role=radio][data-value=${v}]`), "#qsAllSheetsPopup", ".qs-operators-toggle"]) {
      const el = page.locator(`${POP} ${sel}`), style = () => el.evaluate((e) => { const c = getComputedStyle(e); return [c.borderColor, c.color, c.backgroundColor].join(); });
      const before = await style();
      await el.tap();
      await page.waitForTimeout(250);
      if (await style() === before) same.push(sel);
    }
    check(`${width}: każdy włączony znaczek i kafel się wyróżnia`, !same.length, same);
    check(`${width}: Operatory to nadal przełącznik z pełną nazwą`, await page.getByRole("switch", { name: "Operatory wyszukiwania" }).and(page.locator("#quickSearchPopupOperators")).isChecked());
    await page.setViewportSize({ width, height: 320 });
    const low = await page.evaluate(() => { const b = document.getElementById("quickSearchPopupBtn"); b.scrollIntoView({ block: "end" }); const r = b.getBoundingClientRect(); return [r.top, r.bottom, innerHeight]; });
    check(`${width}: przy klawiaturze (niskie okno) da się dojechać do „Szukaj”`, low[0] >= 0 && low[1] <= low[2], low);
    await page.setViewportSize({ width, height: width === 390 ? 844 : 568 });
    await page.keyboard.press("Escape");

    await page.tap("#appMenuBtn");
    const seg = await page.evaluate(() => [...document.querySelectorAll("#themeSeg .theme-seg-btn")].map((b) => [b.textContent, b.scrollWidth, b.clientWidth]));
    check(`${width}: napisy motywu mieszczą się w przyciskach`, seg.every(([, s, c]) => s <= c), seg);
    await page.keyboard.press("Escape");

    await page.tap("#phTabBtn");
    for (const id of ["an", "ai", "view"]) {
      await page.evaluate((t) => document.getElementById(`rbTab-${t}`).click(), id);
      const tiles = await page.evaluate((t) => [...document.querySelectorAll(`#rbPanel-${t} :is(.rb-btn, #reportBtn, #viewMenuBtn, #aiMenuItem)`)].filter((b) => b.getClientRects().length).map((b) => {
        const i = b.querySelector("svg, [aria-hidden]"), r = b.getBoundingClientRect();
        return { name: b.textContent.trim(), row: Math.round(r.top), icon: i && i.getClientRects().length ? i.getBoundingClientRect().top - r.top : null };
      }), id);
      check(`${width}: karta ${id} — każde polecenie ma ikonę u góry, w jednej linii`, tiles.length && tiles.every((x) => x.icon != null && near(x.icon, tiles[0].icon, 1)), tiles);
    }
    // rodzic nie ścina ramki paska powiększenia: albo nie przycina, albo ma proste rogi
    const cut = await page.evaluate(() => { const c = getComputedStyle(document.getElementById("rbCmds")); return { overflow: c.overflow, radius: c.borderBottomLeftRadius }; });
    check(`${width}: pasek powiększenia ma całe dolne rogi`, cut.overflow === "visible" && cut.radius === "0px", cut);
    await page.tap("#phSheetClose");

    await page.evaluate(() => openSheetPicker());
    for (const theme of ["light", "dark"]) {
      const thin = await page.evaluate((t) => {
        document.documentElement.dataset.theme = t;
        // okna, które powstają dopiero przy otwarciu, sprawdzamy na pustym elemencie z tą samą klasą
        return ["sheet-picker-sheet", "quick-search-popup-box", "modal-content", "modal-content app-dialog-box", "modal-content anon-content", "qwe-box", "cp-dialog", "vf-panel", "app-menu", "cell-menu", "toast", "loading-box", "file-ready", "empty-cell-paste", "cursor-hint-scaler"].map((c) => {
          const real = document.querySelector(`.${c.replace(" ", ".")}`);
          const el = real || document.body.appendChild(Object.assign(document.createElement("div"), { className: c }));
          const bg = getComputedStyle(el).backgroundColor;
          if (!real) el.remove();
          return [c, bg];
        }).filter(([, bg]) => !/^rgb\(/.test(bg));
      }, theme);
      check(`${width} ${theme}: okna na dotyku mają pełne tło`, !thin.length, thin);
    }
    await context.close();
  }

  // długi tekst znika na czas edycji, a wartość zostaje
  for (const [name, vp, touch] of [["telefon", { width: 390, height: 844 }, true], ["komputer", { width: 1440, height: 900 }, false]]) {
    const { context, page } = await open(browser, vp, touch);
    const cell = page.locator("#dataTable tbody td[data-col-index='1']").nth(3);
    const edit = async (text) => { await cell.dblclick(); await page.waitForSelector("input.cell-editor"); if (text) { await page.fill("input.cell-editor", text); await page.keyboard.press("Enter"); await settled(page); } };
    await edit(LONG);
    await edit();
    const look = await page.evaluate(() => { const i = document.querySelector("input.cell-editor"), f = (e) => getComputedStyle(e).webkitTextFillColor; return { cell: f(i.parentElement), input: f(i), ink: getComputedStyle(i).color, value: i.value }; });
    check(`${name}: przy edycji nie widać starego tekstu, a pole go pokazuje`, look.cell === "rgba(0, 0, 0, 0)" && look.input === look.ink && look.value === LONG, look);
    await page.keyboard.press("Escape");
    const after = await cell.evaluate((td) => [td.classList.contains("cell-editing"), td.textContent, getComputedStyle(td).webkitTextFillColor]);
    check(`${name}: po Esc tekst wraca bez zmian`, !after[0] && after[1].includes(LONG) && after[2] !== "rgba(0, 0, 0, 0)", after);
    if (!touch) {
      const [wrap, zoom, add, panel] = await rects(page, [".table-wrap", "#zoomGroup", "#addRowBtn", ".table-panel"]);
      check("komputer: dolny pasek ma 4 px odstępu u góry i u dołu", [zoom, add].every((x) => x.t - wrap.b >= 3.5 && panel.b - x.b >= 3.5), { wrap, zoom, add, panel });
    }
    await context.close();
  }

  for (const [name, vp, touch] of [["iPad pionowo", { width: 820, height: 1180 }, true], ["komputer", { width: 1440, height: 900 }, false]]) {
    const { context, page } = await open(browser, vp, touch, false);
    const free = await page.evaluate(() => { const b = document.getElementById("emptyOpenBtn"), r = b.getBoundingClientRect(); return b.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2)); });
    check(`${name}: na starcie nic nie zasłania „Otwórz plik…”`, free);
    await context.close();
  }
  await browser.close();
  process.exit(bad ? 1 : 0);
})().catch((e) => { console.log("✗", e.message); process.exit(1); });
