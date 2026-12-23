// @ts-check
// drive.mjs — sterownik przeglądarki dla testerów AI Sheet Workbench (agent .claude/agents/tester-apki.md).
// Przeniesiony z Smart Kalkulatora (2026-12-11); na dotyku hold/drag idą jako pointerType "touch".
// Każdy tester ma WŁASNĄ przeglądarkę Playwright: proces w tle (tryb „serve”) trzyma stronę,
// a polecenia z terminala lecą przez lokalny HTTP. Wynik każdego polecenia: jeden JSON na stdout;
// błąd = kod ≠ 0 i { "error": "…" }.
//
//   node scripts/tester/drive.mjs start <imię> --device=iphone|iphone-landscape|ipad|desktop [--run=<przebieg>] [--theme=dark|light] [--engine=webkit|chromium]
//   look <imię>                     zrzut (piksele CSS) + elementy + stan apki + automatyczne checks
//   tap <imię> --el=<i> | --xy=x,y | "<tekst>" [--right]   (--right = prawy klik myszą)
//   hold <imię> --el=<i> | --xy=x,y | "<tekst>" [--ms=600]   przytrzymanie (menu komórki, dymki)
//   open-file <imię> <ścieżka .xlsx>   otwiera plik jak z okna wyboru (stuknij najpierw „Otwórz”, albo wprost)
//   type <imię> "<tekst>"   clear <imię>   key <imię> <Klawisz>
//   drag <imię> x1,y1 x2,y2 [--hold=ms]   scroll <imię> <dy> [--dx=N] [--xy=x,y]
//   paste <imię> --text=…   select <imię> --el=<i> "<opcja>"
//   rotate <imię>   offline <imię> on|off   reopen <imię>
//   text <imię>   feel <imię>   wait <imię> <ms≤5000>   errors <imię>   stop <imię>   stop-all
//
// Obciążenie: najwyżej MAX_TESTERS (domyślnie 6) przeglądarek naraz; serwer testera kończy się
// sam po 30 min bez poleceń.

import { spawn } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "..");
const BASE = path.join(ROOT, "output", "testerzy");
const SESS = path.join(BASE, ".sessions");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:7827/";
const MAX = Number(process.env.MAX_TESTERS || 6);
const IDLE_MS = 30 * 60 * 1000;

const DEVICES = {
  iphone: { engine: "webkit", viewport: { width: 390, height: 844 }, deviceScaleFactor: 3, isMobile: true, hasTouch: true },
  "iphone-landscape": { engine: "webkit", viewport: { width: 844, height: 390 }, deviceScaleFactor: 3, isMobile: true, hasTouch: true },
  ipad: { engine: "webkit", viewport: { width: 820, height: 1180 }, deviceScaleFactor: 2, isMobile: true, hasTouch: true },
  desktop: { engine: "chromium", viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, isMobile: false, hasTouch: false },
};

const out = (obj, code = 0) => { process.stdout.write(`${JSON.stringify(obj)}\n`, () => process.exit(code)); };
const fail = (msg) => out({ error: msg }, 1);
const sessFile = (name) => path.join(SESS, `${name}.json`);
const alive = (pid) => { try { process.kill(pid, 0); return true; } catch (_) { return false; } };
const flag = (args, k) => args.find((a) => a.startsWith(`--${k}=`))?.slice(k.length + 3);

function liveSessions() {
  if (!fs.existsSync(SESS)) return [];
  return fs.readdirSync(SESS).filter((f) => f.endsWith(".json")).flatMap((f) => {
    let s;
    try { s = JSON.parse(fs.readFileSync(path.join(SESS, f), "utf8")); } catch (_) { return []; }
    if (s && alive(s.pid)) return [s];
    fs.rmSync(path.join(SESS, f), { force: true });
    return [];
  });
}
function writeSession(name, data) {
  const tmp = `${sessFile(name)}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(data));
  fs.renameSync(tmp, sessFile(name));
}
async function killHard(s) {
  for (let i = 0; i < 25 && alive(s.pid); i++) await new Promise((r) => setTimeout(r, 200));
  if (alive(s.pid)) { try { process.kill(s.pid, "SIGKILL"); } catch (_) { /* już nie żyje */ } }
  fs.rmSync(sessFile(s.name), { force: true });
}

function post(port, body, timeout = 45000) {
  return new Promise((resolve, reject) => {
    const data = JSON.stringify(body);
    const req = http.request({
      host: "127.0.0.1",
      port,
      path: "/cmd",
      method: "POST",
      headers: { "content-type": "application/json", "content-length": Buffer.byteLength(data) },
      timeout,
    }, (res) => {
      let s = "";
      res.on("data", (c) => (s += c));
      res.on("end", () => { try { resolve(JSON.parse(s)); } catch (e) { reject(e); } });
    });
    req.on("timeout", () => req.destroy(new Error("brak odpowiedzi przeglądarki testera")));
    req.on("error", reject);
    req.end(data);
  });
}

// ---------------------------------------------------------------- klient
async function client(argv) {
  const [cmd, name, ...rest] = argv;
  if (cmd === "stop-all") {
    const all = liveSessions();
    await Promise.all(all.map((s) => post(s.port, { cmd: "stop" }, 3000).catch(() => {})));
    await Promise.all(all.map(killHard));
    return out({ stopped: all.map((s) => s.name) });
  }
  if (!cmd || !name) return fail("użycie: drive.mjs <polecenie> <imię> … (opis na górze pliku)");
  if (!/^[\w-]{1,40}$/.test(name)) return fail("imię: litery, cyfry, - i _");

  if (cmd === "start") {
    const device = flag(rest, "device") || "iphone";
    if (!DEVICES[device]) return fail(`nieznane urządzenie: ${device} (${Object.keys(DEVICES).join(", ")})`);
    const theme = flag(rest, "theme") || "";
    if (theme && theme !== "dark" && theme !== "light") return fail("--theme musi być dark albo light");
    const engineOverride = flag(rest, "engine") || "";
    if (engineOverride && engineOverride !== "webkit" && engineOverride !== "chromium") return fail("--engine musi być webkit albo chromium");
    const engine = engineOverride || DEVICES[device].engine;
    const d = new Date();
    const run = flag(rest, "run") || `${d.toISOString().slice(0, 10)}-${String(d.getHours()).padStart(2, "0")}${String(d.getMinutes()).padStart(2, "0")}`;
    if (!/^[\w-]{1,60}$/.test(run)) return fail("--run: litery, cyfry, - i _");
    const live = liveSessions();
    if (live.some((s) => s.name === name)) return fail(`tester ${name} już działa — najpierw stop ${name}`);
    if (live.length >= MAX) return fail(`działa już ${live.length} przeglądarek (limit ${MAX}) — zatrzymaj któregoś testera`);
    try {
      const r = await fetch(APP_URL, { signal: AbortSignal.timeout(5000) });
      if (!r.ok) throw new Error(String(r.status));
    } catch (_) { return fail(`apka nie odpowiada pod ${APP_URL} — uruchom: python3 scripts/test-server.py 7827`); }
    const dir = path.join(BASE, run, name);
    fs.mkdirSync(dir, { recursive: true });
    fs.mkdirSync(SESS, { recursive: true });
    try { fs.writeFileSync(sessFile(name), JSON.stringify({ name, pid: process.pid, ready: false }), { flag: "wx" }); } catch (_) { return fail(`tester ${name} już działa — najpierw stop ${name}`); }
    const log = fs.openSync(path.join(dir, "serve.log"), "a");
    const child = spawn(process.execPath, [fileURLToPath(import.meta.url), "serve", name, device, dir, theme, engine], { cwd: ROOT, detached: true, stdio: ["ignore", log, log] });
    child.unref();
    writeSession(name, { name, pid: child.pid, ready: false });
    for (let i = 0; i < 240; i++) {
      await new Promise((r) => setTimeout(r, 250));
      let s = null;
      try { s = JSON.parse(fs.readFileSync(sessFile(name), "utf8")); } catch (_) { /* w trakcie zapisu */ }
      if (s?.ready) return out({ name, device, engine, dir, port: s.port });
      if (!alive(/** @type {number} */ (child.pid))) break;
    }
    try { process.kill(/** @type {number} */ (child.pid), "SIGKILL"); } catch (_) { /* nie żyje */ }
    fs.rmSync(sessFile(name), { force: true });
    return fail(`przeglądarka nie wystartowała — zob. ${path.join(dir, "serve.log")}`);
  }

  const s = liveSessions().find((x) => x.name === name);
  if (!s) return fail(`tester ${name} nie działa — najpierw start ${name}`);
  if (cmd === "stop") {
    await post(s.port, { cmd: "stop" }, 3000).catch(() => {});
    await killHard(s);
    return out({ ok: true });
  }
  let res;
  try { res = await post(s.port, { cmd, args: rest }); } catch (e) { return fail(String(e.message || e)); }
  return out(res, res && res.error ? 1 : 0);
}

// ---------------------------------------------------------------- serwer testera
async function serve(name, device, dir, theme, engineArg) {
  const pw = await import("playwright");
  await import("../evaluate-reply.cjs");
  const spec = DEVICES[device];
  const { engine: defaultEngine, ...ctxOpts } = spec;
  const engine = engineArg || defaultEngine;
  const browser = await pw[engine].launch({ headless: true });
  const bye = async () => {
    setTimeout(() => process.exit(0), 5000).unref();
    await browser.close().catch(() => {});
    process.exit(0);
  };
  browser.on("disconnected", () => process.exit(1));

  const context = await browser.newContext({
    ...ctxOpts,
    serviceWorkers: "block",
    acceptDownloads: true,
    locale: "pl-PL",
    colorScheme: theme === "dark" ? "dark" : "light",
  });
  await context.addInitScript((initTheme) => {
    try {
      localStorage.setItem("introPlayed", "true");
      if (initTheme === "dark" || initTheme === "light") localStorage.setItem("excel-workbench-theme", initTheme);
    } catch (_) {}
    // Otwieranie zawsze przez <input type=file> (okno systemowe FSA jest niedostępne w trybie bez okna).
    try { delete /** @type {any} */ (Window.prototype).showOpenFilePicker; delete /** @type {any} */ (window).showOpenFilePicker; } catch (_) {}
    // Udawany zapis pliku (bez systemowego okna plików): trafia do pobranych testera.
    if ("showSaveFilePicker" in window) {
      window.showSaveFilePicker = async (opts) => {
        const fname = opts?.suggestedName || "skoroszyt.xlsx";
        const parts = [];
        return {
          kind: "file",
          name: fname,
          queryPermission: async () => "granted",
          requestPermission: async () => "granted",
          isSameEntry: async () => false,
          getFile: async () => new File(parts, fname),
          createWritable: async () => {
            parts.length = 0;
            return {
              write: async (c) => { parts.push(c && c.type === "write" ? c.data : c); },
              close: async () => {
                const a = document.createElement("a");
                a.href = URL.createObjectURL(new Blob(parts));
                a.download = fname;
                a.click();
              },
            };
          },
        };
      };
    }
  }, theme || "");

  let page = await context.newPage();
  const errors = [];
  const downloads = [];
  let chooser = null;
  let lastEls = [];
  let shotN = Math.max(0, ...fs.readdirSync(dir).map((f) => Number(/^shot-(\d+)\.png$/.exec(f)?.[1] || 0)));

  const attach = (pg) => {
    pg.on("pageerror", (e) => errors.push(`pageerror: ${e.message}`));
    pg.on("console", (m) => { if (m.type() === "error") errors.push(`console: ${m.text()}`); });
    pg.on("filechooser", (fc) => { chooser = fc; });
    pg.on("download", async (d) => {
      const dl = path.join(dir, "pobrane");
      fs.mkdirSync(dl, { recursive: true });
      let p = path.join(dl, d.suggestedFilename());
      for (let i = 2; fs.existsSync(p); i++) p = path.join(dl, d.suggestedFilename().replace(/(\.[^.]+)?$/, `-${i}$1`));
      try { await d.saveAs(p); downloads.push(p); } catch (e) { errors.push(`zapis pobranego pliku: ${e?.message || e}`); }
    });
  };
  const waitAppReady = async (pg) => {
    await pg.goto(APP_URL, { waitUntil: "load" });
    await pg.waitForFunction(() => {
      const sp = document.getElementById("heroSplash");
      return !sp || !sp.isConnected || sp.hidden || getComputedStyle(sp).display === "none" || Number(getComputedStyle(sp).opacity) < 0.05;
    }, { timeout: 6000 }).catch(() => {});
    await pg.waitForTimeout(200);
  };
  attach(page);
  await waitAppReady(page);

  const touch = spec.hasTouch;
  const tapAt = async (x, y) => (touch ? page.touchscreen.tap(x, y) : page.mouse.click(x, y));
  // Palec: Playwright ma tylko stuknięcie dotykiem; przytrzymanie i przeciąganie składamy z PointerEvent
  // (pointerType "touch") i TouchEvent, bo apki rozróżniają dotyk od myszy (menu po przytrzymaniu itp.).
  // Chromium: new Touch; WebKit: tylko document.createTouch + createTouchList. holdMs = postój przed ruchem.
  const fingerPath = (from, to, steps, gapMs, holdMs = 0) => page.evaluate(async ([f, t, n, gap, hold]) => {
    const target = document.elementFromPoint(f[0], f[1]);
    if (!target) return;
    const d = /** @type {any} */ (document);
    const touchList = (x, y) => {
      try {
        return [new Touch({ identifier: 31, target, clientX: x, clientY: y, pageX: x + scrollX, pageY: y + scrollY, screenX: x, screenY: y })];
      } catch (_) {
        return d.createTouchList(d.createTouch(window, target, 31, x + scrollX, y + scrollY, x, y));
      }
    };
    const fire = (kind, x, y) => {
      const last = kind === "end";
      target.dispatchEvent(new PointerEvent(kind === "start" ? "pointerdown" : last ? "pointerup" : "pointermove", { bubbles: true, cancelable: true, composed: true, pointerId: 31, pointerType: "touch", isPrimary: true, clientX: x, clientY: y, button: 0, buttons: last ? 0 : 1 }));
      try {
        const l = touchList(x, y);
        const none = Array.isArray(l) ? [] : d.createTouchList();
        target.dispatchEvent(new TouchEvent(`touch${kind}`, { bubbles: true, cancelable: true, composed: true, touches: last ? none : l, targetTouches: last ? none : l, changedTouches: l }));
      } catch (_) { /* brak TouchEvent — zostają same pointer */ }
    };
    fire("start", f[0], f[1]);
    if (hold) await new Promise((r) => setTimeout(r, hold));
    for (let i = 1; i <= n; i++) {
      await new Promise((r) => setTimeout(r, gap));
      if (f[0] !== t[0] || f[1] !== t[1]) fire("move", f[0] + (t[0] - f[0]) * i / n, f[1] + (t[1] - f[1]) * i / n);
    }
    fire("end", t[0], t[1]);
  }, [from, to, steps, gapMs, holdMs]);
  const xy = (s) => { const m = /^(-?\d+(?:\.\d+)?),(-?\d+(?:\.\d+)?)$/.exec(s || ""); return m ? [Number(m[1]), Number(m[2])] : null; };

  // Klucz aktualnego ekranu — odróżnia przełączenie zakładki/modala od niechcianego skoku layoutu.
  const readViewKey = () => page.evaluate(() => {
    const rb = document.querySelector(".rb-tab[aria-selected=true]")?.id || "";
    const sheet = document.querySelector("#sheetTabs .sheet-tab[aria-selected=true]")?.textContent || "";
    const file = document.getElementById("fileNameText")?.textContent || "";
    const side = document.documentElement.classList.contains("sidebar-open") ? "side" : "";
    const dlg = [...document.querySelectorAll("dialog[open], [role=dialog]:not([hidden]), [role=menu]:not([hidden])")]
      .filter((d) => d.getBoundingClientRect().height > 0).map((d) => d.id || d.className).join(",");
    return `${file}|${sheet}|${rb}|${side}|${dlg}`;
  }).catch(() => "");

  const commands = {
    async look() {
      await page.waitForTimeout(160);
      const shot = path.join(dir, `shot-${String(++shotN).padStart(3, "0")}.png`);
      await page.screenshot({ path: shot, scale: "css" });
      const info = await page.evaluate((isTouch) => {
        const sel = "button, a[href], input:not([type=hidden]), select, textarea, summary, label[for], [role=button], [role=menuitem], [role=menuitemcheckbox], [role=menuitemradio], [role=tab], [role=checkbox], [role=option], [role=switch], [contenteditable=true]";
        const vw = innerWidth, vh = innerHeight;
        const els = [];
        const tinyTargets = [];
        for (const el of document.querySelectorAll(sel)) {
          const r = el.getBoundingClientRect();
          if (r.width < 2 || r.height < 2 || r.bottom < 0 || r.right < 0 || r.top > vh || r.left > vw) continue;
          const st = getComputedStyle(el);
          if (st.visibility === "hidden" || Number(st.opacity) === 0 || st.pointerEvents === "none") continue;
          const cx = Math.min(vw - 1, Math.max(0, r.left + r.width / 2));
          const cy = Math.min(vh - 1, Math.max(0, r.top + r.height / 2));
          const hit = document.elementFromPoint(cx, cy);
          if (!hit || !(hit === el || el.contains(hit) || hit.contains(el))) continue;
          const raw = el.getAttribute("aria-label")
            || el.getAttribute("title")
            || (el.isContentEditable ? el.textContent : /** @type {HTMLElement} */ (el).innerText)
            || el.getAttribute("placeholder")
            || /** @type {HTMLInputElement} */ (el).value
            || "";
          const name = raw.replace(/\s+/g, " ").trim().slice(0, 64);
          const flags = [];
          if (el.getAttribute("aria-pressed") === "true" || el.classList.contains("is-active") || el.classList.contains("active")) flags.push("on");
          if (el.getAttribute("aria-expanded") === "true") flags.push("open");
          if (el.getAttribute("aria-checked") === "true" || (/** @type {HTMLInputElement} */ (el).checked === true)) flags.push("checked");
          if (/** @type {HTMLButtonElement} */ (el).disabled) flags.push("disabled");
          const item = {
            role: el.getAttribute("role") || el.tagName.toLowerCase(),
            name,
            ...(el.id ? { id: el.id } : {}),
            ...(flags.length ? { state: flags.join(",") } : {}),
            x: Math.round(cx),
            y: Math.round(cy),
            w: Math.round(r.width),
            h: Math.round(r.height),
            el,
          };
          els.push(item);
          if (isTouch && (el.tagName === "BUTTON" || el.getAttribute("role") === "button" || el.getAttribute("role") === "tab") && (r.width < 36 || r.height < 36)) {
            const after = getComputedStyle(el, "::after");
            const hasExpandedHit = after && after.content !== "none" && after.position === "absolute";
            if (!hasExpandedHit && tinyTargets.length < 5) {
              tinyTargets.push({ name: name || el.id || el.className.slice(0, 24), w: Math.round(r.width), h: Math.round(r.height) });
            }
          }
        }

        // Najwyższe otwarte okno/dialog/menu — wtedy lista elementów pokazuje tylko jego zawartość.
        const dialogCandidates = [...document.querySelectorAll("dialog[open], [role=dialog]:not([hidden]):not([aria-hidden=true]), [role=alertdialog]:not([hidden]):not([aria-hidden=true]), [role=menu]:not([hidden]):not([aria-hidden=true])")];
        const dlg = dialogCandidates.reverse().find((d) => {
          const r = d.getBoundingClientRect();
          if (r.height <= 0 || r.width <= 0) return false;
          const h = document.elementFromPoint(Math.min(vw - 1, Math.max(0, r.left + r.width / 2)), Math.min(vh - 1, Math.max(0, r.top + r.height / 2)));
          return !!h && d.contains(h);
        });

        // Na telefonie Notatnik to ekran nad #bottomNav (i ewentualnym #toolsSheet) — nie chowaj
        // przycisków dolnego paska z listy elementów, skoro użytkownik normalnie je widzi i klika.
        const list = (dlg ? els.filter((e) => dlg.contains(e.el)) : els).slice(0, 140).map(({ el, ...e }) => e);

        // Automatyczne czujniki uciętych etykiet/przycisków i poziomego przepełnienia.
        const overflowX = Math.max(0, Math.round(document.documentElement.scrollWidth - vw));
        const clipped = [];
        for (const el of document.querySelectorAll("button, [role=tab], [role=menuitem], summary, label, .rb-tile b, .rb-tile small, h2, h3")) {
          const r = el.getBoundingClientRect();
          if (r.width < 10 || r.height < 10 || r.bottom < 0 || r.top > vh || r.right < 0 || r.left > vw) continue;
          const st = getComputedStyle(el);
          if (st.visibility === "hidden" || Number(st.opacity) === 0 || st.pointerEvents === "none" || st.textOverflow === "ellipsis") continue;
          if (/(auto|scroll)/.test(st.overflowX) || el.closest("#dataTable")) continue;
          const cx = Math.min(vw - 1, Math.max(0, r.left + r.width / 2));
          const cy = Math.min(vh - 1, Math.max(0, r.top + r.height / 2));
          const hit = document.elementFromPoint(cx, cy);
          if (!hit || !(hit === el || el.contains(hit) || hit.contains(el))) continue;
          // niewidoczny obszar dotyku (::after 44 px) poszerza scrollWidth — wtedy mierzymy sam tekst
          const af = getComputedStyle(el, "::after");
          let contentW = el.scrollWidth;
          if (af.content !== "none" && af.position === "absolute") {
            const rg = document.createRange();
            rg.selectNodeContents(el);
            contentW = rg.getBoundingClientRect().width;
          }
          if (contentW > el.clientWidth + 4 && clipped.length < 5) {
            const label = (/** @type {HTMLElement} */ (el).innerText || el.getAttribute("aria-label") || "").replace(/\s+/g, " ").trim().slice(0, 40);
            if (label) clipped.push({ label, scrollW: Math.round(contentW), clientW: Math.round(el.clientWidth) });
          }
        }

        // Kompaktowy stan Sheet Workbench.
        const val = (id) => /** @type {HTMLInputElement | null} */ (document.getElementById(id))?.value || "";
        const txt = (q) => (document.querySelector(q)?.textContent || "").replace(/\s+/g, " ").trim();
        const app = {
          file: txt("#fileNameText").slice(0, 60),
          sheet: txt("#sheetTabs .sheet-tab[aria-selected=true]").slice(0, 40),
          cell: val("nameBox").slice(0, 20),
          formula: val("formulaInput").slice(0, 120),
          ...(document.getElementById("ribbon")?.hidden ? {} : { ribbonTab: txt(".rb-tab[aria-selected=true]") }),
          sidebarOpen: document.documentElement.classList.contains("sidebar-open"),
          theme: document.documentElement.getAttribute("data-theme") || "light",
          tableVisible: !document.getElementById("tableWrap")?.classList.contains("hidden"),
          ...(document.activeElement && document.activeElement !== document.body
            ? { focus: (document.activeElement.id || document.activeElement.tagName.toLowerCase()).slice(0, 30) } : {}),
        };

        const checks = {};
        if (overflowX > 1) checks.overflowX = overflowX;
        if (clipped.length) checks.clipped = clipped;
        if (tinyTargets.length) checks.tinyTargets = tinyTargets;

        return {
          app,
          dialog: dlg ? (dlg.getAttribute("aria-label") || dlg.querySelector("h1,h2,h3")?.textContent || dlg.id || "okno").replace(/\s+/g, " ").trim().slice(0, 60) : null,
          ...(Object.keys(checks).length ? { checks } : {}),
          elements: list,
          viewport: { width: vw, height: vh },
        };
      }, touch);
      lastEls = info.elements;
      return { shot, ...info, elements: info.elements.map((e, i) => ({ i, ...e })), downloads: [...downloads], ...(chooser ? { fileChooserOpen: true } : {}) };
    },

    async resolveTarget(args) {
      const el = flag(args, "el"), p = xy(flag(args, "xy"));
      if (el != null) {
        const e = lastEls[Number(el)];
        return e ? { at: [e.x, e.y] } : { error: `brak elementu ${el} w ostatnim look (jest ${lastEls.length})` };
      }
      if (p) return { at: p };
      const text = args.filter((a) => !a.startsWith("--")).join(" ").trim();
      if (!text) return { error: "podaj --el=, --xy= albo tekst" };
      const cur = (await commands.look()).elements;
      const low = text.toLowerCase();
      let hits = cur.filter((e) => e.name.toLowerCase() === low);
      if (!hits.length) hits = cur.filter((e) => e.name.toLowerCase().includes(low));
      if (!hits.length) return { error: `nie widzę „${text}” na ekranie`, visible: cur.slice(0, 40).map((e) => `${e.i}: ${e.name}`) };
      if (hits.length > 1) return { error: `„${text}” pasuje do ${hits.length} elementów — użyj --el=`, candidates: hits.map((e) => `${e.i}: ${e.role} „${e.name}” @${e.x},${e.y}`) };
      return { at: [hits[0].x, hits[0].y] };
    },

    async tap(args, at) {
      const r = at ? { at } : await commands.resolveTarget(args);
      if (r.error) return r;
      if (args.includes("--right")) await page.mouse.click(r.at[0], r.at[1], { button: "right" });
      else await tapAt(r.at[0], r.at[1]);
      await page.waitForTimeout(220);
      return { ok: true };
    },

    async hold(args, at) {
      const ms = Math.min(2000, Math.max(250, Number(flag(args, "ms")) || 600));
      const r = at ? { at } : await commands.resolveTarget(args);
      if (r.error) return r;
      if (touch) await fingerPath(r.at, r.at, 1, ms);
      else {
        await page.mouse.move(r.at[0], r.at[1]);
        await page.mouse.down();
        await page.waitForTimeout(ms);
        await page.mouse.up();
      }
      await page.waitForTimeout(220);
      return { ok: true, heldMs: ms };
    },

    async type(args) {
      await page.keyboard.type(args.join(" "), { delay: 15 });
      await page.waitForTimeout(120);
      return { ok: true };
    },

    async clear() {
      const cleared = await page.evaluate(() => {
        const ae = document.activeElement;
        if (!ae || (ae.tagName !== "INPUT" && ae.tagName !== "TEXTAREA")) return false;
        const inp = /** @type {HTMLInputElement | HTMLTextAreaElement} */ (ae);
        inp.value = "";
        inp.dispatchEvent(new Event("input", { bubbles: true }));
        inp.dispatchEvent(new Event("change", { bubbles: true }));
        return true;
      });
      if (!cleared) {
        await page.keyboard.press(process.platform === "darwin" ? "Meta+a" : "Control+a");
        await page.keyboard.press("Backspace");
      }
      await page.waitForTimeout(120);
      return { ok: true };
    },

    async key(args) {
      await page.keyboard.press(args[0]);
      await page.waitForTimeout(180);
      return { ok: true };
    },

    async drag(args) {
      const a = xy(args[0]), b = xy(args[1]);
      if (!a || !b) return { error: "drag x1,y1 x2,y2 [--hold=ms]" };
      const holdMs = Math.min(2000, Math.max(0, Number(flag(args, "hold")) || 0));
      if (touch) await fingerPath(a, b, 8, 60, holdMs);
      else {
        await page.mouse.move(a[0], a[1]);
        await page.mouse.down();
        await page.mouse.move(b[0], b[1], { steps: 12 });
        await page.mouse.up();
      }
      await page.waitForTimeout(180);
      return { ok: true };
    },

    async scroll(args) {
      const dy = Number(args.find((a) => !a.startsWith("--"))) || 0;
      const dx = Number(flag(args, "dx")) || 0;
      const vp = page.viewportSize() || { width: 400, height: 800 };
      const p = xy(flag(args, "xy")) || [vp.width / 2, vp.height / 2];
      const run = (mode) => page.evaluate(([x, y, dx, dy, mode]) => {
        const find = (horiz) => {
          let el = document.elementFromPoint(x, y);
          while (el && el !== document.documentElement) {
            const st = getComputedStyle(el);
            const ok = horiz
              ? /(auto|scroll)/.test(st.overflowX) && el.scrollWidth > el.clientWidth + 1
              : /(auto|scroll)/.test(st.overflowY) && el.scrollHeight > el.clientHeight + 1;
            if (ok) return el;
            el = el.parentElement;
          }
          return document.scrollingElement || document.documentElement;
        };
        const v = find(false), h = find(true);
        if (mode === "do") { if (dy) v.scrollBy({ top: dy }); if (dx) h.scrollBy({ left: dx }); }
        return [v.scrollTop, h.scrollLeft];
      }, [p[0], p[1], dx, dy, mode]);
      const before = await run("read");
      if (touch) await run("do");
      else { await page.mouse.move(p[0], p[1]); await page.mouse.wheel(dx, dy); }
      await page.waitForTimeout(300);
      const after = await run("read");
      return { ok: true, moved: Math.round(after[0] - before[0]), movedX: Math.round(after[1] - before[1]) };
    },

    async paste(args) {
      const text = flag(args, "text");
      if (text == null) return { error: "paste --text=…" };
      const ok = await page.evaluate((txt) => {
        const ae = document.activeElement;
        if (!ae || ae === document.body) return false;
        const dt = new DataTransfer();
        dt.setData("text/plain", txt);
        // Jak w przeglądarce: najpierw zdarzenie „paste”, tekst wpada do pola dopiero, gdy aplikacja go nie przejęła.
        const free = ae.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
        if (free && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA")) {
          const inp = /** @type {HTMLInputElement | HTMLTextAreaElement} */ (ae);
          const s = inp.selectionStart ?? inp.value.length;
          const e = inp.selectionEnd ?? inp.value.length;
          inp.setRangeText(txt, s, e, "end");
          inp.dispatchEvent(new Event("input", { bubbles: true }));
        }
        return true;
      }, text);
      await page.waitForTimeout(250);
      return ok ? { ok: true } : { error: "brak kursora — najpierw stuknij w pole tekstowe" };
    },

    async "open-file"(args) {
      const rel = args.filter((a) => !a.startsWith("--")).join(" ").trim();
      const f = path.resolve(ROOT, rel);
      if (!rel || !fs.existsSync(f)) return { error: `brak pliku: ${rel}` };
      if (chooser) { const c = chooser; chooser = null; await c.setFiles(f); } else await page.setInputFiles("#fileInput", f);
      await page.waitForFunction(() => !document.getElementById("tableWrap")?.classList.contains("hidden"), { timeout: 15000 }).catch(() => {});
      await page.waitForTimeout(400);
      return { ok: true, file: path.basename(f) };
    },

    async select(args) {
      const el = flag(args, "el"), label = args.filter((a) => !a.startsWith("--")).join(" ").trim();
      const e = lastEls[Number(el)];
      if (!e || e.role !== "select") return { error: "select --el=<i> wskazuje element „select” z ostatniego look" };
      const handle = await page.evaluateHandle(([x, y]) => document.elementFromPoint(x, y)?.closest("select"), [e.x, e.y]);
      const sel = handle.asElement();
      if (!sel) return { error: "nie widzę tej listy w tym miejscu — zrób look" };
      const options = await sel.evaluate((s) => [.../** @type {HTMLSelectElement} */ (s).options].map((o) => o.label || o.text));
      const match = options.find((o) => o === label) || options.find((o) => o.toLowerCase().includes(label.toLowerCase()));
      if (!match) return { error: `brak opcji „${label}”`, options: options.slice(0, 60) };
      await sel.selectOption({ label: match });
      await page.waitForTimeout(180);
      return { ok: true, selected: match };
    },

    async rotate() {
      const vp = page.viewportSize();
      if (!vp) return { error: "brak viewportSize" };
      const next = { width: vp.height, height: vp.width };
      await page.setViewportSize(next);
      await page.waitForTimeout(300);
      return { ok: true, viewport: next };
    },

    async offline(args) {
      const mode = String(args[0] || "").toLowerCase();
      if (mode !== "on" && mode !== "off") return { error: "offline on | off" };
      await context.setOffline(mode === "on");
      return { ok: true, offline: mode === "on" };
    },

    async reopen() {
      await page.close().catch(() => {});
      page = await context.newPage();
      attach(page);
      await waitAppReady(page);
      chooser = null;
      lastEls = [];
      return { ok: true };
    },

    async text() {
      return page.evaluate(() => {
        const clean = (t) => String(t || "").replace(/\s+/g, " ").trim();
        const vh = innerHeight;
        const grid = [];
        for (const tr of document.querySelectorAll("#dataTable tr")) {
          const r = tr.getBoundingClientRect();
          if (r.bottom < 0 || r.top > vh || r.height < 2) continue;
          const cells = [...tr.children].map((c) => clean(c.textContent).slice(0, 40));
          if (cells.some(Boolean)) grid.push(cells.join(" | "));
          if (grid.length >= 40) break;
        }
        const dlg = document.querySelector("dialog[open], [role=dialog]:not([hidden])");
        return {
          file: clean(document.getElementById("fileNameText")?.textContent),
          cell: /** @type {HTMLInputElement | null} */ (document.getElementById("nameBox"))?.value || "",
          formula: /** @type {HTMLInputElement | null} */ (document.getElementById("formulaInput"))?.value || "",
          grid,
          ...(dlg ? { dialog: clean(dlg.textContent).slice(0, 1500) } : {}),
        };
      });
    },

    async eval(args) {
      const value = await page.evaluate((src) => Promise.resolve((0, eval)(src)).then((v) => { try { return JSON.parse(JSON.stringify(v ?? null)); } catch (_) { return String(v); } }), args.join(" "));
      return { value };
    },

    async wait(args) { await page.waitForTimeout(Math.min(5000, Math.max(0, Number(args[0]) || 1000))); return { ok: true }; },
    async errors() { const e = errors.splice(0); return { errors: e }; },
    async stop() { setTimeout(bye, 50); return { ok: true }; },
  };

  // ---- odczucie: każda czynność mierzona.
  // Ulepszenie: jeśli zmienił się widok (zakładka/modal), nie zliczamy tego jako niechciany skok (jumpPx).
  // Zrzuty do porównania ukrywają dymki (znikający stary dymek nie może udawać reakcji), więc NOWY
  // dymek liczymy osobno — inaczej „Skopiowano…” po Kopiuj wyglądało na martwe stuknięcie (2026-12-11).
  const toastSig = () => page.evaluate(() => [...document.querySelectorAll(".toast, #toast")]
    .filter((e) => e.getBoundingClientRect().height > 0).map((e) => (e.textContent || "").trim()).join("|")).catch(() => "");
  const CMP_SHOT = { scale: /** @type {"css"} */ ("css"), caret: /** @type {"hide"} */ ("hide"), style: ".toast, #toast, .cursor-hint{visibility:hidden!important}" };
  const MEASURED = new Set(["tap", "hold", "type", "clear", "key", "paste", "drag", "scroll", "open-file"]);
  const feelLog = path.join(dir, "feel.jsonl");
  const feelBefore = () => page.evaluate(() => {
    const st = { t0: performance.now(), first: /** @type {number|null} */ (null), sel: false };
    const mark = () => { if (st.first == null) st.first = performance.now(); };
    const selMark = () => { st.sel = true; mark(); };
    const mo = new MutationObserver(mark);
    mo.observe(document, { subtree: true, childList: true, attributes: true, characterData: true });
    document.addEventListener("selectionchange", selMark, true);
    addEventListener("scroll", mark, true);
    const el = document.elementFromPoint(innerWidth / 2, innerHeight / 2);
    /** @type {any} */ (window).__swbFeel = { st, mo, mark, selMark, el, top: el ? el.getBoundingClientRect().top : null };
  }).catch(() => {});
  const feelAfter = async (cmd, viewChanged) => {
    await page.waitForTimeout(450);
    return page.evaluate(([cmd, viewChanged]) => {
      const f = /** @type {any} */ (window).__swbFeel;
      if (!f) return null;
      f.mo.disconnect();
      document.removeEventListener("selectionchange", f.selMark, true);
      removeEventListener("scroll", f.mark, true);
      delete /** @type {any} */ (window).__swbFeel;
      const reactMs = f.st.first == null ? null : Math.max(0, Math.round(f.st.first - f.st.t0));
      let jumpPx = 0;
      if (!viewChanged && (cmd === "tap" || cmd === "type" || cmd === "hold") && f.el && f.el.isConnected && f.top != null) {
        const d = Math.round(f.el.getBoundingClientRect().top - f.top);
        if (Math.abs(d) > 80) jumpPx = d;
      }
      return { reactMs, dead: reactMs == null, jumpPx, selMoved: f.st.sel, ...(viewChanged ? { viewChanged: true } : {}) };
    }, /** @type {[string, boolean]} */ ([cmd, viewChanged])).catch(() => ({ reactMs: null, dead: false, jumpPx: 0, reloaded: true }));
  };
  commands.feel = async () => {
    const rows = fs.existsSync(feelLog) ? fs.readFileSync(feelLog, "utf8").trim().split("\n").filter(Boolean).map((l) => JSON.parse(l)) : [];
    const react = rows.map((r) => r.reactMs).filter((v) => typeof v === "number").sort((a, b) => a - b);
    const q = (p) => (react.length ? react[Math.min(react.length - 1, Math.floor(p * react.length))] : null);
    return {
      actions: rows.length,
      dead: rows.filter((r) => r.dead).length,
      deadExamples: rows.filter((r) => r.dead).slice(-5).map((r) => `${r.cmd} ${r.args.join(" ")}`.slice(0, 80)),
      reactMedianMs: q(0.5),
      reactP90Ms: q(0.9),
      slow: rows.filter((r) => typeof r.reactMs === "number" && r.reactMs > 300).length,
      jumps: rows.filter((r) => r.jumpPx).length,
    };
  };

  let idle = setTimeout(() => commands.stop(), IDLE_MS);
  const handle = async (body) => {
    clearTimeout(idle);
    idle = setTimeout(() => commands.stop(), IDLE_MS);
    let result;
    try {
      const { cmd, args = [] } = JSON.parse(body || "{}");
      const fn = commands[cmd];
      if (!fn) result = { error: `nieznane polecenie: ${cmd}` };
      else if (MEASURED.has(cmd)) {
        let at = null;
        if (cmd === "tap" || cmd === "hold") {
          const r = await commands.resolveTarget(args);
          if (r.error) return r;
          at = r.at;
        }
        const chooserBefore = chooser;
        const viewBefore = await readViewKey();
        const shot0 = await page.screenshot(CMP_SHOT).catch(() => null);
        const toast0 = await toastSig();
        await feelBefore();
        result = await fn(args, at);
        const viewAfter = await readViewKey();
        const feel = await feelAfter(cmd, viewBefore !== viewAfter);
        if (feel && shot0) {
          const shot1 = await page.screenshot(CMP_SHOT).catch(() => null);
          feel.dead = !!shot1 && shot0.equals(shot1) && !feel.selMoved && chooser === chooserBefore && viewBefore === viewAfter && (await toastSig()) === toast0;
          if (feel.dead) feel.reactMs = null;
        }
        if (feel) delete feel.selMoved;
        if (!result.error && feel) {
          result.feel = feel;
          fs.appendFileSync(feelLog, `${JSON.stringify({ t: Date.now(), cmd, args, ...feel })}\n`);
        }
      } else result = await fn(args);
    } catch (e) { result = { error: String(e?.message || e) }; }
    return result;
  };

  let chain = Promise.resolve();
  const server = http.createServer((req, res) => {
    let body = "";
    req.on("data", (c) => (body += c));
    req.on("end", () => {
      chain = chain.then(() => handle(body)).then((result) => {
        res.writeHead(200, { "content-type": "application/json" });
        res.end(JSON.stringify(result));
      });
    });
  });
  server.listen(0, "127.0.0.1", () => {
    const addr = server.address();
    const port = typeof addr === "object" && addr ? addr.port : 0;
    writeSession(name, { name, device, dir, port, pid: process.pid, ready: true });
  });
  process.on("SIGTERM", bye);
  process.on("SIGINT", bye);
}

const argv = process.argv.slice(2);
if (argv[0] === "serve") serve(argv[1], argv[2], argv[3], argv[4], argv[5]).catch((e) => { console.error(e); fs.rmSync(sessFile(argv[1]), { force: true }); process.exit(1); });
else client(argv);
