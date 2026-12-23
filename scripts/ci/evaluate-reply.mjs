// @ts-check
// Odpowiedź page.evaluate() nie ginie, gdy przeglądarka sprząta pamięć tuż po spełnieniu obietnicy (opis: scripts/evaluate-reply.cjs).
// Bez poprawki ginie tu kilka odpowiedzi na 100, na pustej stronie i bez kodu aplikacji. BEZ_POPRAWKI=1 pokazuje stan sprzed niej.
import { readdirSync, readFileSync } from "node:fs";
import pw from "playwright";
if (!process.env.BEZ_POPRAWKI) await import("../evaluate-reply.cjs");

let failed = 0;
const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "ok  " : "✗ "} ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
// scripts/check.sh puszcza testy wprost przez node, więc poprawkę wczytuje każdy plik, który bierze Playwrighta
const scripts = new URL("../", import.meta.url);
const without = readdirSync(scripts, { recursive: true, encoding: "utf8" }).filter((f) => /\.[cm]?js$/.test(f) && !/(^|\/)(node_modules|evaluate-reply\.cjs)/.test(f)).filter((f) => {
  const code = readFileSync(new URL(f, scripts), "utf8");
  return /(require\(|from |import\()\s*["']playwright["']/.test(code) && !/(require\(|import |import\()\s*["'][./]+\/evaluate-reply\.cjs["']/.test(code);
});
check("każdy test z Playwrightem wczytuje evaluate-reply.cjs", !without.length, without);

const browser = await pw.chromium.launch({ args: ["--js-flags=--gc-global --max-semi-space-size=1 --semi-space-growth-factor=1"] }); // sprzątanie częste i w środku pracy kodu
const page = await browser.newPage();
const message = (/** @type {Promise<unknown>} */ p) => p.then((v) => `wynik ${v}`, (e) => String(e.message));

// obietnica się spełnia, a praca puszczona tuż przed końcem dalej zużywa pamięć (jak odczyt metadanych po wczytaniu pliku)
const work = async (/** @type {number} */ n) => {
  await new Promise((r) => setTimeout(r, 0));
  (async () => { for (let k = 0; k < 30; k++) { Object.assign(window, { junk: Array.from({ length: 1500 }, (_, i) => ({ i, t: `x${i}` })) }); await null; } })();
  return n;
};
for (const [name, run] of /** @type {[string, (i: number) => Promise<unknown>][]} */ ([["funkcja", (i) => page.evaluate(work, i)], ["tekst", (i) => page.evaluate(`(${work})(${i})`)]])) {
  const lost = [];
  for (let i = 0; i < 200; i++) { const m = await message(run(i)); if (m !== `wynik ${i}`) lost.push(m); }
  check(`${name}: 200 odpowiedzi doszło`, !lost.length, { zgubione: lost.length, pierwsza: lost[0] });
}

// prawdziwe błędy dalej są błędami
check("odrzucona obietnica: treść błędu", /celowy/.test(await message(page.evaluate(async () => { throw new Error("celowy"); }))));
const cdp = await page.context().newCDPSession(page);
const abandoned = message(page.evaluate(() => new Promise(() => {})));
await page.evaluate(() => 1);
await cdp.send("HeapProfiler.collectGarbage");
const abandonedText = await Promise.race([abandoned, new Promise((r) => setTimeout(() => r("cisza"), 5000))]);
check("porzucona obietnica (czynność utknęła): dalej błąd", /Execution context was destroyed/.test(String(abandonedText)), abandonedText);
const reloaded = await message(page.evaluate(() => { location.reload(); return new Promise((r) => setTimeout(r, 5000)); }));
check("prawdziwe przeładowanie: dalej błąd", /Execution context was destroyed/.test(reloaded), reloaded);

await browser.close();
process.exit(failed ? 1 : 0);
