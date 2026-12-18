// Testy koła poleceń w bramce. scripts/check.sh uruchamia każdy plik z scripts/ci/, więc ten plik
// sam zbiera testy koła po nazwie (scripts/quick-wheel*.js): nowy test koła wchodzi do bramki bez zmian tutaj.
// W bramce tylko Chromium, po 2 naraz; to, co padnie, powtarza się raz pojedynczo.
// Poza bramką (lecą w npm run test:wheel): WebKit, bo na Linuksie w CI zachowuje się inaczej niż Safari
// (np. podgląd wydruku), oraz testy dotyku (quick-wheel-touch-*), niestabilne czasowo na CI.
import { spawn } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const files = fs.readdirSync(DIR).filter((f) => /^quick-wheel.*\.m?js$/.test(f) && !f.includes("touch")).sort();
if (!files.length) {
  console.error("ci/quick-wheel: brak testów koła w scripts/");
  process.exit(1);
}

const run = (f, quiet) =>
  new Promise((resolve) => {
    const out = [];
    const child = spawn(process.execPath, [path.join(DIR, f)], { env: { ...process.env, ENGINE: "chromium" } });
    for (const s of [child.stdout, child.stderr]) s.on("data", (d) => (quiet ? out.push(d) : process.stdout.write(d)));
    child.on("close", (code) => resolve({ ok: code === 0, log: Buffer.concat(out).toString() }));
  });

const results = new Map();
const queue = [...files];
await Promise.all(
  [0, 1].map(async () => {
    while (queue.length) {
      const f = queue.shift();
      results.set(f, await run(f, true));
    }
  }),
);

const failed = [];
for (const f of files) {
  if (results.get(f).ok) continue;
  console.log(`ci/quick-wheel: powtarzam pojedynczo ${f}; pierwsza porażka:`);
  console.log(results.get(f).log.split("\n").filter((l) => /FAIL|Error|Timeout|✗|❌/.test(l)).slice(0, 8).join("\n"));
  if ((await run(f, false)).ok) console.log(`ci/quick-wheel: NIESTABILNY ${f} (przeszedł za drugim razem)`);
  else failed.push(f);
}
console.log(failed.length ? `ci/quick-wheel: PADŁO ${failed.join(", ")}` : `ci/quick-wheel: ${files.length} testów OK (Chromium)`);
process.exit(failed.length ? 1 : 0);
