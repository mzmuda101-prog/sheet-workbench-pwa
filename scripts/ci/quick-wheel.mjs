// Testy koła poleceń w bramce. scripts/check.sh uruchamia każdy plik z scripts/ci/, więc ten plik
// sam zbiera testy koła po nazwie (scripts/quick-wheel*.js): nowy test koła wchodzi do bramki bez zmian tutaj.
// Testy przeglądarkowe lecą w Chromium i WebKit; to, co padnie, powtarza się raz pojedynczo.
// Poza bramką: testy dotyku (quick-wheel-touch-*), bo na CI są niestabilne czasowo; lecą w npm run test:wheel.
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const files = fs.readdirSync(DIR).filter((f) => /^quick-wheel.*\.m?js$/.test(f) && !f.includes("touch")).sort();
if (!files.length) {
  console.error("ci/quick-wheel: brak testów koła w scripts/");
  process.exit(1);
}
const runs = files.flatMap((f) => (f.includes("playwright") ? ["chromium", "webkit"].map((ENGINE) => ({ f, ENGINE })) : [{ f }]));
const once = ({ f, ENGINE }) =>
  spawnSync(process.execPath, [path.join(DIR, f)], { stdio: "inherit", env: ENGINE ? { ...process.env, ENGINE } : process.env }).status === 0;

const failed = [];
for (const run of runs) {
  const label = run.ENGINE ? `${run.f} (${run.ENGINE})` : run.f;
  if (once(run)) continue;
  console.log(`ci/quick-wheel: powtarzam ${label}`);
  if (once(run)) console.log(`ci/quick-wheel: NIESTABILNY ${label} (przeszedł za drugim razem)`);
  else failed.push(label);
}
console.log(failed.length ? `ci/quick-wheel: PADŁO ${failed.join(", ")}` : `ci/quick-wheel: ${runs.length} przebiegów OK`);
process.exit(failed.length ? 1 : 0);
