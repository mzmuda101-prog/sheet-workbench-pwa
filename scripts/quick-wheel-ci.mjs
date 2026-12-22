// quick-wheel-ci.mjs — testy koła poleceń w bramce, podzielone na trzy kroki (scripts/ci/quick-wheel*.mjs).
//
// Zbiera scripts/quick-wheel*.js po nazwie, więc nowy test koła wchodzi do bramki bez zmian w scripts/ci/.
// W bramce tylko Chromium. Poza bramką (lecą w npm run test:wheel): WebKit, bo na Linuksie w CI zachowuje się inaczej niż
// Safari (np. podgląd wydruku), oraz testy dotyku (quick-wheel-touch-*), niestabilne czasowo na CI.
// Bez powtórki tutaj: robi ją raz scripts/check.sh i wtedy WYPISUJE krok jako niestabilny; druga, wewnętrzna, to ukrywała.
import { spawnSync } from "node:child_process";
import fs from "node:fs";

const SHARDS = 3;

/** Uruchom co trzeci test koła, zaczynając od `shard` (0–2), i zakończ proces wynikiem. */
export function runWheelShard(shard) {
  const all = fs.readdirSync("scripts").filter((f) => /^quick-wheel.*\.js$/.test(f) && !f.includes("touch")).sort();
  const files = all.filter((_, i) => i % SHARDS === shard);
  if (!files.length) {
    console.error("ci/quick-wheel: brak testów koła w scripts/");
    process.exit(1);
  }
  const failed = files.filter((f) => spawnSync("node", [`scripts/${f}`], { stdio: "inherit", env: { ...process.env, ENGINE: "chromium" } }).status !== 0);
  console.log(failed.length ? `ci/quick-wheel: ✗ PADŁO ${failed.join(", ")}` : `ci/quick-wheel ${shard + 1}/${SHARDS}: ${files.join(", ")} OK (Chromium)`);
  process.exit(failed.length ? 1 : 0);
}
