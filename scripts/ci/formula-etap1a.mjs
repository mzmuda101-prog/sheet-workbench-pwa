// Etap 1a silnika formuł (Wariant 1B): 3 poprawki parsera, 7 nowych funkcji JS, słownik 498 funkcji PL<->EN.
import { spawnSync } from "node:child_process";
const r = spawnSync("node", ["scripts/formula-etap1a-test.mjs"], { stdio: "inherit", env: process.env });
process.exit(r.status ?? 1);
