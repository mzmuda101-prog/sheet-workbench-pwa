// ux-contract w WebKit (Safari) — wcześniej poza bramką, bo padał tylko na Ubuntu.
import { spawnSync } from "node:child_process";
const r = spawnSync("node", ["scripts/ux-contract-playwright.js"], { stdio: "inherit", env: { ...process.env, ENGINE: "webkit" } });
process.exit(r.status ?? 1);
