// Bramka CI dla Etapu 1b (Wariant 1B): hybrydowy silnik formuł (JS + leniwy Worker WASM IronCalc)
// w Chromium, WebKit/Safari oraz w trybie offline PWA (Service Worker).
import { spawnSync } from "node:child_process";

const runs = [
  { label: "chromium", env: { ...process.env } },
  { label: "webkit", env: { ...process.env, ENGINE: "webkit" } },
  { label: "offline-pwa", env: { ...process.env, OFFLINE: "1" } },
];

for (const r of runs) {
  const res = spawnSync("node", ["scripts/formula-1b-ironcalc-playwright.js"], { stdio: "inherit", env: r.env });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
