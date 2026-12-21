// Bramka CI dla Palety poleceń (⌘K / Ctrl+K): Chromium desktop, WebKit desktop, WebKit 390 px mobile.
import { spawnSync } from "node:child_process";

const runs = [
  { label: "chromium", env: { ...process.env } },
  { label: "webkit", env: { ...process.env, ENGINE: "webkit" } },
  { label: "webkit-390px", env: { ...process.env, ENGINE: "webkit", MOBILE: "1" } },
];

for (const r of runs) {
  const res = spawnSync("node", ["scripts/command-palette-playwright.js"], { stdio: "inherit", env: r.env });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
