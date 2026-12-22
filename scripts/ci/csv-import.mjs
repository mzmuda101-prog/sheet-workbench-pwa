// Bramka CI dla importu CSV/TSV: Chromium desktop, WebKit desktop, WebKit 390 px.
import { spawnSync } from "node:child_process";

for (const extra of [{}, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]) {
  const res = spawnSync("node", ["scripts/csv-import-playwright.js"], { stdio: "inherit", env: { ...process.env, ...extra } });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
