// Filtry, szukanie i sumy mówią prawdę i nie znikają podczas pracy: Chromium, WebKit, WebKit 390 px.
import { spawnSync } from "node:child_process";

for (const extra of [{}, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }]) {
  const res = spawnSync("node", ["scripts/filter-truth-playwright.js"], { stdio: "inherit", env: { ...process.env, ...extra } });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
