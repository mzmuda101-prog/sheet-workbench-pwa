// Bramka: zapisany plik ma wyniki formuł z ekranu (oba tory zapisu) — Chromium, potem WebKit.
import { spawnSync } from "node:child_process";

for (const ENGINE of ["chromium", "webkit"]) {
  const res = spawnSync("node", ["scripts/save-formula-results-playwright.js"], { stdio: "inherit", env: { ...process.env, ENGINE } });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
