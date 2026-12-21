// Bramka CI: regresja znikającej tabeli (.vr-spacer) przy szybkim przewijaniu 563×33
// w WebKit (Safari) i Chromium przy zoomie 100% i 110% oraz brak zbędnego startu IronCalc na otwarciu.
import { spawnSync } from "node:child_process";

const runs = [
  { label: "chromium", env: { ...process.env } },
  { label: "webkit", env: { ...process.env, ENGINE: "webkit" } },
];

for (const r of runs) {
  const res = spawnSync("node", ["scripts/virt-scroll-blank-safari-playwright.js"], { stdio: "inherit", env: r.env });
  if ((res.status ?? 1) !== 0) process.exit(res.status ?? 1);
}
