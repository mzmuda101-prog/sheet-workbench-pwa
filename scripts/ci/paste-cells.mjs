// Kopiowanie i wklejanie jak w Excelu: Chromium, WebKit i telefon 390×844 (scripts/paste-cells-playwright.js).
import { spawnSync } from "node:child_process";
const runs = [{ ENGINE: "chromium" }, { ENGINE: "webkit" }, { ENGINE: "webkit", MOBILE: "1" }];
const codes = runs.map((env) => spawnSync("node", ["scripts/paste-cells-playwright.js"], { stdio: "inherit", env: { ...process.env, ...env } }).status);
process.exit(codes.every((c) => c === 0) ? 0 : 1);
