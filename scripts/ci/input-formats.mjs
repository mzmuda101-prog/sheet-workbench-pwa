// Wpisywanie i formaty jak w Excelu: Chromium i WebKit (scripts/input-formats-playwright.js).
import { spawnSync } from "node:child_process";
const codes = ["chromium", "webkit"].map((ENGINE) => spawnSync("node", ["scripts/input-formats-playwright.js"], { stdio: "inherit", env: { ...process.env, ENGINE } }).status);
process.exit(codes.every((c) => c === 0) ? 0 : 1);
