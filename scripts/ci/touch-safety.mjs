// Bezpieczny dotyk na iPhonie i iPadzie: Chromium i WebKit (scripts/touch-safety-playwright.js).
import { spawnSync } from "node:child_process";
const codes = ["chromium", "webkit"].map((ENGINE) => spawnSync("node", ["scripts/touch-safety-playwright.js"], { stdio: "inherit", env: { ...process.env, ENGINE } }).status);
process.exit(codes.every((c) => c === 0) ? 0 : 1);
