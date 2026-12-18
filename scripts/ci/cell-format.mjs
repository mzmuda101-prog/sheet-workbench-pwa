// cell-format (format waluty zł itd.) — wcześniej poza bramką, bo padał tylko na Ubuntu.
import { spawnSync } from "node:child_process";
const r = spawnSync("node", ["scripts/cell-format-playwright.js"], { stdio: "inherit", env: process.env });
process.exit(r.status ?? 1);
