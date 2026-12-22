// Diagnostyka 3: zimny start, na zmianę obecna aplikacja i ta sprzed dymków (81b6993); zawis = zwięzły opis na końcu.
import { spawn, spawnSync, execSync } from "node:child_process";
import { existsSync } from "node:fs";
const OLD = `${process.env.RUNNER_TEMP || "/tmp"}/stara`;
if (!existsSync(OLD)) { execSync(`git fetch -q --depth=1 origin 81b6993fe 2>/dev/null || git fetch -q origin main --depth=30`, { shell: "/bin/bash" }); execSync(`mkdir -p ${OLD} && git archive $(git rev-parse 81b6993 2>/dev/null || git rev-parse FETCH_HEAD) | tar -x -C ${OLD} && ln -s ${process.cwd()}/node_modules ${OLD}/node_modules && cp scripts/straz.cjs ${OLD}/scripts/ && cp scripts/stress-test-workbench.xlsx ${OLD}/scripts/`, { shell: "/bin/bash" }); }
const old = spawn("python3", ["scripts/test-server.py", "4391"], { cwd: OLD, stdio: "ignore" });
const hasOld = !existsSync(`${OLD}/app/toast-stack.js`);
const end = Date.now() + 9 * 60e3; const N = { nowa: 0, stara: 0 }; const Z = [];
const one = (kind) => new Promise((done) => {
  let out = "", err = "";
  const p = spawn("node", ["-r", "./scripts/straz.cjs", "scripts/ux-contract-playwright.js"], { cwd: kind === "stara" ? OLD : ".", env: { ...process.env, ...(kind === "stara" && { APP_URL: "http://127.0.0.1:4391/" }), DEBUG: "pw:api", LIMIT: "70", RATE: "1" } });
  p.stdout.on("data", (d) => { out += d; }); p.stderr.on("data", (d) => { err += d; });
  const k = setTimeout(() => p.kill("SIGKILL"), 100e3);
  p.on("close", (c) => { clearTimeout(k); N[kind]++;
    if (c === 99 || c === null) Z.push(`ZAWIS ${kind}: OUT ${out.trim().split("\n").slice(-6).map((x) => x.slice(0, 700)).join(" // ")} API ${err.split("\n").filter((l) => l.includes("pw:api") && !l.includes("cdpSession")).slice(-6).map((l) => l.slice(11, 150)).join(" // ")}`); done(); });
});
while (Date.now() < end) { spawnSync("sudo", ["-n", "sh", "-c", "sync; echo 3 > /proc/sys/vm/drop_caches"]); await Promise.all(["nowa", "stara", "nowa", "stara"].map(one)); }
old.kill();
console.log(`PODSUMOWANIE: nowa ${N.nowa}, stara ${N.stara} (na pewno bez modułu: ${hasOld}), zawisów ${Z.length}`);
for (const z of Z.slice(0, 3)) console.log(z);
process.exit(1);
