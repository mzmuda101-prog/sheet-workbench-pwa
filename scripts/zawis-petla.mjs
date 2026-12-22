// Diagnostyka 3: zimny start, na zmianę obecna aplikacja i ta sprzed dymków (81b6993); zawis = zwięzły opis na końcu.
import { spawn, spawnSync, execSync } from "node:child_process";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
const OLD = `${process.env.RUNNER_TEMP || "/tmp"}/stara`;
if (!existsSync(OLD)) { execSync(`git fetch -q --depth=1 origin 81b6993fe 2>/dev/null || git fetch -q origin main --depth=30`, { shell: "/bin/bash" }); execSync(`mkdir -p ${OLD} && git archive $(git rev-parse 81b6993 2>/dev/null || git rev-parse FETCH_HEAD) | tar -x -C ${OLD} && ln -s ${process.cwd()}/node_modules ${OLD}/node_modules && cp scripts/straz.cjs ${OLD}/scripts/ && cp scripts/stress-test-workbench.xlsx ${OLD}/scripts/`, { shell: "/bin/bash" }); }
const old = spawn("python3", ["scripts/test-server.py", "4391"], { cwd: OLD, stdio: "ignore" });
const hasOld = !existsSync(`${OLD}/app/toast-stack.js`);
const end = Date.now() + 9 * 60e3; const N = { nowa: 0, stara: 0 }; const Z = []; let tura = 0;
const PLIK = `${OLD}.json`; const by = existsSync(PLIK) ? JSON.parse(readFileSync(PLIK, "utf8")) : null;
if (by) { N.nowa = by.N.nowa; N.stara = by.N.stara; Z.push(...by.Z); }
const one = (kind) => new Promise((done) => {
  let out = "", err = "";
  const p = spawn("node", ["-r", "./scripts/straz.cjs", "scripts/ux-contract-playwright.js"], { cwd: kind === "stara" ? OLD : ".", env: { ...process.env, ...(kind === "stara" && { APP_URL: "http://127.0.0.1:4391/" }), DEBUG: "pw:api", LIMIT: "70", RATE: String(Math.random() < 0.25 ? 2 : 1) } });
  p.stdout.on("data", (d) => { out += d; }); p.stderr.on("data", (d) => { err += d; });
  const k = setTimeout(() => p.kill("SIGKILL"), 100e3);
  p.on("close", (c) => { clearTimeout(k); N[kind]++;
    if (c === 99 || c === null) Z.push(`ZAWIS ${kind}: OUT ${out.trim().split("\n").slice(-6).map((x) => x.slice(0, 700)).join(" // ")} API ${err.split("\n").filter((l) => l.includes("pw:api") && !l.includes("cdpSession")).slice(-6).map((l) => l.slice(11, 150)).join(" // ")}`); done(); });
});
while (Date.now() < end) { spawnSync("sudo", ["-n", "sh", "-c", "sync; echo 3 > /proc/sys/vm/drop_caches"]); const k = tura++ % 2 ? "stara" : "nowa"; await Promise.all([k, k, k, k].map(one)); }
old.kill(); writeFileSync(PLIK, JSON.stringify({ N, Z }));
console.log(`PODSUMOWANIE: nowa ${N.nowa}, stara ${N.stara} (na pewno bez modułu: ${hasOld}), zawisów nowa ${Z.filter((z) => z.startsWith("ZAWIS nowa")).length}, stara ${Z.filter((z) => z.startsWith("ZAWIS stara")).length}`);
for (const z of Z.slice(0, 3)) console.log(z);
process.exit(1);
