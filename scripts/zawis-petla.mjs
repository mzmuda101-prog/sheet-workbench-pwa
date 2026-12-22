// Diagnostyka 2: zimny start (pusta pamięć podręczna dysku) i cztery ux-contract naraz.
import { spawn, spawnSync } from "node:child_process";
const end = Date.now() + 9 * 60e3; let n = 0, bad = 0, slow = 0, red = 0;
const one = (rate) => new Promise((done) => {
  const t = Date.now(); let out = "", err = "";
  const p = spawn("node", ["-r", "./scripts/straz.cjs", "scripts/ux-contract-playwright.js"], { env: { ...process.env, DEBUG: "pw:api", LIMIT: "140", RATE: String(rate) } });
  p.stdout.on("data", (d) => { out += d; }); p.stderr.on("data", (d) => { err += d; });
  const k = setTimeout(() => p.kill("SIGKILL"), 170e3);
  p.on("close", (c) => { clearTimeout(k); n++; slow = Math.max(slow, Date.now() - t); if (c === 1) red++;
    if (c === 99 || c === null) { bad++; console.log(`ZAWIS rate ${rate}\n${out.split("\n").slice(-12).join("\n")}\n${err.split("\n").slice(-14).join("\n")}`); } done(); });
});
while (Date.now() < end) {
  const d = spawnSync("sudo", ["-n", "sh", "-c", "sync; echo 3 > /proc/sys/vm/drop_caches"]); if (d.status) console.log("bez czyszczenia pamięci");
  await Promise.all([1, 1, 1, 2].map(one));
}
console.log(`PODSUMOWANIE: ${n} przebiegów, zawisów ${bad}, czerwonych z innych powodów ${red}, najdłuższy ${Math.round(slow / 1000)} s`);
process.exit(1);
