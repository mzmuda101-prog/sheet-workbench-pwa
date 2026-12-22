// Diagnostyka: ux-contract w kółko przez MIN minut; zawis = strażnik zapisuje stos i ostatnie wywołania Playwrighta.
import { spawnSync } from "node:child_process";
const end = Date.now() + 9 * 60e3; let n = 0, bad = 0, slow = 0; const rates = [1, 1, 3];
while (Date.now() < end) {
  const t = Date.now();
  const r = spawnSync("node", ["-r", "./scripts/straz.cjs", "scripts/ux-contract-playwright.js"], { encoding: "utf8", timeout: 150e3, env: { ...process.env, DEBUG: "pw:api", LIMIT: "90", RATE: String(rates[n % 3]) } });
  n++; slow = Math.max(slow, Date.now() - t);
  if (r.status === 99 || r.status === null) { bad++; console.log(`ZAWIS w przebiegu ${n}, rate ${rates[(n - 1) % 3]}`); console.log(r.stdout.split("\n").slice(-12).join("\n")); console.log(r.stderr.split("\n").slice(-14).join("\n")); }
}
console.log(`PODSUMOWANIE: ${n} przebiegów, zawisów ${bad}, najdłuższy ${Math.round(slow / 1000)} s`);
process.exit(1); // zawsze czerwone: log kroku ma się wypisać
