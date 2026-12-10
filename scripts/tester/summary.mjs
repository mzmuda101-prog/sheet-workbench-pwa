// @ts-check
// Zbiera pomiary feel.jsonl i oceny z raport.md dla całego przebiegu testerów.
// Użycie: node scripts/tester/summary.mjs <przebieg>

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "..");
const run = process.argv[2];
if (!run) {
  console.error("użycie: node scripts/tester/summary.mjs <przebieg>");
  process.exit(1);
}
const runDir = path.join(root, "output", "testerzy", run);
if (!fs.existsSync(runDir)) {
  console.error(`brak katalogu przebiegu: ${runDir}`);
  process.exit(1);
}

const dirs = fs.readdirSync(runDir, { withFileTypes: true })
  .filter((d) => d.isDirectory() && !d.name.startsWith("."))
  .map((d) => d.name)
  .sort();

const allReact = [];
let totalActions = 0;
let totalDead = 0;
let totalSlow = 0;
let totalJumps = 0;
const ratings = { effort: [], clarity: [], smoothness: [], comfort: [] };
const counts = { Krytyczny: 0, Ważny: 0, Drobny: 0, QoL: 0 };

const perTester = [];
for (const name of dirs) {
  const dir = path.join(runDir, name);
  const feelPath = path.join(dir, "feel.jsonl");
  const reportPath = path.join(dir, "raport.md");
  const rows = fs.existsSync(feelPath)
    ? fs.readFileSync(feelPath, "utf8").trim().split("\n").filter(Boolean).map((l) => JSON.parse(l))
    : [];
  const react = rows.map((r) => r.reactMs).filter((v) => typeof v === "number").sort((a, b) => a - b);
  allReact.push(...react);
  const q = (arr, p) => (arr.length ? arr[Math.min(arr.length - 1, Math.floor(p * arr.length))] : null);
  const dead = rows.filter((r) => r.dead).length;
  const slow = rows.filter((r) => typeof r.reactMs === "number" && r.reactMs > 300).length;
  const jumps = rows.filter((r) => r.jumpPx).length;
  totalActions += rows.length;
  totalDead += dead;
  totalSlow += slow;
  totalJumps += jumps;

  let status = "brak raportu";
  let device = "?";
  const found = { Krytyczny: 0, Ważny: 0, Drobny: 0, QoL: 0 };
  if (fs.existsSync(reportPath)) {
    const md = fs.readFileSync(reportPath, "utf8");
    status = (/^wynik:\s*(.+)$/m.exec(md)?.[1] || "?").trim();
    device = (/urządzenie:\s*([a-z0-9-]+)/i.exec(md)?.[1] || "?").trim();
    const pickNum = (re) => {
      const m = re.exec(md);
      return m ? Number(m[1]) : null;
    };
    const e = pickNum(/^- wysiłek:\s*([1-5])/m); if (e) ratings.effort.push(e);
    const c = pickNum(/^- pewność[^:]*:\s*([1-5])/m); if (c) ratings.clarity.push(c);
    const s = pickNum(/^- płynność:\s*([1-5])/m); if (s) ratings.smoothness.push(s);
    const w = pickNum(/^- wygoda[^:]*:\s*([1-5])/m); if (w) ratings.comfort.push(w);
    for (const m of md.matchAll(/^###\s*(Krytyczny|Ważny|Drobny|QoL|Pomysł)\s*:/gm)) {
      const k = m[1] === "Pomysł" ? "QoL" : m[1];
      found[k]++;
      counts[k]++;
    }
  }
  perTester.push({
    name,
    device,
    status,
    actions: rows.length,
    dead,
    medMs: q(react, 0.5),
    p90Ms: q(react, 0.9),
    slow,
    jumps,
    found,
  });
}

allReact.sort((a, b) => a - b);
const qAll = (p) => (allReact.length ? allReact[Math.min(allReact.length - 1, Math.floor(p * allReact.length))] : null);
const avg = (arr) => (arr.length ? Number((arr.reduce((s, v) => s + v, 0) / arr.length).toFixed(2)) : null);

console.log(JSON.stringify({
  run,
  testers: perTester.length,
  completed: perTester.filter((t) => t.status === "ukończone").length,
  totals: {
    actions: totalActions,
    dead: totalDead,
    reactMedianMs: qAll(0.5),
    reactP90Ms: qAll(0.9),
    slow: totalSlow,
    jumps: totalJumps,
  },
  avgRatings: {
    effort: avg(ratings.effort),
    clarity: avg(ratings.clarity),
    smoothness: avg(ratings.smoothness),
    comfort: avg(ratings.comfort),
  },
  findingsBySeverity: counts,
  perTester,
}, null, 2));
