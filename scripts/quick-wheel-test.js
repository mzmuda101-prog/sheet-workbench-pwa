// quick-wheel-test.js — czysta logika koła poleceń (app/quick-wheel.js) w Node, bez przeglądarki:
// wybór wycinka po kącie, martwa strefa, układ „stałe + ostatnio użyte” i historia.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const ctx = {};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "app", "quick-wheel.js"), "utf8"), Object.assign(ctx, { globalThis: ctx }));
const { pickSector, resolveLayout, recordUse, defaultRecentAt } = ctx.SwbQuickWheel;

// ── pickSector: 0 = góra, zgodnie z zegarem, 8 wycinków po 45° ──
const DIRS = [[0, -1], [1, -1], [1, 0], [1, 1], [0, 1], [-1, 1], [-1, 0], [-1, -1]]; // N NE E SE S SW W NW (ekran: y w dół)
DIRS.forEach(([x, y], i) => {
  for (const r of [60, 140, 5000]) assert.strictEqual(pickSector(x * r, y * r, 8, 40), i, `kierunek ${i}, promień ${r} (daleko poza obręczą też)`);
});
assert.strictEqual(pickSector(10, -10, 8, 40), -1, "martwa strefa");
assert.strictEqual(pickSector(0, 0, 8, 0), -1, "dokładnie środek");
assert.strictEqual(pickSector(0, -41, 8, 40), 0, "tuż za martwą strefą");
// granice wycinków: ±22,5° od osi; 22° nadal wycinek 0, 23° już następny
const at = (deg, r = 100) => pickSector(r * Math.sin((deg * Math.PI) / 180), -r * Math.cos((deg * Math.PI) / 180), 8, 40);
assert.strictEqual(at(22), 0); assert.strictEqual(at(23), 1); assert.strictEqual(at(-22), 0); assert.strictEqual(at(-23), 7);
assert.strictEqual(at(359), 0); assert.strictEqual(at(180), 4);
assert.strictEqual(pickSector(0, -100, 6, 10), 0); assert.strictEqual(pickSector(100, 0, 4, 10), 1, "inna liczba wycinków");
assert.strictEqual(pickSector(1, 1, 0, 0), -1);

// ── historia ──
assert.deepEqual(recordUse(["a", "b"], "b", 5), ["b", "a"]);
assert.deepEqual(recordUse(["a", "b", "c"], "d", 3), ["d", "a", "b"]);
assert.deepEqual(recordUse(null, "x", 3), ["x"]);
assert.deepEqual(recordUse([1, "a", null], "b", 5), ["b", "a"], "śmieci w zapisie są odrzucane");

// ── układ ──
const mk = (...ids) => ids.map((id) => ({ id, label: id }));
const fixed = mk("f0", "f1", "f2", "f3", "f4", "f5");
const pool = [...fixed, ...mk("p1", "p2", "p3", "p4")];
const ids = (l) => l.map((x) => x.item.id).join(",");

let L = resolveLayout({ fixed, pool, recentIds: [], recentCount: 2 });
assert.strictEqual(L.length, 8);
assert.strictEqual(ids(L), "f0,f1,f2,p1,f3,p2,f4,f5", "pusta historia: podpowiedzi z puli, w dolnych skosach (3 i 5)");
assert.ok(L[3].recent && L[3].suggested && L[5].recent && L[5].suggested && !L[0].recent);

L = resolveLayout({ fixed, pool, recentIds: ["p3", "p1"], recentCount: 2 });
assert.strictEqual(ids(L), "f0,f1,f2,p3,f3,p1,f4,f5", "najnowsze pierwsze");
assert.ok(!L[3].suggested);

L = resolveLayout({ fixed, pool, recentIds: ["f2", "p3", "f0", "p3", "zzz", "p4"], recentCount: 2 });
assert.strictEqual(ids(L), "f0,f1,f2,p3,f3,p4,f4,f5", "ostatnie nie dublują stałych (f2, f0 pominięte), duplikaty i nieznane id odpadają");

L = resolveLayout({ fixed, pool, recentIds: ["p3"], recentCount: 2 });
assert.strictEqual(ids(L), "f0,f1,f2,p3,f3,p1,f4,f5", "brak historii dopełnia pula");

L = resolveLayout({ fixed: mk("f0", "f1", "f2", "f3", "f4", "f5", "f6"), pool, recentIds: ["p2"], recentCount: 1 });
assert.strictEqual(L.length, 8); assert.strictEqual(L[4].item.id, "p2", "jedno ostatnie stoi naprzeciw góry");

L = resolveLayout({ fixed, pool: fixed, recentIds: ["f0"], recentCount: 2 });
assert.strictEqual(L.length, 6, "gdy nie ma z czego uzupełnić, koło jest mniejsze, bez dziur");

L = resolveLayout({ fixed, pool, recentIds: [], recentCount: 2, recentAt: [0, 7] });
assert.strictEqual(ids(L), "p1,f0,f1,f2,f3,f4,f5,p2", "własne miejsca ostatnich");
assert.deepEqual(defaultRecentAt(8, 2), [3, 5]); assert.deepEqual(defaultRecentAt(8, 1), [4]); assert.deepEqual(defaultRecentAt(8, 0), []);

console.log("quick-wheel-test: OK");
