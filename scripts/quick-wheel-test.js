// quick-wheel-test.js — czysta logika koła poleceń (app/quick-wheel.js) w Node, bez przeglądarki:
// wybór wycinka po kącie, martwa strefa, układ „stałe + ostatnio użyte” i historia.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const ctx = {};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "app", "quick-wheel.js"), "utf8"), Object.assign(ctx, { globalThis: ctx }));
const { pickSector, resolveLayout, recordUse } = ctx.SwbQuickWheel;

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

// ── układ: 2 kotwice (góra, dół) + 4 miejsca kontekstowe (NE, E, W, NW) + 2 „ostatnie” (dolne skosy) ──
const { SLOTS } = ctx.SwbQuickWheel;
assert.deepEqual(SLOTS, { count: 8, anchors: [0, 4], context: [1, 2, 6, 7], recent: [3, 5] }, "wspólny układ rodziny aplikacji");
const mk = (...ids) => ids.map((id) => ({ id, label: id }));
const anchors = mk("top", "bottom");
const context = mk("c0", "c1", "c2", "c3");
const pool = [...anchors, ...context, ...mk("p1", "p2", "p3", "p4")];
const ids = (l) => l.map((x) => (x ? x.item.id : "-")).join(",");

let L = resolveLayout({ anchors, context, pool, recentIds: [] });
assert.strictEqual(L.length, 8);
assert.strictEqual(ids(L), "top,c0,c1,p1,bottom,p2,c2,c3", "kolejność zgodna z ruchem wskazówek; pusta historia: podpowiedzi z puli w dolnych skosach");
assert.ok(L[0].anchor && L[4].anchor && !L[1].anchor, "kotwice oznaczone");
assert.ok(L[3].recent && L[3].suggested && L[5].recent && L[5].suggested && !L[1].recent);

L = resolveLayout({ anchors, context, pool, recentIds: ["p3", "p1"] });
assert.strictEqual(ids(L), "top,c0,c1,p3,bottom,p1,c2,c3", "najnowsze pierwsze");
assert.ok(!L[3].suggested);

L = resolveLayout({ anchors, context, pool, recentIds: ["top", "c1", "p3", "c0", "p3", "zzz", "p4"] });
assert.strictEqual(ids(L), "top,c0,c1,p3,bottom,p4,c2,c3", "ostatnie nie dublują kotwic ani poleceń kontekstowych, duplikaty i nieznane id odpadają");

L = resolveLayout({ anchors, context, pool, recentIds: ["p3"] });
assert.strictEqual(ids(L), "top,c0,c1,p3,bottom,p1,c2,c3", "brak historii dopełnia pula");

// inny kontekst = inne boki, kotwice i reszta układu stoją w miejscu; to, co zniknęło z boków, może wejść do „ostatnich”
const ctx2 = mk("x0", "x1", "x2", "x3");
L = resolveLayout({ anchors, context: ctx2, pool: [...pool, ...ctx2], recentIds: ["c1", "c0"] });
assert.strictEqual(ids(L), "top,x0,x1,c1,bottom,c0,x2,x3", "kontekst zmienia tylko boki; polecenie spoza kontekstu może być ostatnim");
assert.strictEqual(L[0].item.id, "top"); assert.strictEqual(L[4].item.id, "bottom");

// mniej niż 4 poleceń kontekstowych / null: puste miejsce zostaje, nic się nie przesuwa
L = resolveLayout({ anchors, context: [context[0], null, context[2]], pool, recentIds: [] });
assert.strictEqual(L.length, 8);
assert.strictEqual(ids(L), "top,c0,-,c1,bottom,c3,c2,-", "puste miejsca w NE/E/W/NW zachowują pozycje; polecenia, których nie ma na bokach, mogą być podpowiedzią");
L = resolveLayout({ anchors, context: mk("a", "b", "c", "d", "e", "f"), pool, recentIds: [] });
assert.strictEqual(ids(L), "top,a,b,c0,bottom,c1,c,d", "nadmiarowe polecenia kontekstowe są ucinane do 4");

// to samo id na boku i w kotwicy: kotwica wygrywa, bok zostaje pusty
L = resolveLayout({ anchors, context: [anchors[0], context[1]], pool, recentIds: [] });
assert.strictEqual(L[0].item.id, "top"); assert.strictEqual(L[1], null); assert.strictEqual(L[2].item.id, "c1");

// gdy nie ma z czego uzupełnić „ostatnich”, miejsca zostają puste (8 miejsc zawsze)
L = resolveLayout({ anchors, context, pool: [...anchors, ...context], recentIds: [] });
assert.strictEqual(ids(L), "top,c0,c1,-,bottom,-,c2,c3");

// brak kotwic i kontekstu: samo „ostatnie”
L = resolveLayout({ pool: mk("p1", "p2"), recentIds: ["p2"] });
assert.strictEqual(ids(L), "-,-,-,p2,-,p1,-,-");

console.log("quick-wheel-test: OK");
