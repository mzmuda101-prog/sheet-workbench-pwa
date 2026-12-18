// quick-wheel-test.js — czysta logika koła poleceń (app/quick-wheel.js) w Node, bez przeglądarki:
// wybór wycinka po kącie, martwa strefa, układ „stałe + ostatnio użyte” i historia.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const ctx = {};
vm.runInNewContext(fs.readFileSync(path.join(__dirname, "..", "app", "quick-wheel.js"), "utf8"), Object.assign(ctx, { globalThis: ctx }));
const { pickSector, resolveLayout, recordUse, popFor } = ctx.SwbQuickWheel;

// ── popFor: wysunięcie wycinka = % promienia z granicami 10..24 px ──
assert.strictEqual(popFor(150), 14, "domyślnie 9% promienia 150 = 14 px");
assert.strictEqual(popFor(60), 10, "małe koło: dolna granica 10 px");
assert.strictEqual(popFor(400), 24, "duże koło: górna granica 24 px");
assert.strictEqual(popFor(150, 5), 10, "mały procent: dolna granica");
assert.strictEqual(popFor(150, 12), 18, "własny procent: 12% z 150");
assert.strictEqual(popFor(150, 0), 0, "0% = bez wysuwania");
assert.strictEqual(popFor(150, NaN), 14, "zły procent: domyślny");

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

// ── układ edytowalny (edytor pod zębatką): katalog, normalizacja zapisu, przypisanie z zamianą, przywracanie ──
{
  const { makeCatalog, defaultLayout, normalizeLayout, serializeLayout, assignSlot, resetPlace } = ctx.SwbQuickWheel;
  const G = ["g1", "g2", "g3", "g4", "g5", "g6"].map((id) => ({ id }));                       // polecenia globalne (kotwice, ostatnie, wszędzie)
  const cmds = [...G, { id: "c1", places: ["A"] }, { id: "c2", places: ["A", "B"] }, { id: "c3", places: ["A"] }, { id: "c4", places: ["A"] }, { id: "b1", places: ["B"] }, { id: "b2", places: ["B"] }, { id: "b3", places: ["B"] }];
  const cfg = { anchors: ["g1", "g2"], places: [{ id: "A", items: ["c1", "c2", "c3", "c4"] }, { id: "B", items: ["b1", "b2", "b3", "g3"] }] };
  const cat = makeCatalog(cmds);
  const def = normalizeLayout(null, cfg, cat);
  assert.deepEqual(def, defaultLayout(cfg), "brak zapisu = domyślny układ");
  assert.strictEqual(serializeLayout(def, cfg), null, "domyślny układ nie zostawia zapisu");
  const dupFree = (m) => Object.values(m.places).every((sl) => new Set([...m.anchors, ...sl]).size === sl.length + m.anchors.length && [...m.anchors, ...sl].every(Boolean));
  assert.ok(dupFree(def));
  assert.ok(cat.global("g1") && !cat.global("c1") && cat.fits("A", "c1") && !cat.fits("B", "c1") && cat.fits("B", "g1") && !cat.known("zzz"));

  // przypisanie w boku: zamiana w obrębie koła, nic się nie dubluje
  let m = assignSlot(def, { place: "A", slot: 0 }, "c3", cat);
  assert.deepEqual(m.places.A, ["c3", "c2", "c1", "c4"], "polecenie z innego wycinka tego koła zamienia się miejscami");
  m = assignSlot(def, { place: "A", slot: 0 }, "g3", cat);
  assert.deepEqual(m.places.A, ["g3", "c2", "c3", "c4"], "polecenie spoza koła wypiera poprzednie");
  assert.strictEqual(assignSlot(def, { place: "A", slot: 0 }, "b1", cat), null, "nie działa w tym miejscu");
  assert.strictEqual(assignSlot(def, { place: "A", slot: 0 }, "zzz", cat), null, "nieznane polecenie");
  assert.strictEqual(assignSlot(def, { place: "A", slot: 9 }, "g3", cat), null, "zły wycinek");
  assert.strictEqual(assignSlot(def, { place: "Q", slot: 0 }, "g3", cat), null, "zła nazwa miejsca");
  assert.strictEqual(assignSlot(def, { place: "A", slot: 0 }, "c1", cat).places.A[0], "c1", "to samo polecenie w tym samym wycinku: bez zmian");
  // kotwica zmieniona na wolne polecenie globalne
  m = assignSlot(def, { anchor: 0 }, "g4", cat);
  assert.deepEqual(m.anchors, ["g4", "g2"]);
  assert.ok(dupFree(m));
  assert.strictEqual(assignSlot(def, { anchor: 0 }, "c1", cat), null, "kotwica musi działać wszędzie");
  // kotwica ← polecenie, które w innym miejscu stoi z boku: zamienia się tam ze starą kotwicą (bez dubla)
  m = assignSlot(def, { anchor: 0 }, "g3", cat);
  assert.deepEqual(m.anchors, ["g3", "g2"]); assert.deepEqual(m.places.B, ["b1", "b2", "b3", "g1"], "stara kotwica wchodzi tam, gdzie stało nowe");
  assert.ok(dupFree(m));
  // kotwice między sobą
  m = assignSlot(def, { anchor: 0 }, "g2", cat);
  assert.deepEqual(m.anchors, ["g2", "g1"]);
  // bok ← polecenie z kotwicy: kotwica dostaje wypierane (jeśli globalne), a w innych miejscach zamiana
  m = assignSlot(def, { place: "B", slot: 3 }, "g1", cat);
  assert.deepEqual(m.anchors, ["g3", "g2"]); assert.deepEqual(m.places.B, ["b1", "b2", "b3", "g1"]);
  assert.ok(dupFree(m));
  assert.strictEqual(assignSlot(def, { place: "A", slot: 0 }, "g1", cat), null, "bok ← kotwica: wypierane c1 nie może zostać kotwicą");
  // zamiany kotwica ↔ bok w innym miejscu zachowują niezmiennik
  const m1 = assignSlot(def, { anchor: 1 }, "g3", cat), m2 = assignSlot(m1, { place: "B", slot: 3 }, "g3", cat);
  assert.ok(m1 && m2 && dupFree(m1) && dupFree(m2), "kotwica ↔ bok: zamiana w obie strony");
  assert.deepEqual(m2.anchors, ["g1", "g2"]); assert.deepEqual(m2.places.B, def.places.B);
  assert.strictEqual(assignSlot(m1, { place: "B", slot: 0 }, "g3", cat), null, "bok ← kotwica, ale wypierane b1 nie może zostać kotwicą");
  // losowe serie przypisań: niezmiennik (brak dubli, wszystko na swoim miejscu) trzyma zawsze
  let r = 12345; const rnd = (n) => { r = (r * 1103515245 + 12345) & 0x7fffffff; return r % n; };
  let cur = def;
  for (let k = 0; k < 400; k++) {
    const id = cat.ids[rnd(cat.ids.length)];
    const tgt = rnd(3) === 0 ? { anchor: rnd(2) } : { place: ["A", "B"][rnd(2)], slot: rnd(4) };
    const next = assignSlot(cur, tgt, id, cat);
    if (next) cur = next;
    assert.ok(dupFree(cur), `niezmiennik po ${k} przypisaniach`);
    for (const pid of ["A", "B"]) assert.ok(cur.places[pid].every((x) => cat.fits(pid, x)), "polecenie stoi tylko tam, gdzie wolno");
    assert.ok(cur.anchors.every((x) => cat.global(x)));
  }

  // zapis rzadki i odczyt
  m = assignSlot(def, { place: "A", slot: 0 }, "c3", cat);
  let saved = serializeLayout(m, cfg);
  assert.deepEqual(saved, { v: 1, places: { A: ["c3", "c2", "c1", "c4"] } }, "zapisujemy tylko to, co się różni");
  assert.deepEqual(normalizeLayout(saved, cfg, cat), m, "odczyt = to, co zapisano");

  // polecenie, którego aplikacja już nie zna (po aktualizacji), wraca do domyślnego bez błędu
  const old = { v: 1, anchors: ["zniklo", "g4"], places: { A: ["c1", "zniklo2", "c3", "c4"], B: ["b3", "b3", "g1", "c1"] } };
  const fixed = normalizeLayout(old, cfg, cat);
  assert.deepEqual(fixed.anchors, ["g1", "g4"], "nieznana kotwica → domyślna");
  assert.deepEqual(fixed.places.A, ["c1", "c2", "c3", "c4"], "nieznane polecenie w boku → domyślne dla wycinka");
  assert.ok(dupFree(fixed), "powtórka, kotwica na boku i polecenie spoza miejsca też są naprawiane");
  assert.strictEqual(fixed.places.B[0], "b3");
  for (const junk of [null, undefined, 5, "x", [], { anchors: 7, places: [] }, { places: { A: "xx", B: [1, 2, 3, 4] } }]) assert.deepEqual(normalizeLayout(junk, cfg, cat), def, "śmieci w zapisie = domyślny układ");
  // polecenie znika z katalogu po aktualizacji: reszta układu zostaje
  const cat2 = makeCatalog(cmds.filter((c) => c.id !== "c3"));
  const fixed2 = normalizeLayout(saved, cfg, cat2);
  assert.ok(!fixed2.places.A.includes("c3") && fixed2.places.A.length === 4 && dupFree(fixed2));
  assert.strictEqual(fixed2.places.A[1], "c2", "reszta zapisanego układu zostaje");

  // przywracanie jednego miejsca: kotwice i inne miejsca bez zmian
  m = assignSlot(assignSlot(def, { place: "A", slot: 0 }, "c3", cat), { place: "B", slot: 0 }, "g4", cat);
  const back = resetPlace(m, "A", cfg, cat);
  assert.deepEqual(back.places.A, def.places.A); assert.deepEqual(back.places.B, m.places.B); assert.deepEqual(back.anchors, m.anchors);
  // domyślne polecenie, które teraz jest kotwicą, jest pomijane (bez dubla)
  const cfgG = { anchors: ["g1", "g2"], places: [{ id: "B", items: ["b1", "b2", "g3", "b3"] }] };
  const mm = assignSlot(normalizeLayout(null, cfgG, cat), { anchor: 0 }, "g4", cat);
  const mm2 = assignSlot(mm, { anchor: 1 }, "g3", cat);
  const rb = resetPlace(mm2, "B", cfgG, cat);
  assert.ok(dupFree(rb) && !rb.anchors.some((a) => rb.places.B.includes(a)), "przywrócenie miejsca nie dubluje kotwic");
}

console.log("quick-wheel-test: OK");
