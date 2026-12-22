// Pilnuje podziału bramki w CI: części z .github/workflows/check.yml razem dają dokładnie wszystkie kroki scripts/check.sh.
// CI puszcza go też w zbiorczym jobie check, żeby nie mógł wypaść razem ze swoją częścią.
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

process.chdir(fileURLToPath(new URL('../..', import.meta.url)));
const list = (SHARD) => execFileSync('bash', ['scripts/check.sh'], { env: { ...process.env, SHARD, CHECK_LIST: '1' }, encoding: 'utf8' }).trim().split('\n');
const yml = readFileSync('.github/workflows/check.yml', 'utf8');
const parts = JSON.parse(yml.match(/shard: (\[.*\])/)[1]);
const count = Number(yml.match(/SHARD: \$\{\{ matrix\.shard \}\}\/(\d+)/)[1]);
assert.deepEqual(parts, Array.from({ length: count }, (_, i) => i + 1), 'lista części w check.yml pasuje do liczby w SHARD');

const all = list('1/1');
assert.ok(all.some((n) => n.includes('podzial-bramki.mjs')), 'lista kroków sięga do końca bramki');
assert.equal(new Set(all).size, all.length, 'nazwy kroków się nie powtarzają');
assert.deepEqual(parts.flatMap((i) => list(`${i}/${count}`)).sort(), [...all].sort(), 'każdy krok jest w dokładnie jednej części');
for (const zly of ['5/4', '0/4', '/4', '1/0', 'abc']) {
  assert.equal(spawnSync('bash', ['scripts/check.sh'], { env: { ...process.env, SHARD: zly } }).status, 1, `zły SHARD ${zly} nie przechodzi`);
}
console.log(`ok  ${all.length} kroków w ${count} częściach`);
