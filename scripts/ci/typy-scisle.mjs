// Ostrzejsze typy: zwykłe `npm run check` nie widzi, że coś może być null, a ten krok widzi.
// Plik spoza obu list (czyli każdy nowy, .js i .mjs) musi przejść pełne sprawdzenie: null/undefined i opisane typy parametrów (JSDoc).
// Listy mają tylko maleć: po poprawieniu pliku usuń go z listy. Dopisanie pliku to osłabienie bramki.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

process.chdir(fileURLToPath(new URL('../..', import.meta.url)));
const list = (text) => text.trim().split(/\s+/).map((n) => (n === 'sw' ? 'sw.js' : `app/${n}.js`));

// null/undefined pilnowane, ale bez wymogu opisania każdego parametru
const BEZ_JSDOC = list(`
  anonymize-core anonymize-tools anonymize-ui anonymize-zip bootstrap build-rows-core cell-spill cf-rules cf-rules-ui
  command-palette conditional-formatting core data-validation debug-loaders derived-columns drafts excel-date-format
  excel-fonts formula-backend formula-calc formula-engine formula-explain formula-ui formula-wasm-worker formulas
  header-edit launch-files layout-edit office-password qs-ab qs-history recent-files report-layout report-structure
  row-ops session-resume sheet-ops sheet-ops-ui shortcuts similar-names smart-filters sw toast-stack ui-controls undo
  workbook xlsx-grow xlsx-layout xlsx-patch xlsx-wasm
`);
// starszy kod: null jeszcze nie pilnowane (quick-wheel jest wspólny z Documents i zmienia się tylko razem z nim)
const BEZ_NULL = list(`
  analysis analysis-heavy app-dialog app-frame app-settings autofill backstage cell-format cell-notes cursor-hint
  drawer-tabs edit-tools entry entry-core filter-bar frame-compact freeze-pane ios-momentum ipad-scroll-debug key-bar
  language local-ai local-ai-worker mini-bar move-cells nl-query offline-status perf-hud quick-wheel quick-wheel-sheet
  rail render-budget report ribbon ribbon-classic row-grow row-ops-ui scroll-diagnostics sheet-edit-ui sheet-palette
  table table-structure transcribe virt-rows
`);

const errors = (...flags) => {
  const run = spawnSync(process.execPath, ['node_modules/typescript/bin/tsc', '-p', 'jsconfig.json', '--pretty', 'false', ...flags], { encoding: 'utf8', maxBuffer: 1 << 28 });
  const found = [];
  for (const line of run.stdout.split('\n')) {
    if (/error TS\d+/.test(line)) found.push({ file: line.split('(')[0], line });
    else if (/^\s+\S/.test(line) && found.length) found[found.length - 1].line += `\n${line}`; // dalszy ciąg tego samego błędu
  }
  assert.ok(!run.error && (run.status === 0 || found.length), `✗ tsc nie ruszył: ${run.error || run.stderr || run.stdout}`);
  return found;
};

const listed = [...BEZ_JSDOC, ...BEZ_NULL];
assert.equal(new Set(listed).size, listed.length, '✗ plik jest tylko na jednej liście i raz');
assert.deepEqual(listed.filter((f) => !existsSync(f)), [], '✗ na listach są tylko istniejące pliki');

const files = [...readdirSync('app', { recursive: true }).map((f) => `app/${f}`).filter((f) => /\.m?js$/.test(f)), 'sw.js'];
const muted = files.filter((f) => /(?:\/\/|\/\*|^)[\s*/]*@ts-(?:ignore|nocheck|expect-error)\b/im.test(readFileSync(f, 'utf8')));
assert.deepEqual(muted, [], '✗ bez wyciszania @ts-ignore, @ts-expect-error i @ts-nocheck: popraw kod albo opisz typ');

// Stałe w core.js mają typ „element na pewno jest”, więc ich id musi być w index.html (inaczej typ kłamie, a null wychodzi dopiero w aplikacji).
const html = readFileSync('index.html', 'utf8');
const ghosts = [...readFileSync('app/core.js', 'utf8').matchAll(/@type \{\w+\} \*\/ \(document\.getElementById\("([^"]+)"\)\)/g)].map((m) => m[1]).filter((id) => !html.includes(`id="${id}"`));
assert.deepEqual(ghosts, [], '✗ core.js: elementu o tym id nie ma w index.html, więc typ musi dopuszczać null');

const nulls = errors('--strictNullChecks');
const bad = [
  ...nulls.filter((e) => BEZ_JSDOC.includes(e.file)),
  ...errors('--strictNullChecks', '--noImplicitAny').filter((e) => !listed.includes(e.file)),
];
if (bad.length) {
  console.error(`✗ ostrzejsze typy: ${bad.length} do poprawy\n${bad.map((e) => `✗ ${e.line}`).join('\n')}`);
  process.exit(1);
}
const clean = BEZ_NULL.filter((f) => !nulls.some((e) => e.file === f));
if (clean.length) console.log(`ok  bez błędów null, można przenieść do BEZ_JSDOC: ${clean.join(', ')}`);
console.log(`ok  null/undefined pilnowane w ${files.length - BEZ_NULL.length} z ${files.length} plików, z opisem typów w ${files.length - listed.length}`);
