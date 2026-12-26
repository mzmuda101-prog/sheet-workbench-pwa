// Pilnuje haka Stop (.claude/hooks/on-stop.sh): ma pomijać check.sh tylko dla kodu, który już przeszedł
// (tutaj albo w CI), który CI właśnie sprawdza, albo w którym agent nic nie zmienił.
// Działa w tymczasowym repo z udawanym check.sh, więc trwa około sekundy i nie dotyka tego repo.
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { appendFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const tmp = mkdtempSync(join(tmpdir(), 'stop-hook-'));
const repo = join(tmp, 'repo');
const calls = join(tmp, 'calls');
const bin = join(tmp, 'bin'); // udawane gh: przebieg CI tylko dla commita z GREEN; CI = stan, wynik i wiek w minutach
const env = { ...process.env, TMPDIR: tmp, CLAUDE_PROJECT_DIR: repo, PATH: `${bin}:${process.env.PATH}` };
for (const k of Object.keys(env)) if (k.startsWith('GIT_')) delete env[k];

const git = (...a) => execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@t', '-c', 'commit.gpgsign=false', ...a], { cwd: repo, env, encoding: 'utf8' });
const runs = () => (existsSync(calls) ? readFileSync(calls, 'utf8').length : 0);
const hook = (name, { ran, code, extra = {}, dir = repo }) => {
  const before = runs();
  const r = spawnSync('bash', [join(dir, '.claude/hooks/on-stop.sh')], { cwd: dir, env: { ...env, CLAUDE_PROJECT_DIR: dir, ...extra }, input: '{"session_id":"t"}', encoding: 'utf8' });
  assert.equal(r.status, code, `${name}: kod wyjścia\n${r.stderr}`);
  assert.equal(runs() - before, ran ? 1 : 0, `${name}: czy check.sh się uruchomił`);
  console.log(`ok  ${name}`);
};

try {
  mkdirSync(join(repo, '.claude/hooks'), { recursive: true });
  mkdirSync(join(repo, 'scripts'));
  mkdirSync(bin);
  writeFileSync(join(bin, 'gh'), `#!/usr/bin/env bash
printf x >>"${tmp}/gh-calls"
[ -n "\${GH_DOWN:-}" ] && exit 1
[ "$1 $2 $3 $4" = "run list --workflow check.yml" ] || exit 1
while [ $# -gt 0 ]; do case "$1" in --commit) C="$2" ;; --jq) Q="$2" ;; esac; shift; done
read -r STATUS WYNIK WIEK <<<"\${CI:-completed success 5}"
[ -n "\${LATE:-}" ] && [ "$(wc -c <"${tmp}/gh-calls")" -lt "$LATE" ] && C=brak
if [ "$C" = "\${GREEN:-}" ]; then
  jq -n --arg s "$C" --arg st "$STATUS" --arg w "$WYNIK" --argjson m "$WIEK" '[{headSha: $s, status: $st, conclusion: ($w | if . == "-" then "" else . end), createdAt: (now - $m * 60 | floor | todate)}]'
else echo '[]'; fi | jq -r "$Q"
`, { mode: 0o755 });
  writeFileSync(join(bin, 'sleep'), '#!/usr/bin/env bash\n', { mode: 0o755 }); // bez prawdziwego czekania
  cpSync(new URL('../../.claude/hooks/on-stop.sh', import.meta.url), join(repo, '.claude/hooks/on-stop.sh'));
  writeFileSync(join(repo, 'scripts/check.sh'), `#!/usr/bin/env bash\nprintf x >>"${calls}"\n[ -n "\${EDIT:-}" ] && echo zmiana >>a.txt\nexit "\${RC:-0}"\n`, { mode: 0o755 });
  writeFileSync(join(repo, 'a.txt'), 'a\n');
  writeFileSync(join(repo, 'opis.md'), 'o\n');
  git('init', '-q');
  git('add', '-A');
  git('commit', '-qm', 'start');
  git('update-ref', 'refs/remotes/origin/main', 'HEAD');

  hook('brak zmian: bez testów', { ran: false, code: 0 });
  appendFileSync(join(repo, 'a.txt'), 'b\n');
  hook('porażka wraca do agenta', { ran: true, code: 2, extra: { RC: '1' } });
  hook('porażka nie jest zapamiętana', { ran: true, code: 0 });
  hook('ten sam kod: pomija', { ran: false, code: 0 });
  const status = git('status', '--porcelain');
  hook('hak nie rusza indeksu', { ran: false, code: 0 });
  assert.equal(git('status', '--porcelain'), status);
  git('commit', '-qam', 'zmiana');
  hook('sam commit tego samego kodu: pomija', { ran: false, code: 0 });
  writeFileSync(join(repo, 'a.txt'), 'a\nc\n'); // ta sama długość pliku, zmiana tuż po commicie
  hook('zmiana treści: sprawdza', { ran: true, code: 0 });
  writeFileSync(join(repo, 'nowy.txt'), 'n\n');
  hook('nowy plik: sprawdza', { ran: true, code: 0 });
  rmSync(join(repo, 'nowy.txt'));
  hook('usunięty plik: sprawdza', { ran: true, code: 0 });
  writeFileSync(join(repo, 'a.txt'), 'd\n');
  hook('kod zmieniony w trakcie testów', { ran: true, code: 0, extra: { EDIT: '1' } });
  hook('nie jest uznany za sprawdzony', { ran: true, code: 0 });

  // Autor: własny commit. Pomija dopiero wypchnięty commit z zielonym CI.
  const sha = () => git('rev-parse', 'HEAD').trim();
  const push = () => git('update-ref', 'refs/remotes/origin/praca', 'HEAD');
  writeFileSync(join(repo, 'a.txt'), 'autor\n');
  git('commit', '-qam', 'autor');
  hook('zielone CI, ale commit niewypchnięty: sprawdza', { ran: true, code: 2, extra: { GREEN: sha(), RC: '1' } });
  push();
  hook('wypchnięty własny commit bez CI: sprawdza', { ran: true, code: 2, extra: { RC: '1' } });
  hook('zielone CI: pomija', { ran: false, code: 0, extra: { GREEN: sha() } });
  hook('CI właśnie sprawdza: pomija', { ran: false, code: 0, extra: { GREEN: sha(), CI: 'in_progress - 3' } });
  hook('CI czeka w kolejce: pomija', { ran: false, code: 0, extra: { GREEN: sha(), CI: 'queued - 1' } });
  rmSync(join(tmp, 'gh-calls'));
  hook('przebieg pojawia się chwilę po pushu: pomija', { ran: false, code: 0, extra: { GREEN: sha(), CI: 'queued - 0', LATE: '3' } });
  for (const [name, extra] of [
    ['CI stoi ponad 30 min', { CI: 'queued - 31' }],
    ['CI padło', { CI: 'completed failure 5' }],
    ['CI przerwane', { CI: 'completed cancelled 5' }],
    ['GitHub nie odpowiada', { CI: 'in_progress - 3', GH_DOWN: '1' }],
  ]) {
    hook(`${name}: sprawdza`, { ran: true, code: 2, extra: { GREEN: sha(), RC: '1', ...extra } });
    hook('zielone CI zeruje licznik porażek', { ran: false, code: 0, extra: { GREEN: sha() } });
  }
  writeFileSync(join(repo, 'notatki.md'), 'n\n');
  hook('zielone CI i nowa notatka .md: pomija', { ran: false, code: 0, extra: { GREEN: sha() } });
  writeFileSync(join(repo, 'nowy.js'), 'n\n');
  hook('zielone CI i nowy plik z kodem: sprawdza', { ran: true, code: 2, extra: { GREEN: sha(), RC: '1' } });
  rmSync(join(repo, 'nowy.js'));
  appendFileSync(join(repo, 'a.txt'), 'x\n');
  hook('zielone CI i zmieniony plik: sprawdza', { ran: true, code: 2, extra: { GREEN: sha(), RC: '1' } });
  git('commit', '-qam', 'dalej');
  push();
  hook('zielone CI starszego commita: sprawdza', { ran: true, code: 0, extra: { GREEN: git('rev-parse', 'HEAD~1').trim() } });

  // Recenzent: świeża kopia cudzej gałęzi.
  const dir = join(tmp, 'recenzja');
  git('worktree', 'add', '-q', '-b', 'recenzja', dir, 'origin/praca');
  const inDir = (...a) => git('-C', dir, ...a);
  hook('recenzja bez zmian: pomija', { ran: false, code: 0, dir });
  appendFileSync(join(dir, 'a.txt'), 'y\n');
  hook('recenzent zmienił plik: sprawdza', { ran: true, code: 2, extra: { RC: '1' }, dir });
  inDir('commit', '-qam', 'zmiana recenzenta');
  inDir('update-ref', 'refs/remotes/origin/recenzja', 'HEAD');
  hook('wypchnięty commit recenzenta: sprawdza', { ran: true, code: 0, dir });

  // Każdy przypadek w świeżej kopii; wszystko wypchnięte, CI nie jest zielone.
  const own = (name, work) => {
    const id = `k${runs()}`;
    const d = join(tmp, id);
    git('worktree', 'add', '-q', '-b', id, d, 'origin/praca');
    const g = (...a) => git('-C', d, ...a).trim();
    work(g, d);
    g('update-ref', `refs/remotes/origin/${id}`, 'HEAD');
    hook(`${name}: sprawdza`, { ran: true, code: 0, dir: d });
  };
  const commit = (g, d, msg) => (appendFileSync(join(d, 'a.txt'), `${msg}\n`), g('commit', '-qam', msg));
  own('praca z drugiej kopii przez merge --ff-only', (g) => g('merge', '-q', '--ff-only', 'origin/recenzja'));
  own('commit o opisie „napraw: Fast-forward”', (g, d) => commit(g, d, 'napraw: Fast-forward'));
  own('commit, potem reset', (g, d) => (commit(g, d, 'x'), g('reset', '-q', '--hard', 'origin/praca')));
  own('cherry-pick', (g) => g('cherry-pick', 'origin/recenzja'));
  own('revert', (g) => g('revert', '--no-edit', 'HEAD'));
  own('amend', (g) => g('commit', '-q', '--amend', '-m', 'inny opis'));
  own('merge', (g) => g('merge', '-q', '--no-ff', '--no-edit', 'origin/recenzja'));
  own('rebase', (g) => g('rebase', '-q', '--force-rebase', 'HEAD~1'));
  own('zmieniony śledzony .md', (g, d) => appendFileSync(join(d, 'opis.md'), 'y\n'));
  own('nowy plik ukryty w ustawieniach gita', (g, d) => (g('config', 'status.showUntrackedFiles', 'no'), writeFileSync(join(d, 'nowy.js'), 'n\n')));
  git('config', '--unset', 'status.showUntrackedFiles');
  own('brak historii', (g) => {
    for (const ref of ['HEAD', g('symbolic-ref', 'HEAD')]) rmSync(g('rev-parse', '--path-format=absolute', '--git-path', `logs/${ref}`));
  });
  own('uszkodzony indeks', (g) => writeFileSync(g('rev-parse', '--path-format=absolute', '--git-path', 'index'), 'x'));
} finally {
  rmSync(tmp, { recursive: true, force: true });
}
