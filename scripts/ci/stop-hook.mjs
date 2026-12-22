// Pilnuje haka Stop (.claude/hooks/on-stop.sh): ma pomijać check.sh tylko dla kodu, który już przeszedł.
// Działa w tymczasowym repo z udawanym check.sh, więc trwa około sekundy i nie dotyka tego repo.
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { appendFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const tmp = mkdtempSync(join(tmpdir(), 'stop-hook-'));
const repo = join(tmp, 'repo');
const calls = join(tmp, 'calls');
const env = { ...process.env, TMPDIR: tmp, CLAUDE_PROJECT_DIR: repo };
for (const k of Object.keys(env)) if (k.startsWith('GIT_')) delete env[k];

const git = (...a) => execFileSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@t', '-c', 'commit.gpgsign=false', ...a], { cwd: repo, env, encoding: 'utf8' });
const runs = () => (existsSync(calls) ? readFileSync(calls, 'utf8').length : 0);
const hook = (name, { ran, code, extra = {} }) => {
  const before = runs();
  const r = spawnSync('bash', [join(repo, '.claude/hooks/on-stop.sh')], { cwd: repo, env: { ...env, ...extra }, input: '{"session_id":"t"}', encoding: 'utf8' });
  assert.equal(r.status, code, `${name}: kod wyjścia\n${r.stderr}`);
  assert.equal(runs() - before, ran ? 1 : 0, `${name}: czy check.sh się uruchomił`);
  console.log(`ok  ${name}`);
};

try {
  mkdirSync(join(repo, '.claude/hooks'), { recursive: true });
  mkdirSync(join(repo, 'scripts'));
  cpSync(new URL('../../.claude/hooks/on-stop.sh', import.meta.url), join(repo, '.claude/hooks/on-stop.sh'));
  writeFileSync(join(repo, 'scripts/check.sh'), `#!/usr/bin/env bash\nprintf x >>"${calls}"\n[ -n "\${EDIT:-}" ] && echo zmiana >>a.txt\nexit "\${RC:-0}"\n`, { mode: 0o755 });
  writeFileSync(join(repo, 'a.txt'), 'a\n');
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
} finally {
  rmSync(tmp, { recursive: true, force: true });
}
