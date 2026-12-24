#!/usr/bin/env bash
# Hak Stop: zanim agent skończy turę, uruchamia scripts/check.sh, ale tylko gdy w repo są zmiany
# względem origin/main (zacommitowane, niezacommitowane albo nowe pliki).
#   exit 0  wszystko przechodzi, albo brak zmian, albo limit prób (wtedy z komunikatem systemMessage)
#   exit 2  check.sh padł: skrót porażek na stderr wraca do agenta, który wraca do poprawek
# Nigdy exit 1: Claude Code uzna wtedy hak za zepsuty i zignoruje.
# Limit: 3 nieudane próby na sesję (licznik w $TMPDIR po session_id, zerowany po sukcesie).

MAX_FAILS=3
ROOT=${CLAUDE_PROJECT_DIR:-$(cd "$(dirname "$0")/../.." && pwd)}
cd "$ROOT" 2>/dev/null || exit 0

# session_id ze stdin (JSON); node jest w repo i tak wymagany
INPUT=$(cat)
SESSION_ID=$(printf '%s' "$INPUT" | node -e 'let s="";process.stdin.on("data",d=>s+=d).on("end",()=>{try{process.stdout.write(String(JSON.parse(s).session_id||""))}catch{}})' 2>/dev/null)
SESSION_ID=$(printf '%s' "${SESSION_ID:-nieznana}" | tr -c 'A-Za-z0-9_-' '_')
COUNTER="${TMPDIR:-/tmp}/swb-stop-fails-$SESSION_ID"

# zmiany względem origin/main? (bez origin/main: względem HEAD)
BASE=origin/main
git rev-parse --verify -q "$BASE" >/dev/null 2>&1 || BASE=HEAD
if git diff --quiet "$BASE" -- 2>/dev/null && [ -z "$(git ls-files --others --exclude-standard 2>/dev/null)" ]; then
  exit 0
fi

# Odcisk całego kodu (pliki śledzone i nowe, bez ignorowanych), liczony na kopii indeksu, więc nie rusza repo.
# Kod, który już raz przeszedł, nie jest sprawdzany ponownie; każda zmiana pliku daje nowy odcisk.
PASSED="$(git rev-parse --git-path check-passed)"
fingerprint() (
  T="$(mktemp -d "${TMPDIR:-/tmp}/stop-odcisk.XXXXXX")" || exit 1
  trap 'rm -rf "$T"' EXIT
  mkdir "$T/obj" && cp -p "$(git rev-parse --git-path index)" "$T/index" || exit 1
  GIT_ALTERNATE_OBJECT_DIRECTORIES="$(git rev-parse --path-format=absolute --git-path objects)"
  export GIT_ALTERNATE_OBJECT_DIRECTORIES GIT_OBJECT_DIRECTORY="$T/obj" GIT_INDEX_FILE="$T/index"
  git add -A 2>/dev/null && git write-tree
)
FP="$(fingerprint)"
if [ -n "$FP" ] && [ "$FP" = "$(cat "$PASSED" 2>/dev/null)" ]; then rm -f "$COUNTER"; exit 0; fi

# Trzy przypadki bez ponownych testów, wszystkie tylko dla wypchniętego kodu bez niezapisanych zmian
# (nowe pliki .md to notatki i raporty, nie idą do wydania). Każda wątpliwość = testy.
SHA="$(git rev-parse HEAD 2>/dev/null)"
if ST="$(git status --porcelain --untracked-files=all 2>/dev/null)" && [ -z "$(printf '%s' "$ST" | grep -vE '^\?\? .*\.md"?$')" ] && [ -n "$(git branch -r --contains HEAD 2>/dev/null)" ]; then
  # 1. Nic tu nie powstało (np. recenzja): historia HEAD tej kopii to samo przełączanie gałęzi.
  # Bez „Fast-forward”: tak wchodzi też praca z drugiej kopii repo.
  MOVES="$(git log -g --format='[%gs]' HEAD 2>/dev/null)"
  if [ -n "$MOVES" ] && ! printf '%s\n' "$MOVES" | grep -qvE '^\[((reset|checkout|clone|branch): .*)?\]$'; then rm -f "$COUNTER"; exit 0; fi
  # 2. CI (ten sam check.sh) jest już zielone dla tego commita.
  # 3. CI właśnie go sprawdza: bez zielonego CI i tak nic nie wejdzie do main. Porażkę CI odsyła ten, kto pilnuje PR.
  # Awaria GitHuba, brak przebiegu, porażka, przerwanie i przebieg starszy niż 30 min = testy tutaj.
  # Tuż po pushu przebieg pojawia się po chwili, stąd trzy próby.
  for TRY in 1 2 3; do
    CI="$(timeout 20 gh run list --workflow check.yml --commit "$SHA" --limit 1 --json headSha,status,conclusion,createdAt --jq '.[] | .headSha + " " + (if .conclusion == "success" or ((.status == "queued" or .status == "pending" or .status == "in_progress") and now - (.createdAt | fromdate) < 1800) then "ok" else "nie" end)' 2>/dev/null)" || break
    if [ "$CI" = "$SHA ok" ]; then rm -f "$COUNTER"; exit 0; fi
    [ -z "$CI" ] && [ "$TRY" -lt 3 ] || break
    sleep 5
  done
fi

FAILS=$(cat "$COUNTER" 2>/dev/null || echo 0)
case "$FAILS" in '' | *[!0-9]*) FAILS=0 ;; esac
if [ "$FAILS" -ge "$MAX_FAILS" ]; then
  printf '{"systemMessage": "scripts/check.sh nadal nie przechodzi po %s próbach w tej sesji; hak Stop odpuszcza. Uruchom scripts/check.sh sam i napraw porażki przed PR."}\n' "$MAX_FAILS"
  exit 0
fi

OUT=$(mktemp "${TMPDIR:-/tmp}/swb-stop-out.XXXXXX")
trap 'rm -f "$OUT"' EXIT
if scripts/check.sh >"$OUT" 2>&1; then
  rm -f "$COUNTER"
  # Zapisz odcisk tylko, gdy kod nie zmienił się w trakcie testów.
  if [ -n "$FP" ] && [ "$FP" = "$(fingerprint)" ]; then echo "$FP" >"$PASSED"; fi
  exit 0
fi

echo $((FAILS + 1)) >"$COUNTER"
{
  echo "scripts/check.sh nie przechodzi (próba $((FAILS + 1)) z $MAX_FAILS). Napraw przyczynę w kodzie, nie osłabiaj testów ani skryptu."
  # skrót: od linii "Czas:" (lista porażek), a gdy jej nie ma, ostatnie 40 linii
  if grep -q '^Czas:' "$OUT"; then sed -n '/^Czas:/,$p' "$OUT" | head -n 80; else tail -n 40 "$OUT"; fi
} >&2
exit 2
