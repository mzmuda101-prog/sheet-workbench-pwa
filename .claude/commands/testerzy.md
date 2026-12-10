---
description: Zespół testerów AI Sheet Workbench — kilka osób naraz używa apki do prawdziwych zadań, potem segregacja znalezisk
argument-hint: "[liczba=6] [obszar, np. edycja | filtry | formuły | telefon | ipad]"
---

Uruchom przebieg testerów AI dla Sheet Workbench. Argumenty: `$ARGUMENTS`. Pierwsza liczba to liczba
testerów (domyślnie 6), słowo to obszar (`--area`, np. edycja, filtry, formuły, wpisywanie, raport,
anonimizacja, telefon, ipad; puste = przekrój całej apki).
Pracuj w `/Users/mateuszuser/Programistyka/sheet-workbench-pwa`.

## 1. Przygotowanie

- Serwer dla testerów (port `7827`, osobny od testów repo): `curl -s -o /dev/null -w "%{http_code}" http://127.0.0.1:7827/`;
  gdy nie `200`, uruchom w tle `python3 scripts/test-server.py 7827`.
- Pamięć: `memory_pressure | tail -1`. Przy wolnej pamięci < 25% zmniejsz liczbę testerów (min. 2)
  i powiedz o tym. Sterownik i tak nie wpuści więcej niż 6 przeglądarek naraz.
- Sprzątanie po poprzednim razie: `node scripts/tester/drive.mjs stop-all`.
- Przebieg: `R=$(date +%Y-%m-%d-%H%M)`, katalog `output/testerzy/$R/` (`output/` jest w `.gitignore`).

## 2. Skład

- `node scripts/tester/pick.mjs --n=<liczba> [--area=<obszar>]` daje osoby (JSON) z `docs/testerzy/osoby.md`.
- Imię testera: krótkie, ascii, unikalne w przebiegu (np. `t1-kierownik`).
- Testerzy dostają tylko pliki nieprywatne wskazane w zadaniu osoby. Prywatnych plików Mateusza
  (np. w `scripts/` poza `fixtures/`) nie podawaj nigdy.

## 3. Testerzy (równolegle, w tle, lżejszy model)

Dla każdej osoby jeden agent, wszystkie w jednej wiadomości, `run_in_background: true`. Typ agenta
`tester-apki` (model `sonnet` z definicji). Jeśli ten typ nie jest dostępny (sesja sprzed definicji),
użyj `general-purpose` z `model: "sonnet"`. Polecenie dla testera:

```
Najpierw przeczytaj w całości `.claude/agents/tester-apki.md` oraz `docs/testerzy/swiadomie-inaczej.md` i postępuj dokładnie według nich.

imię: <imię>
przebieg: <R>
urządzenie: <device>
motyw: <dark tylko gdy osoba o to prosi, inaczej pomiń>
osoba: <id> — <kto>
zadanie: <zadanie>
limit: 50 czynności
```

Czekaj na powiadomienia o zakończeniu (nie odpytuj w pętli). Po ostatnim:
1. `node scripts/tester/drive.mjs stop-all`
2. `node scripts/tester/summary.mjs <R>` (zbiorcze pomiary `feel` i oceny).

## 4. Segregacja (Ty — koordynator, nie testerzy)

Przeczytaj wszystkie `output/testerzy/$R/*/raport.md` i wynik `summary.mjs`. Dla każdego znaleziska:
1. **Krytyczne i Ważne odtwórz** własną sesją sterownika (`spr-<n>`, to samo urządzenie i kroki),
   oglądając zrzuty. Nie da się odtworzyć → „nieodtworzone”, nie wpisuj. Drobne: odtwórz, jeśli tanie.
2. **Odrzuć**: pozycje z `docs/testerzy/swiadomie-inaczej.md`, ograniczenia samej emulacji (jeśli ciekawe —
   osobno „do sprawdzenia na prawdziwym iPhonie/iPadzie”), gust bez konkretnej przeszkody, błędny odczyt testera.
3. **Połącz duble** (ten sam problem u kilku testerów = jedno znalezisko, wyżej w priorytecie).
4. **Sprawdź poprawność** każdego zgłoszonego „złego wyniku” (policz w Node; zachowanie Excela —
   wyrocznią Excela wg `AGENTS.md`, nie zgadując).
5. `node scripts/tester/drive.mjs stop-all`.

Powracające odrzucenia dopisz do `docs/testerzy/swiadomie-inaczej.md`. Potwierdzone znaleziska dopisz do
tabeli w `docs/AUDYT-TESTERZY.md` (kolejne numery, Źródło `testerzy <R>`, Stan `nowe`, ścieżka zrzutu
z `output/`). Pod tabelą jedna linia odczucia dla przebiegu `<R>`.

## 5. Raport dla Mateusza (w czacie, po polsku, krótko)

- Ilu testerów, ile ukończyło zadanie, czas przebiegu.
- Odczucie: średnie oceny 1–5 i pomiary `feel`, najgorsze miejsca.
- Liczby: zgłoszone → potwierdzone → odrzucone (jedno zdanie dlaczego).
- Potwierdzone od najważniejszych (osobno błędy/niedociągnięcia i pomysły QoL), jedna linia każde, z numerem z tabeli.
- Propozycja, co naprawić najpierw. **Nic nie naprawiaj bez decyzji Mateusza.**

## 6. Naprawa (po decyzji)

Każde znalezisko osobno: `systematic-debugging` → test, który bez poprawki pada (`scripts/*-playwright.js`,
Chromium + WebKit, telefon 390 px gdy dotyczy UI) → poprawka → `npm test -- <obszar>`, `npm run check`,
`npm run lint`. Skill dobierz do rodzaju, gdy coś wnosi: dotyk i telefon `mobile-native`, `gestures`;
wykończenie `emil-design-eng`; skrajne dane `break-ui`; dostępność `accessibility-engineering`.
W tabeli Stan → `naprawione vX.YY.ZZ`. Wydanie jak w `AGENTS.md` (wpis w `SWB_WHATS_NEW`).
