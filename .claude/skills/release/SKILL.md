---
name: release
description: Procedura wydania Sheet Workbench: numer wersji, wpis "Co nowego" (SWB_WHATS_NEW, PL + EN), format commita i PR. Używaj, gdy zmiana ma trafić do użytkowników, czyli przy każdym wydaniu, podbiciu wersji albo prośbie o tekst commita. Pamiętaj, że scalenie PR do main od razu wdraża produkcję na Vercel.
---

# Wydanie

Wydanie idzie przez PR. Scalenie PR do `main` = wdrożenie na produkcję (Vercel), więc nic nie trafia
do `main` bezpośrednio, a scala dopiero Szeregowy, gdy `scripts/check.sh` i CI są zielone.

## 1. Wersja

Schemat `vMAJOR.MM.PP`. Podbijasz jednym poleceniem, które zmienia wersję we wszystkich plikach naraz
(`?v=` przy zasobach, `CACHE_VERSION` w `sw.js`, `APP_BUILD_VERSION` w `app/core.js`):

- `npm run release` — +1 (drobna poprawka),
- `npm run release -- skok` — do najbliższej okrągłej ...0 lub ...5 (większy etap),
- `npm run release -- minor` — duża nowa funkcja lub przebudowa,
- `npm run release -- major` — przełom (rzadko).

Przed podaniem numeru sprawdź `git log -3` i `git fetch origin main && git log -3 origin/main`: jeśli ten
numer już poszedł (na `main` albo w innym otwartym PR), podbij wersję jeszcze raz, żeby nie powstały dwa
wydania o tym samym numerze.

## 2. Wpis "Co nowego"

Gdy zmiana jest widoczna dla użytkownika, dodaj wpis na samej górze `SWB_WHATS_NEW` w `app/app-settings.js`,
z numerem nowej wersji. Pisz prosto, językiem korzyści (co użytkownik zyskuje, nie co zmieniono w kodzie),
po polsku (`pl`) i po angielsku (`en`). Bez wpisu starzy użytkownicy dostają stare nowości.
`npm run release` ostrzega, gdy wpisu brakuje. Czysto techniczne wydanie (CI, refaktor, testy) nie
potrzebuje wpisu.

## 3. Sprawdzenie

`scripts/check.sh` przechodzi, a skill `verify` pokazuje dowód z telefonu (390x844) i komputera.
Przy dużym wydaniu dodatkowo `npm run test:all` (długi: uprzedź przed uruchomieniem).

## 4. Commit i PR

Format commita: `typ(sheet): krótki tytuł po polsku (vX.YY.ZZ)`, potem punkty `- …`.
Typy jak w historii repo: `feat`, `fix`, `perf`, `chore`. Bez nazw prywatnych plików użytkownika,
bez emoji, bez dopisków o AI i "Generated with".

Wydanie to PR z gałęzi na `main`. W opisie PR: co zmienia się dla użytkownika, numer wersji i wynik
`verify`. Sam PR otwierasz i pilnujesz zielonego CI, ale go nie scalasz.
