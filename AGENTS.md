# Sheet Workbench — instrukcje dla agentów AI

PWA do pracy z plikami Excela (.xlsx) w przeglądarce, także offline i na telefonie lub iPadzie.
Czysty JavaScript, HTML i CSS bez frameworka; esbuild tylko skleja pliki do `dist/`.
Rzeczy, które widać w kodzie (struktura folderów, nazwy modułów), tu pomijamy.

## Jak pracujemy

Zmiany idą przez PR, bo `main` jest produkcją: push na `main` od razu wdraża aplikację na Vercel,
a repo nie ma innej siatki bezpieczeństwa niż CI. Scala Szeregowy, gdy wszystko jest zielone,
więc agent nigdy nie pushuje na `main` i nie scala PR.

Zadanie jest gotowe, gdy `scripts/check.sh` przechodzi i skill `verify` pokazuje dowód (zrzuty
z telefonu i komputera). Ten sam skrypt odpala CI i hak Stop, więc nie ma sensu go omijać:
jeśli test pada, naprawia się przyczynę, a nie test ani skrypt (`scripts/check.sh`,
`.claude/hooks/` i `.github/workflows/` są zablokowane do edycji z tego powodu).
Nowy test do bramki dodaje się jako plik w `scripts/ci/` (opis w `scripts/ci/README.md`); `scripts/check.sh` sam go uruchomi.

W tym folderze może równolegle pracować inna sesja, więc na początku sprawdź `git status` i `git log -3`
i nie nadpisuj cudzych niezacommitowanych zmian.

Wydanie (numer wersji, wpis „Co nowego”, format commita) opisuje skill `release`.
Commity i PR piszemy po polsku, bez emoji i bez nazw prywatnych plików użytkownika.

## Excel i Word jako wyrocznia

Zachowanie wzorowane na Excelu sprawdzaj w prawdziwym Excelu (AppleScript: `formula local`,
`string value`, `number format`), bo pamięć i intuicja mylą się w szczegółach. Wynik zapisz
w komentarzu lub teście jako „wyrocznia Excela”. To samo dotyczy Worda, gdy zachowanie ma być
zgodne z nim. Zamykaj tylko skoroszyty, które otworzyłeś sam, po nazwie, bo `close every workbook`
zamknęłoby pracę użytkownika.

## Uruchomienie i testy

`npm run dev` startuje aplikację na http://127.0.0.1:3000, a serwer testów działa na porcie 7821
(4175 używa `scripts/check.sh`, 7827 skill `verify`). WebKit nie wpuszcza na niektóre porty,
np. 4190, i pokazuje wtedy pustą stronę, więc przy pustej stronie zajrzyj do konsoli.

`npm test` sam pomija kroki, których zmiana nie dotyczy (`scripts/test-impact.mjs`); `npm test -- słowo`
puszcza tylko pasujące, `-- --dry` pokazuje plan, `-- --why` powody. Przy małej zmianie wystarczą
testy powiązane. `npm run test:all` jest długi, więc puszczaj go tylko przed dużym wydaniem lub przy
zmianach przekrojowych i uprzedź, zanim uruchomisz cokolwiek dłuższego niż kilka minut.

Nowa funkcja dostaje nowy test w `scripts/` (Chromium i WebKit, a przy zmianach UI także telefon 390 px).
Testy starego silnika tabeli wymuszają `virt=0`, bo domyślnie działa nowy (wirtualizacja).

## Układ i dotyk

Układ sprawdzaj na telefonie 390×844 (WebKit) i na komputerze. Cele dotykowe mają co najmniej 36 px
(tester ostrzega poniżej tej miary), bo na iPadzie i telefonie mniejsze trudno trafić palcem.
To, co może się nie zmieścić, przewija się, bo nic nie wolno ucinać po cichu.

Wyjątki od zwykłych zasad, których nie widać w kodzie:

- Każde `:hover` stoi w `@media (hover: hover)`, żeby na dotyku nie zostawał lepki stan.
- Ramki fokusu przycisków robimy przez `:focus-visible` lub `.kbd-focus`, bo przyciski mają
  `tabindex="0"` i w Safari zwykłe stuknięcie daje im fokus.
- Podpowiedzi idą przez `data-hint` (cursor-hint), nie przez `title`.
- Litery nie są skrótami klawiszowymi, bo klawiatury tabletowe je przechwytują; F1–F12 tylko jako alias.
- Na Macu i iPadzie skróty używają tylko ⌘, a Control zostaje wolny (decyzja Mateusza, 2026-11-20).
  W kodzie piszemy `swbMod(e)` zamiast `e.ctrlKey || e.metaKey`, „zwykły klawisz” znaczy bez Controla
  i ⌘, a napisy ze skrótami budujemy przez `swbKeysText()`. Testy naciskają `ControlOrMeta+…`
  (`scripts/mac-keys-playwright.js`).
- Jedna funkcja ma jedno miejsce w UI (karta, menu lub panel); duplikat tylko z dobrym powodem
  i po uzgodnieniu, np. w menu kontekstowym.
- Bez emoji w UI, kodzie i commitach.

## Koło poleceń

Koło (środkowy przycisk, Q, dwa palce na tablecie) i jego edytor (zębatka pod kołem) to wspólny moduł `app/quick-wheel.js`
(+ `styles/quick-wheel.css`), który ma być IDENTYCZNY w sheet-workbench-pwa i documents-workbench-pwa: zmianę robi się w jednym
repo i przenosi 1:1, a dane aplikacji podaje tylko cienki plik (`app/quick-wheel-sheet.js`). API opisuje README na górze modułu.

Rejestr koła to `quick-wheel-sheet.js`. Polecenia wstążki wykrywa `discoverRibbon()` z przycisków `#rbCmds`, więc po dodaniu
przycisku do wstążki zwykle nie trzeba nic robić: sam pojawia się w edytorze (nie w „ostatnich”, bo te odpalają się bez potwierdzenia). Wykryte polecenie jest domyślnie
„auto”: da się je wybrać w kole, ale szybki ruch (tryb ekspercki) go nie uruchamia. Polecenia zmieniające dane
(Wklej, Wypełnij…) mają w `RB_DANGER` flagę `danger`. Wpis w rejestrze (`POOL`, pole `rb` = klucz
przycisku) dodajesz tylko po to, by nadać opis, skrót, miejsca albo uznać polecenie za bezpieczne (bez `auto`), oraz dla poleceń
spoza wstążki; polecenie niszczące dostaje `danger: true`.

## Dymki

Stos, gest palcem, rozwijanie i czas znikania dymków to wspólny moduł `app/toast-stack.js` (+ `styles/toast-stack.css`,
test `scripts/toast-gesture-playwright.js`), IDENTYCZNY w obu aplikacjach, na tych samych zasadach co koło. Treść dymka buduje
`toast()` w `core.js`; szczegóły błędu podaje się w `details`, a nie dopisuje do komunikatu.

## Sprawdzanie kodu

`npm run check` uruchamia TypeScript na całym `app/` i `sw.js` (`checkJs` w `jsconfig.json`, bez wpływu
na build) i musi dawać 0 błędów. Typy elementów opisuj przez JSDoc zgodnie ze znacznikiem w `index.html`.
`npm run lint` (Biome) łapie tylko reguły na prawdziwe błędy.

`node scripts/ci/typy-scisle.mjs` (krok bramki) pilnuje ostrzej, bo zwykły `check` nie widzi możliwego `null`: kluczowe moduły
(zapis i łatanie `.xlsx`, formuły, anonimizacja, otwieranie, cofanie) muszą przejść sprawdzenie null/undefined, a każdy nowy plik
`.js` i `.mjs` w `app/` także opis typów parametrów w JSDoc. Listy wyjątków w tym pliku mają tylko maleć. Gdy `tsc` coś zgłasza,
popraw kod albo opisz typ (`X | null`, nie `any`); `@ts-ignore`, `@ts-expect-error` i `@ts-nocheck` bramka odrzuca.
