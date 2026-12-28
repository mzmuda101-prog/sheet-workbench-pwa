# Instrukcja dla recenzenta (człowieka lub AI)

Sheet Workbench to PWA do pracy z plikami Excela (.xlsx) w przeglądarce, także offline, na telefonie
i iPadzie. Użytkownicy otwierają własne, często prywatne arkusze i zapisują je z powrotem do .xlsx.
Merge do `main` od razu wdraża produkcję (Vercel), więc recenzja ma łapać to, czego nie złapie CI.
Nie znasz kontekstu: nie zakładaj, że coś jest błędem tylko dlatego, że wygląda dziwnie; sprawdź w kodzie.

## Poważne błędy (zgłaszaj zawsze)

- Utrata lub uszkodzenie danych użytkownika: zapis .xlsx gubi komórki, style, formuły, scalenia, notatki,
  reguły walidacji lub formatowania warunkowego; ponowne otwarcie zapisanego pliku daje co innego niż było
  na ekranie; wersje robocze albo ostatnie pliki znikają po `reopen`; cofnięcie (undo) przywraca zły stan.
- Zły wynik obliczeń: formuły, daty, formaty liczb, sortowanie, filtry, agregacje i raporty zwracają
  inną wartość niż Excel. Zachowanie Excela i Worda ma być zgodne tam, gdzie zmiana go dotyczy
  (komunikaty błędów `#DZIEL/0!`, `###` przy za wąskiej kolumnie, formaty dat PL). Autor ma sprawdzić je
  w prawdziwym Excelu; samo „tak mi się wydaje” nie wystarcza.
- Zepsuty tryb offline lub „Odśwież” service workera: zmiana w `sw.js`, w liście zasobów do precache
  albo w numerze wersji, która sprawia, że aplikacja nie wstaje bez sieci, ładuje mieszankę starych
  i nowych plików albo nie potrafi się zaktualizować (przycisk „Odśwież” nic nie robi lub pętli się).
  Nowy plik w `index.html` bez wpisu w precache i w buildzie `dist/` to ten sam błąd.
- Układ na telefonie 390 px (WebKit): coś ucięte zamiast przewijane, wychodzi poza ekran, zasłonięte
  klawiaturą, cel dotykowy mniejszy niż 36 px, hover działający na dotyku (`:hover` poza `@media (hover: hover)`).
- Prywatność i bezpieczeństwo: dane użytkownika wysyłane poza przeglądarkę, wstrzyknięcie HTML z treści
  komórki (XSS), formuła z pliku wykonana jako kod.

## Wymagany dowód

Każde twierdzenie o zachowaniu kodu podpieraj odwołaniem `plik:linia` (cytat z kodu, nie domysł).
Bez dowodu uwaga jest podejrzeniem, nie znaleziskiem: oznacz ją tak albo ją pomiń. Podaj konkretny
scenariusz (jaki plik, jaka czynność, co wyjdzie zamiast czego). Uwaga o zachowaniu, której nie umiesz
prześledzić w kodzie, to szum.

## Czego nie recenzować

- Plików `package-lock.json`, `lib/` (biblioteki obce) i `dist/` (wynik buildu).
- Tego, co sprawdza CI (`scripts/check.sh`): lint, typy (`npm run check`), wybrane testy,
  czyli to, czy przechodzą. Nie powtarzaj wyniku maszyny.
- Wersji i wpisów „Co nowego” poza tym, czy numer nie zdublował się z innym wydaniem.

## Drobiazgi (najwyżej 5 uwag łącznie)

Styl, nazewnictwo, kolejność, komentarze i drobne uproszczenia to drobiazgi. Zgłoś najwyżej pięć,
najbardziej wartościowych, i oznacz je jako drobne. Nie blokują scalenia.

## Konwencje, o których warto wiedzieć

- Bez frameworka: czysty JavaScript z typami przez JSDoc, który ma przechodzić `npm run check`.
- Nowy plik JS przechodzi `scripts/ci/typy-scisle.mjs` bez dopisywania go do list wyjątków.
- Skróty klawiszowe na Macu i iPadzie używają ⌘, w kodzie przez `swbMod(e)`; nie dodawaj
  `e.ctrlKey || e.metaKey`. Litery nie są skrótami (klawiatury tabletowe).
- Podpowiedzi przez `data-hint`, nie `title`. Bez emoji w UI i kodzie. Jedna funkcja = jedno miejsce w UI.
- Widoczna zmiana wymaga wpisu w `SWB_WHATS_NEW` (`app/app-settings.js`, PL i EN).

## Bramka

- Usunięcie pliku ze `scripts/ci/` albo wyłączenie w nim testu osłabia bramkę: zgłoś to jako poważne, chyba że PR wprost mówi, że Mateusz się zgodził.
