# scripts/ci/

Każdy plik `.js` / `.mjs` z tego folderu `scripts/check.sh` uruchamia jako osobny krok bramki (lokalnie, w haku Stop i w CI). Plik kończy się kodem 0, gdy wszystko przeszło.

- Nowy test do bramki: dodaj tu plik (sam test albo mały plik, który go uruchamia). `scripts/check.sh` jest zablokowany dla agentów i nie trzeba go zmieniać.
- Usunięcie pliku stąd albo wyłączenie w nim testu osłabia bramkę: recenzja PR to blokuje, chyba że Mateusz się zgodził.
- Testy przeglądarkowe dostają `APP_URL` z działającym serwerem testów.
- Test w kilku przeglądarkach uruchamiaj przez `runEach` z `scripts/ci-run.mjs`: ustawia WebKitowi na serwerze bez karty graficznej szybsze malowanie i puszcza wszystkie warianty, także gdy jeden padnie.
- Czekaj na sygnał, nie na zegar: „tabela narysowana” (`settled()` w `paste-cells-playwright.js`) zamiast sztywnej przerwy, a progi czasowe aplikacji sprawdzaj na zegarze strony (`scripts/page-clock.js`). Na zajętym serwerze klatka potrafi przyjść po sekundzie.
- Po skończonej części testu zamykaj jej stronę: każda otwarta zabiera serwerowi procesor i pamięć.
- Porażki wypisuj w liniach z `✗`, bo tylko takie `scripts/check.sh` pokazuje przy kroku niestabilnym.
- Koło poleceń dzieli na trzy kroki `scripts/quick-wheel-ci.mjs`; nowy `scripts/quick-wheel*.js` wchodzi sam.
