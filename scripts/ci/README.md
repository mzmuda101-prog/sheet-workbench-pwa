# scripts/ci/

Każdy plik `.js` / `.mjs` z tego folderu `scripts/check.sh` uruchamia jako osobny krok bramki (lokalnie, w haku Stop i w CI). Plik kończy się kodem 0, gdy wszystko przeszło.

- Nowy test do bramki: dodaj tu plik (sam test albo mały plik, który go uruchamia). `scripts/check.sh` jest zablokowany dla agentów i nie trzeba go zmieniać.
- Usunięcie pliku stąd albo wyłączenie w nim testu osłabia bramkę: recenzja PR to blokuje, chyba że Mateusz się zgodził.
- Testy przeglądarkowe dostają `APP_URL` z działającym serwerem testów.
