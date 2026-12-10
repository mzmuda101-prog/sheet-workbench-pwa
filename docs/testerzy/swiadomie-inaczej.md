# Świadomie inaczej — Sheet Workbench

Rzeczy, które testerzy AI mogą wziąć za błąd, a są celową decyzją albo znanym ograniczeniem.
Nie zgłaszaj ich (chyba że widzisz w nich inny, konkretny problem). Koordynator dopisuje tu
odrzucone znaleziska, które wracają w kolejnych przebiegach.

## Interfejs i zasady UI
- Podpowiedzi pokazują się jako dymki `data-hint` (nie systemowe `title`); na dotyku tylko część z nich.
- Litery nie są skrótami klawiszowymi (klawiatury tabletowe); F1–F12 tylko jako alias. Na Macu skróty
  wyłącznie z ⌘ — Control jest wolny.
- Jedna funkcja = jedno miejsce (karta wstążki, menu, panel). Brak tego samego polecenia w drugim
  miejscu to decyzja, nie brak. Wyjątek: menu kontekstowe (prawy klik / przytrzymanie) może powtarzać polecenia.
- Wstążka jest na komputerze (szerokość ≥ 769 px); na telefonie te same polecenia są w panelach
  i dolnym pasku — inny układ to nie błąd.
- Kontekstowa karta „Tabela” na wstążce jeszcze nie istnieje (osobny, późniejszy etap).
- Brak emoji w interfejsie — celowo.
- To, co się nie mieści, ma się przewijać; ucięcie bez przewijania JEST błędem.
- Wypełnij w dół/w prawo (⌘D/⌘R, uchwyt) kopiuje wartość i format liczbowy, ale nie wygląd
  (tło, czcionka) — świadome odstępstwo od Excela (`app/autofill.js`).
- Na dotyku przeciągnięcie palcem po komórkach przewija tabelę; zakres zaznacza się uchwytem w rogu
  zaznaczenia (jak w Excelu na iPhonie/iPadzie).
- Ukrywanie wierszy/kolumn, scalanie, wydruk, wykresy itd. — znane braki z `docs/OD-ZERA.md`
  („Braki”); nie zgłaszaj ich jako nowych. Szerokość kolumny = przeciągnięcie krawędzi litery kolumny.
- Spisywanie to odhaczanie wierszy (czytasz i potwierdzasz), nie wpisywanie wartości — do wpisywania
  jest tryb Wpisywanie.

## Ograniczenia emulacji (do sprawdzenia na prawdziwym iPhonie/iPadzie)
- Przeglądarka testera nie ma prawdziwej klawiatury iOS (wysokość, pasek podpowiedzi, przycisk „Gotowe”).
- Otwieranie pliku idzie przez zwykłe okno wyboru (`open-file`); na komputerze sterownik wyłącza
  systemowe okno File System Access, więc „zapisz w miejscu oryginału” nie da się tu sprawdzić.
- Zapis trafia do `pobrane/` testera przez udawane okno zapisu.
- Przytrzymanie i przeciąganie na dotyku to zdarzenia wskaźnika „touch” bez prawdziwej fizyki
  (bez pędu przewijania iOS, bez systemowego menu zaznaczenia tekstu).
- Systemowy schowek iOS i udostępnianie (Share sheet) nie działają w emulacji.
- Bez okna File System Access apka nie ma uchwytu do zapisanego pliku, więc po `reopen` lista
  ostatnich plików może być pusta — sprawdzaj na prawdziwym urządzeniu.
- Service worker jest wyłączony — „offline” sprawdza zachowanie apki bez sieci, nie instalację PWA.
