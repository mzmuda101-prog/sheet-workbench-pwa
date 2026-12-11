# Audyt testerów AI — Sheet Workbench

Potwierdzone znaleziska z przebiegów `/testerzy` (`.claude/commands/testerzy.md`). Zrzuty leżą
lokalnie w `output/testerzy/<przebieg>/` (poza gitem).

## Znaleziska

| Nr | Waga | Urządzenie | Znalezisko | Źródło | Zrzut | Stan |
|----|------|------------|------------|--------|-------|------|
| 1 | Ważny (Krytyczny, jeśli tak samo na iPhonie) | iPhone (WebKit) | Wpisywanie: stuknięcie w wiersz z listy „Który wiersz?” nic nie robi — `pointerdown` z `preventDefault()` w `entry.js:796` blokuje w WebKit `click` po dotyku; w Chromium działa. Testy klikają myszą, więc nie łapią. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t5-magazynier/shot-006.png` | naprawione v1.14.18 (do potwierdzenia na prawdziwym iPhonie) |
| 2 | Ważny | komputer | Wytnij blok i wklej w innym arkuszu: wkleja się tylko część (kolumny poza zakresem arkusza docelowego giną po cichu; 6 wyciętych → „Wklejono komórek: 3”), a źródło zostaje nietknięte. | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-3/shot-008.png` | naprawione v1.14.18 — wklejanie ostrzega i mówi o kopii; prawdziwe przenoszenie między arkuszami = osobna funkcja |
| 3 | Ważny | wszystkie | Formuły bez zapisanego wyniku (pliki ze skryptów/innych programów) pokazują 0 zamiast wyniku, np. `=C2-B2` → 0; Excel liczy je przy otwarciu. Apka przelicza tylko po zmianie. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t4-porzadki/shot-002.png` | naprawione v1.14.18 |
| 4 | Ważny | iPhone | Wpisywanie zapisuje datę bez formatu kolumny: podgląd i komórka „11-12-26”, po zapisie i otwarciu „12/11/26”, reszta kolumny `dd.mm.rrrr`. | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-1/shot-010.png` | naprawione v1.14.18 (format 14/22 po polsku, wyrocznia Excela) |
| 5 | Ważny | iPhone | Tekst wpisany w polu szukania w panelu Filtry nie filtruje, dopóki nie naciśnie się Enter — po zamknięciu panelu tabela jest pełna i nic nie mówi, że filtr czeka. | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-4/shot-008.png` | naprawione v1.14.18 |
| 6 | Ważny | iPhone (i wszędzie bez zamrożenia w pliku) | Po przewinięciu w dół/w bok znikają litery kolumn, wiersz nagłówka i numery wierszy — przyklejone są tylko, gdy plik ma zamrożone wiersze (w Excelu litery i numery są zawsze). | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-4/shot-009.png` | naprawione v1.14.18 (litery) + v1.14.19 (numery wierszy przyklejone po lewej zawsze) |
| 7 | Ważny | iPhone poziomo | Przy 390 px wysokości wstążka i paski zajmują ~145 px: widać ~5 wierszy, karty arkuszy są poza ekranem. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t2-kierowca/shot-023.png` | naprawione v1.14.19 — minimum wysokości tabeli ≤ pół ekranu, wstążka chowa się przy przewijaniu na niskim ekranie, panel boczny = nakładka zamknięta na starcie |
| 8 | Ważny | iPhone | Kolejka Wpisywania („A-09, B-10, C-11”) nie znajduje wierszy po fragmencie nazwy (3× „brak w arkuszu”), choć pojedyncze „A-05” znajduje „Zadanie A-05”. | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-5/shot-005.png` | naprawione v1.14.19 |
| 9 | Drobny | komputer | Po wpisaniu adresu w polu nazwy i Enter fokus zostaje w polu — ⌘C/⌘X/⌘V nie trafiają w siatkę (Excel wraca do siatki). | testerzy 2026-12-11-0014 | `output/testerzy/spr-2026-12-11/spr-3/shot-005.png` | odrzucone po sprawdzeniu — fokus zostaje tylko przy adresie poza tabelą (jak Excel) |
| 10 | Drobny | wszystkie | Wklejone komórki po zapisie mają jawny styl Calibri i apka rysuje je czcionką zastępczą, a resztę (styl domyślny) czcionką apki — w Excelu wyglądają tak samo. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t3-planista/shot-034.png` | naprawione v1.14.19 |
| 11 | Drobny | iPhone, iPad | Cele dotykowe < 44 px: Zamknij w Wpisywaniu/Spisywaniu 30 px, górny pasek w poziomie 26–28 px, przyciski przy szukaniu 28–33 px, listy w kolejce 26 px. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t5-magazynier/shot-019.png` | naprawione v1.14.19 |
| 12 | Drobny | iPhone | Spisywanie: dymek „Wszystko spisane” zasłania Postęp/Pola/Zamknij, a po ostatnim wierszu apka przeskakuje dalej bez wyraźnego końca. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t1-spisywanie/` | naprawione v1.14.19 |
| 13 | QoL | iPad, komputer | Brak wstawiania i usuwania wiersza w środku arkusza (jest tylko „+ Nowy wiersz” na końcu). | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t3-planista/shot-012.png` | w toku — etap 1 (rdzeń: wiersze i kolumny, wyrocznia Excela) gotowy, etap 2 (polecenia w UI) następny |
| 14 | QoL | iPhone | Cofnięcie wpisu tylko z krótkiego dymka — w „Ostatnie wpisy” brak Cofnij. | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t5-magazynier/shot-024.png` | naprawione v1.14.19 |
| 15 | QoL | iPad | Kopiuj nie daje żadnej informacji zwrotnej (brak dymka i „mrówek” wokół zaznaczenia). | testerzy 2026-12-11-0014 | `output/testerzy/2026-12-11-0014/t3-planista/shot-007.png` | naprawione v1.14.19 — dymek, gdy brak komórki; panel-nakładka zamyka się po wczytaniu pliku |

## Odczucie między przebiegami

- **2026-12-11-0014** (6 testerów, 4 ukończyło): wysiłek 3,0 · pewność 3,5 · płynność 4,0 · wygoda jak w Excelu 2,8; 236 czynności, reakcja mediana 16 ms, p90 41 ms, 0 wolnych. Najgorzej: telefon poziomo, porządki arkuszy na komputerze (wygoda 2).
