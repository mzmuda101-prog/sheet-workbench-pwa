---
name: verify
description: Jak naprawdę sprawdzić zmianę w Sheet Workbench przed uznaniem jej za gotową. Uruchom aplikację, przejdź przez zmienione miejsce na telefonie 390x844 (WebKit) i na komputerze (Chromium), spróbuj jednej rzeczy, która ma się nie udać, i zrób zrzut ekranu jako dowód. Używaj po każdej zmianie widocznej dla użytkownika, przed PR i zawsze, gdy ktoś pyta, czy coś działa.
---

# Sprawdzenie zmiany w aplikacji

Testy przechodzą, a ekran i tak może być zepsuty. `scripts/check.sh` mówi, że nic się nie sypie;
ten skill pokazuje, że zmiana działa tam, gdzie człowiek ją zobaczy. Gotowe = `scripts/check.sh`
przechodzi i masz dowód z tego skilla (zrzuty + krótki opis, co zobaczyłeś).

## 1. Start aplikacji

Serwer dla sprawdzania ręcznego (port 7827, osobny od testów na 4175):

```
curl -s -o /dev/null -w "%{http_code}" http://127.0.0.1:7827/   # 200 = już działa
python3 scripts/test-server.py 7827 &                            # inaczej uruchom w tle
```

Pusta strona = zajrzyj do konsoli (`errors`); WebKit nie wpuszcza na niektóre porty (np. 4190).
Po sprawdzeniu zatrzymaj tylko ten serwer, który sam uruchomiłeś.

## 2. Sterownik przeglądarki

Jedno narzędzie do wszystkiego: `node scripts/tester/drive.mjs`. Każde wywołanie zwraca JSON,
zrzuty trafiają do `output/testerzy/<przebieg>/<imię>/shot-NNN.png` (katalog `output/` jest poza gitem).

```
node scripts/tester/drive.mjs start <imię> --device=iphone|iphone-landscape|ipad|desktop --run=<przebieg> [--theme=dark|light] [--engine=webkit|chromium]
node scripts/tester/drive.mjs look <imię>          # zrzut PNG + elements [{i, role, name, state, x, y, w, h}] + app (plik, arkusz, komórka, formuła, karta wstążki) + checks + downloads
node scripts/tester/drive.mjs tap <imię> --el=<i>  # albo --xy=x,y (piksele CSS jak na zrzucie — tak stukasz w komórki siatki) albo "tekst przycisku"
node scripts/tester/drive.mjs tap <imię> --xy=x,y --right   # prawy klik (menu komórki na komputerze)
node scripts/tester/drive.mjs hold <imię> --xy=x,y [--ms=600]   # przytrzymanie palcem (menu komórki na telefonie/iPadzie)
node scripts/tester/drive.mjs open-file <imię> scripts/fixtures/excel-parity.xlsx   # wybór pliku (po stuknięciu „Otwórz” albo wprost)
node scripts/tester/drive.mjs type <imię> "tekst"
node scripts/tester/drive.mjs clear <imię>         # wyczyść aktywne pole tekstowe
node scripts/tester/drive.mjs key <imię> Enter     # jak w Playwright: Enter, Tab, F2, Escape, Delete, ArrowDown, Shift+ArrowRight, ControlOrMeta+z
node scripts/tester/drive.mjs drag <imię> x1,y1 x2,y2 [--hold=ms]   # na dotyku palcem (zaznaczanie, uchwyt wypełniania); --hold = postój przed ruchem
node scripts/tester/drive.mjs scroll <imię> 400    # w dół; --dx=300 w bok; --xy=x,y nad przewijanym miejscem (np. siatką)
node scripts/tester/drive.mjs paste <imię> --text="a\tb\n1\t2"
node scripts/tester/drive.mjs select <imię> --el=<i> "<opcja>"
node scripts/tester/drive.mjs rotate <imię>        # obrót ekranu
node scripts/tester/drive.mjs offline <imię> on    # albo off; bez sieci NIE rób reopen (strona się nie wczyta — to ograniczenie testu)
node scripts/tester/drive.mjs reopen <imię>        # zamknij kartę i otwórz apkę ponownie (wersje robocze, ostatnie pliki)
node scripts/tester/drive.mjs text <imię>          # plik, komórka, formuła, widoczne wiersze siatki (kolumny rozdzielone „|”), treść okna
node scripts/tester/drive.mjs wait <imię> 1000
node scripts/tester/drive.mjs errors <imię>        # błędy JS i konsoli od ostatniego sprawdzenia
node scripts/tester/drive.mjs feel <imię>          # pomiary odczucia z całej sesji (wywołaj przed stop!)
node scripts/tester/drive.mjs stop <imię>
```

Zapisany plik ląduje w `output/testerzy/<przebieg>/<imię>/pobrane/` (ścieżka w `downloads` z `look`).
Sprawdzenie zapisu = `open-file` tej ścieżki i porównanie z tym, co było na ekranie.
Dane do otwierania: pliki z `scripts/fixtures/` i `scripts/stress-test-workbench.xlsx` (powstaje przy
`scripts/check.sh`). Prywatnych plików użytkownika nie otwieraj.

Pętla pracy: `look` → obejrzyj zrzut narzędziem Read (nie zgaduj z samej listy elementów) → czynność →
`look`. Co kilka czynności `errors`. Pole `checks` z `look` (`overflowX`, `clipped`, `tinyTargets`) to
podejrzenia, nie wyrok: sprawdź je na zrzucie.

## 3. Co przejść

1. Telefon: `start <imię> --device=iphone --run=<przebieg>` (390x844, WebKit, dotyk).
2. Komputer: `start <imię>-pc --device=desktop --run=<przebieg>` (Chromium, 1440x900).
3. Na obu: otwórz plik, dojdź do zmienionego miejsca zwykłą drogą użytkownika (nie przez `eval`),
   wykonaj zmienioną czynność i sprawdź wynik na ekranie oraz w `text`.
4. Gdy zmiana dotyka układu: nic nie jest ucięte po cichu, nic nie wychodzi poza ekran, cele dotykowe
   nie są za małe (`checks.tinyTargets`). Gdy dotyka zapisu: zapisz, otwórz zapisany plik ponownie
   i porównaj. Gdy dotyka offline lub service workera: `offline on`, powtórz czynność, `offline off`.
5. Jeśli zmiana jest tylko w jednym silniku (np. błąd Safari), dołóż `--engine=` i sprawdź oba.

## 4. Jedna próba, która ma się nie udać

Wybierz jedną czynność, którą zmiana powinna odrzucić albo obsłużyć łagodnie, i zrób ją naprawdę:
zły format wartości, pusty wiersz, bardzo długi tekst, formuła z błędem, anulowanie w połowie, cofnięcie
(`ControlOrMeta+z`) po zmianie. Oczekiwany wynik: czytelny komunikat albo bez zmian w danych, żadnego
błędu w `errors`. Opisz, co próbowałeś i co się stało. Jeśli nic nie przychodzi do głowy, sprawdź
cofnięcie zmiany i ponowne otwarcie (`reopen`).

## 5. Dowód

Przed `stop`: `errors` (ma być puste) i `feel`. W podsumowaniu podaj: urządzenia i silniki, ścieżki
zrzutów (po jednym z telefonu i z komputera, pokazujące efekt zmiany), wynik próby negatywnej oraz
wynik `errors`. Zrzuty zostają w `output/testerzy/` i nie trafiają do gita; do opisu PR wklej ścieżki
albo dołącz obrazy, jeśli zmiana jest wizualna. Na koniec `node scripts/tester/drive.mjs stop <imię>`
dla każdej sesji, także po błędzie.

Sprawdzenie nie zastępuje testu: gdy znajdziesz błąd, dopisz test w `scripts/` (Chromium + WebKit,
telefon 390 px, gdy dotyczy UI), zanim go naprawisz.
