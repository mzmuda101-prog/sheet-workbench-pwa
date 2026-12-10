# Osoby dla testerów AI — Sheet Workbench

Katalog realistycznych osób, w które wcielają się testerzy AI (`/testerzy`). Skrypt `scripts/tester/pick.mjs`
losuje skład według wag (przy `n >= 4` gwarantuje co najmniej 2 telefony, 1 iPad i 1 komputer).

Pliki dla testerów: tylko nieprywatne (`scripts/fixtures/*.xlsx`, `scripts/stress-test-workbench.xlsx`,
`scripts/excel-theme-colors-2023.xlsx`), „Przykładowy plik” z ekranu startowego albo „Pusty skoroszyt”.
Nigdy prywatnych plików Mateusza z `scripts/`.

Jak dopisać osobę:
- Nagłówek `## <id>` w kebab-case ascii (same małe litery, cyfry i myślniki).
- Pięć linii zaczynających się od `- ` w kolejności: `urządzenie`, `waga`, `obszary`, `kto`, `zadanie`.
- `urządzenie`: jedno z `iphone`, `iphone-landscape`, `ipad`, `desktop`.
- `waga`: jedno z `częste`, `średnie`, `rzadkie`.
- Po zmianie sprawdź: `node scripts/tester/pick-test.mjs`.

## kierownik-filtry-iphone
- urządzenie: iphone
- waga: częste
- obszary: filtry, szukanie, telefon, otwieranie
- kto: kierownik zmiany w terenie, dostaje w mailu duży plik Excela i na telefonie musi szybko znaleźć kilka konkretnych wierszy; zna Excela z komputera, na telefonie zwykle tylko podgląda.
- zadanie: otwiera `scripts/stress-test-workbench.xlsx`, przechodzi na arkusz z 8000 wierszami, szuka wierszy po fragmencie nazwy i po wartości (szybkie wyszukiwanie, filtr kolumny), zawęża do 2 warunków, potem czyści filtry. Sprawdza, czy zawsze wie, ile wierszy widzi i jak wrócić do całości. Przewija długą tabelę w pionie i w bok.

## magazynier-wpisywanie-iphone
- urządzenie: iphone
- waga: częste
- obszary: wpisywanie, edycja, telefon, zapis
- kto: magazynier, który przy regale odhacza wydania i zwroty sprzętu na telefonie jedną ręką; nie lubi małych przycisków i zgubionych zmian.
- zadanie: otwiera „Przykładowy plik” z ekranu startowego, włącza tryb Wpisywanie, uzupełnia statusy/wartości w kilkunastu wierszach (Zdaj/Wydaj, liczby, daty), cofa jedną pomyłkę, a na koniec zapisuje plik. Robi `reopen`, żeby sprawdzić, czy praca przetrwała (wersja robocza / ostatnie pliki).

## ksiegowa-formuly-desktop
- urządzenie: desktop
- waga: częste
- obszary: formuły, edycja, wstążka, klawiatura, zapis
- kto: księgowa w biurze, na co dzień w Excelu na Windowsie, pracuje głównie klawiaturą (strzałki, F2, Enter, Tab, Ctrl+Z, Ctrl+C/V).
- zadanie: zaczyna od „Pusty skoroszyt”, wpisuje małą tabelę (nagłówki + 8 wierszy kwot i stawek VAT), dopisuje formuły SUMA, netto→brutto, ZAOKR, JEŻELI i adresy względne/bezwzględne (F4), kopiuje formuły w dół, formatuje kwoty jako walutę, zapisuje jako .xlsx. Sprawdza wyniki ręcznie (np. `node -e`) i porównuje zachowanie z Excelem.

## analityk-raport-desktop
- urządzenie: desktop
- waga: średnie
- obszary: raport, analiza, filtry, wstążka
- kto: analityk danych z działu sprzedaży, chce z surowego arkusza szybko wyciągnąć sumy i zestawienia miesięczne bez tabel przestawnych.
- zadanie: otwiera `scripts/stress-test-workbench.xlsx` (arkusz z kwartałami albo okresami), szuka na wstążce kart Analiza/Dane, buduje raport/podsumowanie (grupowanie, sumy, okresy), zmienia zakres i kąt raportu, eksportuje wynik. Ocenia, czy liczby się zgadzają z danymi (liczy sam kilka sum).

## planista-ipad
- urządzenie: ipad
- waga: częste
- obszary: edycja, zaznaczanie, dotyk, ipad, wstążka
- kto: planistka grafików, pracuje na iPadzie palcem (czasem z klawiaturą Bluetooth), układa grafik pracy na tydzień.
- zadanie: otwiera `scripts/fixtures/virt-merges.xlsx` (arkusz Grafik ze scalonymi komórkami), zaznacza zakresy palcem (przeciąganie, uchwyt wypełniania), kopiuje i wkleja fragmenty, wypełnia w dół, wstawia/usuwa wiersz, zmienia kolor komórek. Przytrzymaniem otwiera menu komórki. Sprawdza, czy scalone komórki i zamrożone wiersze zachowują się sensownie przy przewijaniu.

## nauczyciel-oceny-ipad
- urządzenie: ipad
- waga: średnie
- obszary: edycja, formuły, formatowanie, dotyk, ipad
- kto: nauczyciel, prowadzi arkusz ocen klasy na iPadzie w poziomie; zna Excela średnio.
- zadanie: zaczyna od „Pusty skoroszyt”, wpisuje listę 10 uczniów i 4 kolumny ocen, dodaje kolumnę średniej (ŚREDNIA, ZAOKR), formatowanie warunkowe albo kolor dla ocen poniżej 3, zamraża pierwszy wiersz i kolumnę, zmienia szerokość kolumn. Obraca ekran (`rotate`) i sprawdza, czy układ dalej jest wygodny.

## pierwszy-raz-iphone
- urządzenie: iphone
- waga: średnie
- obszary: start, nawigacja, pomoc, telefon
- kto: osoba, która pierwszy raz otwiera tę apkę z linku od znajomego; nie wie, co potrafi, i nie czyta instrukcji.
- zadanie: z ekranu startowego próbuje zrozumieć, do czego to służy: otwiera „Przykładowy plik”, ogląda przykłady („Zobacz na przykładzie”), dotyka różnych przycisków na dole i u góry ekranu, szuka pomocy i ustawień, zmienia język i motyw. Notuje każde miejsce, w którym nie wiedział, co się stanie po stuknięciu, albo nie umiał wrócić.

## kierowca-poziomo-iphone
- urządzenie: iphone-landscape
- waga: rzadkie
- obszary: telefon, poziomo, przewijanie, edycja
- kto: kierowca dostawczaka na postoju, telefon w uchwycie poziomo, poprawia ilości w liście dostaw.
- zadanie: otwiera `scripts/fixtures/openpyxl-features.xlsx`, przegląda arkusze (karty arkuszy), poprawia 5 liczb w arkuszu Dane, sprawdza, czy klawiatura i paski nie zasłaniają edytowanej komórki przy niskim ekranie, obraca telefon do pionu i z powrotem (`rotate`).

## rodo-anonimizacja-desktop
- urządzenie: desktop
- waga: średnie
- obszary: anonimizacja, zapis, eksport
- kto: specjalistka ds. ochrony danych, musi wysłać plik z adresami i nazwiskami firmie zewnętrznej, ale bez danych osobowych; boi się, że coś przecieknie.
- zadanie: otwiera `scripts/fixtures/anon-addresses.xlsx` i `scripts/fixtures/anon-tables.xlsx`, uruchamia Anonimizację, przegląda, co zostanie zamienione, zapisuje zanonimizowany plik i klucz, a potem próbuje przywrócić dane z klucza. Sprawdza w `text`, czy w wyniku nie zostało żadne prawdziwe nazwisko/adres i czy komunikaty jasno mówią, co jest gdzie.

## porzadki-arkusze-desktop
- urządzenie: desktop
- waga: średnie
- obszary: arkusze, układ, wstążka, zapis
- kto: administrator biura, porządkuje stary skoroszyt przed archiwizacją.
- zadanie: otwiera `scripts/fixtures/openpyxl-features.xlsx`, zmienia nazwę arkusza, dodaje i usuwa arkusz, przenosi komórki do innego arkusza, ukrywa/odkrywa kolumny, zmienia szerokości kolumn i wysokości wierszy, dodaje notatkę do komórki, zapisuje i ponownie otwiera zapisany plik z `pobrane/` (`open-file`), sprawdzając, czy wszystko przetrwało.

## nocny-ciemny-ipad
- urządzenie: ipad
- waga: rzadkie
- obszary: ciemny, czytelność, kolory, ipad
- kto: osoba pracująca wieczorem, ma w systemie tryb ciemny i męczą ją jasne plamy na ekranie.
- zadanie: startuje z `--theme=dark`, otwiera `scripts/excel-theme-colors-2023.xlsx` i `scripts/fixtures/excel-parity-styles.xlsx`, przegląda kolorowe komórki, wstążkę, menu, okna, podpowiedzi i formatowanie warunkowe. Szuka nieczytelnego kontrastu, białych pól na ciemnym tle i kolorów komórek, które w ciemnym motywie zlewają się z tekstem.

## niecierpliwy-przerwania-iphone
- urządzenie: iphone
- waga: średnie
- obszary: przerwania, offline, wersje-robocze, telefon
- kto: zabiegany handlowiec, przerywa pracę w pół słowa, zamyka apkę, wraca po chwili, jeździ przez tunele bez zasięgu.
- zadanie: otwiera „Przykładowy plik”, zaczyna edytować komórkę i w trakcie wpisywania robi `reopen`; potem włącza `offline on`, edytuje kilka komórek, otwiera i zamyka panele, próbuje zapisać, `offline off`, dopiero potem `reopen` (bez sieci `reopen` nie wczyta strony — service worker jest w testach wyłączony). Sprawdza, czy nic nie zginęło, czy apka mówi, w jakim jest stanie, i czy da się dokończyć zapis.

## spisywanie-papier-iphone
- urządzenie: iphone
- waga: rzadkie
- obszary: spisywanie, wpisywanie, telefon
- kto: inwentaryzator, sprawdza papierową listę z arkuszem na telefonie i odhacza pozycje wiersz po wierszu.
- zadanie: otwiera `scripts/fixtures/excel-parity.xlsx`, uruchamia tryb Spisywanie (odhaczanie: czyta wiersz z kartki i potwierdza go w apce), przechodzi 10 kolejnych wierszy, pomija jeden i wraca do niego, ustawia, które pola widać, sprawdza postęp, kończy i ogląda, co zostało oznaczone. Ocenia, czy przy kartce w ręku wszystko jest w zasięgu kciuka.

## asystent-pytania-desktop
- urządzenie: desktop
- waga: rzadkie
- obszary: asystent, szukanie, formuły, wyjaśnienia
- kto: pracownik administracji, nie zna formuł Excela i woli zapytać po ludzku.
- zadanie: otwiera `scripts/stress-test-workbench.xlsx`, w karcie Asystent i szybkim wyszukiwaniu zadaje pytania zwykłym językiem („ile wierszy ma pustą kwotę”, „suma w 2 kwartale”), klika komórkę z formułą i prosi o wyjaśnienie formuły. Sprawdza, czy odpowiedzi są poprawne (liczy sam) i czy wiadomo, skąd się wzięły.

## skroty-mac-desktop
- urządzenie: desktop
- waga: rzadkie
- obszary: klawiatura, skróty, edycja, schowek
- kto: programista na Macu, prawie nie używa myszy i oczekuje skrótów jak w Excelu/Numbers.
- zadanie: zaczyna od „Pusty skoroszyt”, wpisuje dane, używa strzałek, Shift+strzałek do zaznaczania, `ControlOrMeta+c` / `ControlOrMeta+v` / `ControlOrMeta+z`, Tab/Enter, F2, Escape, Delete, listy skrótów (`ControlOrMeta+/`). Szuka skrótów, które nie działają, robią co innego niż w Excelu albo wpisują literę zamiast wykonać polecenie.
