// @ts-check
// app-settings.js — wersja w menu ⋯, „Co nowego” po aktualizacji i kopia ustawień (.json).
// (audyt QoL 2026-11-06: S12, S13; kontrakt UX z Documents Workbench pkt 5)

// ── S12: wersja i „Co nowego” ────────────────────────────────────────────────
// Krótko, językiem korzyści. Każde wydanie z nowościami dopisuje wpis NA GÓRZE (npm run release
// ostrzega, gdy brakuje wpisu dla nowej wersji). Po aktualizacji okno pokazuje wpisy nowsze niż
// poprzednio widziana wersja; z menu ⋯ — wszystkie.
/** @type {{ v: string, pl: string[], en: string[] }[]} */
const SWB_WHATS_NEW = [
  { v: "v1.17.22", pl: [
    "Pliki otwierają się także zaraz po „Aktualizuj” i przy słabej sieci: aplikacja ma już wszystko, czego do tego potrzebuje, więc nie zatrzymuje się na „Wczytywanie pliku...”.",
    "Gdy plik nie odpowiada, po chwili widać komunikat z przyciskiem „Otwórz plik…”, a następny plik można otworzyć od razu.",
    "Plik z „Ostatnio otwierane” zostaje na liście także wtedy, gdy nie ma do niego zgody. Jeśli otworzy się zapamiętana kopia, aplikacja pokaże jej datę, a „Zapisz” nie nadpisze oryginału.",
  ], en: [
    "Files now open right after “Update” and on a weak connection too: the app already has everything it needs, so it no longer gets stuck on “Loading file...”.",
    "When a file does not respond, you soon see a message with an “Open file…” button, and you can open another file right away.",
    "A file in “Recently opened” stays on the list even when access to it is denied. If a remembered copy opens instead, the app shows its date, and “Save” will not overwrite the original.",
  ] },
  { v: "v1.17.21", pl: [
    "Przykładowy plik pokazuje też wykres: w arkuszu „Podsumowanie” są zamknięte cykle według osoby. Zobaczysz go w panelu „Wykresy” (karta „Wstaw” → „Wykres”).",
  ], en: [
    "The sample file now has a chart: closed cycles per person on the “Podsumowanie” sheet. Open it in the “Charts” panel (“Insert” tab → “Chart”).",
  ] },
  { v: "v1.17.20", pl: [
    "Wykresy da się edytować: ołówek przy wykresie w panelu „Wykresy” zmienia zakres danych, rodzaj, tytuł, tytuły osi, legendę i wartości na wykresie. Widać to od razu, a Cofnij wraca do poprzedniego.",
    "Raport i PDF mogą mieć wykresy z arkusza: zaznacz je w „Zawartości” Raportu.",
    "Wykres zostaje przy swoich danych po zmianie nazwy arkusza, a usunięcie arkusza można cofnąć.",
  ], en: [
    "Charts can now be edited: the pencil next to a chart in the “Charts” panel changes its data range, type, title, axis titles, legend and values. You see it right away, and Undo brings the old one back.",
    "The Report and PDF can include charts from the sheet: tick them under “Contents” in the Report.",
    "A chart keeps its data when you rename a sheet, and deleting a sheet can be undone.",
  ] },
  { v: "v1.17.19", pl: [
    "Pobrany model Asystenta AI zostaje na urządzeniu po aktualizacji aplikacji, więc nie trzeba pobierać go od nowa.",
    "„Usuń pobrany model” działa też po przerwanym pobieraniu i w przeglądarce, która nie uruchomi modelu.",
  ], en: [
    "The downloaded AI assistant model now stays on your device after an app update, so you don't have to download it again.",
    "“Delete downloaded model” now also works after an interrupted download and in a browser that can't run the model.",
  ] },
  { v: "v1.17.18", pl: [
    "W plikach z rzadszymi funkcjami, np. LET albo XIRR, liczby połączone z tekstem mają polski przecinek („Kwota: 1,125”), a tekst „1,125” liczy się jako 1,125, a nie 1125.",
    "TEKST() w takich plikach zaokrągla i pokazuje kwoty, daty i godziny jak polski Excel, także wewnątrz LET.",
  ], en: [
    "In files that use less common functions such as LET or XIRR, the Polish version now writes and reads numbers in text with a decimal comma, like Polish Excel. The English version still uses a point.",
    "In those files, TEXT() in the Polish version rounds and shows amounts, dates and times like Polish Excel, also inside LET.",
  ] },
  { v: "v1.17.17", pl: [
    "Na iPadzie i telefonie łatwiej trafić palcem: kolory w palecie są prawie dwa razy większe, a przyciski wstążki Klasycznej i paska formuły mają wygodny rozmiar.",
    "Kolor tekstu, wypełnienie i Autosumowanie wyglądają teraz jak jeden przycisk ze strzałką, a bez wybranej komórki od razu widać podpowiedź zamiast pustej palety.",
    "Wstążka Klasyczna ma też „Wypełnij w dół” i „Wypełnij w prawo”.",
    "Na telefonie po wybraniu funkcji, np. SUMA, od razu widać formułę i można dopisać zakres. W Raporcie „Wygląd” i „Zawartość” nie zasłaniają się już nawzajem.",
    "Po zmianie języka na angielski tłumaczy się cały pasek, także na telefonie. Ramka scalonej komórki przenosi się w całości przy kopiowaniu i wycinaniu.",
  ], en: [
    "Easier to tap on iPad and phone: palette colors are almost twice as large, and the Classic ribbon and formula bar buttons are a comfortable size.",
    "Font color, fill and AutoSum now look like one button with an arrow, and with no cell selected you get a hint right away instead of an empty palette.",
    "The Classic ribbon now has “Fill down” and “Fill right” too.",
    "On phones, picking a function such as SUM shows the formula right away so you can add the range. In the Report, “Look” and “Contents” no longer cover each other.",
    "Switching the language now translates the whole toolbar, on phones too. Borders of a merged cell carry over completely when you copy or cut it.",
  ] },
  { v: "v1.17.16", pl: [
    "Na telefonie palety kolorów, obramowania i menu Autosumowania otwierają się teraz nad dolnym paskiem, zawsze w całości na ekranie.",
    "Czarne wypełnienie oraz czarny i biały kolor tekstu zostają po zapisaniu pliku .xlsx i jego ponownym otwarciu, a także w Malarzu formatów. Paleta kolorów ma 30 różnych barw z czytelnymi nazwami.",
    "Obramowanie zewnętrzne na scalonej komórce zapisuje w pliku .xlsx wszystkie cztery krawędzie tak jak w Excelu.",
    "Cofnij i Ponów zachowują zaznaczony zakres komórek i oddają kursor do tabeli, a w trybie Podgląd skrót Cofnij nie zmienia już arkusza.",
    "Menu i palety zamykają się same przy zwijaniu lub przełączaniu wstążki, okno „Wstaw funkcję” zamyka się klawiszem Escape także na dotyku, a po paletach i Autosumowaniu można chodzić strzałkami.",
  ], en: [
    "On phones, color palettes, borders and the AutoSum menu now open above the bottom bar, always fully visible on screen.",
    "Black fill and black or white font color now survive saving and reopening .xlsx files, and carry over in Format Painter. The color palette now has 30 distinct colors with clear names.",
    "Outside borders on merged cells now save all four edges to .xlsx just like Excel.",
    "Undo and Redo keep your selected cell range and return focus to the table, and in View mode the Undo shortcut no longer changes the sheet.",
    "Popovers close automatically when collapsing or switching the ribbon, “Insert function” closes with Escape on touch devices too, and color palettes and AutoSum support arrow keys.",
  ] },
  { v: "v1.17.15", pl: [
    "Powrót z tła na iPhonie i Androidzie: gdy system zamknie aplikację w tle, po powrocie w ciągu 12 godzin sama wraca do otwartego pliku, arkusza, miejsca przewinięcia i trybu (np. Wpisywania) — bez klikania „Przywróć”.",
    "Film powitalny gra najwyżej raz na 12 godzin, więc szybki powrót do arkusza jest natychmiastowy, bez czarnego ekranu.",
    "W tle aplikacja zwalnia bezczynne ciężkie moduły, co zmniejsza zużycie pamięci i ryzyko zamknięcia przez telefon.",
  ], en: [
    "Returning from background on iPhone and Android: if the system closes the app in the background, reopening within 12 hours automatically restores your file, sheet, scroll position and mode (such as Entry) without tapping “Restore”.",
    "The intro video plays at most once every 12 hours, so quick returns open straight to your sheet without a black screen.",
    "In the background the app releases idle heavy workers, reducing memory usage and the chance of being closed by the phone.",
  ] },
  { v: "v1.17.14", pl: [
    "Reguły kolorów: „Cały wiersz”. Wybierz kolumnę i warunek, np. status „Pilne”, kwota powyżej 1000 albo termin przed dziś, a pokoloruje się cały wiersz.",
    "Reguły kolorów z datami: przed datą, po dacie, między datami, dziś, wczoraj, w tym tygodniu, w zeszłym miesiącu i inne. W Excelu działają tak samo.",
    "Raport i PDF pokazują kolory z reguł tak jak tabela. W stylu „Oszczędny (cz-b)” zostaje samo pogrubienie i kursywa.",
    "Reguły z Excela „dziś”, „w tym miesiącu” i podobne też kolorują, a tabela pokazuje pogrubienie i kursywę z reguł.",
    "Przełączanie arkuszy: gdy dwa arkusze mają takie same nagłówki, np. „Styczeń” i „Luty”, tabela pokazuje dane właściwego. Wcześniej mogły zostać dane poprzedniego.",
  ], en: [
    "Color rules: “Whole row”. Pick a column and a condition, such as status “Urgent”, an amount above 1000 or a due date before today, and the whole row gets the color.",
    "Color rules with dates: before a date, after a date, between dates, today, yesterday, this week, last month and more. They work the same way in Excel.",
    "Report and PDF show rule colors just like the table. The “Ink saver (B&W)” style keeps only bold and italic.",
    "Excel rules such as “today” or “this month” now show their colors too, and the table shows bold and italic from rules.",
    "Switching sheets: when two sheets have the same headers, such as “January” and “February”, the table now shows the right data. Before, the previous sheet’s data could stay on screen.",
  ] },
  { v: "v1.17.13", pl: [
    "Formuły z całym wierszem, np. =SUMA(1:1;B2), wczytane z pliku przeliczają się od razu po zmianie danych.",
    "„Pokaż tylko takie” działa też dla wartości z podwójną spacją, np. „Jan  Kowalski”. Wcześniej znikał nawet kliknięty wiersz.",
    "iPhone: pasek cyfr pokazuje się nad klawiaturą, a Szukaj zwija się po jej schowaniu.",
    "Zapis: Safari pyta o nazwę pliku tylko raz, a ekran jest zasłonięty od początku zapisywania. „Ostatnio otwierane” pamięta zapisaną wersję, także gdy zaraz otworzysz następny plik.",
    "Anonimizacja: gdy otworzysz inny plik, wstawisz wiersz albo cofniesz zmianę, okno prosi o nowy skan. Zamiany nie trafią do złych komórek.",
  ], en: [
    "Formulas with a whole row, such as =SUM(1:1,B2), loaded from a file now recalculate as soon as the data changes.",
    "“Show only these” now also works for values with a double space, such as “John  Smith”. Before, even the row you clicked disappeared.",
    "iPhone: the number bar shows above the keyboard, and Search closes when you hide the keyboard.",
    "Saving: Safari asks for the file name only once, and the screen is covered from the start of saving. “Recently opened” keeps the saved version even if you open the next file right away.",
    "Anonymization: when you open another file, insert a row or undo a change, the window asks for a new scan, so replacements never land in the wrong cells.",
  ] },
  { v: "v1.17.12", pl: [
    "Nowość na karcie Wstaw: „Wykres”. Zaznacz liczby, wybierz jeden z sześciu rodzajów (kolumnowy, słupkowy, skumulowany, liniowy, kołowy, punktowy) i dodaj. Podgląd widać od razu, a w Excelu to zwykły wykres do dalszej pracy.",
    "Wykresy już zapisane w pliku .xlsx widać teraz w panelu „Wykresy”, na komputerze, iPadzie i telefonie. Zmieniają się same, gdy zmienisz komórkę albo wynik formuły. Dotknij wykresu, żeby odczytać wartość, albo otwórz go na pełnym ekranie.",
    "Dodanie i usunięcie wykresu można cofnąć. Rodzaje, których panel jeszcze nie rysuje, np. 3D i kombinowane, są na liście i zostają w pliku bez zmian.",
  ], en: [
    "New on the Insert tab: “Chart”. Select numbers, pick one of six types (column, bar, stacked, line, pie, scatter) and add it. You see a preview right away, and in Excel it is a regular chart you can keep working on.",
    "Charts already saved in an .xlsx file now show in the “Charts” panel, on computer, iPad and phone. They update by themselves when you change a cell or a formula result changes. Tap a chart to read a value, or open it full screen.",
    "Adding and deleting a chart can be undone. Types the panel does not draw yet, such as 3D and combo charts, are on the list and stay in the file unchanged.",
  ] },
  { v: "v1.17.11", pl: [
    "Zanonimizowana kopia zapisuje się także wtedy, gdy w trakcie jej tworzenia zamkniesz i ponownie otworzysz okno anonimizacji.",
    "„Wyjaśnij formułę” działa też dla warunków z tekstem w dwóch liniach.",
  ], en: [
    "The anonymized copy is now saved even if you close and reopen the anonymization window while it is being created.",
    "“Explain formula” now also works for conditions with text on two lines.",
  ] },
  { v: "v1.17.10", pl: [
    "Test szczelności po anonimizacji sprawdza teraz cały plik: także formuły w komórkach, właściwości, ustawienia skoroszytu, osadzone pliki oraz nazwiska rozbite na kawałki w notatkach, rysunkach i wykresach. Rozpoznaje też ten sam numer zapisany inaczej, np. 600-123-456 i +48600123456.",
    "Zielone „nie ma już oryginalnych danych” pojawia się tylko wtedy, gdy naprawdę nic nie zostało. Gdy nazwisko jest w nazwie arkusza lub nagłówku albo plik ma obrazy, których apka nie czyta, raport mówi o tym wprost.",
    "Czyszczenie właściwości usuwa też miniaturę pierwszej strony sprzed anonimizacji i podpis cyfrowy, bo ma nazwisko podpisującego.",
    "„Przesuń daty” zmienia też daty urodzenia wpisane tekstem, np. 12.03.1985. Raport ostrzega, gdy nazwisko jest w nazwie pliku.",
  ], en: [
    "The leak test after anonymization now checks the whole file: also cell formulas, properties, workbook settings, embedded files, and names split into pieces in notes, drawings and charts. It also recognizes the same number written differently, e.g. 600-123-456 and +48600123456.",
    "The green “no original data left” appears only when nothing really is left. If a name is in a sheet name or header, or the file has images the app can't read, the report says so.",
    "Cleaning file properties also removes the thumbnail of the first page from before anonymization and the digital signature, because it carries the signer's name.",
    "“Shift dates” also changes birth dates typed as text, e.g. 12.03.1985. The report warns when a name is in the file name.",
  ] },
  { v: "v1.17.09", pl: [
    "Przyciski, które coś otwierają (kolory, obramowania, autosuma, Wstaw, Usuń, panele na wstążce), widać teraz jako wciśnięte, dopóki to jest otwarte.",
    "Escape zamyka te menu, a także karty i listę arkuszy na telefonie oraz dodatkowe opcje szukania. Drugie kliknięcie przycisku panelu go zamyka.",
    "Po zamknięciu okna Eksport, „Zapisz jako” i kopii ustawień klawiatura wraca na sensowny przycisk.",
  ], en: [
    "Buttons that open something (colors, borders, AutoSum, Insert, Delete, ribbon panels) now look pressed while it is open.",
    "Escape closes these menus, as well as the tabs and sheet list on the phone and the extra search options. A second click on a panel button closes the panel.",
    "After closing Export, “Save as” or settings backup, keyboard focus returns to a sensible button.",
  ] },
  { v: "v1.17.08", pl: [
    "Raport, „Podsumowanie miesięczne” i PDF czytają tabelę w ten sam sposób, więc pokazują te same liczby. Dotyczy to też tabel, w których te same kolumny powtarzają się kilka razy, np. „Osoba, od, do” dla kolejnych cykli.",
    "Gdy nie da się poznać, co z czym liczyć (np. „Kwota” obok „Kwota 1” i „Kwota 2”), Raport pyta raz, w pasku nad kartką. Do czasu odpowiedzi liczy każdą kolumnę osobno. Odpowiedź zostaje dla tego arkusza, dopóki nie zmienisz nagłówków.",
    "W „Zawartości” Raportu widać teraz „Układ tabeli” i przycisk „Zmień”, którym poprawisz podział kolumn na grupy i rodzaj kolumny albo rozdzielisz „Rata 1, Rata 2”, gdy nie chcesz ich sumować.",
    "Kolumny z różnymi latami, np. „Sprzedaż 2025” i „Sprzedaż 2026”, Raport pokazuje osobno zamiast dodawać je do siebie.",
  ], en: [
    "The report, “Monthly summary” and PDF read the table in the same way, so they show the same numbers. This also covers tables where the same columns repeat, e.g. “Person, from, to” for each cycle.",
    "When it is not clear what belongs together (e.g. “Amount” next to “Amount 1” and “Amount 2”), the report asks once, in a bar above the page. Until you answer, it counts each column separately. The answer stays for this sheet until you change the headers.",
    "The report’s “Content” now shows “Table layout” with a “Change” button, where you can correct the column groups and column type, or separate “Instalment 1, Instalment 2” if you do not want them added up.",
    "Columns for different years, e.g. “Sales 2025” and “Sales 2026”, are shown separately instead of being added together.",
  ] },
  { v: "v1.17.07", pl: [
    "Nowy panel „Reguły kolorów” w Narzędziach głównych: komórka sama zmienia kolor, gdy wartość jest większa, mniejsza, w podanym przedziale, równa, zawiera tekst albo się powtarza. Działa na komputerze, iPadzie i telefonie.",
    "Reguła obejmuje to, co zaznaczysz, a przyciskiem „Cała kolumna” całą kolumnę. Zakres widać przed dodaniem. Każdą taką regułę zmienisz, usuniesz i cofniesz, a w Excelu działa tak samo.",
    "Reguły zrobione w Excelu są na tej samej liście. Rodzaje, których panel jeszcze nie zmienia, np. paski danych, mają dopisek „z Excela” i można je usunąć.",
    "Kolory z reguł liczą się dokładniej jak w Excelu, gdy w kolumnie są teksty, błędy albo puste wyniki formuł.",
  ], en: [
    "New “Color rules” panel on the Home tab: a cell changes color by itself when its value is greater, less, within a range, equal, contains text or repeats. Works on computer, iPad and phone.",
    "A rule covers what you select, or the whole column with the “Whole column” button. You see the range before adding. You can change, delete and undo every such rule, and it works the same in Excel.",
    "Rules made in Excel are on the same list. Types the panel cannot change yet, such as data bars, are marked “from Excel” and can be deleted.",
    "Rule colors now match Excel more closely when a column has text, errors or empty formula results.",
  ] },
  { v: "v1.17.06", pl: [
    "Wstawianie i usuwanie kolumn oraz wierszy nie psuje już reguł kolorów z Excela, które obejmują kilka zakresów naraz, całe kolumny albo całe wiersze. Kolory zostają przy swoich komórkach.",
    "Po usunięciu kolumn z paskami danych albo regułą nowszego typu Excel znowu otwiera zapisany plik.",
    "Anonimizacja zamienia nazwiska także w regułach kolorów, w listach wyboru i ich podpowiedziach oraz w zapamiętanych filtrach. Metoda „Usuń” nie zmienia przy tym reguły w taką, która koloruje wszystko. Kontrola śladów sprawdza teraz również filtry i formuły tabel.",
  ], en: [
    "Inserting and deleting columns or rows no longer breaks Excel color rules that cover several ranges at once, whole columns or whole rows. Colors stay with their cells.",
    "After deleting columns with data bars or a newer type of rule, Excel opens the saved file again.",
    "Anonymization now also replaces names in color rules, dropdown lists and their hints, and saved filters. The “Remove” method does not turn a rule into one that colors everything. The trace check now covers table filters and formulas too.",
  ] },
  { v: "v1.17.05", pl: [
    "Pliki z regułami kolorów z Excela otwierają się i odświeżają dużo szybciej. Skala kolorów i „10 najwyższych” w długiej kolumnie nie zatrzymują już aplikacji na kilkanaście sekund.",
    "W bardzo dużych tabelach kolory z reguł są teraz wszędzie. Dawniej po 400 tysiącach komórek urywały się bez słowa.",
  ], en: [
    "Files with Excel conditional formatting open and refresh much faster. Color scales and “Top 10” in a long column no longer freeze the app for many seconds.",
    "In very large tables the rule colors now appear everywhere. Before, they silently stopped after 400 thousand cells.",
  ] },
  { v: "v1.17.04", pl: [
    "Gdy Raport nie może się otworzyć, zobaczysz krótki powód. Wcześniej czasem nic się nie działo.",
    "Daty wpisane w kolumnie „Wizyta” jako tekst bez zer, np. „21.12.25”, Raport czyta tak samo jak „Podsumowanie miesięczne”. Gdy w tabeli jest inna kolumna z datami albo tekst może być numerem, nic się nie zmienia.",
  ], en: [
    "When the report cannot open, you see a short reason. Before, sometimes nothing happened.",
    "Dates typed without zeros in a “Wizyta” (visit) column, e.g. “21.12.25”, are read by the report the same way as by “Monthly summary”. When the table has another date column, or the text could be a number, nothing changes.",
  ] },
  { v: "v1.17.01", pl: [
    "Gdy w trakcie zapisu otworzysz inny plik, drugi plik zostaje nietknięty. Zapis, który czekał w kolejce, już go nie nadpisze, a „Ostatnio otwierane” nie pokaże pod jego nazwą treści pierwszego. Dotyczy to też plików z hasłem.",
    "Przy zapisie dużego pliku widać napis „Zapisywanie pliku...”, więc wiadomo, że aplikacja pracuje.",
    "Na telefonie i tablecie zmiana wysokości jednego wiersza nie ściska już całego arkusza po powrocie z innej karty. Tak samo plik, w którym własne ustawienie ma tylko ukryty wiersz, ma teraz zwykłą wysokość wierszy.",
    "Wysokość wiersza ustawiona palcem albo myszką zostaje taka, jaką widzisz, także przy powiększeniu. Samo kliknięcie krawędzi wiersza niczego już nie zmienia w pliku.",
    "Po zmianie gęstości zaznaczony wiersz zostaje w tym samym miejscu ekranu także na górze tabeli. Przy przejściu na niższe wiersze może się przesunąć, gdy nad nim nie ma już czego przewinąć.",
    "Filtr „tylko niezapisane zmiany” nadąża za Cofnij i Ponów, a klawisz Tab po kliknięciu w tło listy filtra już jej nie zamyka.",
  ], en: [
    "If you open another file while saving, the second file stays untouched. A save waiting in the queue no longer overwrites it, and “Recently opened” no longer shows the first file’s content under its name. This also covers password-protected files.",
    "While a large file is being saved you see “Saving file...”, so you know the app is working.",
    "On a phone or tablet, changing the height of one row no longer squeezes the whole sheet when you come back from another tab. A file where only a hidden row has its own setting now gets the usual row height too.",
    "A row height you set by finger or mouse stays as you see it, also when zoomed in. Just clicking a row edge no longer changes anything in the file.",
    "After you change the density, the selected row stays in the same place on the screen at the top of the table too. With shorter rows it may still move when there is nothing left to scroll above it.",
    "The “unsaved changes only” filter keeps up with Undo and Redo, and Tab no longer closes the filter list after you click its background.",
  ] },
  { v: "v1.17.00", pl: [
    "Pliki .xlsx i .xlsm z hasłem otwierają się w aplikacji. Wpisujesz hasło, pracujesz jak zwykle, a zapisany plik dalej ma to samo hasło. Działa też bez internetu, na telefonie i iPadzie.",
    "Aplikacja nie zapisuje hasła nigdzie. Pamięta je tylko do zamknięcia karty albo odświeżenia strony, potem pyta o nie ponownie.",
    "Kopia bezpieczeństwa niezapisanej pracy jest zaszyfrowana tym samym hasłem, więc „Przywróć” o nie zapyta. „Ostatnio otwierane” też trzyma plik zaszyfrowany.",
    "Gdy pliku nie uda się zaszyfrować, nic się nie zapisze ani nie pobierze, a zmiany zostaną w karcie. Przed eksportem do CSV, Excela lub PDF, przed drukowaniem raportu i przed kopią zanonimizowaną zobaczysz ostrzeżenie, że powstaje kopia bez hasła.",
    "W pliku z hasłem postęp Wpisywania i Spisywania zostaje tylko do zamknięcia karty, a szukane słowa, widoki, układy sortowania, reguły anonimizacji i ostatnie miejsce w arkuszu nie są zapamiętywane.",
    "Kilka szybkich zapisów pod rząd idzie teraz po kolei, więc w pliku zawsze zostaje najnowsza wersja. Dotyczy to także plików bez hasła.",
    "Film powitalny, który się zatnie, nie zasłania już gotowej aplikacji dłużej niż kilka sekund.",
    "Nadawania, zmiany i usuwania hasła na razie nie ma. Zapomnianego hasła nie da się odzyskać.",
  ], en: [
    "Password-protected .xlsx and .xlsm files now open in the app. Enter the password, work as usual, and the saved file keeps the same password. It also works offline, on phones and on iPad.",
    "The app never stores the password. It remembers it only until you close the tab or refresh the page, then asks again.",
    "The backup copy of unsaved work is encrypted with the same password, so “Restore” will ask for it. “Recently opened” keeps the file encrypted too.",
    "If the file can't be encrypted, nothing is saved or downloaded and your changes stay in the tab. Before exporting to CSV, Excel or PDF, printing a report or making an anonymized copy, you'll see a warning that the copy has no password.",
    "In a password-protected file, Data entry and Transcription progress is kept only until you close the tab, and searches, views, sort layouts, anonymization rules and your last position in the sheet are not remembered.",
    "Several quick saves in a row now run one after another, so the file always keeps the newest version. This also applies to files without a password.",
    "If the intro video stalls, it no longer covers the ready app for more than a few seconds.",
    "Setting, changing and removing a password isn't available yet. A forgotten password can't be recovered.",
  ] },
  { v: "v1.16.48", pl: [
    "Gdy pliku nie da się zapisać bez ryzyka, aplikacja nie nadpisuje go po cichu. Zatrzymuje zapis, mówi, co może zniknąć (na przykład wykresy, obrazy albo listy wyboru), i proponuje kopię z dopiskiem „_kopia”. Możesz też wybrać „Zapisz mimo to” albo „Anuluj”, a do tego czasu oryginał zostaje nietknięty.",
    "Na iPhonie, iPadzie oraz w Safari i Firefoksie aplikacja nie ma dostępu do Twojego pliku, tylko pobiera nowy. Tam zobaczysz takie samo ostrzeżenie przed pobraniem kopii.",
    "Stare pliki .xls zawsze zapisują się w ten awaryjny sposób, więc przy nich też pojawi się to pytanie.",
    "Kwoty zaokrąglają się na ekranie i w =TEKST() tak jak w Excelu: 1,005 to 1,01, a 8,575 to 8,58. Wcześniej część takich kwot była pokazywana o grosz za nisko. Same liczby w pliku się nie zmieniły.",
    "Bardzo mała liczba ujemna pokazuje się jako 0,00, a nie -0,00. Działa też format # ##0,##.",
    "Pliki z innych programów, które trzymają teksty w nietypowym miejscu, otwierają się z tekstami, a nie z pustymi komórkami.",
  ], en: [
    "When a file cannot be saved without risk, the app no longer overwrites it silently. It stops, tells you what may disappear (such as charts, images or drop-down lists) and offers a copy with “_kopia” added to its name. You can also choose “Save anyway” or “Cancel”, and until then the original stays untouched.",
    "On iPhone, iPad, and in Safari and Firefox, the app has no access to your file and only downloads a new one. There you will see the same warning before the copy is downloaded.",
    "Old .xls files are always saved in this emergency way, so you will see the question for them too.",
    "Amounts are rounded on screen and in =TEXT() the same way as in Excel: 1.005 is 1.01 and 8.575 is 8.58. Some of these amounts used to be shown one cent too low. The numbers stored in the file have not changed.",
    "A very small negative number shows as 0.00, not -0.00. The #,##0.## format works too.",
    "Files from other programs that keep their texts in an unusual place now open with those texts instead of empty cells.",
  ] },
  { v: "v1.16.47", pl: [
    "Raport liczy miesiące tak samo jak panel „Podsumowanie miesięczne”: gdy grupy kolumn mają nagłówki jak od, od2, od3 albo takie same, bierze daty ze wszystkich, a nie tylko z pierwszej. Grupy nie muszą być równe: w jednej może brakować kolumny albo być literówka w nagłówku. Tytuł mówi, z których kolumn są daty.",
    "Krótka przerwa zostaje na wykresie miesięcy jako zera, a długa jako jeden wiersz, na przykład „9 miesięcy bez danych”.",
    "Czas trwania i długość w Raporcie obejmują wszystkie takie grupy i trafiają do osoby z tej samej grupy.",
    "Raport rozpoznaje też daty zapisane jako tekst z dniem, miesiącem i rokiem, na przykład „5 maj 26” albo „05.05.2026”. Kwoty takie jak „100 zł” nie są już brane za daty.",
    "Pasek formuły nie wraca do starej treści, gdy zaczniesz w nim pisać zaraz po zamknięciu pola w komórce.",
  ], en: [
    "The report counts months the same way as the “Monthly summary” panel: when column groups have headers like from, from2, from3 or identical ones, it uses dates from all of them, not just the first. Groups do not have to be equal: one may lack a column or have a typo in a header. The title says which columns the dates come from.",
    "A short break stays on the month chart as zeros, and a long one as a single line, such as “9 months without data”.",
    "Durations and lengths in the report cover all such groups and go to the person from the same group.",
    "The report also recognizes dates stored as text with a day, month and year, such as “5 May 26” or “05.05.2026”. Amounts such as “100 zł” are no longer taken for dates.",
    "The formula bar no longer goes back to the old text when you start typing in it right after closing the cell editor.",
  ] },
  { v: "v1.16.46", pl: [
    "Na telefonie podgląd raportu i PDF pokazuje więcej kartki. „Pomijaj puste” i rozmiar tekstu masz od razu na pasku, a „Wygląd” zajmuje mniej miejsca.",
  ], en: [
    "On a phone, the report and PDF preview shows more of the page. “Skip empty” and text size are right on the bar, and “Look” takes up less space.",
  ] },
  { v: "v1.16.45", pl: [
    "Raport pokazuje całą szeroką tabelę, a nie tylko pierwsze 8 kolumn. Powtarzające się grupy, na przykład cykle albo kwartały, układa w wierszach. Możesz też wybrać „Bloki pod spodem”.",
    "Szeroka tabela w PDF i na wydruku dzieli się na czytelne strony. Na każdej są nazwy kolumn i kolumna, po której poznasz wiersz, a puste strony znikają.",
    "W „Układ” wybierasz, czy tabelę podzielić na strony, ułożyć grupy w wierszach, czy zmieścić ją na szerokość jednej strony.",
    "Orientacja „Auto” sama dobiera kartkę pionową albo poziomą, a wydruk wychodzi taki jak w podglądzie. ⌘P (Ctrl+P w Windows) od razu drukuje tabelę.",
  ], en: [
    "The report shows the whole wide table, not just the first 8 columns. Repeating groups, such as cycles or quarters, are laid out as rows. You can also choose “Blocks below each other”.",
    "A wide table in PDF and print is split into readable pages. Each one has the column names and the column that identifies the row, and empty pages are left out.",
    "In “Layout” you choose whether to split the table into pages, lay the groups out as rows, or fit it to the width of one page.",
    "The “Auto” orientation picks portrait or landscape for you, and the printout matches the preview. ⌘P (Ctrl+P on Windows) prints the table right away.",
  ] },
  { v: "v1.16.42", pl: [
    "Tab na zaznaczonej komórce przechodzi do komórki obok, a Shift+Tab wraca, także bez wpisywania. Z tabeli wychodzisz klawiaturą tak: Esc, potem Tab.",
    "Zakres, który dotyka scalonej komórki, obejmuje ją całą. Delete czyści też taką komórkę, a nigdy niczego, co nie jest podświetlone.",
    "Gdy filtr ukrywa początek scalonej komórki, aplikacja nie przyjmie wpisu w jej dalszej części, bo nie byłoby go widać. Powie, w którą komórkę wpisać. Przy wklejaniu i wypełnianiu poda, ile takich komórek pominęła.",
    "Gdy po ukryciu danych osobowych nie uda się wyczyścić z pliku śladów po nazwiskach, aplikacja zatrzyma zapis i zapyta, co zrobić. Dotąd zapisywała taki plik od razu.",
    "Przy pliku z makrami (.xlsm) „Zapisz jako…” pyta o makra przed wyborem miejsca, więc „Anuluj” nie zostawi pustego pliku.",
  ], en: [
    "Tab on a selected cell goes to the next cell and Shift+Tab goes back, even without typing. To leave the table with the keyboard, press Esc, then Tab.",
    "A range that touches a merged cell covers all of it. Delete clears that cell too, and never anything that isn't highlighted.",
    "When a filter hides the start of a merged cell, the app won't take an entry in the rest of it, because it would not be visible. It tells you which cell to type in. When you paste or fill, it says how many such cells it skipped.",
    "If traces of names can't be cleaned from the file after you hide personal data, the app stops saving and asks what to do. Until now it saved such a file right away.",
    "For a file with macros (.xlsm), “Save as…” asks about macros before you choose the location, so “Cancel” can't leave an empty file.",
  ] },
  { v: "v1.16.41", pl: [
    "Cofnij działa dalej po wstawieniu albo usunięciu wiersza lub kolumny: cofasz najpierw tę zmianę, a potem wcześniejsze wpisy, każdy w swojej komórce. Wcześniej historia w tym miejscu się kończyła.",
    "Zaznaczanie z Shiftem przechodzi przez scalone komórki i nie znika. Zakres wpisany w polu nazwy, na przykład D10:D12, obejmuje całą scaloną komórkę, od której się zaczyna.",
    "Po przewinięciu w bok można od razu przeciągać myszą po zablokowanej kolumnie: zaznaczać zakres i wypełniać komórki.",
    "Plik zapisany po anonimizacji nie ma już nazwisk także we właściwościach, nagłówku wydruku i notatkach, nawet gdy po niej wstawisz wiersz, dodasz arkusz albo użyjesz Cofnij i Ponów.",
  ], en: [
    "Undo keeps working after you insert or delete a row or column: it takes back that change first, then your earlier entries, each in its own cell. Before, the history ended there.",
    "Selecting with Shift goes through merged cells and no longer disappears. A range typed in the name box, such as D10:D12, covers the whole merged cell it starts on.",
    "After scrolling sideways you can drag the mouse over a frozen column straight away, to select a range or fill cells.",
    "A file saved after anonymization no longer has names in its properties, print header and notes either, even if you then insert a row, add a sheet or use Undo and Redo.",
  ] },
  { v: "v1.16.40", pl: [
    "Okno „Szukaj w tabeli” na telefonie: pod znaczkami ≠ = a… .* są krótkie nazwy (Nie, Równe, Start, Wzór), a nad kaflami podpisy „Co zrobić z wynikami” i „Gdzie i jak szukać”.",
    "Przytrzymanie przycisku pokazuje, co on robi, i już go nie włącza po puszczeniu palca. Zwykłe stuknięcie działa jak dotąd.",
    "Okna na telefonie i iPadzie, na przykład wybór kolumn, mają pełne tło, więc nic pod nimi nie przebija.",
  ], en: [
    "The “Search in table” window on the phone: the ≠ = a… .* buttons have short names (Not, Equal, Start, Regex), and the tiles have headings “What to do with results” and “Where and how to search”.",
    "Holding a button shows what it does and no longer switches it on when you lift your finger. A normal tap works as before.",
    "Windows on the phone and iPad, such as the column picker, have a solid background, so nothing shows through them.",
  ] },
  { v: "v1.16.39", pl: [
    "Skok na koniec danych (⌘+strzałka na Macu, Ctrl+strzałka w Windows) staje na całej scalonej komórce. Wcześniej kursor potrafił wejść w jej przykrytą część i wpisana liczba przepadała. Tak samo działa teraz adres wpisany w polu nazwy.",
    "W posortowanym arkuszu nowe wiersze na dole zostają w kolejności, w jakiej je dodajesz. Wcześniej dwa ostatnie mogły zamienić się miejscami.",
    "Kliknięcie zaraz po filtrowaniu albo po przewinięciu tabeli z zablokowanymi kolumnami od razu zaznacza wskazaną komórkę.",
    "Po Cofnij w scalonej komórce strzałka i Enter wracają do kolumny, w której był kursor, a w Safari pasek formuły po Esc pokazuje znów zawartość komórki, nie porzucony tekst.",
  ], en: [
    "Jumping to the edge of the data (⌘+arrow on a Mac, Ctrl+arrow on Windows) stops on the whole merged cell. Before, the cursor could enter its covered part and the number you typed was lost. An address typed in the name box now works the same way.",
    "In a sorted sheet, new rows at the bottom stay in the order you add them. Before, the last two could swap places.",
    "A click right after filtering, or after scrolling a table with frozen columns, selects the cell you point at straight away.",
    "After Undo in a merged cell, the arrow keys and Enter go back to the column the cursor was in, and in Safari the formula bar shows the cell content again after Esc, not the abandoned text.",
  ] },
  { v: "v1.16.38", pl: [
    "Porządki w wyglądzie na telefonie: górny pasek i rząd poleceń sięgają krawędzi ekranu, tabela ma równe marginesy, a karty arkuszy nie stykają się już z tabelą. Lista arkuszy ma pełne tło, więc nic pod nią nie przebija.",
    "Gdy poprawiasz komórkę z długim tekstem, stary tekst nie nachodzi już na sąsiednią komórkę.",
    "Na iPadzie trzymanym pionowo panel nie zasłania na starcie przycisku „Otwórz plik…”. Przyciski powiększenia są tam większe i łatwiej w nie trafić.",
    "Polecenia w kartach na telefonie mają ikony w jednej linii, także Raport i Widok. Podpowiedzi w polach filtrów są czytelne, również w ciemnym trybie.",
    "Okno „Szukaj w tabeli” na telefonie ma nowy układ: wszystko w równych rzędach i duże przyciski z nazwami, w które łatwo trafić.",
  ], en: [
    "A tidier look on the phone: the top bar and the command row reach the screen edges, the table has even margins, and the sheet tabs no longer touch the table. The sheet list has a solid background, so nothing shows through it.",
    "When you edit a cell with long text, the old text no longer covers the neighbouring cell.",
    "On an iPad held upright the panel no longer hides the “Open file…” button at start. The zoom buttons there are bigger and easier to hit.",
    "Commands in the phone tabs have their icons in one line, including Report and View. Hints in the filter fields are readable, in dark mode too.",
    "The “Search in table” window on the phone has a new layout: everything in even rows, with big labelled buttons that are easy to hit.",
  ] },
  { v: "v1.16.37", pl: [
    "Gęstość wierszy działa teraz także w plikach, które mają własne wysokości wierszy. Standardowa pokazuje je tak jak w pliku, Wygodna jest wyraźnie wyższa, a Kompaktowa niższa. Wyższe wiersze zostają proporcjonalnie wyższe.",
    "To zmiana tylko na ekranie: zapisany plik zachowuje swoje wysokości. Po zmianie gęstości zostajesz przy tym samym wierszu.",
    "W menu powiększenia wybrana gęstość ma ptaszek, Automatyczna mówi, którą gęstość teraz stosuje, a na górze widać aktualne powiększenie, na przykład 110%.",
  ], en: [
    "Row density now also works in files that have their own row heights. Standard shows them as in the file, Comfortable is clearly taller and Compact is shorter. Taller rows stay taller in proportion.",
    "This only changes the screen: the saved file keeps its row heights. After you change the density, you stay at the same row.",
    "In the zoom menu the chosen density has a check mark, Automatic says which density it is using now, and the current zoom, such as 110%, is shown at the top.",
  ] },
  { v: "v1.16.36", pl: [
    "Na telefonie górny pasek ma stałą wysokość. Wcześniej po Cofnij robiły się z niego dwie linie, tabela zjeżdżała w dół i liczba mogła trafić do innej komórki, niż chcesz.",
    "Wycofany wpis nie zostawia śladów: znika też format daty i wiersz na liście „Zmienione wiersze”. Po wypełnianiu uchwytem tabela pokazuje nowe liczby także wtedy, gdy w tle liczą się formuły.",
    "Sumy mają tyle miejsc po przecinku, ile widać w komórkach, na przykład 547,1 zamiast 547,10004. Kolumna „Sprzedaż rok” z kwotami też się sumuje, a błąd w kolumnie wyliczanej zostaje błędem, zamiast udawać zero.",
    "Sprawdzanie wartości samo odświeża wynik po zmianie danych, a panele w schowanym pasku bocznym nie spowalniają już każdego wpisu.",
  ], en: [
    "On a phone the top bar keeps its height. After Undo it used to split into two lines, the table slid down and a number could land in a different cell than you wanted.",
    "A withdrawn entry leaves no traces: the date format and the row in “Changed rows” go away too. After dragging the fill handle the table shows the new numbers even while formulas are being calculated in the background.",
    "Totals show as many decimals as the cells do, for example 547.1 instead of 547.10004. A “Sales year” column with amounts is summed too, and an error in a calculated column stays an error instead of passing for zero.",
    "Value checking refreshes its result when the data changes, and panels in a hidden sidebar no longer slow down every entry.",
  ] },
  { v: "v1.16.35", pl: [
    "Strzałka zaraz po wpisaniu liczby lub tekstu zapisuje wpis i przechodzi do sąsiedniej komórki, jak w Excelu. Wcześniej „10”, strzałka w dół i „20” dawało 1020 w jednej komórce. Tak samo jest w nowym wierszu i nowej kolumnie.",
    "W kolumnie z listą dozwolonych wartości z pliku strzałki w górę i w dół dalej wybierają pozycję z listy. Wpis zapisujesz tam Enterem albo Tabem.",
    "Gdy chcesz poprawić to, co właśnie piszesz, naciśnij F2: strzałki będą przesuwać kursor w tekście i wybierać podpowiedzi z kolumny. Po dwukliku i w pasku formuły działają tak jak dotąd.",
    "Strzałki, Enter i Tab wychodzą ze scalonej komórki za całe scalenie, więc następny wpis już nie przepada, i wracają do wiersza albo kolumny, z której przyszły.",
    "Gdy filtr ukrywa część wierszy, a po wpisie nie ma już niższego wiersza, aplikacja mówi o tym, zanim następna liczba zastąpi poprzednią.",
  ], en: [
    "An arrow key right after typing a number or text saves the entry and moves to the next cell, as in Excel. Before, “10”, down arrow and “20” gave 1020 in one cell. It works the same in a new row and a new column.",
    "In a column with a list of allowed values from the file, the up and down arrows still pick from the list. Save the entry there with Enter or Tab.",
    "To correct what you are typing, press F2: the arrows then move the caret in the text and pick suggestions from the column. After a double-click and in the formula bar they work as before.",
    "Arrows, Enter and Tab leave a merged cell past the whole merge, so the next entry no longer gets lost, and they return to the row or column they came from.",
    "When a filter hides some rows and there is no lower row after your entry, the app tells you before the next number replaces the previous one.",
  ] },
  { v: "v1.16.34", pl: [
    "Szybkie pisanie nie gubi już cyfr. W arkuszu z formułami, na przykład ADR.POŚR, z wpisanego 1037 potrafiło zostać 37. Teraz tabela czeka z odświeżeniem, aż skończysz wpis.",
    "Po wpisie możesz od razu kliknąć albo stuknąć inną komórkę i pisać dalej. Wcześniej w arkuszu z formułami to kliknięcie potrafiło przepaść, a nowa liczba zastępowała poprzednią.",
    "Gdy w połowie wpisu przejdziesz do innej aplikacji, po powrocie piszesz dalej w tej samej komórce, a Esc przywraca starą wartość.",
  ], en: [
    "Fast typing no longer loses digits. In a sheet with formulas such as INDIRECT, typing 1037 could leave 37. The table now waits to refresh until you finish the entry.",
    "After an entry you can click or tap another cell right away and keep typing. In a sheet with formulas the click could get lost and the new number replaced the previous one.",
    "If you switch to another app in the middle of an entry, you carry on typing in the same cell when you come back, and Esc restores the old value.",
  ] },
  { v: "v1.16.33", pl: [
    "Na telefonie sumy mają cały dolny pasek i większe cyfry. Otwiera je Σ, a zamyka krzyżyk w tym samym miejscu. Dopóki są otwarte, karty arkuszy ustępują im miejsca, a liczby idą za zaznaczeniem. Tak samo po obróceniu telefonu.",
  ], en: [
    "On a phone, totals get the whole bottom bar and larger digits. Σ opens them and the cross in the same spot closes them. While they are open, the sheet tabs make room and the numbers follow your selection. It works the same with the phone on its side.",
  ] },
  { v: "v1.16.31", pl: [
    "Kolumny wyliczane zmieniają się od razu, gdy zmienisz dane: po wpisie, wklejeniu, usunięciu, wypełnianiu, zamianie, Cofnij, wstawieniu wiersza i Wpisywaniu. Świeże wartości biorą też filtr, sortowanie i eksport.",
    "Agregacje, Podsumowanie miesięczne i pozostałe panele Analizy same przeliczają się po zmianie danych. Dopóki liczą, stare liczby są przygaszone. Twoje ustawienia, wpisywany tekst i miejsce przewinięcia zostają.",
  ], en: [
    "Calculated columns change as soon as your data does: after typing, pasting, deleting, filling, replacing, Undo, inserting a row and data entry. Filters, sorting and export use the fresh values too.",
    "Aggregations, Monthly summary and the other Analysis panels recalculate on their own after a change. Old numbers are dimmed until the new ones are ready. Your settings, the text you are typing and the scroll position stay.",
  ] },
  { v: "v1.16.30", pl: [
    "Gdy plik jest uszkodzony albo wcale nie jest arkuszem, aplikacja mówi o tym wprost. Otwarty wcześniej plik i niezapisane zmiany zostają na miejscu.",
    "ADR.POŚR i PRZESUNIĘCIE od razu pokazują nowy wynik, także gdy czytają komórkę z AGREGUJ. Ta sama liczba trafia do zapisanego pliku.",
  ], en: [
    "When a file is damaged or isn’t a spreadsheet at all, the app tells you so. The file you had open and your unsaved changes stay in place.",
    "INDIRECT and OFFSET show the new result right away, also when they read a cell with AGGREGATE. The saved file gets the same number.",
  ] },
  { v: "v1.16.29", pl: [
    "Suma kolumny w dolnym pasku zgadza się z tabelą po każdej zmianie: po wpisie, wklejeniu, usunięciu, wypełnianiu, zamianie, Cofnij i Wpisywaniu. W dużym arkuszu stara suma przygasa na chwilę, dopóki nowa się nie policzy.",
  ], en: [
    "The column total in the bottom bar matches the table after every change: typing, pasting, deleting, filling, replacing, Undo and data entry. In a large sheet the old total dims for a moment until the new one is ready.",
  ] },
  { v: "v1.16.27", pl: [
    "Wpisywanie działa dużo szybciej w dużych arkuszach: wiersz znajduje się od razu, a po zatwierdzeniu nie czekasz na następną kartę.",
    "W Zdaj i Wydaj datę możesz zostawić na następne karty. Gdy zostawiona data nie jest dzisiejsza, widać to wyraźnie i jednym przyciskiem wracasz do dzisiejszej. Tak samo wraca zaczęta karta z poprzedniego dnia.",
    "Data wpisana jako „5.12” sama dostaje bieżący rok, a pełną datę widzisz przed zatwierdzeniem. Gdy wypada daleko w przyszłości, na przykład „28.12” wpisane w styczniu, jednym przyciskiem wybierasz poprzedni rok.",
    "Przy Wydaj aplikacja podpowiada, gdy nazwisko wygląda na literówkę. Po otwarciu zapisanej wersji pliku proponuje też przeniesienie ustawień Wpisywania.",
    "Spisywanie ma przycisk „Cofnij ostatni” (także klawisz Backspace). Cofa ostatnie odhaczenie i wraca do tego wiersza.",
  ], en: [
    "Data entry is much faster in large sheets: the row is found right away, and after you confirm there is no waiting for the next card.",
    "In return and issue you can keep the date for the next cards. When the kept date is not today, you can see it clearly and one button brings back today’s date. An unfinished card from a previous day works the same way.",
    "A date typed as “5.12” gets the current year, and you see the full date before you confirm. When it falls far in the future, such as “28.12” typed in January, one button picks the previous year.",
    "When you issue, the app points out a name that looks like a typo. After you open a saved version of a file, it also offers to bring over your data entry settings.",
    "Transcribe has an “Undo last” button (Backspace works too). It takes back the last tick and returns to that row.",
  ] },
  { v: "v1.16.26", pl: [
    "Wpisywanie pamięta, dla którego wpisu jest karta. Wstawisz lub usuniesz wiersz, posortujesz, cofniesz zmianę albo otworzysz nowszą wersję pliku, a karta i kolejka zostają przy tym samym wpisie. Gdy nie wiadomo na pewno, aplikacja pokazuje, co było wpisane, i prosi o wskazanie wiersza. Sama nic nie wpisuje.",
    "Data wpisana jako „5.12” dostaje ostrzeżenie i przycisk, który poprawia ją na pełną, także przy Zdaj, Wydaj i w kolejce. Ostrzeżenie zobaczysz też, gdy zdanie jest wcześniej niż wydanie albo rok wygląda na pomyłkę.",
    "Zaczęta karta Zdaj lub Wydaj wraca po odświeżeniu strony, a „Inny wiersz” odkłada wpisane pola na później, zamiast je kasować.",
    "Z klawiatury: spacja zgadza się na nadpisanie, a Enter idzie dalej. W Spisywaniu po odznaczeniu wiersza Enter znowu przechodzi do następnego.",
  ], en: [
    "Data entry remembers which record your card is for. Insert or delete a row, sort, undo, or open a newer version of the file, and the card and the queue stay with the same record. When it is not certain, the app shows what you had typed and asks you to pick the row. It enters nothing on its own.",
    "A date typed as “5.12” gets a warning and a button that changes it to the full date, also in return, issue and the queue. You will also see a warning when the return is earlier than the issue or the year looks like a mistake.",
    "An unfinished return or issue card comes back after you refresh the page, and “Other row” keeps the filled fields for later instead of clearing them.",
    "With the keyboard, Space allows overwriting and Enter moves on. In Transcribe, after you untick a row, Enter goes to the next one again.",
  ] },
  { v: "v1.16.25", pl: [
    "Formuły, które korzystają z wyniku AGREGUJ albo TEKST, przeliczają się od razu także w plikach z rzadszymi funkcjami, takimi jak LET czy XIRR. Wcześniej mogły zostać ze starą liczbą, również w zapisanym pliku.",
    "Zamrożone kolumny i nagłówek tabeli są białe jak reszta arkusza, w jasnym i ciemnym motywie. Kolory z pliku zostają bez zmian.",
    "Dłuższe dymki wiszą dłużej, żeby dało się je przeczytać, ale najwyżej 20 sekund. Krótkie zostają krótkie.",
  ], en: [
    "Formulas that use the result of AGGREGATE or TEXT now update right away, also in files with less common functions such as LET or XIRR. Before, they could keep an old number, even in the saved file.",
    "Frozen columns and the table header are white like the rest of the sheet, in both the light and dark theme. Colors from the file stay as they are.",
    "Longer notifications stay on screen longer so you can read them, but no more than 20 seconds. Short ones stay short.",
  ] },
  { v: "v1.16.24", pl: [
    "Długi dymek pokazuje miękką mgłą przy brzegu, że jest w nim jeszcze coś do przewinięcia. Po dojechaniu do końca mgła znika.",
    "Na komputerze ucięty komunikat sam się rozwija, gdy na chwilę zatrzymasz kursor na jego tekście, i zwija się, gdy zjedziesz. Kliknięcie strzałki zostawia go otwartego.",
    "Kółko myszy nad dymkiem przewija tylko jego treść, a nie arkusz pod spodem.",
  ], en: [
    "A long notification shows a soft fog at the edge when there is more to scroll. The fog disappears at the end of the text.",
    "On a computer, a cut-off message opens by itself when you rest the pointer on its text for a moment, and closes when you move away. Clicking the arrow keeps it open.",
    "The mouse wheel over a notification scrolls only its text, not the sheet underneath.",
  ] },
  { v: "v1.16.23", pl: [
    "Dymki z informacjami słuchają palca: szybki ruch do krawędzi ekranu wyrzuca dymek, a pociągnięcie w przeciwną stronę pokazuje cały tekst i szczegóły. Kilka dymków rozkłada się wtedy w listę.",
    "Dymek nie zniknie, póki go trzymasz albo masz rozwinięty. Wyrzucenie dymka z „Cofnij” niczego nie cofa.",
    "Na komputerze długi komunikat rozwiniesz strzałką, a każdy dymek zamkniesz krzyżykiem. Z klawiatury: F6 przechodzi do dymka, Esc go zamyka.",
  ], en: [
    "Notifications follow your finger: a quick flick to the screen edge throws one away, and a pull the other way shows the whole text and details. Several notifications open into a list.",
    "A notification stays as long as you hold it or keep it open. Throwing away one with “Undo” does not undo anything.",
    "On a computer, the arrow opens a long message and every notification has a close button. With the keyboard, F6 moves to the notification and Esc closes it.",
  ] },
  { v: "v1.16.22", pl: [
    "Ciemny motyw przyciemnia tylko aplikację, a arkusz zostaje biały i ma dokładnie te kolory co w pliku, jak w Excelu. Znika mocna zebra, a czarne ramki są znowu czarne.",
    "Data w wąskiej kolumnie pokazuje się cała, gdy mieści się w Excelu. Wcześniej część takich dat zamieniała się w #######.",
    "Podpowiedzi z listy pod edytowaną komórką są czytelne także w ciemnym motywie.",
  ], en: [
    "Dark theme now darkens only the app. The sheet stays white with exactly the colors from the file, as in Excel. The heavy striping is gone and black borders are black again.",
    "A date in a narrow column is shown in full whenever it fits in Excel. Before, some of these dates turned into #######.",
    "List suggestions under the cell you are editing are readable in the dark theme too.",
  ] },
  { v: "v1.16.21", pl: [
    "Pasek zaznaczenia dobrze liczy godziny i czas trwania: 23:30 i 8:15 dają razem 31:45. To samo dotyczy sum nad tabelą, analiz i raportu. Wcześniej 23:30 liczyło się jako 2330.",
    "SUMY.CZĘŚCIOWE i AGREGUJ po filtrowaniu liczą tylko widoczne wiersze, jak w Excelu, a po zdjęciu filtra znowu wszystkie. Filtr niczego nie zmienia w zapisywanym pliku.",
    "Cofnij i Ponów po wstawieniu lub usunięciu wiersza albo kolumny zostawia Cię w miejscu zmiany. Wcześniej tabela skakała na górę.",
    "Godziny w plikach ze starszego Excela na Maca sortują się po kolei, także razem z wpisanymi ręcznie. „Przywróć” pamięta arkusz i filtr nawet wtedy, gdy aplikacja zamknie się zaraz po nim.",
  ], en: [
    "The selection bar adds up times and durations correctly: 23:30 and 8:15 make 31:45. The same goes for the totals above the table, analyses and the report. Before, 23:30 counted as 2330.",
    "SUBTOTAL and AGGREGATE count only the visible rows while filtering, as in Excel, and all rows again once the filter is off. A filter changes nothing in the saved file.",
    "Undo and Redo after inserting or deleting a row or column keep you at the place of the change. Before, the table jumped to the top.",
    "Times in files from older Excel for Mac sort in order, also together with times typed by hand. “Restore” remembers the sheet and filter even if the app closes right after it.",
  ] },
  { v: "v1.16.19", pl: [
    "„Przywróć” niezapisaną pracę oddaje też szukanie, filtry i sortowanie arkusza, który był otwarty. Gdy szkiców jest dużo, ekran startowy się przewija i każdy przycisk da się kliknąć.",
    "Szukanie, filtr i sortowanie w środku długiego arkusza pokazują wyniki od góry. Wcześniej widok potrafił zostać na końcu listy.",
    "Seria z jednej godziny (np. 8:30 albo czas trwania 36:00) dodaje godzinę, jak w Excelu. Wcześniej czas trwania i godziny w plikach ze starszego Excela na Maca dostawały dzień.",
    "Data wpisana w starym pliku .xls zostaje po zapisie datą, a nie liczbą. Na telefonie „Narzędzia edycji” otwierają się za pierwszym razem, bez „Filtrów” zamiast nich.",
  ], en: [
    "“Restore” for unsaved work also brings back the search, filters and sorting of the sheet you were on. With many drafts the start screen scrolls, so every button can be clicked.",
    "Searching, filtering and sorting in the middle of a long sheet show the results from the top. Before, the view could stay at the end of the list.",
    "A series from a single time (e.g. 8:30 or a duration of 36:00) adds an hour, as in Excel. Before, durations, and times in files from older Excel for Mac, moved by a whole day.",
    "A date typed into an old .xls file stays a date after saving instead of becoming a number. On a phone, “Edit tools” opens the first time, without “Filters” in its place.",
  ] },
  { v: "v1.16.18", pl: [
    "Filtr z listy wartości, jak w Excelu: kliknij nagłówek kolumny prawym przyciskiem (na telefonie i iPadzie przytrzymaj) i wybierz „Filtruj wartości…”. Lista pokazuje każdą wartość z liczbą wierszy i ma własne szukanie, także bez polskich znaków. „Tylko” zostawia jedną wartość, a kolejne dołożysz ptaszkami.",
    "Możesz filtrować kilka kolumn naraz, razem z szukaniem i sortowaniem. Następna lista pokazuje tylko to, co zostało po wcześniejszych filtrach. Filtrowaną kolumnę poznasz po lejku w nagłówku, a filtr zdejmiesz z tego samego menu albo z paska nad tabelą.",
    "Narzędzia edycji, także „Znajdź i zamień”: przy włączonym filtrze zmieniają domyślnie tylko widoczne wiersze i mówią, ile ich obejmą. Żeby objąć też ukryte, odznacz „Tylko przefiltrowane wiersze”.",
    "Wytnij i wklej: przeniesiona wartość od razu znika ze starego miejsca, także w komórkach bez formatu.",
  ], en: [
    "Filter from a list of values, as in Excel: right-click a column header (press and hold on a phone or iPad) and choose “Filter values…”. The list shows every value with its row count and has its own search. “Only” keeps a single value, and you can tick more.",
    "Filter several columns at once, together with search and sorting. The next list shows only what the earlier filters left. A filtered column has a funnel in its header, and you can remove the filter from the same menu or from the bar above the table.",
    "Edit tools, including “Find and replace”: with a filter on, they change only the visible rows by default and tell you how many rows they cover. To include hidden rows, untick “Filtered rows only”.",
    "Cut and paste: a moved value disappears from its old place right away, also in cells without formatting.",
  ] },
  { v: "v1.16.17", pl: [
    "Nazwy kolumn wpiszesz jedna po drugiej: Tab zapisuje nazwę i otwiera następną, Shift+Tab poprzednią. W danych Enter po serii Tab wraca do kolumny, w której zaczęto wiersz, jeden wiersz niżej, jak w Excelu. Tab w ostatniej kolumnie przechodzi do następnej, więc wpis nie zostanie nadpisany.",
    "Daty zostają takie same po „Przywróć” oraz po wielu Cofnij i Ponów, a szukanie dalej je znajduje. W plikach z systemem dat 1904 (starszy Excel na Maca) daty pokazują się i zapisują poprawnie.",
    "Kwoty z „PLN” i „€” (np. 1 234,56 PLN, € 12,50) są liczbami z walutą, więc wchodzą do sum. Dotyczy to wpisywania i plików CSV. Inna waluta niż w formacie komórki nie znika: „12,50 €” w kolumnie ze złotówkami zostaje w euro.",
    "Literówka w nazwie funkcji (np. =SUMMA) daje jasny komunikat i pozwala od razu poprawić wpis. Eksport do Excela zachowuje formaty kwot, procentów, kodów i dat.",
  ], en: [
    "Type column names one after another: Tab saves a name and opens the next one, Shift+Tab the previous one. In the data, Enter after a series of Tabs returns to the column where the row was started, one row down, as in Excel. Tab in the last column moves on to the next one, so your entry is not overwritten.",
    "Dates stay the same after “Restore” and after many Undo and Redo steps, and search still finds them. In files with the 1904 date system (older Excel for Mac) dates are shown and saved correctly.",
    "Amounts with “PLN” and “€” (e.g. 1 234,56 PLN, € 12,50) are numbers with a currency, so they count in sums. This applies to typing and to CSV files. A currency other than the cell’s format is kept: “12,50 €” in a złoty column stays in euros.",
    "A typo in a function name (e.g. =SUMMA) gives a clear message and lets you correct the entry right away. Export to Excel keeps the formats of amounts, percentages, codes and dates.",
  ] },
  { v: "v1.16.16", pl: [
    "iPhone i iPad: stuknięcie zaznacza dokładnie tę komórkę, w którą trafisz, także przy niskich wierszach z Excela. Menu komórki, wiersza i kolumny zawsze działa na tym, dla czego je otwarto, więc „Usuń wiersz” usuwa wiersz z tytułu menu. Gdy filtr lub sortowanie zmieni widok, menu się zamyka, a zaznaczenie nie obejmie wierszy, których nie zaznaczono.",
    "iPad: na dolnym pasku widać nazwę bieżącego arkusza (stuknij, żeby przejść do innego), a przyciski górnego paska są większe. Przyciski „Odznacz” i „Do góry” nie zasłaniają już paska pod tabelą.",
    "Shift+Spacja, a potem ⌘+ lub ⌘− (Ctrl na Windows) od razu wstawia lub usuwa zaznaczony wiersz. Nowy skoroszyt zapisuje się pod swoją nazwą, bez dopisku „_edited”.",
  ], en: [
    "iPhone and iPad: a tap selects exactly the cell you hit, even with low rows from Excel. The cell, row and column menus always act on what they were opened for, so “Delete row” removes the row in the menu title. When a filter or sorting changes the view, the menu closes and the selection never takes in rows you did not select.",
    "iPad: the bottom bar shows the name of the current sheet (tap it to switch), and the top bar buttons are larger. The “Deselect” and “To top” buttons no longer cover the bar below the table.",
    "Shift+Space followed by ⌘+ or ⌘− (Ctrl on Windows) inserts or deletes the selected row right away. A new workbook is saved under its own name, without the “_edited” suffix.",
  ] },
  { v: "v1.16.15", pl: [
    "Szukanie z klawiatury: strzałka w dół wchodzi na pierwszy wynik, także od razu po wpisaniu słowa, a kolejne strzałki idą po liście po jednym wyniku.",
  ], en: [
    "Keyboard search: the down arrow goes to the first result, even right after typing a word, and each further press moves by one result.",
  ] },
  { v: "v1.16.14", pl: [
    "Szukanie, filtry i sortowanie zostają, gdy wstawiasz, usuwasz lub przenosisz wiersze i kolumny, robisz tabelę albo używasz Cofnij i Ponów. Filtr trzyma się swojej kolumny, a nowy wiersz od razu widać. Każdy arkusz pamięta własny filtr i sortowanie, gdy przełączasz zakładki.",
    "Szukanie działa bez polskich znaków: „prad” znajduje „Prąd”, a „lodz” znajduje „Łódź”.",
    "Filtr dat patrzy tylko na daty (także z formuł), nie na kwoty, a „do 5.12” obejmuje cały dzień. Pasek sum i grupowanie nie doliczają wierszy z podsumowaniem (SUMA, SUMY.CZĘŚCIOWE).",
  ], en: [
    "Search, filters and sorting stay in place when you insert, delete or move rows and columns, create a table, or use Undo and Redo. A filter follows its column, and a new row is visible right away. Each sheet keeps its own filter and sorting when you switch tabs.",
    "Search works without Polish accents: “prad” finds “Prąd” and “lodz” finds “Łódź”.",
    "The date filter looks only at dates (including those from formulas), not amounts, and “to 5 Dec” covers the whole day. The totals bar and grouping no longer count total rows (SUM, SUBTOTAL) twice.",
  ] },
  { v: "v1.16.13", pl: [
    "Kopiuj i wklej działa jak w Excelu: skopiowana formuła wkleja się jako formuła z dopasowanymi adresami (te z $ zostają). Sam wynik wklejasz poleceniem „Wklej same wartości” (⌘⇧V / Ctrl+Shift+V).",
    "Tabela z Excela, banku lub strony internetowej wklejona do nowego arkusza albo pod danymi trafia do osobnych komórek, a brakujące wiersze i kolumny dokładają się same. Jedno Cofnij zdejmuje całość.",
    "Kody z zerami na początku (np. 007) i długie numery kont nie tracą cyfr przy wklejaniu. Przy włączonym filtrze wklejanie nie rusza ukrytych wierszy.",
  ], en: [
    "Copy and paste now works like Excel: a copied formula is pasted as a formula with adjusted addresses (those with $ stay). To paste only the result, use “Paste values only” (⌘⇧V / Ctrl+Shift+V).",
    "A table from Excel, a bank or a web page pasted into a new sheet or below your data goes into separate cells, and missing rows and columns are added automatically. One Undo removes it all.",
    "Codes with leading zeros (such as 007) and long account numbers keep their digits when pasted. With a filter on, pasting does not touch hidden rows.",
  ] },
  { v: "v1.16.12", pl: [
    "Polski plik CSV i TSV (np. wyciąg z banku) otwiera się poprawnie: „-50,00” i „3 500,00” to prawdziwe kwoty, daty dd.mm.rrrr są datami z działającym filtrem, a polskie litery są czytelne także w plikach z Excela (Windows-1250).",
    "Kody pocztowe, numery z zerami na początku, numery kont i telefonów zostają dokładnie takie jak w pliku. CSV można wybrać w oknie otwierania, także na iPhonie i iPadzie, a „Zapisz” tworzy nowy plik .xlsx i nie rusza oryginału.",
  ], en: [
    "Polish CSV and TSV files (such as bank statements) now open correctly: “-50,00” and “3 500,00” are real amounts, dd.mm.yyyy dates work with the date filter, and Polish characters are readable even in files saved by Excel (Windows-1250).",
    "Postal codes, numbers with leading zeros, account and phone numbers stay exactly as in the file. CSV files can be picked in the open dialog, including on iPhone and iPad, and Save creates a new .xlsx file without touching the original.",
  ] },
  { v: "v1.16.11", pl: [
    "Zapisany plik ma dokładnie te wyniki, które widzisz na ekranie: po zmianie kwoty nowe są też sumy, salda i formuły w innych arkuszach. Widać je od razu także w podglądzie w telefonie i w poczcie.",
    "Pliki zapisane wcześniej ze starymi sumami poprawiają się same po otwarciu. Zapisz je jeszcze raz, żeby dobre wyniki trafiły też do pliku.",
    "Po wstawieniu lub usunięciu wiersza formuły w zapisanym pliku zachowują wyniki, a listy z UNIKATOWE, FILTRUJ i SORTUJ po ponownym otwarciu pokazują wszystkie pozycje.",
  ], en: [
    "The saved file now has exactly the results you see on screen: after you change an amount, totals, balances and formulas on other sheets are up to date too, including in phone and email previews.",
    "Files saved earlier with outdated totals correct themselves when opened. Save them once more to store the right results in the file.",
    "After inserting or deleting a row, formulas in the saved file keep their results, and UNIQUE, FILTER and SORT lists show every item when you reopen the file.",
  ] },
  { v: "v1.16.09", pl: [
    "Nowa Paleta poleceń (⌘K / Ctrl+K lub przycisk w górnym pasku / menu ⋯): błyskawicznie znajdujesz narzędzia po zwykłych słowach i synonimach (np. „rodo”, „przypnij”, „powtórki”), przeskakujesz między zakładkami arkuszy i wstawiasz dowolną z ~494 funkcji Excela prosto do paska formuły.",
    "Paleta zapamiętuje 5 ostatnio użytych narzędzi, podpowiada gdzie dane polecenie mieszka w menu oraz jaki ma skrót klawiszowy, i otwiera się natychmiast bez opóźniających animacji.",
  ], en: [
    "New Command Palette (⌘K / Ctrl+K or the button in the top bar / ⋯ menu): quickly find tools using plain words and synonyms (e.g. “gdpr”, “pin”, “duplicates”), jump between sheet tabs, and insert any of ~494 Excel functions straight into the formula bar.",
    "The palette remembers your 5 most recently used tools, shows where each command lives in the menu along with its shortcut, and opens instantaneously with zero animation delay.",
  ] },
  { v: "v1.16.08", pl: [
    "Płynniejsze przewijanie dużych i szerokich arkuszy (mniej przeliczeń układu i brak wielokrotnego odczytu stylów komórek w trakcie ruchu).",
    "Dokładniejsza pozycja wierszy przy powiększeniu tabeli (np. 110%).",
    "Otwieranie wieloarkuszowych plików z formułami nie uruchamia już w tle rozszerzonego silnika obliczeń bez potrzeby.",
  ], en: [
    "Smoother scrolling on large and wide sheets (fewer layout recalculations and no repeated cell style reads while scrolling).",
    "More accurate row positioning when the table is zoomed (for example at 110%).",
    "Opening multi-sheet workbooks with formulas no longer starts the extended background formula engine unnecessarily.",
  ] },
  { v: "v1.16.07", pl: [
    "Gdy klikniesz w środek już wpisanej formuły w pasku formuły albo przesuwasz po niej kursor strzałkami, od razu pokazuje się dymek ze składnią i podświetlonym aktywnym argumentem — także w formułach zagnieżdżonych (np. SUMA wewnątrz JEŻELI).",
    "Główne liczniki w pasku statystyk pod tabelą (Suma, Średnia, Liczba, Min, Max oraz sumy kolumn) płynnie przechodzą między liczbami przy zmianie zaznaczenia, z poszanowaniem ustawienia „Ogranicz ruch”.",
  ], en: [
    "Clicking inside an existing formula in the formula bar or moving the cursor with arrow keys now immediately shows the syntax tooltip with the active argument highlighted — including inside nested calls (such as SUM inside IF).",
    "Main counters in the stats bar below the table (Sum, Average, Count, Min, Max and column totals) now transition smoothly between numbers when the selection changes, respecting the Reduce Motion setting.",
  ] },
  { v: "v1.16.06", pl: [
    "Aplikacja liczy teraz prawie 500 funkcji Excela lokalnie w przeglądarce i offline — w tym finansowe (IRR, XIRR, NPV, XNPV, RATE, NPER), nowoczesne Excel 365 (LET, LAMBDA, WIERSZAMI/BYROW, MAP, REDUCE, SCAN, REGEXWYODRĘBNIJ), odwołania pośrednie (ADR.POŚR, PRZESUNIĘCIE) oraz rozbudowaną statystykę i funkcje inżynierskie.",
    "Zwykłe arkusze nadal działają w dotychczasowym błyskawicznym silniku bez dodatkowego obciążenia pamięci, a silnik rozszerzony uruchamia się w tle dopiero wtedy, gdy arkusz faktycznie używa jednej z nowych funkcji.",
    "Wszystkie ~500 funkcji są dostępne w autouzupełnianiu paska formuły oraz w oknie „Wstaw funkcję” (fx) po polsku i po angielsku.",
  ], en: [
    "The app now calculates nearly 500 Excel functions locally in your browser and offline — including financial (IRR, XIRR, NPV, XNPV, RATE, NPER), modern Excel 365 (LET, LAMBDA, BYROW, MAP, REDUCE, SCAN, REGEXEXTRACT), dynamic references (INDIRECT, OFFSET), and advanced statistical and engineering functions.",
    "Regular workbooks continue using the fast built-in engine with zero extra memory, while the extended engine starts lazily in the background only when a workbook actually uses one of the new functions.",
    "All ~500 functions are now available in formula bar autocomplete and the Insert Function (fx) dialog in both Polish and English.",
  ] },
  { v: "v1.16.05", pl: [
    "Formuły obsługują 7 nowych funkcji Excela: AGREGUJ (z pomijaniem błędów, ukrytych wierszy i zagnieżdżonych sum), finansowe PMT, FV i PV oraz tekstowe TEKST.PRZED, TEKST.PO i PODZIEL.TEKST (z rozlewaniem wyniku na sąsiednie komórki).",
    "Działają odwołania do rozlanego zakresu (np. =SUMA(A1#)) oraz polskie stałe tablicowe w zapisie {1\\2;3\\4}, a słownik nazw PL↔EN rozpoznaje już wszystkie ~500 oficjalnych funkcji Microsoft Excela.",
  ], en: [
    "Formulas now support 7 new Excel functions: AGGREGATE (ignoring errors, hidden rows and nested subtotals), financial PMT, FV and PV, and text functions TEXTBEFORE, TEXTAFTER and TEXTSPLIT (with 2D dynamic array spilling).",
    "Spilled range references (such as =SUM(A1#)) and Polish array constants {1\\2;3\\4} now work properly, and the PL↔EN function dictionary covers all ~500 official Microsoft Excel functions.",
  ] },
  { v: "v1.16.04", pl: [
    "Długi opis polecenia w środku koła poleceń można teraz przewinąć, żeby przeczytać go do końca. Kółkiem myszy lub dwoma palcami na touchpadzie przewijasz, gdy kursor jest w środku koła, a na iPadzie przeciągasz palcem po środku. Gdy jest więcej tekstu, opis delikatnie zanika przy brzegu. Krótkie opisy wyglądają jak dawniej.",
  ], en: [
    "A long command description in the middle of the command wheel can now be scrolled to read it to the end. Use the mouse wheel or a two-finger swipe on the touchpad while the pointer is in the middle of the wheel, or drag a finger across the middle on an iPad. When there is more text, the description fades softly at the edge. Short descriptions look as before.",
  ] },
  { v: "v1.16.03", pl: [
    "W posortowanym arkuszu wiersze zostają na miejscu po edycji, jak w Excelu. Dawniej po „Wyczyść zawartość” wyczyszczone wiersze od razu uciekały na koniec, a na ich miejsce wjeżdżały inne, więc wyglądało, jakby część komórek się nie wyczyściła. Żeby ułożyć wiersze od nowa, kliknij nagłówek kolumny i posortuj ponownie.",
    "W długim arkuszu Wyczyść, Wklej czy Wypełnij nie przewijają już widoku na początek: zostajesz przy wierszach, nad którymi pracujesz.",
  ], en: [
    "In a sorted sheet, rows now stay in place after you edit them, just like in Excel. Previously, after “Clear contents” the cleared rows jumped to the end and other rows slid into their place, so it looked as if some cells had not been cleared. To reorder the rows, click the column header and sort again.",
    "In a long sheet, Clear, Paste and Fill no longer scroll the view back to the top: you stay with the rows you are working on.",
  ] },
  { v: "v1.16.02", pl: [
    "Koło poleceń możesz ułożyć po swojemu: pod kołem jest mała zębatka, a w jej oknie widzisz podgląd koła i wybierasz, co stoi w wycinkach. Zmienisz Szukaj u góry i Zapisz na dole oraz cztery boczne polecenia osobno dla komórki, zaznaczonego zakresu, nagłówka kolumny, numeru wiersza i reszty ekranu.",
    "Polecenia przestawiasz przeciągnięciem wycinka na inny albo bez myszy: wybierz wycinek i polecenie z listy z wyszukiwarką. Jedno polecenie nie stoi w kole dwa razy, a „Przywróć domyślne” działa dla jednego miejsca i dla całości. Zmiana działa od razu, także w szybkim ruchu, i zostaje po zamknięciu aplikacji.",
    "Wycinek pod kursorem jest teraz wyraźnie widoczny: cały wysuwa się na zewnątrz koła w kolorze akcentu, a przy środku krótki łuk pokazuje kierunek. Przy przesuwaniu poprzedni wycinek chowa się płynnie, a nowy wysuwa się w tym samym czasie. Przy włączonym „Ogranicz ruch” zmienia się tylko kolor.",
    "Lista poleceń w edytorze koła obejmuje teraz wszystkie polecenia wstążki (np. Wklej, Wypełnij w dół, Notatka); każdy nowy przycisk wstążki pojawi się tam sam. Takie polecenia działają z koła, ale szybki ruch ich nie uruchamia, a w liście mają znacznik „Bez szybkiego ruchu”.",
  ], en: [
    "You can arrange the command wheel your own way: there is a small gear under the wheel, and its window shows a preview of the wheel where you choose what goes into each slice. You can change Search at the top and Save at the bottom, and the four side commands separately for a cell, a selected range, a column header, a row number and everywhere else.",
    "Move commands by dragging a slice onto another, or without a mouse: pick a slice and a command from the searchable list. A command never appears twice in the wheel, and “Restore defaults” works for one place or for everything. Changes work at once, also for the quick flick, and stay after you close the app.",
    "The slice under the cursor is now much easier to see: the whole slice slides out past the wheel in the accent colour, and a short arc near the centre shows the direction. When you move on, the previous slice fades back while the new one slides out at the same time. With “Reduce motion” on, only the colour changes.",
    "The command list in the wheel editor now covers every ribbon command (for example Paste, Fill down, Note); any new ribbon button appears there on its own. Such commands work from the wheel, but the quick flick does not run them, and the list marks them “No quick flick”.",
  ] },
  { v: "v1.16.01", pl: [
    "Nowa opcja w Widok → Tabela: „Szybki ruch w kole poleceń” (domyślnie wyłączona). Gdy ją włączysz, wciśnij środkowy przycisk myszy (albo przytrzymaj Q) i od razu przesuń kursor w jedną stronę: w górę uruchomi Szukaj, w dół Zapisz, na boki polecenia zależne od miejsca. Koło się wtedy nie rysuje, tylko przy kursorze na chwilę pojawia się nazwa uruchomionego polecenia. Gdy się zawahasz, koło pojawia się jak zwykle. Ostatnio używane polecenia zawsze wymagają koła.",
  ], en: [
    "New option in View → Table: “Quick flick in the command wheel” (off by default). When on, press the middle mouse button (or hold Q) and immediately move the cursor in one direction: up runs Search, down runs Save, sideways the commands that depend on where you are. The wheel is not drawn then; the name of the command that ran briefly appears next to the cursor. If you hesitate, the wheel appears as usual. Recently used commands always need the wheel.",
  ] },
  { v: "v1.16.00", pl: [
    "Koło poleceń podpowiada to, co pasuje do miejsca: nad komórką ma Kopiuj, Pokaż tylko takie, Ukryj takie i Edytuj, nad nagłówkiem kolumny — sortowanie, Szukaj w kolumnie i Zmień nazwę, nad numerem wiersza — Zaznacz, Wstaw i Kopiuj. Szukaj (góra) i Zapisz (dół) są zawsze w tym samym miejscu, a dwa dolne skosy to polecenia, których ostatnio używasz.",
    "Wycinek pod kursorem lekko się wysuwa, a gdy chwilę na nim zostaniesz, w środku koła pojawia się krótki opis i skrót klawiszowy.",
  ], en: [
    "The command wheel now suggests what fits the spot: over a cell it offers Copy, Show only these, Hide these and Edit; over a column header — sorting, Search in column and Rename; over a row number — Select, Insert and Copy. Search (top) and Save (bottom) always stay in the same place, and the two lower diagonals are the commands you used most recently.",
    "The slice under the cursor slides out a little, and when you rest on it a short description and the keyboard shortcut appear in the middle of the wheel.",
  ] },
  { v: "v1.15.01", pl: [
    "Stuknięcie dwoma palcami na iPadzie otwiera koło poleceń pewniej: nie trzeba trafić w ułamek sekundy, a gest działa też, gdy do iPada podłączona jest klawiatura lub gładzik.",
  ], en: [
    "Tapping with two fingers on iPad now opens the command wheel more reliably: no split-second timing needed, and it also works when a keyboard or trackpad is attached.",
  ] },
  { v: "v1.15.00", pl: [
    "Szybkie koło poleceń: kliknij środkowym przyciskiem myszy (na touchpadzie przytrzymaj Q), a pod kursorem pojawi się koło z najczęstszymi poleceniami — Szukaj, Filtry, Wpisywanie, Zapisz, Raport, Spisywanie i dwoma ostatnio używanymi. Wybierzesz kliknięciem albo od razu: wciśnij, przeciągnij w stronę polecenia i puść.",
  ], en: [
    "Quick command wheel: click the middle mouse button (on a touchpad, hold Q) and a wheel with your most-used commands appears under the cursor — Search, Filters, Entry, Save, Report, Transcribe and your two most recent ones. Pick with a click, or at once: press, drag towards a command and release.",
  ] },
  { v: "v1.14.25", pl: [
    "Wiersze mają dokładnie taką wysokość jak w Excelu — tekst zawinięty w komórce nie podnosi już pojedynczych wierszy, a za wąska data lub liczba pokazuje ### zamiast łamać się na dwie linie.",
  ], en: [
    "Rows now have exactly the same height as in Excel — wrapped text no longer makes single rows taller, and a date or number too wide for its column shows ### instead of breaking onto two lines.",
  ] },
  { v: "v1.14.24", pl: [
    "Dwukrotnie szybsze otwieranie dużych plików Excela — szybsze formatowanie dat i liczb oraz sprawniejsze budowanie tabeli przy zachowaniu pełnej zgodności wyglądu.",
  ], en: [
    "Twice as fast opening of large Excel files — faster date and number formatting and quicker table building while keeping the exact same look.",
  ] },
  { v: "v1.14.23", pl: [
    "Jeszcze szybsze otwieranie dużych plików Excela — szczególnie na Safari, iPhonie i iPadzie. Formatowanie warunkowe, walidacja danych i tabele są teraz czytane w jednym przebiegu w tle (silnik Rust/WASM), bez ponownego rozpakowywania pliku.",
  ], en: [
    "Even faster opening of large Excel files — especially on Safari, iPhone and iPad. Conditional formatting, data validation and tables are now read in a single background pass (Rust/WASM engine) without unpacking the file again.",
  ] },
  { v: "v1.14.22", pl: [
    "Puste wiersze między danymi są widoczne jak w Excelu — także po ponownym otwarciu pliku — więc numery wierszy i odstępy zgadzają się z arkuszem. Raport i Spisywanie nie liczą ich jako rekordów.",
  ], en: [
    "Empty rows between your data are shown just like in Excel — also after reopening the file — so row numbers and gaps match the sheet. Report and Transcribe don't count them as records.",
  ] },
  { v: "v1.14.21", pl: [
    "Wstawianie i usuwanie wierszy oraz kolumn w środku arkusza — z menu pod prawym klikiem (także na numerze wiersza i literze kolumny), ze wstążki (Narzędzia główne → Wstaw / Usuń) i skrótami Ctrl/⌘++ / Ctrl/⌘+−. Formuły, scalenia, formatowanie i tabele przesuwają się jak w Excelu.",
    "Menu komórki na niskim ekranie przewija się zamiast zasłaniać komórkę.",
  ], en: [
    "Insert and delete rows and columns in the middle of a sheet — from the right-click menu (also on row numbers and column letters), from the ribbon (Home → Insert / Delete) and with Ctrl/⌘++ / Ctrl/⌘+−. Formulas, merges, formatting and tables shift just like in Excel.",
    "The cell menu scrolls on short screens instead of covering the cell.",
  ] },
  { v: "v1.14.19", pl: [
    "Numery wierszy zostają po lewej przy przewijaniu w bok, także bez zablokowanej pierwszej kolumny.",
    "Telefon poziomo: tabela mieści się na ekranie razem z dolnym paskiem, wstążka chowa się przy przewijaniu, a panel boczny nie zasłania tabeli na starcie.",
    "Wpisywanie: kolejka „A-09, B-10” znajduje wiersze po fragmencie nazwy, a w „Ostatnie wpisy” jest przycisk Cofnij ostatni wpis.",
    "Spisywanie: na końcu listy wyraźny pasek „Wszystko spisane” z przyciskiem Zakończ.",
    "Kopiuj i Wytnij bez zaznaczonej komórki mówią, co zrobić, zamiast milczeć.",
    "Komórki w domyślnej czcionce pliku wyglądają tak samo jak reszta arkusza.",
    "Większe przyciski do stukania na telefonie i iPadzie (Zamknij, przyciski przy szukaniu, listy w kolejce).",
  ], en: [
    "Row numbers stay on the left when scrolling sideways, even without a frozen first column.",
    "Phone in landscape: the table fits on screen with the bottom bar, the ribbon hides while scrolling, and the side panel no longer covers the table at start.",
    "Entry: the queue “A-09, B-10” finds rows by part of their name, and “Recent entries” has an Undo last entry button.",
    "Transcribe: a clear “All done” bar with a Finish button at the end of the list.",
    "Copy and Cut without a selected cell tell you what to do instead of staying silent.",
    "Cells in the file's default font look the same as the rest of the sheet.",
    "Bigger tap targets on phone and iPad (Close, buttons by the search field, lists in the queue).",
  ] },
  { v: "v1.14.18", pl: [
    "Daty jak w polskim Excelu: zwykła data pokazuje się jako 11.12.2026 (dawniej 12/11/26 albo 11-12-26).",
    "Formuły zapisane w pliku bez wyniku (np. z innych programów) liczą się przy otwarciu zamiast pokazywać 0.",
    "Filtry: przycisk „Filtruj” zawsze widoczny na dole panelu, a Enter w polu szukania od razu filtruje.",
    "Litery kolumn (A, B, C…) zostają u góry przy przewijaniu, także bez zamrożonego nagłówka.",
    "Na iPhonie i iPadzie stuknięcie w podpowiedź wiersza we Wpisywaniu i w szybkim szukaniu znów działa.",
    "Wklejanie mówi, gdy część komórek nie zmieściła się w tabeli, a wycięte w innym arkuszu wkleja jako kopię i o tym informuje.",
  ], en: [
    "Dates as in Excel: a plain date shows as 11.12.2026 in Polish (previously 12/11/26 or 11-12-26).",
    "Formulas saved without a result (e.g. by other programs) are calculated on open instead of showing 0.",
    "Filters: the “Filter” button is always visible at the bottom of the panel, and Enter in the search field filters right away.",
    "Column letters (A, B, C…) stay on top while scrolling, even without a frozen header.",
    "On iPhone and iPad, tapping a row suggestion in Entry and in quick search works again.",
    "Paste tells you when some cells did not fit in the table, and cells cut on another sheet are pasted as a copy with a clear note.",
  ] },
  { v: "v1.14.15", pl: [
    "Szybsze otwieranie dużych plików Excela (.xlsx) w tle — nowy silnik w Rust/WebAssembly skraca czas wczytywania na telefonach i iPadach bez zamrażania ekranu.",
  ], en: [
    "Faster opening of large Excel (.xlsx) files in the background — a new Rust/WebAssembly engine cuts loading time on phones and iPads without freezing the screen.",
  ] },
  { v: "v1.14.14", pl: [
    "„Co nowego” znów aktualne: po aktualizacji pokazuje to, co doszło od Twojej poprzedniej wersji; pełna lista — z wersji w menu ⋯.",
  ], en: [
    "“What's new” is up to date again: after an update it shows what changed since your previous version; the full list is under the version in the ⋯ menu.",
  ] },
  { v: "v1.14.13", pl: [
    "Kolejka Wpisywania w rundach: po „Wpisz naraz” zaznacz kolejne i wpisz im naraz — aż do końca. Wpisane wiersze mają znaczek „wpisano: …”.",
    "„Inne w każdym wierszu”: wspólne pola wpisujesz raz, a to, co różne (np. nazwisko), od razu przy wierszach kolejki — z podpowiedziami jak w Excelu.",
    "Tryb smart w kolejce: przy wierszu widać, do którego cyklu wpisze, i można wybrać cykl ręcznie; Zdaj/Wydaj zostaje między rundami.",
    "Szybkie zaznaczanie w kolejce: Wszystkie / Żadne / Odwróć.",
  ], en: [
    "Entry queue in rounds: after “Enter at once”, tick the next ones and enter at once again — until done. Entered rows get an “entered: …” badge.",
    "“Different in each row”: type shared fields once and what differs (e.g. a name) right next to each queue row — with Excel-style suggestions.",
    "Smart mode in the queue: each row shows which cycle it will fill, and you can pick the cycle by hand; Return/Hand out stays between rounds.",
    "Quick ticking in the queue: All / None / Invert.",
  ] },
  { v: "v1.14.02", pl: [
    "Wpisywanie: wspólne wartości tylko zaznaczonym kartom kolejki; prostsze napisy, widoczna pinezka „Zostaw” i ściągawka pod polem celu.",
  ], en: [
    "Entry: shared values only for the ticked cards in the queue; plainer wording, a visible “Keep” pin and a cheat sheet under the target field.",
  ] },
  { v: "v1.14.00", pl: [
    "Nowy ekran startowy i arkusz startowy — szybki start bez szukania pliku.",
  ], en: [
    "New start screen and starter sheet — get going without hunting for a file.",
  ] },
  { v: "v1.13.00", pl: [
    "Telefon: sumy zaznaczenia pod Σ, filtr „Zmienione wiersze” i skrót do Wpisywania.",
  ], en: [
    "Phone: selection totals under Σ, a “Changed rows” filter and a shortcut to Entry.",
  ] },
  { v: "v1.12.00", pl: [
    "Wstążka jak w Excelu: karty poleceń, ekran Plik, jeden panel boczny (Filtry, Sortowanie, Formuły, Sprawdzanie), mini pasek nad zaznaczeniem i układ Klasyczny.",
    "Telefon: nowa góra i dół ekranu, karty arkuszy na dolnym pasku, panele na cały ekran.",
  ], en: [
    "Excel-style ribbon: command tabs, a File screen, one side panel (Filters, Sort, Formulas, Checks), a mini bar over the selection and a Classic layout.",
    "Phone: new top and bottom of the screen, sheet tabs on the bottom bar, full-screen panels.",
  ] },
  { v: "v1.03.00", pl: [
    "Wpisywanie smart: Zdaj / Wydaj same znajdują właściwą parę od/do w arkuszach z cyklami; kolejka całego stosu kart naraz.",
    "Menu ⋯ mówi, czy aplikacja uruchomi się bez internetu.",
  ], en: [
    "Smart entry: Return / Hand out find the right from/to pair in sheets with cycles; a whole stack of cards in one queue.",
    "The ⋯ menu tells you whether the app will start without internet.",
  ] },
  { v: "v1.01.00", pl: [
    "Wpisywanie: przepisujesz kartkę do arkusza — szukasz wiersza po numerze albo nazwisku, pola z podpowiedziami, podgląd zmian przed zapisem.",
  ], en: [
    "Entry: copy a paper card into the sheet — find the row by number or name, fields with suggestions, a preview of changes before saving.",
  ] },
  { v: "v1.00.00", pl: [
    "Motyw: Systemowy / Jasny / Ciemny — „Systemowy” zmienia się razem z ustawieniem telefonu lub komputera.",
    "Pytania jak w Excelu: „Zapisz / Nie zapisuj / Anuluj” zamiast systemowego OK/Anuluj; nazwy widoków i presetów wpisujesz we własnym oknie.",
    "Po wklejeniu, wypełnieniu, „Zamień wszystkie”, wyczyszczeniu czy przeniesieniu komórek — „Cofnij” prosto w dymku.",
    "Ctrl/⌘ + / otwiera wyszukiwalną listę skrótów; motyw szybko przełączysz Ctrl/⌘ + Alt + /.",
    "Po ponownym otwarciu tego samego pliku aplikacja proponuje powrót do arkusza i komórki, na której skończyłeś.",
    "Kopia ustawień (.json) w menu ⋯ — widoki, historia szukania, presety, profile anonimizacji i wygląd na nowe urządzenie.",
  ], en: [
    "Theme: System / Light / Dark — “System” follows your phone or computer setting.",
    "Excel-style questions: “Save / Don't save / Cancel” instead of the system OK/Cancel; view and preset names are typed in the app's own dialog.",
    "After paste, fill, “Replace all”, clear or moving cells — “Undo” right in the notification.",
    "Ctrl/⌘ + / opens a searchable shortcut list; toggle the theme quickly with Ctrl/⌘ + Alt + /.",
    "Reopening the same file offers to jump back to the sheet and cell where you left off.",
    "Settings backup (.json) in the ⋯ menu — views, search history, presets, anonymisation profiles and appearance for a new device.",
  ] },
];
// „v1.14.13” → 11413 (porównanie wersji)
const swbVerNum = (v) => { const m = /^v(\d+)\.(\d+)\.(\d+)$/.exec(String(v || "")); return m ? Number(m[1]) * 1e4 + Number(m[2]) * 100 + Number(m[3]) : -1; };
const SWB_SEEN_VERSION_KEY = "swb-seen-version";

function swbOfflineReady() {
  return !!(navigator.serviceWorker && navigator.serviceWorker.controller);
}

function swbSyncVersionItem() {
  const el = document.getElementById("appMenuBuild");
  if (!el) return;
  const v = typeof APP_BUILD_VERSION !== "undefined" ? APP_BUILD_VERSION : "";
  el.textContent = swbOfflineReady() ? t("menuVersionOffline", { v }) : t("menuVersion", { v });
  const kbd = document.getElementById("shortcutsMenuKbd");
  if (kbd && typeof swbKeyLabel === "function") kbd.textContent = `${swbKeyLabel("mod")} /`;
}

// since = poprzednio widziana wersja (po aktualizacji) — tylko nowsze wpisy; bez niej wszystkie
function swbShowWhatsNew(since) {
  const from = typeof since === "string" ? swbVerNum(since) : -1;
  const fresh = SWB_WHATS_NEW.filter((e) => swbVerNum(e.v) > from);
  const list = document.createElement("div");
  list.className = "app-dialog-whatsnew";
  (fresh.length ? fresh : SWB_WHATS_NEW).forEach((e) => {
    list.append(Object.assign(document.createElement("h3"), { className: "app-dialog-ver", textContent: e.v }));
    const ul = Object.assign(document.createElement("ul"), { className: "app-dialog-list" });
    (currentLang === "en" ? e.en : e.pl).forEach((line) => ul.append(Object.assign(document.createElement("li"), { textContent: line })));
    list.append(ul);
  });
  appDialog({
    title: t("whatsNewTitle", { v: APP_BUILD_VERSION }),
    content: list,
    actions: [{ label: t("close"), value: null, kind: "primary" }],
  });
}

async function swbCopyVersion() {
  const text = `Sheet Workbench ${APP_BUILD_VERSION}`;
  let ok = false;
  try { await navigator.clipboard.writeText(text); ok = true; } catch { /* brak uprawnień do schowka */ }
  toast(ok ? t("versionCopied", { v: APP_BUILD_VERSION }) : t("menuVersion", { v: APP_BUILD_VERSION }), "info", {
    action: t("whatsNewAction"), onAction: () => swbShowWhatsNew(),
  });
}

// Po aktualizacji: jeden dymek „Zaktualizowano do vX” z „Co nowego” (pierwsze uruchomienie — cisza).
function swbAnnounceUpdate() {
  // index.html idzie z sieci, więc nowy kod startuje jeszcze pod STARYM SW (obok „Aktualizuj”) —
  // czekamy z dymkiem, aż stroną steruje SW tej wersji (po kliknięciu „Aktualizuj” i przeładowaniu)
  const ctl = navigator.serviceWorker && navigator.serviceWorker.controller;
  if (ctl && !String(ctl.scriptURL || "").includes(`v=${APP_BUILD_VERSION}`)) return;
  let prev = null;
  try { prev = localStorage.getItem(SWB_SEEN_VERSION_KEY); localStorage.setItem(SWB_SEEN_VERSION_KEY, APP_BUILD_VERSION); } catch { return; }
  if (!prev || prev === APP_BUILD_VERSION) return;
  // wydanie czysto techniczne (bez wpisu nowszego niż poprzednia wersja) — sam dymek, bez starych nowości
  const fresh = SWB_WHATS_NEW.some((e) => swbVerNum(e.v) > swbVerNum(prev));
  setTimeout(() => toast(t("updatedTo", { v: APP_BUILD_VERSION }), "success", fresh ? { action: t("whatsNewAction"), onAction: () => swbShowWhatsNew(prev) } : null), 1200);
}

// ── S13: kopia ustawień ──────────────────────────────────────────────────────
// Tylko preferencje i własne listy (widoki, historia, presety, profile) — NIGDY treść plików,
// szkice ani pomiary urządzenia. Nazwy kluczy są sprawdzane także przy wczytywaniu kopii.
const SWB_BACKUP_CATS = [
  { id: "views", label: "backupCatViews", keys: ["swb-saved-views-v1", "excel-workbench-qs-history", "excel-workbench-sort-presets", "swb-notes-search-v1", "swb-smart-cycle-cols", "swb-table-structure"] },
  { id: "anon", label: "backupCatAnon", keys: ["swb-anon-profiles-v1", "swb-anon-prefs-v1"] },
  { id: "prefs", label: "backupCatPrefs", keys: null }, // reszta preferencji wyglądu i pracy
];
// pomiary/stany jednorazowe tego urządzenia i dane sesji — nie przenosimy
const SWB_BACKUP_SKIP = new Set(["swb-render-cost-v1", "swb-sessions-v1", "swb-scroll-nudge-v1", "swb-touch-range-hint-v1", SWB_SEEN_VERSION_KEY, "excel-workbench-cell-actions", "excel-workbench-cell-actions-collapsed"]);
const SWB_BACKUP_MAX_VALUE = 1024 * 1024;

function swbBackupKeyAllowed(key) {
  if (typeof key !== "string" || SWB_BACKUP_SKIP.has(key)) return false;
  return key.startsWith("swb-") || key.startsWith("excel-workbench-") || key === "localAi.prefs.v1";
}
function swbBackupCatOf(key) {
  const c = SWB_BACKUP_CATS.find((x) => x.keys && x.keys.includes(key));
  return c ? c.id : "prefs";
}
function swbBackupCollect() {
  const data = {};
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (!swbBackupKeyAllowed(k)) continue;
      const v = localStorage.getItem(k);
      if (v != null && v.length <= SWB_BACKUP_MAX_VALUE) data[k] = v;
    }
  } catch { /* brak dostępu do pamięci */ }
  return data;
}
function swbBackupCounts(data) {
  const n = { views: 0, anon: 0, prefs: 0 };
  Object.keys(data).forEach((k) => { n[swbBackupCatOf(k)]++; });
  return n;
}
function swbBackupChecks(counts) {
  const box = document.createElement("div");
  box.className = "app-dialog-checks";
  SWB_BACKUP_CATS.forEach((c) => {
    const label = document.createElement("label");
    label.className = "field checkbox";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.value = c.id;
    cb.checked = counts[c.id] > 0;
    cb.disabled = counts[c.id] === 0;
    const txt = document.createElement("span");
    txt.textContent = t(c.label);
    const small = Object.assign(document.createElement("small"), { textContent: t("backupCount", { n: counts[c.id] }) });
    label.append(cb, txt, small);
    box.append(label);
  });
  return box;
}
const swbCheckedCats = (box) => new Set(Array.from(box.querySelectorAll("input:checked")).map((cb) => cb.value));

async function swbOpenSettingsBackup() {
  const data = swbBackupCollect();
  const checks = swbBackupChecks(swbBackupCounts(data));
  const choice = await appDialog({
    title: t("backupTitle"),
    message: t("backupIntro"),
    content: checks,
    actions: [
      { label: t("backupSave"), value: "save", kind: "primary" },
      { label: t("backupLoad"), value: "load", kind: "secondary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (choice === "save") {
    const cats = swbCheckedCats(checks);
    const out = {};
    Object.entries(data).forEach(([k, v]) => { if (cats.has(swbBackupCatOf(k))) out[k] = v; });
    if (!Object.keys(out).length) { toast(t("backupNothing"), "info"); return; }
    const payload = { app: "sheet-workbench", kind: "settings", version: APP_BUILD_VERSION, exportedAt: new Date().toISOString(), data: out };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `sheet-workbench-ustawienia-${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    toast(t("backupSaved", { n: Object.keys(out).length }), "success");
  } else if (choice === "load") {
    swbPickSettingsFile();
  }
}

function swbPickSettingsFile() {
  const input = document.createElement("input");
  input.type = "file";
  input.accept = ".json,application/json";
  input.addEventListener("change", async () => {
    const f = input.files && input.files[0];
    if (f) await swbImportSettings(f);
  }, { once: true });
  input.click();
}

async function swbImportSettings(file) {
  let parsed = null;
  try { parsed = JSON.parse(await file.text()); } catch { /* nie JSON */ }
  if (!parsed || parsed.app !== "sheet-workbench" || parsed.kind !== "settings" || !parsed.data || typeof parsed.data !== "object") {
    toast(t("backupBadFile"), "error");
    return false;
  }
  const data = {};
  Object.entries(parsed.data).forEach(([k, v]) => { if (swbBackupKeyAllowed(k) && typeof v === "string" && v.length <= SWB_BACKUP_MAX_VALUE) data[k] = v; });
  const counts = swbBackupCounts(data);
  if (!Object.keys(data).length) { toast(t("backupNothing"), "info"); return false; }
  // podgląd przed wczytaniem: co jest w pliku, z którego dnia/wersji; wybór kategorii
  const checks = swbBackupChecks(counts);
  const when = parsed.exportedAt ? new Date(parsed.exportedAt) : null;
  const ok = await appDialog({
    title: t("backupImportTitle"),
    message: t("backupImportMsg", { when: when && !isNaN(/** @type {any} */ (when)) ? when.toLocaleString(I18N[currentLang]?.locale || "pl-PL") : "—", v: String(parsed.version || "—") }),
    content: checks,
    actions: [
      { label: t("backupImportOk"), value: true, kind: "primary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (ok !== true) return false;
  const cats = swbCheckedCats(checks);
  let n = 0;
  Object.entries(data).forEach(([k, v]) => {
    if (!cats.has(swbBackupCatOf(k))) return;
    try { localStorage.setItem(k, v); n++; } catch { /* brak miejsca */ }
  });
  // część ustawień (motyw, język, widoki) działa od razu, reszta czytana jest przy starcie
  if (typeof initTheme === "function") applyThemePref(getThemePref(), false);
  toast(t("backupLoaded", { n }), "success", {
    action: t("backupReload"),
    onAction: async () => { if (await confirmReloadWithUnsaved()) location.reload(); },
  });
  return true;
}

document.addEventListener("DOMContentLoaded", () => {
  document.getElementById("appMenuVersion")?.addEventListener("click", () => {
    document.getElementById("appMenu").hidden = true;
    document.getElementById("appMenuBtn")?.setAttribute("aria-expanded", "false");
    swbCopyVersion();
  });
  document.getElementById("settingsBackupItem")?.addEventListener("click", () => {
    document.getElementById("appMenu").hidden = true;
    document.getElementById("appMenuBtn")?.setAttribute("aria-expanded", "false");
    // pozycja menu właśnie zniknęła — okno ma oddać fokus na przycisk menu / Plik, nie na <body>
    swbFocusBack(null, "appMenuBtn", "rbFileBtn");
    swbOpenSettingsBackup();
  });
  swbSyncVersionItem();
  swbAnnounceUpdate();
});
