// Zwykłe domowe i biurowe tabele w różnych językach. Oczekiwane wyniki wpisane z nagłówków, zanim funkcja je zobaczyła.
// Rodzaje kolumn po znaku: t tekst, x tekst z cyframi, d data, n liczba, - pusta; inne wartości podane wprost.
const names = ["Ala", "Jan", "Ola", "Ewa", "Piotr", "Zofia"];
const value = {
  t: (i, c) => names[(i + c) % 6], x: (i, c) => `poz. ${i + c}`, "-": () => null,
  d: (i, c) => new Date(2026, (i + c) % 12, 1 + i), n: (i, c) => 100 + 7 * i + c,
};
const tables = [];
const add = (set, name, head, kinds, want, { own = {}, labels, rows = 6 } = {}) => tables.push({
  set, name, head: head.split("|"), labels: labels?.split("|"), want,
  rows: Array.from({ length: rows }, (_, i) => head.split("|").map((_h, c) => (own[c] ? own[c][i % own[c].length] : value[kinds[c]](i, c)))),
});

// 8 cykli po 4 kolumny, 563 wiersze, dalsze cykle zwykle puste: musi działać bez pytania.
const people = ["Imię i Nazwisko", "od", "do", "Długość"];
const eight = (sfx) => ["Nr.", ...Array.from({ length: 8 }, (_, g) => people.map((h) => h + sfx(g))).flat()].join("|");
for (const [name, sfx] of [["te same nagłówki", () => ""], ["numery dopisane przez aplikację", (g) => (g ? ` (${g + 1})` : "")], ["od, od2, od3…", (g) => (g ? g + 1 : "")]]) {
  add("8 cykli, 563 wiersze", name, eight(sfx), "ntddntddntddntddntddntddntddntddn",
    "imie i nazwisko B F J N R V Z AD, od C G K O S W AA AE, do D H L P T X AB AF, dlugosc E I M Q U Y AC AG; daty C D G H K L O P S T W X AA AB AE AF", { rows: 563 });
  const x = tables[tables.length - 1];
  // Cykl g jest wypełniony w co 3^g-tym wierszu, a dwa ostatnie wcale; ostatni wypełniony cykl bywa bez „do”.
  x.rows.forEach((r, i) => { for (let c = 1; c < r.length; c++) { const g = Math.floor((c - 1) / 4); if (g > 5 || i % 3 ** g || (c % 4 === 3 && i % 5 === 1)) r[c] = null; } });
}

const T = (...a) => add("nowe tabele", ...a);
// ── dom ──
T("budżet domowy", "Data|Kategoria|Opis|Kwota|Kto", "dtxnt", "bez grup; daty A");
T("budżet roczny", "Kategoria|Styczeń|Luty|Marzec|Kwiecień|Maj|Czerwiec|Razem", "tnnnnnnn", "bez grup");
T("zakupy", "Produkt|Ilość|Jednostka|Cena|Razem", "tntnn", "bez grup");
T("liczniki", "Miesiąc|Licznik początek|Licznik koniec|Zużycie kWh|Stawka 1|Stawka 2", "tnnnnn", "bez grup");
T("telefony obok siebie", "Imię|Nazwisko|Telefon 1|Telefon 2|E-mail 1|E-mail 2", "ttxxxx", "bez grup");
T("telefon z mailem", "Nazwisko|Telefon 1|E-mail 1|Telefon 2|E-mail 2", "txxxx", "telefon B D, e mail C E");
T("dzieci", "Rodzina|Dziecko 1|Data urodzenia 1|Dziecko 2|Data urodzenia 2|Dziecko 3|Data urodzenia 3", "ttdtdtd", "dziecko B D F, data urodzenia C E G; daty C E G");
T("tankowanie", "Data|Przebieg|Litry|Cena za litr|Kwota", "dnnnn", "bez grup; daty A");
T("auta", "Auto|Przegląd 1|Koszt 1|Przegląd 2|Koszt 2|OC do|AC do", "tdndndd", "przeglad B D, koszt C E; daty B D F G");
T("remont", "Pomieszczenie|Materiał|Koszt|Robocizna|Koszt|Razem", "tnnnnn", "bez grup");
// „Do 1” nie ma pary z innym numerem, a stoi między grupami.
T("wypożyczone książki", "Książka|Kto 1|Od 1|Do 1|Kto 2|Od 2|Oddano", "ttddtdd", "pyta place D; daty C D F G");
T("wizyty lekarskie", "Pacjent|Wizyta 1|Zalecenia 1|Wizyta 2|Zalecenia 2|Uwagi", "tdtdtt", "wizyta B D, zalecenia C E; daty B D");
T("mecze, drużyny obok siebie", "Drużyna 1|Drużyna 2|Wynik 1|Wynik 2", "ttnn", "bez grup");
T("mecze, drużyna z wynikiem", "Drużyna 1|Wynik 1|Drużyna 2|Wynik 2", "tntn", "druzyna A C, wynik B D");
T("oceny", "Uczeń|Ocena 1|Data 1|Ocena 2|Data 2|Średnia", "tndndn", "ocena B D, data C E; daty C E");
// „05.05.87” zapisane jest tak samo jak konto „04.01.20”; że to data, wie aplikacja (isDate) albo użytkownik.
T("urodziny jako tekst", "Imię|Data urodzenia", "t ", "bez grup; kropki B", { own: { 1: ["05.05.87", "12.11.90", "23.01.15", "07.08.61"] } });
// ── biuro ──
T("grafik dni", "Pracownik|Pon|Wt|Śr|Czw|Pt", "txxxxx", "bez grup");
T("grafik godzin", "Pracownik|Pon od|Pon do|Wt od|Wt do|Śr od|Śr do", "txxxxxx", "bez grup");
T("raty", "Umowa|Rata 1|Termin 1|Rata 2|Termin 2|Rata 3|Termin 3", "xndndnd", "rata B D F, termin C E G; daty C E G");
T("raty bez ostatniego terminu", "Umowa|Rata 1|Termin 1|Rata 2|Termin 2|Rata 3", "xndndn", "rata B D F, termin C E -; daty C E");
T("zadatek i raty", "Klient|Zadatek|Termin|Płatność 1|Termin 1|Płatność 2|Termin 2", "tndndnd", "platnosc D F, termin E G; całość C; daty C E G");
T("raty i suma za nimi", "Umowa|Rata|Kwota|Rata 2|Kwota 2|Rata 3|Kwota 3|Suma", "xdndndnn", "rata B D F, kwota C E G; daty B D F");
T("zaliczka i rozliczenie", "Pracownik|Zaliczka|Data|Rozliczenie|Data", "tndnd", "bez grup; daty C E");
T("najem", "Lokal|Najemca|od|do|Czynsz|Kaucja", "xtddnn", "bez grup; daty C D");
T("uwagi w każdej grupie", "Nr|Osoba|od|do|Uwagi|Osoba2|od2|do2|Uwagi2", "ntddttddt", "osoba B F, od C G, do D H, uwagi E I; daty C D G H");
T("uwagi między grupami o tych samych nazwach", "Osoba|od|do|Uwagi|Osoba|od|do", "tddttdd", "pyta place D; daty B C F G");
T("zastępca zamiast drugiej osoby", "Osoba|od|do|Zastępca|od2|do2", "tddtdd", "pyta place D; daty B C E F");
T("delegacje z sumą diet", "Pracownik|Wyjazd|Powrót|Dieta|Wyjazd 2|Powrót 2|Dieta 2|Razem diety", "tddnddnn", "wyjazd B E, powrot C F, dieta D G; daty B C E F");
// Dieta stoi między grupami i nie ma pary: nagłówki nie mówią, czy dotyczy pierwszego wyjazdu, czy całego wiersza.
T("delegacje bez drugiej diety, potem Razem", "Pracownik|Wyjazd|Powrót|Dieta|Wyjazd 2|Powrót 2|Razem", "tddnddn", "pyta place D; daty B C E F");
T("ekipy, w środkowej brak „do”", "Zlecenie|Ekipa|od|do|Ekipa|od|Ekipa|od|do", "xtddtdtdd", "ekipa B E G, od C F H, do D - I; daty C D F H I");
T("brak czwartej grupy", "Osoba|od|do|Osoba 2|od 2|do 2|Osoba 3|od 3|do 3|Osoba 5|od 5|do 5", "tddtddtddtdd", "osoba A D G J, od B E H K, do C F I L; daty B C E F H I K L");
T("dalsze grupy puste", "Osoba 1|od 1|do 1|Osoba 2|od 2|do 2|Osoba 3|od 3|do 3", "tdd------", "osoba A D G, od B E H, do C F I; daty B C E F H I");
T("numery dopisane przez aplikację", "Osoba|od|do|Osoba (2)|od (2)|do (2)", "tddtdd", "osoba A D, od B E, do C F; daty B C E F");
T("osoba na końcu grupy, ostatnia ucięta", "Od|Do|Kto|Od|Do|Kto|Od|Do", "ddtddtdd", "pyta layout A B C D E F G H; daty A B D E G H");
T("monterzy i materiały", "Zlecenie|Monter 1|Od 1|Do 1|Monter 2|Od 2|Do 2|Materiał 1|Ilość 1|Materiał 2|Ilość 2", "xtddtddtntn", "pyta layout B C D H I; pyta layout E F G J K; daty C D F G");
T("dwie osoby, jeden termin", "Osoba 1|Osoba 2|od|do", "ttdd", "bez grup; daty C D");
T("premie i potrącenia", "Pracownik|Podstawa|Premia 1|Premia 2|Potrącenie 1|Potrącenie 2|Do wypłaty", "tnnnnnn", "bez grup");
T("zakup i sprzedaż", "Nazwa|Cena zakupu|Data zakupu|Cena sprzedaży|Data sprzedaży", "tndnd", "bez grup; daty C E");
T("puste nagłówki", "Nazwa|Kolumna 2|Kwota|Kolumna 4", "ttnt", "bez grup");
T("adresy", "Klient|Ulica 1|Miasto 1|Ulica 2|Miasto 2", "txtxt", "ulica B D, miasto C E");
T("ankieta", "Osoba|Pytanie 1|Pytanie 2|Pytanie 3|Pytanie 4", "tnnnn", "bez grup");
T("ankieta z komentarzami", "Osoba|Pytanie 1|Komentarz 1|Pytanie 2|Komentarz 2", "tntnt", "pytanie B D, komentarz C E");
T("stany na dzień", "Towar|Stan na 1.01|Stan na 1.02|Stan na 1.03", "tnnn", "bez grup");
T("terminy jako tekst z rokiem", "Zadanie|Termin", "x ", "bez grup; daty B", { own: { 1: ["5.01.2026", "12.02.2026", "2026-03-04", "7/4/2026"] } });
T("rozdziały", "Rozdział|Tytuł|Strony", " tn", "bez grup", { own: { 0: ["1.1.1", "1.1.2", "1.2.1", "2.1.1"] } });
// ── nazwy z numerem w środku albo na początku ──
T("etapy", "Projekt|Etap 1 Start|Etap 1 Koniec|Etap 2 Start|Etap 2 Koniec", "xdddd", "etap|start B D, etap|koniec C E; daty B C D E");
T("tygodnie ze skrótem", "Handlowiec|Tydz. 1 plan|Tydz. 1 wynik|Tydz. 2 plan|Tydz. 2 wynik", "tnnnn", "tydz|plan B D, tydz|wynik C E");
T("sale", "Dzień|Sala 1 od|Sala 1 do|Sala 2 od|Sala 2 do", "dxxxx", "sala|od B D, sala|do C E; daty A");
T("numer na początku", "Umowa|1. rata|1. termin|2. rata|2. termin", "xndnd", "|rata B D, |termin C E; daty C E");
T("plan i wykonanie kwartałów", "Dział|Plan Q1|Wykonanie Q1|Plan Q2|Wykonanie Q2", "tnnnn", "plan q B D, wykonanie q C E");
T("same kwartały", "Dział|Q1|Q2|Q3|Q4|Razem", "tnnnnn", "bez grup");
T("miesiące słowem", "Dział|Styczeń przychód|Styczeń koszt|Luty przychód|Luty koszt", "tnnnn", "bez grup");
T("numery rzymskie", "Inwestycja|Etap I|Koszt I|Etap II|Koszt II|Etap III|Koszt III", "xdndndn", "etap B D F, koszt C E G; daty B D F");
T("warianty literami", "Produkt|Cena A|Ilość A|Cena B|Ilość B", "tnnnn", "bez grup");
// ── numery, które nie są grupami ──
T("stawki z procentem", "Towar|Netto 5%|VAT 5%|Netto 8%|VAT 8%", "tnnnn", "bez grup");
T("stawki bez procentu", "Towar|Netto 5|VAT 5|Netto 23|VAT 23", "tnnnn", "pyta numbers B C D E");
T("progi ilości", "Produkt|Cena 1|Rabat 1|Cena 10|Rabat 10|Cena 100|Rabat 100", "tnnnnnn", "pyta numbers B C D E F G");
T("jednostki", "Materiał|Cena m2|Ilość m2|Cena m3|Ilość m3", "tnnnn", "bez grup");
T("waluty", "Faktura|Kwota EUR|Kwota PLN|Kurs", "xnnn", "bez grup");
T("dwa pola na dwa lata", "Miasto|Sprzedaż 2024|Zysk 2024|Sprzedaż 2025|Zysk 2025", "tnnnn", "pyta years B C D E");
T("jedno pole na dwa lata", "Miasto|Sprzedaż 2024|Sprzedaż 2025|Zmiana %", "tnnn", "bez grup");
T("same lata", "Miasto|2023|2024|2025", "tnnn", "bez grup");
T("suma i części", "Oddział|Suma|Sztuk|Suma 1|Sztuk 1|Suma 2|Sztuk 2", "tnnnnnn", "pyta whole B C");
// ── etykiety scalone nad nagłówkami ──
// Etykiety ze słów nie mówią, czy bloki wolno łączyć: „Styczeń, Luty” wygląda tak samo jak „Zakup, Sprzedaż” i „Razem, Styczeń”.
T("Razem nad pierwszym blokiem", "Dział|Plan|Wynik|Plan|Wynik|Plan|Wynik", "tnnnnnn", "pyta layout B C D E F G", { labels: "|Razem|Razem|Styczeń|Styczeń|Luty|Luty" });
T("miesiące nad blokami", "Dział|Plan|Wynik|Plan|Wynik|Plan|Wynik", "tnnnnnn", "pyta layout B C D E F G", { labels: "|Styczeń|Styczeń|Luty|Luty|Marzec|Marzec" });
// ── inne języki ──
T("angielski: faktury", "Invoice No|Invoice date|Due date|Net|VAT|Gross", "xddnnn", "bez grup; daty B C");
T("angielski: zadania", "Task|Assignee|Start|End|Assignee 2|Start 2|End 2", "xtddtdd", "assignee B E, start C F, end D G; daty C D F G");
T("angielski: kamienie milowe bez trzeciego", "Project|Milestone 1|Due 1|Milestone 2|Due 2|Milestone 4|Due 4", "xtdtdtd", "milestone B D F, due C E G; daty C E G");
T("angielski: ilość i cena", "Item|Qty|Price|Qty|Price|Total", "tnnnnn", "qty B D, price C E");
T("niemiecki: ucięta trzecia grupa", "Nr.|Mitarbeiter|von|bis|Mitarbeiter2|von2|bis2|Mitarbeiter3|von3", "ntddtddtd", "mitarbeiter B E H, von C F I, bis D G -; daty C D F G I");
T("niemiecki: kwoty", "Kunde|Betrag|Betrag netto|Betrag brutto", "tnnn", "bez grup");
T("francuski", "Client|Début|Fin|Début 2|Fin 2", "tdddd", "debut B D, fin C E; daty B C D E");
T("hiszpański: całość i części", "Cliente|Fecha|Importe|Fecha 1|Importe 1|Fecha 2|Importe 2", "tdndndn", "pyta whole B C; daty B D F");
T("włoski", "Cognome|Dal|Al|Cognome|Dal|Al", "tddtdd", "cognome A D, dal B E, al C F; daty B C E F");
T("ukraiński", "Клієнт|Початок|Кінець|Початок2|Кінець2", "tdddd", "початок B D, кінець C E; daty B C D E");
T("turecki", "Müşteri|Başlangıç|Bitiş|Başlangıç 2|Bitiş 2", "tdddd", "baslangıc B D, bitis C E; daty B C D E");
T("japoński", "担当者1|開始1|終了1|担当者2|開始2|終了2", "tddtdd", "担当者 A D, 開始 B E, 終了 C F; daty B C E F");
T("szwedzki", "Kund|Startdatum|Slutdatum|Belopp", "tddn", "bez grup; daty B C");
// ── druga tura, dopisana po poprawkach z pierwszej ──
const U = (...a) => add("nowe tabele, druga tura", ...a);
U("szczepienia", "Zwierzę|Szczepionka 1|Podano 1|Szczepionka 2|Podano 2|Szczepionka 3|Podano 3|Weterynarz", "ttdtdtdt", "szczepionka B D F, podano C E G; daty C E G");
U("kurs i cena w dwóch sklepach", "Produkt|Sklep|Cena|Sklep|Cena|Najtaniej", "ttntnt", "sklep B D, cena C E");
U("wycieczka", "Dzień|Miejsce|Nocleg|Koszt noclegu|Uwagi", "dttnt", "bez grup; daty A");
U("trening", "Ćwiczenie|Seria 1|Seria 2|Seria 3|Ciężar 1|Ciężar 2|Ciężar 3", "tnnnnnn", "bez grup");
U("trening parami", "Ćwiczenie|Powtórzenia 1|Ciężar 1|Powtórzenia 2|Ciężar 2|Powtórzenia 3|Ciężar 3", "tnnnnnn", "powtorzenia B D F, ciezar C E G");
U("ciśnienie rano i wieczorem", "Data|Skurczowe|Rozkurczowe|Tętno|Skurczowe|Rozkurczowe|Tętno", "dnnnnnn", "skurczowe B E, rozkurczowe C F, tetno D G; daty A");
U("inwentaryzacja", "Nr inw.|Nazwa|Data zakupu|Wartość|Sala 12", "xtdnt", "bez grup; daty C");
U("naprawy, trzeci fachowiec inaczej", "Usterka|Fachowiec|Data|Koszt|Fachowiec 2|Data 2|Koszt 2|Serwis 3|Data 3|Koszt 3", "ttdntdntdn", "pyta missing H = fachowiec w grupie 3; daty C F I");
U("płatność za grupami", "Zlecenie|Kierowca 1|Wyjazd 1|Kierowca 2|Wyjazd 2|Kwota 1|Kwota 2", "xtdtdnn", "pyta place F G; daty C E");
U("kwota tylko w drugiej grupie", "Osoba|od|do|Osoba2|od2|do2|Kwota2", "tddtddn", "pyta place G; daty B C E F");
U("kwota w drugiej grupie, suma w pierwszej", "Osoba|od|do|Suma|Osoba2|od2|do2|Kwota2", "tddntddn", "pyta place D H; daty B C F G");
U("nagłówek „do” powtórzony bez numeru", "Osoba|od|do|Osoba2|od2|do", "tddtdd", "osoba A D, od B E, do C F; daty B C E F");
U("numer tylko w jednym polu", "Umowa|Termin|Kwota|Termin 2|Kwota", "xdndn", "termin B D, kwota C E; daty B D");
U("zamówienia i zwroty", "Klient|Data|Kwota|Data|Kwota|Data", "tdndnd", "pyta layout B C D E F; daty B D F");
U("telefony w grupach", "Firma|Kontakt 1|Telefon 1|Kontakt 2|Telefon 2|Telefon 3", "ttxtxx", "kontakt B D -, telefon C E F");
U("numer pokoju", "Gość|Pokój 101|Pokój 102|Pokój 103", "tnnn", "bez grup");
U("pokoje, dwa pola", "Miesiąc|Pokój 101 noce|Pokój 101 kwota|Pokój 102 noce|Pokój 102 kwota", "tnnnn", "pyta numbers B C D E");
U("opłaty za media", "Miesiąc|Prąd|Prąd zł|Gaz|Gaz zł|Woda|Woda zł", "tnnnnnn", "bez grup");
U("portugalski", "Funcionário|Início|Fim|Funcionário 2|Início 2|Fim 2|Observações", "tddtddt", "funcionario A D, inicio B E, fim C F; daty B C E F");
U("czeski z podkreśleniem", "Zakázka|Osoba_1|Od_1|Do_1|Osoba_2|Od_2|Do_2", "xtddtdd", "osoba B E, od C F, do D G; daty C D F G");
// Nagłówki nie mówią, czy notatka między grupami dotyczy pierwszej grupy, czy całego wiersza.
U("holenderski, notatka między grupami", "Klant|Bedrag 1|Datum 1|Notitie|Bedrag 2|Datum 2", "tndtnd", "pyta place D; daty C F");
U("angielski: etykieta Total na końcu", "Region|Units|Revenue|Units|Revenue|Units|Revenue", "tnnnnnn", "pyta layout B C D E F G", { labels: "|North|North|South|South|Total|Total" });
U("grecki", "Πελάτης|Έναρξη|Λήξη|Έναρξη 2|Λήξη 2", "tdddd", "εναρξη B D, ληξη C E; daty B C D E");
U("lata po obu stronach", "Dział|Plan 2025|Plan 2026|Wynik 2025|Wynik 2026", "tnnnn", "bez grup");
U("rok na początku", "Dział|2025 plan|2025 wynik|2026 plan|2026 wynik", "tnnnn", "pyta years B C D E");
U("osoba dopiero po datach", "Od|Do|Kto|Od 2|Do 2|Kto 2|Od 3|Do 3", "ddtddtdd", "od A D G, do B E H, kto C F -; daty A B D E G H");
U("kod pozycji z zerem", "Pozycja|Opis|Wartość", " tn", "bez grup; kropki A", { own: { 0: ["01.02.10", "01.02.11", "01.03.10", "02.01.10"] } });
// ── trzecia tura: po przejściu na bilans kolumn, oczekiwania wpisane przed uruchomieniem ──
const Z = (...a) => add("trzecia tura, zwykłe", ...a);
Z("abonamenty", "Usługa|Dostawca|Data umowy|Opłata miesięczna|Koniec umowy", "ttdnd", "bez grup; daty C E");
Z("biblioteczka", "Tytuł|Autor|Rok wydania|Półka|Pożyczona komu", "ttnxt", "bez grup");
Z("lista płac", "Nr|Nazwisko|Brutto|ZUS|Podatek|Netto|Data wypłaty", "ntnnnnd", "bez grup; daty G");
Z("reklamacje", "Nr zgłoszenia|Klient|Zgłoszono|Rozpatrzono|Status|Kwota zwrotu", "xtddtn", "bez grup; daty C D");
Z("temperatury", "Dzień|Rano|Południe|Wieczór|Średnia", "dnnnn", "bez grup; daty A");
Z("obecność na zajęciach", "Uczestnik|Zajęcia 1|Zajęcia 2|Zajęcia 3|Zajęcia 4|Razem", "tttttn", "bez grup");
Z("gwarancje", "Sprzęt|Kupiono|Gwarancja do|Cena|Sklep", "tddnt", "bez grup; daty B C");
Z("przelewy ratalne", "Umowa|Kwota umowy|Rata 1 kwota|Rata 1 data|Rata 2 kwota|Rata 2 data|Rata 3 kwota|Rata 3 data|Uwagi", "xnndndndt", "rata|kwota C E G, rata|data D F H; daty D F H");
Z("ekipy na budowie", "Budowa|Ekipa 1|Od 1|Do 1|Ekipa 2|Od 2|Do 2|Ekipa 3|Od 3|Do 3", "ttddtddtdd", "ekipa B E H, od C F I, do D G J; daty C D F G I J");
Z("dyżury o tych samych nagłówkach", "Tydzień|Lekarz|Od|Do|Lekarz|Od|Do", "ntddtdd", "lekarz B E, od C F, do D G; daty C D F G");
Z("dyżury z etykietami", "Tydzień|Lekarz|Od|Do|Lekarz|Od|Do", "ntddtdd", "lekarz B E, od C F, do D G; daty C D F G", { labels: "|Dyżur 1|Dyżur 1|Dyżur 1|Dyżur 2|Dyżur 2|Dyżur 2" });
Z("ucięty ostatni etap", "Projekt|Etap 1 opis|Etap 1 termin|Etap 2 opis|Etap 2 termin|Etap 3 opis", "xtdtdt", "etap|opis B D F, etap|termin C E -; daty C E");
Z("numer tylko nad pierwszą kolumną", "Pacjent|Wizyta 1|Lekarz|Zalecenia|Wizyta 2|Lekarz|Zalecenia", "tdttdtt", "wizyta B E, lekarz C F, zalecenia D G; daty B E");
Z("rzymskie w środku", "Szkoła|Semestr I uczniowie|Semestr I średnia|Semestr II uczniowie|Semestr II średnia", "tnnnn", "semestr|uczniowie B D, semestr|srednia C E");
Z("półrocza rzymskie z przodu", "Dział|I półrocze plan|I półrocze wynik|II półrocze plan|II półrocze wynik", "tnnnn", "|polrocze plan B D, |polrocze wynik C E");
Z("dwa słowa przed numerem", "Auto|Wymiana oleju 1 data|Wymiana oleju 1 przebieg|Wymiana oleju 2 data|Wymiana oleju 2 przebieg", "tdndn", "wymiana oleju|data B D, wymiana oleju|przebieg C E; daty B D");
Z("angielski: raty w nawiasach bez spacji", "Loan|Due(1)|Paid(1)|Due(2)|Paid(2)|Due(3)|Paid(3)", "xdndndn", "due B D F, paid C E G; daty B D F");
Z("niemiecki: urlopy", "Mitarbeiter|Urlaub 1 von|Urlaub 1 bis|Urlaub 2 von|Urlaub 2 bis|Resturlaub", "tddddn", "urlaub|von B D, urlaub|bis C E; daty B C D E");
Z("hiszpański: płatności", "Proveedor|Pago 1|Fecha 1|Pago 2|Fecha 2|Saldo", "tndndn", "pago B D, fecha C E; daty C E");
Z("słowacki: zmiany", "Deň|Meno|Od|Do|Meno 2|Od 2|Do 2|Poznámka", "dtxxtxxt", "meno B E, od C F, do D G; daty A");
Z("osoba i kwota od drugiej z numerem", "Lp.|Kierowca|Trasa|Km|Kierowca 2|Trasa 2|Km 2|Kierowca 3|Trasa 3|Km 3", "nttnttnttn", "kierowca B E H, trasa C F I, km D G J");
Z("budżet z rokiem w jednej kolumnie", "Zadanie|Etap 1 koszt|Etap 1 termin|Etap 2 koszt|Etap 2 termin|Budżet 2026", "tndndn", "etap|koszt B D, etap|termin C E; daty C E");
const Q = (...a) => add("trzecia tura, podchwytliwe", ...a);
Q("faktura i wpłaty od numeru 2, każda wpłata częściowa", "Faktura|Kwota|Data|Kwota 2|Data 2|Kwota 3|Data 3", "xndndnd", "pyta whole B C; daty C E G", { own: { 1: [900, 1000, 800], 3: [300, 500, 200], 5: [400, 100, 600] } });
Q("faktura ze statusem i wpłaty od numeru 2", "Faktura|Kwota|Status|Kwota 2|Status 2|Kwota 3|Status 3", "xntntnt", "pyta whole B C", { own: { 1: [900, 1000, 800], 3: [300, 500, 200], 5: [400, 100, 600] } });
Q("etykiety Zakup i Sprzedaż nad numerami", "Towar|Data 1|Cena 1|Data 2|Cena 2", "tdndn", "pyta layout B C D E; daty B D", { labels: "|Zakup|Zakup|Sprzedaż|Sprzedaż" });
Q("etykieta tylko nad drugim blokiem", "Klient|Data|Kwota|Data|Kwota", "tdndn", "pyta whole B C; daty B D", { labels: "|||Zaliczka 1|Zaliczka 1" });
Q("lata jako etykiety", "Oddział|Plan|Wynik|Plan|Wynik", "tnnnn", "pyta years B C D E", { labels: "|2025|2025|2026|2026" });
Q("kwota całości i stawki", "Towar|Netto|Netto 5|VAT 5|Netto 8|VAT 8", "tnnnnn", "pyta numbers B C D E F");
Q("kwota całości, części 1 i 5", "Towar|Kwota|Kwota 1|Data 1|Kwota 5|Data 5", "tnndnd", "pyta numbers C D E F; daty D F");
// Pytanie o te same kolumny: całość czy (kolejna) grupa.
Q("trzecia grupa bez numeru", "Projekt|Etap 1 data|Etap 1 koszt|Etap 2 data|Etap 2 koszt|Etap data|Etap koszt", "tdndndn", "pyta whole F G; daty B D F");
Q("środkowa grupa pod inną nazwą, bez numeru", "Osoba|Od|Do|Zmiennik|Start|Koniec|Osoba|Od|Do", "tddtddtdd", "pyta place D E F; daty B C E F H I");
Q("numer 2 wpisany dwa razy", "Zadanie|Osoba 1|Termin 1|Osoba 2|Termin 2|Osoba 2|Termin 2", "ttdtdtd", "pyta layout D F; pyta layout E G; daty C E G");
Q("miesiące liczbą", "Sklep|Obrót 1/2026|Marża 1/2026|Obrót 2/2026|Marża 2/2026", "tnnnn", "pyta years B C D E");
Q("Uwagi po każdej grupie oprócz ostatniej", "Osoba 1|Od 1|Do 1|Uwagi|Osoba 2|Od 2|Do 2|Uwagi|Osoba 3|Od 3|Do 3", "tddttddttdd", "pyta place D H; daty B C F G J K");
Q("telefony obok grup", "Firma|Telefon 1|Telefon 2|Umowa 1 od|Umowa 1 do|Umowa 2 od|Umowa 2 do", "txxdddd", "pyta place B C; daty D E F G");
Q("wersje i konta", "Moduł|Wersja|Konto|Kwota", "t  n", "bez grup; kropki B C", { own: { 1: ["1.2.24", "1.3.25", "2.1.26"], 2: ["04.01.20", "04.02.15", "05.01.31"] } });
Q("puste nagłówki obok „Koszt”", "Pokój|Koszt||Koszt|", "tntnt", "pyta layout B C D E");
Q("litery zamiast numerów", "Trasa|Punkt A nazwa|Punkt A km|Punkt B nazwa|Punkt B km", "ttntn", "bez grup");
Q("numer grupy tylko przy dacie, kwota dalej", "Umowa|Data 1|Data 2|Data 3|Kwota 1|Kwota 2|Kwota 3|Osoba 1|Osoba 2|Osoba 3", "xdddnnnttt", "bez grup; daty B C D");
Q("koszt po każdej osobie, suma na końcu bez numeru", "Osoba 1|Koszt 1|Osoba 2|Koszt 2|Osoba 3|Koszt", "tntntn", "pyta missing F = koszt w grupie 3");
// ── po drugiej ślepej próbie: odmiany poprawionych układów, oczekiwania wpisane przed uruchomieniem ──
const V = (...a) => add("odmiany po drugiej ślepej próbie", ...a);
const cover = [900, 1000, 800], part = [300, 500, 200];
V("spójnik I wielką literą w każdej grupie", "IMIĘ I NAZWISKO|OD|DO|IMIĘ I NAZWISKO|OD|DO", "tddtdd", "imie i nazwisko A D, od B E, do C F; daty B C E F");
V("metry kwadratowe między grupami", "Lokal|Czynsz 1|Data 1|Powierzchnia m2|Czynsz 2|Data 2", "tndnnd", "pyta place D; daty C F");
V("opis, kwota i stawka, pierwsza kwota pokrywa resztę", "Faktura|Opis|Kwota|VAT %|Opis|Kwota|VAT %|Opis|Kwota|VAT %", "xtnntnntnn", "pyta whole B C D", { own: { 2: cover, 5: part, 8: part, 3: [23], 6: [23], 9: [23] } });
V("opis, kwota i stawka, kwoty niezależne", "Faktura|Opis|Kwota|VAT %|Opis|Kwota|VAT %|Opis|Kwota|VAT %", "xtnntnntnn", "opis B E H, kwota C F I, vat % D G J", { own: { 3: [23], 6: [23], 9: [23] } });
V("trzecia grupa pusta, pod inną nazwą i bez numeru", "Zlecenie|Osoba|od|do|Osoba|od|do|Prac.|od|do", "xtddtdd---", "pyta missing H = osoba w grupie 3; daty C D F G I J");
V("zamieniona kolejność w drugiej z czterech grup", "Osoba|od|do|Uwagi|Osoba|Uwagi|od|do|Osoba|od|do|Uwagi|Osoba|od|do|Uwagi", "tddtttddtddttddt", "pyta layout A B C D E F G H I J K L M N O P; daty B C G H J K N O");
V("etykiety Zakup i Sprzedaż tylko nad pierwszą z trzech kolumn", "Towar|Netto|VAT|Brutto|Netto|VAT|Brutto", "tnnnnnn", "pyta layout B C D E F G", { labels: "|Zakup|||Sprzedaż||" });
V("etykiety Rata 1 i Rata 2 tylko nad pierwszą kolumną", "Umowa|Kwota|Termin|Kwota|Termin", "xndnd", "kwota B D, termin C E; daty C E", { labels: "|Rata 1||Rata 2|" });
V("jedno pole na miesiące 2025-01", "Dział|Plan 2025-01|Plan 2025-02|Plan 2025-03", "tnnn", "bez grup");
V("pojedynczy numer za grupami", "Klient|Rata 1|Termin 1|Rata 2|Termin 2|Adres 2", "tndndx", "pyta place F; daty C E");
V("pusta kolumna z nagłówkiem za grupami", "Faktura|Kwota 1|Termin 1|Kwota 2|Termin 2|Uwagi", "xndnd-", "kwota B D, termin C E; daty C E");
V("numer grupy w nawiasie ze słowem", "Umowa|Kwota (rata 1)|Termin (rata 1)|Kwota (rata 2)|Termin (rata 2)", "xndnd", "kwota (rata B D, termin (rata C E; daty C E");
// ── ostatnia ślepa próba: kolumna dopisana za ostatnią grupą, z jej numerem, a w innych grupach jej nie ma ──
const W = (...a) => add("trzecia ślepa próba, dopisana kolumna", ...a);
W("grafik dyżurów, „do” tylko w drugiej grupie", "Data|Osoba 1|od 1|Osoba 2|od 2|do 2", "dtdtdd", "pyta place F; daty A C E F");
W("opieka, recepta tylko z drugiej wizyty", "Senior|Wizyta 1 data|Wizyta 1 lekarz|Wizyta 1 koszt|Wizyta 2 data|Wizyta 2 lekarz|Wizyta 2 koszt|Wizyta 2 recepta", "tdtndtnt", "pyta place H; daty B E");
W("hodowla, dawka tylko z drugiego szczepienia", "Miot|Szczepienie|Data|Szczepienie 2|Data 2|Dawka 2", "xtdtdn", "pyta place F; daty C E");
W("remont, gwarancja tylko drugiej ekipy", "Pomieszczenie|Ekipa 1|Zakres 1|Koszt 1|Ekipa 2|Zakres 2|Koszt 2|Gwarancja 2", "tttnttnd", "pyta place H; daty H");
W("remont, dwie dopisane kwoty", "Pomieszczenie|Ekipa 1|Koszt 1|Ekipa 2|Koszt 2|Dopłata 2|Kaucja 2", "ttntnnn", "pyta place F G");
// ── recenzje PR 107 ──
const R = (...a) => add("recenzje PR 107", ...a);
const once = (v) => Array.from({ length: 20 }, (_, i) => (i ? null : v));
for (const v of [20, 31, 60]) R(`jeden wpis w drugim cyklu, ${v} dni`, "Osoba|od|do|Długość|Osoba2|od2|do2|Długość2", "tddntddn", "osoba A E, od B F, do C G, dlugosc D H; daty B C F G", { rows: 20, own: { 3: [31], 4: once("Ewa"), 5: once(new Date(2026, 5, 1)), 6: once(new Date(2026, 6, 1)), 7: once(v) } });
R("jeden wpis w drugim cyklu, bez osoby", "Nr|od|do|Długość|od2|do2|Długość2", "nddnddn", "od B E, do C F, dlugosc D G; daty B C E F", { rows: 20, own: { 3: [31], 4: once(new Date(2026, 5, 1)), 5: once(new Date(2026, 6, 1)), 6: once(20) } });
R("inne osoby w pełnych cyklach", "Osoba|od|do|Długość|Osoba2|od2|do2|Długość2", "tddntddn", "osoba A E, od B F, do C G, dlugosc D H; daty B C F G", { own: { 3: [31], 7: [20] } });
R("ta sama osoba: całość czy pierwsza rata", "Osoba|Kwota|Osoba 2|Kwota 2", "tntn", "pyta whole A B", { own: { 0: ["Ala"], 1: [100], 2: ["Ala"], 3: [40] } });
R("dwie faktury z ratami", "Klient|Data|Kwota|Data 2|Kwota 2", "tdndn", "pyta whole B C; daty B D", { rows: 2, own: { 2: [100], 4: [60] } });
R("metry kwadratowe za cyklami bez numerów", "Lokal|Osoba|od|do|Osoba|od|do|Powierzchnia m2", "xtddtddn", "osoba B E, od C F, do D G; daty C D F G");
R("numer za cyklami bez numerów", "Lokal|Osoba|od|do|Osoba|od|do|Piętro 2", "xtddtddn", "osoba B E, od C F, do D G; daty C D F G");
R("emisja CO2 za dwiema grupami", "Zakład|Data 1|Koszt 1|Data 2|Koszt 2|Emisja CO2", "tdndnn", "data B D, koszt C E; daty B D");
R("m1, m2, m3 to numery", "Lokal|Czynsz m1|Prąd m1|Czynsz m2|Prąd m2|Czynsz m3|Prąd m3", "xnnnnnn", "czynsz m B D F, prad m C E G");
module.exports = tables;
