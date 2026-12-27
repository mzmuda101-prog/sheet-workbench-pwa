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
// „Do 1” stoi tylko w pierwszej grupie, więc pytanie brzmi: czy „Do 1” i „Oddano” to jedno pole.
T("wypożyczone książki", "Książka|Kto 1|Od 1|Do 1|Kto 2|Od 2|Oddano", "ttddtdd", "pyta same D G; daty C D F G");
T("wizyty lekarskie", "Pacjent|Wizyta 1|Zalecenia 1|Wizyta 2|Zalecenia 2|Uwagi", "tdtdtt", "wizyta B D, zalecenia C E; daty B D");
T("mecze, drużyny obok siebie", "Drużyna 1|Drużyna 2|Wynik 1|Wynik 2", "ttnn", "bez grup");
T("mecze, drużyna z wynikiem", "Drużyna 1|Wynik 1|Drużyna 2|Wynik 2", "tntn", "druzyna A C, wynik B D");
T("oceny", "Uczeń|Ocena 1|Data 1|Ocena 2|Data 2|Średnia", "tndndn", "ocena B D, data C E; daty C E");
T("urodziny jako tekst", "Imię|Data urodzenia", "t ", "bez grup; daty B", { own: { 1: ["05.05.87", "12.11.90", "23.01.15", "07.08.61"] } });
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
T("uwagi między grupami o tych samych nazwach", "Osoba|od|do|Uwagi|Osoba|od|do", "tddttdd", "osoba A E, od B F, do C G; daty B C F G");
T("zastępca zamiast drugiej osoby", "Osoba|od|do|Zastępca|od2|do2", "tddtdd", "pyta same A D; daty B C E F");
T("delegacje z sumą diet", "Pracownik|Wyjazd|Powrót|Dieta|Wyjazd 2|Powrót 2|Dieta 2|Razem diety", "tddnddnn", "wyjazd B E, powrot C F, dieta D G; daty B C E F");
// Bez znajomości słów „Dieta … Razem” wygląda jak „Osoba … Zastępca”, więc lepiej zapytać niż zgadywać.
T("delegacje bez drugiej diety, potem Razem", "Pracownik|Wyjazd|Powrót|Dieta|Wyjazd 2|Powrót 2|Razem", "tddnddn", "pyta same D G; daty B C E F");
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
T("jednostki", "Materiał|Cena m2|Ilość m2|Cena m3|Ilość m3", "tnnnn", "pyta numbers B C D E");
T("waluty", "Faktura|Kwota EUR|Kwota PLN|Kurs", "xnnn", "bez grup");
T("dwa pola na dwa lata", "Miasto|Sprzedaż 2024|Zysk 2024|Sprzedaż 2025|Zysk 2025", "tnnnn", "pyta years B C D E");
T("jedno pole na dwa lata", "Miasto|Sprzedaż 2024|Sprzedaż 2025|Zmiana %", "tnnn", "bez grup");
T("same lata", "Miasto|2023|2024|2025", "tnnn", "bez grup");
T("suma i części", "Oddział|Suma|Sztuk|Suma 1|Sztuk 1|Suma 2|Sztuk 2", "tnnnnnn", "pyta whole B C");
// ── etykiety scalone nad nagłówkami ──
T("Razem nad pierwszym blokiem", "Dział|Plan|Wynik|Plan|Wynik|Plan|Wynik", "tnnnnnn", "pyta whole B C", { labels: "|Razem|Razem|Styczeń|Styczeń|Luty|Luty" });
T("miesiące nad blokami", "Dział|Plan|Wynik|Plan|Wynik|Plan|Wynik", "tnnnnnn", "plan B D F, wynik C E G", { labels: "|Styczeń|Styczeń|Luty|Luty|Marzec|Marzec" });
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
U("płatność za grupami", "Zlecenie|Kierowca 1|Wyjazd 1|Kierowca 2|Wyjazd 2|Kwota 1|Kwota 2", "xtdtdnn", "kierowca B D, wyjazd C E; daty C E");
U("kwota tylko w drugiej grupie", "Osoba|od|do|Osoba2|od2|do2|Kwota2", "tddtddn", "osoba A D, od B E, do C F, kwota - G; daty B C E F");
U("kwota w drugiej grupie, suma w pierwszej", "Osoba|od|do|Suma|Osoba2|od2|do2|Kwota2", "tddntddn", "pyta same D H; daty B C F G");
U("nagłówek „do” powtórzony bez numeru", "Osoba|od|do|Osoba2|od2|do", "tddtdd", "pyta same C F; daty B C E F");
U("numer tylko w jednym polu", "Umowa|Termin|Kwota|Termin 2|Kwota", "xdndn", "pyta layout B C D E; daty B D");
U("zamówienia i zwroty", "Klient|Data|Kwota|Data|Kwota|Data", "tdndnd", "pyta layout B C D E F; daty B D F");
U("telefony w grupach", "Firma|Kontakt 1|Telefon 1|Kontakt 2|Telefon 2|Telefon 3", "ttxtxx", "kontakt B D -, telefon C E F");
U("numer pokoju", "Gość|Pokój 101|Pokój 102|Pokój 103", "tnnn", "bez grup");
U("pokoje, dwa pola", "Miesiąc|Pokój 101 noce|Pokój 101 kwota|Pokój 102 noce|Pokój 102 kwota", "tnnnn", "pyta numbers B C D E");
U("opłaty za media", "Miesiąc|Prąd|Prąd zł|Gaz|Gaz zł|Woda|Woda zł", "tnnnnnn", "bez grup");
U("portugalski", "Funcionário|Início|Fim|Funcionário 2|Início 2|Fim 2|Observações", "tddtddt", "funcionario A D, inicio B E, fim C F; daty B C E F");
U("czeski z podkreśleniem", "Zakázka|Osoba_1|Od_1|Do_1|Osoba_2|Od_2|Do_2", "xtddtdd", "osoba B E, od C F, do D G; daty C D F G");
// Wygląda jak „Osoba, od, do, Zastępca, od2, do2”: nagłówki nie mówią, że „Klant” i „Notitie” to różne rzeczy.
U("holenderski, notatka między grupami", "Klant|Bedrag 1|Datum 1|Notitie|Bedrag 2|Datum 2", "tndtnd", "pyta same A D; daty C F");
U("angielski: etykieta Total na końcu", "Region|Units|Revenue|Units|Revenue|Units|Revenue", "tnnnnnn", "pyta whole F G", { labels: "|North|North|South|South|Total|Total" });
U("grecki", "Πελάτης|Έναρξη|Λήξη|Έναρξη 2|Λήξη 2", "tdddd", "εναρξη B D, ληξη C E; daty B C D E");
U("lata po obu stronach", "Dział|Plan 2025|Plan 2026|Wynik 2025|Wynik 2026", "tnnnn", "bez grup");
U("rok na początku", "Dział|2025 plan|2025 wynik|2026 plan|2026 wynik", "tnnnn", "pyta years B C D E");
U("osoba dopiero po datach", "Od|Do|Kto|Od 2|Do 2|Kto 2|Od 3|Do 3", "ddtddtdd", "od A D G, do B E H, kto C F -; daty A B D E G H");
U("kod pozycji z zerem", "Pozycja|Opis|Wartość", " tn", "bez grup; kropki A", { own: { 0: ["01.02.10", "01.02.11", "01.03.10", "02.01.10"] } });
module.exports = tables;
