// quick-wheel.js — szybkie koło poleceń (pie menu / marking menu). WSPÓLNY moduł rodziny
// Sheet Workbench + Documents Workbench: ten plik i styles/quick-wheel.css kopiuje się 1:1,
// bez zmian. Nie zna aplikacji — polecenia, język i zapis historii dostaje z zewnątrz.
//
// ── README ────────────────────────────────────────────────────────────────────────────────
// Użycie (klasyczny <script>, bez modułów; globalnie dostępne SwbQuickWheel):
//   const wheel = SwbQuickWheel.createQuickWheel({
//     anchors: [ SEARCH, SAVE ],                       // 2 stałe kotwice: [góra, dół] — zawsze te same, niezależnie od miejsca
//     items: (ctx) => ctx.target?.closest("th") ? [ A, B, C, D ] : [ E, F, G, H ],   // 4 polecenia ZALEŻNE OD MIEJSCA
//     pool: () => [ …wszystkie polecenia, które mogą trafić na „ostatnio użyte”… ],
//     onPick: (item, info) => run(item, info.context),
//     storageKey: "app-quick-wheel-v1",
//   });
//   wheel.noteUsed("filters");   // aplikacja zgłasza polecenie użyte POZA kołem (wstążka, skrót) → trafia do „ostatnich”
//
// Układ — JEDEN dla wszystkich aplikacji rodziny (8 wycinków, zgodnie z ruchem wskazówek od góry):
//        0 góra   = kotwica 1 (anchors[0])
//        1 NE     = items[0]            ← prawy górny skos
//        2 E      = items[1]            ← prawo
//        3 SE     = ostatnio użyte #1   (dolne skosy; z puli `pool`, nigdy nie dublują kotwic ani poleceń z items)
//        4 dół    = kotwica 2 (anchors[1])
//        5 SW     = ostatnio użyte #2
//        6 W      = items[2]            ← lewo
//        7 NW     = items[3]            ← lewy górny skos
//   Dlaczego tak: góra i dół to kierunki, które najłatwiej trafić na ślepo, więc stoją tam polecenia, których szuka się
//   zawsze (kotwice nie zmieniają się od miejsca). Cztery boczne miejsca są kontekstowe, a dolne skosy uczą się nawyków.
//   items może mieć mniej niż 4 pozycje albo `null` (pusty wycinek zostaje na swoim miejscu — pozycje się nie przesuwają).
//
// Kontekst otwarcia `ctx` (dostają go funkcje items / anchors / pool przy KAŻDYM otwarciu, a onPick w info.context):
//   { target: Element | null,   // element pod kursorem w chwili otwarcia (document.elementFromPoint) — aplikacja sama
//                               //   szuka najbliższego sensownego przodka (closest) i decyduje o zestawie poleceń
//     event: Event | null,      // zdarzenie, które otworzyło koło (mousedown / keydown / pointerup), gdy jest
//     x, y: number,             // punkt otwarcia (przed dosunięciem koła do krawędzi okna)
//     mode: "sticky" | "drag" | "key" }
//   Zestaw poleceń jest liczony raz, przy otwarciu: koło nie zmienia się pod kursorem.
//
// Polecenie (element items / anchors / pool):
//   { id, label: string | () => string, icon?: string (wnętrze <svg viewBox="0 0 24 24">),
//     desc?: string | () => string,   // JEDNO zdanie; po ~400 ms nad wycinkiem pokazuje się w środku koła
//     hint?: string,                  // skrót klawiszowy, pokazywany pod opisem (aplikacja sama składa napis, np. swbKeysText)
//     disabled?: () => boolean,       // wyszarzone: widać je, ale nie da się wybrać
//     auto?: boolean,                 // ustawia moduł dla poleceń z `discover`: szybki ruch ich nie uruchamia (patrz „wykryte automatycznie”)
//     danger?: boolean }              // niszczące (usuwa dane): nigdy nie uruchamia się trybem eksperckim; dowolne własne pola zostają (np. run)
//
// Wysuwanie i podpowiedź: CAŁY wycinek pod kursorem (jeszcze niekliknięty) jest wypełnionym kształtem w kolorze akcentu
//   i wysuwa się promieniście na zewnątrz poza obrys koła o `popPercent` (domyślnie 9 %) promienia, w granicach 10..24 px, razem z ikoną i podpisem; sąsiednie wycinki
//   stoją w miejscu, a między wycinkami jest widoczna przerwa. Przy zmianie wycinka dwie warstwy (poprzedni chowa się, nowy
//   wysuwa) animują się jednocześnie przez WAAPI, HL_MS = 150 ms, ease-out, tylko transform i opacity (bez układu w pętli ruchu).
//   Przy środku krótki łuk w kolorze akcentu obraca się za kursorem (przy klawiaturze stoi na środku wycinka), a środek pokazuje
//   nazwę polecenia; po 400 ms bez zmiany wycinka nazwa zamienia się na `desc` + `hint`. Wycinek wyłączony się nie wysuwa.
//   Margines przy krawędzi okna uwzględnia wysunięcie (zmienna `--qw-pop` na tarczy, liczona raz przy otwarciu). „Ogranicz ruch”: bez wysuwania i animacji,
//   tylko kolor. Edytor (zębatka) używa tych samych klas i wspólnego `makeWedges`.
//
// Jak się otwiera (wszystkie tryby kończą się tym samym wyborem po KĄCIE od środka koła, jak w Blenderze):
//   • środkowy przycisk myszy (opcja middleButton, domyślnie włączona):
//       szybki klik  → koło zostaje otwarte (tryb „sticky”), wybór kliknięciem; klik poza kołem zamyka,
//       wciśnij → przeciągnij → puść → polecenie od razu (marking menu); puszczenie w martwej strefie = nic.
//   • przytrzymany klawisz zastępczy (opcja holdKey, domyślnie "q"; null wyłącza) — dla touchpada Maca / iPada,
//     gdzie nie ma środkowego przycisku: przytrzymanie ≥ holdDelay otwiera koło pod kursorem, puszczenie klawisza
//     wybiera wycinek pod kursorem. KRÓTKIE STUKNIĘCIE klawisza jest odtwarzane jako zwykłe naciśnięcie
//     (syntetyczny keydown/keyup na pierwotnym celu), więc pisanie „q” nie ginie; w polach edycji klawisz
//     działa jak zawsze (moduł go nie rusza). Skutek uboczny: znak pojawia się przy puszczeniu klawisza.
//   • stuknięcie dwoma palcami (opcja twoFingerTap: true | () => boolean, domyślnie wyłączona — dla tabletów):
//       dwa dotknięcia typu touch w odstępie ≤ 140 ms, oba puszczone w ≤ 400 ms, bez ruchu > 14 px → koło w środku
//       między palcami (tryb sticky: wybór stuknięciem). Przewijanie i powiększanie dwoma palcami nie są blokowane.
//       To, czy urządzenie jest tabletem, rozstrzyga aplikacja w twoFingerTap (moduł nie patrzy na mysz ani klawiaturę).
//   • diagnostyka: localStorage.setItem("qw-debug", "1") (potem odśwież stronę) — konsola wypisuje „[quick-wheel] …”:
//       dane urządzenia i powód odrzucenia każdego gestu dwoma palcami (za wolno, przesunięcie, pointercancel, 3 palce…).
//   • wheel.open(x, y) / wheel.open({ x, y, mode, event }) — miejsce na dodatkowe wyzwalacze (gest touchpada, długie przytrzymanie na dotyku…);
//     mode: "sticky" (domyślnie; wybór kliknięciem/stuknięciem) albo "drag" (jak środkowy przycisk — patrz
//     wheel.release(x, y), które aplikacja woła przy puszczeniu gestu).
//   Esc, klik poza kołem, przewinięcie, zmiana rozmiaru okna = zamknięcie. Klawiatura: strzałki / Tab / Home / End
//   przesuwają wybór (pierwsze naciśnięcie przenosi fokus na wycinek), Enter / Spacja wybiera, Esc zamyka;
//   po zamknięciu fokus wraca tam, skąd go zabrano (jeśli w ogóle zabrano — przy myszy edytor komórki nie traci fokusu).
//
// Tryb ekspercki (opcja expert, domyślnie WYŁĄCZONY) — szybki ruch bez rysowania koła, żeby „środkowy + w górę = Szukaj” wszedł w pamięć ręki:
//   • Środkowy przycisk: wciśnij i OD RAZU (w ≤ expertDelay, domyślnie 220 ms) odjedź na ≥ expertDistance (36 px) w jedną stronę,
//     puść → uruchamia się polecenie z tego kierunku, a koła nie widać. Kierunek liczy się od punktu wciśnięcia, 8 wycinków jak w kole.
//   • Klawisz Q: przytrzymaj Q, szybko ruszyć myszą o ≥ 36 px przed upływem holdDelay (230 ms), puść Q → to samo.
//   • Zawahanie (brak takiego wypadu w 220 ms, albo pauza ≥ 220 ms po OSTATNIM ruchu, także po wypadzie) = koło pojawia się jak dotąd i dalej działa po staremu
//     (przeciągnij i puść wybiera, szybki klik zostawia koło). Powrót do środka (< połowy progu) też pokazuje koło; wypad i powrót
//     puszczone w środku = anulowanie, jak w zwykłym kole. Puszczenie bez przekroczenia progu (klik, ruch < 36 px) zostawia
//     koło otwarte jak przy kliknięciu, a wybór bez widocznego koła nigdy nie omija reguł poniżej (także strzałki/Enter przy ukrytym kole nie wybierają).
//   • Tylko polecenia z kotwic (góra, dół) i 4 polecenia zależne od miejsca. NIE „ostatnio użyte” (zmieniają się, ręka ich nie zapamięta),
//     NIE polecenia z `danger: true` ani `auto: true` (wykryte automatycznie) ani wyszarzone: ruch w ich stronę pokazuje koło (zostaje otwarte, wybór kliknięciem).
//   • Znak zwrotny: przy kursorze na ok. 600 ms pojawia się nazwa uruchomionego polecenia (div.qw-flash, role=status; tylko opacity/transform).
//   • Dotyk (dwa palce) bez zmian — trybu eksperckiego tam nie ma.
//   Dla aplikacji: wystarczy `expert: true | () => boolean` (np. odczyt ustawienia); progi `expertDelay`, `expertDistance` są opcjami.
//   onPick dostaje wtedy info.expert === true (via: "pointer" | "key"); zdarzenie "quickwheel:pick" ma detail.expert; zdarzeń
//   open/close NIE ma, bo koło nie było widać. Gest trwający, ale jeszcze niewidoczny, przerywa Esc, blur, zmiana rozmiaru okna i drugi klik (dowolnym przyciskiem).
//   Uwaga dla użytkownika (opisz w ustawieniu): przy Q szybki ruch myszy ≥ 36 px w czasie holdDelay jest gestem, a nie wpisaniem litery „q”.
//
// ── EDYTOR UKŁADU (etap 3): zębatka pod kołem otwiera okno, w którym użytkownik sam wybiera, co stoi w wycinkach ───────────
// Włącza się opcją `places` (zamiast `items` + `pool` + `anchors` jako obiektów). Moduł sam rysuje zębatkę, okno, podgląd
// TEGO SAMEGO koła i listę poleceń z wyszukiwarką; aplikacja podaje tylko dane:
//   const wheel = SwbQuickWheel.createQuickWheel({
//     anchors:  ["search", "save"],                         // id 2 kotwic [góra, dół] — domyślne, użytkownik może je zmienić
//     commands: (ctx) => [ { id, label, desc?, icon?, hint?, disabled?, danger?, run, places? }, … ],   // WSZYSTKIE polecenia aplikacji
//     places:   [ { id: "cell", label: () => "Komórka", items: ["copy", "show", "hide", "edit"] }, … ], // miejsca i ich domyślne 4 boki
//     placeOf:  (ctx) => "cell",                            // które miejsce ma to otwarcie (musi zwrócić id z `places`; inne → ostatnie)
//     layoutKey: "app-quick-wheel-layout-v1",               // klucz localStorage zapisu układu (domyślnie `${storageKey}-layout`)
//     t: (key) => string | undefined,                       // teksty edytora (patrz niżej); undefined → angielski zapasowy
//     customizeLabel: () => "Dostosuj koło",                // opis zębatki (czytniki ekranu, środek koła przy najechaniu)
//     onPick: (item, info) => item.run(info.context),
//   });
//     discover: (ctx) => [ { id, label, desc?, icon?, hint?, disabled?, run }, … ],   // OPCJA: polecenia wykryte automatycznie (patrz niżej)
//   • `commands(ctx)` wołane przy KAŻDYM otwarciu koła z prawdziwym ctx (jak `items`) oraz przez edytor z ctx podglądu
//     { preview: true, place: "<id>", target: null, x: 0, y: 0, mode: "preview" } — wtedy zwróć tylko etykiety/ikony/opisy (run nie jest
//     wołany); id poleceń muszą być takie same w obu przypadkach, a zestaw ten sam w każdym miejscu.
//   • `places` na poleceniu = lista id miejsc, w których polecenie ma sens (np. „Kopiuj” tylko w komórce i zakresie). Brak `places`
//     = polecenie działa wszędzie: tylko takie może stać w kotwicy i trafia do „ostatnio użytych” (pula). Edytor nie pozwala
//     postawić polecenia w miejscu spoza jego listy (nie ma go w liście, upuszczenie jest odrzucane).
//   • `ctx.place` jest ustawiany przy otwarciu (id miejsca), więc onPick / zdarzenia wiedzą, jaki zestaw wybrano.
//   • B (Documents) podaje swoje 11 miejsc w `places` i `placeOf`; kod edytora, zapis i testy logiki są wspólne.
// Polecenia wykryte automatycznie (`discover`): aplikacja ma polecenia w jednym miejscu (Sheet: przyciski wstążki, Documents: przyciski
//   z data-rb-act), więc zamiast wpisywać je ręcznie do `commands`, podaje `discover(ctx)`, który je czyta z tego miejsca (etykieta,
//   ikona, akcja). Nowy przycisk dodany kiedyś do wstążki sam pojawia się w edytorze — bez zmian w kole.
//   • `commands` zostaje tylko na NADPISANIA (opis, skrót, miejsca, `danger`, wiarygodna ikona) i na polecenia spoza wstążki; polecenie
//     z `commands` o tym samym id wygrywa z wykrytym (aplikacja sama pomija w `discover` to, co już ma w `commands`).
//   • Wykryte polecenia NIE wchodzą do puli „ostatnich” (dolne skosy odpalają się po puszczeniu gestu bez potwierdzenia, a wykryte mogą
//     nadpisywać dane): stoją w kole tylko, gdy użytkownik wstawi je zębatką. `discover` może dać `danger: true` (np. Wklej, Wypełnij):
//     w edytorze mają wtedy znacznik „Zmienia dane”, a szybki ruch ich nie uruchamia.
//   • Bezpieczny stan domyślny: wykryte polecenie dostaje `auto: true` (moduł ustawia to zawsze). Można je wybrać w edytorze i uruchomić
//     z koła, ale szybki ruch (tryb ekspercki) go NIE uruchamia — traktowane jak `danger` — dopóki aplikacja nie opisze go w `commands`
//     (bez `auto`/`danger`), czyli nie uzna za bezpieczne. W edytorze ma znacznik „Bez szybkiego ruchu”.
//   • Polecenie ukryte albo niedostępne w danym stanie aplikacji zwraca `disabled() === true`: jest wyszarzone, jak każde inne.
//   • `discover` może rzucić wyjątek albo zwrócić śmieci — moduł je pomija (koło działa dalej z samymi `commands`).
// Co może użytkownik: zmienić obie kotwice (wspólne dla wszystkich miejsc); dla każdego miejsca zmienić 4 boczne polecenia;
//   przestawiać polecenia między wycinkami przeciąganiem (zamiana miejscami) albo bez myszy: kliknąć/zaznaczyć wycinek
//   (strzałki) → Enter → wybrać polecenie z listy z wyszukiwarką (strzałki, Enter); przywrócić domyślne dla jednego miejsca
//   i dla całości (drugie kliknięcie „Przywróć wszystko” potwierdza). Dolne skosy („ostatnio użyte”) nie są do edycji.
// Reguły: to samo polecenie nie stoi dwa razy w jednym kole (kotwice i boki liczą się razem) — wybór polecenia, które już stoi
//   gdzie indziej w kole, ZAMIENIA je miejscami z tym, co było w wycinku; kotwica zmieniona na polecenie stojące z boku
//   w innym miejscu zamienia się tam ze starą kotwicą. Polecenia `danger` są oznaczone w liście („Usuwa dane”) i w podglądzie,
//   a szybki ruch (tryb ekspercki) nadal ich nie uruchamia.
// Zapis (localStorage[layoutKey]): { v: 1, anchors?: [id, id], places?: { [placeId]: [id × 4] } } — rzadki, tylko to, co różni się od
//   domyślnych; brak różnic = klucz usunięty. Zapis w obcej wersji schematu albo uszkodzony jest ignorowany (układ domyślny).
//   Polecenie, którego aplikacja już nie zna (po aktualizacji), stoi tam, gdzie nie wolno, albo dubluje inne, wraca do domyślnego
//   wycinka — bez błędu i bez ruszania reszty. Układ jest czytany przy każdym otwarciu koła, więc zmiana działa od razu, także
//   w szybkim ruchu, a przetrwa przeładowanie. Zdarzenia: "quickwheel:layout" {place} po każdej zmianie, "quickwheel:editor" {open}.
// Zębatka: małe kółko pod tarczą (cel dotyku 44 px na dotyku, 36 px na myszy), dostępne myszą, dotykiem i klawiaturą (strzałki /
//   Tab / End dochodzą do niej jako do ostatniego punktu pierścienia, Enter otwiera). Puszczenie gestu (środkowy przycisk, Q) na
//   zębatce zostawia koło otwarte zamiast wybrać dolną kotwicę. Telefon: koła nie ma (decyzja aplikacji w canOpen), więc zębatki
//   też; tryb ekspercki: szybki ruch nie rysuje koła, więc i zębatki — edytor jest tylko tam, gdzie koło jest widoczne.
//   Aplikacja z własnym edytorem zamiast wbudowanego podaje `onCustomize` (zębatka woła je zamiast otwierać okno).
// Teksty edytora (`t(key)`; klucze z angielskimi zapasowymi w kodzie): title, close, place, preview, slot0…slot7, anchorNote, recentNote,
//   dragHint, pickerFor{slot}, search, none, recentLocked, anchorOnly, danger, changes, auto, saveFailed, current, elsewhere{slot}, blocked, recentTag, empty,
//   resetPlace, resetAll, resetAllSure, done, placed{cmd,slot}, refused{cmd}, resetDone, unchanged. Podstawienia w klamrach {…}.
// Wygląd: kolory i szkło z zmiennych aplikacji (--surface, --accent, --glass, --glass-border, --shadow-xl, --field, --danger…) z wartościami
//   zapasowymi; ruch tylko transform/opacity (wejście okna, duch przeciąganego wycinka — translate3d); „ogranicz ruch” = bez przejść;
//   cele dotyku ≥ 44 px na urządzeniach dotykowych (≥ 36 px na myszy); wycinki mają touch-action: none (palec przeciąga, nie przewija).
// Zmienne CSS: --qw-z (koło, 9996), --qw-z-editor (okno edytora, 9997).
// API: wheel.openEditor(placeId?) / wheel.closeEditor() / wheel.isEditorOpen() (dla testów i własnych wyzwalaczy; UI ma jedno miejsce — zębatkę).
//
// Opcje createQuickWheel(o):
//   anchors      [góra, dół] albo (ctx) => [góra, dół]
//   items        tablica ALBO (ctx) => tablica, do 4 poleceń kontekstowych (NE, E, W, NW); wołana przy każdym otwarciu
//   pool         (tablica lub (ctx) => tablica) kandydaci na „ostatnio użyte”; wszystko, co jest już na kole, jest z niej wykluczane.
//                Gdy historii brakuje, dolne skosy podpowiada początek puli (data-recent="suggested"). Do historii
//                trafiają TYLKO polecenia z puli (kontekstowe nie wypychają z niej ostatnich).
//   storageKey   klucz localStorage historii (domyślnie "quick-wheel-recent-v1"); storage: własny obiekt getItem/setItem
//   getRecent    () => [id…]  — własne źródło historii zamiast storageKey (najnowsze pierwsze)
//   onPick       (item, { via: "pointer"|"key"|"keyboard"|"api", index, recent, context }) => void
//   onOpen / onClose  ({ mode, x, y, context }) / ({ picked })
//   onCustomize  jeśli podane — pod kołem pojawia się mała zębatka wołająca tę funkcję (zamiast wbudowanego edytora, patrz wyżej)
//   label        nazwa menu dla czytników ekranu ("Szybkie polecenia"; tekst albo funkcja); customizeLabel — opis zębatki
//   middleButton true | false; holdKey "q" | null; holdDelay 230 (ms); size 300 (px, zmniejsza się do okna)
//   popPercent   o ile wycinek pod kursorem wysuwa się poza obrys koła, w % PROMIENIA (domyślnie 9; 0 = bez wysuwania); wynik w px
//                = promień × % z granicami 10..24 px (SwbQuickWheel.popFor(promień, %)), liczony raz przy otwarciu i wystawiany jako
//                zmienna CSS --qw-pop na tarczy (ikona i podpis przesuwają się o tyle samo, co kształt wycinka)
//   canOpen      (event) => boolean — aplikacja może zablokować otwarcie (środkowy przycisk i klawisz), np. nad kartami
//   isEditable   (element) => boolean — DODATKOWA reguła „to pole edycji” dla klawisza zastępczego (obok wbudowanej:
//                input/textarea/select/contenteditable/role=textbox); klawisz nie otwiera też przy otwartym dialogu
//   expert       true | () => boolean — tryb ekspercki (patrz wyżej), domyślnie false; expertDelay 220 (ms), expertDistance 36 (px)
//   host         gdzie wstawić element koła (domyślnie document.body)
// Zwraca: { open, release, close, isOpen, noteUsed, openEditor, closeEditor, isEditorOpen, destroy } oraz czyste funkcje (testowane w Node)
//   SwbQuickWheel.pickSector / resolveLayout / recordUse / SLOTS / makeCatalog / defaultLayout / normalizeLayout / serializeLayout /
//   assignSlot / resetPlace.
// Zdarzenia (CustomEvent, bąbelkują z elementu .qw do document): "quickwheel:open" {mode,x,y,context}, "quickwheel:pick"
//   {item,index,via,context}, "quickwheel:close" {picked}. Klasa body.qw-open jest ustawiona, dopóki koło jest widoczne.
// Ruch: tylko transform/opacity (translate/scale); obsługa ruchu myszy w rAF; „ogranicz ruch” = samo pojawienie (CSS + JS).
// Testy: scripts/quick-wheel-test.js (logika układu i edytora), scripts/quick-wheel-playwright.js (mysz, klawisz, konteksty, wysuwanie,
//   podpowiedź), scripts/quick-wheel-editor-playwright.js (edytor: zębatka, kotwice, boki, przeciąganie, klawiatura, przywracanie, zapis).
(function (root) {
  "use strict";

  // ── czysta logika (testowana w Node, bez DOM) ─────────────────────────────────────────────
  /** Wycinek pod wektorem (dx, dy) od środka. 0 = góra, zgodnie z ruchem wskazówek; -1 = martwa strefa. */
  function pickSector(dx, dy, count, deadRadius) {
    const r = Math.hypot(dx, dy);
    if (!(count > 0) || !(r > (deadRadius || 0))) return -1;
    const step = 360 / count;
    let a = (Math.atan2(dx, -dy) * 180) / Math.PI;
    if (a < 0) a += 360;
    return Math.floor((a + step / 2) / step) % count;
  }

  /** Nowa historia: id na początek, bez duplikatów, ucięta do max. */
  function recordUse(ids, id, max) {
    const list = Array.isArray(ids) ? ids.filter((x) => typeof x === "string" && x !== id) : [];
    list.unshift(id);
    return list.slice(0, max || 12);
  }

  /** Miejsca na kole (indeksy wycinków, 0 = góra, zgodnie z ruchem wskazówek). Wspólne dla całej rodziny aplikacji. */
  const SLOTS = { count: 8, anchors: [0, 4], context: [1, 2, 6, 7], recent: [3, 5] };

  /**
   * Układ koła (zawsze 8 miejsc): kotwice na górze i na dole, do 4 poleceń kontekstowych z boków, 2 „ostatnio użyte”
   * w dolnych skosach. Ostatnie nie dublują kotwic ani poleceń kontekstowych (kolejne z historii), a gdy historii
   * brakuje, uzupełnia je pula w jej kolejności (`suggested`). Brakujące miejsca to `null`.
   * Zwraca tablicę 8 elementów { item, recent, suggested, anchor } | null.
   */
  function resolveLayout(cfg) {
    const out = new Array(SLOTS.count).fill(null);
    const taken = new Set();
    const put = (pos, item, extra) => {
      if (!item || taken.has(item.id)) return;
      taken.add(item.id);
      out[pos] = Object.assign({ item, recent: false, suggested: false, anchor: false }, extra);
    };
    (cfg.anchors || []).slice(0, 2).forEach((it, k) => put(SLOTS.anchors[k], it, { anchor: true }));
    (cfg.context || []).slice(0, SLOTS.context.length).forEach((it, k) => put(SLOTS.context[k], it));
    const pool = (cfg.pool || []).filter(Boolean);
    const byId = new Map(pool.map((x) => [x.id, x]));
    const chosen = [];
    for (const id of cfg.recentIds || []) {
      if (chosen.length >= SLOTS.recent.length) break;
      const it = byId.get(id);
      if (it && !taken.has(id)) { taken.add(id); chosen.push({ item: it, recent: true, suggested: false, anchor: false }); }
    }
    for (const it of pool) {
      if (chosen.length >= SLOTS.recent.length) break;
      if (!taken.has(it.id)) { taken.add(it.id); chosen.push({ item: it, recent: true, suggested: true, anchor: false }); }
    }
    chosen.forEach((c, k) => { out[SLOTS.recent[k]] = c; });
    return out;
  }

  // ── układ edytowalny (opcja `places`): katalog poleceń, model zapisu, przypisanie z zamianą, przywracanie ──
  // Model: { anchors: [id, id], places: { [placeId]: [id, id, id, id] } } — kotwice wspólne dla wszystkich miejsc, 4 boczne wycinki
  // osobno dla każdego miejsca. Niezmiennik: w jednym kole (2 kotwice + 4 boki miejsca) żadne polecenie nie stoi dwa razy,
  // a każde stoi tam, gdzie wolno (kotwica = polecenie bez `places`, bok = polecenie bez `places` albo z danym miejscem na liście).
  const LAYOUT_VERSION = 1;

  /** Katalog z listy poleceń: known / global / fits(placeId, id). Powtórzone id liczy się raz (pierwsze). */
  function makeCatalog(cmds) {
    const by = new Map();
    for (const c of cmds || []) if (c && typeof c.id === "string" && !by.has(c.id)) by.set(c.id, c);
    const isGlobal = (id) => by.has(id) && !Array.isArray(by.get(id).places);
    return {
      ids: [...by.keys()],
      get: (id) => by.get(id) || null,
      known: (id) => by.has(id),
      global: isGlobal,
      fits: (pid, id) => by.has(id) && (isGlobal(id) || by.get(id).places.includes(pid)),
    };
  }

  /** Domyślny model z konfiguracji { anchors: [id, id], places: [{ id, items: [id × 4] }] }. */
  function defaultLayout(cfg) {
    const places = {};
    for (const p of cfg.places) places[p.id] = (p.items || []).slice(0, 4);
    return { anchors: (cfg.anchors || []).slice(0, 2), places };
  }

  /**
   * Zapis (cokolwiek, także śmieci albo zapis ze starszej wersji aplikacji) → poprawny model. Polecenie, którego aplikacja
   * już nie zna, stoi nie tam, gdzie wolno albo dubluje inne, wraca do domyślnego dla tego wycinka (potem do dowolnego
   * wolnego z domyślnych miejsca, a na końcu do dowolnego pasującego); bez błędu.
   */
  function normalizeLayout(stored, cfg, cat) {
    const st = stored && typeof stored === "object" ? stored : {};
    const def = defaultLayout(cfg);
    const firstOk = (cands, ok) => { for (const c of cands) if (typeof c === "string" && ok(c)) return c; return null; };
    const used = new Set();
    const anchors = def.anchors.map((d, k) => {
      const s = Array.isArray(st.anchors) ? st.anchors[k] : undefined;
      const id = firstOk([s, d, ...cat.ids], (c) => cat.global(c) && !used.has(c));
      if (id) used.add(id);
      return id;
    });
    const places = {};
    for (const p of cfg.places) {
      const stored4 = st.places && Array.isArray(st.places[p.id]) ? st.places[p.id] : [];
      const taken = new Set(anchors);
      places[p.id] = def.places[p.id].map((d, j) => {
        const ok = (c) => cat.fits(p.id, c) && !taken.has(c);
        const id = firstOk([stored4[j], d, ...def.places[p.id], ...cat.ids], ok);
        if (id) taken.add(id);
        return id;
      });
    }
    return { anchors, places };
  }

  /** Model → zapis rzadki (tylko to, co różni się od domyślnych) albo null, gdy nic się nie różni. */
  function serializeLayout(model, cfg) {
    const def = defaultLayout(cfg);
    const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);
    const out = { v: LAYOUT_VERSION };
    let any = false;
    if (!same(model.anchors, def.anchors)) { out.anchors = model.anchors.slice(); any = true; }
    const places = {};
    for (const p of cfg.places) if (!same(model.places[p.id] || [], def.places[p.id])) { places[p.id] = model.places[p.id].slice(); any = true; }
    if (Object.keys(places).length) out.places = places;
    return any ? out : null;
  }

  const cloneLayout = (m) => ({ anchors: m.anchors.slice(), places: Object.fromEntries(Object.entries(m.places).map(([k, v]) => [k, v.slice()])) });

  /**
   * Postaw polecenie `id` w miejscu `tgt` = { anchor: 0|1 } albo { place, slot: 0..3 } z ZAMIANĄ: to, co tam stało, idzie tam, skąd
   * przyszło `id` (inny wycinek tego koła), więc nic się nie dubluje ani nie znika. Kotwica zmieniona na polecenie, które w
   * innym miejscu stoi z boku, zamienia się tam ze starą kotwicą. Zwraca nowy model albo null, gdy nie wolno (nieznane polecenie,
   * nie działa w tym miejscu, kotwica musi działać wszędzie, a wypierane polecenie nie mogłoby zostać kotwicą).
   */
  function assignSlot(model, tgt, id, cat) {
    if (typeof id !== "string" || !cat.known(id)) return null;
    const n = cloneLayout(model);
    if (tgt.anchor != null) {
      const k = tgt.anchor, old = n.anchors[k];
      if (!cat.global(id)) return null;
      if (old === id) return n;
      const k2 = n.anchors.indexOf(id);
      if (k2 >= 0) { n.anchors[k2] = old; n.anchors[k] = id; return n; }
      n.anchors[k] = id;
      for (const pid of Object.keys(n.places)) { const j = n.places[pid].indexOf(id); if (j >= 0) n.places[pid][j] = old; }
      return n;
    }
    const slots = n.places[tgt.place];
    if (!slots || !(tgt.slot >= 0 && tgt.slot < slots.length) || !cat.fits(tgt.place, id)) return null;
    const j = tgt.slot, old = slots[j];
    if (old === id) return n;
    const k = n.anchors.indexOf(id);
    if (k >= 0) {
      if (old == null || !cat.global(old)) return null;
      n.anchors[k] = old; slots[j] = id;
      for (const pid of Object.keys(n.places)) { if (pid === tgt.place) continue; const q = n.places[pid].indexOf(old); if (q >= 0) n.places[pid][q] = id; }
      return n;
    }
    const j2 = slots.indexOf(id);
    if (j2 >= 0) slots[j2] = old;
    slots[j] = id;
    return n;
  }

  /** Domyślne boki jednego miejsca (kotwice zostają; domyślne polecenie, które teraz stoi w kotwicy, pomijamy). */
  function resetPlace(model, placeId, cfg, cat) {
    const n = cloneLayout(model);
    const slots = n.places[placeId], p = cfg.places.find((x) => x.id === placeId);
    if (!slots || !p) return n;
    (p.items || []).slice(0, 4).forEach((d, j) => {
      if (n.anchors.includes(d) || !cat.fits(placeId, d)) return;
      const j2 = slots.indexOf(d);
      if (j2 >= 0) slots[j2] = slots[j];
      slots[j] = d;
    });
    return n;
  }

  // Wysunięcie wycinka w px: procent promienia (domyślnie 9), z granicami POP_MIN..POP_MAX, żeby bardzo małe i bardzo duże koło
  // (opcja size, tablet, powiększenie strony) nie dawało wysunięcia niewidocznego ani kosmicznego. Liczone raz przy otwarciu.
  const POP_PCT = 9, POP_MIN = 10, POP_MAX = 24;
  function popFor(radius, pct) {
    const p = Number.isFinite(pct) && pct >= 0 ? pct : POP_PCT;
    return p === 0 ? 0 : Math.round(Math.min(POP_MAX, Math.max(POP_MIN, (radius * p) / 100)));
  }

  const api = { popFor, pickSector, recordUse, resolveLayout, SLOTS, makeCatalog, defaultLayout, normalizeLayout, serializeLayout, assignSlot, resetPlace, LAYOUT_VERSION };
  root.SwbQuickWheel = api;
  if (typeof document === "undefined") return;

  // ── koło ──────────────────────────────────────────────────────────────────────────────────
  const SVG_NS = "http://www.w3.org/2000/svg";
  const DEAD = 0.34;     // martwa strefa w środku (ułamek promienia)
  const ITEM_R = 0.68;   // promień, na którym stoją ikony (ułamek promienia)
  const MOVE_PX = 6;     // poniżej tego ruchu przy środkowym przycisku to „klik”, nie przeciągnięcie
  const HL_MS = 150;     // czas wysuwania / chowania wycinka
  const TIP_MS = 400;    // po tylu ms na jednym wycinku środek pokazuje opis i skrót
  const FLASH_MS = 600;  // tyle świeci znak z nazwą polecenia po szybkim ruchu (potem zanika)
  const reduceMq = typeof matchMedia === "function" ? matchMedia("(prefers-reduced-motion: reduce)") : { matches: false };
  const coarseMq = typeof matchMedia === "function" ? matchMedia("(pointer: coarse)") : { matches: false };

  const txt = (v) => (typeof v === "function" ? String(v() ?? "") : String(v ?? ""));
  const isOff = (it) => { try { return !!(it.disabled && it.disabled()); } catch { return false; } };
  const isEditable = (el) => {
    if (!(el instanceof Element)) return false;
    return !!el.closest('input:not([type="button"]):not([type="checkbox"]):not([type="radio"]):not([type="submit"]), textarea, select, [contenteditable=""], [contenteditable="true"], [role="textbox"], [role="combobox"], [role="searchbox"]');
  };

  /** Wycinek pierścienia (viewBox -100…100) o szerokości `step` stopni, wycentrowany na górze. */
  function sectorPath(step, rIn, rOut) {
    const h = (Math.min(step, 359) / 2 - 0.6) * Math.PI / 180; // 0,6° przerwy między wycinkami
    const p = (r, a) => `${(r * Math.sin(a)).toFixed(2)} ${(-r * Math.cos(a)).toFixed(2)}`;
    return `M ${p(rOut, -h)} A ${rOut} ${rOut} 0 0 1 ${p(rOut, h)} L ${p(rIn, h)} A ${rIn} ${rIn} 0 0 0 ${p(rIn, -h)} Z`;
  }

  const HL_EASE = "cubic-bezier(0.23, 1, 0.32, 1)";
  const HL_HTML = '<div class="qw-hlwrap" aria-hidden="true"><svg viewBox="-100 -100 200 200"><path class="qw-hl"/></svg></div>';
  const ARC_HTML = '<svg class="qw-arc" viewBox="-100 -100 200 200" aria-hidden="true"><path d="M -11.3 -30.3 A 32.3 32.3 0 0 1 11.3 -30.3"/></svg>';

  /**
   * Wskaźnik wycinka: dwie warstwy (kształt wycinka w kolorze akcentu). Nowy wycinek wysuwa się promieniście na zewnątrz o `pop` px,
   * a poprzedni jednocześnie się chowa (przez chwilę widać oba w ruchu). Ruch: WAAPI na transform/opacity (kompozytor, bez układu
   * w pętli ruchu). `still` („ogranicz ruch”): bez wysuwania i bez animacji, tylko zmiana koloru wycinka.
   */
  function makeWedges(wraps) {
    let cur = 0, idx = -1;
    const svgOf = (w) => w.firstElementChild;
    const clear = (svg) => { try { svg.getAnimations().forEach((a) => a.cancel()); } catch { /* brak WAAPI */ } };
    // Bez getComputedStyle w pętli ruchu (wymusza przeliczenie stylów): pamiętamy, jak wycinek był pokazany (`shown`), a chowanie
    // startuje z tego stanu; przerwane w pół drogi pokazywanie kończy się skokiem do pełnego wskaźnika i płynnym zgaszeniem.
    const shown = new Map();
    function hide(w, still) {
      const svg = svgOf(w), from = shown.get(w);
      shown.delete(w);
      clear(svg);
      svg.style.opacity = "0"; svg.style.transform = "none";
      if (from && !still && typeof svg.animate === "function") svg.animate([{ transform: from, opacity: 1 }, { transform: "none", opacity: 0 }], { duration: HL_MS, easing: HL_EASE });
    }
    function reveal(w, pop, still) {
      const svg = svgOf(w), end = still ? "none" : `translateY(${-pop}px)`;
      clear(svg);
      svg.style.opacity = "1"; svg.style.transform = end;
      shown.set(w, end);
      if (!still && typeof svg.animate === "function") svg.animate([{ transform: "none", opacity: 0 }, { transform: end, opacity: 1 }], { duration: HL_MS, easing: HL_EASE });
    }
    return {
      /** Pokaż wycinek `i` (kąt i·step stopni od góry) albo ukryj (i < 0). */
      to(i, step, pop, still) {
        if (i === idx) return;
        if (idx >= 0) hide(wraps[cur], still);
        if (i >= 0) { cur = 1 - cur; wraps[cur].style.transform = `rotate(${i * step}deg)`; reveal(wraps[cur], pop, still); }
        idx = i;
      },
      /** Natychmiast bez wskaźnika (nowe otwarcie koła). */
      reset() { idx = -1; shown.clear(); for (const w of wraps) { const svg = svgOf(w); clear(svg); svg.style.opacity = "0"; svg.style.transform = "none"; } },
    };
  }

  /** Linie między wycinkami (SVG viewBox -100…100). */
  function drawSeps(svg, n) {
    svg.innerHTML = "";
    const step = 360 / Math.max(n, 1);
    for (let k = 0; k < n && n > 1; k++) {
      const a = ((k + 0.5) * step * Math.PI) / 180;
      const ln = document.createElementNS(SVG_NS, "line");
      ln.setAttribute("x1", (DEAD * 100 * Math.sin(a)).toFixed(2)); ln.setAttribute("y1", (-DEAD * 100 * Math.cos(a)).toFixed(2));
      ln.setAttribute("x2", (97 * Math.sin(a)).toFixed(2)); ln.setAttribute("y2", (-97 * Math.cos(a)).toFixed(2));
      svg.appendChild(ln);
    }
  }

  function createQuickWheel(opts) {
    const o = Object.assign({
      anchors: [], items: [], pool: null, isEditable: null, twoFingerTap: false, storageKey: "quick-wheel-recent-v1", storage: null,
      getRecent: null, onPick: null, onOpen: null, onClose: null, onCustomize: null,
      label: "Quick commands", customizeLabel: "Customize", middleButton: true, holdKey: "q", holdDelay: 230,
      size: 300, popPercent: POP_PCT, canOpen: null, host: null, maxHistory: 12,
      expert: false, expertDelay: 220, expertDistance: 36,
      places: null, commands: null, discover: null, placeOf: null, layoutKey: "", t: null,
    }, opts || {});
    if (!o.layoutKey) o.layoutKey = `${o.storageKey}-layout`;
    // układ edytowalny przez użytkownika (zębatka → edytor): polecenia, miejsca i kotwice jako id; patrz README
    const placesMode = Array.isArray(o.places) && o.places.length > 0 && typeof o.commands === "function";
    // Wszystkie polecenia aplikacji: ręczne `commands` (nadpisania i polecenia spoza wstążki) + wykryte `discover` (auto: bez szybkiego ruchu).
    // Id z `commands` wygrywa; błąd w `discover` nie psuje koła.
    function cmdsOf(ctx) {
      const base = list(o.commands, ctx).filter(Boolean);
      if (typeof o.discover !== "function") return base;
      let found = [];
      try { found = o.discover(ctx); } catch { found = []; }
      const seen = new Set(base.map((c) => c.id));
      if (Array.isArray(found)) for (const c of found) if (c && c.id && !seen.has(c.id)) { seen.add(c.id); base.push({ ...c, auto: true }); }
      return base;
    }
    // Pula „ostatnich”: tylko polecenia działające wszędzie i NIE wykryte automatycznie (te mogą nadpisywać dane, a dolne skosy
    // uruchamiają się po puszczeniu gestu bez potwierdzenia); wykryte stoją w kole tylko, gdy użytkownik sam je wstawi zębatką.
    const inPool = (c) => !Array.isArray(c.places) && !c.auto;
    const noFlick = (it) => !!(it.danger || it.auto); // szybki ruch nie uruchamia: niszczące albo wykryte automatycznie
    const idOf = (x) => (typeof x === "string" ? x : x && x.id);
    const cfg = placesMode ? { anchors: (Array.isArray(o.anchors) ? o.anchors : []).map(idOf), places: o.places.map((p) => ({ id: p.id, items: (p.items || []).map(idOf) })) } : null;
    const previewCtx = (place) => ({ target: null, event: null, x: 0, y: 0, mode: "preview", preview: true, place });
    const placeIdOf = (ctx) => { const id = typeof o.placeOf === "function" ? o.placeOf(ctx) : ""; return cfg.places.some((p) => p.id === id) ? id : cfg.places[cfg.places.length - 1].id; };
    const expertOn = () => (typeof o.expert === "function" ? !!o.expert() : !!o.expert);
    const holdKey = o.holdKey ? String(o.holdKey).toLowerCase() : "";
    const list = (v, ctx) => (typeof v === "function" ? v(ctx) : v) || []; // anchors / items / pool: tablica albo funkcja(ctx) wołana przy każdym otwarciu
    const editable = (t) => isEditable(t) || (typeof o.isEditable === "function" && !!o.isEditable(t));
    const dialogOpen = () => Array.from(document.querySelectorAll('dialog[open], [aria-modal="true"]')).some((d) => d.getClientRects().length > 0);

    // pamięć „ostatnich”
    const store = () => { try { return o.storage || root.localStorage; } catch { return null; } };
    function readHistory() {
      if (typeof o.getRecent === "function") { try { return o.getRecent() || []; } catch { return []; } }
      try { const v = JSON.parse(store()?.getItem(o.storageKey) || "[]"); return Array.isArray(v) ? v.filter((x) => typeof x === "string") : []; } catch { return []; }
    }
    function noteUsed(id) {
      if (typeof o.getRecent === "function" || typeof id !== "string") return;
      try { store()?.setItem(o.storageKey, JSON.stringify(recordUse(readHistory(), id, o.maxHistory))); } catch { /* pełny zapis / tryb prywatny */ }
    }

    function readLayout() {
      try { const v = JSON.parse(store()?.getItem(o.layoutKey) || "null"); return v && v.v === LAYOUT_VERSION ? v : null; } catch { return null; }
    }
    /**
     * Zapis układu; zwraca false, gdy się nie udał (pełny localStorage, tryb prywatny, brak magazynu).
     * Polecenie chwilowo nieznane katalogowi (np. po cofnięciu aplikacji do starszej wersji) zostaje w zapisie na swoim wycinku,
     * dopóki użytkownik tego wycinka nie ruszył (`prev` = model sprzed zmiany; `drop` = miejsce / "all" przywracane do domyślnych,
     * gdzie nieznane znikają razem z resztą); wyświetlanie i tak pomija je przez normalizeLayout.
     */
    function writeLayout(model, cat, prev, drop) {
      try {
        const m = cloneLayout(model), raw = readLayout();
        if (raw && cat && prev && drop !== "all") {
          const keep = (r, cur, was) => (typeof r === "string" && !cat.known(r) && cur === was ? r : cur);
          m.anchors = m.anchors.map((id, k) => keep(Array.isArray(raw.anchors) ? raw.anchors[k] : undefined, id, prev.anchors[k]));
          for (const p of cfg.places) {
            if (p.id === drop) continue;
            const r4 = raw.places && Array.isArray(raw.places[p.id]) ? raw.places[p.id] : [];
            m.places[p.id] = (m.places[p.id] || []).map((id, j) => keep(r4[j], id, (prev.places[p.id] || [])[j]));
          }
        }
        const v = serializeLayout(m, cfg), st = store();
        if (!st) return false;
        if (v) st.setItem(o.layoutKey, JSON.stringify(v)); else st.removeItem(o.layoutKey);
        return true;
      } catch { return false; }
    }

    // stan
    const s = {
      open: false, mode: "", cx: 0, cy: 0, R: 150, x0: 0, y0: 0, px: 0, py: 0, travel: 0, leftDead: false,
      layout: [], ctx: null, poolIds: new Set(), active: -1, kbd: false, tipTimer: 0, scrollRaf: 0, scrollTo: 0, ty: null, raf: 0, arcRot: 0, hlOn: false, hideTimer: 0,
      prevFocus: null, movedFocus: false, downs: new Set(),
      keyState: "", keyTimer: 0, keyEvt: null, keyTarget: null,
      stealth: false, crossed: false, revealTimer: 0, ax: 0, ay: 0, keyOrigin: null,
    };
    let last = { x: innerWidth / 2, y: innerHeight / 2 };
    let replaying = false;
    let el = null; // { root, disc, hlWrap, hl, items[], center, foot }

    // ── DOM ──
    function ensureDom() {
      if (el) return el;
      const host = o.host || document.body;
      const rootEl = document.createElement("div");
      rootEl.className = "qw";
      rootEl.hidden = true;
      rootEl.dataset.state = "closed";
      rootEl.innerHTML = '<div class="qw-disc" role="menu" tabindex="-1"><div class="qw-glass"></div><svg class="qw-seps" viewBox="-100 -100 200 200" aria-hidden="true"></svg>' +
        '' + HL_HTML + HL_HTML + '<div class="qw-center" aria-hidden="true"><span class="qw-center-txt"></span><span class="qw-tip"><span class="qw-tip-desc"></span><kbd class="qw-tip-kbd"></kbd></span></div>' + ARC_HTML + '</div>';
      host.appendChild(rootEl);
      const disc = /** @type {HTMLElement} */ (rootEl.querySelector(".qw-disc"));
      el = { root: rootEl, disc, wedges: makeWedges(Array.from(rootEl.querySelectorAll(".qw-hlwrap"))), arc: rootEl.querySelector(".qw-arc"), hl: Array.from(rootEl.querySelectorAll(".qw-hl")), seps: rootEl.querySelector(".qw-seps"), center: rootEl.querySelector(".qw-center-txt"), centerBox: rootEl.querySelector(".qw-center"), tipDesc: rootEl.querySelector(".qw-tip-desc"), tipKbd: rootEl.querySelector(".qw-tip-kbd"), items: [], foot: null };
      return el;
    }

    const GEAR = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>';
    // zębatka: własna funkcja aplikacji (onCustomize) albo wbudowany edytor układu (opcja places)
    const customize = typeof o.onCustomize === "function" ? () => o.onCustomize() : placesMode ? (place, back) => openEditor(place, back) : null;

    /** Przycisk jednego wycinka (wspólny dla koła i podglądu w edytorze): ikona, podpis, kierunek wysuwania, opis dla czytników. */
    function makeItem(slot, i, step, small) {
      const it = slot.item;
      const a = (i * step * Math.PI) / 180;
      const b = document.createElement("button");
      b.type = "button";
      b.className = "qw-item";
      b.tabIndex = -1;
      b.dataset.i = String(i);
      b.dataset.id = it.id;
      if (slot.recent) b.dataset.recent = slot.suggested ? "suggested" : "used";
      if (it.danger) b.dataset.danger = "";
      b.style.setProperty("--i", String(i));
      b.style.setProperty("--ox", Math.sin(a).toFixed(3)); // kierunek „na zewnątrz” dla wysuwania wycinka
      b.style.setProperty("--oy", (-Math.cos(a)).toFixed(3));
      b.style.left = `${(50 + ITEM_R * 50 * Math.sin(a)).toFixed(2)}%`;
      b.style.top = `${(50 - ITEM_R * 50 * Math.cos(a)).toFixed(2)}%`;
      const ico = document.createElement("span");
      ico.className = "qw-ico";
      ico.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${it.icon || '<circle cx="12" cy="12" r="3"/>'}</svg>`;
      const lbl = document.createElement("span");
      lbl.className = "qw-lbl";
      lbl.textContent = txt(it.label);
      const inner = document.createElement("span"); // to się wysuwa; sam przycisk zostaje na miejscu (cel dotyku, wejście z opóźnieniem)
      inner.className = "qw-in";
      inner.append(ico, lbl);
      b.append(inner);
      b.setAttribute("aria-label", it.hint && !small ? `${txt(it.label)} (${it.hint})` : txt(it.label));
      const desc = txt(it.desc);
      if (desc && !small) b.setAttribute("aria-description", desc);
      if (!small && isOff(it)) b.setAttribute("aria-disabled", "true");
      return b;
    }

    function buildItems(ctx) {
      const d = ensureDom();
      d.disc.setAttribute("aria-label", txt(o.label));
      let anchors, context, pool;
      if (placesMode) {
        // układ użytkownika (albo domyślny) liczony przy każdym otwarciu: zmiana w edytorze działa od razu, także w szybkim ruchu
        const cmds = cmdsOf(ctx);
        const byId = new Map(cmds.map((c) => [c.id, c]));
        const model = normalizeLayout(readLayout(), cfg, makeCatalog(cmds));
        ctx.place = placeIdOf(ctx);
        anchors = model.anchors.map((id) => byId.get(id) || null);
        context = (model.places[ctx.place] || []).map((id) => byId.get(id) || null);
        pool = cmds.filter(inPool);
      } else { anchors = list(o.anchors, ctx); context = list(o.items, ctx); pool = list(o.pool, ctx).filter(Boolean); }
      s.layout = resolveLayout({ anchors, context, pool: pool.length ? pool : [...anchors, ...context].filter(Boolean), recentIds: readHistory() });
      s.poolIds = new Set(pool.map((x) => x.id));
      const n = s.layout.length;
      const step = 360 / Math.max(n, 1);
      d.items.forEach((b) => b?.remove());
      d.items = [];
      d.hl.forEach((h) => h.setAttribute("d", sectorPath(step, DEAD * 100, 98)));
      d.wedges.reset();
      drawSeps(d.seps, n);
      s.layout.forEach((slot, i) => {
        if (!slot) { d.items.push(null); return; } // puste miejsce: pozycje pozostałych wycinków się nie przesuwają
        const b = makeItem(slot, i, step);
        b.setAttribute("role", "menuitem");
        // klawiatura (Enter/Spacja na fokusie) → click z detail 0; kliknięcia myszą obsługuje pointerup po kącie
        b.addEventListener("click", (e) => { if (e.detail === 0 && s.open) pick(i, "keyboard"); });
        d.disc.appendChild(b);
        d.items.push(b);
      });
      if (d.foot) d.foot.remove();
      d.foot = null;
      if (typeof customize === "function") {
        const g = document.createElement("button");
        g.type = "button";
        g.className = "qw-foot";
        g.setAttribute("aria-label", txt(o.customizeLabel));
        g.tabIndex = -1;
        g.setAttribute("role", "menuitem");
        g.innerHTML = GEAR;
        g.addEventListener("click", () => { const place = s.ctx && s.ctx.place, back = s.prevFocus; close(); customize(place, back); });
        // na zębatce środek koła podpowiada, co ona robi (po najechaniu i po fokusie z klawiatury)
        const say = (on) => { if (!s.open) return; if (on) { setActive(-1); d.center.textContent = txt(o.customizeLabel); d.center.classList.remove("qw-off"); } else if (s.active < 0) d.center.textContent = ""; };
        g.addEventListener("pointerenter", () => say(true));
        g.addEventListener("pointerleave", () => say(false));
        g.addEventListener("focus", () => say(true));
        g.addEventListener("blur", () => say(false));
        d.disc.appendChild(g);
        d.foot = g;
      }
      d.center.textContent = "";
      hideTip();
      s.active = -1;
      s.hlOn = false;
      d.root.classList.remove("qw-hl-on");
    }

    // ── podświetlenie, wysuwanie i podpowiedź ──
    // Środek koła: nazwa wycinka od razu, a po TIP_MS bez zmiany wycinka — jedno zdanie opisu i skrót.
    function hideTip() {
      clearTimeout(s.tipTimer);
      cancelAnimationFrame(s.scrollRaf); s.scrollRaf = 0;
      el?.centerBox.removeAttribute("data-tip");
    }
    // Długi opis przewija się w środku (kółko, touchpad, palec); przy krawędzi, za którą jest więcej tekstu, zanika (maska w CSS).
    // tylko opis, który się przewija; krótki działa dokładnie jak dawniej
    const tipOn = () => !!el?.centerBox.hasAttribute("data-tip") && tipMax() > 1;
    function tipMax() { return el ? Math.max(0, el.tipDesc.scrollHeight - el.tipDesc.clientHeight) : 0; }
    function tipFade() {
      const d = el.tipDesc, max = tipMax();
      const f = (d.scrollTop > 1 ? "t" : "") + (d.scrollTop < max - 1 ? "b" : "");
      if (f) d.setAttribute("data-fade", f); else d.removeAttribute("data-fade");
    }
    /** Środek koła (martwa strefa): tu przewija się opis, a podpowiedź nie znika, choć kursor zjechał z wycinka. */
    const inCenter = (x, y) => Math.hypot(x - s.cx, y - s.cy) <= DEAD * s.R;
    /** Przewija opis o dy px; płynnie (rAF, wygładzanie) albo od razu (dotyk 1:1, „ogranicz ruch”). */
    function tipScroll(dy, instant) {
      const max = tipMax();
      if (!max) return false;
      s.scrollTo = Math.min(max, Math.max(0, (s.scrollRaf ? s.scrollTo : el.tipDesc.scrollTop) + dy));
      if (instant || reduceMq.matches) { cancelAnimationFrame(s.scrollRaf); s.scrollRaf = 0; el.tipDesc.scrollTop = s.scrollTo; tipFade(); return true; }
      if (!s.scrollRaf) {
        const step = () => {
          const d = el?.tipDesc;
          if (!d || !s.open) { s.scrollRaf = 0; return; }
          const diff = s.scrollTo - d.scrollTop;
          if (Math.abs(diff) < 1) { d.scrollTop = s.scrollTo; s.scrollRaf = 0; tipFade(); return; }
          d.scrollTop += Math.sign(diff) * Math.max(1, Math.abs(diff) * 0.25); // scrollTop bywa zaokrąglany, więc krok min. 1 px
          tipFade();
          s.scrollRaf = requestAnimationFrame(step);
        };
        s.scrollRaf = requestAnimationFrame(step);
      }
      return true;
    }
    function onWheel(e) {
      if (!s.open) return;
      e.preventDefault(); // strona pod kołem nigdy się nie przewija
      if (!tipOn() || !inCenter(e.clientX, e.clientY)) return;
      const px = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? el.tipDesc.clientHeight : 1;
      tipScroll(e.deltaY * px, false);
    }
    function armTip(it) {
      hideTip();
      const desc = txt(it.desc);
      if (!desc) return;
      const slot = s.active;
      s.tipTimer = setTimeout(() => {
        if (!s.open || s.active !== slot) return;
        el.tipDesc.textContent = desc;
        el.tipKbd.textContent = it.hint || "";
        el.tipKbd.hidden = !it.hint;
        el.centerBox.setAttribute("data-tip", "");
        el.tipDesc.scrollTop = 0; // nowy opis zawsze od góry
        tipFade();
      }, TIP_MS);
    }
    // wysunięcie wycinka pod kursorem: s.pop liczone raz przy otwarciu z rzeczywistego promienia (przy „ogranicz ruch” 0: tylko kolor)
    const popPx = () => (reduceMq.matches ? 0 : s.pop || 0);
    function setActive(idx) {
      if (idx === s.active) return;
      const d = el;
      if (s.active >= 0) d.items[s.active]?.removeAttribute("data-active");
      s.active = idx;
      const it = idx >= 0 ? s.layout[idx]?.item : null;
      const off = !!it && isOff(it);
      if (it) {
        if (!off) d.items[idx].setAttribute("data-active", "");
        d.center.textContent = txt(it.label);
        d.center.classList.toggle("qw-off", off);
      } else d.center.textContent = "";
      if (it && !off) armTip(it); else hideTip();
      const show = !!it && !off;
      el.wedges.to(show ? idx : -1, 360 / s.layout.length, popPx(), reduceMq.matches);
      if (show !== s.hlOn) { s.hlOn = show; d.root.classList.toggle("qw-hl-on", show); }
      updateArc();
    }

    // łuk przy środku wskazuje kierunek: obraca się za kursorem (sam transform, bez układu), a przy klawiaturze stoi na środku wycinka
    function updateArc() {
      const d = el;
      if (!d?.arc) return;
      if (!s.hlOn || s.active < 0) return; // widoczność łuku robi klasa qw-hl-on
      let a = s.kbd ? s.active * (360 / s.layout.length) : (Math.atan2(s.px - s.cx, -(s.py - s.cy)) * 180) / Math.PI;
      a = ((a % 360) + 360) % 360;
      const dlt = ((((a - s.arcRot) % 360) + 540) % 360) - 180; // najkrótszą drogą, bez obrotu wokół osi
      s.arcRot += dlt;
      d.arc.style.transform = `rotate(${s.arcRot.toFixed(1)}deg)`;
    }

    /** Czy punkt leży na zębatce (puszczenie tam nie może wybrać dolnej kotwicy, choć kąt wskazuje dół). */
    function onFoot(x, y) {
      if (!el?.foot) return false;
      const r = el.foot.getBoundingClientRect();
      return x >= r.left - 6 && x <= r.right + 6 && y >= r.top - 6 && y <= r.bottom + 6;
    }
    function sectorAt(x, y) {
      if (onFoot(x, y)) return -1;
      const dx = x - s.cx, dy = y - s.cy;
      if (s.mode === "sticky" && Math.hypot(dx, dy) > s.R) return -1; // w trybie sticky klik działa tylko nad kołem
      const i = pickSector(dx, dy, s.layout.length, DEAD * s.R);
      return s.layout[i] ? i : -1; // puste miejsce = jak martwa strefa
    }

    // droga i „wyjście z martwej strefy” liczymy przy KAŻDYM ruchu (rAF zlewa szybkie ruchy w jeden, a szybki wypad i powrót to też gest)
    function noteMove() {
      if (Math.hypot(s.px - s.cx, s.py - s.cy) > DEAD * s.R) s.leftDead = true;
      s.travel = Math.max(s.travel, Math.hypot(s.px - s.x0, s.py - s.y0));
    }

    function tick() {
      s.raf = 0;
      if (!s.open || s.stealth) return;
      if (!s.kbd && tipOn() && inCenter(s.px, s.py)) { updateArc(); return; } // w środku zostaje opis ostatniego wycinka (do przewijania)
      setActive(sectorAt(s.px, s.py));
      updateArc();
    }

    // ── otwieranie / zamykanie ──
    function open(p, y2, opts2) {
      p = typeof p === "number" ? Object.assign({}, opts2, { x: p, y: y2 }) : p || {}; // open(x, y[, {mode}]) albo open({x, y, mode})
      if (s.open || ed) return false; // przy otwartym edytorze koła nie ma
      const mode = p.mode || "sticky";
      const stealth = !!p.stealth && (mode === "drag" || mode === "key"); // tryb ekspercki: koło policzone, ale jeszcze nie narysowane
      const x = Number.isFinite(p.x) ? p.x : last.x, y = Number.isFinite(p.y) ? p.y : last.y;
      // kontekst otwarcia: co jest pod kursorem (aplikacja sama wybiera zestaw poleceń), liczony raz, zanim koło zasłoni stronę
      let target = null;
      try { target = document.elementFromPoint(x, y); } catch { /* poza oknem */ }
      if (target && target.closest(".qw")) target = null;
      s.ctx = { target, event: p.event || null, x, y, mode };
      buildItems(s.ctx);
      const d = el;
      clearTimeout(s.hideTimer);
      const foot = d.foot ? (coarseMq.matches ? 56 : 48) : 0;
      const pad = 8 + popFor(o.size / 2, o.popPercent); // zębatka pod kołem; na dotyku większa (cel ≥ 44 px); margines także na wysunięty wycinek
      const size = Math.max(180, Math.min(o.size, innerWidth - 2 * pad, innerHeight - 2 * pad - foot));
      s.R = size / 2;
      s.pop = popFor(s.R, o.popPercent);
      s.cx = Math.min(Math.max(x, s.R + pad), Math.max(s.R + pad, innerWidth - s.R - pad));
      s.cy = Math.min(Math.max(y, s.R + pad), Math.max(s.R + pad, innerHeight - s.R - pad - foot));
      Object.assign(d.disc.style, { width: `${size}px`, height: `${size}px`, left: `${s.cx - s.R}px`, top: `${s.cy - s.R}px`, transformOrigin: `${x - (s.cx - s.R)}px ${y - (s.cy - s.R)}px` });
      d.disc.style.setProperty("--qw-size", `${size}px`);
      d.disc.style.setProperty("--qw-pop", `${popPx()}px`);
      s.downs.clear();
      Object.assign(s, { open: true, mode, x0: x, y0: y, px: x, py: y, travel: 0, leftDead: false, kbd: false, movedFocus: false, prevFocus: document.activeElement,
        stealth, crossed: !!p.crossed });
      if (stealth) { armReveal(); return true; }
      showWheel();
      return true;
    }

    /** Pokazanie koła (zwykłe otwarcie albo wyjście z trybu eksperckiego). */
    function showWheel() {
      const d = el;
      s.stealth = false;
      clearTimeout(s.revealTimer);
      d.root.hidden = false;
      d.root.dataset.state = "enter";
      document.body.classList.add("qw-open");
      void d.root.offsetWidth; // jedno wymuszenie układu przy otwarciu (nie w pętli ruchu): stan początkowy animacji
      d.root.dataset.state = "open";
      s.arcRot = 0;
      tick();
      emit("quickwheel:open", { mode: s.mode, x: s.cx, y: s.cy, context: s.ctx });
      if (o.onOpen) o.onOpen({ mode: s.mode, x: s.cx, y: s.cy, context: s.ctx });
    }

    // ── tryb ekspercki (opcja expert): gest trwa, ale koła nie widać, dopóki użytkownik się nie zawaha ──
    const armReveal = () => {
      clearTimeout(s.revealTimer);
      s.ax = s.px; s.ay = s.py; // gdzie ostatnio odnowiono zegar: drobne drżenie ręki go nie odnawia
      s.revealTimer = setTimeout(() => { if (s.open && s.stealth) showWheel(); }, o.expertDelay);
    };
    /** Koniec gestu bez rysowania koła (nic nie było widać, więc nie ma zdarzeń otwarcia/zamknięcia). */
    function quietEnd() {
      clearTimeout(s.revealTimer);
      Object.assign(s, { open: false, stealth: false, mode: "", crossed: false });
      cancelAnimationFrame(s.raf); s.raf = 0;
    }
    function stealthMove(e) {
      const r = Math.hypot(e.clientX - s.x0, e.clientY - s.y0);
      if (!s.crossed) {
        if (r >= o.expertDistance) { s.crossed = true; armReveal(); } // szybki wypad (czas pilnuje zegar z open): zawahanie liczy się od teraz
      } else if (r < o.expertDistance / 2) showWheel(); // powrót do środka = zwykłe koło
      else if (Math.hypot(e.clientX - s.ax, e.clientY - s.ay) >= 3) armReveal(); // dalszy ruch odnawia zegar: zawahanie liczy się od ostatniego ruchu
    }
    /** Puszczenie w trybie eksperckim: szybki ruch uruchamia polecenie z kierunku; reszta kończy się zwykłym kołem lub niczym. */
    function releaseStealth(x, y, via) {
      s.px = x; s.py = y;
      const dx = x - s.x0, dy = y - s.y0, r = Math.hypot(dx, dy);
      // zwykłe kliknięcie albo ruch poniżej progu: koło zostaje otwarte (jak przy kliknięciu). Żadnego wyboru bez widocznego koła
      // (wybór po kącie od przesuniętego środka koła, np. przy krawędzi okna, ominąłby ograniczenia poniżej).
      if (!s.crossed) { showWheel(); s.mode = "sticky"; return true; }
      if (r < o.expertDistance) { quietEnd(); return true; }  // wypad i powrót: jak anulowanie w zwykłym kole
      const i = pickSector(dx, dy, s.layout.length, 0);
      const slot = s.layout[i];
      // ostatnio użyte zmieniają się (ręka ich nie zapamięta), niszczące i wyszarzone wymagają widocznego koła
      if (!slot || slot.recent || noFlick(slot.item) || isOff(slot.item)) { showWheel(); s.mode = "sticky"; setActive(sectorAt(x, y)); return true; }
      if (s.poolIds.has(slot.item.id)) noteUsed(slot.item.id);
      const info = { via: via || (s.mode === "key" ? "key" : "pointer"), index: i, recent: false, context: s.ctx, expert: true };
      const ctx = s.ctx;
      quietEnd();
      flash(txt(slot.item.label), x, y);
      emit("quickwheel:pick", { item: slot.item, index: i, via: info.via, context: ctx, expert: true });
      if (o.onPick) o.onPick(slot.item, info);
      return true;
    }

    // znak przy kursorze po poleceniu z trybu eksperckiego (nazwa, ok. 600 ms; tylko opacity/transform)
    let flashEl = null, flashTimer = 0;
    function flash(text, x, y) {
      if (!flashEl) {
        flashEl = document.createElement("div");
        flashEl.className = "qw-flash";
        flashEl.setAttribute("role", "status");
        (o.host || document.body).appendChild(flashEl);
      }
      flashEl.textContent = text;
      const w = Math.min(240, innerWidth - 16);
      flashEl.style.maxWidth = `${w}px`;
      flashEl.style.left = `${Math.max(8, Math.min(x + 14, innerWidth - w - 8))}px`;
      flashEl.style.top = `${Math.max(8, Math.min(y + 18, innerHeight - 44))}px`;
      flashEl.removeAttribute("data-show");
      void flashEl.offsetWidth; // ponowne uruchomienie przejścia, gdy poprzedni znak jeszcze świeci
      flashEl.setAttribute("data-show", "");
      clearTimeout(flashTimer);
      flashTimer = setTimeout(() => flashEl?.removeAttribute("data-show"), FLASH_MS);
    }

    function close(meta) {
      if (!s.open) return;
      if (s.stealth) { quietEnd(); return; }
      const picked = meta && Number.isInteger(meta.pulse) ? meta.pulse : -1;
      s.open = false;
      s.mode = "";
      cancelAnimationFrame(s.raf); s.raf = 0;
      hideTip();
      const d = el;
      if (s.movedFocus && s.prevFocus && s.prevFocus.isConnected) { try { /** @type {HTMLElement} */ (s.prevFocus).focus({ preventScroll: true }); } catch { /* element zniknął */ } }
      s.prevFocus = null; s.movedFocus = false;
      d.items[s.active]?.removeAttribute("data-active");
      if (picked >= 0) d.items[picked]?.classList.add("qw-picked");
      d.root.dataset.state = "closing";
      d.root.dataset.picked = picked >= 0 ? "1" : "";
      document.body.classList.remove("qw-open");
      clearTimeout(s.hideTimer);
      const finish = () => { if (!s.open) { d.root.hidden = true; d.root.dataset.state = "closed"; d.items.forEach((b) => b?.classList.remove("qw-picked")); } };
      if (reduceMq.matches) finish(); else s.hideTimer = setTimeout(finish, picked >= 0 ? 200 : 140);
      emit("quickwheel:close", { picked: picked >= 0 });
      if (o.onClose) o.onClose({ picked: picked >= 0 });
    }

    function pick(i, via) {
      if (s.stealth) return; // wybór tylko przy widocznym kole (tryb ekspercki ma własną ścieżkę z ograniczeniami)
      const slot = s.layout[i];
      if (!slot || isOff(slot.item)) { close(); return; }
      if (s.poolIds.has(slot.item.id)) noteUsed(slot.item.id); // polecenia kontekstowe spoza puli nie wypychają „ostatnich”
      const info = { via, index: i, recent: slot.recent, context: s.ctx };
      close({ pulse: i });
      emit("quickwheel:pick", { item: slot.item, index: i, via, context: s.ctx });
      if (o.onPick) o.onPick(slot.item, info);
    }

    function emit(name, detail) { (el?.root || document).dispatchEvent(new CustomEvent(name, { bubbles: true, detail })); }

    /** Puszczenie gestu (środkowy przycisk / klawisz / gest aplikacji) w punkcie (x, y). */
    function release(x, y, via) {
      if (!s.open || (s.mode !== "drag" && s.mode !== "key")) return;
      s.px = x; s.py = y; noteMove();
      if (s.stealth && releaseStealth(x, y, via)) return;
      tick();
      if (onFoot(x, y)) { s.mode = "sticky"; return; } // puszczenie na zębatce: koło zostaje, zębatkę można kliknąć
      const r = Math.hypot(x - s.cx, y - s.cy);
      const key = s.mode === "key";
      if (!key && s.travel < MOVE_PX) { s.mode = "sticky"; return; }                  // zwykły klik: koło zostaje
      if (r <= DEAD * s.R) { if (!key && !s.leftDead) s.mode = "sticky"; else close(); return; }
      const i = pickSector(x - s.cx, y - s.cy, s.layout.length, DEAD * s.R);
      if (i < 0) close(); else pick(i, via || (key ? "key" : "pointer"));
    }

    // ── stuknięcie dwoma palcami (opcja twoFingerTap; domyślnie wyłączona) ──
    // Dwa dotknięcia typu touch w odstępie ≤ 140 ms, oba puszczone w ≤ 400 ms od pierwszego, palce nie ruszyły się > 14 px.
    // (Progi „ludzkie”: na prawdziwym iPadzie palce rzadko lądują w 60 ms; wcześniejsze 60/250/10 były za wąskie.)
    // Niczego nie blokujemy (żadnego preventDefault): przewijanie i powiększanie dwoma palcami działa jak zawsze —
    // gdy palce się ruszą, przytrzymają dłużej albo przeglądarka przejmie gest (pointercancel), nic się nie dzieje.
    // Diagnostyka: localStorage.setItem("qw-debug", "1") → konsola wypisuje „[quick-wheel] …” z powodem odrzucenia gestu.
    const TAP2 = { gap: 140, hold: 400, slop: 14, stale: 1500 };
    const touchDown = new Map(); // pointerId → czas zdarzenia (zgubione pointerup nie może zablokować gestu na zawsze)
    let tt = null;
    const tapEnabled = () => (typeof o.twoFingerTap === "function" ? !!o.twoFingerTap() : !!o.twoFingerTap);
    const dbgOn = () => { try { return root.localStorage.getItem("qw-debug") === "1"; } catch { return false; } };
    let dbgIntro = false;
    function dbg(...a) {
      if (!dbgOn()) return;
      if (!dbgIntro) {
        dbgIntro = true;
        const mm = (q) => { try { return matchMedia(q).matches; } catch { return "?"; } };
        console.info("[quick-wheel] diagnostyka włączona (wyłączysz: localStorage.removeItem('qw-debug')). Urządzenie:", {
          ekran: `${screen.width}x${screen.height}`, okno: `${innerWidth}x${innerHeight}`, dpr: devicePixelRatio,
          pointerCoarse: mm("(pointer: coarse)"), pointerFine: mm("(pointer: fine)"), anyPointerFine: mm("(any-pointer: fine)"), anyHover: mm("(any-hover: hover)"),
          maxTouchPoints: navigator.maxTouchPoints, dwaPalce: tapEnabled(), ua: navigator.userAgent,
        });
      }
      console.info("[quick-wheel]", ...a);
    }
    const reject = (g, why) => { if (g && !g.bad) { g.bad = why; dbg("gest odrzucony:", why); } };
    function tapDown(e) {
      if (e.pointerType !== "touch") { if (dbgOn()) dbg(`dotyk pominięty: pointerType=${e.pointerType}`); return; }
      for (const [id, t] of touchDown) if (e.timeStamp - t > TAP2.stale) { touchDown.delete(id); dbg(`zgubione pointerup (id ${id}) — czyszczę`); }
      touchDown.set(e.pointerId, e.timeStamp);
      if (touchDown.size === 1) {
        const on = tapEnabled();
        tt = on ? { t0: e.timeStamp, pts: new Map(), bad: "" } : null;
        dbg(on ? `palec 1 w dół (${Math.round(e.clientX)},${Math.round(e.clientY)})` : "dwa palce wyłączone przez aplikację (twoFingerTap = false, np. telefon)");
      }
      if (!tt) return;
      const dt = Math.round(e.timeStamp - tt.t0);
      if (touchDown.size > 2) reject(tt, "trzeci palec");
      else if (dt > TAP2.gap) reject(tt, `drugi palec po ${dt} ms (limit ${TAP2.gap})`);
      else if (touchDown.size === 2) dbg(`palec 2 w dół po ${dt} ms`);
      tt.pts.set(e.pointerId, { x0: e.clientX, y0: e.clientY });
    }
    function tapMove(e) {
      const p = tt && e.pointerType === "touch" && tt.pts.get(e.pointerId);
      if (!p) return;
      const d = Math.round(Math.hypot(e.clientX - p.x0, e.clientY - p.y0));
      if (d > TAP2.slop) reject(tt, `palec przesunął się o ${d} px (limit ${TAP2.slop})`);
    }
    function tapUp(e, cancelled) {
      if (e.pointerType !== "touch") return;
      touchDown.delete(e.pointerId);
      if (!tt) return;
      if (cancelled) reject(tt, "przeglądarka przejęła gest (pointercancel — przewijanie/powiększanie)");
      if (touchDown.size) return;
      const g = tt; tt = null;
      const dur = Math.round(e.timeStamp - g.t0);
      if (!g.bad && g.pts.size !== 2) reject(g, `tylko ${g.pts.size} palec (drugi nie dotarł jako pointerdown)`);
      if (!g.bad && dur > TAP2.hold) reject(g, `palce puszczone po ${dur} ms (limit ${TAP2.hold})`);
      if (!g.bad && s.open) reject(g, "koło już jest otwarte");
      if (!g.bad && o.canOpen && !o.canOpen(e)) reject(g, "aplikacja zablokowała otwarcie (canOpen) w tym miejscu");
      if (g.bad) return;
      const [a, b] = [...g.pts.values()];
      const x = (a.x0 + b.x0) / 2, y = (a.y0 + b.y0) / 2;
      dbg(`OK, dwa palce po ${dur} ms — otwieram koło w (${Math.round(x)},${Math.round(y)})`);
      // po zakończeniu bieżącego zdarzenia, żeby to samo pointerup nie trafiło już w otwarte koło
      setTimeout(() => open({ x, y, mode: "sticky", event: e }), 0);
    }

    // ── wskaźnik ──
    const swallowOnce = (type) => { const h = (e) => { e.stopPropagation(); e.preventDefault(); }; window.addEventListener(type, h, { capture: true, once: true }); setTimeout(() => window.removeEventListener(type, h, true), 400); };

    function onMove(e) {
      last = { x: e.clientX, y: e.clientY };
      tapMove(e);
      if (!s.open) { keyFlick(e); return; }
      s.px = e.clientX; s.py = e.clientY;
      if (e.pointerType === "touch" && s.mode === "sticky" && tipOn() && inCenter(s.px, s.py)) {
        if (s.ty != null) tipScroll(s.ty - e.clientY, true); // palec w środku przewija opis 1:1
        s.ty = e.clientY;
      } else s.ty = null;
      noteMove();
      if (s.stealth) { stealthMove(e); if (s.stealth) return; }
      s.kbd = false; // ruch myszy znów przejmuje wybór po strzałkach
      if (!s.raf) s.raf = requestAnimationFrame(tick);
    }
    function onMouseDown(e) {
      if (s.open) {
        e.preventDefault(); // nic pod kołem nie dostaje fokusu ani zaznaczenia
        if (e.button === 1 || s.stealth) close(); // drugi klik w trakcie niewidocznego gestu go przerywa
        return;
      }
      if (!o.middleButton || e.button !== 1 || (o.canOpen && !o.canOpen(e))) return;
      e.preventDefault(); // bez autoprzewijania przeglądarki i wklejania (Linux)
      open({ x: e.clientX, y: e.clientY, mode: "drag", event: e, stealth: expertOn() });
    }
    function onPointerDown(e) {
      tapDown(e);
      if (!s.open) return;
      s.downs.add(e.pointerId);
      if (s.mode === "sticky" && Math.hypot(e.clientX - s.cx, e.clientY - s.cy) > s.R + (el.foot ? 48 : 0) && !el.foot?.contains(/** @type {Node} */ (e.target))) {
        e.preventDefault(); e.stopPropagation();
        swallowOnce("click");
        close();
      }
    }
    function onPointerUp(e) {
      tapUp(e, false);
      if (!s.open) return;
      if (s.mode === "drag") { if (e.button === 1) release(e.clientX, e.clientY, "pointer"); return; }
      if (s.mode !== "sticky" || el.foot?.contains(/** @type {Node} */ (e.target))) return;
      if (!s.downs.delete(e.pointerId)) return; // wybiera dopiero dotknięcie, które zaczęło się przy otwartym kole
      if (e.button > 0) { close(); return; }
      s.px = e.clientX; s.py = e.clientY;
      const i = sectorAt(e.clientX, e.clientY);
      if (i >= 0) pick(i, "pointer");
    }
    function onAux(e) { if (e.button === 1 && (s.open || (o.middleButton && !(o.canOpen && !o.canOpen(e))))) e.preventDefault(); }

    // ── klawiatura ──
    // pierścień klawiatury: 8 wycinków, a gdy jest zębatka — jeszcze ona jako ostatnia (indeks n)
    function step(dir) {
      const n = s.layout.length, m = n + (el.foot ? 1 : 0);
      if (!m) return;
      let i = s.active >= 0 ? s.active : el.foot && el.foot === document.activeElement ? n : -1;
      for (let k = 0; k < m; k++) {
        i = i < 0 ? (dir > 0 ? 0 : m - 1) : (i + dir + m) % m;
        if (i === n || (s.layout[i] && !isOff(s.layout[i].item))) break;
      }
      focusItem(i);
    }
    function focusItem(i) {
      s.kbd = true;
      s.movedFocus = true;
      if (i === s.layout.length && el.foot) { setActive(-1); el.foot.focus({ preventScroll: true }); return; }
      setActive(i);
      el.items[i]?.focus({ preventScroll: true });
    }
    function onOpenKey(e) {
      const k = e.key;
      const stop = () => { e.preventDefault(); e.stopImmediatePropagation(); };
      if (s.stealth) { // koła nie widać: wybierać nie wolno, przerywa tylko Esc; litery nadal nie lecą pod spód (autopowtarzanie Q)
        if (k === "Escape") { stop(); close(); } else if (k.length === 1 && !e.ctrlKey && !e.metaKey) stop();
        return;
      }
      if (k === "Escape") { stop(); close(); }
      else if (k === "ArrowRight" || k === "ArrowDown" || (k === "Tab" && !e.shiftKey)) { stop(); step(1); }
      else if (k === "ArrowLeft" || k === "ArrowUp" || (k === "Tab" && e.shiftKey)) { stop(); step(-1); }
      else if (k === "Home") { stop(); s.active = -1; if (el.foot) el.foot.blur(); step(1); }
      else if (k === "End") { stop(); s.active = -1; if (el.foot) el.foot.blur(); step(-1); }
      else if (k === "Enter" || k === " ") {
        if (s.active >= 0) { stop(); pick(s.active, s.kbd ? "keyboard" : "pointer"); }
      } else if (k.length === 1 && !e.ctrlKey && !e.metaKey) stop(); // litery nie lecą „pod spód” (np. do edytora komórki)
    }

    function dispatchKey(type) {
      const t = s.keyTarget && s.keyTarget.isConnected ? s.keyTarget : document.activeElement || document.body;
      replaying = true;
      try { t.dispatchEvent(new KeyboardEvent(type, { key: s.keyEvt.key, code: s.keyEvt.code, bubbles: true, cancelable: true, composed: true })); } finally { replaying = false; }
    }
    function endKey(replay, withUp) {
      clearTimeout(s.keyTimer);
      const was = s.keyState;
      s.keyState = "";
      if (was === "pending" && replay) { dispatchKey("keydown"); if (withUp) dispatchKey("keyup"); }
    }
    // Q + szybki ruch myszą, zanim minie holdDelay: koło otwiera się niewidocznie, a puszczenie Q wybiera polecenie z kierunku
    function keyFlick(e) {
      if (s.keyState !== "pending" || !s.keyOrigin || !expertOn()) return;
      if (Math.hypot(e.clientX - s.keyOrigin.x, e.clientY - s.keyOrigin.y) < o.expertDistance) return;
      clearTimeout(s.keyTimer);
      s.keyState = "held";
      if (!open({ x: s.keyOrigin.x, y: s.keyOrigin.y, mode: "key", stealth: true, crossed: true })) s.keyState = "";
    }
    function onKeyDown(e) {
      if (replaying) return;
      if (s.open) { onOpenKey(e); return; }
      if (!holdKey) return;
      const isHold = e.key.toLowerCase() === holdKey;
      if (s.keyState) {
        if (isHold) { e.preventDefault(); e.stopImmediatePropagation(); return; }  // autopowtarzanie przytrzymanego klawisza
        if (s.keyState === "pending") endKey(true, false);                          // inny klawisz w locie: najpierw oddaj „q”
        return;
      }
      if (!isHold || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey || e.isComposing) return;
      if (editable(e.target) || dialogOpen() || (o.canOpen && !o.canOpen(e))) return;
      e.preventDefault(); e.stopImmediatePropagation();
      s.keyState = "pending";
      s.keyTarget = e.target;
      s.keyEvt = { key: e.key, code: e.code };
      s.keyOrigin = { x: last.x, y: last.y };
      s.keyTimer = setTimeout(() => {
        if (s.keyState !== "pending") return;
        s.keyState = "held";
        if (!open({ x: last.x, y: last.y, mode: "key", event: e })) s.keyState = "";
      }, o.holdDelay);
    }
    function onKeyUp(e) {
      if (replaying || !holdKey || e.key.toLowerCase() !== holdKey || !s.keyState) return;
      e.preventDefault(); e.stopImmediatePropagation();
      if (s.keyState === "pending") { endKey(true, true); return; }                 // stuknięcie: zwykłe „q”
      s.keyState = "";
      if (s.open && s.mode === "key") release(last.x, last.y, "key");
    }
    const cancelKey = () => endKey(false, false);


    // ── edytor układu: zębatka pod kołem (opcja `places`) ──────────────────────────────────────────────
    // Okno z podglądem TEGO SAMEGO koła dla wybranego miejsca (te same style i ten sam układ co koło), po prawej lista poleceń z
    // wyszukiwarką. Zmiana działa od razu (zapis po każdej zmianie, koło czyta układ przy każdym otwarciu — także szybki ruch).
    // Ręka: przeciągnij wycinek na inny (zamiana). Bez myszy: strzałki wybierają wycinek, Enter przechodzi do listy,
    // strzałki + Enter wybierają polecenie. Dolne skosy („ostatnio użyte”) nie są do edycji.
    const EN = {
      title: "Customize the command wheel", close: "Close", place: "Where the wheel opens", preview: "Wheel preview for this place",
      slot0: "top", slot1: "upper right", slot2: "right", slot3: "lower right", slot4: "bottom", slot5: "lower left", slot6: "left", slot7: "upper left",
      anchorNote: "Top and bottom are the same in every place.", recentNote: "The two lower diagonals show your recent commands and change on their own.",
      dragHint: "Drag a slice onto another to swap them, or select a slice and choose a command from the list.",
      pickerFor: "Command for: {slot}", search: "Search commands", none: "No matching commands",
      recentLocked: "This slice shows recently used commands, so it cannot be changed.", anchorOnly: "Top and bottom can only hold commands that work in every place.",
      danger: "Deletes data", changes: "Changes data", auto: "No quick flick", saveFailed: "Could not save the change (browser storage is full or blocked)", current: "Here now", elsewhere: "In the wheel: {slot}", blocked: "Taken: an anchor must work everywhere",
      recentTag: "recent", empty: "Empty", resetPlace: "Restore defaults for this place", resetAll: "Restore everything", resetAllSure: "Sure? Restore everything", done: "Done",
      placed: "{cmd} is now in: {slot}", refused: "{cmd} cannot go there", resetDone: "Defaults restored", unchanged: "Already default",
    };
    const S = (key, vars) => {
      let v;
      try { v = typeof o.t === "function" ? o.t(key) : undefined; } catch { v = undefined; }
      v = typeof v === "string" && v ? v : EN[key] ?? key;
      if (vars) for (const k of Object.keys(vars)) v = v.split(`{${k}}`).join(String(vars[k]));
      return v;
    };
    const fold = (x) => String(x || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ł/gi, "l").toLowerCase();
    const X_SVG = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';
    const PLUS = '<path d="M12 5v14M5 12h14"/>';
    const DRAG_PX = 6;
    let ed = null; // stan otwartego edytora
    let edSeq = 0;
    const edWantsFocus = () => !coarseMq.matches || document.documentElement.classList.contains("kbd-focus"); // na dotyku nie wysuwamy klawiatury ekranowej

    function openEditor(placeId, back) {
      if (!placesMode || ed) return false;
      if (s.open) close();
      const uid = `qwe${++edSeq}`;
      const rootEl = document.createElement("div");
      rootEl.className = "qwe";
      rootEl.dataset.state = "enter";
      rootEl.innerHTML =
        `<div class="qwe-box" role="dialog" aria-modal="true" aria-labelledby="${uid}-t">` +
        `<div class="qwe-head"><h2 class="qwe-title" id="${uid}-t"></h2><button type="button" class="qwe-x" aria-label="">${X_SVG}</button></div>` +
        '<div class="qwe-body"><div class="qwe-left">' +
        `<label class="qwe-field"><span class="qwe-cap"></span><select class="qwe-place"></select></label>` +
        '<div class="qwe-stage"><div class="qw-disc qwe-disc" role="group"><div class="qw-glass"></div><svg class="qw-seps" viewBox="-100 -100 200 200" aria-hidden="true"></svg>' +
        HL_HTML + HL_HTML + '<div class="qw-center" aria-hidden="true"><span class="qw-center-txt"></span></div>' + ARC_HTML + '</div></div>' +
        '<p class="qwe-note"></p></div>' +
        `<div class="qwe-right"><h3 class="qwe-sub" id="${uid}-h"></h3>` +
        `<input type="text" class="qwe-search" role="combobox" aria-expanded="true" aria-autocomplete="list" aria-controls="${uid}-l" autocomplete="off" autocapitalize="off" spellcheck="false" enterkeyhint="done">` +
        `<ul class="qwe-list" id="${uid}-l" role="listbox" aria-labelledby="${uid}-h"></ul><p class="qwe-lock" hidden></p></div></div>` +
        '<div class="qwe-foot"><button type="button" class="qwe-btn qwe-reset-place"></button><button type="button" class="qwe-btn qwe-reset-all"></button><span class="qwe-spacer"></span><button type="button" class="qwe-btn qwe-primary qwe-done"></button></div>' +
        '<div class="qwe-live" role="status" aria-live="polite"></div></div>';
      const q = (sel) => rootEl.querySelector(sel);
      const disc = q(".qwe-disc");
      ed = {
        root: rootEl, uid, disc, sel: 1, qtext: "", act: 0, cmds: [], cat: null, byId: new Map(), layout: [], rows: [], items: [], drag: false,
        returnTo: (back !== undefined ? back : document.activeElement) && (back !== undefined ? back : document.activeElement) !== document.body ? (back !== undefined ? back : document.activeElement) : null, // skąd otwarto koło (nie schowana zębatka)
        place: cfg.places.some((p) => p.id === placeId) ? placeId : cfg.places[0].id,
        list: q(".qwe-list"), search: q(".qwe-search"), live: q(".qwe-live"), center: q(".qw-center-txt"), wedges: makeWedges(Array.from(rootEl.querySelectorAll(".qw-hlwrap"))), arc: q(".qw-arc"), confirmAll: false, confirmTimer: 0,
        resetPlaceBtn: q(".qwe-reset-place"), resetAllBtn: q(".qwe-reset-all"), selectEl: q(".qwe-place"), sub: q(".qwe-sub"), lock: q(".qwe-lock"),
      };
      const e0 = ed;
      const cmds0 = cmdsOf(previewCtx(e0.place));
      e0.model = normalizeLayout(readLayout(), cfg, makeCatalog(cmds0));
      rootEl.querySelectorAll(".qw-hl").forEach((h) => h.setAttribute("d", sectorPath(45, DEAD * 100, 98)));
      drawSeps(q(".qw-seps"), 8);
      q(".qwe-title").textContent = S("title");
      q(".qwe-x").setAttribute("aria-label", S("close"));
      q(".qwe-cap").textContent = S("place");
      disc.setAttribute("aria-label", S("preview"));
      e0.search.setAttribute("aria-label", S("search"));
      e0.search.placeholder = S("search");
      q(".qwe-note").textContent = `${S("dragHint")} ${S("anchorNote")} ${S("recentNote")}`;
      e0.resetPlaceBtn.textContent = S("resetPlace");
      e0.resetAllBtn.textContent = S("resetAll");
      q(".qwe-done").textContent = S("done");
      for (const p of cfg.places) {
        const op = document.createElement("option");
        op.value = p.id;
        const def = o.places.find((x) => x.id === p.id);
        op.textContent = txt(def && def.label) || p.id;
        e0.selectEl.appendChild(op);
      }
      e0.selectEl.value = e0.place;
      (o.host || document.body).appendChild(rootEl);

      const slotName = (i) => S(`slot${i}`);
      const targetOf = (i) => {
        const a = SLOTS.anchors.indexOf(i);
        if (a >= 0) return { anchor: a };
        const c = SLOTS.context.indexOf(i);
        return c >= 0 ? { place: e0.place, slot: c } : null;
      };
      const say = (msg) => { e0.live.textContent = ""; setTimeout(() => { if (ed === e0) e0.live.textContent = msg; }, 30); };
      const commit = (next, msg, drop) => {
        if (!writeLayout(next, e0.cat, e0.model, drop)) { say(S("saveFailed")); return; } // nic nie zmieniamy: koło czyta zapis, więc „umieszczono” byłoby nieprawdą
        e0.model = next;
        emit("quickwheel:layout", { place: e0.place });
        render();
        if (msg) say(msg);
      };
      const changedPlace = () => { const d = normalizeLayout(null, cfg, e0.cat); return e0.model.places[e0.place].some((id, j) => id !== d.places[e0.place][j]); };

      function render() {
        e0.cmds = cmdsOf(previewCtx(e0.place));
        e0.cat = makeCatalog(e0.cmds);
        e0.byId = new Map(e0.cmds.map((c) => [c.id, c]));
        e0.model = normalizeLayout(e0.model, cfg, e0.cat);
        const m = e0.model;
        e0.layout = resolveLayout({
          anchors: m.anchors.map((id) => e0.byId.get(id) || null), context: (m.places[e0.place] || []).map((id) => e0.byId.get(id) || null),
          pool: e0.cmds.filter(inPool), recentIds: readHistory(),
        });
        const hadFocus = disc.contains(document.activeElement);
        e0.items.forEach((b) => b.remove());
        e0.items = [];
        e0.layout.forEach((slot, i) => {
          const b = makeItem(slot || { item: { id: "", label: S("empty"), icon: PLUS }, recent: false, suggested: false, anchor: false }, i, 45, true);
          if (!slot) b.dataset.empty = "";
          const editable = !!targetOf(i);
          if (editable) b.dataset.editable = "";
          if (slot?.anchor) b.dataset.anchor = "";
          b.tabIndex = i === e0.sel ? 0 : -1;
          b.setAttribute("aria-label", `${slotName(i)}: ${slot ? txt(slot.item.label) : S("empty")}${slot?.recent ? ` (${S("recentTag")})` : ""}`);
          b.setAttribute("aria-current", i === e0.sel ? "true" : "false");
          if (i === e0.sel) b.setAttribute("data-active", "");
          b.addEventListener("click", (ev) => { if (e0.drag) { ev.preventDefault(); return; } selectSlot(i); if (ev.detail === 0 || edWantsFocus()) e0.search.focus({ preventScroll: true }); });
          b.addEventListener("keydown", (ev) => slotKey(ev, i));
          if (editable) b.addEventListener("pointerdown", (ev) => beginDrag(ev, b, i));
          disc.appendChild(b);
          e0.items.push(b);
        });
        if (hadFocus) e0.items[e0.sel]?.focus({ preventScroll: true });
        showWedge();
        rootEl.classList.add("qw-hl-on");
        e0.center.textContent = e0.layout[e0.sel] ? txt(e0.layout[e0.sel].item.label) : "";
        e0.resetPlaceBtn.setAttribute("aria-disabled", changedPlace() ? "false" : "true");
        e0.resetAllBtn.setAttribute("aria-disabled", serializeLayout(e0.model, cfg) ? "false" : "true");
        renderPicker();
      }

      // ten sam wycinek wysunięty o ok. 10% promienia i łuk przy środku, jak w kole (przy „ogranicz ruch” tylko kolor)
      function showWedge() {
        const pop = reduceMq.matches ? 0 : popFor(disc.offsetWidth / 2, o.popPercent);
        disc.style.setProperty("--qw-pop", `${pop}px`);
        e0.wedges.to(e0.sel, 45, pop, reduceMq.matches);
        e0.arc.style.transform = `rotate(${e0.sel * 45}deg)`;
      }

      function selectSlot(i, focus) {
        e0.sel = i;
        e0.items.forEach((b, k) => {
          b.tabIndex = k === i ? 0 : -1;
          b.setAttribute("aria-current", k === i ? "true" : "false");
          if (k === i) b.setAttribute("data-active", ""); else b.removeAttribute("data-active");
        });
        showWedge();
        e0.center.textContent = e0.layout[i] ? txt(e0.layout[i].item.label) : "";
        if (focus) e0.items[i]?.focus({ preventScroll: true });
        renderPicker();
      }

      function slotKey(ev, i) {
        const k = ev.key;
        const go = (n) => { ev.preventDefault(); ev.stopPropagation(); selectSlot((n + 8) % 8, true); };
        if (k === "ArrowRight" || k === "ArrowDown") go(i + 1);
        else if (k === "ArrowLeft" || k === "ArrowUp") go(i - 1);
        else if (k === "Home") go(0);
        else if (k === "End") go(7);
        else if (k === "Enter" || k === " ") { ev.preventDefault(); ev.stopPropagation(); e0.search.focus({ preventScroll: true }); }
      }

      function renderPicker() {
        const i = e0.sel, tgt = targetOf(i), slot = e0.layout[i];
        e0.sub.textContent = S("pickerFor", { slot: slotName(i) });
        e0.list.textContent = "";
        e0.rows = [];
        e0.lock.hidden = !!tgt && tgt.anchor == null;
        e0.lock.textContent = !tgt ? S("recentLocked") : tgt.anchor != null ? S("anchorOnly") : "";
        e0.search.disabled = !tgt;
        if (!tgt) { e0.search.removeAttribute("aria-activedescendant"); return; }
        const needle = fold(e0.qtext);
        let rows = e0.cmds.filter((c) => (tgt.anchor != null ? e0.cat.global(c.id) : e0.cat.fits(e0.place, c.id)));
        if (needle) rows = rows.filter((c) => fold(`${txt(c.label)} ${txt(c.desc)}`).includes(needle));
        e0.rows = rows;
        const curId = slot ? slot.item.id : "";
        e0.act = needle ? 0 : Math.max(0, rows.findIndex((c) => c.id === curId)); // przy szukaniu pierwszy trafiony, inaczej bieżące polecenie
        if (!rows.length) { const li = document.createElement("li"); li.className = "qwe-none"; li.textContent = S("none"); e0.list.appendChild(li); }
        rows.forEach((c, n) => {
          const li = document.createElement("li");
          li.className = "qwe-opt";
          li.id = `${e0.uid}-o${n}`;
          li.setAttribute("role", "option");
          li.dataset.id = c.id;
          const there = e0.layout.findIndex((x) => x && x.item.id === c.id);
          const isCur = c.id === curId;
          const blocked = !isCur && !assignSlot(e0.model, tgt, c.id, e0.cat);
          li.setAttribute("aria-selected", n === e0.act ? "true" : "false");
          if (blocked) li.setAttribute("aria-disabled", "true");
          if (isCur) li.dataset.current = "";
          const ico = document.createElement("span");
          ico.className = "qwe-ico";
          ico.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${c.icon || '<circle cx="12" cy="12" r="3"/>'}</svg>`;
          const body = document.createElement("span");
          body.className = "qwe-opt-body";
          const nm = document.createElement("span");
          nm.className = "qwe-opt-name";
          nm.textContent = txt(c.label);
          const ds = document.createElement("span");
          ds.className = "qwe-opt-desc";
          ds.textContent = txt(c.desc);
          body.append(nm);
          if (ds.textContent) body.append(ds);
          const tags = document.createElement("span");
          tags.className = "qwe-tags";
          const tag = (cls, text) => { const t2 = document.createElement("span"); t2.className = `qwe-tag ${cls}`; t2.textContent = text; tags.appendChild(t2); };
          if (c.danger) tag("is-danger", S(c.auto ? "changes" : "danger"));
          else if (c.auto) tag("is-auto", S("auto"));
          if (isCur) tag("is-cur", S("current"));
          else if (blocked) tag("is-blocked", S("blocked"));
          else if (there >= 0) tag("is-else", S("elsewhere", { slot: slotName(there) }));
          li.append(ico, body, tags);
          li.addEventListener("click", () => { e0.act = n; chooseRow(n); if (edWantsFocus()) e0.search.focus({ preventScroll: true }); });
          e0.list.appendChild(li);
        });
        const a = rows.length ? e0.list.children[e0.act] : null;
        if (a) { e0.search.setAttribute("aria-activedescendant", a.id); reveal(a); } else e0.search.removeAttribute("aria-activedescendant");
      }

      function moveAct(delta) {
        if (!e0.rows.length) return;
        e0.act = (e0.act + delta + e0.rows.length) % e0.rows.length;
        e0.list.querySelectorAll(".qwe-opt").forEach((li, n) => li.setAttribute("aria-selected", n === e0.act ? "true" : "false"));
        const a = e0.list.children[e0.act];
        e0.search.setAttribute("aria-activedescendant", a.id);
        reveal(a);
      }
      // przewija TYLKO listę (scrollIntoView przewijałby też okno, gdy kolumny leżą jedna pod drugą)
      function reveal(li) {
        const l = e0.list, top = li.offsetTop, bot = top + li.offsetHeight;
        if (top < l.scrollTop) l.scrollTop = top; else if (bot > l.scrollTop + l.clientHeight) l.scrollTop = bot - l.clientHeight;
      }
      function chooseRow(n) {
        const c = e0.rows[n], tgt = targetOf(e0.sel);
        if (!c || !tgt) return;
        if (e0.layout[e0.sel]?.item.id === c.id) return;
        const next = assignSlot(e0.model, tgt, c.id, e0.cat);
        if (!next) { say(S("refused", { cmd: txt(c.label) })); return; }
        commit(next, S("placed", { cmd: txt(c.label), slot: slotName(e0.sel) }));
      }

      // ── przeciąganie wycinka na wycinek (zamiana); ruch tylko transform, na dotyku touch-action: none na wycinkach ──
      function beginDrag(ev, b, i) {
        if (ev.button !== 0 || e0.drag || e0.pointer != null) return; // drugi palec w trakcie gestu jest ignorowany
        const id = e0.layout[i]?.item.id;
        if (!id) return;
        const x0 = ev.clientX, y0 = ev.clientY, pid = ev.pointerId;
        e0.pointer = pid;
        const r0 = b.getBoundingClientRect(), dr = disc.getBoundingClientRect();
        const cx = dr.left + dr.width / 2, cy = dr.top + dr.height / 2, R = dr.width / 2;
        let ghost = null, over = -1, nextModel = null;
        const mark = () => {
          e0.items.forEach((x) => x.removeAttribute("data-drop"));
          nextModel = null;
          if (over < 0 || over === i) return;
          const tgt = targetOf(over);
          nextModel = tgt ? assignSlot(e0.model, tgt, id, e0.cat) : null;
          e0.items[over]?.setAttribute("data-drop", nextModel ? "ok" : "no");
        };
        const onMove = (m) => {
          if (m.pointerId !== pid) return;
          const dx = m.clientX - x0, dy = m.clientY - y0;
          if (!ghost) {
            if (Math.hypot(dx, dy) < DRAG_PX) return;
            e0.drag = true;
            ghost = document.createElement("div");
            ghost.className = "qwe-ghost";
            ghost.setAttribute("aria-hidden", "true");
            ghost.append(b.querySelector(".qw-in").cloneNode(true));
            Object.assign(ghost.style, { left: `${r0.left}px`, top: `${r0.top}px`, width: `${r0.width}px`, height: `${r0.height}px` });
            e0.root.appendChild(ghost);
            b.dataset.drag = "";
          }
          ghost.style.transform = `translate3d(${dx}px, ${dy}px, 0) scale(1.06)`;
          const ddx = m.clientX - cx, ddy = m.clientY - cy;
          const k = Math.hypot(ddx, ddy) <= R * 1.12 ? pickSector(ddx, ddy, 8, DEAD * R) : -1;
          if (k !== over) { over = k; mark(); }
        };
        const end = (m, cancelled) => {
          if (m.pointerId !== pid) return;
          window.removeEventListener("pointermove", onMove, true);
          window.removeEventListener("pointerup", onUp, true);
          window.removeEventListener("pointercancel", onCancel, true);
          e0.pointer = null;
          b.removeAttribute("data-drag");
          e0.items.forEach((x) => x.removeAttribute("data-drop"));
          if (!ghost) return;
          setTimeout(() => { e0.drag = false; }, 0); // klik kończący przeciągnięcie nie wybiera wycinka
          const g = ghost;
          if (!cancelled && nextModel) {
            g.remove();
            e0.sel = over;
            commit(nextModel, S("placed", { cmd: txt(e0.byId.get(id)?.label), slot: slotName(over) }));
            if (disc.contains(document.activeElement) || edWantsFocus()) e0.items[e0.sel]?.focus({ preventScroll: true });
          } else {
            if (!cancelled && over >= 0 && over !== i) say(S("refused", { cmd: txt(e0.byId.get(id)?.label) }));
            if (reduceMq.matches) g.remove();
            else { g.style.transition = "transform 180ms cubic-bezier(0.23, 1, 0.32, 1), opacity 180ms"; g.style.transform = "translate3d(0,0,0) scale(1)"; g.style.opacity = "0"; setTimeout(() => g.remove(), 200); }
          }
        };
        const onUp = (m) => end(m, false);
        const onCancel = (m) => end(m, true);
        window.addEventListener("pointermove", onMove, true);
        window.addEventListener("pointerup", onUp, true);
        window.addEventListener("pointercancel", onCancel, true);
      }

      // ── reszta zdarzeń ──
      e0.selectEl.addEventListener("change", () => { e0.place = e0.selectEl.value; e0.qtext = ""; e0.search.value = ""; render(); });
      e0.search.addEventListener("input", () => { e0.qtext = e0.search.value; e0.act = 0; renderPicker(); });
      e0.search.addEventListener("keydown", (ev) => {
        const k = ev.key;
        if (ev.isComposing) return;
        if (k === "ArrowDown") { ev.preventDefault(); moveAct(1); }
        else if (k === "ArrowUp") { ev.preventDefault(); moveAct(-1); }
        else if (k === "Enter") { ev.preventDefault(); chooseRow(e0.act); }
        else if (k === "Escape" && e0.qtext) { ev.preventDefault(); ev.stopPropagation(); e0.qtext = ""; e0.search.value = ""; renderPicker(); }
        else if (k === "ArrowLeft" && !e0.search.value) { ev.preventDefault(); e0.items[e0.sel]?.focus({ preventScroll: true }); }
      });
      e0.resetPlaceBtn.addEventListener("click", () => {
        if (e0.resetPlaceBtn.getAttribute("aria-disabled") === "true") { say(S("unchanged")); return; }
        commit(resetPlace(e0.model, e0.place, cfg, e0.cat), S("resetDone"), e0.place);
      });
      const disarm = () => { clearTimeout(e0.confirmTimer); e0.confirmAll = false; e0.resetAllBtn.textContent = S("resetAll"); e0.resetAllBtn.removeAttribute("data-sure"); };
      e0.resetAllBtn.addEventListener("click", () => {
        if (e0.resetAllBtn.getAttribute("aria-disabled") === "true") { say(S("unchanged")); return; }
        if (!e0.confirmAll) { // niszczy cały własny układ: drugie kliknięcie potwierdza
          e0.confirmAll = true;
          e0.resetAllBtn.textContent = S("resetAllSure");
          e0.resetAllBtn.dataset.sure = "";
          clearTimeout(e0.confirmTimer);
          e0.confirmTimer = setTimeout(disarm, 5000);
          return;
        }
        disarm();
        commit(normalizeLayout(null, cfg, e0.cat), S("resetDone"), "all");
      });
      e0.resetAllBtn.addEventListener("blur", disarm);
      q(".qwe-done").addEventListener("click", closeEditor);
      q(".qwe-x").addEventListener("click", closeEditor);
      rootEl.addEventListener("pointerdown", (ev) => { if (ev.target === rootEl) { ev.preventDefault(); closeEditor(); } });
      disc.addEventListener("click", (ev) => { if (e0.drag) { ev.stopPropagation(); ev.preventDefault(); } }, true);

      // Faza capture na window (jak okna aplikacji): Esc zamyka, Tab krąży w oknie, skróty aplikacji pod spodem nie dostają klawiszy.
      e0.onKey = (ev) => {
        if (ed !== e0) return;
        const box = q(".qwe-box");
        if (ev.key === "Escape") {
          if (ev.target === e0.search && e0.qtext) return; // Esc w wyszukiwarce najpierw czyści zapytanie (obsługa na polu)
          ev.preventDefault(); ev.stopPropagation(); ev.stopImmediatePropagation(); closeEditor(); return;
        }
        if (ev.key === "Tab") {
          const f = Array.from(box.querySelectorAll("button, select, input, [tabindex]:not([tabindex='-1'])")).filter((n) => !n.disabled && n.getClientRects().length > 0);
          if (!f.length) { ev.preventDefault(); ev.stopPropagation(); return; }
          const i = f.indexOf(document.activeElement);
          let next = null;
          if (i < 0) next = ev.shiftKey ? f[f.length - 1] : f[0];
          else if (ev.shiftKey && i === 0) next = f[f.length - 1];
          else if (!ev.shiftKey && i === f.length - 1) next = f[0];
          if (next) { ev.preventDefault(); next.focus(); }
          ev.stopPropagation();
          return;
        }
        if (!box.contains(/** @type {Node} */ (ev.target))) { ev.preventDefault(); ev.stopPropagation(); } // fokus poza oknem: klawisze nie idą do aplikacji pod spodem
      };
      window.addEventListener("keydown", e0.onKey, true);
      q(".qwe-box").addEventListener("keydown", (ev) => ev.stopPropagation()); // po obsłudze w oknie skróty aplikacji ich nie widzą

      render();
      void rootEl.offsetWidth; // jedno wymuszenie układu: stan początkowy animacji
      rootEl.dataset.state = "open";
      document.body.classList.add("qwe-open");
      if (edWantsFocus()) requestAnimationFrame(() => { if (ed === e0) e0.items[e0.sel]?.focus({ preventScroll: true }); });
      else { const a = document.activeElement; if (a && a !== document.body && !rootEl.contains(a)) { try { /** @type {HTMLElement} */ (a).blur(); } catch { /* nic */ } } }
      emit("quickwheel:editor", { open: true, place: e0.place });
      return true;
    }

    function closeEditor() {
      const e0 = ed;
      if (!e0) return;
      ed = null;
      clearTimeout(e0.confirmTimer);
      window.removeEventListener("keydown", e0.onKey, true);
      document.body.classList.remove("qwe-open");
      e0.root.querySelectorAll(".qwe-ghost").forEach((g) => g.remove());
      const done = () => e0.root.remove();
      if (reduceMq.matches) done(); else { e0.root.dataset.state = "closing"; setTimeout(done, 130); }
      const r = e0.returnTo;
      if (r && r.isConnected && typeof r.focus === "function") { try { r.focus({ preventScroll: true }); } catch { /* element zniknął */ } }
      emit("quickwheel:editor", { open: false });
    }

    // ── podpięcie ──
    const closeIfOpen = () => { if (s.open) close(); };
        /** @type {[string, any, any][]} */
    const L = [
      ["pointermove", onMove, { capture: true, passive: true }],
      ["mousedown", onMouseDown, true], ["auxclick", onAux, true], ["pointerdown", onPointerDown, true],
      ["pointerup", onPointerUp, true], ["pointercancel", (e) => { tapUp(e, true); closeIfOpen(); }, true],
      ["keydown", onKeyDown, true], ["keyup", onKeyUp, true],
      ["wheel", onWheel, { capture: true, passive: false }], ["contextmenu", (e) => { if (s.open) { e.preventDefault(); } }, true],
      ["blur", () => { cancelKey(); closeIfOpen(); }, false], ["resize", closeIfOpen, false],
    ];
    for (const [t, h, op] of L) window.addEventListener(t, h, op);

    return {
      open, release, close: () => close(), isOpen: () => s.open, noteUsed,
      openEditor: (place) => openEditor(place), closeEditor: () => closeEditor(), isEditorOpen: () => !!ed,
      destroy() {
        cancelKey(); closeIfOpen(); closeEditor(); clearTimeout(flashTimer);
        for (const [t, h, op] of L) window.removeEventListener(t, h, op);
        el?.root.remove(); el = null;
        flashEl?.remove(); flashEl = null;
      },
    };
  }

  api.createQuickWheel = createQuickWheel;
})(typeof globalThis !== "undefined" ? globalThis : window);
