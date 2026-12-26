# Sheet Workbench

Przeglądarkowa aplikacja (PWA) do pracy z plikami Excela `.xlsx`: otwierasz, filtrujesz, liczysz, poprawiasz i zapisujesz plik z powrotem. Wszystko dzieje się lokalnie, także offline i na telefonie lub iPadzie.

**Wersja na żywo:** https://sheet-workbench-pwa.vercel.app (aktualna wersja: `v1.16.03`; przycisk „Przykład” wczytuje arkusz demonstracyjny bez własnego pliku).

![Sheet Workbench na komputerze: arkusz z formułami, formatowaniem warunkowym i paskiem formuły](./docs/images/screenshot-desktop.png)

## Dlaczego powstała

To narzędzie wyrosło z prawdziwej pracy: długich, szerokich arkuszy operacyjnych, które trzeba szybko zrozumieć, przefiltrować i uzupełnić, często na tablecie, gdzie Excel i makra VBA nie wchodzą w grę. Nie jest to klon Excela. To warsztat zbudowany wokół plików Excela: lokalny, bezpieczny dla oryginałów i wygodny na dotyku.

## Co jest pod spodem

- **Rust → WebAssembly** (`rust/sheet-core/`): 12 plików `.rs`, zero zewnętrznych zależności, około 398 KB (`app/wasm/sheet-core.wasm`). Czyta i zapisuje `.xlsx` (rozpakowanie ZIP, style, układ) bez ciężkiego `JSZip`, a przy zapisie zachowuje formatowanie pliku. Odczyt idzie w Web Workerze.
- **Silnik formuł** (`app/formula-engine.js`): około 140 funkcji, nazwy polskie i angielskie (`SUMA` i `SUM`, `JEŻELI` i `IF`), separator `;` i przecinek dziesiętny na wejściu; do pliku zapisuje formuły w postaci Excela. Dla formuł z tablicami rozlewanymi (np. `UNIKATOWE`, `FILTRUJ`) działa rozlewanie. Wyniki są porównywane z wartościami zapisanymi przez prawdziwego Excela (testy `scripts/formula-*`).
- **Wirtualizacja tabeli** (`app/virt-rows.js`): w DOM jest tylko okno widocznych wierszy, więc duże arkusze nie zwalniają sortowania i przewijania.
- **Bez frameworka**: czysty JavaScript, HTML i CSS. `esbuild` tylko skleja i minifikuje pliki do `dist/` (produkcja na Vercel).
- **Jakość**: wszystkie moduły w `app/` oprócz jednego współdzielonego (`quick-wheel.js`, ten sam plik trafia do bliźniaczej aplikacji) mają `// @ts-check` i przechodzą `tsc` bez błędów (85 z 86), do tego lint Biome. Jedna bramka `scripts/check.sh` uruchamia testy Playwright (Chromium i WebKit, także widok telefonu 390 px), budowanie produkcji, `tsc`, lint i kontrolę tłumaczeń. Ten sam skrypt odpala CI na każdym PR.

## Zrzuty ekranu

![Koło poleceń otwarte środkowym przyciskiem myszy](./docs/images/screenshot-wheel.png)
Koło poleceń: wycinki zależą od miejsca kliknięcia (komórka, nagłówek, reszta ekranu).

<img src="./docs/images/screenshot-mobile.png" alt="Sheet Workbench na telefonie, 390 px" width="320">

Ten sam arkusz na telefonie (390 × 844): osobny układ z paskiem narzędzi pod kciukiem.

## Wyróżniki

- **Koło poleceń** (`app/quick-wheel.js`): menu kołowe pod środkowym przyciskiem myszy, klawiszem `Q` (przytrzymanym) albo dwoma palcami na tablecie. Wycinki zależą od miejsca kliknięcia, jest tryb ekspercki (szybki ruch bez potwierdzenia) i edytor, w którym wybierasz własne polecenia. Na telefonie koła nie ma.
- **Wpisywanie** (`app/entry-core.js`): przepisywanie kartek papieru do arkusza. Aplikacja szuka wiersza po kolumnie-kluczu (z tolerancją polskich znaków, innej kolejności słów i literówek) i pyta, zanim utworzy duplikat osoby.
- **Raporty A4 / PDF**: raport z arkusza z wyborem zakresu, marginesami i drukiem.
- **Tryb przepisywania wiersz po wierszu**, **anonimizacja danych**, **agregacje**, **Wide-to-Long** i **analiza czasu trwania**: opisane niżej.

## Funkcje (szczegóły, po angielsku)

### File handling
- Open `.xlsx` and `.xlsm` files in the browser — no upload, no backend
- Password-protected `.xlsx` and `.xlsm`: open, edit and save with the same password, also offline; the password is never stored
- Drag and drop or file picker
- Auto-detect header rows, choose any sheet, configure starting column
- Save modified workbooks back to `.xlsx` or export to CSV
- Cell notes like in Excel: red corner marker, read on hover / tap, add, edit and delete from the cell menu or Shift+F2 — saved into the file (threaded Excel 365 comments are shown read-only)
- Find notes: "Only rows with notes" filter, `@note` / `@note:word` / `!@note` in search, optional search inside note text, next/previous note (Ctrl/⌘+Alt+N, F8)

### Filtering and search
- Two independent text filters with multiple match modes (contains, starts with, equals)
- Date filter with presets (last N days, custom range) and column selection
- Quick search with highlight or filter mode and configurable column scope
- Empty / non-empty filtering per column
- Negate any filter

### Auto modes — filtering by record state
For wide operational sheets where one row holds repeating column blocks (cycle 1, cycle 2, …),
each block is really a separate record. Auto modes filter by the *state* of those records instead
of cell text:
- In progress (started, no end date), Finished, No start (end without a start), All closed, Nothing started
- Narrow to the first or the last filled cycle — "the last area they took"
- Cycles running longer than N days (open ones counted up to today)
- Text and auto mode are correlated **within one cycle**: "Kowalska + in progress" means the cycle
  where *she* has not finished, not "Kowalska anywhere AND anything open"
- Same thing as tokens in any search box, including quick search: `@open`, `@closed`, `@nostart`,
  `@last`, `@first`, `@days30`
- Start / end / person columns are auto-detected from headers or data, and can be overridden per sheet
- Wide-to-Long and the aggregation workbench honour the active modes — only matching cycles are listed

### Sorting and working views
- Multi-column sort with priority order
- Saved sort presets for quick switching between common working states
- Frozen header row
- Adjustable column widths and zoom level

### Workbook inspection
- Sheet-level structural summary: column count, row count, data layout, header guess
- Column profiler: data type, fill rate, numeric stats, date ranges per column
- Section navigator for visually segmented sheets
- Repeated block detector — identifies cycling column patterns (`od`, `do`, `od 2`, `do 2`, etc.)
- KPI extractor for dashboard-style or summary-heavy sheets

### Data anonymization
- Hide personal data in a selection, chosen columns, the current sheet or the whole file — fully on the device
- Detection by rules and dictionaries: names (also "A. Kowalski", "Kowalski Adam", names learned from the file's own name columns), PESEL, NIP, REGON, IBAN / account numbers, ID card, passport, land register (KW) — all checked by their checksums — plus e-mail, phone, address, postal code, plate, VIN, IP; columns are classified from headers and content
- Per type and per column: pseudonym ("Person 001"), realistic fake data (valid checksums, same gender, same form of the name), mask, generalize, tag, remove, keyed hash, date shift
- Consistent across the whole file: the same person gets the same replacement everywhere; an optional consistency key gives the same replacements across files and runs
- Manual control: untick single values, "never touch" exceptions, "always hide" words, custom regular expressions, replace every non-empty cell in scope
- Result as a new copy (original untouched) or in the open file (one Undo step for all sheets)
- Cleans traces outside cells: file properties and path, notes and authors, print headers/footers, cached formula results, chart and pivot caches, hyperlinks, dropdown lists, formula constants, leftover shared strings
- Built-in leak test: after saving, every part of the file is searched for the original values and the report lists anything that is left

### Transcribe mode
- Full-screen, one-row-at-a-time view for copying data onto a **physical** paper form by hand
- Pick which fields appear and reorder them to match the boxes on your sheet — saved per file and sheet
- Or let it pick the fields per row: an auto mode that shows only what actually has a value in that row — for sheets with repeated column blocks, or rows whose data sits one or two columns further right
- Inherit values from above for layouts where a value is written once per record — merged cells carry strictly within the merge, manually marked columns carry down to the next own value; every inherited value is marked with its source row
- Tick each row off as you write it; progress is stored locally, so an interrupted session resumes where you stopped
- "Hide done" to shrink the remaining list, three text sizes, and a screen wake lock so the tablet stays awake
- Touch lock so a resting hand cannot scroll or change the current row
- Works on the current filtered, sorted view — including derived columns and Wide-to-Long

### Aggregation workbench
- Pivot-table-inspired grouping by up to three levels
- Multiple simultaneous measures: count, sum, average, median, min, max, distinct count, earliest, latest
- Source mode control — classic, Wide-to-Long, or auto
- HAVING filter and result search
- Scoped to current filtered view or the full sheet

### Wide-to-Long transformation
- Detect wide operational sheets with repeating column cycles
- Transform into a long-format view on the fly for cleaner aggregation and filtering

### Duration analysis
- Auto-detect date-pair columns (`od` / `do`, start / end, from / to)
- Compute durations, averages, and status breakdowns per entity
- Built for operational and process-tracking sheets

### Formula workbench
- Browse all formulas across the sheet in one panel
- Filter by function type, error type, or free-text search
- Navigate directly to any formula location in the table

### On-device AI assistant (optional)
Menu ⋯ → “AI assistant…” (`app/local-ai.js`, shared with Documents Workbench). A language model runs in the
browser — Chrome's built-in one, or a WebGPU model downloaded once with your consent. Workbook data never
leaves the device. The model only *proposes*; the app's own engine computes and checks everything:
- **Ask in plain words** (✦ in quick search, `app/nl-query.js`): “open cases for Kowalska longer than 30 days,
  how many per person” → `Kowalsk @wtoku @dni>>30` + grouping by the person column. Rules first (no AI,
  Polish inflection matched against the data); “Ask AI” only for what the rules could not read, filtered
  through the same checks
- **Similar names** grouping mode (`app/similar-names.js`, no AI): “Gr1 Julian Olsz”, “Olsz Julian”,
  “J. Olsz”, “Łukasz/Lukasz” join one group; one-letter differences are only *suggested* (Join / Split)
- **Formula templates without AI**: “ile dni minęło od …”, “ile miesięcy między … a …”, “X gdy kolumna … wypełniona,
  inaczej Y”, “połącz A i B myślnikiem”, “suma/średnia kolumny …” — recognised by rules; the AI is asked only for the rest
- **Explain formula** (cell menu, `app/formula-explain.js`, no AI): the formula tree in Polish with column
  names, IF chains as steps, current values of references, the result. **✦ Describe in words** (fx dialog):
  the AI writes a formula, the app parses, checks and explains it before it goes to the formula bar
- **Report summary**: a paragraph at the top of the report built from the findings; “✦ Write it smoother (AI)”
  is accepted only when every number appears in the findings

### UI and experience
- Full Polish / English UI with live language switching
- Light and dark mode
- Responsive layout — comfortable on both desktop and tablet
- Digit and symbol bar above the phone keyboard (one tap to turn off; back on in View → Digit bar)
- Smart cursor hints system
- Glassmorphic visual design with depth and motion

## Ograniczenia

- To nie jest pełny Excel. Formuły spoza obsługiwanej listy (około 140 funkcji) zachowują ostatni wynik zapisany w pliku, a Excel przeliczy je po otwarciu.
- Makra VBA nie działają. Zapis pliku `.xlsm` może je utracić, więc aplikacja pyta o potwierdzenie.
- Wykresy, tabele przestawne i inne obiekty Excela nie są edytowane w aplikacji. Ważne pliki sprawdź po zapisie lub pracuj na kopii (anonimizacja zawsze tworzy kopię).
- Najlepiej testowane są Chromium i WebKit (Safari, iPad, iPhone). Funkcje AI wymagają przeglądarki z modelem lokalnym lub WebGPU i są opcjonalne.

## Prywatność

Pliki są przetwarzane w całości w przeglądarce. Nic nie jest wysyłane na serwer, nie ma kont ani chmury. Jedyne zależności to przeglądarka i zaufana wersja aplikacji.

## Offline

Service worker zapisuje aplikację w pamięci podręcznej, więc po pierwszym wczytaniu działa bez sieci. Nowe wersje pobierają się w tle, a aplikacja informuje o aktualizacji.

## Uruchomienie lokalne

```bash
npm install            # tylko narzędzia deweloperskie (Playwright, esbuild, TypeScript, Biome)
npm run serve          # lekki dev bez bundlera: http://127.0.0.1:7821/ (python3 -m http.server)
npm run build          # produkcja: scripts/build-release.mjs → dist/ (to wdraża Vercel)
npm run build:wasm     # przebudowa modułu Rust → app/wasm/sheet-core.wasm
npm run check          # TypeScript na całym app/ i sw.js
npm run lint           # Biome
npm test               # testy powiązane ze zmianą; npm run test:all uruchamia wszystko
scripts/check.sh       # pełna bramka jakości (jak w CI)
```

Wdrożenie: push na `main` buduje `npm run build` i publikuje katalog `dist/` na Vercel (`vercel.json`).

## Instalacja jako PWA

iPad / iPhone: otwórz w Safari → Udostępnij → Dodaj do ekranu początkowego. Na komputerze: ikona instalacji w pasku adresu przeglądarki.

## Plan rozwoju, współpraca, licencja

Plany: [ROADMAP.md](./ROADMAP.md). Zgłoszenia błędów i przypadki brzegowe z prawdziwych plików są mile widziane; zasady w [CONTRIBUTING.md](./CONTRIBUTING.md).

## Licencja

Kod źródłowy na licencji `MIT`.

Obsługa plików z hasłem (`rust/office-crypt/`, `app/wasm/office-crypt.wasm`) korzysta z cudzych bibliotek na licencjach MIT, Apache-2.0 i Unicode-3.0; ich teksty są w [assets/licenses/office-crypt.txt](./assets/licenses/office-crypt.txt).

Wyjątek: logo, elementy marki, zrzuty ekranu, tożsamość wizualna i inne materiały prezentacyjne pozostają własnością Mateusza Zmudy i bez wyraźnej zgody nie służą do ponownego użycia jako gotowa marka czy materiały produktowe.
