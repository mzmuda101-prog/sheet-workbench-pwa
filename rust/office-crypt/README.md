# office-crypt

Otwieranie i zapisywanie plików Office z hasłem (.docx, .xlsx, .pptx) w WebAssembly, w całości offline. Wejście i wyjście to bajty i hasło, bez wiedzy o Wordzie czy Excelu, więc ten sam katalog pasuje do Documents i Sheet. **Próba: aplikacja jeszcze z tego nie korzysta.**

```js
import { loadOfficeCrypt } from "./office-crypt.mjs";
const crypt = await loadOfficeCrypt(wasmBytes);           // bajty office-crypt.wasm albo WebAssembly.Module
const zip  = await crypt.decrypt(fileBytes, password);    // rzuca OfficeCryptError z polem code
const file = await crypt.encrypt(zip, password);          // Agile, AES-256-CBC, SHA-512, 100 000 powtórzeń
```

| `code` | Znaczenie |
|---|---|
| `password-required` | plik ma hasło, a nie podano żadnego |
| `wrong-password` | hasło nie pasuje |
| `damaged` | plik ucięty albo zmieniony (Agile: także niezgodny HMAC) |
| `unsupported` | inny rodzaj ochrony: certyfikat, IRM, RC4 |
| `not-encrypted` | zwykły ZIP, stary .doc / .xls albo inny plik |
| `bad-password` | przy zapisie: puste albo dłuższe niż 255 znaków |
| `too-large`, `failed` | za duży strumień; brak pamięci albo błąd wewnętrzny |

## Ograniczenia

- Format Standard (Office 2007) nie ma sumy kontrolnej, więc zmieniony bajt treści wraca jako zmienione bajty. Po `decrypt` aplikacja musi sprawdzić CRC części ZIP (`JSZip.loadAsync(zip, { checkCRC32: true })`). To wyłapuje większość uszkodzeń, nie wszystkie. Zapis zawsze robimy w Agile, które ma HMAC.
- Uruchamiaj w Workerze. CSP strony w Sheet nie ma `'wasm-unsafe-eval'`.
- Zapomnianego hasła nie da się odzyskać.

## Budowanie i testy

- `node rust/office-crypt/test.mjs` (albo `node --test …`): bez Rusta i sieci, około 4 s.
- `node rust/office-crypt/build.mjs`: wymaga cargo z `wasm32-unknown-unknown` i `wasm-opt`. Gotowy `.wasm` jest w repo.

## Skąd to jest

Kryptografia: `craft-offcrypto` i `craft-cfb` z https://github.com/storytold/craft-libs, commit `ace3681047a9b3a65ea2d1d2b8adea68274aa0d2` (MIT OR Apache-2.0). Wersje pozostałych paczek trzyma `Cargo.lock`; wszystkie są na MIT, Apache-2.0 albo Unlicense, a `unicode-ident` dodatkowo na Unicode-3.0. Przy wbudowaniu w aplikację trzeba dołączyć teksty licencji. Paczek `xxun-craft-*` z crates.io nie używamy: wgrał je kto inny.

Pliki w `fixtures/`:

| Plik | Źródło | Hasło |
|---|---|---|
| `example_password.docx`, `example_password.xlsx`, `ecma376agile_sha1_password.xlsx` | nolze/msoffcrypto-tool `3c0e8abe`, `tests/inputs` (MIT, `LICENSE-msoffcrypto-tool.txt`) | `Password1234_` |
| `protected_agile.docx`, `protect.xlsx` (Standard) | apache/poi `6776fd3a`, `test-data/poifs` (Apache-2.0) | `VelvetSweatshop` |
