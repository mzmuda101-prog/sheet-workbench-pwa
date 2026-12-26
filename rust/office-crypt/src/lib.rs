//! Pliki Office z hasłem jako WASM: bajty i hasło na wejściu, bajty na wyjściu.
//! Nic tu nie wie o Wordzie ani Excelu, więc ten sam plik .wasm służy obu aplikacjom.
//! Jedna instancja WASM obsługuje jedną operację (patrz office-crypt.mjs).

use std::cell::RefCell;

use craft_offcrypto::Error;
use zeroize::Zeroize;

thread_local! {
    static INPUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
    static PASSWORD: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
    static OUTPUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

// Kody wyniku; nazwy dla nich ma office-crypt.mjs.
const OK: u32 = 0;
const PASSWORD_REQUIRED: u32 = 1;
const WRONG_PASSWORD: u32 = 2;
const UNSUPPORTED: u32 = 3;
const DAMAGED: u32 = 4;
const TOO_LARGE: u32 = 5;
const BAD_PASSWORD: u32 = 6;
const NOT_ENCRYPTED: u32 = 7;

fn reserve(cell: &'static std::thread::LocalKey<RefCell<Vec<u8>>>, len: usize) -> *mut u8 {
    cell.with_borrow_mut(|v| {
        *v = vec![0; len];
        v.as_mut_ptr()
    })
}

/// Miejsce na plik; JS wpisuje tu bajty przed `decrypt` albo `encrypt`.
#[unsafe(no_mangle)]
pub extern "C" fn input(len: usize) -> *mut u8 {
    reserve(&INPUT, len)
}

/// Miejsce na hasło w UTF-8.
#[unsafe(no_mangle)]
pub extern "C" fn password(len: usize) -> *mut u8 {
    reserve(&PASSWORD, len)
}

#[unsafe(no_mangle)]
pub extern "C" fn output_ptr() -> *const u8 {
    OUTPUT.with_borrow(|v| v.as_ptr())
}

#[unsafe(no_mangle)]
pub extern "C" fn output_len() -> usize {
    OUTPUT.with_borrow(|v| v.len())
}

/// Wynik operacji: bajty przy OK, przy błędzie opis techniczny (do szczegółów, nie na ekran).
fn finish(result: Result<Vec<u8>, (u32, String)>) -> u32 {
    let (code, bytes) = match result {
        Ok(bytes) => (OK, bytes),
        Err((code, message)) => (code, message.into_bytes()),
    };
    OUTPUT.set(bytes);
    code
}

fn failure(e: Error) -> (u32, String) {
    let code = match e {
        Error::PasswordRequired => PASSWORD_REQUIRED,
        Error::WrongPassword => WRONG_PASSWORD,
        Error::Unsupported(_) => UNSUPPORTED,
        Error::TooLarge(_) => TOO_LARGE,
        Error::BadPassword(_) => BAD_PASSWORD,
        _ => DAMAGED,
    };
    (code, e.to_string())
}

fn take_password() -> Result<String, (u32, String)> {
    String::from_utf8(PASSWORD.take()).map_err(|e| {
        e.into_bytes().zeroize();
        (BAD_PASSWORD, "the password is not UTF-8".into())
    })
}

/// Odszyfrowuje `input`; puste hasło znaczy „nie podano”.
#[unsafe(no_mangle)]
pub extern "C" fn decrypt() -> u32 {
    let file = INPUT.take();
    finish(take_password().and_then(|mut password| {
        // Zwykły ZIP albo stary .doc / .xls. Ucięty plik z hasłem ma sygnaturę, ale się nie otwiera,
        // więc idzie dalej i wraca jako uszkodzony.
        let plain = match craft_cfb::CompoundFile::open(&file) {
            Ok(cf) => cf.child(0, "EncryptedPackage").is_none(),
            Err(_) => !craft_cfb::sniff(&file),
        };
        if plain {
            return Err((NOT_ENCRYPTED, "no encrypted package inside".into()));
        }
        let result = craft_offcrypto::decrypt(&file, (!password.is_empty()).then_some(password.as_str()));
        password.zeroize();
        result.map_err(failure)
    }))
}

/// Szyfruje `input` tak jak Office: Agile, AES-256-CBC, SHA-512, 100 000 powtórzeń.
#[unsafe(no_mangle)]
pub extern "C" fn encrypt() -> u32 {
    let mut package = INPUT.take();
    finish(take_password().and_then(|mut password| {
        let result = craft_offcrypto::encrypt(&package, &password);
        password.zeroize();
        package.zeroize();
        result.map_err(failure)
    }))
}

#[link(wasm_import_module = "env")]
unsafe extern "C" {
    /// JS: `crypto.getRandomValues` wprost na pamięci WASM.
    fn random_fill(ptr: *mut u8, len: usize);
}

/// Źródło losowości dla `getrandom` (włącza je `getrandom_backend="custom"` w build.mjs):
/// bez wasm-bindgen, więc bez generowanego kleju JS.
#[unsafe(no_mangle)]
unsafe extern "Rust" fn __getrandom_v03_custom(dest: *mut u8, len: usize) -> Result<(), getrandom::Error> {
    // SAFETY: getrandom daje wskaźnik na `len` zapisywalnych bajtów.
    unsafe { random_fill(dest, len) };
    Ok(())
}
