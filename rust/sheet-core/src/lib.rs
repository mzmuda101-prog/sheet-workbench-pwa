// Sheet Core — silnik przetwarzania plików .xlsx w Rust (kompilowany do WebAssembly).
//
// Podział na moduły (dobra architektura Rust):
//   - `zip_reader`: lekki czytnik archiwów ZIP (Stored + Deflate + ZIP64) oparty na `miniz_oxide`
//   - `formula_shift`: przesuwanie referencji komórkowych dla współdzielonych formuł Excela
//   - `styles`: parser `styles.xml`, `theme1.xml`, formatów liczbowych/datowych i lekki writer JSON
//   - `xlsx_read`: główny strumieniowy parser skoroszytu (`quick-xml`) → 3 płaskie bufory binarne
//   - `wasm_abi`: cienka granica `extern "C"` dla przeglądarki / Web Workera / Node.js

pub mod deflate;
pub mod formula_shift;
pub mod inflate;
pub mod layout_patch;
pub mod styles;
pub mod styles_patch;
pub mod xlsx_patch;
pub mod xlsx_read;
pub mod xml_scan;
pub mod zip_reader;
pub mod zip_writer;

#[cfg(target_arch = "wasm32")]
mod wasm_abi {
    use crate::xlsx_patch::{patch_xlsx, zip_list_json, zip_read_entry, zip_repack};
    use crate::xlsx_read::{parse_xlsx, ParsedWorkbook};
    use std::cell::UnsafeCell;

    struct State {
        input: Vec<u8>,
        req: Vec<u8>,
        output: Vec<u8>,
        parsed: Option<ParsedWorkbook>,
        last_error: Vec<u8>,
    }

    struct GlobalState(UnsafeCell<State>);
    unsafe impl Sync for GlobalState {}

    static STATE: GlobalState = GlobalState(UnsafeCell::new(State {
        input: Vec::new(),
        req: Vec::new(),
        output: Vec::new(),
        parsed: None,
        last_error: Vec::new(),
    }));

    #[inline(always)]
    fn state_mut() -> &'static mut State {
        unsafe { &mut *STATE.0.get() }
    }

    /// Rezerwuje bufor wejściowy na surowe bajty pliku `.xlsx`.
    #[no_mangle]
    pub extern "C" fn wasm_input_ptr(len: usize) -> *mut u8 {
        let s = state_mut();
        s.input.resize(len, 0);
        s.input.as_mut_ptr()
    }

    /// Rezerwuje bufor na żądanie JSON dla operacji zapisu (`wasm_patch_xlsx`).
    #[no_mangle]
    pub extern "C" fn wasm_req_ptr(len: usize) -> *mut u8 {
        let s = state_mut();
        s.req.resize(len, 0);
        s.req.as_mut_ptr()
    }

    /// Parsuje wgrany plik `.xlsx`. Zwraca `1` przy sukcesie, `0` przy błędzie (opis w `wasm_error_*`).
    #[no_mangle]
    pub extern "C" fn wasm_parse_xlsx(len: usize) -> i32 {
        let s = state_mut();
        s.parsed = None;
        s.last_error.clear();
        match parse_xlsx(&s.input[..len]) {
            Ok(p) => {
                s.parsed = Some(p);
                1
            }
            Err(err) => {
                s.last_error = err.into_bytes();
                0
            }
        }
    }

    /// Nanosi edycje (ZIP raw-copy + bajtowy patch `<sheetData>`) na wgrany plik `.xlsx`.
    /// Zwraca `1` przy sukcesie (wynik w `wasm_output_*`), `0` przy błędzie (`wasm_error_*`).
    #[no_mangle]
    pub extern "C" fn wasm_patch_xlsx(input_len: usize, req_len: usize) -> i32 {
        let s = state_mut();
        s.output.clear();
        s.last_error.clear();
        match patch_xlsx(&s.input[..input_len], &s.req[..req_len]) {
            Ok(bytes) => {
                s.output = bytes;
                1
            }
            Err(err) => {
                s.last_error = err.into_bytes();
                0
            }
        }
    }

    /// Zwraca JSON-ową listę nazw wpisów w archiwum ZIP (`wasm_output_*`).
    #[no_mangle]
    pub extern "C" fn wasm_zip_list(input_len: usize) -> i32 {
        let s = state_mut();
        s.output.clear();
        s.last_error.clear();
        match zip_list_json(&s.input[..input_len]) {
            Ok(bytes) => {
                s.output = bytes;
                1
            }
            Err(err) => {
                s.last_error = err.into_bytes();
                0
            }
        }
    }

    /// Odczytuje zdekompresowane bajty jednego wpisu ZIP (ścieżka w `req`).
    /// Zwraca: `1` = znaleziono (dane w `wasm_output_*`), `2` = brak wpisu, `0` = błąd.
    #[no_mangle]
    pub extern "C" fn wasm_zip_read(input_len: usize, path_len: usize) -> i32 {
        let s = state_mut();
        s.output.clear();
        s.last_error.clear();
        let path = match std::str::from_utf8(&s.req[..path_len]) {
            Ok(p) => p,
            Err(_) => {
                s.last_error = b"Niepoprawna sciezka UTF-8".to_vec();
                return 0;
            }
        };
        match zip_read_entry(&s.input[..input_len], path) {
            Ok(Some(bytes)) => {
                s.output = bytes;
                1
            }
            Ok(None) => 2,
            Err(err) => {
                s.last_error = err.into_bytes();
                0
            }
        }
    }

    /// Przepakowuje archiwum ZIP metodą raw-copy (`req` = JSON `{ replace, remove }`).
    #[no_mangle]
    pub extern "C" fn wasm_zip_repack(input_len: usize, req_len: usize) -> i32 {
        let s = state_mut();
        s.output.clear();
        s.last_error.clear();
        match zip_repack(&s.input[..input_len], &s.req[..req_len]) {
            Ok(bytes) => {
                s.output = bytes;
                1
            }
            Err(err) => {
                s.last_error = err.into_bytes();
                0
            }
        }
    }

    /// Zwalnia wewnętrzne bufory po odczytaniu wyniku przez JS (minimalizuje RAM na iOS).
    #[no_mangle]
    pub extern "C" fn wasm_release() {
        let s = state_mut();
        s.parsed = None;
        s.input.clear();
        s.input.shrink_to_fit();
        s.req.clear();
        s.req.shrink_to_fit();
        s.output.clear();
        s.output.shrink_to_fit();
    }

    #[no_mangle]
    pub extern "C" fn wasm_error_ptr() -> *const u8 { state_mut().last_error.as_ptr() }
    #[no_mangle]
    pub extern "C" fn wasm_error_len() -> usize { state_mut().last_error.len() }

    #[no_mangle]
    pub extern "C" fn wasm_output_ptr() -> *const u8 { state_mut().output.as_ptr() }
    #[no_mangle]
    pub extern "C" fn wasm_output_len() -> usize { state_mut().output.len() }

    #[no_mangle]
    pub extern "C" fn wasm_meta_ptr() -> *const u8 {
        state_mut().parsed.as_ref().map(|p| p.meta_json.as_ptr()).unwrap_or(std::ptr::null())
    }
    #[no_mangle]
    pub extern "C" fn wasm_meta_len() -> usize {
        state_mut().parsed.as_ref().map(|p| p.meta_json.len()).unwrap_or(0)
    }

    #[no_mangle]
    pub extern "C" fn wasm_strings_ptr() -> *const u8 {
        state_mut().parsed.as_ref().map(|p| p.strings_buf.as_ptr()).unwrap_or(std::ptr::null())
    }
    #[no_mangle]
    pub extern "C" fn wasm_strings_len() -> usize {
        state_mut().parsed.as_ref().map(|p| p.strings_buf.len()).unwrap_or(0)
    }

    #[no_mangle]
    pub extern "C" fn wasm_shared_offsets_ptr() -> *const u32 {
        state_mut().parsed.as_ref().map(|p| p.shared_offsets.as_ptr()).unwrap_or(std::ptr::null())
    }
    #[no_mangle]
    pub extern "C" fn wasm_shared_offsets_len() -> usize {
        state_mut().parsed.as_ref().map(|p| p.shared_offsets.len()).unwrap_or(0)
    }

    #[no_mangle]
    pub extern "C" fn wasm_cells_ptr() -> *const u8 {
        state_mut().parsed.as_ref().map(|p| p.cells_bin.as_ptr()).unwrap_or(std::ptr::null())
    }
    #[no_mangle]
    pub extern "C" fn wasm_cells_len() -> usize {
        state_mut().parsed.as_ref().map(|p| p.cells_bin.len()).unwrap_or(0)
    }
}

#[cfg(test)]
mod tests {
    use super::xlsx_read::parse_xlsx;
    use std::path::Path;

    #[test]
    fn test_parse_fixture_excel_parity() {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../scripts/fixtures/excel-parity.xlsx");
        if !path.exists() {
            return;
        }
        let bytes = std::fs::read(&path).expect("read fixture");
        let parsed = parse_xlsx(&bytes).expect("parse xlsx");
        let meta = std::str::from_utf8(&parsed.meta_json).expect("utf8 meta");
        assert!(meta.contains("\"Lista\""));
        assert!(meta.contains("\"Przewinięty\""));
        assert!(!parsed.cells_bin.is_empty());
    }

    #[test]
    fn test_parse_stress_workbench() {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../scripts/stress-test-workbench.xlsx");
        if !path.exists() {
            return;
        }
        let bytes = std::fs::read(&path).expect("read stress fixture");
        let parsed = parse_xlsx(&bytes).expect("parse stress xlsx");
        let meta = std::str::from_utf8(&parsed.meta_json).expect("utf8 meta");
        assert!(meta.contains("WideToLong_Kwartaly"));
        assert!(parsed.cells_bin.len() > 100_000);
    }
}
