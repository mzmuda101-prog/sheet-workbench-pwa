//! Produkcyjny wrapper Rust -> WASM wokół `ironcalc_base` (v0.9.1) dla Sheet Workbench.
//!
//! Bez UI, eksportu XLSX i motywów — wyłącznie ładowanie wartości/formuł, obsługa
//! ukrytych wierszy (`SUBTOTAL`), ewaluacja i szybki odczyt wyników (w tym rozlanych
//! tablic 2D) przez prosty binarny/JSON ABI.

use ironcalc_base::expressions::token::Error as IcError;
use ironcalc_base::types::{Cell, FormulaValue, SpillValue};
use ironcalc_base::Model;
use std::cell::UnsafeCell;
use std::fmt::Write as _;

struct State {
    model: Option<Model<'static>>,
    input: Vec<u8>,
    output: Vec<u8>,
    last_error: Vec<u8>,
}

struct GlobalState(UnsafeCell<State>);
unsafe impl Sync for GlobalState {}

static STATE: GlobalState = GlobalState(UnsafeCell::new(State {
    model: None,
    input: Vec::new(),
    output: Vec::new(),
    last_error: Vec::new(),
}));

#[inline(always)]
fn state_mut() -> &'static mut State {
    unsafe { &mut *STATE.0.get() }
}

fn set_err(s: &mut State, msg: impl Into<String>) -> i32 {
    s.last_error = msg.into().into_bytes();
    0
}

fn static_locale(s: &str) -> &'static str {
    match s {
        "en" => "en",
        "es" => "es",
        "fr" => "fr",
        "de" => "de",
        "it" => "it",
        "en-GB" => "en-GB",
        _ => "en",
    }
}

fn static_tz(s: &str) -> &'static str {
    match s {
        "UTC" => "UTC",
        "GMT" => "GMT",
        "Europe/Warsaw" => "Europe/Warsaw",
        "Europe/London" => "Europe/London",
        "Europe/Berlin" => "Europe/Berlin",
        "America/New_York" => "America/New_York",
        _ => Box::leak(s.to_string().into_boxed_str()),
    }
}

fn static_lang(s: &str) -> &'static str {
    match s {
        "en" => "en",
        "de" => "de",
        "fr" => "fr",
        "es" => "es",
        "it" => "it",
        _ => "en",
    }
}

fn json_escape(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                let _ = write!(out, "\\u{:04x}", c as u32);
            }
            c => out.push(c),
        }
    }
    out.push('"');
}

fn write_formula_value_pair(out: &mut String, v: &FormulaValue) {
    match v {
        FormulaValue::Unevaluated => out.push_str("\"z\",null"),
        FormulaValue::Number(n) => {
            if n.is_finite() {
                let _ = write!(out, "\"n\",{:?}", n);
            } else {
                out.push_str("\"e\",\"#NUM!\"");
            }
        }
        FormulaValue::Boolean(b) => {
            out.push_str(if *b { "\"b\",true" } else { "\"b\",false" });
        }
        FormulaValue::Text(s) => {
            out.push_str("\"s\",");
            json_escape(out, s);
        }
        FormulaValue::Error { ei, .. } => {
            out.push_str("\"e\",");
            json_escape(out, &ei.to_string());
        }
    }
}

fn write_spill_value_pair(out: &mut String, v: &SpillValue) {
    match v {
        SpillValue::Number(n) => {
            if n.is_finite() {
                let _ = write!(out, "\"n\",{:?}", n);
            } else {
                out.push_str("\"e\",\"#NUM!\"");
            }
        }
        SpillValue::Boolean(b) => {
            out.push_str(if *b { "\"b\",true" } else { "\"b\",false" });
        }
        SpillValue::Text(s) => {
            out.push_str("\"s\",");
            json_escape(out, s);
        }
        SpillValue::Error(ei) => {
            out.push_str("\"e\",");
            json_escape(out, &ei.to_string());
        }
    }
}

fn parse_error_str(s: &str) -> IcError {
    match s {
        "#NULL!" => IcError::NULL,
        "#DIV/0!" => IcError::DIV,
        "#VALUE!" => IcError::VALUE,
        "#REF!" => IcError::REF,
        "#NAME?" => IcError::NAME,
        "#NUM!" => IcError::NUM,
        "#N/A" => IcError::NA,
        "#SPILL!" => IcError::SPILL,
        "#CALC!" => IcError::CALC,
        "#CIRC!" => IcError::CIRC,
        _ => IcError::ERROR,
    }
}

// ── Eksportowany ABI (C / WASM) ──────────────────────────────────────────────

#[no_mangle]
pub extern "C" fn sf_input_ptr(len: usize) -> *mut u8 {
    let s = state_mut();
    if s.input.len() < len {
        s.input.resize(len, 0);
    }
    s.input.as_mut_ptr()
}

#[no_mangle]
pub extern "C" fn sf_output_ptr() -> *const u8 {
    state_mut().output.as_ptr()
}

#[no_mangle]
pub extern "C" fn sf_output_len() -> usize {
    state_mut().output.len()
}

#[no_mangle]
pub extern "C" fn sf_error_ptr() -> *const u8 {
    state_mut().last_error.as_ptr()
}

#[no_mangle]
pub extern "C" fn sf_error_len() -> usize {
    state_mut().last_error.len()
}

/// Tworzy pusty skoroszyt. W `input[..len]` ciąg `"locale|tz|lang"` (np. `"en|Europe/Warsaw|en"`).
/// Locale `pl`: formuły dalej po angielsku, a liczby w tekście i kody TEXT jak w polskim Excelu (ironcalc-pl.patch).
#[no_mangle]
pub extern "C" fn sf_init(len: usize) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let spec = match std::str::from_utf8(&s.input[..len]) {
        Ok(v) => v.to_string(),
        Err(e) => return set_err(s, format!("UTF-8: {e}")),
    };
    let mut parts = spec.split('|');
    let locale = parts.next().unwrap_or("en");
    ironcalc_base::pl::set_polish_text(locale == "pl");
    let locale = static_locale(locale);
    let tz = static_tz(parts.next().unwrap_or("UTC"));
    let lang = static_lang(parts.next().unwrap_or("en"));
    match Model::new_empty("wb", locale, tz, lang) {
        Ok(m) => {
            s.model = Some(m);
            1
        }
        Err(e) => {
            // Nieznana strefa czasowa przeglądarki -> bezpieczny fallback na UTC.
            match Model::new_empty("wb", locale, "UTC", lang) {
                Ok(m) => {
                    s.model = Some(m);
                    1
                }
                Err(_) => set_err(s, e),
            }
        }
    }
}

/// Resetuje model i zwalnia bufory.
#[no_mangle]
pub extern "C" fn sf_reset() {
    let s = state_mut();
    s.model = None;
    s.input = Vec::new();
    s.output = Vec::new();
    s.last_error = Vec::new();
}

/// Dodaje arkusz o nazwie z `input[..len]`.
#[no_mangle]
pub extern "C" fn sf_add_sheet(len: usize) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let name = match std::str::from_utf8(&s.input[..len]) {
        Ok(v) => v.to_string(),
        Err(e) => return set_err(s, format!("UTF-8: {e}")),
    };
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    match m.add_sheet(&name) {
        Ok(()) => 1,
        Err(e) => set_err(s, e),
    }
}

/// Zmienia nazwę arkusza o indeksie `sheet` na `input[..len]`.
#[no_mangle]
pub extern "C" fn sf_rename_sheet(sheet: u32, len: usize) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let name = match std::str::from_utf8(&s.input[..len]) {
        Ok(v) => v.to_string(),
        Err(e) => return set_err(s, format!("UTF-8: {e}")),
    };
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    match m.rename_sheet_by_index(sheet, &name) {
        Ok(()) => 1,
        Err(e) => set_err(s, e),
    }
}

/// Dodaje nazwę zdefiniowaną: `input[..len]` = `"name\0formula"`, `scope < 0` => globalna.
#[no_mangle]
pub extern "C" fn sf_define_name(scope: i32, len: usize) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let raw = match std::str::from_utf8(&s.input[..len]) {
        Ok(v) => v.to_string(),
        Err(e) => return set_err(s, format!("UTF-8: {e}")),
    };
    let Some((name, formula)) = raw.split_once('\0') else {
        return set_err(s, "Brak separatora \\0 w sf_define_name");
    };
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    let sc = if scope < 0 { None } else { Some(scope as u32) };
    match m.new_defined_name(name, sc, formula) {
        Ok(()) => 1,
        Err(e) => set_err(s, e),
    }
}

/// Ustawia widoczność wiersza (1-based `row`) dla funkcji `SUBTOTAL`.
#[no_mangle]
pub extern "C" fn sf_set_row_hidden(sheet: u32, row: i32, hidden: i32) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    match m.set_row_hidden(sheet, row, hidden != 0) {
        Ok(()) => 1,
        Err(e) => set_err(s, e),
    }
}

/// Szybkie ładowanie wsadowe z binarnego bufora `input[..len]`.
/// Format rekordów (little-endian, wiersze/kolumny 1-based):
///   tag 1 (number):     u16 sheet, i32 row, i32 col, f64 val
///   tag 2 (text):       u16 sheet, i32 row, i32 col, u32 slen, [u8; slen]
///   tag 3 (bool):       u16 sheet, i32 row, i32 col, u8 val
///   tag 4 (formula):    u16 sheet, i32 row, i32 col, u32 slen, [u8; slen]
///   tag 6 (clear):      u16 sheet, i32 row, i32 col
///   tag 7 (error):      u16 sheet, i32 row, i32 col, u32 slen, [u8; slen]
///   tag 8 (dense num):  u16 sheet, i32 row, i32 col_start, u32 count, [f64; count]
///   tag 9 (row hidden): u16 sheet, i32 row, i32 _unused, u8 hidden
#[no_mangle]
pub extern "C" fn sf_load_batch(len: usize) -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let buf = s.input[..len].to_vec();
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    let mut pos = 0usize;
    while pos < buf.len() {
        let tag = buf[pos];
        pos += 1;
        if pos + 10 > buf.len() {
            return set_err(s, "Obcięty nagłówek rekordu");
        }
        let sheet = u16::from_le_bytes([buf[pos], buf[pos + 1]]) as u32;
        let row = i32::from_le_bytes([buf[pos + 2], buf[pos + 3], buf[pos + 4], buf[pos + 5]]);
        let col = i32::from_le_bytes([buf[pos + 6], buf[pos + 7], buf[pos + 8], buf[pos + 9]]);
        pos += 10;

        match tag {
            1 => {
                if pos + 8 > buf.len() {
                    return set_err(s, "Obcięta liczba");
                }
                let v = f64::from_le_bytes(buf[pos..pos + 8].try_into().unwrap());
                pos += 8;
                if let Err(e) = m.update_cell_with_number(sheet, row, col, v) {
                    return set_err(s, e);
                }
            }
            2 | 4 | 7 => {
                if pos + 4 > buf.len() {
                    return set_err(s, "Obcięta długość tekstu");
                }
                let slen = u32::from_le_bytes(buf[pos..pos + 4].try_into().unwrap()) as usize;
                pos += 4;
                if pos + slen > buf.len() {
                    return set_err(s, "Obcięty tekst");
                }
                let txt = match std::str::from_utf8(&buf[pos..pos + slen]) {
                    Ok(t) => t,
                    Err(e) => return set_err(s, format!("UTF-8: {e}")),
                };
                pos += slen;
                let res = match tag {
                    2 => m.update_cell_with_text(sheet, row, col, txt),
                    4 => m.update_cell_with_formula(sheet, row, col, txt.to_string()),
                    7 => match m.workbook.worksheet_mut(sheet) {
                        Ok(ws) => {
                            ws.sheet_data
                                .set_cell(row, col, Cell::new_error(parse_error_str(txt), 0));
                            Ok(())
                        }
                        Err(e) => Err(e),
                    },
                    _ => unreachable!(),
                };
                if let Err(e) = res {
                    return set_err(s, e);
                }
            }
            3 => {
                if pos + 1 > buf.len() {
                    return set_err(s, "Obcięty bool");
                }
                let b = buf[pos] != 0;
                pos += 1;
                if let Err(e) = m.update_cell_with_bool(sheet, row, col, b) {
                    return set_err(s, e);
                }
            }
            6 => match m.workbook.worksheet_mut(sheet) {
                Ok(ws) => {
                    ws.sheet_data.remove_cell(row, col);
                }
                Err(e) => return set_err(s, e),
            },
            8 => {
                if pos + 4 > buf.len() {
                    return set_err(s, "Obcięty licznik dense row");
                }
                let count = u32::from_le_bytes(buf[pos..pos + 4].try_into().unwrap()) as usize;
                pos += 4;
                let bytes_needed = count * 8;
                if pos + bytes_needed > buf.len() {
                    return set_err(s, "Obcięte dane dense row");
                }
                let mut cells = Vec::with_capacity(count);
                for i in 0..count {
                    let off = pos + i * 8;
                    let v = f64::from_le_bytes(buf[off..off + 8].try_into().unwrap());
                    cells.push((col + i as i32, Cell::new_number(v, 0)));
                }
                pos += bytes_needed;
                match m.workbook.worksheet_mut(sheet) {
                    Ok(ws) => ws.sheet_data.set_row(row, cells),
                    Err(e) => return set_err(s, e),
                }
            }
            9 => {
                if pos + 1 > buf.len() {
                    return set_err(s, "Obcięta flaga row_hidden");
                }
                let hidden = buf[pos] != 0;
                pos += 1;
                if let Err(e) = m.set_row_hidden(sheet, row, hidden) {
                    return set_err(s, e);
                }
            }
            _ => return set_err(s, format!("Nieznany tag batch: {tag}")),
        }
    }
    1
}

/// Przelicza cały skoroszyt.
#[no_mangle]
pub extern "C" fn sf_evaluate() -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let Some(m) = s.model.as_mut() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    m.evaluate();
    1
}

/// Zwraca wszystkie wyniki formuł oraz komórek rozlanych jako zwartą tablicę JSON (indeksy 0-based):
///   - zwykła formuła:   [sheet, row0, col0, t, v]
///   - kotwica rozlania: [sheet, row0, col0, t, v, spillRows, spillCols]
///   - komórka rozlana:  [sheet, row0, col0, t, v, -1, anchorRow0, anchorCol0]
#[no_mangle]
pub extern "C" fn sf_get_results_json() -> i32 {
    let s = state_mut();
    s.last_error.clear();
    let Some(m) = s.model.as_ref() else {
        return set_err(s, "Model nie zainicjalizowany");
    };
    let mut out = String::with_capacity(4096);
    out.push('[');
    let mut first = true;
    for (sheet_idx, ws) in m.workbook.worksheets.iter().enumerate() {
        for (row, col, cell) in ws.sheet_data.cells() {
            match cell.as_ref() {
                Cell::CellFormula { v, .. } => {
                    if !first {
                        out.push(',');
                    }
                    first = false;
                    let _ = write!(out, "[{},{},{},", sheet_idx, row - 1, col - 1);
                    write_formula_value_pair(&mut out, v);
                    out.push(']');
                }
                Cell::ArrayFormula { v, r, .. } => {
                    if !first {
                        out.push(',');
                    }
                    first = false;
                    let _ = write!(out, "[{},{},{},", sheet_idx, row - 1, col - 1);
                    write_formula_value_pair(&mut out, v);
                    if r.0 > 1 || r.1 > 1 {
                        // Uwaga: w ironcalc_base `ArrayFormula.r` to `(cols, rows)` (szerokość, wysokość) ->
                        // w ABI emitujemy standardowo `(spillRows, spillCols)`.
                        let _ = write!(out, ",{},{}]", r.1, r.0);
                    } else {
                        out.push(']');
                    }
                }
                Cell::SpillCell { v, a, .. } => {
                    if !first {
                        out.push(',');
                    }
                    first = false;
                    let _ = write!(out, "[{},{},{},", sheet_idx, row - 1, col - 1);
                    write_spill_value_pair(&mut out, v);
                    let _ = write!(out, ",-1,{},{}]", a.0 - 1, a.1 - 1);
                }
                _ => {}
            }
        }
    }
    out.push(']');
    s.output = out.into_bytes();
    1
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::{Mutex, MutexGuard};

    // Silnik ma jeden stan globalny, a testy Rusta idą w kilku wątkach: bez kolejki psuły sobie nawzajem dane.
    static ONE_AT_A_TIME: Mutex<()> = Mutex::new(());
    fn alone() -> MutexGuard<'static, ()> {
        ONE_AT_A_TIME.lock().unwrap_or_else(|e| e.into_inner())
    }

    fn write_in(bytes: &[u8]) -> usize {
        let ptr = sf_input_ptr(bytes.len());
        unsafe {
            std::ptr::copy_nonoverlapping(bytes.as_ptr(), ptr, bytes.len());
        }
        bytes.len()
    }

    fn read_out() -> String {
        let len = sf_output_len();
        let ptr = sf_output_ptr();
        let slice = unsafe { std::slice::from_raw_parts(ptr, len) };
        String::from_utf8_lossy(slice).into_owned()
    }

    fn push_hdr(buf: &mut Vec<u8>, tag: u8, sheet: u16, row: i32, col: i32) {
        buf.push(tag);
        buf.extend_from_slice(&sheet.to_le_bytes());
        buf.extend_from_slice(&row.to_le_bytes());
        buf.extend_from_slice(&col.to_le_bytes());
    }

    fn push_num(buf: &mut Vec<u8>, sheet: u16, row: i32, col: i32, val: f64) {
        push_hdr(buf, 1, sheet, row, col);
        buf.extend_from_slice(&val.to_le_bytes());
    }

    fn push_text(buf: &mut Vec<u8>, sheet: u16, row: i32, col: i32, txt: &str) {
        push_hdr(buf, 2, sheet, row, col);
        let b = txt.as_bytes();
        buf.extend_from_slice(&(b.len() as u32).to_le_bytes());
        buf.extend_from_slice(b);
    }

    fn push_formula(buf: &mut Vec<u8>, sheet: u16, row: i32, col: i32, f: &str) {
        push_hdr(buf, 4, sheet, row, col);
        let b = f.as_bytes();
        buf.extend_from_slice(&(b.len() as u32).to_le_bytes());
        buf.extend_from_slice(b);
    }

    fn push_row_hidden(buf: &mut Vec<u8>, sheet: u16, row: i32, hidden: bool) {
        push_hdr(buf, 9, sheet, row, 1);
        buf.push(if hidden { 1 } else { 0 });
    }

    #[test]
    fn evaluates_financial_365_dynamic_refs_spill_and_hidden_rows() {
        let _guard = alone();
        sf_reset();
        assert_eq!(sf_init(write_in(b"en|UTC|en")), 1);
        assert_eq!(sf_rename_sheet(0, write_in(b"Dane")), 1);

        let mut batch = Vec::new();
        // Cashflows & dates for XIRR (2025-01-01 = 45658, 2026-01-01 = 46023)
        push_num(&mut batch, 0, 1, 1, 45658.0); // A1
        push_num(&mut batch, 0, 2, 1, 46023.0); // A2
        push_num(&mut batch, 0, 1, 2, -1000.0); // B1
        push_num(&mut batch, 0, 2, 2, 1100.0); // B2
        push_num(&mut batch, 0, 3, 2, 50.0); // B3 (hidden)
        push_text(&mut batch, 0, 1, 3, "ABC-123-XYZ"); // C1
        push_row_hidden(&mut batch, 0, 3, true);

        // Formulas
        push_formula(&mut batch, 0, 1, 4, "=XIRR(B1:B2,A1:A2)"); // D1 -> ~0.10
        push_formula(&mut batch, 0, 2, 4, "=LAMBDA(a,b,a+b)(3,4)"); // D2 -> 7
        push_formula(&mut batch, 0, 3, 4, "=LET(x,10,y,20,x*y)"); // D3 -> 200
        push_formula(&mut batch, 0, 4, 4, "=REGEXEXTRACT(C1,\"[0-9]+\")"); // D4 -> "123"
        push_formula(&mut batch, 0, 5, 4, "=INDIRECT(\"B2\")"); // D5 -> 1100
        push_formula(&mut batch, 0, 6, 4, "=SUBTOTAL(109,B2:B3)"); // D6 -> 1100 (B3 hidden)
        push_formula(&mut batch, 0, 1, 6, "=VSTACK({1,2},{3,4})"); // F1:G2 spill
        push_formula(&mut batch, 0, 1, 8, "=BYROW({10,5;20,7;30,9},LAMBDA(r,SUM(r)))"); // H1:H3 (3x1)
        push_formula(&mut batch, 0, 1, 10, "=HSTACK(1,2,3)"); // J1:L1 (1x3)
        push_formula(&mut batch, 0, 7, 4, "=LET(x,10,f,LAMBDA(a,b,a+b),f(x,5))"); // D7

        assert_eq!(sf_load_batch(write_in(&batch)), 1);
        assert_eq!(sf_evaluate(), 1);
        assert_eq!(sf_get_results_json(), 1);
        let out = read_out();

        assert!(out.contains("[0,1,3,\"n\",7.0]"), "LAMBDA: {out}");
        assert!(out.contains("[0,2,3,\"n\",200.0]"), "LET: {out}");
        assert!(out.contains("[0,3,3,\"s\",\"123\"]"), "REGEXEXTRACT: {out}");
        assert!(out.contains("[0,4,3,\"n\",1100.0]"), "INDIRECT: {out}");
        assert!(out.contains("[0,5,3,\"n\",1100.0]"), "SUBTOTAL(109): {out}");
        assert!(out.contains("[0,6,3,\"n\",15.0]"), "LET+LAMBDA call: {out}");
        // Verify VSTACK (2x2), BYROW (3x1), HSTACK (1x3) anchors (rows, cols) and spill cells
        assert!(out.contains("[0,0,5,\"n\",1.0,2,2]"), "VSTACK anchor F1: {out}");
        assert!(out.contains("[0,1,6,\"n\",4.0,-1,0,5]"), "VSTACK spill G2: {out}");
        assert!(out.contains("[0,0,7,\"n\",15.0,3,1]"), "BYROW anchor H1 (3x1): {out}");
        assert!(out.contains("[0,2,7,\"n\",39.0,-1,0,7]"), "BYROW spill H3: {out}");
        assert!(out.contains("[0,0,9,\"n\",1.0,1,3]"), "HSTACK anchor J1 (1x3): {out}");
        assert!(out.contains("[0,0,11,\"n\",3.0,-1,0,9]"), "HSTACK spill L1: {out}");
        // Verify XIRR ~ 0.1
        assert!(out.contains("[0,0,3,\"n\",0.0999999"), "XIRR D1: {out}");

        sf_reset();
    }

    fn read_err() -> String {
        let len = sf_error_len();
        let ptr = sf_error_ptr();
        let slice = unsafe { std::slice::from_raw_parts(ptr, len) };
        String::from_utf8_lossy(slice).into_owned()
    }

    #[test]
    fn defined_names_work_without_leading_equals() {
        let _guard = alone();
        sf_reset();
        assert_eq!(sf_init(write_in(b"en|UTC|en")), 1);
        assert_eq!(sf_rename_sheet(0, write_in(b"Dane")), 1);
        assert_eq!(sf_add_sheet(write_in(b"Inny")), 1);

        // ironcalc_base przyjmuje nazwy zakresowe bez początkowego "="
        assert_eq!(sf_define_name(-1, write_in(b"Lista\0Dane!$A$2:$A$4")), 1, "err={}", read_err());
        assert_eq!(sf_define_name(0, write_in(b"Lokalna\0Dane!$A$2")), 1, "err={}", read_err());
        assert_eq!(sf_define_name(-1, write_in(b"ZlaNazwa\0=Dane!$A$2:$A$4")), 0);

        let mut batch = Vec::new();
        push_num(&mut batch, 0, 2, 1, 10.0);
        push_num(&mut batch, 0, 3, 1, 20.0);
        push_num(&mut batch, 0, 4, 1, 30.0);
        push_formula(&mut batch, 0, 2, 2, "=SUM(Lista)");
        push_formula(&mut batch, 0, 4, 2, "=Lokalna+5");
        push_formula(&mut batch, 1, 1, 1, "=SUM(Lista)");
        assert_eq!(sf_load_batch(write_in(&batch)), 1);
        assert_eq!(sf_evaluate(), 1);
        assert_eq!(sf_get_results_json(), 1);
        let out = read_out();
        assert!(out.contains("[0,1,1,\"n\",60.0]"), "SUM(Lista): {out}");
        assert!(out.contains("[0,3,1,\"n\",15.0]"), "Lokalna+5: {out}");
        assert!(out.contains("[1,0,0,\"n\",60.0]"), "Inny!SUM(Lista): {out}");

        sf_reset();
    }

    /// Wyniki formuł z kolumny B (A1 = 1,125, A2 = tekst "1,125") jako JSON komórek.
    fn results(locale: &str, formulas: &[&str]) -> Vec<String> {
        sf_reset();
        assert_eq!(sf_init(write_in(format!("{locale}|UTC|en").as_bytes())), 1);
        let mut batch = Vec::new();
        push_num(&mut batch, 0, 1, 1, 1.125);
        push_text(&mut batch, 0, 2, 1, "1,125");
        for (i, f) in formulas.iter().enumerate() {
            push_formula(&mut batch, 0, i as i32 + 1, 2, f);
        }
        assert_eq!(sf_load_batch(write_in(&batch)), 1);
        assert_eq!(sf_evaluate(), 1);
        assert_eq!(sf_get_results_json(), 1);
        let out = read_out();
        sf_reset();
        let cell = |i: usize| {
            let start = format!("[0,{i},1,");
            let from = out.find(&start).unwrap_or_else(|| panic!("brak wiersza {i}: {out}")) + start.len();
            out[from..].split(']').next().unwrap_or("").to_string()
        };
        (0..formulas.len()).map(cell).collect()
    }

    // Kolumny: formuła, wynik po polsku (wyrocznia: Excel 16 PL, 2026-12-30), wynik po angielsku (IronCalc bez poprawki).
    #[test]
    fn numbers_in_text_follow_the_language() {
        let _guard = alone();
        let cases = [
            ("=\"Kwota: \"&A1", "\"s\",\"Kwota: 1,125\"", "\"s\",\"Kwota: 1.125\""),
            ("=CONCAT(A1,\"|\",2.5)", "\"s\",\"1,125|2,5\"", "\"s\",\"1.125|2.5\""),
            ("=TEXTJOIN(\";\",TRUE,A1,2.5)", "\"s\",\"1,125;2,5\"", "\"s\",\"1.125;2.5\""),
            ("=VALUE(\"1,125\")", "\"n\",1.125", "\"n\",1125.0"),
            ("=VALUE(\"1.125\")", "\"e\",\"#VALUE!\"", "\"n\",1.125"),
            ("=\"2,5\"+1", "\"n\",3.5", "\"e\",\"#VALUE!\""),
            ("=A2*10", "\"n\",11.25", "\"n\",11250.0"),
            ("=COUNTIF(A1:A2,\"1,125\")", "\"n\",2.0", "\"n\",1.0"),
            ("=LET(x,TEXT(1.005,\"0,00\"),x)", "\"s\",\"1,01\"", "\"s\",\"001\""),
            ("=LET(x,TEXT(A1,\"0,000\"),x*10)", "\"n\",11.25", "\"n\",10.0"),
            ("=TEXT(1234567.891,\"# ##0,00 zł\")", "\"s\",\"1\u{a0}234\u{a0}567,89 zł\"", ""),
            ("=TEXT(1234567.891,\"#,##0.00\")", "\"e\",\"#VALUE!\"", "\"s\",\"1,234,567.89\""),
            ("=TEXT(45731.52083,\"dddd, d mmmm rrrr gg:mm\")", "\"s\",\"sobota, 15 marzec 2025 12:30\"", ""),
            ("=TEXT(45731,\"yyyy-mm-dd\")", "\"s\",\"yyyy-03-15\"", "\"s\",\"2025-03-15\""),
            ("=TRUE&\"\"", "\"s\",\"PRAWDA\"", "\"s\",\"TRUE\""),
            ("=\"a\"&1/0", "\"e\",\"#DIV/0!\"", "\"e\",\"#DIV/0!\""),
            ("=CONCAT(TRUE,\"|\",FALSE)", "\"s\",\"PRAWDA|FAŁSZ\"", "\"s\",\"TRUE|FALSE\""),
            ("=ISTEXT(TEXT(TRUE,\"0\"))", "\"b\",true", "\"b\",false"),
            ("=UNICODE(TRUE)", "\"n\",80.0", "\"n\",84.0"),
            ("=BETA.DIST(0.5,2,3,\"PRAWDA\")", "\"n\",0.687", "\"e\",\"#VALUE!\""),
            ("=IFERROR(TEXTJOIN(\"; \",TRUE,TEXT(A1:A2,\"0,00\")),\"brak\")", "\"s\",\"1,13; 1,13\"", ""),
            ("=IFERROR(TEXTJOIN(\"; \",TRUE,TEXT(A1:A2,\"0.000\")),\"brak\")", "\"s\",\"brak\"", "\"s\",\"1.125; 1,125\""),
            ("=CONCAT({1.5,TRUE,\"x\"})", "\"s\",\"1,5PRAWDAx\"", "\"s\",\"1.5TRUEx\""),
            ("=TEXTJOIN(\"|\",TRUE,IF({1,0,2}>0,\"a\",\"\"))", "\"s\",\"a|a\"", "\"s\",\"a|a\""),
            ("=TEXTJOIN(\"|\",FALSE,IF({1,0,2}>0,\"a\",\"\"))", "\"s\",\"a||a\"", "\"s\",\"a||a\""),
            ("=CONCAT(1/{1,0})", "\"e\",\"#DIV/0!\"", "\"e\",\"#DIV/0!\""),
            ("=TEXT(2000000,\"gg:mm:ss,00000000\")", "\"e\",\"#VALUE!\"", ""),
            ("=TEXT(0.5,\"gg:mm:ss,000\")", "\"s\",\"12:00:00,000\"", ""),
            ("=TEXT(-0.0000001,\"rrrr-mm-dd\")", "\"e\",\"#VALUE!\"", ""),
            ("=TEXT(2.5,\"[>=1]d \"\"dni\"\" gg:mm;gg:mm\")", "\"s\",\"2 dni 12:00\"", ""),
            ("=TEXT(0.5,\"[>=1]d \"\"dni\"\" gg:mm;gg:mm\")", "\"s\",\"12:00\"", ""),
            ("=TEXT(100,\"[>45000]rrrr-mm-dd;0\")", "\"s\",\"100\"", ""),
            ("=TEXT(45731,\"[>=50000]rrrr;0\")", "\"s\",\"45731\"", ""),
            ("=TEXT(45731,\"\"\"standardowy\"\" rrrr-mm-dd\")", "\"s\",\"standardowy 2025-03-15\"", ""),
            ("=TEXT(123,\"[Red]Standardowy\")", "\"e\",\"#VALUE!\"", ""),
            ("=TEXT(123,\"[Czerwony]Standardowy\")", "\"s\",\"123\"", ""),
            ("=TEXT(123,\"Standardowy PLN\")", "\"e\",\"#VALUE!\"", ""),
            ("=TEXT(123,\"Standardowy zł\")", "\"s\",\"123 zł\"", ""),
            ("=TEXT(45731,\"[$-F800]\")", "\"s\",\"sobota, 15 marzec 2025\"", ""),
            ("=TEXT(45731.5,\"[$-F400]\")", "\"s\",\"12:00:00\"", ""),
            ("=LEN(FIXED(1,127))", "\"n\",129.0", "\"n\",129.0"),
            ("=FIXED(1,128)", "\"e\",\"#VALUE!\"", "\"e\",\"#VALUE!\""),
            ("=FIXED(1,10000000)", "\"e\",\"#VALUE!\"", "\"e\",\"#VALUE!\""),
            ("=DOLLAR(1,10000000)", "\"e\",\"#VALUE!\"", "\"e\",\"#VALUE!\""),
            ("=FIXED(1,-2147483648)", "\"s\",\"0\"", "\"s\",\"0\""),
            ("=TIMEVALUE(\"12:30:15,5\")", "\"n\",0.5210127", ""),
            ("=TIMEVALUE(\"15.03.2025 12:30\")", "\"n\",0.5208333", ""),
            ("=TIMEVALUE(\"12:30 smieci\")", "\"e\",\"#VALUE!\"", "\"e\",\"#VALUE!\""),
            ("=DATEVALUE(\"15.03.2025 smieci\")", "\"e\",\"#VALUE!\"", ""),
            ("=DATEVALUE(\"15.03.2025 25:00\")", "\"n\",45732.0", ""),
            ("=(-1*0)&\"\"", "\"s\",\"0\"", ""),
            ("=VALUE(\"(100%)\")", "\"n\",-1.0", ""),
            ("=VALUE(\"(5) zł\")", "\"n\",-5.0", ""),
            ("=VALUE(\"zł € 100 € zł\")", "\"e\",\"#VALUE!\"", ""),
            ("=VALUE(\"100 zł%\")", "\"e\",\"#VALUE!\"", ""),
        ];
        let formulas = cases.map(|c| c.0);
        // Na przemian, bo przełącznik języka jest wspólny dla modeli
        for locale in ["pl", "en", "pl", "en"] {
            for (got, (formula, pl, en)) in results(locale, &formulas).iter().zip(cases) {
                let want = if locale == "pl" { pl } else { en };
                assert!(want.is_empty() || got.starts_with(want), "{locale} {formula}: {got}, ma być {want}");
            }
        }
    }
}
