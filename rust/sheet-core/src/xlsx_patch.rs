// Bajtowy patcher plików .xlsx w czystym Rust (zero regexów, zero zależności z crates.io).
//
// Kluczowe zalety względem dotychczasowego `app/xlsx-patch.js`:
//   1. Brak `CELL_BLOCK_RE`: jednoprzebiegowy skaner bajtowy `<sheetData>` — odporny na
//      samozamykające `<c/>` i `<row/>`, prefiksy przestrzeni nazw (`<x:sheetData>`),
//      dowolną kolejność atrybutów (`<c s="1" r="A1">`) oraz emoji UTF-8.
//   2. Liniowe wstawianie nowych komórek i wierszy O(N + M log M) zamiast O(N * M).
//   3. Współdzielone formuły (`t="shared"`) od-dzielane w tym samym przebiegu bez podwójnego
//      kodowania encji XML (`&amp;amp;`).
//   4. Niezmienione fragmenty arkusza (poza `<sheetData>` oraz nietknięte komórki) i niezmienione
//      pliki archiwum ZIP są kopiowane bajt-w-bajt (raw-copy).
//
// Architektura celowo rozszerzalna: wejściowy JSON przyjmuje opcjonalne `extraFiles` / `removeFiles`,
// dzięki czemu w kolejnych krokach łatwo dołożyć formatowanie stylów, notatki VML, layout lub grow.

use std::collections::{BTreeMap, HashMap};

use crate::layout_patch::{patch_cols_xml, write_row_open_with_ht};
use crate::styles_patch::{BorderDelta, BorderEdgeDelta, FmtDelta, StyleWriter};
use crate::xml_scan::{attr_raw, attr_str, local_name, unescape_xml, RawAttrIter, XmlEvent, XmlScanner};
use crate::zip_reader::ZipArchive;
use crate::zip_writer::ZipPatcher;

const FILE_ERROR_CODES: [&str; 7] = [
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
];

// ============================================================================
// 1. Lekki parser JSON dla żądania patcha (zero serde_json / crates.io)
// ============================================================================

#[derive(Debug, Clone)]
enum JsonVal {
    Null,
    Bool(bool),
    Num(f64),
    Str(String),
    Arr(Vec<JsonVal>),
    Obj(Vec<(String, JsonVal)>),
}

impl JsonVal {
    fn as_obj(&self) -> Option<&[(String, JsonVal)]> {
        match self {
            JsonVal::Obj(v) => Some(v),
            _ => None,
        }
    }

    fn get(&self, key: &str) -> Option<&JsonVal> {
        self.as_obj()?
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v)
    }

    fn as_str(&self) -> Option<&str> {
        match self {
            JsonVal::Str(s) => Some(s.as_str()),
            _ => None,
        }
    }

    fn as_f64(&self) -> Option<f64> {
        match self {
            JsonVal::Num(n) => Some(*n),
            _ => None,
        }
    }

    fn as_bool(&self) -> Option<bool> {
        match self {
            JsonVal::Bool(b) => Some(*b),
            _ => None,
        }
    }
}

struct JsonParser<'a> {
    b: &'a [u8],
    p: usize,
}

impl<'a> JsonParser<'a> {
    fn new(s: &'a [u8]) -> Self {
        Self { b: s, p: 0 }
    }

    fn skip_ws(&mut self) {
        while self.p < self.b.len() && matches!(self.b[self.p], b' ' | b'\t' | b'\r' | b'\n') {
            self.p += 1;
        }
    }

    fn parse_val(&mut self) -> Result<JsonVal, String> {
        self.skip_ws();
        if self.p >= self.b.len() {
            return Err("Nieoczekiwany koniec JSON".into());
        }
        match self.b[self.p] {
            b'{' => self.parse_obj(),
            b'[' => self.parse_arr(),
            b'"' => self.parse_str().map(JsonVal::Str),
            b't' => {
                if self.b[self.p..].starts_with(b"true") {
                    self.p += 4;
                    Ok(JsonVal::Bool(true))
                } else {
                    Err("Niepoprawny token JSON (true)".into())
                }
            }
            b'f' => {
                if self.b[self.p..].starts_with(b"false") {
                    self.p += 5;
                    Ok(JsonVal::Bool(false))
                } else {
                    Err("Niepoprawny token JSON (false)".into())
                }
            }
            b'n' => {
                if self.b[self.p..].starts_with(b"null") {
                    self.p += 4;
                    Ok(JsonVal::Null)
                } else {
                    Err("Niepoprawny token JSON (null)".into())
                }
            }
            b'-' | b'0'..=b'9' => self.parse_num(),
            c => Err(format!("Nieoczekiwany znak w JSON: {}", c as char)),
        }
    }

    fn parse_obj(&mut self) -> Result<JsonVal, String> {
        self.p += 1; // '{'
        let mut out = Vec::new();
        loop {
            self.skip_ws();
            if self.p >= self.b.len() {
                return Err("Niezamknięty obiekt JSON".into());
            }
            if self.b[self.p] == b'}' {
                self.p += 1;
                return Ok(JsonVal::Obj(out));
            }
            if !out.is_empty() {
                if self.b[self.p] != b',' {
                    return Err("Oczekiwano ',' w obiekcie JSON".into());
                }
                self.p += 1;
                self.skip_ws();
            }
            let key = self.parse_str()?;
            self.skip_ws();
            if self.p >= self.b.len() || self.b[self.p] != b':' {
                return Err("Oczekiwano ':' w obiekcie JSON".into());
            }
            self.p += 1;
            let val = self.parse_val()?;
            out.push((key, val));
        }
    }

    fn parse_arr(&mut self) -> Result<JsonVal, String> {
        self.p += 1; // '['
        let mut out = Vec::new();
        loop {
            self.skip_ws();
            if self.p >= self.b.len() {
                return Err("Niezamknięta tablica JSON".into());
            }
            if self.b[self.p] == b']' {
                self.p += 1;
                return Ok(JsonVal::Arr(out));
            }
            if !out.is_empty() {
                if self.b[self.p] != b',' {
                    return Err("Oczekiwano ',' w tablicy JSON".into());
                }
                self.p += 1;
            }
            out.push(self.parse_val()?);
        }
    }

    fn parse_hex4(&mut self) -> Result<u16, String> {
        if self.p + 4 > self.b.len() {
            return Err("Obcięta sekwencja \\uXXXX w JSON".into());
        }
        let s = std::str::from_utf8(&self.b[self.p..self.p + 4])
            .map_err(|_| "Niepoprawny UTF-8 w \\uXXXX".to_string())?;
        self.p += 4;
        u16::from_str_radix(s, 16).map_err(|_| "Niepoprawny kod szesnastkowy \\uXXXX".to_string())
    }

    fn parse_str(&mut self) -> Result<String, String> {
        if self.p >= self.b.len() || self.b[self.p] != b'"' {
            return Err("Oczekiwano '\"' w JSON".into());
        }
        self.p += 1;
        let mut out = String::new();
        let mut start = self.p;
        while self.p < self.b.len() {
            let c = self.b[self.p];
            if c == b'"' {
                if self.p > start {
                    out.push_str(
                        std::str::from_utf8(&self.b[start..self.p])
                            .map_err(|_| "Niepoprawny UTF-8 w łańcuchu JSON".to_string())?,
                    );
                }
                self.p += 1;
                return Ok(out);
            }
            if c == b'\\' {
                if self.p > start {
                    out.push_str(
                        std::str::from_utf8(&self.b[start..self.p])
                            .map_err(|_| "Niepoprawny UTF-8 w łańcuchu JSON".to_string())?,
                    );
                }
                self.p += 1;
                if self.p >= self.b.len() {
                    return Err("Obcięty znak ucieczki w JSON".into());
                }
                match self.b[self.p] {
                    b'"' => { out.push('"'); self.p += 1; }
                    b'\\' => { out.push('\\'); self.p += 1; }
                    b'/' => { out.push('/'); self.p += 1; }
                    b'b' => { out.push('\u{0008}'); self.p += 1; }
                    b'f' => { out.push('\u{000C}'); self.p += 1; }
                    b'n' => { out.push('\n'); self.p += 1; }
                    b'r' => { out.push('\r'); self.p += 1; }
                    b't' => { out.push('\t'); self.p += 1; }
                    b'u' => {
                        self.p += 1;
                        let u1 = self.parse_hex4()?;
                        if (0xD800..=0xDBFF).contains(&u1) {
                            // Para surogatów UTF-16 (np. emoji) -> łączymy w jeden znak Unicode;
                            // samotny wysoki surogat pomijamy (jak sanitizeXmlText).
                            if self.p + 2 <= self.b.len()
                                && self.b[self.p] == b'\\'
                                && self.b[self.p + 1] == b'u'
                            {
                                let save = self.p;
                                self.p += 2;
                                let u2 = self.parse_hex4()?;
                                if (0xDC00..=0xDFFF).contains(&u2) {
                                    let cp = 0x10000
                                        + (((u1 as u32 - 0xD800) << 10) | (u2 as u32 - 0xDC00));
                                    if let Some(ch) = char::from_u32(cp) {
                                        out.push(ch);
                                    }
                                } else {
                                    self.p = save;
                                }
                            }
                        } else if (0xDC00..=0xDFFF).contains(&u1) {
                            // Samotny niski surogat — pomijamy (niedozwolony w XML 1.0)
                        } else if let Some(ch) = char::from_u32(u1 as u32) {
                            out.push(ch);
                        }
                    }
                    other => return Err(format!("Nieznana sekwencja ucieczki \\{}", other as char)),
                }
                start = self.p;
                continue;
            }
            self.p += 1;
        }
        Err("Niezamknięty łańcuch JSON".into())
    }

    fn parse_num(&mut self) -> Result<JsonVal, String> {
        let start = self.p;
        if self.b[self.p] == b'-' {
            self.p += 1;
        }
        while self.p < self.b.len()
            && matches!(self.b[self.p], b'0'..=b'9' | b'.' | b'e' | b'E' | b'+' | b'-')
        {
            self.p += 1;
        }
        let s = std::str::from_utf8(&self.b[start..self.p])
            .map_err(|_| "Niepoprawna liczba JSON".to_string())?;
        let n: f64 = s.parse().map_err(|_| format!("Niepoprawna liczba JSON: {s}"))?;
        Ok(JsonVal::Num(n))
    }
}

// ============================================================================
// 2. Modele edycji komórki i pomocniki XML / adresów
// ============================================================================

#[derive(Debug, Clone)]
pub enum CellValue {
    None,
    Num(f64),
    Bool(bool),
    Str(String),
}

#[derive(Debug, Clone)]
pub enum CellEdit {
    /// Wyczyść zawartość (`payload === null` lub `payload.clear`): styl `s=` zostaje,
    /// opcjonalnie z nową deltą formatu `fmt` („wyczyść + format”).
    Clear { fmt: Option<FmtDelta> },
    /// Sama zmiana formatu (`fmt` bez pola `t`/`f`/`clear`): zmienia tylko `s=` na komórce.
    FormatOnly { fmt: FmtDelta, xf: Option<u32> },
    /// Sam styl dla nowej pustej komórki (`payload.xf` bez pola `t`, np. `row-grow.js`).
    StyleOnly { xf: u32 },
    /// Wartość lub formuła do zapisania (z opcjonalnym `fmt` oraz tablicą dynamiczną `dyn`).
    Set {
        t: Option<String>,
        v: CellValue,
        f: Option<String>,
        err: Option<String>,
        xf: Option<u32>,
        fmt: Option<FmtDelta>,
        dyn_ref: Option<String>,
        cm: Option<u32>,
    },
    /// Sam wynik formuły policzonej w aplikacji (`payload.res`): nowe `<v>` i `t=`, tekst formuły zostaje.
    /// `kid` = komórka rozlanego wyniku (wartość bez `<f>`, może jej jeszcze nie być w pliku).
    Result {
        t: String,
        v: CellValue,
        err: Option<String>,
        arr_ref: Option<String>,
        kid: bool,
        fmt: Option<FmtDelta>,
        xf: Option<u32>,
    },
}

impl CellEdit {
    /// Nowy wynik bez zmiany formuły i formatu — nie wymaga rozdzielenia formuł wspólnych (`t="shared"`).
    fn is_result_only(&self) -> bool {
        matches!(self, CellEdit::Result { kid: false, fmt: None, .. })
    }
}

fn json_to_key(val: &JsonVal, out: &mut String) {
    match val {
        JsonVal::Null => out.push_str("null"),
        JsonVal::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
        JsonVal::Num(n) => out.push_str(&format_excel_num(*n)),
        JsonVal::Str(s) => {
            out.push('"');
            out.push_str(s);
            out.push('"');
        }
        JsonVal::Arr(arr) => {
            out.push('[');
            for (i, v) in arr.iter().enumerate() {
                if i > 0 { out.push(','); }
                json_to_key(v, out);
            }
            out.push(']');
        }
        JsonVal::Obj(obj) => {
            out.push('{');
            for (i, (k, v)) in obj.iter().enumerate() {
                if i > 0 { out.push(','); }
                out.push_str(k);
                out.push(':');
                json_to_key(v, out);
            }
            out.push('}');
        }
    }
}

fn parse_border_edge(val: &JsonVal) -> BorderEdgeDelta {
    if matches!(val, JsonVal::Null) {
        return BorderEdgeDelta::default();
    }
    let style = val.get("style").and_then(|v| v.as_str()).map(|s| s.to_string());
    let color = val.get("color").and_then(|v| v.as_str()).map(|s| s.to_string());
    BorderEdgeDelta { style, color }
}

fn parse_fmt_delta(val: &JsonVal) -> Option<FmtDelta> {
    let _obj = val.as_obj()?;
    let mut cache_key = String::new();
    json_to_key(val, &mut cache_key);

    let mut d = FmtDelta {
        cache_key,
        ..Default::default()
    };
    if let Some(r) = val.get("reset").and_then(|v| v.as_bool()) {
        d.reset = r;
    }
    if let Some(v) = val.get("b") {
        d.b = Some(v.as_bool().unwrap_or(false));
    }
    if let Some(v) = val.get("i") {
        d.i = Some(v.as_bool().unwrap_or(false));
    }
    if let Some(v) = val.get("u") {
        d.u = Some(v.as_bool().unwrap_or(false));
    }
    if let Some(v) = val.get("strike") {
        d.strike = Some(v.as_bool().unwrap_or(false));
    }
    if let Some(n) = val.get("sz").and_then(|v| v.as_f64()) {
        d.sz = Some(n);
    }
    if let Some(v) = val.get("color") {
        d.color = Some(v.as_str().filter(|s| !s.is_empty()).map(|s| s.to_string()));
    }
    if let Some(s) = val.get("fontName").and_then(|v| v.as_str()) {
        if !s.is_empty() {
            d.font_name = Some(s.to_string());
        }
    }
    if let Some(v) = val.get("fill") {
        d.fill = Some(v.as_str().filter(|s| !s.is_empty()).map(|s| s.to_string()));
    }
    if let Some(bval) = val.get("border") {
        if bval.as_obj().is_some() {
            d.border = Some(BorderDelta {
                left: bval.get("left").map(parse_border_edge),
                right: bval.get("right").map(parse_border_edge),
                top: bval.get("top").map(parse_border_edge),
                bottom: bval.get("bottom").map(parse_border_edge),
            });
        }
    }
    if let Some(v) = val.get("numFmt") {
        d.num_fmt = Some(v.as_str().map(|s| s.to_string()));
    }
    if let Some(v) = val.get("h") {
        d.h = Some(v.as_str().filter(|s| !s.is_empty()).map(|s| s.to_string()));
    }
    if let Some(v) = val.get("v") {
        d.v = Some(v.as_str().filter(|s| !s.is_empty()).map(|s| s.to_string()));
    }
    if let Some(v) = val.get("wrap") {
        d.wrap = Some(v.as_bool().unwrap_or(false));
    }
    Some(d)
}

fn parse_cell_edit(val: &JsonVal) -> Option<CellEdit> {
    if matches!(val, JsonVal::Null) {
        return Some(CellEdit::Clear { fmt: None });
    }
    let _obj = val.as_obj()?;
    let fmt = val.get("fmt").and_then(parse_fmt_delta);
    let xf = val.get("xf").and_then(|v| v.as_f64()).and_then(|n| {
        if n.is_finite() && n > 0.0 && n.fract() == 0.0 {
            Some(n as u32)
        } else {
            None
        }
    });

    if let Some(res) = val.get("res") {
        return Some(CellEdit::Result {
            t: res.get("t").and_then(|v| v.as_str()).unwrap_or("n").to_string(),
            v: match res.get("v") {
                Some(JsonVal::Num(n)) => CellValue::Num(*n),
                Some(JsonVal::Bool(b)) => CellValue::Bool(*b),
                Some(JsonVal::Str(s)) => CellValue::Str(s.clone()),
                _ => CellValue::None,
            },
            err: res.get("err").and_then(|v| v.as_str()).map(|s| s.to_string()),
            arr_ref: res.get("ref").and_then(|v| v.as_str()).map(|s| s.to_string()),
            kid: val.get("kid").and_then(|v| v.as_bool()).unwrap_or(false),
            fmt,
            xf,
        });
    }

    if val.get("clear").and_then(|v| v.as_bool()).unwrap_or(false) {
        return Some(CellEdit::Clear { fmt });
    }

    let t_opt = val.get("t").and_then(|v| v.as_str()).map(|s| s.to_string());
    let f_opt = val
        .get("f")
        .and_then(|v| v.as_str())
        .filter(|s| !s.is_empty())
        .map(|s| s.to_string());

    if t_opt.is_none() && f_opt.is_none() {
        if let Some(fmt_delta) = fmt {
            return Some(CellEdit::FormatOnly { fmt: fmt_delta, xf });
        }
        return xf.map(|xf| CellEdit::StyleOnly { xf });
    }

    let v = match val.get("v") {
        Some(JsonVal::Num(n)) => CellValue::Num(*n),
        Some(JsonVal::Bool(b)) => CellValue::Bool(*b),
        Some(JsonVal::Str(s)) => CellValue::Str(s.clone()),
        _ => CellValue::None,
    };
    let err = val.get("err").and_then(|v| v.as_str()).map(|s| s.to_string());
    let dyn_ref = if val.get("dyn").and_then(|v| v.as_bool()).unwrap_or(false) {
        val.get("ref").and_then(|v| v.as_str()).map(|s| s.to_string())
    } else {
        None
    };
    let cm = val.get("cm").and_then(|v| v.as_f64()).and_then(|n| {
        if n.is_finite() && n > 0.0 && n.fract() == 0.0 {
            Some(n as u32)
        } else {
            None
        }
    });

    Some(CellEdit::Set {
        t: t_opt,
        v,
        f: f_opt,
        err,
        xf,
        fmt,
        dyn_ref,
        cm,
    })
}

/// Parsuje adres komórki (`"A1"`, `"AA125"`) na `(row_1based, col_0based)`.
fn parse_cell_ref(s: &[u8]) -> Option<(u32, u32)> {
    let mut i = 0usize;
    let mut col: u32 = 0;
    while i < s.len() && s[i].is_ascii_uppercase() {
        col = col.checked_mul(26)?.checked_add((s[i] - b'A' + 1) as u32)?;
        i += 1;
    }
    if i == 0 || i >= s.len() {
        return None;
    }
    let mut row: u32 = 0;
    while i < s.len() {
        if !s[i].is_ascii_digit() {
            return None;
        }
        row = row.checked_mul(10)?.checked_add((s[i] - b'0') as u32)?;
        i += 1;
    }
    if row == 0 || col == 0 {
        return None;
    }
    Some((row, col - 1))
}

/// Usuwa znaki niedozwolone w XML 1.0 (tab/LF/CR zostają; poprawne znaki UTF-8 / emoji zostają)
/// oraz koduje `&`, `<`, `>`.
fn write_sanitized_escaped_xml(out: &mut Vec<u8>, text: &str) {
    for ch in text.chars() {
        let cp = ch as u32;
        // Znaki kontrolne zabronione w XML 1.0 + U+FFFE / U+FFFF
        if (cp <= 0x08)
            || cp == 0x0B
            || cp == 0x0C
            || (0x0E..=0x1F).contains(&cp)
            || cp == 0xFFFE
            || cp == 0xFFFF
        {
            continue;
        }
        match ch {
            '&' => out.extend_from_slice(b"&amp;"),
            '<' => out.extend_from_slice(b"&lt;"),
            '>' => out.extend_from_slice(b"&gt;"),
            _ => {
                let mut buf = [0u8; 4];
                out.extend_from_slice(ch.encode_utf8(&mut buf).as_bytes());
            }
        }
    }
}

fn format_excel_num(n: f64) -> String {
    if n == 0.0 {
        "0".to_string()
    } else {
        n.to_string()
    }
}

fn is_file_error_code(code: &str) -> bool {
    FILE_ERROR_CODES.contains(&code)
}

/// Wyciąga wartość atrybutu `s="..."` z surowych atrybutów komórki.
fn extract_style_idx(attrs: &[u8]) -> Option<u32> {
    attr_raw(attrs, b"s")
        .and_then(|v| std::str::from_utf8(v).ok())
        .and_then(|s| s.parse::<u32>().ok())
}

/// Czyści atrybuty komórki z `r="..."`, `t="..."` oraz opcjonalnie `s="..."` i `cm="..."`,
/// zachowując wszelkie pozostałe atrybuty w oryginalnej kolejności.
fn rebuild_cell_attrs(
    orig_attrs: &[u8],
    new_s: Option<u32>,
    replace_s: bool,
    drop_cm: bool,
    new_t: Option<&str>,
) -> Vec<u8> {
    let mut out = Vec::with_capacity(orig_attrs.len() + 24);
    let mut s_written = false;

    for (raw_k, _local_k, v) in RawAttrIter::new(orig_attrs) {
        if raw_k == b"r" || raw_k == b"t" || (drop_cm && raw_k == b"cm") {
            continue;
        }
        if raw_k == b"s" {
            if replace_s {
                if let Some(idx) = new_s {
                    out.extend_from_slice(b" s=\"");
                    out.extend_from_slice(idx.to_string().as_bytes());
                    out.push(b'"');
                    s_written = true;
                }
                continue;
            } else {
                s_written = true;
            }
        }
        out.push(b' ');
        out.extend_from_slice(raw_k);
        out.extend_from_slice(b"=\"");
        out.extend_from_slice(v);
        out.push(b'"');
    }

    if replace_s && !s_written {
        if let Some(idx) = new_s {
            if idx > 0 {
                out.extend_from_slice(b" s=\"");
                out.extend_from_slice(idx.to_string().as_bytes());
                out.push(b'"');
            }
        }
    }

    if let Some(t) = new_t {
        out.extend_from_slice(b" t=\"");
        out.extend_from_slice(t.as_bytes());
        out.push(b'"');
    }

    out
}

// ============================================================================
// 4. Skaner bajtowy <sheetData> (bez CELL_BLOCK_RE) i budowanie komórek
// ============================================================================

#[inline]
fn trim_ascii(s: &[u8]) -> &[u8] {
    let mut a = 0usize;
    let mut b = s.len();
    while a < b && s[a].is_ascii_whitespace() {
        a += 1;
    }
    while b > a && s[b - 1].is_ascii_whitespace() {
        b -= 1;
    }
    &s[a..b]
}

#[inline]
fn find_seq(data: &[u8], start: usize, needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || start + needle.len() > data.len() {
        return None;
    }
    let first = needle[0];
    let limit = data.len() - needle.len();
    let mut i = start;
    while i <= limit {
        if data[i] == first && &data[i..i + needle.len()] == needle {
            return Some(i);
        }
        i += 1;
    }
    None
}

/// Znajduje indeks zamykającego `>` tagu, respektując cudzysłowy `"` i `'`.
#[inline]
fn find_tag_end(data: &[u8], mut i: usize) -> Option<usize> {
    let len = data.len();
    let mut quote = 0u8;
    while i < len {
        let b = data[i];
        if quote != 0 {
            if b == quote {
                quote = 0;
            }
        } else if b == b'"' || b == b'\'' {
            quote = b;
        } else if b == b'>' {
            return Some(i);
        }
        i += 1;
    }
    None
}

struct SheetDataSpan<'a> {
    before: &'a [u8],
    inner: &'a [u8],
    after: &'a [u8],
    /// Prefiks z dwukropkiem, np. `b""` lub `b"x:"`.
    prefix: &'a [u8],
    /// Czy oryginalnie był to pusty tag `<sheetData/>` (wymaga rozwinięcia przy edycji).
    was_self_closing: bool,
    open_attrs: &'a [u8],
}

fn find_sheet_data<'a>(xml: &'a [u8]) -> Option<SheetDataSpan<'a>> {
    let mut pos = 0usize;
    let len = xml.len();
    while pos < len {
        let rel_lt = xml[pos..].iter().position(|&b| b == b'<')?;
        let lt = pos + rel_lt;
        if lt + 1 >= len {
            return None;
        }
        let next = xml[lt + 1];
        if next == b'?' {
            pos = find_seq(xml, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            if xml[lt..].starts_with(b"<!--") {
                pos = find_seq(xml, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
            } else {
                pos = find_tag_end(xml, lt + 2).map(|p| p + 1).unwrap_or(len);
            }
            continue;
        }
        let gt = find_tag_end(xml, lt + 1)?;
        let tag_end = gt + 1;
        if next == b'/' {
            pos = tag_end;
            continue;
        }
        let is_empty = gt > lt + 1 && xml[gt - 1] == b'/';
        let content_end = if is_empty { gt - 1 } else { gt };
        let name_start = lt + 1;
        let mut np = name_start;
        while np < content_end && !xml[np].is_ascii_whitespace() {
            np += 1;
        }
        let raw_name = &xml[name_start..np];
        if local_name(raw_name) == b"sheetData" {
            let prefix = match raw_name.iter().rposition(|&b| b == b':') {
                Some(colon) => &raw_name[..=colon],
                None => b"",
            };
            if is_empty {
                return Some(SheetDataSpan {
                    before: &xml[..lt],
                    inner: b"",
                    after: &xml[tag_end..],
                    prefix,
                    was_self_closing: true,
                    open_attrs: &xml[np..content_end],
                });
            }
            // Szukamy zamykającego `</sheetData>` lub `</x:sheetData>`
            let mut close_tag = Vec::with_capacity(prefix.len() + 12);
            close_tag.extend_from_slice(b"</");
            close_tag.extend_from_slice(raw_name);
            close_tag.push(b'>');
            let close_start = find_seq(xml, tag_end, &close_tag)?;
            return Some(SheetDataSpan {
                before: &xml[..tag_end],
                inner: &xml[tag_end..close_start],
                after: &xml[close_start..],
                prefix,
                was_self_closing: false,
                open_attrs: &xml[np..content_end],
            });
        }
        pos = tag_end;
    }
    None
}

struct ScannedCell {
    ref_str: String,
    col_idx: u32,
    start: usize,
    end: usize,
    attrs_start: usize,
    attrs_end: usize,
    inner_start: usize,
    inner_end: usize,
    is_self_closing: bool,
    shared_si: Option<u32>,
    /// Zakres tagu `<f ...>` (lub `<f ...>...</f>`) względem `inner` (całego `sheetData`).
    shared_f_range: Option<(usize, usize)>,
    /// Zakres tekstu formuły wewnątrz `<f ...>TEXT</f>` (jeśli niepuste).
    shared_f_text: Option<(usize, usize)>,
}

struct ScannedRow {
    row_num: u32,
    open_start: usize,
    /// Pozycja `/>` (gdy samozamykający) albo `>` (gdy normalny).
    open_close_pos: usize,
    /// Pozycja zaraz za `>` tagu otwierającego `<row ...>` (lub `<row .../>`).
    open_tag_end: usize,
    /// Pozycja `</row>` (gdy normalny) albo `open_tag_end` (gdy samozamykający).
    close_start: usize,
    end: usize,
    is_self_closing: bool,
    cell_start_idx: usize,
    cell_end_idx: usize,
}

fn scan_sheet_data(inner: &[u8]) -> (Vec<ScannedRow>, Vec<ScannedCell>) {
    let mut rows: Vec<ScannedRow> = Vec::new();
    let mut cells: Vec<ScannedCell> = Vec::new();

    let mut pos = 0usize;
    let len = inner.len();

    let mut cur_row_idx: Option<usize> = None;
    // (ref_str, col_idx, cell_start, attrs_start, attrs_end, inner_start)
    let mut cur_cell_open: Option<(String, u32, usize, usize, usize, usize)> = None;
    // (shared_si, f_start, f_end, f_text) dla bieżącej otwartej komórki
    let mut cur_cell_shared: Option<(u32, usize, usize, Option<(usize, usize)>)> = None;
    // Jeśli jesteśmy wewnątrz `<f t="shared" si="N">`, pamiętamy (si, f_start, text_start)
    let mut open_shared_f: Option<(u32, usize, usize)> = None;

    while pos < len {
        let Some(rel_lt) = inner[pos..].iter().position(|&b| b == b'<') else {
            break;
        };
        let lt = pos + rel_lt;
        if lt + 1 >= len {
            break;
        }
        let next = inner[lt + 1];
        if next == b'?' {
            pos = find_seq(inner, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            if inner[lt..].starts_with(b"<!--") {
                pos = find_seq(inner, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
            } else if inner[lt..].starts_with(b"<![CDATA[") {
                pos = find_seq(inner, lt + 9, b"]]>").map(|p| p + 3).unwrap_or(len);
            } else {
                pos = find_tag_end(inner, lt + 2).map(|p| p + 1).unwrap_or(len);
            }
            continue;
        }
        let Some(gt) = find_tag_end(inner, lt + 1) else {
            break;
        };
        let tag_end = gt + 1;

        if next == b'/' {
            let raw_name = trim_ascii(&inner[lt + 2..gt]);
            let lname = local_name(raw_name);
            if lname == b"f" {
                if let Some((si, f_start, text_start)) = open_shared_f.take() {
                    let f_text = if lt > text_start {
                        Some((text_start, lt))
                    } else {
                        None
                    };
                    cur_cell_shared = Some((si, f_start, tag_end, f_text));
                }
            } else if lname == b"c" {
                if let Some((ref_str, col_idx, c_start, a_start, a_end, i_start)) =
                    cur_cell_open.take()
                {
                    let (shared_si, shared_f_range, shared_f_text) = match cur_cell_shared.take() {
                        Some((si, fs, fe, ft)) => (Some(si), Some((fs, fe)), ft),
                        None => (None, None, None),
                    };
                    cells.push(ScannedCell {
                        ref_str,
                        col_idx,
                        start: c_start,
                        end: tag_end,
                        attrs_start: a_start,
                        attrs_end: a_end,
                        inner_start: i_start,
                        inner_end: lt,
                        is_self_closing: false,
                        shared_si,
                        shared_f_range,
                        shared_f_text,
                    });
                }
            } else if lname == b"row" {
                if let Some(ri) = cur_row_idx.take() {
                    rows[ri].close_start = lt;
                    rows[ri].end = tag_end;
                    rows[ri].cell_end_idx = cells.len();
                }
            }
            pos = tag_end;
            continue;
        }

        let is_empty = gt > lt + 1 && inner[gt - 1] == b'/';
        let content_end = if is_empty { gt - 1 } else { gt };
        let name_start = lt + 1;
        let mut np = name_start;
        while np < content_end && !inner[np].is_ascii_whitespace() {
            np += 1;
        }
        let lname = local_name(&inner[name_start..np]);
        let attrs = &inner[np..content_end];

        if lname == b"row" {
            let r_num = attr_raw(attrs, b"r")
                .and_then(|v| std::str::from_utf8(v).ok())
                .and_then(|s| s.parse::<u32>().ok())
                .unwrap_or_else(|| rows.last().map(|r: &ScannedRow| r.row_num + 1).unwrap_or(1));
            if is_empty {
                rows.push(ScannedRow {
                    row_num: r_num,
                    open_start: lt,
                    open_close_pos: gt - 1, // wskazuje na '/' przed '>'
                    open_tag_end: tag_end,
                    close_start: tag_end,
                    end: tag_end,
                    is_self_closing: true,
                    cell_start_idx: cells.len(),
                    cell_end_idx: cells.len(),
                });
            } else {
                let idx = rows.len();
                rows.push(ScannedRow {
                    row_num: r_num,
                    open_start: lt,
                    open_close_pos: gt,
                    open_tag_end: tag_end,
                    close_start: tag_end,
                    end: tag_end,
                    is_self_closing: false,
                    cell_start_idx: cells.len(),
                    cell_end_idx: cells.len(),
                });
                cur_row_idx = Some(idx);
            }
        } else if lname == b"c" {
            if let Some(r_raw) = attr_raw(attrs, b"r") {
                if let Some((_row_num, col_idx)) = parse_cell_ref(r_raw) {
                    let ref_str = String::from_utf8_lossy(r_raw).into_owned();
                    if is_empty {
                        cells.push(ScannedCell {
                            ref_str,
                            col_idx,
                            start: lt,
                            end: tag_end,
                            attrs_start: np,
                            attrs_end: content_end,
                            inner_start: tag_end,
                            inner_end: tag_end,
                            is_self_closing: true,
                            shared_si: None,
                            shared_f_range: None,
                            shared_f_text: None,
                        });
                    } else {
                        cur_cell_open = Some((ref_str, col_idx, lt, np, content_end, tag_end));
                        cur_cell_shared = None;
                        open_shared_f = None;
                    }
                }
            }
        } else if lname == b"f" && cur_cell_open.is_some() {
            if attr_raw(attrs, b"t") == Some(b"shared") {
                if let Some(si) = attr_raw(attrs, b"si")
                    .and_then(|v| std::str::from_utf8(v).ok())
                    .and_then(|s| s.parse::<u32>().ok())
                {
                    if is_empty {
                        cur_cell_shared = Some((si, lt, tag_end, None));
                    } else {
                        open_shared_f = Some((si, lt, tag_end));
                    }
                }
            }
        }

        pos = tag_end;
    }

    (rows, cells)
}

/// Podmienia samo `s="..."` w atrybutach istniejącej komórki (zachowując `t="..."` i inne atrybuty).
fn rebuild_attrs_keep_t_set_s(orig_attrs: &[u8], new_s: u32) -> Vec<u8> {
    let mut out = Vec::with_capacity(orig_attrs.len() + 16);
    let mut s_written = false;
    for (raw_k, _local_k, v) in RawAttrIter::new(orig_attrs) {
        if raw_k == b"r" {
            continue;
        }
        if raw_k == b"s" {
            if new_s > 0 {
                out.extend_from_slice(b" s=\"");
                out.extend_from_slice(new_s.to_string().as_bytes());
                out.push(b'"');
            }
            s_written = true;
            continue;
        }
        out.push(b' ');
        out.extend_from_slice(raw_k);
        out.extend_from_slice(b"=\"");
        out.extend_from_slice(v);
        out.push(b'"');
    }
    if !s_written && new_s > 0 {
        out.extend_from_slice(b" s=\"");
        out.extend_from_slice(new_s.to_string().as_bytes());
        out.push(b'"');
    }
    out
}

/// Atrybuty komórki bez `r="…"` (reszta bez zmian).
fn rebuild_attrs_without_r(attrs: &[u8]) -> Vec<u8> {
    let mut out = Vec::with_capacity(attrs.len());
    for (raw_k, _l, val) in RawAttrIter::new(attrs) {
        if raw_k == b"r" {
            continue;
        }
        out.push(b' ');
        out.extend_from_slice(raw_k);
        out.extend_from_slice(b"=\"");
        out.extend_from_slice(val);
        out.push(b'"');
    }
    out
}

/// Zakres pierwszego elementu `<{prefix}{name} …>` w treści komórki: `(start, koniec tagu, koniec elementu)`.
fn find_child(inner: &[u8], prefix: &[u8], name: &[u8]) -> Option<(usize, usize, usize)> {
    let mut open = vec![b'<'];
    open.extend_from_slice(prefix);
    open.extend_from_slice(name);
    let mut from = 0usize;
    loop {
        let start = find_seq(inner, from, &open)?;
        let after = start + open.len();
        if !matches!(inner.get(after), Some(b'>') | Some(b'/') | Some(b' ') | Some(b'\t') | Some(b'\n') | Some(b'\r')) {
            from = after;
            continue;
        }
        let gt = find_tag_end(inner, after)?;
        if inner[gt - 1] == b'/' {
            return Some((start, gt + 1, gt + 1));
        }
        let mut close = b"</".to_vec();
        close.extend_from_slice(prefix);
        close.extend_from_slice(name);
        close.push(b'>');
        let end = find_seq(inner, gt + 1, &close)? + close.len();
        return Some((start, gt + 1, end));
    }
}

/// Podmienia wynik w komórce (odpowiednik `applyResult` z `app/xlsx-patch.js`). Zwraca `(atrybuty, treść)` bez
/// `r=`, albo `None`, gdy plik ma już ten wynik — wtedy komórka zostaje co do bajtu.
#[allow(clippy::too_many_arguments)]
fn apply_result(
    prefix: &[u8],
    attrs: &[u8],
    inner: &[u8],
    t: &str,
    v: &CellValue,
    err: Option<&str>,
    arr_ref: Option<&str>,
    kid: bool,
) -> Option<(Vec<u8>, Vec<u8>)> {
    let f_span = find_child(inner, prefix, b"f");
    if f_span.is_none() && !kid {
        return None; // w pliku nie ma tu formuły — nie zgadujemy
    }
    let cur_v: Option<&[u8]> = find_child(inner, prefix, b"v").map(|(_, open_end, end)| {
        let close_len = prefix.len() + 4; // </v>
        if end >= open_end + close_len { &inner[open_end..end - close_len] } else { &inner[open_end..open_end] }
    });
    let cur_t = attr_raw(attrs, b"t").unwrap_or(b"n");

    let mut new_f: Vec<u8> = Vec::new();
    let mut f_changed = kid && f_span.is_some();
    if let (Some((fs, open_end, fe)), false) = (f_span, kid) {
        let f_bytes = &inner[fs..fe];
        let f_attrs = &inner[fs + 2 + prefix.len()..open_end - 1];
        match arr_ref {
            Some(r) if attr_raw(f_attrs, b"t") == Some(b"array") && attr_raw(f_attrs, b"ref") != Some(r.as_bytes()) => {
                f_changed = true;
                let self_close = inner[open_end - 2] == b'/';
                new_f.push(b'<');
                new_f.extend_from_slice(prefix);
                new_f.push(b'f');
                let body = if self_close { &f_attrs[..f_attrs.len() - 1] } else { f_attrs };
                for (raw_k, _l, val) in RawAttrIter::new(body) {
                    new_f.push(b' ');
                    new_f.extend_from_slice(raw_k);
                    new_f.extend_from_slice(b"=\"");
                    new_f.extend_from_slice(if raw_k == b"ref" { r.as_bytes() } else { val });
                    new_f.push(b'"');
                }
                new_f.extend_from_slice(if self_close { b"/>" } else { b">" });
                new_f.extend_from_slice(&inner[open_end..fe]);
            }
            _ => new_f.extend_from_slice(f_bytes),
        }
    }

    let mut new_t: Option<&str> = None;
    let mut text: Vec<u8> = Vec::new();
    let mut has_v = true;
    let same;
    match (t, v, err) {
        ("e", _, Some(code)) if is_file_error_code(code) => {
            new_t = Some("e");
            text.extend_from_slice(code.as_bytes());
            same = cur_t == b"e" && cur_v == Some(code.as_bytes());
        }
        ("s", CellValue::Str(s), _) => {
            new_t = Some("str");
            write_sanitized_escaped_xml(&mut text, s);
            same = cur_t == b"str" && cur_v.map(|c| unescape_xml(c) == unescape_xml(&text)).unwrap_or(false);
        }
        ("b", CellValue::Bool(b), _) => {
            new_t = Some("b");
            text.push(if *b { b'1' } else { b'0' });
            same = cur_t == b"b" && cur_v == Some(text.as_slice());
        }
        (_, CellValue::Num(n), _) if n.is_finite() => {
            text.extend_from_slice(format_excel_num(*n).as_bytes());
            // data w pamięci ma dokładność sekundy — ułamek sekundy z pliku to ta sama wartość
            let tol = if t == "d" { 1.2e-5 } else { 0.0 };
            same = cur_t == b"n"
                && cur_v
                    .and_then(|c| std::str::from_utf8(c).ok())
                    .and_then(|c| c.trim().parse::<f64>().ok())
                    .map(|c| (c - n).abs() <= tol)
                    .unwrap_or(false);
        }
        _ => {
            has_v = false;
            same = cur_v.is_none();
        }
    }
    if same && !f_changed {
        return None;
    }

    // `vm` = opis poprzedniej wartości (np. #ROZLANIE!) — do nowego wyniku już nie pasuje
    let mut base = Vec::with_capacity(attrs.len());
    for (raw_k, _l, val) in RawAttrIter::new(attrs) {
        if raw_k == b"vm" {
            continue;
        }
        base.push(b' ');
        base.extend_from_slice(raw_k);
        base.extend_from_slice(b"=\"");
        base.extend_from_slice(val);
        base.push(b'"');
    }
    let new_attrs = rebuild_cell_attrs(&base, None, false, false, new_t);
    let mut new_inner = new_f;
    if has_v {
        new_inner.push(b'<');
        new_inner.extend_from_slice(prefix);
        new_inner.extend_from_slice(b"v>");
        new_inner.extend_from_slice(&text);
        new_inner.extend_from_slice(b"</");
        new_inner.extend_from_slice(prefix);
        new_inner.extend_from_slice(b"v>");
    }
    Some((new_attrs, new_inner))
}

/// Generuje XML dla jednej komórki (z opcjonalnym prefiksem przestrzeni nazw, np. `b"x:"`).
#[allow(clippy::too_many_arguments)]
fn build_cell_xml(
    prefix: &[u8],
    ref_str: &str,
    edit: &CellEdit,
    orig_attrs: &[u8],
    orig_inner: &[u8],
    existing: bool,
    existing_self_close: bool,
    mut style_writer: Option<&mut StyleWriter>,
) -> Option<Vec<u8>> {
    match edit {
        CellEdit::Clear { fmt } => {
            if let (Some(fmt_delta), Some(sw)) = (fmt.as_ref(), style_writer.as_deref_mut()) {
                let cur_s = if existing {
                    extract_style_idx(orig_attrs).unwrap_or(0)
                } else {
                    0
                };
                let idx = sw.with_fmt(cur_s, Some(fmt_delta), false);
                if !existing && idx == 0 {
                    return None;
                }
                let attrs_bytes = rebuild_cell_attrs(
                    if existing { orig_attrs } else { b"" },
                    if idx > 0 { Some(idx) } else { None },
                    true,
                    false,
                    None,
                );
                let mut out = Vec::with_capacity(prefix.len() + ref_str.len() + attrs_bytes.len() + 12);
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c r=\"");
                out.extend_from_slice(ref_str.as_bytes());
                out.push(b'"');
                out.extend_from_slice(&attrs_bytes);
                out.extend_from_slice(b"/>");
                return Some(out);
            }
            if !existing {
                return None;
            }
            if let Some(s_idx) = extract_style_idx(orig_attrs) {
                let mut out = Vec::with_capacity(prefix.len() + ref_str.len() + 20);
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c r=\"");
                out.extend_from_slice(ref_str.as_bytes());
                out.extend_from_slice(b"\" s=\"");
                out.extend_from_slice(s_idx.to_string().as_bytes());
                out.extend_from_slice(b"\"/>");
                Some(out)
            } else {
                Some(Vec::new()) // usunięcie całej komórki bez stylu
            }
        }
        CellEdit::FormatOnly { fmt, xf } => {
            let Some(sw) = style_writer.as_deref_mut() else {
                // Brak styles.xml — jeśli była nowa komórka z samym `xf`, wstaw ją
                if !existing {
                    if let Some(s) = xf.filter(|&x| x > 0) {
                        let mut out = Vec::with_capacity(prefix.len() + ref_str.len() + 20);
                        out.push(b'<');
                        out.extend_from_slice(prefix);
                        out.extend_from_slice(b"c r=\"");
                        out.extend_from_slice(ref_str.as_bytes());
                        out.extend_from_slice(b"\" s=\"");
                        out.extend_from_slice(s.to_string().as_bytes());
                        out.extend_from_slice(b"\"/>");
                        return Some(out);
                    }
                }
                return None;
            };
            let cur_s = if existing {
                extract_style_idx(orig_attrs).unwrap_or(0)
            } else {
                xf.unwrap_or(0)
            };
            let idx = sw.with_fmt(cur_s, Some(fmt), false);
            if !existing {
                if idx == 0 {
                    return None; // pusta komórka bez stylu — nic do wstawienia
                }
                let mut out = Vec::with_capacity(prefix.len() + ref_str.len() + 20);
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c r=\"");
                out.extend_from_slice(ref_str.as_bytes());
                out.extend_from_slice(b"\" s=\"");
                out.extend_from_slice(idx.to_string().as_bytes());
                out.extend_from_slice(b"\"/>");
                return Some(out);
            }
            let attrs_bytes = rebuild_attrs_keep_t_set_s(orig_attrs, idx);
            let mut out = Vec::with_capacity(prefix.len() * 2 + ref_str.len() + attrs_bytes.len() + orig_inner.len() + 16);
            out.push(b'<');
            out.extend_from_slice(prefix);
            out.extend_from_slice(b"c r=\"");
            out.extend_from_slice(ref_str.as_bytes());
            out.push(b'"');
            out.extend_from_slice(&attrs_bytes);
            if existing_self_close {
                out.extend_from_slice(b"/>");
            } else {
                out.push(b'>');
                out.extend_from_slice(orig_inner);
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c>");
            }
            Some(out)
        }
        CellEdit::Result { t, v, err, arr_ref, kid, fmt, xf } => {
            if !existing && !*kid {
                return None;
            }
            let start_attrs: Vec<u8> = match (existing, xf) {
                (true, _) => orig_attrs.to_vec(),
                (false, Some(s)) => format!(" s=\"{s}\"").into_bytes(),
                _ => Vec::new(),
            };
            let next = apply_result(prefix, &start_attrs, orig_inner, t, v, err.as_deref(), arr_ref.as_deref(), *kid);
            if next.is_none() && fmt.is_none() {
                return None;
            }
            let (mut attrs, new_inner) =
                next.unwrap_or_else(|| (rebuild_attrs_without_r(&start_attrs), orig_inner.to_vec()));
            if let (Some(fd), Some(sw)) = (fmt.as_ref(), style_writer.as_deref_mut()) {
                let idx = sw.with_fmt(extract_style_idx(&attrs).unwrap_or(0), Some(fd), false);
                attrs = rebuild_attrs_keep_t_set_s(&attrs, idx);
            }
            if !existing && new_inner.is_empty() && fmt.is_none() {
                return None;
            }
            let mut out = Vec::with_capacity(ref_str.len() + attrs.len() + new_inner.len() + 24);
            out.push(b'<');
            out.extend_from_slice(prefix);
            out.extend_from_slice(b"c r=\"");
            out.extend_from_slice(ref_str.as_bytes());
            out.push(b'"');
            out.extend_from_slice(&attrs);
            if new_inner.is_empty() {
                out.extend_from_slice(b"/>");
            } else {
                out.push(b'>');
                out.extend_from_slice(&new_inner);
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c>");
            }
            Some(out)
        }
        CellEdit::StyleOnly { xf } => {
            if existing || *xf == 0 {
                return None;
            }
            let mut out = Vec::with_capacity(prefix.len() + ref_str.len() + 20);
            out.push(b'<');
            out.extend_from_slice(prefix);
            out.extend_from_slice(b"c r=\"");
            out.extend_from_slice(ref_str.as_bytes());
            out.extend_from_slice(b"\" s=\"");
            out.extend_from_slice(xf.to_string().as_bytes());
            out.extend_from_slice(b"\"/>");
            Some(out)
        }
        CellEdit::Set {
            t,
            v,
            f,
            err,
            xf,
            fmt,
            dyn_ref,
            cm,
        } => {
            // Bazowy styl dla nowej komórki (z `xf`) albo z istniejących atrybutów
            let base_s = if existing {
                extract_style_idx(orig_attrs)
            } else {
                *xf
            };
            let is_date = t.as_deref() == Some("d");
            let (final_s, replace_s) = if let (Some(fmt_delta), Some(sw)) =
                (fmt.as_ref(), style_writer.as_deref_mut())
            {
                let next = sw.with_fmt(base_s.unwrap_or(0), Some(fmt_delta), is_date);
                (if next > 0 { Some(next) } else { None }, true)
            } else if is_date {
                if let Some(sw) = style_writer.as_deref_mut() {
                    let cur = base_s.unwrap_or(0);
                    let next = sw.ensure_date(cur);
                    (if next > 0 { Some(next) } else { None }, true)
                } else {
                    (base_s, !existing && base_s.is_some())
                }
            } else {
                (base_s, !existing && base_s.is_some())
            };

            let base_attrs: &[u8] = if existing { orig_attrs } else { b"" };

            // 1. Komórka z formułą
            if let Some(formula) = f.as_deref() {
                let formula_clean = formula.strip_prefix('=').unwrap_or(formula);
                let mut t_attr: Option<&str> = None;
                let mut v_xml: Vec<u8> = Vec::new();

                // Dokładna kolejność jak w `buildFormulaCellXml`: liczba -> boolean -> kod błędu -> string
                match v {
                    CellValue::Num(n) if n.is_finite() => {
                        v_xml.push(b'<');
                        v_xml.extend_from_slice(prefix);
                        v_xml.extend_from_slice(b"v>");
                        v_xml.extend_from_slice(format_excel_num(*n).as_bytes());
                        v_xml.extend_from_slice(b"</");
                        v_xml.extend_from_slice(prefix);
                        v_xml.extend_from_slice(b"v>");
                    }
                    CellValue::Bool(b) => {
                        t_attr = Some("b");
                        v_xml.push(b'<');
                        v_xml.extend_from_slice(prefix);
                        v_xml.extend_from_slice(if *b { b"v>1</" } else { b"v>0</" });
                        v_xml.extend_from_slice(prefix);
                        v_xml.extend_from_slice(b"v>");
                    }
                    _ => {
                        if let Some(err_code) = err.as_deref().filter(|c| is_file_error_code(c)) {
                            t_attr = Some("e");
                            v_xml.push(b'<');
                            v_xml.extend_from_slice(prefix);
                            v_xml.extend_from_slice(b"v>");
                            v_xml.extend_from_slice(err_code.as_bytes());
                            v_xml.extend_from_slice(b"</");
                            v_xml.extend_from_slice(prefix);
                            v_xml.extend_from_slice(b"v>");
                        } else if let CellValue::Str(s) = v {
                            t_attr = Some("str");
                            v_xml.push(b'<');
                            v_xml.extend_from_slice(prefix);
                            v_xml.extend_from_slice(b"v>");
                            write_sanitized_escaped_xml(&mut v_xml, s);
                            v_xml.extend_from_slice(b"</");
                            v_xml.extend_from_slice(prefix);
                            v_xml.extend_from_slice(b"v>");
                        }
                    }
                }

                let attrs_bytes = rebuild_cell_attrs(base_attrs, final_s, replace_s, true, t_attr);
                let mut out = Vec::with_capacity(formula_clean.len() + v_xml.len() + 96);
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c r=\"");
                out.extend_from_slice(ref_str.as_bytes());
                out.push(b'"');
                out.extend_from_slice(&attrs_bytes);
                if let (Some(_), Some(cm_val)) = (dyn_ref.as_deref(), *cm) {
                    out.extend_from_slice(b" cm=\"");
                    out.extend_from_slice(cm_val.to_string().as_bytes());
                    out.push(b'"');
                }
                out.extend_from_slice(b"><");
                out.extend_from_slice(prefix);
                out.push(b'f');
                if let Some(dref) = dyn_ref.as_deref() {
                    out.extend_from_slice(b" t=\"array\" ref=\"");
                    out.extend_from_slice(dref.as_bytes());
                    out.push(b'"');
                }
                out.push(b'>');
                write_sanitized_escaped_xml(&mut out, formula_clean);
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"f>");
                out.extend_from_slice(&v_xml);
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c>");
                return Some(out);
            }

            // 2. Zwykła wartość (bez formuły)
            let t_str = t.as_deref().unwrap_or("n");
            if t_str == "s" {
                let text = match v {
                    CellValue::Str(s) => s.as_str(),
                    CellValue::Num(n) => return Some(build_inline_str_cell(
                        prefix,
                        ref_str,
                        base_attrs,
                        final_s,
                        replace_s,
                        &format_excel_num(*n),
                    )),
                    CellValue::Bool(b) => if *b { "true" } else { "false" },
                    CellValue::None => "",
                };
                return Some(build_inline_str_cell(
                    prefix, ref_str, base_attrs, final_s, replace_s, text,
                ));
            }

            if t_str == "e" {
                let code = err.as_deref().unwrap_or("");
                if is_file_error_code(code) {
                    let attrs_bytes =
                        rebuild_cell_attrs(base_attrs, final_s, replace_s, true, Some("e"));
                    let mut out = Vec::with_capacity(64);
                    out.push(b'<');
                    out.extend_from_slice(prefix);
                    out.extend_from_slice(b"c r=\"");
                    out.extend_from_slice(ref_str.as_bytes());
                    out.push(b'"');
                    out.extend_from_slice(&attrs_bytes);
                    out.extend_from_slice(b"><");
                    out.extend_from_slice(prefix);
                    out.extend_from_slice(b"v>");
                    out.extend_from_slice(code.as_bytes());
                    out.extend_from_slice(b"</");
                    out.extend_from_slice(prefix);
                    out.extend_from_slice(b"v></");
                    out.extend_from_slice(prefix);
                    out.extend_from_slice(b"c>");
                    return Some(out);
                }
                return Some(build_inline_str_cell(
                    prefix, ref_str, base_attrs, final_s, replace_s, code,
                ));
            }

            let t_attr = if t_str == "b" { Some("b") } else { None };
            let attrs_bytes = rebuild_cell_attrs(base_attrs, final_s, replace_s, true, t_attr);

            let num_opt: Option<f64> = match v {
                CellValue::Num(n) if n.is_finite() => Some(*n),
                CellValue::Bool(b) => Some(if *b { 1.0 } else { 0.0 }),
                CellValue::Str(s) => s.trim().parse::<f64>().ok().filter(|n| n.is_finite()),
                _ => None,
            };

            let mut out = Vec::with_capacity(64);
            out.push(b'<');
            out.extend_from_slice(prefix);
            out.extend_from_slice(b"c r=\"");
            out.extend_from_slice(ref_str.as_bytes());
            out.push(b'"');
            out.extend_from_slice(&attrs_bytes);
            if let Some(num) = num_opt {
                out.extend_from_slice(b"><");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"v>");
                out.extend_from_slice(format_excel_num(num).as_bytes());
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"v></");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c>");
            } else {
                out.extend_from_slice(b"/>");
            }
            Some(out)
        }
    }
}

fn build_inline_str_cell(
    prefix: &[u8],
    ref_str: &str,
    base_attrs: &[u8],
    final_s: Option<u32>,
    replace_s: bool,
    text: &str,
) -> Vec<u8> {
    let attrs_bytes = rebuild_cell_attrs(base_attrs, final_s, replace_s, true, Some("inlineStr"));
    let mut out = Vec::with_capacity(text.len() + 64);
    out.push(b'<');
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"c r=\"");
    out.extend_from_slice(ref_str.as_bytes());
    out.push(b'"');
    out.extend_from_slice(&attrs_bytes);
    out.extend_from_slice(b"><");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"is><");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"t xml:space=\"preserve\">");
    write_sanitized_escaped_xml(&mut out, text);
    out.extend_from_slice(b"</");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"t></");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"is></");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"c>");
    out
}

/// Nanosi edycje komórek oraz opcjonalne wysokości wierszy (`row_heights`: 1-based `r -> pt`)
/// na XML arkusza. Poza `<sheetData>` XML jest bajt-identyczny!
pub fn patch_sheet_xml(
    xml: &[u8],
    edits: &HashMap<String, CellEdit>,
    formula_map: Option<&HashMap<String, String>>,
    mut style_writer: Option<&mut StyleWriter>,
    row_heights: Option<&BTreeMap<u32, f64>>,
) -> Vec<u8> {
    let has_row_heights = row_heights.map(|m| !m.is_empty()).unwrap_or(false);
    if edits.is_empty() && !has_row_heights {
        return xml.to_vec();
    }
    let Some(span) = find_sheet_data(xml) else {
        return xml.to_vec();
    };
    let prefix = span.prefix;
    let inner = span.inner;

    let (rows, cells) = scan_sheet_data(inner);

    // Indeks ref -> indeks w `cells` + grupy współdzielonych formuł `si -> [cell_idx]`
    let mut cell_index: HashMap<&str, usize> = HashMap::with_capacity(cells.len());
    let mut shared_groups: HashMap<u32, Vec<usize>> = HashMap::new();
    for (idx, c) in cells.iter().enumerate() {
        cell_index.insert(c.ref_str.as_str(), idx);
        if let Some(si) = c.shared_si {
            shared_groups.entry(si).or_default().push(idx);
        }
    }

    // 1. Przygotowujemy mapę zamian dla istniejących komórek: cell_idx -> nowy XML komórki
    let mut cell_replacements: HashMap<usize, Vec<u8>> = HashMap::new();
    // Dla komórek należących do dotkniętej grupy `shared`, które mają samo `FormatOnly`,
    // przechowujemy z-unshare-owane wnętrze `inner`, żeby nie zgubić unshare przy zmianie `s=`.
    let mut unshared_inners: HashMap<usize, Vec<u8>> = HashMap::new();

    // 1a. Od-dzielanie grup formuł dzielonych (`t="shared"`), których dotknęła jakakolwiek edycja.
    for members in shared_groups.values() {
        // sam nowy wynik nie rusza tekstu formuły — grupa zostaje wspólna
        let touched = members
            .iter()
            .any(|&ci| edits.get(&cells[ci].ref_str).is_some_and(|e| !e.is_result_only()));
        if !touched {
            continue;
        }
        for &ci in members {
            let c = &cells[ci];
            // (także sam nowy wynik: treść komórki zostaje, zmienia się tylko <v>)
            let is_format_only = matches!(
                edits.get(&c.ref_str),
                Some(CellEdit::FormatOnly { .. }) | Some(CellEdit::Result { kid: false, .. })
            );
            // Komórki bezpośrednio edytowane wartością/czyszczeniem dostaną nową treść w kroku 1b.
            if edits.contains_key(&c.ref_str) && !is_format_only {
                continue;
            }
            let Some((f_start, f_end)) = c.shared_f_range else {
                continue;
            };
            // Dekodujemy encje z mastera, żeby `write_sanitized_escaped_xml` nie zakodował ich podwójnie!
            let formula_text: Option<String> = if let Some((ts, te)) = c.shared_f_text {
                let raw = unescape_xml(&inner[ts..te]);
                if raw.is_empty() {
                    None
                } else {
                    Some(raw.into_owned())
                }
            } else {
                formula_map
                    .and_then(|fm| fm.get(&c.ref_str))
                    .filter(|s| !s.is_empty())
                    .cloned()
            };

            if is_format_only {
                let mut new_inner = Vec::with_capacity((c.inner_end - c.inner_start) + 32);
                new_inner.extend_from_slice(&inner[c.inner_start..f_start]);
                if let Some(ft) = formula_text {
                    new_inner.push(b'<');
                    new_inner.extend_from_slice(prefix);
                    new_inner.extend_from_slice(b"f>");
                    write_sanitized_escaped_xml(&mut new_inner, &ft);
                    new_inner.extend_from_slice(b"</");
                    new_inner.extend_from_slice(prefix);
                    new_inner.extend_from_slice(b"f>");
                }
                new_inner.extend_from_slice(&inner[f_end..c.inner_end]);
                unshared_inners.insert(ci, new_inner);
            } else {
                let mut new_cell = Vec::with_capacity((c.end - c.start) + 32);
                new_cell.extend_from_slice(&inner[c.start..f_start]);
                if let Some(ft) = formula_text {
                    new_cell.push(b'<');
                    new_cell.extend_from_slice(prefix);
                    new_cell.extend_from_slice(b"f>");
                    write_sanitized_escaped_xml(&mut new_cell, &ft);
                    new_cell.extend_from_slice(b"</");
                    new_cell.extend_from_slice(prefix);
                    new_cell.extend_from_slice(b"f>");
                }
                new_cell.extend_from_slice(&inner[f_end..c.end]);
                cell_replacements.insert(ci, new_cell);
            }
        }
    }

    // 1b. Właściwe edycje użytkownika: zamiany istniejących komórek vs wstawienia nowych.
    // Nowe komórki grupujemy po `row_num` w `BTreeMap` (rosnąco po numerze wiersza).
    let mut inserts_by_row: BTreeMap<u32, Vec<(u32, Vec<u8>)>> = BTreeMap::new();

    // Sortujemy klucze edycji dla deterministycznego przydzielania indeksów stylów.
    let mut edit_keys: Vec<&String> = edits.keys().collect();
    edit_keys.sort();

    for ref_str in edit_keys {
        let edit = &edits[ref_str];
        if let Some(&ci) = cell_index.get(ref_str.as_str()) {
            let c = &cells[ci];
            let orig_attrs = &inner[c.attrs_start..c.attrs_end];
            let orig_inner: &[u8] = unshared_inners
                .get(&ci)
                .map(|v| v.as_slice())
                .unwrap_or(&inner[c.inner_start..c.inner_end]);
            if let Some(new_xml) = build_cell_xml(
                prefix,
                ref_str,
                edit,
                orig_attrs,
                orig_inner,
                true,
                c.is_self_closing,
                style_writer.as_deref_mut(),
            ) {
                cell_replacements.insert(ci, new_xml);
            } else if let (CellEdit::Result { .. }, Some(ui)) = (edit, unshared_inners.get(&ci)) {
                // wynik bez zmian, ale formuła wspólna została rozdzielona przez edycję sąsiada
                let mut same = inner[c.start..c.inner_start].to_vec();
                same.extend_from_slice(ui);
                same.extend_from_slice(&inner[c.inner_end..c.end]);
                cell_replacements.insert(ci, same);
            }
        } else if let Some((row_num, col_idx)) = parse_cell_ref(ref_str.as_bytes()) {
            if let Some(new_xml) = build_cell_xml(
                prefix,
                ref_str,
                edit,
                b"",
                b"",
                false,
                true,
                style_writer.as_deref_mut(),
            ) {
                if !new_xml.is_empty() {
                    inserts_by_row
                        .entry(row_num)
                        .or_default()
                        .push((col_idx, new_xml));
                }
            }
        }
    }

    // Upewniamy się, że nowe wiersze posiadające tylko nową wysokość `ht` (bez nowych komórek)
    // również trafią do mapy wstawień w odpowiedniej kolejności wierszy.
    if let Some(rh) = row_heights {
        let existing_rows: std::collections::HashSet<u32> = rows.iter().map(|r| r.row_num).collect();
        for &r_num in rh.keys() {
            if !existing_rows.contains(&r_num) {
                inserts_by_row.entry(r_num).or_default();
            }
        }
    }

    if cell_replacements.is_empty() && inserts_by_row.is_empty() && !has_row_heights {
        return xml.to_vec();
    }

    // Sortujemy wstawienia w każdym wierszu rosnąco po indeksie kolumny.
    for row_ins in inserts_by_row.values_mut() {
        row_ins.sort_by_key(|(col, _)| *col);
    }

    // 2. Jednoprzebiegowe złożenie wynikowego `<sheetData>` O(N + M log M)
    let extra_est: usize = cell_replacements.values().map(|v| v.len()).sum::<usize>()
        + inserts_by_row
            .values()
            .flat_map(|v| v.iter())
            .map(|(_, b)| b.len() + 24)
            .sum::<usize>()
        + row_heights.map(|m| m.len() * 48).unwrap_or(0);
    let mut out = Vec::with_capacity(xml.len() + extra_est + 64);

    if span.was_self_closing {
        out.extend_from_slice(span.before);
        out.push(b'<');
        out.extend_from_slice(prefix);
        out.extend_from_slice(b"sheetData");
        out.extend_from_slice(span.open_attrs);
        out.push(b'>');
    } else {
        out.extend_from_slice(span.before);
    }

    let mut ins_iter = inserts_by_row.into_iter().peekable();
    let mut cursor = 0usize;

    for row in &rows {
        // Wstawiamy wszystkie NOWE wiersze o numerze < bieżącego wiersza
        while let Some(&(ins_r, _)) = ins_iter.peek() {
            if ins_r < row.row_num {
                out.extend_from_slice(&inner[cursor..row.open_start]);
                cursor = row.open_start;
                let (r_num, new_cells) = ins_iter.next().unwrap();
                let ht_opt = row_heights.and_then(|m| m.get(&r_num).copied());
                write_new_row(&mut out, prefix, r_num, &new_cells, ht_opt);
            } else {
                break;
            }
        }

        // Sprawdzamy, czy bieżący wiersz ma wstawienia, zamiany komórek lub nową wysokość `ht`
        let row_inserts: Option<Vec<(u32, Vec<u8>)>> = match ins_iter.peek() {
            Some(&(ins_r, _)) if ins_r == row.row_num => Some(ins_iter.next().unwrap().1),
            _ => None,
        };
        let has_repl = (row.cell_start_idx..row.cell_end_idx)
            .any(|ci| cell_replacements.contains_key(&ci));
        let row_ht = row_heights.and_then(|m| m.get(&row.row_num).copied());

        if row_inserts.is_none() && !has_repl && row_ht.is_none() {
            // Cały wiersz nietknięty — kopiowany hurtowo przy następnej zmianie lub na końcu!
            continue;
        }

        if row.is_self_closing {
            if let Some(new_cells) = row_inserts.filter(|v| !v.is_empty()) {
                out.extend_from_slice(&inner[cursor..row.open_start]);
                if let Some(ht) = row_ht {
                    write_row_open_with_ht(&mut out, &inner[row.open_start..row.open_tag_end], ht, true);
                } else {
                    out.extend_from_slice(&inner[row.open_start..row.open_close_pos]);
                    out.push(b'>');
                }
                for (_, cxml) in new_cells {
                    out.extend_from_slice(&cxml);
                }
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"row>");
                cursor = row.end;
            } else if let Some(ht) = row_ht {
                out.extend_from_slice(&inner[cursor..row.open_start]);
                write_row_open_with_ht(&mut out, &inner[row.open_start..row.open_tag_end], ht, false);
                cursor = row.end;
            }
            continue;
        }

        // Normalny otwarty wiersz: jeśli ma nową wysokość `ht`, aktualizujemy tag otwierający `<row ...>`
        if let Some(ht) = row_ht {
            out.extend_from_slice(&inner[cursor..row.open_start]);
            write_row_open_with_ht(&mut out, &inner[row.open_start..row.open_tag_end], ht, false);
            cursor = row.open_tag_end;
        }

        // Przechodzimy po komórkach wiersza i wplatamy wstawienia w kolejności kolumn
        let mut ins_slice = row_inserts.as_deref().unwrap_or(&[]);
        let mut ins_pos = 0usize;

        for ci in row.cell_start_idx..row.cell_end_idx {
            let c = &cells[ci];
            while ins_pos < ins_slice.len() && ins_slice[ins_pos].0 < c.col_idx {
                out.extend_from_slice(&inner[cursor..c.start]);
                cursor = c.start;
                out.extend_from_slice(&ins_slice[ins_pos].1);
                ins_pos += 1;
            }
            if let Some(repl) = cell_replacements.get(&ci) {
                out.extend_from_slice(&inner[cursor..c.start]);
                out.extend_from_slice(repl);
                cursor = c.end;
            }
        }
        // Pozostałe nowe komórki (o większym indeksie kolumny niż wszystkie istniejące) przed `</row>`
        if ins_pos < ins_slice.len() {
            out.extend_from_slice(&inner[cursor..row.close_start]);
            cursor = row.close_start;
            while ins_pos < ins_slice.len() {
                out.extend_from_slice(&ins_slice[ins_pos].1);
                ins_pos += 1;
            }
        }
        ins_slice = &[];
        let _ = ins_slice;
    }

    // Reszta oryginalnego `inner` (wiersze po ostatniej modyfikacji)
    out.extend_from_slice(&inner[cursor..]);

    // Nowe wiersze po ostatnim istniejącym wierszu w arkuszu
    for (r_num, new_cells) in ins_iter {
        let ht_opt = row_heights.and_then(|m| m.get(&r_num).copied());
        write_new_row(&mut out, prefix, r_num, &new_cells, ht_opt);
    }

    if span.was_self_closing {
        out.extend_from_slice(b"</");
        out.extend_from_slice(prefix);
        out.extend_from_slice(b"sheetData>");
    }
    out.extend_from_slice(span.after);
    out
}

fn write_new_row(
    out: &mut Vec<u8>,
    prefix: &[u8],
    r_num: u32,
    cells: &[(u32, Vec<u8>)],
    ht: Option<f64>,
) {
    out.push(b'<');
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row r=\"");
    out.extend_from_slice(r_num.to_string().as_bytes());
    out.push(b'"');
    if let Some(h) = ht {
        out.extend_from_slice(b" ht=\"");
        out.extend_from_slice(format_excel_num(h).as_bytes());
        out.extend_from_slice(b"\" customHeight=\"1\"");
    }
    if cells.is_empty() {
        out.extend_from_slice(b"/>");
        return;
    }
    out.push(b'>');
    for (_, cxml) in cells {
        out.extend_from_slice(cxml);
    }
    out.extend_from_slice(b"</");
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row>");
}

// ============================================================================
// 5. Pomocniki skoroszytu: ścieżki arkuszy/stylów, fullCalcOnLoad, calcChain
// ============================================================================

fn normalize_xl_target(target: &str) -> String {
    if let Some(stripped) = target.strip_prefix('/') {
        stripped.to_string()
    } else {
        format!("xl/{}", target.trim_start_matches("./"))
    }
}

fn resolve_workbook_rels(rels_xml: &[u8]) -> (HashMap<String, String>, Option<String>) {
    let mut id_to_target = HashMap::new();
    let mut styles_path = None;
    let mut sc = XmlScanner::new(rels_xml);
    while let Some(ev) = sc.next_event() {
        match ev {
            XmlEvent::Start { name, attrs } | XmlEvent::Empty { name, attrs }
                if local_name(name) == b"Relationship" =>
            {
                if let (Some(id), Some(target)) =
                    (attr_str(attrs, b"Id"), attr_str(attrs, b"Target"))
                {
                    if let Some(rel_type) = attr_raw(attrs, b"Type") {
                        if rel_type.ends_with(b"relationships/styles") {
                            styles_path = Some(normalize_xl_target(&target));
                        }
                    }
                    id_to_target.insert(id, target);
                }
            }
            _ => {}
        }
    }
    (id_to_target, styles_path)
}

fn resolve_sheet_paths(
    wb_xml: &[u8],
    id_to_target: &HashMap<String, String>,
) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let mut sc = XmlScanner::new(wb_xml);
    while let Some(ev) = sc.next_event() {
        match ev {
            XmlEvent::Start { name, attrs } | XmlEvent::Empty { name, attrs }
                if local_name(name) == b"sheet" =>
            {
                if let (Some(sheet_name), Some(rid)) =
                    (attr_str(attrs, b"name"), attr_str(attrs, b"id"))
                {
                    if let Some(target) = id_to_target.get(&rid) {
                        map.insert(sheet_name, normalize_xl_target(target));
                    }
                }
            }
            _ => {}
        }
    }
    map
}

/// Ustawia `fullCalcOnLoad="1"` na elemencie `<calcPr ...>` w `xl/workbook.xml`.
fn force_recalc_on_load(wb_xml: &[u8]) -> Option<Vec<u8>> {
    let mut pos = 0usize;
    let len = wb_xml.len();
    while pos < len {
        let rel_lt = wb_xml[pos..].iter().position(|&b| b == b'<')?;
        let lt = pos + rel_lt;
        if lt + 1 >= len {
            return None;
        }
        let next = wb_xml[lt + 1];
        if next == b'?' {
            pos = find_seq(wb_xml, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            if wb_xml[lt..].starts_with(b"<!--") {
                pos = find_seq(wb_xml, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
            } else {
                pos = find_tag_end(wb_xml, lt + 2).map(|p| p + 1).unwrap_or(len);
            }
            continue;
        }
        let gt = find_tag_end(wb_xml, lt + 1)?;
        let tag_end = gt + 1;
        if next == b'/' {
            pos = tag_end;
            continue;
        }
        let is_empty = gt > lt + 1 && wb_xml[gt - 1] == b'/';
        let content_end = if is_empty { gt - 1 } else { gt };
        let name_start = lt + 1;
        let mut np = name_start;
        while np < content_end && !wb_xml[np].is_ascii_whitespace() {
            np += 1;
        }
        if local_name(&wb_xml[name_start..np]) == b"calcPr" {
            let tag_name = &wb_xml[name_start..np];
            let attrs = &wb_xml[np..content_end];
            let mut out = Vec::with_capacity(wb_xml.len() + 24);
            out.extend_from_slice(&wb_xml[..lt]);
            out.push(b'<');
            out.extend_from_slice(tag_name);
            let mut wrote = false;
            for (raw_k, _local_k, v) in RawAttrIter::new(attrs) {
                if raw_k == b"fullCalcOnLoad" {
                    out.extend_from_slice(b" fullCalcOnLoad=\"1\"");
                    wrote = true;
                } else {
                    out.push(b' ');
                    out.extend_from_slice(raw_k);
                    out.extend_from_slice(b"=\"");
                    out.extend_from_slice(v);
                    out.push(b'"');
                }
            }
            if !wrote {
                out.extend_from_slice(b" fullCalcOnLoad=\"1\"");
            }
            if is_empty {
                out.extend_from_slice(b"/>");
            } else {
                out.push(b'>');
            }
            out.extend_from_slice(&wb_xml[tag_end..]);
            return Some(out);
        }
        pos = tag_end;
    }
    // brak <calcPr>: dopisujemy w miejscu ze schematu (po nazwach, linkach zewnętrznych albo liście arkuszy)
    for name in [&b"definedNames>"[..], b"externalReferences>", b"functionGroups>", b"sheets>"] {
        let mut from = 0usize;
        while let Some(lt) = find_seq(wb_xml, from, b"</") {
            let gt = find_tag_end(wb_xml, lt + 1)?;
            let tag = &wb_xml[lt + 2..gt + 1];
            if local_name(tag) == name {
                let prefix = &tag[..tag.len() - name.len()];
                let mut out = wb_xml[..gt + 1].to_vec();
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"calcPr fullCalcOnLoad=\"1\"/>");
                out.extend_from_slice(&wb_xml[gt + 1..]);
                return Some(out);
            }
            from = gt + 1;
        }
    }
    None
}

/// Usuwa samozamykający tag o lokalnej nazwie `tag_local` zawierający podciąg `needle_lower`
/// (case-insensitive) — używane do czyszczenia wpisów `calcChain.xml` w `[Content_Types].xml` i `.rels`.
fn remove_self_closing_tag_containing(xml: &[u8], tag_local: &[u8], needle_lower: &[u8]) -> Option<Vec<u8>> {
    let mut pos = 0usize;
    let len = xml.len();
    let mut out: Option<Vec<u8>> = None;
    let mut last_copy = 0usize;

    while pos < len {
        let Some(rel_lt) = xml[pos..].iter().position(|&b| b == b'<') else {
            break;
        };
        let lt = pos + rel_lt;
        if lt + 1 >= len {
            break;
        }
        let next = xml[lt + 1];
        if next == b'?' {
            pos = find_seq(xml, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            if xml[lt..].starts_with(b"<!--") {
                pos = find_seq(xml, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
            } else {
                pos = find_tag_end(xml, lt + 2).map(|p| p + 1).unwrap_or(len);
            }
            continue;
        }
        let Some(gt) = find_tag_end(xml, lt + 1) else {
            break;
        };
        let tag_end = gt + 1;
        let is_empty = gt > lt + 1 && xml[gt - 1] == b'/';
        if is_empty && next != b'/' {
            let mut np = lt + 1;
            while np < gt - 1 && !xml[np].is_ascii_whitespace() {
                np += 1;
            }
            if local_name(&xml[lt + 1..np]) == tag_local
                && contains_ascii_ci(&xml[lt..tag_end], needle_lower)
            {
                let buf = out.get_or_insert_with(|| Vec::with_capacity(xml.len()));
                buf.extend_from_slice(&xml[last_copy..lt]);
                let mut skip_ws = tag_end;
                while skip_ws < len && xml[skip_ws].is_ascii_whitespace() {
                    skip_ws += 1;
                }
                last_copy = skip_ws;
                pos = skip_ws;
                continue;
            }
        }
        pos = tag_end;
    }

    if let Some(mut buf) = out {
        buf.extend_from_slice(&xml[last_copy..]);
        Some(buf)
    } else {
        None
    }
}

fn contains_ascii_ci(haystack: &[u8], needle_lower: &[u8]) -> bool {
    if needle_lower.is_empty() || haystack.len() < needle_lower.len() {
        return false;
    }
    let limit = haystack.len() - needle_lower.len();
    for i in 0..=limit {
        let mut ok = true;
        for j in 0..needle_lower.len() {
            if haystack[i + j].to_ascii_lowercase() != needle_lower[j] {
                ok = false;
                break;
            }
        }
        if ok {
            return true;
        }
    }
    false
}

// ============================================================================
// 6. Główna funkcja `patch_xlsx`: ZIP + arkusze + styles + workbook + calcChain
// ============================================================================

fn parse_sheet_layouts(
    req: &JsonVal,
) -> HashMap<String, (BTreeMap<u32, f64>, BTreeMap<u32, f64>)> {
    let mut out = HashMap::new();
    let Some(layouts) = req.get("layouts").and_then(|v| v.as_obj()) else {
        return out;
    };
    for (sheet_name, lval) in layouts {
        let mut cols = BTreeMap::new();
        if let Some(c_entries) = lval.get("cols").and_then(|v| v.as_obj()) {
            for (k, v) in c_entries {
                if let (Ok(c0), Some(w)) = (k.parse::<u32>(), v.as_f64()) {
                    if w.is_finite() {
                        cols.insert(c0, w);
                    }
                }
            }
        }
        let mut rows = BTreeMap::new();
        if let Some(r_entries) = lval.get("rows").and_then(|v| v.as_obj()) {
            for (k, v) in r_entries {
                if let (Ok(r0), Some(pt)) = (k.parse::<u32>(), v.as_f64()) {
                    if pt.is_finite() {
                        // Konwersja 0-based -> 1-based r w XML
                        rows.insert(r0 + 1, pt);
                    }
                }
            }
        }
        if !cols.is_empty() || !rows.is_empty() {
            out.insert(sheet_name.clone(), (cols, rows));
        }
    }
    out
}

pub fn patch_xlsx(orig_bytes: &[u8], req_json: &[u8]) -> Result<Vec<u8>, String> {
    let req = JsonParser::new(req_json).parse_val()?;
    let zip = ZipArchive::parse(orig_bytes)?;

    let wb_bytes = zip
        .read_bytes("xl/workbook.xml")?
        .ok_or_else(|| "Brak xl/workbook.xml w pliku XLSX".to_string())?;
    let rels_bytes = zip
        .read_bytes("xl/_rels/workbook.xml.rels")?
        .ok_or_else(|| "Brak xl/_rels/workbook.xml.rels w pliku XLSX".to_string())?;

    let (id_to_target, rel_styles_path) = resolve_workbook_rels(&rels_bytes);
    let sheet_paths = resolve_sheet_paths(&wb_bytes, &id_to_target);
    let mut layouts_by_sheet = parse_sheet_layouts(&req);

    // Parsujemy edycje per arkusz i sprawdzamy, czy potrzebujemy StyleWriter (`t="d"` lub `fmt`)
    let mut sheet_jobs: Vec<(String, HashMap<String, CellEdit>, HashMap<String, String>)> =
        Vec::new();
    let mut needs_styles = false;

    if let Some(sheets_entries) = req.get("sheets").and_then(|v| v.as_obj()) {
        for (sheet_name, sheet_val) in sheets_entries {
            let mut edits = HashMap::new();
            if let Some(cells_entries) = sheet_val.get("cells").and_then(|v| v.as_obj()) {
                for (ref_str, cell_val) in cells_entries {
                    if let Some(edit) = parse_cell_edit(cell_val) {
                        match &edit {
                            CellEdit::Clear { fmt: Some(_) } | CellEdit::FormatOnly { .. } => {
                                needs_styles = true;
                            }
                            CellEdit::Result { fmt: Some(_), .. } => needs_styles = true,
                            CellEdit::Set { t, fmt, .. } => {
                                if t.as_deref() == Some("d") || fmt.is_some() {
                                    needs_styles = true;
                                }
                            }
                            _ => {}
                        }
                        edits.insert(ref_str.clone(), edit);
                    }
                }
            }
            if edits.is_empty() {
                continue;
            }
            let mut fmaps = HashMap::new();
            if let Some(f_entries) = sheet_val.get("formulas").and_then(|v| v.as_obj()) {
                for (ref_str, fval) in f_entries {
                    if let Some(fs) = fval.as_str() {
                        fmaps.insert(ref_str.clone(), fs.to_string());
                    }
                }
            }
            sheet_jobs.push((sheet_name.clone(), edits, fmaps));
        }
    }

    // StyleWriter ładujemy tylko wtedy, gdy przynajmniej jedna edycja zapisuje datę albo zmienia format.
    let mut styles_path: Option<String> = None;
    let mut styles_xml: Option<Vec<u8>> = None;
    let mut style_writer: Option<StyleWriter> = None;

    if needs_styles {
        let candidate = rel_styles_path
            .filter(|p| zip.has_entry(p))
            .or_else(|| zip.has_entry("xl/styles.xml").then(|| "xl/styles.xml".to_string()));
        if let Some(sp) = candidate {
            if let Some(sbytes) = zip.read_bytes(&sp)? {
                style_writer = StyleWriter::parse(&sbytes);
                styles_xml = Some(sbytes);
                styles_path = Some(sp);
            }
        }
    }

    let mut patcher = ZipPatcher::new(&zip);
    let mut touched = false;

    for (sheet_name, edits, fmaps) in &sheet_jobs {
        let Some(sheet_path) = sheet_paths.get(sheet_name) else {
            continue;
        };
        let Some(sheet_xml) = zip.read_bytes(sheet_path)? else {
            continue;
        };
        let layout_opt = layouts_by_sheet.remove(sheet_name);
        let row_heights = layout_opt.as_ref().map(|(_, r)| r);
        let f_opt = if fmaps.is_empty() { None } else { Some(fmaps) };
        let mut patched = patch_sheet_xml(
            &sheet_xml,
            edits,
            f_opt,
            style_writer.as_mut(),
            row_heights,
        );
        if let Some((ref cols, _)) = layout_opt {
            if !cols.is_empty() {
                patched = patch_cols_xml(&patched, cols);
            }
        }
        // same wyniki identyczne jak w pliku = nic do zapisania
        touched |= patched != sheet_xml || !edits.values().all(|e| e.is_result_only());
        if patched != sheet_xml {
            patcher.replace_or_add(sheet_path, patched);
        }
    }

    // Arkusze, które mają WYŁĄCZNIE zmianę układu (szerokość kolumn / wysokość wierszy), bez edycji komórek
    for (sheet_name, (cols, rows)) in layouts_by_sheet {
        let Some(sheet_path) = sheet_paths.get(&sheet_name) else {
            continue;
        };
        let Some(sheet_xml) = zip.read_bytes(sheet_path)? else {
            continue;
        };
        let empty_edits = HashMap::new();
        let mut patched = if !rows.is_empty() {
            patch_sheet_xml(&sheet_xml, &empty_edits, None, None, Some(&rows))
        } else {
            sheet_xml.clone()
        };
        if !cols.is_empty() {
            patched = patch_cols_xml(&patched, &cols);
        }
        if patched != sheet_xml {
            patcher.replace_or_add(sheet_path, patched);
        }
    }

    if let (Some(sw), Some(sp), Some(sxml)) = (style_writer, styles_path, styles_xml) {
        if sw.changed() {
            patcher.replace_or_add(&sp, sw.apply(&sxml));
        }
    }

    // Punkt rozszerzalności: opcjonalne nadpisania/usunięcia dodatkowych plików XML z JS
    if let Some(extras) = req.get("extraFiles").and_then(|v| v.as_obj()) {
        for (p, content) in extras {
            if let Some(s) = content.as_str() {
                patcher.replace_or_add(p, s.as_bytes().to_vec());
            }
        }
    }
    if let Some(JsonVal::Arr(rems)) = req.get("removeFiles") {
        for item in rems {
            if let Some(p) = item.as_str() {
                patcher.remove(p);
            }
        }
    }

    if touched {
        if let Some(new_wb) = force_recalc_on_load(&wb_bytes) {
            patcher.replace_or_add("xl/workbook.xml", new_wb);
        }
        if zip.has_entry("xl/calcChain.xml") {
            patcher.remove("xl/calcChain.xml");
            if let Some(ct_bytes) = zip.read_bytes("[Content_Types].xml")? {
                if let Some(new_ct) =
                    remove_self_closing_tag_containing(&ct_bytes, b"Override", b"calcchain.xml")
                {
                    patcher.replace_or_add("[Content_Types].xml", new_ct);
                }
            }
            if let Some(new_rels) = remove_self_closing_tag_containing(
                &rels_bytes,
                b"Relationship",
                b"calcchain.xml",
            ) {
                patcher.replace_or_add("xl/_rels/workbook.xml.rels", new_rels);
            }
        }
    }

    patcher.finish()
}

// ============================================================================
// 6b. Lekkie narzędzia ZIP dla WasmZipProxy (list / read / raw-copy repack)
//     Używane przez niszowe moduły poboczne (notatki VML, grow/tabele, metadata.xml),
//     dzięki czemu również one nie muszą uruchamiać JSZip.loadAsync/generateAsync!
// ============================================================================

fn write_json_str(out: &mut Vec<u8>, s: &str) {
    out.push(b'"');
    for b in s.bytes() {
        match b {
            b'"' => out.extend_from_slice(b"\\\""),
            b'\\' => out.extend_from_slice(b"\\\\"),
            b'\n' => out.extend_from_slice(b"\\n"),
            b'\r' => out.extend_from_slice(b"\\r"),
            b'\t' => out.extend_from_slice(b"\\t"),
            c if c < 0x20 => {
                let esc = format!("\\u{:04x}", c);
                out.extend_from_slice(esc.as_bytes());
            }
            c => out.push(c),
        }
    }
    out.push(b'"');
}

/// Zwraca listę ścieżek wpisów archiwum ZIP jako JSON `["[Content_Types].xml", ...]`.
pub fn zip_list_json(orig_bytes: &[u8]) -> Result<Vec<u8>, String> {
    let zip = ZipArchive::parse(orig_bytes)?;
    let mut out = Vec::with_capacity(1024);
    out.push(b'[');
    for (i, (name, _)) in zip.ordered_entries().enumerate() {
        if i > 0 {
            out.push(b',');
        }
        write_json_str(&mut out, name);
    }
    out.push(b']');
    Ok(out)
}

/// Zwraca zdekompresowane bajty jednego wskazanego pliku z archiwum ZIP.
pub fn zip_read_entry(orig_bytes: &[u8], path: &str) -> Result<Option<Vec<u8>>, String> {
    let zip = ZipArchive::parse(orig_bytes)?;
    zip.read_bytes(path)
}

/// Przepakowuje archiwum ZIP metodą raw-copy, podmieniając/usuwając tylko wskazane w JSON pliki:
/// `{ "replace": { "path": "utf8..." }, "remove": ["path", ...] }`.
pub fn zip_repack(orig_bytes: &[u8], req_json: &[u8]) -> Result<Vec<u8>, String> {
    let req = JsonParser::new(req_json).parse_val()?;
    let zip = ZipArchive::parse(orig_bytes)?;
    let mut patcher = ZipPatcher::new(&zip);

    if let Some(repls) = req.get("replace").and_then(|v| v.as_obj()) {
        for (p, content) in repls {
            if let Some(s) = content.as_str() {
                patcher.replace_or_add(p, s.as_bytes().to_vec());
            }
        }
    }
    if let Some(JsonVal::Arr(rems)) = req.get("remove") {
        for item in rems {
            if let Some(p) = item.as_str() {
                patcher.remove(p);
            }
        }
    }
    patcher.finish()
}

// ============================================================================
// 7. Testy jednostkowe pokrywające wszystkie regresje z scripts/xlsx-patch-unit.mjs
// ============================================================================

#[cfg(test)]
mod tests {
    use super::*;

    fn mk_str(s: &str) -> CellEdit {
        CellEdit::Set {
            t: Some("s".into()),
            v: CellValue::Str(s.into()),
            f: None,
            err: None,
            xf: None,
            fmt: None,
            dyn_ref: None,
            cm: None,
        }
    }

    fn mk_num(n: f64) -> CellEdit {
        CellEdit::Set {
            t: Some("n".into()),
            v: CellValue::Num(n),
            f: None,
            err: None,
            xf: None,
            fmt: None,
            dyn_ref: None,
            cm: None,
        }
    }

    fn mk_date(serial: f64) -> CellEdit {
        CellEdit::Set {
            t: Some("d".into()),
            v: CellValue::Num(serial),
            f: None,
            err: None,
            xf: None,
            fmt: None,
            dyn_ref: None,
            cm: None,
        }
    }

    #[test]
    fn test_self_closing_cell_preserves_neighbor_formula() {
        let xml = concat!(
            "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>",
            "<row r=\"125\">",
            "<c r=\"F125\" s=\"13\" t=\"s\"><v>152</v></c>",
            "<c r=\"G125\" s=\"16\"><v>46212</v></c>",
            "<c r=\"H125\" s=\"17\"/>",
            "<c r=\"I125\" s=\"8\" t=\"str\"><f ca=\"1\">IF(1,\"ok\",\"\")</f><v>ok</v></c>",
            "<c r=\"J125\" s=\"13\"/>",
            "</row></sheetData></worksheet>"
        );
        let mut edits = HashMap::new();
        edits.insert("H125".to_string(), mk_num(46219.0));
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None, None)).unwrap();
        assert!(!out.contains("s=\"17\"/><v>"));
        assert!(out.contains("<c r=\"H125\" s=\"17\"><v>46219</v></c>"));
        assert!(out.contains("<c r=\"I125\" s=\"8\" t=\"str\"><f ca=\"1\">IF(1,\"ok\",\"\")</f><v>ok</v></c>"));
    }

    #[test]
    fn test_clear_keeps_style_and_removes_unstyled() {
        let xml = concat!(
            "<?xml version=\"1.0\"?><worksheet><sheetData><row r=\"1\">",
            "<c r=\"A1\" s=\"5\" t=\"s\"><v>0</v></c>",
            "<c r=\"B1\"><v>2</v></c>",
            "<c r=\"C1\" s=\"3\"><f>A1+1</f><v>1</v></c>",
            "</row></sheetData></worksheet>"
        );
        let mut edits = HashMap::new();
        edits.insert("A1".into(), CellEdit::Clear { fmt: None });
        edits.insert("B1".into(), CellEdit::Clear { fmt: None });
        edits.insert("C1".into(), CellEdit::Clear { fmt: None });
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None, None)).unwrap();
        assert!(out.contains("<c r=\"A1\" s=\"5\"/>"));
        assert!(out.contains("<c r=\"C1\" s=\"3\"/>"));
        assert!(!out.contains("r=\"B1\""));
        assert!(!out.contains("<v>") && !out.contains("<f>"));
    }

    #[test]
    fn test_foreign_writers_self_closing_row_prefix_attr_order_empty_sheetdata() {
        let w = "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";

        // 1) Samozamykający wiersz <row r="5" ht="20" customHeight="1"/>
        let xml1 = format!("{w}<sheetData><row r=\"5\" ht=\"20\" customHeight=\"1\"/><row r=\"6\"><c r=\"A6\"><v>1</v></c></row></sheetData></worksheet>");
        let mut e1 = HashMap::new();
        e1.insert("B5".into(), mk_num(7.0));
        let out1 = String::from_utf8(patch_sheet_xml(xml1.as_bytes(), &e1, None, None, None)).unwrap();
        assert!(out1.contains("<row r=\"5\" ht=\"20\" customHeight=\"1\"><c r=\"B5\"><v>7</v></c></row><row r=\"6\"><c r=\"A6\"><v>1</v></c></row>"));

        // 2) Prefiks x: (OpenXML SDK)
        let x = "<?xml version=\"1.0\"?><x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
        let xml2 = format!("{x}<x:sheetData><x:row r=\"1\"><x:c r=\"A1\"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>");
        let mut e2 = HashMap::new();
        e2.insert("A1".into(), mk_num(2.0));
        e2.insert("B1".into(), mk_num(3.0));
        let out2 = String::from_utf8(patch_sheet_xml(xml2.as_bytes(), &e2, None, None, None)).unwrap();
        assert!(out2.contains("<x:c r=\"A1\"><x:v>2</x:v></x:c><x:c r=\"B1\"><x:v>3</x:v></x:c></x:row></x:sheetData>"));

        // 3) Atrybut r= po innym atrybucie
        let xml3 = format!("{w}<sheetData><row spans=\"1:1\" r=\"1\"><c s=\"1\" r=\"A1\"><v>1</v></c></row></sheetData></worksheet>");
        let mut e3 = HashMap::new();
        e3.insert("A1".into(), mk_num(9.0));
        let out3 = String::from_utf8(patch_sheet_xml(xml3.as_bytes(), &e3, None, None, None)).unwrap();
        assert_eq!(out3.matches("r=\"A1\"").count(), 1);
        assert!(out3.contains("<c r=\"A1\" s=\"1\"><v>9</v></c>"));

        // 4) Pusty <sheetData/>
        let xml4 = format!("{w}<sheetData/></worksheet>");
        let mut e4 = HashMap::new();
        e4.insert("C3".into(), mk_num(4.0));
        let out4 = String::from_utf8(patch_sheet_xml(xml4.as_bytes(), &e4, None, None, None)).unwrap();
        assert!(out4.contains("<sheetData><row r=\"3\"><c r=\"C3\"><v>4</v></c></row></sheetData>"));
    }

    #[test]
    fn test_shared_formula_unshare_no_double_escaping() {
        let w = "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
        let fm = "IF(A1&gt;0,A1&amp;\" &lt;x&gt; \"&amp;&quot;q&quot;,\"\")";
        let src = format!(
            "{w}<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"C1\" t=\"str\"><f t=\"shared\" ref=\"C1:C2\" si=\"0\">{fm}</f><v>a</v></c></row><row r=\"2\"><c r=\"A2\"><v>2</v></c><c r=\"C2\" t=\"str\"><f t=\"shared\" si=\"0\"/><v>b</v></c></row></sheetData></worksheet>"
        );
        let mut edits = HashMap::new();
        edits.insert("C2".into(), mk_str("Osoba 1"));
        let mut fmaps = HashMap::new();
        fmaps.insert("C2".into(), "IF(A2>0,A2&\" <x> \"&\"\"\"q\"\"\",\"\")".into());
        let out = String::from_utf8(patch_sheet_xml(src.as_bytes(), &edits, Some(&fmaps), None, None)).unwrap();
        assert!(!out.contains("&amp;amp;"));
        assert!(!out.contains("&amp;gt;"));
        assert!(!out.contains("t=\"shared\""));
        assert!(out.contains("<c r=\"C1\" t=\"str\"><f>IF(A1&gt;0,A1&amp;\" &lt;x&gt; \"&amp;\"q\",\"\")</f><v>a</v></c>"));
    }

    fn mk_result(v: CellValue, t: &str, arr_ref: Option<&str>, kid: bool) -> CellEdit {
        CellEdit::Result { t: t.to_string(), v, err: None, arr_ref: arr_ref.map(|s| s.to_string()), kid, fmt: None, xf: None }
    }

    #[test]
    fn test_result_updates_only_v_and_keeps_formula() {
        let xml = r#"<worksheet><sheetData><row r="1"><c r="A1" s="3"><f>SUM(B1:B2)</f><v>300</v></c><c r="B1"><f t="shared" ref="B1:C1" si="0">D1*2</f><v>2</v></c><c r="C1"><f t="shared" si="0"/><v>4</v></c><c r="D1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="E1"><v>5</v></c></row></sheetData></worksheet>"#;
        let mut edits = HashMap::new();
        edits.insert("A1".to_string(), mk_result(CellValue::Num(1200.0), "n", None, false));
        edits.insert("B1".to_string(), mk_result(CellValue::Num(2.0), "n", None, false));
        edits.insert("C1".to_string(), mk_result(CellValue::Str("x<y".to_string()), "s", None, false));
        edits.insert("D1".to_string(), mk_result(CellValue::Bool(true), "b", None, false));
        edits.insert("E1".to_string(), mk_result(CellValue::Num(9.0), "n", None, false)); // nie formuła → bez zmian
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None, None)).unwrap();
        assert_eq!(out, r#"<worksheet><sheetData><row r="1"><c r="A1" s="3"><f>SUM(B1:B2)</f><v>1200</v></c><c r="B1"><f t="shared" ref="B1:C1" si="0">D1*2</f><v>2</v></c><c r="C1" t="str"><f t="shared" si="0"/><v>x&lt;y</v></c><c r="D1" t="b"><f>"a"&amp;"b"</f><v>1</v></c><c r="E1"><v>5</v></c></row></sheetData></worksheet>"#);
    }

    #[test]
    fn test_result_survives_unshare_by_neighbour_edit() {
        let xml = r#"<worksheet><sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:D1" si="0">E1*2</f><v>2</v></c><c r="C1"><f t="shared" si="0"/><v>4</v></c><c r="D1"><f t="shared" si="0"/><v>6</v></c></row></sheetData></worksheet>"#;
        let mut fm = HashMap::new();
        fm.insert("C1".to_string(), "F1*2".to_string());
        fm.insert("D1".to_string(), "G1*2".to_string());
        let mut edits = HashMap::new();
        edits.insert("B1".to_string(), mk_num(7.0));
        edits.insert("C1".to_string(), mk_result(CellValue::Num(40.0), "n", None, false));
        edits.insert("D1".to_string(), mk_result(CellValue::Num(6.0), "n", None, false)); // wynik bez zmian
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, Some(&fm), None, None)).unwrap();
        assert_eq!(out, r#"<worksheet><sheetData><row r="1"><c r="B1"><v>7</v></c><c r="C1"><f>F1*2</f><v>40</v></c><c r="D1"><f>G1*2</f><v>6</v></c></row></sheetData></worksheet>"#);
    }

    #[test]
    fn test_result_spill_range_and_kids_with_prefix() {
        let xml = r#"<x:worksheet><x:sheetData><x:row r="2"><x:c r="F2" cm="1" t="str"><x:f t="array" ref="F2:F3">UNIQUE(C2:C6)</x:f><x:v>a</x:v></x:c></x:row></x:sheetData></x:worksheet>"#;
        let mut edits = HashMap::new();
        edits.insert("F2".to_string(), mk_result(CellValue::Str("a".to_string()), "s", Some("F2:F4"), false));
        edits.insert("F3".to_string(), mk_result(CellValue::Str("b".to_string()), "s", None, true));
        edits.insert("F4".to_string(), mk_result(CellValue::Num(3.5), "n", None, true));
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None, None)).unwrap();
        assert_eq!(out, r#"<x:worksheet><x:sheetData><x:row r="2"><x:c r="F2" cm="1" t="str"><x:f t="array" ref="F2:F4">UNIQUE(C2:C6)</x:f><x:v>a</x:v></x:c></x:row><x:row r="3"><x:c r="F3" t="str"><x:v>b</x:v></x:c></x:row><x:row r="4"><x:c r="F4"><x:v>3.5</x:v></x:c></x:row></x:sheetData></x:worksheet>"#);
    }

    #[test]
    fn test_force_recalc_adds_missing_calc_pr_in_schema_order() {
        let run = |x: &str| force_recalc_on_load(x.as_bytes()).map(|b| String::from_utf8(b).unwrap());
        assert_eq!(run("<w><sheets><s/></sheets></w>").unwrap(), r#"<w><sheets><s/></sheets><calcPr fullCalcOnLoad="1"/></w>"#);
        assert_eq!(
            run("<x:w><x:sheets/><x:sheets></x:sheets><x:externalReferences></x:externalReferences></x:w>").unwrap(),
            r#"<x:w><x:sheets/><x:sheets></x:sheets><x:externalReferences></x:externalReferences><x:calcPr fullCalcOnLoad="1"/></x:w>"#
        );
        assert_eq!(run("<w><sheets></sheets><definedNames></definedNames></w>").unwrap(), r#"<w><sheets></sheets><definedNames></definedNames><calcPr fullCalcOnLoad="1"/></w>"#);
        assert_eq!(run(r#"<w><calcPr calcId="1"/></w>"#).unwrap(), r#"<w><calcPr calcId="1" fullCalcOnLoad="1"/></w>"#);
    }

    #[test]
    fn test_date_styler_clones_non_date_styles_and_preserves_date_styles() {
        let styles = concat!(
            "<styleSheet><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"[$-415]d\\ mmm\\ yy;@\"/></numFmts>",
            "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>",
            "<xf numFmtId=\"164\" fontId=\"1\" fillId=\"0\" borderId=\"2\" xfId=\"0\" applyNumberFormat=\"1\"/>",
            "<xf numFmtId=\"49\" fontId=\"0\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\"><alignment horizontal=\"center\"/></xf></cellXfs></styleSheet>"
        );
        let mut styler = StyleWriter::parse(styles.as_bytes()).expect("parse styles");
        let sheet = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" s=\"2\" t=\"s\"><v>0</v></c><c r=\"B1\" s=\"1\"><v>1</v></c><c r=\"C1\"/></row></sheetData></worksheet>";
        let mut edits = HashMap::new();
        edits.insert("A1".into(), mk_date(45424.0));
        edits.insert("B1".into(), mk_date(45425.0));
        edits.insert("C1".into(), mk_date(45426.0));
        let out = String::from_utf8(patch_sheet_xml(sheet.as_bytes(), &edits, None, Some(&mut styler), None)).unwrap();
        let new_styles = String::from_utf8(styler.apply(styles.as_bytes())).unwrap();

        assert!(out.contains("<c r=\"A1\" s=\"3\"><v>45424</v></c>"));
        assert!(out.contains("<c r=\"B1\" s=\"1\"><v>45425</v></c>"));
        assert!(out.contains("<c r=\"C1\" s=\"4\"><v>45426</v></c>"));
        assert!(new_styles.contains("<cellXfs count=\"5\">"));
        assert!(new_styles.contains("fillId=\"3\""));
        assert!(new_styles.contains("<alignment horizontal=\"center\"/>"));
    }

    #[test]
    fn test_format_only_and_row_heights() {
        let styles = concat!(
            "<styleSheet><fonts count=\"1\"><font><sz val=\"11\"/></font></fonts>",
            "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
            "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs></styleSheet>"
        );
        let mut sw = StyleWriter::parse(styles.as_bytes()).unwrap();
        let sheet = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row><row r=\"5\"><c r=\"A5\"><v>1</v></c></row></sheetData></worksheet>";
        let mut edits = HashMap::new();
        edits.insert(
            "A1".into(),
            CellEdit::FormatOnly {
                fmt: FmtDelta {
                    b: Some(true),
                    fill: Some(Some("#FFFF00".into())),
                    cache_key: "bold-yellow".into(),
                    ..Default::default()
                },
                xf: None,
            },
        );
        let mut rh = BTreeMap::new();
        rh.insert(1, 28.5);
        rh.insert(3, 20.0);
        let out = String::from_utf8(patch_sheet_xml(sheet.as_bytes(), &edits, None, Some(&mut sw), Some(&rh))).unwrap();
        assert!(out.contains("<row r=\"1\" ht=\"28.5\" customHeight=\"1\"><c r=\"A1\" t=\"s\" s=\"1\"><v>0</v></c></row>"));
        assert!(out.contains("<row r=\"3\" ht=\"20\" customHeight=\"1\"/>"));
        assert!(out.contains("<row r=\"5\"><c r=\"A5\"><v>1</v></c></row>"));
    }

    #[test]
    fn test_patch_full_xlsx_roundtrip_with_parse_xlsx() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../scripts/fixtures/excel-parity.xlsx");
        if !path.exists() {
            return;
        }
        let orig = std::fs::read(&path).expect("read fixture");
        let req = br##"{"sheets":{"Lista":{"cells":{"A2":{"t":"s","v":"Nowa wartosc z UTF-8 zolc","fmt":{"b":true,"fill":"#FFF3CD"}},"B2":{"t":"n","v":12345.5},"Z99":{"t":"n","v":77}}}},"layouts":{"Lista":{"cols":{"0":25.5},"rows":{"0":30}}}}"##;
        let patched = patch_xlsx(&orig, req).expect("patch xlsx");
        // Sprawdzamy, że nasz własny parser `parse_xlsx` czyta zapisany plik bez błędów!
        let parsed = crate::xlsx_read::parse_xlsx(&patched).expect("reparse patched xlsx");
        assert!(!parsed.cells_bin.is_empty());
        let strings = String::from_utf8_lossy(&parsed.strings_buf);
        assert!(strings.contains("Nowa wartosc z UTF-8 zolc"));

        // Test zip_list_json + zip_read_entry + zip_repack
        let list = String::from_utf8(zip_list_json(&patched).unwrap()).unwrap();
        assert!(list.contains("xl/workbook.xml"));
        let wb = zip_read_entry(&patched, "xl/workbook.xml").unwrap().unwrap();
        assert!(wb.windows(9).any(|w| w == b"workbook>"));
        let repacked = zip_repack(&patched, br#"{"replace":{"xl/test_extra.xml":"<ok/>"},"remove":[]}"#).unwrap();
        assert_eq!(zip_read_entry(&repacked, "xl/test_extra.xml").unwrap().unwrap(), b"<ok/>");
    }
}
