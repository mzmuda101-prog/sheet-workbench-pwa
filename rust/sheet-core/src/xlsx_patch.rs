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

use crate::xml_scan::{attr_raw, attr_str, local_name, unescape_xml, AttrIter, XmlEvent, XmlScanner};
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
    /// Wyczyść zawartość (`payload === null` lub `payload.clear`): styl `s=` zostaje.
    Clear,
    /// Sam styl dla nowej pustej komórki (`payload.xf` bez pola `t`, np. `row-grow.js`).
    StyleOnly { xf: u32 },
    /// Wartość lub formuła do zapisania.
    Set {
        t: Option<String>,
        v: CellValue,
        f: Option<String>,
        err: Option<String>,
        xf: Option<u32>,
    },
}

fn parse_cell_edit(val: &JsonVal) -> Option<CellEdit> {
    if matches!(val, JsonVal::Null) {
        return Some(CellEdit::Clear);
    }
    let _obj = val.as_obj()?;
    if val.get("clear").and_then(|v| v.as_bool()).unwrap_or(false) {
        return Some(CellEdit::Clear);
    }
    let xf = val.get("xf").and_then(|v| v.as_f64()).and_then(|n| {
        if n.is_finite() && n > 0.0 && n.fract() == 0.0 {
            Some(n as u32)
        } else {
            None
        }
    });
    let t_opt = val.get("t").and_then(|v| v.as_str()).map(|s| s.to_string());
    let f_opt = val
        .get("f")
        .and_then(|v| v.as_str())
        .filter(|s| !s.is_empty())
        .map(|s| s.to_string());

    if t_opt.is_none() && f_opt.is_none() {
        return xf.map(|xf| CellEdit::StyleOnly { xf });
    }

    let v = match val.get("v") {
        Some(JsonVal::Num(n)) => CellValue::Num(*n),
        Some(JsonVal::Bool(b)) => CellValue::Bool(*b),
        Some(JsonVal::Str(s)) => CellValue::Str(s.clone()),
        _ => CellValue::None,
    };
    let err = val.get("err").and_then(|v| v.as_str()).map(|s| s.to_string());

    Some(CellEdit::Set {
        t: t_opt,
        v,
        f: f_opt,
        err,
        xf,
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

    for (k, v) in AttrIter::new(orig_attrs) {
        if k == b"r" || k == b"t" || (drop_cm && k == b"cm") {
            continue;
        }
        if k == b"s" {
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
        out.extend_from_slice(k);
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
// 3. DateStyler (odpowiednik createDateStyler w app/xlsx-patch.js)
//    Gotowy do rozbudowy o pełny StyleWriter w kolejnym etapie.
// ============================================================================

const BUILTIN_DATE_FMT_IDS: [u32; 31] = [
    14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50,
    51, 52, 53, 54, 55, 56, 57, 58,
];

fn is_date_format_code(code: &str) -> bool {
    let mut cleaned = String::with_capacity(code.len());
    let bytes = code.as_bytes();
    let mut i = 0usize;
    let mut in_quote = false;
    let mut in_bracket = false;
    while i < bytes.len() {
        let b = bytes[i];
        if in_quote {
            if b == b'"' {
                in_quote = false;
            }
            i += 1;
            continue;
        }
        if in_bracket {
            if b == b']' {
                in_bracket = false;
            }
            i += 1;
            continue;
        }
        if b == b'"' {
            in_quote = true;
            i += 1;
            continue;
        }
        if b == b'\\' {
            i = (i + 2).min(bytes.len());
            continue;
        }
        if b == b'[' {
            in_bracket = true;
            i += 1;
            continue;
        }
        cleaned.push(b as char);
        i += 1;
    }
    let trimmed = cleaned.trim();
    if trimmed.eq_ignore_ascii_case("general") {
        return false;
    }
    trimmed
        .bytes()
        .any(|b| matches!(b.to_ascii_lowercase(), b'd' | b'm' | b'y' | b'h' | b's'))
}

pub struct DateStyler {
    xfs: Vec<Vec<u8>>,
    custom_fmts: HashMap<u32, String>,
    added: Vec<Vec<u8>>,
    cache: HashMap<usize, u32>,
    cell_xfs_open_start: usize,
    cell_xfs_open_end: usize,
    cell_xfs_close_start: usize,
    cell_xfs_attrs: Vec<u8>,
    cell_xfs_tag_name: Vec<u8>,
}

impl DateStyler {
    pub fn parse(styles_xml: &[u8]) -> Option<Self> {
        let mut custom_fmts = HashMap::new();
        let mut xfs: Vec<Vec<u8>> = Vec::new();

        // Szukamy <numFmt ...> oraz sekcji <cellXfs>...</cellXfs> bajtowo
        let mut pos = 0usize;
        let len = styles_xml.len();
        let mut cell_xfs_open_start = None;
        let mut cell_xfs_open_end = 0usize;
        let mut cell_xfs_close_start = 0usize;
        let mut cell_xfs_attrs = Vec::new();
        let mut cell_xfs_tag_name = Vec::new();
        let mut in_cell_xfs = false;
        let mut xf_start: Option<usize> = None;

        while pos < len {
            let Some(rel_lt) = styles_xml[pos..].iter().position(|&b| b == b'<') else {
                break;
            };
            let lt = pos + rel_lt;
            if lt + 1 >= len {
                break;
            }
            let next = styles_xml[lt + 1];
            if next == b'?' {
                pos = find_seq(styles_xml, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
                continue;
            }
            if next == b'!' {
                if styles_xml[lt..].starts_with(b"<!--") {
                    pos = find_seq(styles_xml, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
                } else {
                    pos = find_tag_end(styles_xml, lt + 2).map(|p| p + 1).unwrap_or(len);
                }
                continue;
            }
            let Some(gt) = find_tag_end(styles_xml, lt + 1) else {
                break;
            };
            let tag_end = gt + 1;

            if next == b'/' {
                let raw_name = trim_ascii(&styles_xml[lt + 2..gt]);
                let lname = local_name(raw_name);
                if in_cell_xfs {
                    if lname == b"xf" {
                        if let Some(xs) = xf_start.take() {
                            xfs.push(styles_xml[xs..tag_end].to_vec());
                        }
                    } else if lname == b"cellXfs" {
                        cell_xfs_close_start = lt;
                        in_cell_xfs = false;
                    }
                }
                pos = tag_end;
                continue;
            }

            let is_empty = gt > lt + 1 && styles_xml[gt - 1] == b'/';
            let content_end = if is_empty { gt - 1 } else { gt };
            let name_start = lt + 1;
            let mut np = name_start;
            while np < content_end && !styles_xml[np].is_ascii_whitespace() {
                np += 1;
            }
            let raw_name = &styles_xml[name_start..np];
            let lname = local_name(raw_name);
            let attrs = &styles_xml[np..content_end];

            if lname == b"numFmt" {
                if let (Some(id_raw), Some(code_raw)) =
                    (attr_raw(attrs, b"numFmtId"), attr_raw(attrs, b"formatCode"))
                {
                    if let Ok(id) = std::str::from_utf8(id_raw).unwrap_or("").parse::<u32>() {
                        custom_fmts.insert(id, unescape_xml(code_raw).into_owned());
                    }
                }
            } else if lname == b"cellXfs" && !is_empty && cell_xfs_open_start.is_none() {
                cell_xfs_open_start = Some(lt);
                cell_xfs_open_end = tag_end;
                cell_xfs_attrs = attrs.to_vec();
                cell_xfs_tag_name = raw_name.to_vec();
                in_cell_xfs = true;
            } else if in_cell_xfs && lname == b"xf" {
                if is_empty {
                    xfs.push(styles_xml[lt..tag_end].to_vec());
                } else {
                    xf_start = Some(lt);
                }
            }

            pos = tag_end;
        }

        let open_start = cell_xfs_open_start?;
        if xfs.is_empty() || cell_xfs_close_start <= cell_xfs_open_end {
            return None;
        }

        Some(DateStyler {
            xfs,
            custom_fmts,
            added: Vec::new(),
            cache: HashMap::new(),
            cell_xfs_open_start: open_start,
            cell_xfs_open_end,
            cell_xfs_close_start,
            cell_xfs_attrs,
            cell_xfs_tag_name,
        })
    }

    fn is_date_xf(&self, xf: &[u8]) -> bool {
        let Some(gt) = find_tag_end(xf, 1) else {
            return false;
        };
        let end = if gt > 1 && xf[gt - 1] == b'/' { gt - 1 } else { gt };
        let mut np = 1usize;
        while np < end && !xf[np].is_ascii_whitespace() {
            np += 1;
        }
        let attrs = &xf[np..end];
        let fmt_id = attr_raw(attrs, b"numFmtId")
            .and_then(|v| std::str::from_utf8(v).ok())
            .and_then(|s| s.parse::<u32>().ok())
            .unwrap_or(0);
        if BUILTIN_DATE_FMT_IDS.contains(&fmt_id) {
            return true;
        }
        self.custom_fmts
            .get(&fmt_id)
            .map(|c| is_date_format_code(c))
            .unwrap_or(false)
    }

    pub fn ensure(&mut self, s_idx: u32) -> u32 {
        let i = if (s_idx as usize) < self.xfs.len() {
            s_idx as usize
        } else {
            0
        };
        if self.is_date_xf(&self.xfs[i]) {
            return i as u32;
        }
        if let Some(&cached) = self.cache.get(&i) {
            return cached;
        }
        let orig = &self.xfs[i];
        let gt = find_tag_end(orig, 1).unwrap_or(orig.len().saturating_sub(1));
        let is_empty = gt > 1 && orig[gt - 1] == b'/';
        let head_end = if is_empty { gt - 1 } else { gt };

        let mut np = 1usize;
        while np < head_end && !orig[np].is_ascii_whitespace() {
            np += 1;
        }
        let tag_name = &orig[1..np];
        let attrs = &orig[np..head_end];

        let mut clone = Vec::with_capacity(orig.len() + 32);
        clone.push(b'<');
        clone.extend_from_slice(tag_name);

        let mut wrote_num_fmt = false;
        let mut wrote_apply = false;
        for (k, v) in AttrIter::new(attrs) {
            if k == b"numFmtId" {
                clone.extend_from_slice(b" numFmtId=\"14\"");
                wrote_num_fmt = true;
            } else if k == b"applyNumberFormat" {
                clone.extend_from_slice(b" applyNumberFormat=\"1\"");
                wrote_apply = true;
            } else {
                clone.push(b' ');
                clone.extend_from_slice(k);
                clone.extend_from_slice(b"=\"");
                clone.extend_from_slice(v);
                clone.push(b'"');
            }
        }
        if !wrote_num_fmt {
            clone.extend_from_slice(b" numFmtId=\"14\"");
        }
        if !wrote_apply {
            clone.extend_from_slice(b" applyNumberFormat=\"1\"");
        }
        clone.extend_from_slice(&orig[head_end..]);

        let idx = (self.xfs.len() + self.added.len()) as u32;
        self.added.push(clone);
        self.cache.insert(i, idx);
        idx
    }

    pub fn changed(&self) -> bool {
        !self.added.is_empty()
    }

    pub fn apply(&self, orig_xml: &[u8]) -> Vec<u8> {
        if self.added.is_empty() {
            return orig_xml.to_vec();
        }
        let total = self.xfs.len() + self.added.len();
        let added_len: usize = self.added.iter().map(|v| v.len()).sum();
        let mut out = Vec::with_capacity(orig_xml.len() + added_len + 32);

        out.extend_from_slice(&orig_xml[..self.cell_xfs_open_start]);
        out.push(b'<');
        out.extend_from_slice(&self.cell_xfs_tag_name);
        let mut wrote_count = false;
        for (k, v) in AttrIter::new(&self.cell_xfs_attrs) {
            if k == b"count" {
                out.extend_from_slice(b" count=\"");
                out.extend_from_slice(total.to_string().as_bytes());
                out.push(b'"');
                wrote_count = true;
            } else {
                out.push(b' ');
                out.extend_from_slice(k);
                out.extend_from_slice(b"=\"");
                out.extend_from_slice(v);
                out.push(b'"');
            }
        }
        if !wrote_count {
            out.extend_from_slice(b" count=\"");
            out.extend_from_slice(total.to_string().as_bytes());
            out.push(b'"');
        }
        out.push(b'>');
        out.extend_from_slice(&orig_xml[self.cell_xfs_open_end..self.cell_xfs_close_start]);
        for xf in &self.added {
            out.extend_from_slice(xf);
        }
        out.extend_from_slice(&orig_xml[self.cell_xfs_close_start..]);
        out
    }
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
    /// Pozycja `</row>` (gdy normalny) albo `open_close_pos + 2` (gdy samozamykający).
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
    let mut cur_cell_open: Option<(String, u32, usize, usize, usize)> = None;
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
                if let Some((ref_str, col_idx, c_start, a_start, a_end)) = cur_cell_open.take() {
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
                            shared_si: None,
                            shared_f_range: None,
                            shared_f_text: None,
                        });
                    } else {
                        cur_cell_open = Some((ref_str, col_idx, lt, np, content_end));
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

/// Generuje XML dla jednej komórki (z opcjonalnym prefiksem przestrzeni nazw, np. `b"x:"`).
fn build_cell_xml(
    prefix: &[u8],
    ref_str: &str,
    edit: &CellEdit,
    orig_attrs: &[u8],
    existing: bool,
    mut date_styler: Option<&mut DateStyler>,
) -> Option<Vec<u8>> {
    match edit {
        CellEdit::Clear => {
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
        CellEdit::Set { t, v, f, err, xf } => {
            // Bazowy styl dla nowej komórki (z `xf`) albo z istniejących atrybutów
            let base_s = if existing {
                extract_style_idx(orig_attrs)
            } else {
                *xf
            };
            let is_date = t.as_deref() == Some("d");
            let (final_s, replace_s) = if is_date {
                if let Some(styler) = date_styler.as_deref_mut() {
                    let cur = base_s.unwrap_or(0);
                    let next = styler.ensure(cur);
                    (Some(next), true)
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
                let mut out = Vec::with_capacity(formula_clean.len() + v_xml.len() + 64);
                out.push(b'<');
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"c r=\"");
                out.extend_from_slice(ref_str.as_bytes());
                out.push(b'"');
                out.extend_from_slice(&attrs_bytes);
                out.extend_from_slice(b"><");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"f>");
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
                        rebuild_cell_attrs(base_attrs, final_s, replace_s, false, Some("e"));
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
            let attrs_bytes = rebuild_cell_attrs(base_attrs, final_s, replace_s, false, t_attr);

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
    let attrs_bytes = rebuild_cell_attrs(base_attrs, final_s, replace_s, false, Some("inlineStr"));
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

/// Nanosi edycje komórek na XML arkusza. Poza `<sheetData>` XML jest bajt-identyczny!
pub fn patch_sheet_xml(
    xml: &[u8],
    edits: &HashMap<String, CellEdit>,
    formula_map: Option<&HashMap<String, String>>,
    mut date_styler: Option<&mut DateStyler>,
) -> Vec<u8> {
    if edits.is_empty() {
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

    // 1a. Od-dzielanie grup formuł dzielonych (`t="shared"`), których dotknęła jakakolwiek edycja.
    for members in shared_groups.values() {
        let touched = members.iter().any(|&ci| edits.contains_key(&cells[ci].ref_str));
        if !touched {
            continue;
        }
        for &ci in members {
            let c = &cells[ci];
            // Komórki bezpośrednio edytowane dostaną swoją nową treść w kroku 1b.
            if edits.contains_key(&c.ref_str) {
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

    // 1b. Właściwe edycje użytkownika: zamiany istniejących komórek vs wstawienia nowych.
    // Nowe komórki grupujemy po `row_num` w `BTreeMap` (rosnąco po numerze wiersza).
    let mut inserts_by_row: BTreeMap<u32, Vec<(u32, Vec<u8>)>> = BTreeMap::new();

    // Sortujemy klucze edycji dla deterministycznego przydzielania indeksów stylów dat.
    let mut edit_keys: Vec<&String> = edits.keys().collect();
    edit_keys.sort();

    for ref_str in edit_keys {
        let edit = &edits[ref_str];
        if let Some(&ci) = cell_index.get(ref_str.as_str()) {
            let c = &cells[ci];
            let orig_attrs = &inner[c.attrs_start..c.attrs_end];
            if let Some(new_xml) = build_cell_xml(
                prefix,
                ref_str,
                edit,
                orig_attrs,
                true,
                date_styler.as_deref_mut(),
            ) {
                cell_replacements.insert(ci, new_xml);
            }
        } else if let Some((row_num, col_idx)) = parse_cell_ref(ref_str.as_bytes()) {
            if let Some(new_xml) = build_cell_xml(
                prefix,
                ref_str,
                edit,
                b"",
                false,
                date_styler.as_deref_mut(),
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

    if cell_replacements.is_empty() && inserts_by_row.is_empty() {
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
            .sum::<usize>();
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
                write_new_row(&mut out, prefix, r_num, &new_cells);
            } else {
                break;
            }
        }

        // Sprawdzamy, czy bieżący wiersz ma wstawienia lub zamiany komórek
        let row_inserts: Option<Vec<(u32, Vec<u8>)>> = match ins_iter.peek() {
            Some(&(ins_r, _)) if ins_r == row.row_num => Some(ins_iter.next().unwrap().1),
            _ => None,
        };
        let has_repl = (row.cell_start_idx..row.cell_end_idx)
            .any(|ci| cell_replacements.contains_key(&ci));

        if row_inserts.is_none() && !has_repl {
            // Cały wiersz nietknięty — kopiowany hurtowo przy następnej zmianie lub na końcu!
            continue;
        }

        if row.is_self_closing {
            if let Some(new_cells) = row_inserts {
                // Rozwijamy `<row r="5" ht="20"/>` -> `<row r="5" ht="20"><c .../></row>`
                out.extend_from_slice(&inner[cursor..row.open_close_pos]);
                out.push(b'>');
                for (_, cxml) in new_cells {
                    out.extend_from_slice(&cxml);
                }
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                out.extend_from_slice(b"row>");
                cursor = row.end;
            }
            continue;
        }

        // Normalny otwarty wiersz: przechodzimy po jego komórkach i wplatamy wstawienia w kolejności kolumn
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
        write_new_row(&mut out, prefix, r_num, &new_cells);
    }

    if span.was_self_closing {
        out.extend_from_slice(b"</");
        out.extend_from_slice(prefix);
        out.extend_from_slice(b"sheetData>");
    }
    out.extend_from_slice(span.after);
    out
}

fn write_new_row(out: &mut Vec<u8>, prefix: &[u8], r_num: u32, cells: &[(u32, Vec<u8>)]) {
    out.push(b'<');
    out.extend_from_slice(prefix);
    out.extend_from_slice(b"row r=\"");
    out.extend_from_slice(r_num.to_string().as_bytes());
    out.extend_from_slice(b"\">");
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
            for (k, v) in AttrIter::new(attrs) {
                if k == b"fullCalcOnLoad" {
                    out.extend_from_slice(b" fullCalcOnLoad=\"1\"");
                    wrote = true;
                } else {
                    out.push(b' ');
                    out.extend_from_slice(k);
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

    // Parsujemy edycje per arkusz i sprawdzamy, czy jakakolwiek edycja zapisuje datę
    let mut sheet_jobs: Vec<(String, HashMap<String, CellEdit>, HashMap<String, String>)> =
        Vec::new();
    let mut needs_date_styler = false;

    if let Some(sheets_entries) = req.get("sheets").and_then(|v| v.as_obj()) {
        for (sheet_name, sheet_val) in sheets_entries {
            let mut edits = HashMap::new();
            if let Some(cells_entries) = sheet_val.get("cells").and_then(|v| v.as_obj()) {
                for (ref_str, cell_val) in cells_entries {
                    if let Some(edit) = parse_cell_edit(cell_val) {
                        if let CellEdit::Set { t: Some(ref ts), .. } = edit {
                            if ts == "d" {
                                needs_date_styler = true;
                            }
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

    // DateStyler ładujemy tylko wtedy, gdy przynajmniej jedna edycja zapisuje datę (`t="d"`).
    let mut styles_path: Option<String> = None;
    let mut styles_xml: Option<Vec<u8>> = None;
    let mut date_styler: Option<DateStyler> = None;

    if needs_date_styler {
        let candidate = rel_styles_path
            .filter(|p| zip.has_entry(p))
            .or_else(|| zip.has_entry("xl/styles.xml").then(|| "xl/styles.xml".to_string()));
        if let Some(sp) = candidate {
            if let Some(sbytes) = zip.read_bytes(&sp)? {
                date_styler = DateStyler::parse(&sbytes);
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
        let f_opt = if fmaps.is_empty() { None } else { Some(fmaps) };
        let patched = patch_sheet_xml(&sheet_xml, edits, f_opt, date_styler.as_mut());
        touched = true;
        if patched != sheet_xml {
            patcher.replace_or_add(sheet_path, patched);
        }
    }

    if let (Some(styler), Some(sp), Some(sxml)) = (date_styler, styles_path, styles_xml) {
        if styler.changed() {
            patcher.replace_or_add(&sp, styler.apply(&sxml));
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
        }
    }

    fn mk_num(n: f64) -> CellEdit {
        CellEdit::Set {
            t: Some("n".into()),
            v: CellValue::Num(n),
            f: None,
            err: None,
            xf: None,
        }
    }

    fn mk_date(serial: f64) -> CellEdit {
        CellEdit::Set {
            t: Some("d".into()),
            v: CellValue::Num(serial),
            f: None,
            err: None,
            xf: None,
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
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None)).unwrap();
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
        edits.insert("A1".into(), CellEdit::Clear);
        edits.insert("B1".into(), CellEdit::Clear);
        edits.insert("C1".into(), CellEdit::Clear);
        let out = String::from_utf8(patch_sheet_xml(xml.as_bytes(), &edits, None, None)).unwrap();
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
        let out1 = String::from_utf8(patch_sheet_xml(xml1.as_bytes(), &e1, None, None)).unwrap();
        assert!(out1.contains("<row r=\"5\" ht=\"20\" customHeight=\"1\"><c r=\"B5\"><v>7</v></c></row><row r=\"6\"><c r=\"A6\"><v>1</v></c></row>"));

        // 2) Prefiks x: (OpenXML SDK)
        let x = "<?xml version=\"1.0\"?><x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">";
        let xml2 = format!("{x}<x:sheetData><x:row r=\"1\"><x:c r=\"A1\"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>");
        let mut e2 = HashMap::new();
        e2.insert("A1".into(), mk_num(2.0));
        e2.insert("B1".into(), mk_num(3.0));
        let out2 = String::from_utf8(patch_sheet_xml(xml2.as_bytes(), &e2, None, None)).unwrap();
        assert!(out2.contains("<x:c r=\"A1\"><x:v>2</x:v></x:c><x:c r=\"B1\"><x:v>3</x:v></x:c></x:row></x:sheetData>"));

        // 3) Atrybut r= po innym atrybucie
        let xml3 = format!("{w}<sheetData><row spans=\"1:1\" r=\"1\"><c s=\"1\" r=\"A1\"><v>1</v></c></row></sheetData></worksheet>");
        let mut e3 = HashMap::new();
        e3.insert("A1".into(), mk_num(9.0));
        let out3 = String::from_utf8(patch_sheet_xml(xml3.as_bytes(), &e3, None, None)).unwrap();
        assert_eq!(out3.matches("r=\"A1\"").count(), 1);
        assert!(out3.contains("<c r=\"A1\" s=\"1\"><v>9</v></c>"));

        // 4) Pusty <sheetData/>
        let xml4 = format!("{w}<sheetData/></worksheet>");
        let mut e4 = HashMap::new();
        e4.insert("C3".into(), mk_num(4.0));
        let out4 = String::from_utf8(patch_sheet_xml(xml4.as_bytes(), &e4, None, None)).unwrap();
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
        let out = String::from_utf8(patch_sheet_xml(src.as_bytes(), &edits, Some(&fmaps), None)).unwrap();
        assert!(!out.contains("&amp;amp;"));
        assert!(!out.contains("&amp;gt;"));
        assert!(!out.contains("t=\"shared\""));
        assert!(out.contains("<c r=\"C1\" t=\"str\"><f>IF(A1&gt;0,A1&amp;\" &lt;x&gt; \"&amp;\"q\",\"\")</f><v>a</v></c>"));
    }

    #[test]
    fn test_date_styler_clones_non_date_styles_and_preserves_date_styles() {
        let styles = concat!(
            "<styleSheet><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"[$-415]d\\ mmm\\ yy;@\"/></numFmts>",
            "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>",
            "<xf numFmtId=\"164\" fontId=\"1\" fillId=\"0\" borderId=\"2\" xfId=\"0\" applyNumberFormat=\"1\"/>",
            "<xf numFmtId=\"49\" fontId=\"0\" fillId=\"3\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\"><alignment horizontal=\"center\"/></xf></cellXfs></styleSheet>"
        );
        let mut styler = DateStyler::parse(styles.as_bytes()).expect("parse styles");
        let sheet = "<worksheet><sheetData><row r=\"1\"><c r=\"A1\" s=\"2\" t=\"s\"><v>0</v></c><c r=\"B1\" s=\"1\"><v>1</v></c><c r=\"C1\"/></row></sheetData></worksheet>";
        let mut edits = HashMap::new();
        edits.insert("A1".into(), mk_date(45424.0));
        edits.insert("B1".into(), mk_date(45425.0));
        edits.insert("C1".into(), mk_date(45426.0));
        let out = String::from_utf8(patch_sheet_xml(sheet.as_bytes(), &edits, None, Some(&mut styler))).unwrap();
        let new_styles = String::from_utf8(styler.apply(styles.as_bytes())).unwrap();

        assert!(out.contains("<c r=\"A1\" s=\"3\"><v>45424</v></c>"));
        assert!(out.contains("<c r=\"B1\" s=\"1\"><v>45425</v></c>"));
        assert!(out.contains("<c r=\"C1\" s=\"4\"><v>45426</v></c>"));
        assert!(new_styles.contains("<cellXfs count=\"5\">"));
        assert!(new_styles.contains("fillId=\"3\""));
        assert!(new_styles.contains("<alignment horizontal=\"center\"/>"));
    }

    #[test]
    fn test_patch_full_xlsx_roundtrip_with_parse_xlsx() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../scripts/fixtures/excel-parity.xlsx");
        if !path.exists() {
            return;
        }
        let orig = std::fs::read(&path).expect("read fixture");
        let req = br#"{"sheets":{"Lista":{"cells":{"A2":{"t":"s","v":"Nowa wartosc z UTF-8 zolc"},"B2":{"t":"n","v":12345.5},"Z99":{"t":"n","v":77}}}}}"#;
        let patched = patch_xlsx(&orig, req).expect("patch xlsx");
        // Sprawdzamy, że nasz własny parser `parse_xlsx` czyta zapisany plik bez błędów!
        let parsed = crate::xlsx_read::parse_xlsx(&patched).expect("reparse patched xlsx");
        assert!(!parsed.cells_bin.is_empty());
        let strings = String::from_utf8_lossy(&parsed.strings_buf);
        assert!(strings.contains("Nowa wartosc z UTF-8 zolc"));
    }
}
