// Główny strumieniowy parser plików .xlsx (OOXML) w Rust.
//
// Jedno rozpakowanie ZIP → równoczesne wyciągnięcie:
//   - arkuszy, komórek (z rozwinięciem shared formulas), formatów i stylów (CellXf/Fonts/Fills/Borders),
//   - mapy indeksów stylów (`xf` w każdym rekordzie komórki → odpada `buildStyleIndexMap` w JSZip!),
//   - palety motywu (`theme1.xml`), nazw zdefiniowanych (`definedNames`),
//   - scaleń, szerokości kolumn, wysokości wierszy, autofiltra, hiperłączy, notatek (zwykłych i wątkowych),
//   - aktywnej zakładki, zablokowanych okienek (`frozenRows`/`frozenCols`) i ustawień widoku (`sheetViews`).
//
// Format wyjścia (3 płaskie bufory do błyskawicznego odczytu w JS bez `JSON.parse` na komórkach):
//   1. `meta_json`: mały JSON z metadanymi skoroszytu, stylami, motywem i opisem arkuszy.
//   2. `strings_buf`: jeden ciągły bufor UTF-8 ze wszystkimi tekstami (sharedStrings + inline + formuły).
//   3. `cells_bin`: zwarty binarny strumień komórek wszystkich arkuszy:
//      Dla każdego arkusza: `cell_count: u32`, potem `cell_count` rekordów:
//        - `row: u32`, `col: u16`, `xf: i16` (-1 gdy brak), `flags: u8`
//          - bits 0..3 = typ: 0=empty(z), 1=num(n), 2=date(d), 3=sharedStr(s), 4=inlineStr(s), 5=bool(b), 6=err(e)
//          - bit 4 (0x10) = ma formułę (`f_off: u32, f_len: u32` w `strings_buf`)
//        - payload wg typu:
//          - 0 (empty): 0 B
//          - 1 (num) / 2 (date): `f64` (8 B LE)
//          - 3 (sharedStr): `u32` (indeks do tablicy `sharedStrings`)
//          - 4 (inlineStr) / 6 (err): `off: u32, len: u32` w `strings_buf`
//          - 5 (bool): `u8` (0 lub 1)

use crate::formula_shift::{parse_cell_ref, parse_range, shift_formula};
use crate::styles::{
    is_date_num_fmt, json_comma, json_escape, json_kv_bool, json_kv_f64, json_kv_i32, json_kv_str,
    json_kv_u32, parse_styles, parse_theme, resolve_num_fmt, write_styles_json, WorkbookStyles,
};
use crate::xml_scan::{attr_raw, attr_str as attr_val, local_name, unescape_xml, AttrIter, XmlEvent, XmlScanner};
use crate::zip_reader::ZipArchive;
use std::collections::HashMap;

pub struct ParsedWorkbook {
    pub meta_json: Vec<u8>,
    pub strings_buf: Vec<u8>,
    pub shared_offsets: Vec<u32>, // pary [off, len] dla każdego sharedString
    pub cells_bin: Vec<u8>,
}

struct SheetMeta {
    name: String,
    sheet_id: String,
    rid: String,
    hidden: u8, // 0=visible, 1=hidden, 2=veryHidden
    path: String,
}

struct DefinedName {
    name: String,
    sheet: Option<u32>,
    hidden: bool,
    ref_expr: String,
}

struct ColMeta {
    min: u32,
    max: u32,
    width: Option<f64>,
    hidden: bool,
    custom_width: bool,
}

struct RowMeta {
    row0: u32,
    hpt: Option<f64>,
    hidden: bool,
}

struct CommentEntry {
    cell_ref: String,
    author: String,
    text: String,
    threaded: bool,
}

struct HyperlinkEntry {
    cell_ref: String,
    target: String,
}

struct SheetViewInfo {
    top_left: String,
    default_row_pt: f64,
    frozen: bool,
    zoom: f64,
    frozen_rows: u32,
    frozen_cols: u32,
}

impl Default for SheetViewInfo {
    fn default() -> Self {
        Self {
            top_left: String::new(),
            default_row_pt: 0.0,
            frozen: false,
            zoom: 1.0,
            frozen_rows: 0,
            frozen_cols: 0,
        }
    }
}

struct SharedFormulaMaster {
    base_row: u32,
    base_col: u32,
    formula: String,
}

fn parse_rels(xml: &[u8]) -> HashMap<String, (String, String)> {
    let mut map = HashMap::new();
    let mut scanner = XmlScanner::new(xml);
    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Empty { name, attrs } | XmlEvent::Start { name, attrs }
                if local_name(name) == b"Relationship" =>
            {
                if let (Some(id), Some(target)) = (attr_val(attrs, b"Id"), attr_val(attrs, b"Target")) {
                    let rtype = attr_val(attrs, b"Type").unwrap_or_default();
                    map.insert(id, (target, rtype));
                }
            }
            _ => {}
        }
    }
    map
}

fn resolve_rel_path(base_dir: &str, target: &str) -> String {
    if target.starts_with('/') {
        return target.trim_start_matches('/').to_string();
    }
    let mut parts: Vec<&str> = base_dir.split('/').filter(|s| !s.is_empty()).collect();
    for seg in target.split('/') {
        match seg {
            "" | "." => {}
            ".." => { parts.pop(); }
            s => parts.push(s),
        }
    }
    parts.join("/")
}

fn parse_workbook_xml(
    xml: &[u8],
    rels: &HashMap<String, (String, String)>,
) -> (Vec<SheetMeta>, Vec<DefinedName>, i32, bool) {
    let mut sheets = Vec::new();
    let mut names = Vec::new();
    let mut active_tab: i32 = -1;
    let mut date1904 = false;

    let mut scanner = XmlScanner::new(xml);
    let mut cur_name: Option<DefinedName> = None;

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name, attrs } | XmlEvent::Empty { name, attrs } => {
                match local_name(name) {
                    b"workbookPr" => {
                        if let Some(v) = attr_val(attrs, b"date1904") {
                            date1904 = v == "1" || v.eq_ignore_ascii_case("true");
                        }
                    }
                    b"workbookView" => {
                        if let Some(v) = attr_val(attrs, b"activeTab").and_then(|s| s.parse::<i32>().ok()) {
                            active_tab = v;
                        }
                    }
                    b"sheet" => {
                        if let (Some(sname), Some(rid)) = (attr_val(attrs, b"name"), attr_val(attrs, b"id")) {
                            let sheet_id = attr_val(attrs, b"sheetId").unwrap_or_default();
                            let hidden = match attr_val(attrs, b"state").as_deref() {
                                Some("hidden") => 1,
                                Some("veryHidden") => 2,
                                _ => 0,
                            };
                            let path = rels
                                .get(&rid)
                                .map(|(t, _)| resolve_rel_path("xl", t))
                                .unwrap_or_default();
                            sheets.push(SheetMeta { name: sname, sheet_id, rid, hidden, path });
                        }
                    }
                    b"definedName" => {
                        if let Some(dname) = attr_val(attrs, b"name") {
                            let sheet = attr_val(attrs, b"localSheetId").and_then(|s| s.parse::<u32>().ok());
                            let hidden = attr_val(attrs, b"hidden")
                                .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                                .unwrap_or(false);
                            cur_name = Some(DefinedName {
                                name: dname,
                                sheet,
                                hidden,
                                ref_expr: String::new(),
                            });
                        }
                    }
                    _ => {}
                }
            }
            XmlEvent::Text(t) => {
                if let Some(ref mut dn) = cur_name {
                    dn.ref_expr.push_str(&unescape_xml(t));
                }
            }
            XmlEvent::CData(t) => {
                if let Some(ref mut dn) = cur_name {
                    dn.ref_expr.push_str(&String::from_utf8_lossy(t));
                }
            }
            XmlEvent::End { name } if local_name(name) == b"definedName" => {
                if let Some(dn) = cur_name.take() {
                    names.push(dn);
                }
            }
            _ => {}
        }
    }
    (sheets, names, active_tab, date1904)
}

/// Parsuje `xl/sharedStrings.xml` prosto do ciągłego bufora `strings_buf` + tablicy par `[off, len]`.
fn parse_shared_strings(xml: &[u8], strings_buf: &mut Vec<u8>) -> Vec<u32> {
    let mut offsets = Vec::with_capacity(1024);
    let mut scanner = XmlScanner::new(xml);

    let mut in_si = false;
    let mut in_t = false;
    let mut in_phonetic = false;
    let mut cur_start: usize = 0;

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name, .. } => match local_name(name) {
                b"si" => {
                    in_si = true;
                    cur_start = strings_buf.len();
                }
                b"rPh" => in_phonetic = true,
                b"t" if in_si && !in_phonetic => in_t = true,
                _ => {}
            },
            XmlEvent::Empty { name, .. } => {
                if local_name(name) == b"si" {
                    let off = strings_buf.len() as u32;
                    offsets.push(off);
                    offsets.push(0);
                }
            }
            XmlEvent::Text(t) if in_t => {
                let s = unescape_xml(t);
                strings_buf.extend_from_slice(s.as_bytes());
            }
            XmlEvent::CData(t) if in_t => {
                strings_buf.extend_from_slice(t);
            }
            XmlEvent::End { name } => match local_name(name) {
                b"t" => in_t = false,
                b"rPh" => in_phonetic = false,
                b"si" if in_si => {
                    in_si = false;
                    let len = strings_buf.len() - cur_start;
                    offsets.push(cur_start as u32);
                    offsets.push(len as u32);
                }
                _ => {}
            },
            _ => {}
        }
    }
    offsets
}

fn parse_comments_xml(xml: &[u8]) -> Vec<CommentEntry> {
    let mut authors: Vec<String> = Vec::new();
    let mut out = Vec::new();
    let mut scanner = XmlScanner::new(xml);

    let mut in_author = false;
    let mut cur_author = String::new();
    let mut cur_ref: Option<String> = None;
    let mut cur_author_id: usize = 0;
    let mut in_t = false;
    let mut cur_text = String::new();

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name, attrs } => match local_name(name) {
                b"author" => {
                    in_author = true;
                    cur_author.clear();
                }
                b"comment" => {
                    cur_ref = attr_val(attrs, b"ref");
                    cur_author_id = attr_val(attrs, b"authorId").and_then(|s| s.parse().ok()).unwrap_or(0);
                    cur_text.clear();
                }
                b"t" if cur_ref.is_some() => in_t = true,
                _ => {}
            },
            XmlEvent::Text(t) => {
                if in_author { cur_author.push_str(&unescape_xml(t)); }
                else if in_t { cur_text.push_str(&unescape_xml(t)); }
            }
            XmlEvent::CData(t) => {
                if in_t { cur_text.push_str(&String::from_utf8_lossy(t)); }
            }
            XmlEvent::End { name } => match local_name(name) {
                b"author" => {
                    in_author = false;
                    authors.push(cur_author.clone());
                }
                b"t" => in_t = false,
                b"comment" => {
                    if let Some(r) = cur_ref.take() {
                        let a = authors.get(cur_author_id).cloned().unwrap_or_default();
                        out.push(CommentEntry { cell_ref: r, author: a, text: cur_text.clone(), threaded: false });
                    }
                }
                _ => {}
            },
            _ => {}
        }
    }
    out
}

fn parse_persons_xml(xml: &[u8]) -> HashMap<String, String> {
    let mut map = HashMap::new();
    let mut scanner = XmlScanner::new(xml);
    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Empty { name, attrs } | XmlEvent::Start { name, attrs }
                if local_name(name) == b"person" =>
            {
                if let (Some(id), Some(dname)) = (attr_val(attrs, b"id"), attr_val(attrs, b"displayName")) {
                    map.insert(id, dname);
                }
            }
            _ => {}
        }
    }
    map
}

fn parse_threaded_comments_xml(xml: &[u8], persons: &HashMap<String, String>) -> Vec<CommentEntry> {
    let mut out = Vec::new();
    let mut scanner = XmlScanner::new(xml);

    let mut cur_ref: Option<String> = None;
    let mut cur_author = String::new();
    let mut in_text = false;
    let mut cur_text = String::new();

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name, attrs } => match local_name(name) {
                b"threadedComment" => {
                    cur_ref = attr_val(attrs, b"ref");
                    cur_author = attr_val(attrs, b"personId")
                        .and_then(|pid| persons.get(&pid).cloned())
                        .unwrap_or_default();
                    cur_text.clear();
                }
                b"text" if cur_ref.is_some() => in_text = true,
                _ => {}
            },
            XmlEvent::Text(t) if in_text => cur_text.push_str(&unescape_xml(t)),
            XmlEvent::CData(t) if in_text => cur_text.push_str(&String::from_utf8_lossy(t)),
            XmlEvent::End { name } => match local_name(name) {
                b"text" => in_text = false,
                b"threadedComment" => {
                    if let Some(r) = cur_ref.take() {
                        out.push(CommentEntry { cell_ref: r, author: cur_author.clone(), text: cur_text.clone(), threaded: true });
                    }
                }
                _ => {}
            },
            _ => {}
        }
    }
    out
}

#[inline(always)]
fn push_string(strings_buf: &mut Vec<u8>, s: &str) -> (u32, u32) {
    let off = strings_buf.len() as u32;
    let bytes = s.as_bytes();
    strings_buf.extend_from_slice(bytes);
    (off, bytes.len() as u32)
}

#[inline(always)]
fn push_u32(buf: &mut Vec<u8>, v: u32) {
    buf.extend_from_slice(&v.to_le_bytes());
}

#[inline(always)]
fn push_u16(buf: &mut Vec<u8>, v: u16) {
    buf.extend_from_slice(&v.to_le_bytes());
}

#[inline(always)]
fn push_i16(buf: &mut Vec<u8>, v: i16) {
    buf.extend_from_slice(&v.to_le_bytes());
}

#[inline(always)]
fn push_f64(buf: &mut Vec<u8>, v: f64) {
    buf.extend_from_slice(&v.to_le_bytes());
}

struct ParsedSheetInfo {
    dim_ref: String,
    merges: Vec<(u32, u32, u32, u32)>,
    cols: Vec<ColMeta>,
    rows: Vec<RowMeta>,
    autofilter: Option<String>,
    hyperlinks: Vec<HyperlinkEntry>,
    comments: Vec<CommentEntry>,
    view: SheetViewInfo,
}

fn parse_sheet_xml(
    xml: &[u8],
    sheet_rels: &HashMap<String, (String, String)>,
    styles: &WorkbookStyles,
    is_date_xf: &[bool],
    strings_buf: &mut Vec<u8>,
    cells_bin: &mut Vec<u8>,
) -> ParsedSheetInfo {
    let mut info = ParsedSheetInfo {
        dim_ref: String::new(),
        merges: Vec::new(),
        cols: Vec::new(),
        rows: Vec::new(),
        autofilter: None,
        hyperlinks: Vec::new(),
        comments: Vec::new(),
        view: SheetViewInfo::default(),
    };

    // Miejsce na `cell_count: u32` na początku bloku arkusza — uzupełnimy na końcu.
    let count_pos = cells_bin.len();
    push_u32(cells_bin, 0);
    let mut cell_count: u32 = 0;

    let mut scanner = XmlScanner::new(xml);

    let mut shared_masters: HashMap<u32, SharedFormulaMaster> = HashMap::new();
    let mut cur_row0: u32 = 0;
    let mut next_col0: u32 = 0;
    let mut min_r = u32::MAX;
    let mut min_c = u32::MAX;
    let mut max_r: u32 = 0;
    let mut max_c: u32 = 0;

    // Stan aktualnie parsowanej komórki `<c>`
    let mut in_cell = false;
    let mut c_row: u32 = 0;
    let mut c_col: u32 = 0;
    let mut c_xf: i16 = -1;
    let mut c_type: u8 = 0; // 0=auto/num, 1=s(shared), 2=str, 3=inlineStr, 4=b, 5=e, 6=d(ISO)
    let mut in_v = false;
    let mut in_f = false;
    let mut in_is = false;
    let mut in_is_t = false;
    let mut v_text = String::new();
    let mut f_text = String::new();
    let mut f_shared_si: Option<u32> = None;
    let mut f_shared_is_master = false;
    let mut f_array_ref: Option<String> = None;
    let mut has_f = false;
    let mut is_text = String::new();

    let mut view_tl = String::new();
    let mut pane_tl = String::new();
    let mut pane_has_x = false;

    let mut emit_cell = |c_row: u32,
                         c_col: u32,
                         c_xf: i16,
                         c_type: u8,
                         v_text: &str,
                         is_text: &str,
                         has_f: bool,
                         f_text: &str,
                         f_shared_si: Option<u32>,
                         f_shared_is_master: bool,
                         f_array_ref: Option<&str>,
                         shared_masters: &mut HashMap<u32, SharedFormulaMaster>,
                         strings_buf: &mut Vec<u8>,
                         cells_bin: &mut Vec<u8>| {
        // Rozwiń shared formula, jeśli ta komórka ma `<f t="shared" si="N"/>`
        let resolved_f: Option<String> = if has_f {
            if let Some(si) = f_shared_si {
                if f_shared_is_master && !f_text.is_empty() {
                    shared_masters.insert(
                        si,
                        SharedFormulaMaster {
                            base_row: c_row,
                            base_col: c_col,
                            formula: f_text.to_string(),
                        },
                    );
                    Some(f_text.to_string())
                } else if !f_text.is_empty() {
                    Some(f_text.to_string())
                } else if let Some(m) = shared_masters.get(&si) {
                    let dr = (c_row as i32) - (m.base_row as i32);
                    let dc = (c_col as i32) - (m.base_col as i32);
                    Some(shift_formula(&m.formula, dr, dc))
                } else {
                    None
                }
            } else if !f_text.is_empty() {
                Some(f_text.to_string())
            } else {
                None
            }
        } else {
            None
        };

        // Wyznacz typ binarny (0=z, 1=n, 2=d, 3=sharedStr, 4=inlineStr, 5=b, 6=e)
        let mut num_val: f64 = 0.0;
        let mut s_idx: u32 = 0;
        let mut str_slice: Option<&str> = None;
        let mut bool_val: u8 = 0;

        let bin_type: u8 = match c_type {
            1 => {
                // sharedString
                if let Ok(idx) = v_text.trim().parse::<u32>() {
                    s_idx = idx;
                    3
                } else {
                    0
                }
            }
            2 => {
                // formula string result (`t="str"`)
                str_slice = Some(v_text);
                4
            }
            3 => {
                // inlineStr
                str_slice = Some(is_text);
                4
            }
            4 => {
                // boolean
                if v_text.is_empty() {
                    0
                } else {
                    bool_val = if v_text.trim() == "1" || v_text.trim().eq_ignore_ascii_case("true") { 1 } else { 0 };
                    5
                }
            }
            5 => {
                // error (`#DIV/0!`, `#N/A`, ...)
                if v_text.is_empty() {
                    0
                } else {
                    str_slice = Some(v_text);
                    6
                }
            }
            6 => {
                // ISO date (`t="d"`) — przekazujemy jako string ze specjalnym znacznikiem 7
                if v_text.is_empty() {
                    0
                } else {
                    str_slice = Some(v_text);
                    7
                }
            }
            _ => {
                // Liczba lub pusta komórka (z ewentualnym stylem/formułą)
                let trimmed = v_text.trim();
                if trimmed.is_empty() {
                    0
                } else if let Ok(n) = trimmed.parse::<f64>() {
                    num_val = n;
                    let is_dt = if c_xf >= 0 {
                        is_date_xf.get(c_xf as usize).copied().unwrap_or(false)
                    } else {
                        false
                    };
                    if is_dt { 2 } else { 1 }
                } else {
                    str_slice = Some(v_text);
                    4
                }
            }
        };

        // Pomijamy całkowicie puste komórki bez stylu i bez formuły (oszczędza pamięć)
        if bin_type == 0 && c_xf < 0 && resolved_f.is_none() {
            return;
        }

        if c_row < min_r { min_r = c_row; }
        if c_row > max_r { max_r = c_row; }
        if c_col < min_c { min_c = c_col; }
        if c_col > max_c { max_c = c_col; }

        let flags = bin_type
            | if resolved_f.is_some() { 0x10 } else { 0 }
            | if f_array_ref.is_some() { 0x20 } else { 0 };
        push_u32(cells_bin, c_row);
        push_u16(cells_bin, c_col as u16);
        push_i16(cells_bin, c_xf);
        cells_bin.push(flags);

        match bin_type {
            1 | 2 => push_f64(cells_bin, num_val),
            3 => push_u32(cells_bin, s_idx),
            4 | 6 | 7 => {
                let (off, len) = push_string(strings_buf, str_slice.unwrap_or(""));
                push_u32(cells_bin, off);
                push_u32(cells_bin, len);
            }
            5 => cells_bin.push(bool_val),
            _ => {}
        }

        if let Some(ref f) = resolved_f {
            let (off, len) = push_string(strings_buf, f);
            push_u32(cells_bin, off);
            push_u32(cells_bin, len);
        }
        if let Some(aref) = f_array_ref {
            let (off, len) = push_string(strings_buf, aref);
            push_u32(cells_bin, off);
            push_u32(cells_bin, len);
        }

        cell_count += 1;
    };

    let _ = styles;

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name: raw_name, attrs } => {
                let name = local_name(raw_name);
                match name {
                    b"c" => {
                        in_cell = true;
                        v_text.clear();
                        f_text.clear();
                        is_text.clear();
                        f_shared_si = None;
                        f_shared_is_master = false;
                        f_array_ref = None;
                        has_f = false;
                        c_xf = -1;
                        c_type = 0;
                        let mut got_ref = false;
                        for (k, val) in AttrIter::new(attrs) {
                            match k {
                                b"r" => {
                                    if let Some((r0, c0)) = parse_cell_ref(val) {
                                        c_row = r0;
                                        c_col = c0;
                                        next_col0 = c0 + 1;
                                        got_ref = true;
                                    }
                                }
                                b"s" => {
                                    if let Ok(s) = std::str::from_utf8(val) {
                                        if let Ok(idx) = s.parse::<i32>() {
                                            if idx >= 0 && idx <= i16::MAX as i32 {
                                                c_xf = idx as i16;
                                            }
                                        }
                                    }
                                }
                                b"t" => {
                                    c_type = match val {
                                        b"s" => 1,
                                        b"str" => 2,
                                        b"inlineStr" => 3,
                                        b"b" => 4,
                                        b"e" => 5,
                                        b"d" => 6,
                                        _ => 0,
                                    };
                                }
                                _ => {}
                            }
                        }
                        if !got_ref {
                            c_row = cur_row0;
                            c_col = next_col0;
                            next_col0 += 1;
                        }
                    }
                    b"v" if in_cell => in_v = true,
                    b"f" if in_cell => {
                        in_f = true;
                        has_f = true;
                        let ft = attr_raw(attrs, b"t");
                        if ft == Some(b"shared") {
                            f_shared_si = attr_val(attrs, b"si").and_then(|s| s.parse().ok());
                            f_shared_is_master = attr_raw(attrs, b"ref").is_some();
                        } else if ft == Some(b"array") {
                            f_array_ref = attr_val(attrs, b"ref");
                        }
                    }
                    b"is" if in_cell => in_is = true,
                    b"t" if in_is => in_is_t = true,
                    b"row" => {
                        let r1 = attr_val(attrs, b"r").and_then(|s| s.parse::<u32>().ok());
                        if let Some(r) = r1 {
                            if r > 0 { cur_row0 = r - 1; }
                        }
                        next_col0 = 0;
                        let ht = attr_val(attrs, b"ht").and_then(|s| s.parse::<f64>().ok());
                        let hidden = attr_val(attrs, b"hidden")
                            .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                            .unwrap_or(false);
                        if ht.is_some() || hidden {
                            info.rows.push(RowMeta { row0: cur_row0, hpt: ht, hidden });
                        }
                    }
                    b"sheetView" => {
                        if let Some(tl) = attr_val(attrs, b"topLeftCell") { view_tl = tl; }
                        if let Some(z) = attr_val(attrs, b"zoomScale").and_then(|s| s.parse::<f64>().ok()) {
                            if z > 0.0 { info.view.zoom = z / 100.0; }
                        }
                    }
                    b"pane" => handle_pane(attrs, &mut info.view, &mut pane_tl, &mut pane_has_x),
                    b"sheetFormatPr" => {
                        if let Some(h) = attr_val(attrs, b"defaultRowHeight").and_then(|s| s.parse::<f64>().ok()) {
                            if h > 0.0 { info.view.default_row_pt = h; }
                        }
                    }
                    b"dimension" => {
                        if let Some(r) = attr_val(attrs, b"ref") { info.dim_ref = r; }
                    }
                    b"col" => handle_col(attrs, &mut info.cols),
                    b"mergeCell" => {
                        if let Some(r) = attr_val(attrs, b"ref").and_then(|s| parse_range(&s)) {
                            info.merges.push(r);
                        }
                    }
                    b"autoFilter" => {
                        if info.autofilter.is_none() {
                            info.autofilter = attr_val(attrs, b"ref");
                        }
                    }
                    b"hyperlink" => handle_hyperlink(attrs, sheet_rels, &mut info.hyperlinks),
                    _ => {}
                }
            }
            XmlEvent::Empty { name: raw_name, attrs } => {
                let name = local_name(raw_name);
                match name {
                    b"c" => {
                        let mut r0 = cur_row0;
                        let mut c0 = next_col0;
                        let mut xf: i16 = -1;
                        let mut got_ref = false;
                        for (k, val) in AttrIter::new(attrs) {
                            match k {
                                b"r" => {
                                    if let Some((rr, cc)) = parse_cell_ref(val) {
                                        r0 = rr;
                                        c0 = cc;
                                        next_col0 = cc + 1;
                                        got_ref = true;
                                    }
                                }
                                b"s" => {
                                    if let Ok(s) = std::str::from_utf8(val) {
                                        if let Ok(idx) = s.parse::<i32>() {
                                            if idx >= 0 && idx <= i16::MAX as i32 {
                                                xf = idx as i16;
                                            }
                                        }
                                    }
                                }
                                _ => {}
                            }
                        }
                        if !got_ref { next_col0 += 1; }
                        if xf >= 0 {
                            emit_cell(
                                r0, c0, xf, 0, "", "", false, "", None, false, None,
                                &mut shared_masters, strings_buf, cells_bin,
                            );
                        }
                    }
                    b"f" if in_cell => {
                        has_f = true;
                        if attr_raw(attrs, b"t") == Some(b"shared") {
                            f_shared_si = attr_val(attrs, b"si").and_then(|s| s.parse().ok());
                            f_shared_is_master = false;
                        }
                    }
                    b"row" => {
                        let r1 = attr_val(attrs, b"r").and_then(|s| s.parse::<u32>().ok());
                        if let Some(r) = r1 { if r > 0 { cur_row0 = r - 1; } }
                        let ht = attr_val(attrs, b"ht").and_then(|s| s.parse::<f64>().ok());
                        let hidden = attr_val(attrs, b"hidden")
                            .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                            .unwrap_or(false);
                        if ht.is_some() || hidden {
                            info.rows.push(RowMeta { row0: cur_row0, hpt: ht, hidden });
                        }
                        cur_row0 += 1;
                        next_col0 = 0;
                    }
                    b"sheetView" => {
                        if let Some(tl) = attr_val(attrs, b"topLeftCell") { view_tl = tl; }
                        if let Some(z) = attr_val(attrs, b"zoomScale").and_then(|s| s.parse::<f64>().ok()) {
                            if z > 0.0 { info.view.zoom = z / 100.0; }
                        }
                    }
                    b"pane" => handle_pane(attrs, &mut info.view, &mut pane_tl, &mut pane_has_x),
                    b"sheetFormatPr" => {
                        if let Some(h) = attr_val(attrs, b"defaultRowHeight").and_then(|s| s.parse::<f64>().ok()) {
                            if h > 0.0 { info.view.default_row_pt = h; }
                        }
                    }
                    b"dimension" => {
                        if let Some(r) = attr_val(attrs, b"ref") { info.dim_ref = r; }
                    }
                    b"col" => handle_col(attrs, &mut info.cols),
                    b"mergeCell" => {
                        if let Some(r) = attr_val(attrs, b"ref").and_then(|s| parse_range(&s)) {
                            info.merges.push(r);
                        }
                    }
                    b"autoFilter" => {
                        if info.autofilter.is_none() {
                            info.autofilter = attr_val(attrs, b"ref");
                        }
                    }
                    b"hyperlink" => handle_hyperlink(attrs, sheet_rels, &mut info.hyperlinks),
                    _ => {}
                }
            }
            XmlEvent::Text(t) => {
                if in_v { v_text.push_str(&unescape_xml(t)); }
                else if in_f { f_text.push_str(&unescape_xml(t)); }
                else if in_is_t { is_text.push_str(&unescape_xml(t)); }
            }
            XmlEvent::CData(t) => {
                let s = String::from_utf8_lossy(t);
                if in_v { v_text.push_str(&s); }
                else if in_f { f_text.push_str(&s); }
                else if in_is_t { is_text.push_str(&s); }
            }
            XmlEvent::End { name: raw_name } => {
                let name = local_name(raw_name);
                match name {
                    b"v" => in_v = false,
                    b"f" => in_f = false,
                    b"t" if in_is => in_is_t = false,
                    b"is" => in_is = false,
                    b"c" if in_cell => {
                        in_cell = false;
                        emit_cell(
                            c_row, c_col, c_xf, c_type, &v_text, &is_text, has_f, &f_text,
                            f_shared_si, f_shared_is_master, f_array_ref.as_deref(),
                            &mut shared_masters, strings_buf, cells_bin,
                        );
                    }
                    b"row" => {
                        cur_row0 += 1;
                        next_col0 = 0;
                    }
                    _ => {}
                }
            }
        }
    }

    // Zapisz rzeczywistą liczbę komórek arkusza na początku jego bloku
    cells_bin[count_pos..count_pos + 4].copy_from_slice(&cell_count.to_le_bytes());

    // Uzupełnij topLeftCell widoku zgodnie z logiką `readFrozenRows` w app/ui-controls.js
    if !view_tl.is_empty() || !pane_tl.is_empty() {
        let split_ref = |s: &str| -> (String, String) {
            let idx = s.find(|c: char| c.is_ascii_digit()).unwrap_or(s.len());
            (s[..idx].to_string(), s[idx..].to_string())
        };
        let (vc, vr) = if !view_tl.is_empty() { split_ref(&view_tl) } else { (String::new(), String::new()) };
        let (pc, pr) = if !pane_tl.is_empty() { split_ref(&pane_tl) } else { (String::new(), String::new()) };
        let tl_col = if pane_has_x && !pc.is_empty() { &pc } else if !vc.is_empty() { &vc } else { "A" };
        let tl_row = if info.view.frozen_rows > 0 && !pr.is_empty() { &pr } else if !vr.is_empty() { &vr } else { "1" };
        info.view.top_left = format!("{tl_col}{tl_row}");
    }

    // Jeśli brak `<dimension>` lub `<dimension>` jest mniejsze niż faktyczne komórki — wylicz `!ref`
    if min_r <= max_r && min_c <= max_c {
        let mut r1 = min_r;
        let mut c1 = min_c;
        let mut r2 = max_r;
        let mut c2 = max_c;
        if let Some((dr1, dc1, dr2, dc2)) = parse_range(&info.dim_ref) {
            r1 = r1.min(dr1);
            c1 = c1.min(dc1);
            r2 = r2.max(dr2);
            c2 = c2.max(dc2);
        }
        let mut s = String::new();
        crate::formula_shift::idx_to_col(c1, &mut s);
        s.push_str(&(r1 + 1).to_string());
        if r1 != r2 || c1 != c2 {
            s.push(':');
            crate::formula_shift::idx_to_col(c2, &mut s);
            s.push_str(&(r2 + 1).to_string());
        }
        info.dim_ref = s;
    } else if info.dim_ref.is_empty() {
        info.dim_ref = "A1".to_string();
    }

    info
}

fn handle_pane(attrs: &[u8], view: &mut SheetViewInfo, pane_tl: &mut String, pane_has_x: &mut bool) {
    if let Some(tl) = attr_val(attrs, b"topLeftCell") {
        *pane_tl = tl;
    }
    let state = attr_val(attrs, b"state").unwrap_or_default();
    let x_split = attr_val(attrs, b"xSplit").and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
    let y_split = attr_val(attrs, b"ySplit").and_then(|s| s.parse::<f64>().ok()).unwrap_or(0.0);
    if x_split > 0.0 { *pane_has_x = true; }
    if state.starts_with("frozen") {
        view.frozen = true;
        if x_split >= 1.0 && x_split.fract() == 0.0 {
            view.frozen_cols = x_split as u32;
        }
        if y_split >= 1.0 && y_split <= 100.0 && y_split.fract() == 0.0 {
            view.frozen_rows = y_split as u32;
        }
    }
}

fn handle_col(attrs: &[u8], cols: &mut Vec<ColMeta>) {
    let min = match attr_val(attrs, b"min").and_then(|s| s.parse::<u32>().ok()) {
        Some(v) if v >= 1 => v,
        _ => return,
    };
    let max = attr_val(attrs, b"max").and_then(|s| s.parse::<u32>().ok()).unwrap_or(min).max(min);
    let width = attr_val(attrs, b"width").and_then(|s| s.parse::<f64>().ok());
    let hidden = attr_val(attrs, b"hidden")
        .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
        .unwrap_or(false);
    let custom_width = attr_val(attrs, b"customWidth")
        .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
        .unwrap_or(false);
    cols.push(ColMeta { min, max, width, hidden, custom_width });
}

fn handle_hyperlink(
    attrs: &[u8],
    sheet_rels: &HashMap<String, (String, String)>,
    out: &mut Vec<HyperlinkEntry>,
) {
    let cell_ref = match attr_val(attrs, b"ref") {
        Some(r) => r,
        None => return,
    };
    let target = attr_val(attrs, b"id")
        .and_then(|rid| sheet_rels.get(&rid).map(|(t, _)| t.clone()))
        .or_else(|| attr_val(attrs, b"location").map(|loc| format!("#{loc}")));
    if let Some(t) = target {
        if !t.is_empty() {
            out.push(HyperlinkEntry { cell_ref, target: t });
        }
    }
}

/// Główna funkcja parsująca cały plik `.xlsx` z pamięci.
pub fn parse_xlsx(data: &[u8]) -> Result<ParsedWorkbook, String> {
    let zip = ZipArchive::parse(data)?;

    let wb_xml = zip
        .read_bytes("xl/workbook.xml")?
        .ok_or_else(|| "Brak xl/workbook.xml (to nie jest poprawny plik .xlsx)".to_string())?;
    let rels_xml = zip.read_bytes("xl/_rels/workbook.xml.rels")?.unwrap_or_default();
    let wb_rels = parse_rels(&rels_xml);

    let (sheets_meta, defined_names, active_tab, date1904) = parse_workbook_xml(&wb_xml, &wb_rels);

    // Style i motywy
    let styles = match zip.read_bytes("xl/styles.xml")? {
        Some(b) => parse_styles(&b),
        None => WorkbookStyles::default(),
    };
    let theme_colors = match zip.read_bytes("xl/theme/theme1.xml")? {
        Some(b) => parse_theme(&b),
        None => Vec::new(),
    };
    let persons = match zip.read_bytes("xl/persons/person.xml")? {
        Some(b) => parse_persons_xml(&b),
        None => HashMap::new(),
    };

    // Prekomputujemy dla każdego `xf`, czy jego `numFmtId` jest formatem daty
    let is_date_xf: Vec<bool> = styles
        .cell_xfs
        .iter()
        .map(|xf| is_date_num_fmt(xf.num_fmt_id, resolve_num_fmt(&styles, xf.num_fmt_id)))
        .collect();

    // Wspólne bufory dla stringów i komórek
    let mut strings_buf: Vec<u8> = Vec::with_capacity(64 * 1024);
    let shared_offsets = match zip.read_bytes("xl/sharedStrings.xml")? {
        Some(b) => parse_shared_strings(&b, &mut strings_buf),
        None => Vec::new(),
    };
    let mut cells_bin: Vec<u8> = Vec::with_capacity(128 * 1024);

    // Parsuj każdy arkusz po kolei
    let mut parsed_sheets: Vec<ParsedSheetInfo> = Vec::with_capacity(sheets_meta.len());
    for sm in &sheets_meta {
        let base_dir = sm.path.rsplit_once('/').map(|(d, _)| d).unwrap_or("xl/worksheets");
        let file_name = sm.path.rsplit_once('/').map(|(_, f)| f).unwrap_or(&sm.path);
        let rels_path = format!("{base_dir}/_rels/{file_name}.rels");
        let sheet_rels = match zip.read_bytes(&rels_path)? {
            Some(rb) => parse_rels(&rb),
            None => HashMap::new(),
        };

        let mut info = match zip.read_bytes(&sm.path)? {
            Some(sxml) => parse_sheet_xml(&sxml, &sheet_rels, &styles, &is_date_xf, &mut strings_buf, &mut cells_bin),
            None => {
                push_u32(&mut cells_bin, 0);
                ParsedSheetInfo {
                    dim_ref: "A1".into(),
                    merges: Vec::new(),
                    cols: Vec::new(),
                    rows: Vec::new(),
                    autofilter: None,
                    hyperlinks: Vec::new(),
                    comments: Vec::new(),
                    view: SheetViewInfo::default(),
                }
            }
        };

        // Komentarze zwykłe i wątkowe powiązane z tym arkuszem przez jego `_rels`
        let mut has_threaded = false;
        let mut legacy_comments: Vec<CommentEntry> = Vec::new();
        let mut threaded_comments: Vec<CommentEntry> = Vec::new();
        for (target, rtype) in sheet_rels.values() {
            if rtype.ends_with("/threadedComment") {
                let cpath = resolve_rel_path(base_dir, target);
                if let Some(cxml) = zip.read_bytes(&cpath)? {
                    let tc = parse_threaded_comments_xml(&cxml, &persons);
                    if !tc.is_empty() {
                        has_threaded = true;
                        threaded_comments.extend(tc);
                    }
                }
            } else if rtype.ends_with("/comments") {
                let cpath = resolve_rel_path(base_dir, target);
                if let Some(cxml) = zip.read_bytes(&cpath)? {
                    legacy_comments.extend(parse_comments_xml(&cxml));
                }
            }
        }
        if has_threaded {
            // Dla komórek mających wątkowe komentarze Excel dubluje też wpis "[Komentarz wątkowy]" w commentsN.xml —
            // bierzemy wątki dla tych komórek i zwykłe komentarze dla pozostałych.
            let threaded_refs: std::collections::HashSet<String> =
                threaded_comments.iter().map(|c| c.cell_ref.clone()).collect();
            info.comments.extend(threaded_comments);
            for lc in legacy_comments {
                if !threaded_refs.contains(&lc.cell_ref) {
                    info.comments.push(lc);
                }
            }
        } else {
            info.comments = legacy_comments;
        }

        parsed_sheets.push(info);
    }

    // Zbuduj JSON metadanych
    let mut json = String::with_capacity(8192);
    json.push('{');
    let mut top_f = true;
    json_kv_bool(&mut json, &mut top_f, "date1904", date1904);
    json_kv_i32(&mut json, &mut top_f, "activeTab", active_tab);
    json_kv_u32(&mut json, &mut top_f, "sharedCount", (shared_offsets.len() / 2) as u32);

    // SheetNames & Workbook.Sheets
    json_comma(&mut json, &mut top_f);
    json.push_str("\"SheetNames\":[");
    for (i, sm) in sheets_meta.iter().enumerate() {
        if i > 0 { json.push(','); }
        json_escape(&mut json, &sm.name);
    }
    json.push_str("],\"Workbook\":{\"Sheets\":[");
    for (i, sm) in sheets_meta.iter().enumerate() {
        if i > 0 { json.push(','); }
        json.push('{');
        let mut f = true;
        json_kv_str(&mut json, &mut f, "name", &sm.name);
        json_kv_str(&mut json, &mut f, "sheetId", &sm.sheet_id);
        json_kv_str(&mut json, &mut f, "id", &sm.rid);
        json_kv_u32(&mut json, &mut f, "Hidden", sm.hidden as u32);
        json.push('}');
    }
    json.push_str("],\"Names\":[");
    for (i, dn) in defined_names.iter().enumerate() {
        if i > 0 { json.push(','); }
        json.push('{');
        let mut f = true;
        json_kv_str(&mut json, &mut f, "Name", &dn.name);
        json_kv_str(&mut json, &mut f, "Ref", &dn.ref_expr);
        if let Some(sh) = dn.sheet { json_kv_u32(&mut json, &mut f, "Sheet", sh); }
        if dn.hidden { json_kv_bool(&mut json, &mut f, "Hidden", true); }
        json.push('}');
    }
    json.push_str("],\"WBProps\":{\"date1904\":");
    json.push_str(if date1904 { "true" } else { "false" });
    json.push_str("}}");

    // Styles
    json_comma(&mut json, &mut top_f);
    json.push_str("\"Styles\":");
    write_styles_json(&styles, &mut json);

    // Themes
    json_comma(&mut json, &mut top_f);
    json.push_str("\"Themes\":{\"themeElements\":{\"clrScheme\":[");
    for (i, tc) in theme_colors.iter().enumerate() {
        if i > 0 { json.push(','); }
        json.push('{');
        let mut f = true;
        json_kv_str(&mut json, &mut f, "name", &tc.name);
        json_kv_str(&mut json, &mut f, "rgb", &tc.rgb);
        json.push('}');
    }
    json.push_str("]}}");

    // Arkusze (metadane per arkusz)
    json_comma(&mut json, &mut top_f);
    json.push_str("\"sheets\":[");
    for (i, s) in parsed_sheets.iter().enumerate() {
        if i > 0 { json.push(','); }
        json.push('{');
        let mut sf = true;
        json_kv_str(&mut json, &mut sf, "ref", &s.dim_ref);
        if let Some(ref af) = s.autofilter {
            json_kv_str(&mut json, &mut sf, "autofilter", af);
        }

        // merges: [[r1,c1,r2,c2], ...]
        json_comma(&mut json, &mut sf);
        json.push_str("\"merges\":[");
        for (mi, &(r1, c1, r2, c2)) in s.merges.iter().enumerate() {
            use std::fmt::Write;
            if mi > 0 { json.push(','); }
            let _ = write!(json, "[{r1},{c1},{r2},{c2}]");
        }
        json.push(']');

        // cols
        json_comma(&mut json, &mut sf);
        json.push_str("\"cols\":[");
        for (ci, col) in s.cols.iter().enumerate() {
            if ci > 0 { json.push(','); }
            json.push('{');
            let mut cf = true;
            json_kv_u32(&mut json, &mut cf, "min", col.min);
            json_kv_u32(&mut json, &mut cf, "max", col.max);
            if let Some(w) = col.width { json_kv_f64(&mut json, &mut cf, "width", w); }
            if col.hidden { json_kv_bool(&mut json, &mut cf, "hidden", true); }
            if col.custom_width { json_kv_bool(&mut json, &mut cf, "customWidth", true); }
            json.push('}');
        }
        json.push(']');

        // rows
        json_comma(&mut json, &mut sf);
        json.push_str("\"rows\":[");
        for (ri, row) in s.rows.iter().enumerate() {
            if ri > 0 { json.push(','); }
            json.push('{');
            let mut rf = true;
            json_kv_u32(&mut json, &mut rf, "r", row.row0);
            if let Some(h) = row.hpt { json_kv_f64(&mut json, &mut rf, "hpt", h); }
            if row.hidden { json_kv_bool(&mut json, &mut rf, "hidden", true); }
            json.push('}');
        }
        json.push(']');

        // hyperlinks
        json_comma(&mut json, &mut sf);
        json.push_str("\"hyperlinks\":[");
        for (hi, hl) in s.hyperlinks.iter().enumerate() {
            if hi > 0 { json.push(','); }
            json.push('{');
            let mut hf = true;
            json_kv_str(&mut json, &mut hf, "r", &hl.cell_ref);
            json_kv_str(&mut json, &mut hf, "t", &hl.target);
            json.push('}');
        }
        json.push(']');

        // comments
        json_comma(&mut json, &mut sf);
        json.push_str("\"comments\":[");
        for (ci, cm) in s.comments.iter().enumerate() {
            if ci > 0 { json.push(','); }
            json.push('{');
            let mut cf = true;
            json_kv_str(&mut json, &mut cf, "r", &cm.cell_ref);
            json_kv_str(&mut json, &mut cf, "a", &cm.author);
            json_kv_str(&mut json, &mut cf, "t", &cm.text);
            if cm.threaded { json_kv_bool(&mut json, &mut cf, "T", true); }
            json.push('}');
        }
        json.push(']');

        // view / frozen
        json_comma(&mut json, &mut sf);
        json.push_str("\"view\":{");
        let mut vf = true;
        json_kv_str(&mut json, &mut vf, "topLeft", &s.view.top_left);
        json_kv_f64(&mut json, &mut vf, "defaultRowPt", s.view.default_row_pt);
        json_kv_bool(&mut json, &mut vf, "frozen", s.view.frozen);
        json_kv_f64(&mut json, &mut vf, "zoom", s.view.zoom);
        json_kv_u32(&mut json, &mut vf, "frozenRows", s.view.frozen_rows);
        json_kv_u32(&mut json, &mut vf, "frozenCols", s.view.frozen_cols);
        json.push('}');

        json.push('}');
    }
    json.push_str("]}");

    Ok(ParsedWorkbook {
        meta_json: json.into_bytes(),
        strings_buf,
        shared_offsets,
        cells_bin,
    })
}
