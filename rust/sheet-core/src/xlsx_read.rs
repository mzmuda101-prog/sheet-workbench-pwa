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
use crate::zip_reader::{ZipArchive, DAMAGED};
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
) -> (Vec<SheetMeta>, Vec<DefinedName>, i32, bool, Option<bool>) {
    let mut sheets = Vec::new();
    let mut names = Vec::new();
    let mut active_tab: i32 = -1;
    let mut date1904 = false;
    // <calcPr fullCalcOnLoad="1"> = wynikom zapisanym w pliku nie można ufać (None: brak <calcPr>)
    let mut full_calc: Option<bool> = None;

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
                    b"calcPr" => {
                        let on = attr_val(attrs, b"fullCalcOnLoad")
                            .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                            .unwrap_or(false);
                        full_calc = Some(on);
                    }
                    b"workbookView" => {
                        if let Some(v) = attr_val(attrs, b"activeTab").and_then(|s| s.parse::<i32>().ok()) {
                            active_tab = v;
                        }
                    }
                    b"sheet" => {
                        if let Some(sname) = attr_val(attrs, b"name") {
                            let rid = attr_val(attrs, b"id").unwrap_or_default();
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
    (sheets, names, active_tab, date1904, full_calc)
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
    cf_dv_xml: Option<String>,
    has_volatile_date: bool,
}

/// Dopisuje tekst XML bez alokacji `String`, gdy bufor nie zawiera encji `&...;`.
#[inline]
fn push_unescaped_xml(dst: &mut String, raw: &[u8]) {
    if !raw.contains(&b'&') {
        match std::str::from_utf8(raw) {
            Ok(s) => dst.push_str(s),
            Err(_) => dst.push_str(&String::from_utf8_lossy(raw)),
        }
    } else {
        dst.push_str(&unescape_xml(raw));
    }
}

/// Sprawdza bez alokacji, czy formuła zawiera wywołanie `TODAY(` lub `NOW(`
/// (z zachowaniem granicy słowa, zgodnie z `/\b(?:TODAY|NOW)\s*\(/i` w JS).
fn has_volatile_date_formula(bytes: &[u8]) -> bool {
    let n = bytes.len();
    let mut i = 0;
    while i + 3 < n {
        let b = bytes[i];
        let is_t = b == b'T' || b == b't';
        let is_n = b == b'N' || b == b'n';
        if is_t || is_n {
            let prev_ok = i == 0 || !(bytes[i - 1].is_ascii_alphanumeric() || bytes[i - 1] == b'_');
            if prev_ok {
                let end = if is_t && i + 5 <= n && bytes[i..i + 5].eq_ignore_ascii_case(b"TODAY") {
                    Some(i + 5)
                } else if is_n && i + 3 <= n && bytes[i..i + 3].eq_ignore_ascii_case(b"NOW") {
                    Some(i + 3)
                } else {
                    None
                };
                if let Some(mut p) = end {
                    while p < n && bytes[p].is_ascii_whitespace() {
                        p += 1;
                    }
                    if p < n && bytes[p] == b'(' {
                        return true;
                    }
                }
            }
        }
        i += 1;
    }
    false
}

#[inline]
fn parse_u32_ascii(b: &[u8]) -> Option<u32> {
    if b.is_empty() { return None; }
    let mut v: u32 = 0;
    for &ch in b {
        if !ch.is_ascii_digit() { return None; }
        v = v.checked_mul(10)?.checked_add((ch - b'0') as u32)?;
    }
    Some(v)
}

struct TableXmlEntry {
    path: String,
    sheet_name: Option<String>,
    xml: String,
}

fn find_subslice(hay: &[u8], needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || needle.len() > hay.len() {
        return None;
    }
    let first = needle[0];
    let limit = hay.len() - needle.len();
    let mut i = 0;
    while i <= limit {
        if hay[i] == first && &hay[i..i + needle.len()] == needle {
            return Some(i);
        }
        i += 1;
    }
    None
}

fn rfind_subslice(hay: &[u8], needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || needle.len() > hay.len() {
        return None;
    }
    let first = needle[0];
    let mut i = hay.len() - needle.len();
    loop {
        if hay[i] == first && &hay[i..i + needle.len()] == needle {
            return Some(i);
        }
        if i == 0 {
            return None;
        }
        i -= 1;
    }
}

/// Znajduje otwierający znacznik korzenia `<[prefix:]local_tag ...>` w XML, pomijając prolog i komentarze.
fn find_root_open_tag<'a>(xml: &'a [u8], local_tag: &[u8]) -> Option<(usize, usize, &'a [u8])> {
    let mut i = 0;
    while i < xml.len() {
        if xml[i] == b'<' {
            let start = i;
            let mut p = i + 1;
            if p >= xml.len() {
                return None;
            }
            if xml[p] == b'!' && p + 2 < xml.len() && xml[p + 1] == b'-' && xml[p + 2] == b'-' {
                if let Some(end_c) = find_subslice(&xml[p + 3..], b"-->") {
                    i = p + 3 + end_c + 3;
                    continue;
                }
                return None;
            }
            if xml[p] == b'?' || xml[p] == b'!' || xml[p] == b'/' {
                i += 1;
                continue;
            }
            let name_start = p;
            while p < xml.len() && !xml[p].is_ascii_whitespace() && xml[p] != b'>' && xml[p] != b'/' {
                p += 1;
            }
            let full_name = &xml[name_start..p];
            let (prefix, local) = match full_name.iter().position(|&b| b == b':') {
                Some(colon) => (&full_name[..=colon], &full_name[colon + 1..]),
                None => (&full_name[..0], full_name),
            };
            if local == local_tag {
                let mut q: u8 = 0;
                let mut end = p;
                while end < xml.len() {
                    let b = xml[end];
                    if q != 0 {
                        if b == q { q = 0; }
                    } else if b == b'"' || b == b'\'' {
                        q = b;
                    } else if b == b'>' {
                        return Some((start, end + 1, prefix));
                    }
                    end += 1;
                }
                return None;
            }
            i = p;
            continue;
        }
        i += 1;
    }
    None
}

/// Wycina z XML arkusza sam nagłówek `<worksheet ...>` + ogon po `</sheetData>`,
/// wyłącznie gdy zawiera `conditionalFormatting` lub `dataValidation`.
fn extract_sheet_cf_dv_xml(xml: &[u8]) -> Option<String> {
    if let Some((root_start, root_end, prefix)) = find_root_open_tag(xml, b"worksheet") {
        let mut close_tag = Vec::with_capacity(prefix.len() + 12);
        close_tag.extend_from_slice(b"</");
        close_tag.extend_from_slice(prefix);
        close_tag.extend_from_slice(b"sheetData>");

        let after_root = &xml[root_end..];
        let tail_rel = if let Some(pos) = rfind_subslice(after_root, &close_tag) {
            Some(pos + close_tag.len())
        } else {
            let mut open_sd = Vec::with_capacity(prefix.len() + 10);
            open_sd.push(b'<');
            open_sd.extend_from_slice(prefix);
            open_sd.extend_from_slice(b"sheetData");
            find_subslice(after_root, &open_sd).and_then(|pos| {
                let mut p = pos + open_sd.len();
                let next_ok = p < after_root.len()
                    && (after_root[p].is_ascii_whitespace() || after_root[p] == b'/');
                if !next_ok {
                    return None;
                }
                while p < after_root.len() {
                    if after_root[p] == b'>' {
                        return if p > pos && after_root[p - 1] == b'/' {
                            Some(p + 1)
                        } else {
                            None
                        };
                    }
                    p += 1;
                }
                None
            })
        };

        if let Some(rel) = tail_rel {
            let tail = &after_root[rel..];
            if find_subslice(tail, b"conditionalFormatting").is_none()
                && find_subslice(tail, b"dataValidation").is_none()
            {
                return None;
            }
            let root_open = &xml[root_start..root_end];
            let mut out = Vec::with_capacity(root_open.len() + tail.len());
            out.extend_from_slice(root_open);
            out.extend_from_slice(tail);
            return Some(String::from_utf8_lossy(&out).into_owned());
        }
    }

    if find_subslice(xml, b"conditionalFormatting").is_some()
        || find_subslice(xml, b"dataValidation").is_some()
    {
        return Some(String::from_utf8_lossy(xml).into_owned());
    }
    None
}

/// Wycina z `xl/styles.xml` wyłącznie sekcję `<dxfs>...</dxfs>` owiniętą w korzeń `<styleSheet>`.
fn extract_dxfs_xml(xml: &[u8]) -> Option<String> {
    if find_subslice(xml, b"dxf").is_none() {
        return None;
    }
    if let Some((root_start, root_end, prefix)) = find_root_open_tag(xml, b"styleSheet") {
        let mut open_dxfs = Vec::with_capacity(prefix.len() + 5);
        open_dxfs.push(b'<');
        open_dxfs.extend_from_slice(prefix);
        open_dxfs.extend_from_slice(b"dxfs");

        let after_root = &xml[root_end..];
        if let Some(pos) = find_subslice(after_root, &open_dxfs) {
            let after_name = pos + open_dxfs.len();
            if after_name < after_root.len()
                && (after_root[after_name].is_ascii_whitespace()
                    || after_root[after_name] == b'>'
                    || after_root[after_name] == b'/')
            {
                if let Some(gt_rel) = after_root[after_name..].iter().position(|&b| b == b'>') {
                    let gt = after_name + gt_rel;
                    if gt > pos && after_root[gt - 1] == b'/' {
                        if find_subslice(&after_root[gt + 1..], b"<dxf").is_none() {
                            return None;
                        }
                    } else {
                        let mut close_dxfs = Vec::with_capacity(prefix.len() + 7);
                        close_dxfs.extend_from_slice(b"</");
                        close_dxfs.extend_from_slice(prefix);
                        close_dxfs.extend_from_slice(b"dxfs>");
                        if let Some(close_rel) = find_subslice(&after_root[gt + 1..], &close_dxfs) {
                            let dxfs_end = gt + 1 + close_rel + close_dxfs.len();
                            let root_open = &xml[root_start..root_end];
                            let dxfs_block = &after_root[pos..dxfs_end];
                            let mut out = Vec::with_capacity(
                                root_open.len() + dxfs_block.len() + prefix.len() + 14,
                            );
                            out.extend_from_slice(root_open);
                            out.extend_from_slice(dxfs_block);
                            out.extend_from_slice(b"</");
                            out.extend_from_slice(prefix);
                            out.extend_from_slice(b"styleSheet>");
                            return Some(String::from_utf8_lossy(&out).into_owned());
                        }
                    }
                }
            }
        }
    }
    if find_subslice(xml, b"<dxf").is_some() || find_subslice(xml, b":dxf").is_some() {
        return Some(String::from_utf8_lossy(xml).into_owned());
    }
    None
}

/// Dopasowuje `/xl\/tables\/table\d+\.xml$/i` (identycznie jak `parseTables` w JS).
fn is_table_xml_path(path: &str) -> bool {
    let lower = path.to_ascii_lowercase();
    let tail = match lower.strip_prefix("xl/tables/table") {
        Some(t) => t,
        None => match lower.rsplit_once("/xl/tables/table") {
            Some((_, t)) => t,
            None => return false,
        },
    };
    let digits = match tail.strip_suffix(".xml") {
        Some(d) => d,
        None => return false,
    };
    !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit())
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
        cf_dv_xml: None,
        has_volatile_date: false,
    };

    // Miejsce na `cell_count: u32` na początku bloku arkusza — uzupełnimy na końcu.
    let count_pos = cells_bin.len();
    push_u32(cells_bin, 0);
    let mut cell_count: u32 = 0;
    let mut has_volatile_date = false;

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
    let mut in_is_phonetic = false;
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
            if !has_volatile_date && has_volatile_date_formula(f.as_bytes()) {
                has_volatile_date = true;
            }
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
                    b"rPh" if in_is => in_is_phonetic = true,
                    b"t" if in_is && !in_is_phonetic => in_is_t = true,
                    b"row" => {
                        let r1 = attr_raw(attrs, b"r").and_then(parse_u32_ascii);
                        if let Some(r) = r1 {
                            if r > 0 { cur_row0 = r - 1; }
                        }
                        next_col0 = 0;
                        let ht = attr_raw(attrs, b"ht")
                            .and_then(|v| std::str::from_utf8(v).ok())
                            .and_then(|s| s.parse::<f64>().ok());
                        let hidden = attr_raw(attrs, b"hidden")
                            .map(|v| v == b"1" || v.eq_ignore_ascii_case(b"true"))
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
                        let r1 = attr_raw(attrs, b"r").and_then(parse_u32_ascii);
                        if let Some(r) = r1 { if r > 0 { cur_row0 = r - 1; } }
                        let ht = attr_raw(attrs, b"ht")
                            .and_then(|v| std::str::from_utf8(v).ok())
                            .and_then(|s| s.parse::<f64>().ok());
                        let hidden = attr_raw(attrs, b"hidden")
                            .map(|v| v == b"1" || v.eq_ignore_ascii_case(b"true"))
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
                if in_v { push_unescaped_xml(&mut v_text, t); }
                else if in_f { push_unescaped_xml(&mut f_text, t); }
                else if in_is_t { push_unescaped_xml(&mut is_text, t); }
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
                    b"rPh" => in_is_phonetic = false,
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

    info.has_volatile_date = has_volatile_date;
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

/// Ścieżka części, na którą skoroszyt wskazuje typem relacji (np. `/styles`). Nazwa pliku jest dowolna,
/// więc czytanie na sztywno `xl/sharedStrings.xml` gubiło teksty z plików innych programów.
fn part_path_by_type(rels: &HashMap<String, (String, String)>, type_suffix: &str) -> Option<String> {
    rels.values().find(|(_, t)| t.ends_with(type_suffix)).map(|(target, _)| resolve_rel_path("xl", target))
}

/// Czy XML ma znacznik zamykający korzeń (urwany plik czyta się bez błędu, tylko z częścią komórek).
fn xml_is_complete(xml: &[u8]) -> bool {
    let mut scanner = XmlScanner::new(xml);
    let mut root = None;
    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name, .. } if root.is_none() => root = Some(name),
            XmlEvent::Empty { .. } if root.is_none() => return xml.get(scanner.pos - 1) == Some(&b'>'),
            // skaner oddaje też `</worksheet` ucięte przed „>”
            XmlEvent::End { name } if Some(name) == root => return xml.get(scanner.pos - 1) == Some(&b'>'),
            _ => {}
        }
    }
    false
}

/// Główna funkcja parsująca cały plik `.xlsx` z pamięci.
pub fn parse_xlsx(data: &[u8]) -> Result<ParsedWorkbook, String> {
    let zip = ZipArchive::parse(data)?;

    let wb_xml = zip
        .read_checked("xl/workbook.xml")?
        .ok_or_else(|| "Brak xl/workbook.xml (to nie jest poprawny plik .xlsx)".to_string())?;
    let rels_xml = zip.read_checked("xl/_rels/workbook.xml.rels")?.unwrap_or_default();
    if !rels_xml.is_empty() && !xml_is_complete(&rels_xml) {
        return Err(format!("{DAMAGED}: urwany xl/_rels/workbook.xml.rels"));
    }
    let wb_rels = parse_rels(&rels_xml);

    let (sheets_meta, defined_names, active_tab, date1904, full_calc) = parse_workbook_xml(&wb_xml, &wb_rels);
    if sheets_meta.is_empty() || !xml_is_complete(&wb_xml) {
        return Err(format!("{DAMAGED}: niepełny xl/workbook.xml"));
    }

    // Style i motywy (+ lekki wycinek <dxfs> dla formatowania warunkowego bez drugiego ZIP)
    let styles_path = part_path_by_type(&wb_rels, "/styles").unwrap_or_else(|| "xl/styles.xml".into());
    let (styles, dxfs_xml) = match zip.read_checked(&styles_path)? {
        Some(b) if !xml_is_complete(&b) => return Err(format!("{DAMAGED}: urwany {styles_path}")),
        Some(b) => {
            let dxfs = extract_dxfs_xml(&b);
            (parse_styles(&b), dxfs)
        }
        None => (WorkbookStyles::default(), None),
    };
    let theme_colors = match zip.read_checked("xl/theme/theme1.xml")? {
        Some(b) => parse_theme(&b),
        None => Vec::new(),
    };
    let persons = match zip.read_checked("xl/persons/person.xml")? {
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
    let sst_named = part_path_by_type(&wb_rels, "/sharedStrings");
    let sst_path = sst_named.as_deref().unwrap_or("xl/sharedStrings.xml");
    let shared_offsets = match zip.read_checked(sst_path)? {
        Some(b) if !xml_is_complete(&b) => return Err(format!("{DAMAGED}: urwany {sst_path}")),
        Some(b) => parse_shared_strings(&b, &mut strings_buf),
        // wskazana, ale nieobecna: komórki tekstowe byłyby po cichu puste
        None if sst_named.is_some() => return Err(format!("{DAMAGED}: brak {sst_path}")),
        None => Vec::new(),
    };
    let mut cells_bin: Vec<u8> = Vec::with_capacity(128 * 1024);

    // Parsuj każdy arkusz po kolei
    let mut parsed_sheets: Vec<ParsedSheetInfo> = Vec::with_capacity(sheets_meta.len());
    let mut table_to_sheet: HashMap<String, String> = HashMap::new();
    for sm in &sheets_meta {
        let base_dir = sm.path.rsplit_once('/').map(|(d, _)| d).unwrap_or("xl/worksheets");
        let file_name = sm.path.rsplit_once('/').map(|(_, f)| f).unwrap_or(&sm.path);
        let rels_path = format!("{base_dir}/_rels/{file_name}.rels");
        let sheet_rels = match zip.read_checked(&rels_path)? {
            Some(rb) => parse_rels(&rb),
            None => HashMap::new(),
        };

        let mut info = match zip.read_checked(&sm.path)? {
            Some(sxml) if !xml_is_complete(&sxml) => {
                return Err(format!("{DAMAGED}: urwany arkusz „{}”", sm.name));
            }
            Some(sxml) => {
                let mut si = parse_sheet_xml(&sxml, &sheet_rels, &styles, &is_date_xf, &mut strings_buf, &mut cells_bin);
                si.cf_dv_xml = extract_sheet_cf_dv_xml(&sxml);
                si
            }
            None if !sm.path.is_empty() => return Err(format!("{DAMAGED}: brak danych arkusza „{}”", sm.name)),
            // bez r:id albo wpisu w rels (np. dawny arkusz makr „Module”): Excel otwiera, my pokazujemy pusty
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
                    cf_dv_xml: None,
                    has_volatile_date: false,
                }
            }
        };

        // Komentarze zwykłe/wątkowe i mapowanie tabel Excela powiązanych przez `_rels` arkusza
        let mut has_threaded = false;
        let mut legacy_comments: Vec<CommentEntry> = Vec::new();
        let mut threaded_comments: Vec<CommentEntry> = Vec::new();
        for (target, rtype) in sheet_rels.values() {
            if rtype.ends_with("/table") || target.to_ascii_lowercase().contains("tables/table") {
                let norm_target = target.replace('\\', "/");
                let tpath = resolve_rel_path(base_dir, &norm_target);
                let lower_tp = tpath.to_ascii_lowercase();
                table_to_sheet.insert(lower_tp.clone(), sm.name.clone());
                if !lower_tp.starts_with("xl/tables/") {
                    if let Some(fname) = norm_target.rsplit('/').next() {
                        let mut alt = String::with_capacity(10 + fname.len());
                        alt.push_str("xl/tables/");
                        alt.push_str(&fname.to_ascii_lowercase());
                        table_to_sheet.insert(alt, sm.name.clone());
                    }
                }
            } else if rtype.ends_with("/threadedComment") {
                let cpath = resolve_rel_path(base_dir, target);
                if let Some(cxml) = zip.read_checked(&cpath)? {
                    let tc = parse_threaded_comments_xml(&cxml, &persons);
                    if !tc.is_empty() {
                        has_threaded = true;
                        threaded_comments.extend(tc);
                    }
                }
            } else if rtype.ends_with("/comments") {
                let cpath = resolve_rel_path(base_dir, target);
                if let Some(cxml) = zip.read_checked(&cpath)? {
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

    // Tabele Excela (`xl/tables/table*.xml`) w kolejności z ZIP — bez ponownego JSZip na głównym wątku
    let mut tables_xml: Vec<TableXmlEntry> = Vec::new();
    for (entry_name, _) in zip.ordered_entries() {
        if is_table_xml_path(entry_name) {
            if let Some(tb) = zip.read_checked(entry_name)? {
                let sheet_name = table_to_sheet.get(&entry_name.to_ascii_lowercase()).cloned();
                tables_xml.push(TableXmlEntry {
                    path: entry_name.to_string(),
                    sheet_name,
                    xml: String::from_utf8_lossy(&tb).into_owned(),
                });
            }
        }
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
    json.push('}');
    if let Some(on) = full_calc {
        // jak SheetJS: Workbook.CalcPr.fullCalcOnLoad
        json.push_str(",\"CalcPr\":{\"fullCalcOnLoad\":");
        json.push_str(if on { "true" } else { "false" });
        json.push('}');
    }
    json.push('}');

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

    // Wycinek <dxfs> z styles.xml oraz definicje tabel (xl/tables/table*.xml) dla CF/DV/formuł
    if let Some(ref dxf) = dxfs_xml {
        json_kv_str(&mut json, &mut top_f, "dxfsXml", dxf);
    }
    if !tables_xml.is_empty() {
        json_comma(&mut json, &mut top_f);
        json.push_str("\"tables\":[");
        for (ti, tbl) in tables_xml.iter().enumerate() {
            if ti > 0 { json.push(','); }
            json.push('{');
            let mut tf = true;
            json_kv_str(&mut json, &mut tf, "p", &tbl.path);
            if let Some(ref sn) = tbl.sheet_name {
                json_kv_str(&mut json, &mut tf, "s", sn);
            }
            json_kv_str(&mut json, &mut tf, "x", &tbl.xml);
            json.push('}');
        }
        json.push(']');
    }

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

        if let Some(ref cf_dv) = s.cf_dv_xml {
            json_kv_str(&mut json, &mut sf, "cfDvXml", cf_dv);
        }
        if s.has_volatile_date {
            json_kv_bool(&mut json, &mut sf, "hasVolatileDate", true);
        }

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

#[cfg(test)]
mod cf_dv_tests {
    use super::{extract_dxfs_xml, extract_sheet_cf_dv_xml, is_table_xml_path};

    #[test]
    fn test_xml_is_complete() {
        assert!(super::xml_is_complete(b"<?xml version=\"1.0\"?><x:worksheet><x:sheetData/></x:worksheet>\n"));
        assert!(super::xml_is_complete(b"<worksheet/>"));
        assert!(!super::xml_is_complete(b"<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1"));
        assert!(!super::xml_is_complete(b""));
        // zamknięcie w komentarzu albo CDATA się nie liczy, także gdy plik urywa się w ich środku
        assert!(super::xml_is_complete(b"<worksheet><!-- </worksheet> --><c><![CDATA[<!-- ]]></c></worksheet ><!-- a -->"));
        assert!(!super::xml_is_complete(b"<worksheet><!-- </worksheet> --><sheetData><row r=\"1\">"));
        assert!(!super::xml_is_complete(b"<worksheet><sheetData/><!-- </worksheet>"));
        assert!(!super::xml_is_complete(b"<worksheet><t><![CDATA[</worksheet>]]></t>"));
        assert!(!super::xml_is_complete(b"<worksheet><t><![CDATA[</worksheet>"));
        assert!(!super::xml_is_complete(b"<worksheet><sheetData/></worksheet"));
        assert!(!super::xml_is_complete(b"<worksheet><sheetData/></worksheets>"));
        assert!(!super::xml_is_complete(b"<worksheet/"));
    }

    #[test]
    fn test_extract_sheet_cf_dv_xml_variants() {
        let plain = b"<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>";
        assert!(extract_sheet_cf_dv_xml(plain).is_none());

        let with_cf = b"<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData><conditionalFormatting sqref=\"A1:A10\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\"/></conditionalFormatting></worksheet>";
        let got = extract_sheet_cf_dv_xml(with_cf).expect("expected CF tail");
        assert!(got.starts_with("<worksheet "));
        assert!(got.contains("conditionalFormatting"));
        assert!(!got.contains("<row "));

        let self_closing = b"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/><dataValidations count=\"1\"><dataValidation type=\"list\" sqref=\"A1\"><formula1>\"a,b\"</formula1></dataValidation></dataValidations></worksheet>";
        let got_dv = extract_sheet_cf_dv_xml(self_closing).expect("expected DV tail");
        assert!(got_dv.contains("dataValidation"));
        assert!(!got_dv.contains("sheetData"));

        let prefixed = b"<!-- hdr --><x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x:sheetData><x:row r=\"1\"/></x:sheetData><x:extLst><x:ext><x14:conditionalFormatting/></x:ext></x:extLst></x:worksheet>";
        let got_p = extract_sheet_cf_dv_xml(prefixed).expect("expected prefixed CF tail");
        assert!(got_p.starts_with("<x:worksheet "));
        assert!(got_p.contains("x14:conditionalFormatting"));
        assert!(!got_p.contains("x:row"));
    }

    #[test]
    fn test_extract_dxfs_xml_variants() {
        let none = b"<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><cellXfs count=\"1\"/></styleSheet>";
        assert!(extract_dxfs_xml(none).is_none());

        let empty = b"<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dxfs count=\"0\"/></styleSheet>";
        assert!(extract_dxfs_xml(empty).is_none());

        let some = b"<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><cellXfs count=\"1\"><xf/></cellXfs><dxfs count=\"1\"><dxf><font><color rgb=\"FFFF0000\"/></font></dxf></dxfs></styleSheet>";
        let got = extract_dxfs_xml(some).expect("expected dxfs");
        assert!(got.starts_with("<styleSheet "));
        assert!(got.ends_with("</styleSheet>"));
        assert!(got.contains("<dxf>"));
        assert!(!got.contains("cellXfs"));

        let prefixed = b"<x:styleSheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:dxfs count=\"1\"><x:dxf/></x:dxfs></x:styleSheet>";
        let got_p = extract_dxfs_xml(prefixed).expect("expected prefixed dxfs");
        assert!(got_p.starts_with("<x:styleSheet "));
        assert!(got_p.ends_with("</x:styleSheet>"));
        assert!(got_p.contains("<x:dxf/>"));
    }

    #[test]
    fn test_is_table_xml_path() {
        assert!(is_table_xml_path("xl/tables/table1.xml"));
        assert!(is_table_xml_path("XL/Tables/TABLE42.XML"));
        assert!(!is_table_xml_path("xl/tables/table.xml"));
        assert!(!is_table_xml_path("xl/tables/table1.xml.rels"));
        assert!(!is_table_xml_path("xl/worksheets/sheet1.xml"));
    }

    #[test]
    fn test_has_volatile_date_formula() {
        use super::{has_volatile_date_formula, push_unescaped_xml};
        assert!(has_volatile_date_formula(b"TODAY()-A2"));
        assert!(has_volatile_date_formula(b"IF(B2=\"\", today ( ) - A2, 0)"));
        assert!(has_volatile_date_formula(b"NOW()"));
        assert!(has_volatile_date_formula(b"ROUND(now()-E2,0)"));
        assert!(!has_volatile_date_formula(b"ROUND(J2*(1+K2),2)"));
        assert!(!has_volatile_date_formula(b"UNKNOWN(A1)"));
        assert!(!has_volatile_date_formula(b"MY_TODAY(A1)"));
        assert!(!has_volatile_date_formula(b"SNOW(A1)"));
        assert!(!has_volatile_date_formula(b"\"TODAY\""));

        let mut buf = String::new();
        push_unescaped_xml(&mut buf, b"45292.5");
        assert_eq!(buf, "45292.5");
        buf.clear();
        push_unescaped_xml(&mut buf, b"A1&gt;5");
        assert_eq!(buf, "A1>5");
    }
}
