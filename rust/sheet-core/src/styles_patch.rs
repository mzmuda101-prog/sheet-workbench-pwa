// Bajtowy pisarz stylów OOXML (`xl/styles.xml`) w czystym Rust — odpowiednik `createStyleWriter`
// z `app/xlsx-patch.js` (zgodny 1:1 z formatowaniem z paska „Narzędzia główne” i datami).
//
// Zasada działania:
//   - Pobiera istniejące sekcje `<numFmts>`, `<fonts>`, `<fills>`, `<borders>`, `<cellXfs>` z pliku.
//   - Dla komórki z deltą `FmtDelta` klonuje jej bazowy styl `s="N"`, nanosi tylko zmienione cechy
//     (reszta — krój, ochrona, obramowanie, wcięcie — zostaje nietknięta) i scala duplikaty.
//   - Dopisuje nowe elementy na końcu sekcji i aktualizuje atrybuty `count="..."`, zostawiając
//     całą resztę `styles.xml` (dxfs, tableStyles, indexedColors, extLst) bajt-identyczną.

use std::collections::HashMap;

use crate::xml_scan::{local_name, unescape_xml, RawAttrIter};

const BUILTIN_DATE_FMT_IDS: [u32; 31] = [
    14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50,
    51, 52, 53, 54, 55, 56, 57, 58,
];

const STYLE_FONT_ORDER: [&str; 15] = [
    "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color",
    "name", "family", "charset", "scheme",
];

const STYLE_BORDER_ORDER: [&str; 9] = [
    "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal",
];

const XF_CHILD_ORDER: [&str; 3] = ["alignment", "protection", "extLst"];

fn builtin_numfmt_id(code: &str) -> Option<u32> {
    match code {
        "General" => Some(0),
        "0" => Some(1),
        "0.00" => Some(2),
        "#,##0" => Some(3),
        "#,##0.00" => Some(4),
        "0%" => Some(9),
        "0.00%" => Some(10),
        "0.00E+00" => Some(11),
        "# ?/?" => Some(12),
        "# ??/??" => Some(13),
        "h:mm" => Some(20),
        "h:mm:ss" => Some(21),
        "@" => Some(49),
        _ => None,
    }
}

#[derive(Debug, Clone, Default)]
pub struct BorderEdgeDelta {
    /// `None` lub `"none"` usuwa krawędź (`<left/>`).
    pub style: Option<String>,
    pub color: Option<String>,
}

#[derive(Debug, Clone, Default)]
pub struct BorderDelta {
    pub left: Option<BorderEdgeDelta>,
    pub right: Option<BorderEdgeDelta>,
    pub top: Option<BorderEdgeDelta>,
    pub bottom: Option<BorderEdgeDelta>,
}

/// Delta formatu przekazywana z aplikacji (`pendingEdits[arkusz][ref].fmt`).
/// Podwójne `Option<Option<T>>` odróżnia:
///   - `None` -> pole nie było obecne w delcie (zostawiamy z bazowego stylu),
///   - `Some(None)` -> jawnie wyczyszczone (np. `color: null` = Automatyczny, `fill: null` = brak tła),
///   - `Some(Some(val))` -> ustawiona konkretna wartość.
#[derive(Debug, Clone, Default)]
pub struct FmtDelta {
    pub reset: bool,
    pub b: Option<bool>,
    pub i: Option<bool>,
    pub u: Option<bool>,
    pub strike: Option<bool>,
    pub sz: Option<f64>,
    pub color: Option<Option<String>>,
    pub font_name: Option<String>,
    pub fill: Option<Option<String>>,
    pub border: Option<BorderDelta>,
    pub num_fmt: Option<Option<String>>,
    pub h: Option<Option<String>>,
    pub v: Option<Option<String>>,
    pub wrap: Option<bool>,
    /// Klucz cache (kanoniczny tekst JSON obiektu `fmt`).
    pub cache_key: String,
}

impl FmtDelta {
    fn has_font_keys(&self) -> bool {
        self.b.is_some()
            || self.i.is_some()
            || self.u.is_some()
            || self.strike.is_some()
            || self.sz.is_some()
            || self.color.is_some()
            || self.font_name.is_some()
    }
}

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

fn norm_hex_color(c: &str) -> Option<String> {
    let h = c.trim().strip_prefix('#').unwrap_or(c.trim()).to_ascii_uppercase();
    if h.len() == 6 && h.bytes().all(|b| b.is_ascii_hexdigit()) {
        Some(format!("FF{h}"))
    } else if h.len() == 8 && h.bytes().all(|b| b.is_ascii_hexdigit()) {
        Some(h)
    } else {
        None
    }
}

fn escape_xml_attr(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 8);
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            _ => out.push(ch),
        }
    }
    out
}

fn format_num(n: f64) -> String {
    if n == 0.0 {
        "0".to_string()
    } else {
        n.to_string()
    }
}

// ============================================================================
// Pomocniki bajtowego parsowania sekcji XML w `styles.xml`
// ============================================================================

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

struct XmlSection {
    prefix: String,
    attrs: String,
    body: String,
    start: usize,
    end: usize,
}

/// Znajduje pierwszą sekcję `<[p:]name ...>...</[p:]name>` lub `<[p:]name .../>`.
fn find_section(xml: &[u8], sec_name: &[u8]) -> Option<XmlSection> {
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
        if local_name(raw_name) == sec_name {
            let prefix = match raw_name.iter().rposition(|&b| b == b':') {
                Some(colon) => String::from_utf8_lossy(&raw_name[..=colon]).into_owned(),
                None => String::new(),
            };
            let attrs = String::from_utf8_lossy(&xml[np..content_end]).into_owned();
            if is_empty {
                return Some(XmlSection {
                    prefix,
                    attrs,
                    body: String::new(),
                    start: lt,
                    end: tag_end,
                });
            }
            // Szukamy pasującego zamknięcia na głębokości 0
            let mut depth = 1usize;
            let mut p = tag_end;
            while p < len {
                let Some(rlt) = xml[p..].iter().position(|&b| b == b'<') else {
                    break;
                };
                let clt = p + rlt;
                if clt + 1 >= len {
                    break;
                }
                let cn = xml[clt + 1];
                if cn == b'?' {
                    p = find_seq(xml, clt + 2, b"?>").map(|x| x + 2).unwrap_or(len);
                    continue;
                }
                if cn == b'!' {
                    if xml[clt..].starts_with(b"<!--") {
                        p = find_seq(xml, clt + 4, b"-->").map(|x| x + 3).unwrap_or(len);
                    } else {
                        p = find_tag_end(xml, clt + 2).map(|x| x + 1).unwrap_or(len);
                    }
                    continue;
                }
                let Some(cgt) = find_tag_end(xml, clt + 1) else {
                    break;
                };
                let cend = cgt + 1;
                if cn == b'/' {
                    let rn = trim_ascii(&xml[clt + 2..cgt]);
                    if local_name(rn) == sec_name {
                        depth -= 1;
                        if depth == 0 {
                            let body = String::from_utf8_lossy(&xml[tag_end..clt]).into_owned();
                            return Some(XmlSection {
                                prefix,
                                attrs,
                                body,
                                start: lt,
                                end: cend,
                            });
                        }
                    }
                } else {
                    let ce = cgt > clt + 1 && xml[cgt - 1] == b'/';
                    if !ce {
                        let mut cnp = clt + 1;
                        while cnp < cgt && !xml[cnp].is_ascii_whitespace() {
                            cnp += 1;
                        }
                        if local_name(&xml[clt + 1..cnp]) == sec_name {
                            depth += 1;
                        }
                    }
                }
                p = cend;
            }
            return None;
        }
        pos = tag_end;
    }
    None
}

/// Wyciąga wszystkie bezpośrednie elementy o lokalnej nazwie `item_name` z `body`.
fn extract_items(body: &[u8], item_name: &[u8]) -> Vec<String> {
    let mut out = Vec::new();
    let mut pos = 0usize;
    let len = body.len();
    let mut open_start: Option<usize> = None;
    let mut depth = 0usize;

    while pos < len {
        let Some(rlt) = body[pos..].iter().position(|&b| b == b'<') else {
            break;
        };
        let lt = pos + rlt;
        if lt + 1 >= len {
            break;
        }
        let next = body[lt + 1];
        if next == b'?' {
            pos = find_seq(body, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            if body[lt..].starts_with(b"<!--") {
                pos = find_seq(body, lt + 4, b"-->").map(|p| p + 3).unwrap_or(len);
            } else {
                pos = find_tag_end(body, lt + 2).map(|p| p + 1).unwrap_or(len);
            }
            continue;
        }
        let Some(gt) = find_tag_end(body, lt + 1) else {
            break;
        };
        let tag_end = gt + 1;

        if next == b'/' {
            let rn = trim_ascii(&body[lt + 2..gt]);
            if local_name(rn) == item_name && depth > 0 {
                depth -= 1;
                if depth == 0 {
                    if let Some(st) = open_start.take() {
                        out.push(String::from_utf8_lossy(&body[st..tag_end]).into_owned());
                    }
                }
            }
            pos = tag_end;
            continue;
        }

        let is_empty = gt > lt + 1 && body[gt - 1] == b'/';
        let content_end = if is_empty { gt - 1 } else { gt };
        let mut np = lt + 1;
        while np < content_end && !body[np].is_ascii_whitespace() {
            np += 1;
        }
        if local_name(&body[lt + 1..np]) == item_name {
            if is_empty {
                if depth == 0 {
                    out.push(String::from_utf8_lossy(&body[lt..tag_end]).into_owned());
                }
            } else {
                if depth == 0 {
                    open_start = Some(lt);
                }
                depth += 1;
            }
        }
        pos = tag_end;
    }
    out
}

/// Uporządkowana mapa atrybutów (zachowuje kolejność wstawiania jak JS `Map`).
#[derive(Debug, Clone, Default)]
struct OrderedAttrs {
    entries: Vec<(String, String)>,
}

impl OrderedAttrs {
    fn parse(raw: &[u8]) -> Self {
        let mut entries = Vec::new();
        for (raw_k, _local_k, v) in RawAttrIter::new(raw) {
            let ks = String::from_utf8_lossy(raw_k).into_owned();
            let vs = String::from_utf8_lossy(v).into_owned();
            if let Some(slot) = entries.iter_mut().find(|(ek, _)| ek == &ks) {
                slot.1 = vs;
            } else {
                entries.push((ks, vs));
            }
        }
        Self { entries }
    }

    fn get(&self, key: &str) -> Option<&str> {
        self.entries
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    }

    fn set(&mut self, key: &str, val: String) {
        if let Some(slot) = self.entries.iter_mut().find(|(k, _)| k == key) {
            slot.1 = val;
        } else {
            self.entries.push((key.to_string(), val));
        }
    }

    fn remove(&mut self, key: &str) {
        self.entries.retain(|(k, _)| k != key);
    }

    fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }

    fn to_attr_string(&self) -> String {
        let mut s = String::new();
        for (k, v) in &self.entries {
            s.push(' ');
            s.push_str(k);
            s.push_str("=\"");
            s.push_str(v);
            s.push('"');
        }
        s
    }
}

/// Element złożony z dzieci (`font`, `border`, `xf`).
struct ParsedStyleEl {
    prefix: String,
    name: String,
    attrs: String,
    kids: Vec<(String, String)>,
    extra: Vec<String>,
}

impl ParsedStyleEl {
    fn parse(xml: &str, fallback_name: &str, fallback_prefix: &str) -> Self {
        let bytes = xml.as_bytes();
        let Some(gt) = find_tag_end(bytes, 1) else {
            return Self {
                prefix: fallback_prefix.to_string(),
                name: fallback_name.to_string(),
                attrs: String::new(),
                kids: Vec::new(),
                extra: Vec::new(),
            };
        };
        let is_empty = gt > 1 && bytes[gt - 1] == b'/';
        let head_end = if is_empty { gt - 1 } else { gt };
        let mut np = 1usize;
        while np < head_end && !bytes[np].is_ascii_whitespace() {
            np += 1;
        }
        let raw_name = &bytes[1..np];
        let (prefix, name) = match raw_name.iter().rposition(|&b| b == b':') {
            Some(c) => (
                String::from_utf8_lossy(&raw_name[..=c]).into_owned(),
                String::from_utf8_lossy(&raw_name[c + 1..]).into_owned(),
            ),
            None => (
                String::new(),
                String::from_utf8_lossy(raw_name).into_owned(),
            ),
        };
        let attrs = String::from_utf8_lossy(&bytes[np..head_end]).into_owned();
        let mut el = Self {
            prefix,
            name,
            attrs,
            kids: Vec::new(),
            extra: Vec::new(),
        };
        if is_empty {
            return el;
        }
        // Wnętrze do ostatniego `</`
        let close_pos = xml.rfind("</").unwrap_or(xml.len());
        if close_pos <= gt + 1 {
            return el;
        }
        let inner = &bytes[gt + 1..close_pos];
        let mut pos = 0usize;
        let len = inner.len();
        while pos < len {
            let Some(rlt) = inner[pos..].iter().position(|&b| b == b'<') else {
                break;
            };
            let lt = pos + rlt;
            if lt + 1 >= len {
                break;
            }
            let next = inner[lt + 1];
            if next == b'/' || next == b'?' || next == b'!' {
                pos = find_tag_end(inner, lt + 1).map(|p| p + 1).unwrap_or(len);
                continue;
            }
            let Some(cgt) = find_tag_end(inner, lt + 1) else {
                break;
            };
            let cend = cgt + 1;
            let cempty = cgt > lt + 1 && inner[cgt - 1] == b'/';
            let chead_end = if cempty { cgt - 1 } else { cgt };
            let mut cnp = lt + 1;
            while cnp < chead_end && !inner[cnp].is_ascii_whitespace() {
                cnp += 1;
            }
            let k_raw = &inner[lt + 1..cnp];
            let k_local = String::from_utf8_lossy(local_name(k_raw)).into_owned();
            let elem_end = if cempty {
                cend
            } else {
                // Szukamy zamykającego tagu o tej samej nazwie
                let mut depth = 1usize;
                let mut p = cend;
                let mut found = len;
                while p < len {
                    let Some(slt) = inner[p..].iter().position(|&b| b == b'<') else {
                        break;
                    };
                    let alt = p + slt;
                    let Some(agt) = find_tag_end(inner, alt + 1) else {
                        break;
                    };
                    let aend = agt + 1;
                    if alt + 1 < len && inner[alt + 1] == b'/' {
                        let rn = trim_ascii(&inner[alt + 2..agt]);
                        if local_name(rn) == k_local.as_bytes() {
                            depth -= 1;
                            if depth == 0 {
                                found = aend;
                                break;
                            }
                        }
                    } else if alt + 1 < len && inner[alt + 1] != b'?' && inner[alt + 1] != b'!' {
                        let ae = agt > alt + 1 && inner[agt - 1] == b'/';
                        if !ae {
                            let mut anp = alt + 1;
                            while anp < agt && !inner[anp].is_ascii_whitespace() {
                                anp += 1;
                            }
                            if local_name(&inner[alt + 1..anp]) == k_local.as_bytes() {
                                depth += 1;
                            }
                        }
                    }
                    p = aend;
                }
                found
            };
            let raw_kid = String::from_utf8_lossy(&inner[lt..elem_end]).into_owned();
            if el.kids.iter().any(|(k, _)| k == &k_local) {
                el.extra.push(raw_kid);
            } else {
                el.kids.push((k_local, raw_kid));
            }
            pos = elem_end;
        }
        el
    }

    fn get_kid(&self, key: &str) -> Option<&str> {
        self.kids
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    }

    fn set_kid(&mut self, key: &str, raw: String) {
        if let Some(slot) = self.kids.iter_mut().find(|(k, _)| k == key) {
            slot.1 = raw;
        } else {
            self.kids.push((key.to_string(), raw));
        }
    }

    fn remove_kid(&mut self, key: &str) {
        self.kids.retain(|(k, _)| k != key);
    }

    fn serialize(&self, order: &[&str]) -> String {
        let mut body = String::new();
        for &k in order {
            if let Some(v) = self.get_kid(k) {
                body.push_str(v);
            }
        }
        for (k, v) in &self.kids {
            if !order.contains(&k.as_str()) {
                body.push_str(v);
            }
        }
        for ex in &self.extra {
            body.push_str(ex);
        }
        if body.is_empty() {
            format!("<{}{}{}/>", self.prefix, self.name, self.attrs)
        } else {
            format!(
                "<{}{}{}>{}</{}{}>",
                self.prefix, self.name, self.attrs, body, self.prefix, self.name
            )
        }
    }
}

// ============================================================================
// Główny `StyleWriter`
// ============================================================================

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
enum StyleKind {
    Xf,
    Font,
    Fill,
    Border,
}

pub struct StyleWriter {
    prefix: String,
    has_numfmts_sec: bool,
    has_fonts_sec: bool,
    has_fills_sec: bool,
    has_borders_sec: bool,
    xfs: Vec<String>,
    fonts: Vec<String>,
    fills: Vec<String>,
    borders: Vec<String>,
    base_xf: usize,
    base_font: usize,
    base_fill: usize,
    base_border: usize,
    numfmt_tags: Vec<String>,
    base_numfmts: usize,
    custom_fmts: HashMap<u32, String>,
    max_fmt_id: u32,
    index_of_item: HashMap<(StyleKind, String), usize>,
    cache: HashMap<(usize, bool, String), u32>,
}

impl StyleWriter {
    pub fn parse(styles_xml: &[u8]) -> Option<Self> {
        let xf_sec = find_section(styles_xml, b"cellXfs")?;
        let prefix = xf_sec.prefix;
        let xfs = extract_items(xf_sec.body.as_bytes(), b"xf");
        if xfs.is_empty() {
            return None;
        }

        let font_sec = find_section(styles_xml, b"fonts");
        let fill_sec = find_section(styles_xml, b"fills");
        let border_sec = find_section(styles_xml, b"borders");
        let numfmt_sec = find_section(styles_xml, b"numFmts");

        let fonts = font_sec
            .as_ref()
            .map(|s| extract_items(s.body.as_bytes(), b"font"))
            .unwrap_or_default();
        let fills = fill_sec
            .as_ref()
            .map(|s| extract_items(s.body.as_bytes(), b"fill"))
            .unwrap_or_default();
        let borders = border_sec
            .as_ref()
            .map(|s| extract_items(s.body.as_bytes(), b"border"))
            .unwrap_or_default();
        let numfmt_tags = numfmt_sec
            .as_ref()
            .map(|s| extract_items(s.body.as_bytes(), b"numFmt"))
            .unwrap_or_default();

        let mut custom_fmts = HashMap::new();
        let mut max_fmt_id: u32 = 163;
        for tag in &numfmt_tags {
            let bytes = tag.as_bytes();
            let gt = find_tag_end(bytes, 1).unwrap_or(bytes.len());
            let end = if gt > 1 && bytes[gt - 1] == b'/' { gt - 1 } else { gt };
            let mut np = 1usize;
            while np < end && !bytes[np].is_ascii_whitespace() {
                np += 1;
            }
            let attrs = OrderedAttrs::parse(&bytes[np..end]);
            if let Some(id_s) = attrs.get("numFmtId") {
                if let Ok(id) = id_s.parse::<u32>() {
                    let code = unescape_xml(attrs.get("formatCode").unwrap_or("").as_bytes())
                        .into_owned();
                    custom_fmts.insert(id, code);
                    if id > max_fmt_id {
                        max_fmt_id = id;
                    }
                }
            }
        }

        let mut index_of_item = HashMap::new();
        for (i, x) in xfs.iter().enumerate() {
            index_of_item.entry((StyleKind::Xf, x.clone())).or_insert(i);
        }
        for (i, x) in fonts.iter().enumerate() {
            index_of_item
                .entry((StyleKind::Font, x.clone()))
                .or_insert(i);
        }
        for (i, x) in fills.iter().enumerate() {
            index_of_item
                .entry((StyleKind::Fill, x.clone()))
                .or_insert(i);
        }
        for (i, x) in borders.iter().enumerate() {
            index_of_item
                .entry((StyleKind::Border, x.clone()))
                .or_insert(i);
        }

        Some(Self {
            prefix,
            has_numfmts_sec: numfmt_sec.is_some(),
            has_fonts_sec: font_sec.is_some(),
            has_fills_sec: fill_sec.is_some(),
            has_borders_sec: border_sec.is_some(),
            base_xf: xfs.len(),
            base_font: fonts.len(),
            base_fill: fills.len(),
            base_border: borders.len(),
            base_numfmts: numfmt_tags.len(),
            xfs,
            fonts,
            fills,
            borders,
            numfmt_tags,
            custom_fmts,
            max_fmt_id,
            index_of_item,
            cache: HashMap::new(),
        })
    }

    fn add_item(&mut self, kind: StyleKind, xml: String) -> usize {
        let key = (kind, xml.clone());
        if let Some(&idx) = self.index_of_item.get(&key) {
            return idx;
        }
        let list = match kind {
            StyleKind::Xf => &mut self.xfs,
            StyleKind::Font => &mut self.fonts,
            StyleKind::Fill => &mut self.fills,
            StyleKind::Border => &mut self.borders,
        };
        list.push(xml);
        let idx = list.len() - 1;
        self.index_of_item.insert(key, idx);
        idx
    }

    fn numfmt_id_for(&mut self, code: Option<&str>) -> u32 {
        let Some(c) = code else {
            return 0;
        };
        if let Some(id) = builtin_numfmt_id(c) {
            return id;
        }
        // Deterministyczne wyszukanie istniejącego custom formatu
        let mut found: Option<u32> = None;
        for (&id, val) in &self.custom_fmts {
            if val == c {
                found = Some(match found {
                    Some(prev) => prev.min(id),
                    None => id,
                });
            }
        }
        if let Some(id) = found {
            return id;
        }
        self.max_fmt_id += 1;
        let id = self.max_fmt_id;
        self.custom_fmts.insert(id, c.to_string());
        self.numfmt_tags.push(format!(
            "<{}numFmt numFmtId=\"{}\" formatCode=\"{}\"/>",
            self.prefix,
            id,
            escape_xml_attr(c)
        ));
        id
    }

    fn is_date_fmt_id(&self, id: u32) -> bool {
        BUILTIN_DATE_FMT_IDS.contains(&id)
            || self
                .custom_fmts
                .get(&id)
                .map(|c| is_date_format_code(c))
                .unwrap_or(false)
    }

    fn patch_font(&self, font_xml: &str, fmt: &FmtDelta) -> String {
        let mut el = ParsedStyleEl::parse(font_xml, "font", &self.prefix);
        let p = el.prefix.clone();

        let apply_flag = |el: &mut ParsedStyleEl, val: Option<bool>, tag: &str| {
            if let Some(on) = val {
                if on {
                    el.set_kid(tag, format!("<{p}{tag}/>"));
                } else {
                    el.remove_kid(tag);
                }
            }
        };
        apply_flag(&mut el, fmt.b, "b");
        apply_flag(&mut el, fmt.i, "i");
        apply_flag(&mut el, fmt.strike, "strike");
        apply_flag(&mut el, fmt.u, "u");

        if let Some(sz) = fmt.sz {
            if sz > 0.0 && sz.is_finite() {
                el.set_kid("sz", format!("<{p}sz val=\"{}\"/>", format_num(sz)));
            }
        }
        if let Some(ref color_opt) = fmt.color {
            match color_opt.as_deref().and_then(norm_hex_color) {
                Some(rgb) => el.set_kid("color", format!("<{p}color rgb=\"{rgb}\"/>")),
                None => el.remove_kid("color"),
            }
        }
        if let Some(ref name) = fmt.font_name {
            if !name.is_empty() {
                el.set_kid(
                    "name",
                    format!("<{p}name val=\"{}\"/>", escape_xml_attr(name)),
                );
            }
        }
        el.serialize(&STYLE_FONT_ORDER)
    }

    fn fill_xml(&self, color: Option<&str>) -> String {
        let p = &self.prefix;
        match color.and_then(norm_hex_color) {
            Some(rgb) => format!(
                "<{p}fill><{p}patternFill patternType=\"solid\"><{p}fgColor rgb=\"{rgb}\"/><{p}bgColor indexed=\"64\"/></{p}patternFill></{p}fill>"
            ),
            None => format!("<{p}fill><{p}patternFill patternType=\"none\"/></{p}fill>"),
        }
    }

    fn patch_border(&self, border_xml: &str, edges: &BorderDelta) -> String {
        let mut el = ParsedStyleEl::parse(border_xml, "border", &self.prefix);
        let p = el.prefix.clone();

        let apply_side = |el: &mut ParsedStyleEl, side: &str, edge: &Option<BorderEdgeDelta>| {
            let Some(e) = edge else {
                return;
            };
            let style = e.style.as_deref().unwrap_or("");
            if style.is_empty() || style == "none" {
                el.set_kid(side, format!("<{p}{side}/>"));
                return;
            }
            let color = match e.color.as_deref().and_then(norm_hex_color) {
                Some(rgb) => format!("<{p}color rgb=\"{rgb}\"/>"),
                None => format!("<{p}color indexed=\"64\"/>"),
            };
            el.set_kid(
                side,
                format!("<{p}{side} style=\"{style}\">{color}</{p}{side}>"),
            );
        };
        apply_side(&mut el, "left", &edges.left);
        apply_side(&mut el, "right", &edges.right);
        apply_side(&mut el, "top", &edges.top);
        apply_side(&mut el, "bottom", &edges.bottom);

        for side in ["left", "right", "top", "bottom", "diagonal"] {
            if el.get_kid(side).is_none() {
                el.set_kid(side, format!("<{p}{side}/>"));
            }
        }
        el.serialize(&STYLE_BORDER_ORDER)
    }

    /// Zwraca indeks stylu z formatem daty (odpowiednik `DateStyler::ensure`).
    pub fn ensure_date(&mut self, s_idx: u32) -> u32 {
        let i0 = if (s_idx as usize) < self.xfs.len() {
            s_idx as usize
        } else {
            0
        };
        let xf_el = ParsedStyleEl::parse(&self.xfs[i0], "xf", &self.prefix);
        let attrs = OrderedAttrs::parse(xf_el.attrs.as_bytes());
        let fid = attrs
            .get("numFmtId")
            .and_then(|s| s.parse::<u32>().ok())
            .unwrap_or(0);
        if self.is_date_fmt_id(fid) {
            return i0 as u32;
        }
        self.with_fmt(s_idx, None, true)
    }

    /// Nanosi deltę `fmt` (oraz opcjonalnie wymusza format daty) na styl `s_idx`.
    pub fn with_fmt(&mut self, s_idx: u32, fmt: Option<&FmtDelta>, is_date: bool) -> u32 {
        let i0 = if (s_idx as usize) < self.xfs.len() {
            s_idx as usize
        } else {
            0
        };
        let key = (
            i0,
            is_date,
            fmt.map(|f| f.cache_key.clone()).unwrap_or_default(),
        );
        if let Some(&cached) = self.cache.get(&key) {
            return cached;
        }

        let base_idx = if fmt.map(|f| f.reset).unwrap_or(false) {
            0
        } else {
            i0
        };
        let mut xf_el = ParsedStyleEl::parse(&self.xfs[base_idx], "xf", &self.prefix);
        let mut attrs = OrderedAttrs::parse(xf_el.attrs.as_bytes());
        let mut alignment = xf_el
            .get_kid("alignment")
            .map(|raw| {
                let b = raw.as_bytes();
                let gt = find_tag_end(b, 1).unwrap_or(b.len());
                let end = if gt > 1 && b[gt - 1] == b'/' { gt - 1 } else { gt };
                let mut np = 1usize;
                while np < end && !b[np].is_ascii_whitespace() {
                    np += 1;
                }
                OrderedAttrs::parse(&b[np..end])
            })
            .unwrap_or_default();

        if let Some(f) = fmt {
            if f.has_font_keys() {
                let font_id = attrs
                    .get("fontId")
                    .and_then(|s| s.parse::<usize>().ok())
                    .unwrap_or(0);
                let fallback = format!("<{}font/>", self.prefix);
                let base_font = self
                    .fonts
                    .get(font_id)
                    .map(|s| s.as_str())
                    .unwrap_or(&fallback);
                let patched = self.patch_font(base_font, f);
                let new_id = self.add_item(StyleKind::Font, patched);
                attrs.set("fontId", new_id.to_string());
                attrs.set("applyFont", "1".to_string());
            }
            if let Some(ref fill_opt) = f.fill {
                let xml = self.fill_xml(fill_opt.as_deref());
                let new_id = self.add_item(StyleKind::Fill, xml);
                attrs.set("fillId", new_id.to_string());
                attrs.set("applyFill", "1".to_string());
            }
            if let Some(ref border) = f.border {
                let border_id = attrs
                    .get("borderId")
                    .and_then(|s| s.parse::<usize>().ok())
                    .unwrap_or(0);
                let fallback = format!("<{}border/>", self.prefix);
                let base_border = self
                    .borders
                    .get(border_id)
                    .map(|s| s.as_str())
                    .unwrap_or(&fallback);
                let patched = self.patch_border(base_border, border);
                let new_id = self.add_item(StyleKind::Border, patched);
                attrs.set("borderId", new_id.to_string());
                attrs.set("applyBorder", "1".to_string());
            }
            if let Some(ref nf_opt) = f.num_fmt {
                let nid = self.numfmt_id_for(nf_opt.as_deref());
                attrs.set("numFmtId", nid.to_string());
                attrs.set("applyNumberFormat", "1".to_string());
            } else if is_date {
                let cur_nf = attrs
                    .get("numFmtId")
                    .and_then(|s| s.parse::<u32>().ok())
                    .unwrap_or(0);
                if !self.is_date_fmt_id(cur_nf) {
                    attrs.set("numFmtId", "14".to_string());
                    attrs.set("applyNumberFormat", "1".to_string());
                }
            }

            let mut align_changed = false;
            if let Some(ref h_opt) = f.h {
                align_changed = true;
                match h_opt.as_deref().filter(|s| !s.is_empty()) {
                    Some(v) => alignment.set("horizontal", v.to_string()),
                    None => alignment.remove("horizontal"),
                }
            }
            if let Some(ref v_opt) = f.v {
                align_changed = true;
                match v_opt.as_deref().filter(|s| !s.is_empty()) {
                    Some(v) => alignment.set("vertical", v.to_string()),
                    None => alignment.remove("vertical"),
                }
            }
            if let Some(wrap) = f.wrap {
                align_changed = true;
                if wrap {
                    alignment.set("wrapText", "1".to_string());
                } else {
                    alignment.remove("wrapText");
                }
            }
            if align_changed {
                attrs.set("applyAlignment", "1".to_string());
                if !alignment.is_empty() {
                    let tag = format!("<{}alignment{}/>", xf_el.prefix, alignment.to_attr_string());
                    xf_el.set_kid("alignment", tag);
                } else {
                    xf_el.remove_kid("alignment");
                }
            }
        } else if is_date {
            let cur_nf = attrs
                .get("numFmtId")
                .and_then(|s| s.parse::<u32>().ok())
                .unwrap_or(0);
            if !self.is_date_fmt_id(cur_nf) {
                attrs.set("numFmtId", "14".to_string());
                attrs.set("applyNumberFormat", "1".to_string());
            }
        }

        for k in ["fontId", "fillId", "borderId", "numFmtId"] {
            if attrs.get(k).is_none() {
                attrs.set(k, "0".to_string());
            }
        }

        xf_el.attrs = attrs.to_attr_string();
        let serialized = xf_el.serialize(&XF_CHILD_ORDER);
        let idx = self.add_item(StyleKind::Xf, serialized) as u32;
        self.cache.insert(key, idx);
        idx
    }

    pub fn changed(&self) -> bool {
        self.xfs.len() != self.base_xf
            || self.fonts.len() != self.base_font
            || self.fills.len() != self.base_fill
            || self.borders.len() != self.base_border
            || self.numfmt_tags.len() != self.base_numfmts
    }

    pub fn apply(&self, orig_xml: &[u8]) -> Vec<u8> {
        if !self.changed() {
            return orig_xml.to_vec();
        }
        let mut out = orig_xml.to_vec();

        if self.numfmt_tags.len() != self.base_numfmts {
            let mut tag = format!(
                "<{}numFmts count=\"{}\">",
                self.prefix,
                self.numfmt_tags.len()
            );
            for t in &self.numfmt_tags {
                tag.push_str(t);
            }
            tag.push_str(&format!("</{}numFmts>", self.prefix));

            if self.has_numfmts_sec {
                if let Some(sec) = find_section(&out, b"numFmts") {
                    let mut next = Vec::with_capacity(out.len() + tag.len());
                    next.extend_from_slice(&out[..sec.start]);
                    next.extend_from_slice(tag.as_bytes());
                    next.extend_from_slice(&out[sec.end..]);
                    out = next;
                }
            } else if let Some(insert_at) = find_style_sheet_open_end(&out) {
                let mut next = Vec::with_capacity(out.len() + tag.len());
                next.extend_from_slice(&out[..insert_at]);
                next.extend_from_slice(tag.as_bytes());
                next.extend_from_slice(&out[insert_at..]);
                out = next;
            }
        }

        if self.has_fonts_sec && self.fonts.len() != self.base_font {
            out = rewrite_section(&out, b"fonts", &self.fonts[self.base_font..], self.fonts.len());
        }
        if self.has_fills_sec && self.fills.len() != self.base_fill {
            out = rewrite_section(&out, b"fills", &self.fills[self.base_fill..], self.fills.len());
        }
        if self.has_borders_sec && self.borders.len() != self.base_border {
            out = rewrite_section(
                &out,
                b"borders",
                &self.borders[self.base_border..],
                self.borders.len(),
            );
        }
        if self.xfs.len() != self.base_xf {
            out = rewrite_section(&out, b"cellXfs", &self.xfs[self.base_xf..], self.xfs.len());
        }
        out
    }
}

fn find_style_sheet_open_end(xml: &[u8]) -> Option<usize> {
    let mut pos = 0usize;
    let len = xml.len();
    while pos < len {
        let rlt = xml[pos..].iter().position(|&b| b == b'<')?;
        let lt = pos + rlt;
        if lt + 1 >= len {
            return None;
        }
        let next = xml[lt + 1];
        if next == b'?' {
            pos = find_seq(xml, lt + 2, b"?>").map(|p| p + 2).unwrap_or(len);
            continue;
        }
        if next == b'!' {
            pos = find_tag_end(xml, lt + 2).map(|p| p + 1).unwrap_or(len);
            continue;
        }
        let gt = find_tag_end(xml, lt + 1)?;
        if next != b'/' {
            let mut np = lt + 1;
            while np < gt && !xml[np].is_ascii_whitespace() {
                np += 1;
            }
            if local_name(&xml[lt + 1..np]) == b"styleSheet" {
                return Some(gt + 1);
            }
        }
        pos = gt + 1;
    }
    None
}

fn rewrite_section(xml: &[u8], sec_name: &[u8], added: &[String], total: usize) -> Vec<u8> {
    let Some(sec) = find_section(xml, sec_name) else {
        return xml.to_vec();
    };
    let mut attrs = OrderedAttrs::parse(sec.attrs.as_bytes());
    attrs.set("count", total.to_string());
    let name_str = std::str::from_utf8(sec_name).unwrap_or("");
    let added_len: usize = added.iter().map(|s| s.len()).sum();

    let mut out = Vec::with_capacity(xml.len() + added_len + 32);
    out.extend_from_slice(&xml[..sec.start]);
    out.push(b'<');
    out.extend_from_slice(sec.prefix.as_bytes());
    out.extend_from_slice(name_str.as_bytes());
    out.extend_from_slice(attrs.to_attr_string().as_bytes());
    out.push(b'>');
    out.extend_from_slice(sec.body.as_bytes());
    for item in added {
        out.extend_from_slice(item.as_bytes());
    }
    out.extend_from_slice(b"</");
    out.extend_from_slice(sec.prefix.as_bytes());
    out.extend_from_slice(name_str.as_bytes());
    out.push(b'>');
    out.extend_from_slice(&xml[sec.end..]);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    const SAMPLE_STYLES: &str = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
        "<fonts count=\"1\" x14ac:knownFonts=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>",
        "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>",
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
        "<cellXfs count=\"2\">",
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>",
        "<xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"><alignment horizontal=\"center\"/></xf>",
        "</cellXfs></styleSheet>"
    );

    #[test]
    fn test_style_writer_fmt_dedup_and_apply() {
        let mut sw = StyleWriter::parse(SAMPLE_STYLES.as_bytes()).expect("parse styles");
        let delta = FmtDelta {
            b: Some(true),
            color: Some(Some("#FF0000".into())),
            fill: Some(Some("#FFF3CD".into())),
            num_fmt: Some(Some("#,##0.00 \"zł\"".into())),
            h: Some(Some("right".into())),
            wrap: Some(true),
            cache_key: "bold-red-fill-zl".into(),
            ..Default::default()
        };

        let idx1 = sw.with_fmt(0, Some(&delta), false);
        let idx2 = sw.with_fmt(0, Some(&delta), false);
        assert_eq!(idx1, 2);
        assert_eq!(idx1, idx2, "identyczny styl musi byc scalony");
        assert!(sw.changed());

        let out = String::from_utf8(sw.apply(SAMPLE_STYLES.as_bytes())).unwrap();
        assert!(out.contains("<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"#,##0.00 &quot;zł&quot;\"/></numFmts>"));
        assert!(out.contains("<fonts count=\"2\" x14ac:knownFonts=\"1\">"));
        assert!(out.contains("<b/><sz val=\"11\"/><color rgb=\"FFFF0000\"/><name val=\"Calibri\"/>"));
        assert!(out.contains("<fills count=\"3\">"));
        assert!(out.contains("<fgColor rgb=\"FFFFF3CD\"/>"));
        assert!(out.contains("<cellXfs count=\"3\">"));
        assert!(out.contains("horizontal=\"right\" wrapText=\"1\""));
    }

    #[test]
    fn test_style_writer_border_and_date() {
        let mut sw = StyleWriter::parse(SAMPLE_STYLES.as_bytes()).expect("parse styles");
        let date_idx = sw.ensure_date(1);
        assert_eq!(date_idx, 2);

        let bdelta = FmtDelta {
            border: Some(BorderDelta {
                bottom: Some(BorderEdgeDelta {
                    style: Some("medium".into()),
                    color: Some("#003366".into()),
                }),
                ..Default::default()
            }),
            cache_key: "border-bottom".into(),
            ..Default::default()
        };
        let b_idx = sw.with_fmt(0, Some(&bdelta), false);
        assert_eq!(b_idx, 3);
        let out = String::from_utf8(sw.apply(SAMPLE_STYLES.as_bytes())).unwrap();
        assert!(out.contains("<borders count=\"2\">"));
        assert!(out.contains("<bottom style=\"medium\"><color rgb=\"FF003366\"/></bottom>"));
        assert!(out.contains("numFmtId=\"14\""));
    }
}
