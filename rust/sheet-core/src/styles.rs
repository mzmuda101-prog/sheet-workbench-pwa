// Parser stylów (`xl/styles.xml`) i motywu (`xl/theme/theme1.xml`) z pliku .xlsx.
// Buduje strukturę zgodną 1:1 z `wb.Styles` i `wb.Themes` używanymi przez `app/table.js`
// i `app/build-rows-core.js`, bez zewnętrznych zależności JSON (lekki ręczny serializer).

use crate::xml_scan::{attr_str, local_name, unescape_xml, AttrIter, XmlEvent, XmlScanner};
use std::collections::HashMap;

#[derive(Debug, Clone, Default)]
pub struct ColorSpec {
    pub rgb: Option<String>,
    pub theme: Option<u32>,
    pub indexed: Option<u32>,
    pub tint: Option<f64>,
    pub auto: Option<String>,
}

impl ColorSpec {
    pub fn is_empty(&self) -> bool {
        self.rgb.is_none()
            && self.theme.is_none()
            && self.indexed.is_none()
            && self.tint.is_none()
            && self.auto.is_none()
    }

    pub fn write_json(&self, out: &mut String) {
        out.push('{');
        let mut first = true;
        if let Some(ref rgb) = self.rgb {
            json_kv_str(out, &mut first, "rgb", rgb);
        }
        if let Some(theme) = self.theme {
            json_kv_u32(out, &mut first, "theme", theme);
        }
        if let Some(idx) = self.indexed {
            json_kv_u32(out, &mut first, "indexed", idx);
        }
        if let Some(tint) = self.tint {
            json_kv_f64(out, &mut first, "tint", tint);
        }
        if let Some(ref auto) = self.auto {
            json_kv_str(out, &mut first, "auto", auto);
        }
        out.push('}');
    }
}

#[derive(Debug, Clone, Default)]
pub struct FontSpec {
    pub name: Option<String>,
    pub sz: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub color: Option<ColorSpec>,
}

#[derive(Debug, Clone, Default)]
pub struct GradientStop {
    pub position: f64,
    pub color: ColorSpec,
}

#[derive(Debug, Clone, Default)]
pub struct GradientSpec {
    pub gtype: String,
    pub degree: f64,
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub stops: Vec<GradientStop>,
}

#[derive(Debug, Clone, Default)]
pub struct FillSpec {
    pub pattern_type: Option<String>,
    pub fg_color: Option<ColorSpec>,
    pub bg_color: Option<ColorSpec>,
    pub gradient: Option<GradientSpec>,
}

#[derive(Debug, Clone, Default)]
pub struct BorderEdge {
    pub style: String,
    pub color: Option<ColorSpec>,
}

#[derive(Debug, Clone, Default)]
pub struct BorderSpec {
    pub top: Option<BorderEdge>,
    pub right: Option<BorderEdge>,
    pub bottom: Option<BorderEdge>,
    pub left: Option<BorderEdge>,
}

#[derive(Debug, Clone, Default)]
pub struct AlignmentSpec {
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap_text: bool,
}

#[derive(Debug, Clone, Default)]
pub struct CellXfSpec {
    pub num_fmt_id: u32,
    pub font_id: u32,
    pub fill_id: u32,
    pub border_id: u32,
    pub alignment: Option<AlignmentSpec>,
}

#[derive(Debug, Clone, Default)]
pub struct WorkbookStyles {
    pub num_fmts: HashMap<u32, String>,
    pub fonts: Vec<FontSpec>,
    pub fills: Vec<FillSpec>,
    pub borders: Vec<BorderSpec>,
    pub cell_xfs: Vec<CellXfSpec>,
}

#[derive(Debug, Clone)]
pub struct ThemeColor {
    pub name: String,
    pub rgb: String,
}

// ─────────────────────────────────────────────────────────────────────────────
// Pomocniki lekkiego serializera JSON (0 zależności, ułamek ms)
// ─────────────────────────────────────────────────────────────────────────────

pub fn json_escape(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                use std::fmt::Write;
                let _ = write!(out, "\\u{:04x}", c as u32);
            }
            c => out.push(c),
        }
    }
    out.push('"');
}

pub fn json_comma(out: &mut String, first: &mut bool) {
    if !*first {
        out.push(',');
    }
    *first = false;
}

pub fn json_kv_str(out: &mut String, first: &mut bool, k: &str, v: &str) {
    json_comma(out, first);
    json_escape(out, k);
    out.push(':');
    json_escape(out, v);
}

pub fn json_kv_u32(out: &mut String, first: &mut bool, k: &str, v: u32) {
    use std::fmt::Write;
    json_comma(out, first);
    json_escape(out, k);
    out.push(':');
    let _ = write!(out, "{v}");
}

pub fn json_kv_i32(out: &mut String, first: &mut bool, k: &str, v: i32) {
    use std::fmt::Write;
    json_comma(out, first);
    json_escape(out, k);
    out.push(':');
    let _ = write!(out, "{v}");
}

pub fn json_kv_f64(out: &mut String, first: &mut bool, k: &str, v: f64) {
    use std::fmt::Write;
    if !v.is_finite() {
        return;
    }
    json_comma(out, first);
    json_escape(out, k);
    out.push(':');
    let _ = write!(out, "{v}");
}

pub fn json_kv_bool(out: &mut String, first: &mut bool, k: &str, v: bool) {
    json_comma(out, first);
    json_escape(out, k);
    out.push_str(if v { ":true" } else { ":false" });
}

// ─────────────────────────────────────────────────────────────────────────────
// Wbudowane formaty liczbowe i datowe Excela (ECMA-376)
// ─────────────────────────────────────────────────────────────────────────────

pub fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    match id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),
        14 => Some("m/d/yy"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("m/d/yy h:mm"),
        37 => Some("#,##0 ;(#,##0)"),
        38 => Some("#,##0 ;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        _ => None,
    }
}

/// Zwraca kod formatu dla `numFmtId` (własny z `styles.xml` albo wbudowany Excela).
pub fn resolve_num_fmt<'a>(styles: &'a WorkbookStyles, id: u32) -> Option<&'a str> {
    if let Some(custom) = styles.num_fmts.get(&id) {
        return Some(custom.as_str());
    }
    builtin_num_fmt(id)
}

/// Rozpoznaje, czy format liczbowy Excela jest formatem daty/czasu (zgodne z `XLSX.SSF.is_date`).
pub fn is_date_num_fmt(id: u32, code: Option<&str>) -> bool {
    if matches!(id, 14..=22 | 45..=47) {
        return true;
    }
    let s = match code {
        Some(c) if !c.is_empty() && c != "General" && c != "@" => c,
        _ => return false,
    };
    // Usuwamy sekcje w cudzysłowach `"..."`, nawiasach `[...]` (poza `[h]/[m]/[s]`) i znaki po `\`.
    let b = s.as_bytes();
    let mut i = 0;
    let mut in_quote = false;
    while i < b.len() {
        let c = b[i];
        if c == b'"' {
            in_quote = !in_quote;
            i += 1;
            continue;
        }
        if in_quote {
            i += 1;
            continue;
        }
        if c == b'\\' || c == b'_' || c == b'*' {
            i += 2;
            continue;
        }
        if c == b'[' {
            // `[h]`, `[m]`, `[s]` to czas trwania (data/czas)
            let start = i + 1;
            while i < b.len() && b[i] != b']' {
                i += 1;
            }
            let inner = &b[start..i.min(b.len())];
            if !inner.is_empty()
                && inner.iter().all(|&x| matches!(x.to_ascii_lowercase(), b'h' | b'm' | b's'))
            {
                return true;
            }
            i += 1;
            continue;
        }
        if matches!(c.to_ascii_lowercase(), b'y' | b'm' | b'd' | b'h' | b's') {
            return true;
        }
        i += 1;
    }
    false
}

fn parse_color_attrs(attrs: &[u8]) -> ColorSpec {
    let mut c = ColorSpec::default();
    for (k, raw_v) in AttrIter::new(attrs) {
        let val = unescape_xml(raw_v);
        match k {
            b"rgb" => c.rgb = Some(val.into_owned()),
            b"theme" => c.theme = val.parse::<u32>().ok(),
            b"indexed" => c.indexed = val.parse::<u32>().ok(),
            b"tint" => c.tint = val.parse::<f64>().ok(),
            b"auto" => c.auto = Some(val.into_owned()),
            _ => {}
        }
    }
    c
}

/// Parsuje `xl/styles.xml`.
pub fn parse_styles(xml: &[u8]) -> WorkbookStyles {
    let mut out = WorkbookStyles::default();
    let mut scanner = XmlScanner::new(xml);

    #[derive(PartialEq)]
    enum Section {
        None,
        NumFmts,
        Fonts,
        Fills,
        Borders,
        CellXfs,
    }

    let mut sec = Section::None;
    let mut cur_font: Option<FontSpec> = None;
    let mut cur_fill: Option<FillSpec> = None;
    let mut cur_grad: Option<GradientSpec> = None;
    let mut cur_stop_pos: Option<f64> = None;
    let mut cur_border: Option<BorderSpec> = None;
    let mut cur_edge: Option<(u8, BorderEdge)> = None;
    let mut cur_xf: Option<CellXfSpec> = None;

    let parse_bool_attr = |attrs: &[u8]| -> bool {
        match attr_str(attrs, b"val") {
            None => true,
            Some(v) => v != "0" && !v.eq_ignore_ascii_case("false"),
        }
    };

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name: raw_name, attrs } => {
                let name = local_name(raw_name);
                match name {
                    b"numFmts" => sec = Section::NumFmts,
                    b"fonts" => sec = Section::Fonts,
                    b"fills" => sec = Section::Fills,
                    b"borders" => sec = Section::Borders,
                    b"cellXfs" => sec = Section::CellXfs,
                    b"font" if sec == Section::Fonts => cur_font = Some(FontSpec::default()),
                    b"fill" if sec == Section::Fills => cur_fill = Some(FillSpec::default()),
                    b"patternFill" if sec == Section::Fills => {
                        if let Some(ref mut f) = cur_fill {
                            f.pattern_type = attr_str(attrs, b"patternType");
                        }
                    }
                    b"gradientFill" if sec == Section::Fills => {
                        let mut g = GradientSpec::default();
                        g.gtype = attr_str(attrs, b"type").unwrap_or_else(|| "linear".into());
                        g.degree = attr_str(attrs, b"degree").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                        g.left = attr_str(attrs, b"left").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                        g.right = attr_str(attrs, b"right").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                        g.top = attr_str(attrs, b"top").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                        g.bottom = attr_str(attrs, b"bottom").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                        cur_grad = Some(g);
                    }
                    b"stop" if cur_grad.is_some() => {
                        cur_stop_pos = attr_str(attrs, b"position").and_then(|s| s.parse().ok()).or(Some(0.0));
                    }
                    b"border" if sec == Section::Borders => cur_border = Some(BorderSpec::default()),
                    b"top" | b"right" | b"bottom" | b"left" if cur_border.is_some() => {
                        let side = match name {
                            b"top" => 0,
                            b"right" => 1,
                            b"bottom" => 2,
                            _ => 3,
                        };
                        let style = attr_str(attrs, b"style").unwrap_or_default();
                        cur_edge = Some((side, BorderEdge { style, color: None }));
                    }
                    b"xf" if sec == Section::CellXfs => {
                        cur_xf = Some(CellXfSpec {
                            num_fmt_id: attr_str(attrs, b"numFmtId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            font_id: attr_str(attrs, b"fontId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            fill_id: attr_str(attrs, b"fillId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            border_id: attr_str(attrs, b"borderId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            alignment: None,
                        });
                    }
                    _ => handle_leaf_style_elem(
                        name, attrs, &mut out, sec == Section::NumFmts,
                        &mut cur_font, &mut cur_fill, &mut cur_grad, cur_stop_pos,
                        &mut cur_edge, &mut cur_xf, parse_bool_attr,
                    ),
                }
            }
            XmlEvent::Empty { name: raw_name, attrs } => {
                let name = local_name(raw_name);
                match name {
                    b"font" if sec == Section::Fonts => out.fonts.push(FontSpec::default()),
                    b"fill" if sec == Section::Fills => out.fills.push(FillSpec::default()),
                    b"border" if sec == Section::Borders => out.borders.push(BorderSpec::default()),
                    b"patternFill" if sec == Section::Fills => {
                        if let Some(ref mut f) = cur_fill {
                            f.pattern_type = attr_str(attrs, b"patternType");
                        }
                    }
                    b"top" | b"right" | b"bottom" | b"left" if cur_border.is_some() => {
                        if let Some(style) = attr_str(attrs, b"style") {
                            if let Some(ref mut b) = cur_border {
                                let edge = Some(BorderEdge { style, color: None });
                                match name {
                                    b"top" => b.top = edge,
                                    b"right" => b.right = edge,
                                    b"bottom" => b.bottom = edge,
                                    _ => b.left = edge,
                                }
                            }
                        }
                    }
                    b"xf" if sec == Section::CellXfs => {
                        out.cell_xfs.push(CellXfSpec {
                            num_fmt_id: attr_str(attrs, b"numFmtId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            font_id: attr_str(attrs, b"fontId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            fill_id: attr_str(attrs, b"fillId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            border_id: attr_str(attrs, b"borderId").and_then(|s| s.parse().ok()).unwrap_or(0),
                            alignment: None,
                        });
                    }
                    _ => handle_leaf_style_elem(
                        name, attrs, &mut out, sec == Section::NumFmts,
                        &mut cur_font, &mut cur_fill, &mut cur_grad, cur_stop_pos,
                        &mut cur_edge, &mut cur_xf, parse_bool_attr,
                    ),
                }
            }
            XmlEvent::End { name: raw_name } => {
                let name = local_name(raw_name);
                match name {
                    b"numFmts" | b"fonts" | b"fills" | b"borders" | b"cellXfs" => sec = Section::None,
                    b"font" => { if let Some(f) = cur_font.take() { out.fonts.push(f); } }
                    b"gradientFill" => {
                        if let (Some(ref mut f), Some(g)) = (&mut cur_fill, cur_grad.take()) {
                            f.gradient = Some(g);
                        }
                    }
                    b"stop" => cur_stop_pos = None,
                    b"fill" => { if let Some(f) = cur_fill.take() { out.fills.push(f); } }
                    b"top" | b"right" | b"bottom" | b"left" => {
                        if let (Some(ref mut b), Some((side, edge))) = (&mut cur_border, cur_edge.take()) {
                            if !edge.style.is_empty() {
                                match side {
                                    0 => b.top = Some(edge),
                                    1 => b.right = Some(edge),
                                    2 => b.bottom = Some(edge),
                                    _ => b.left = Some(edge),
                                }
                            }
                        }
                    }
                    b"border" => { if let Some(b) = cur_border.take() { out.borders.push(b); } }
                    b"xf" => { if let Some(x) = cur_xf.take() { out.cell_xfs.push(x); } }
                    _ => {}
                }
            }
            _ => {}
        }
    }

    out
}

#[allow(clippy::too_many_arguments)]
fn handle_leaf_style_elem<F: Fn(&[u8]) -> bool>(
    name: &[u8],
    attrs: &[u8],
    out: &mut WorkbookStyles,
    in_num_fmts: bool,
    cur_font: &mut Option<FontSpec>,
    cur_fill: &mut Option<FillSpec>,
    cur_grad: &mut Option<GradientSpec>,
    cur_stop_pos: Option<f64>,
    cur_edge: &mut Option<(u8, BorderEdge)>,
    cur_xf: &mut Option<CellXfSpec>,
    parse_bool_attr: F,
) {
    match name {
        b"numFmt" if in_num_fmts => {
            if let (Some(id), Some(code)) = (
                attr_str(attrs, b"numFmtId").and_then(|s| s.parse::<u32>().ok()),
                attr_str(attrs, b"formatCode"),
            ) {
                out.num_fmts.insert(id, code);
            }
        }
        b"b" if cur_font.is_some() => {
            if let Some(ref mut f) = cur_font { f.bold = parse_bool_attr(attrs); }
        }
        b"i" if cur_font.is_some() => {
            if let Some(ref mut f) = cur_font { f.italic = parse_bool_attr(attrs); }
        }
        b"u" if cur_font.is_some() => {
            if let Some(ref mut f) = cur_font {
                f.underline = attr_str(attrs, b"val").map(|v| v != "none").unwrap_or(true);
            }
        }
        b"sz" if cur_font.is_some() => {
            if let Some(ref mut f) = cur_font {
                f.sz = attr_str(attrs, b"val").and_then(|s| s.parse().ok());
            }
        }
        b"name" if cur_font.is_some() => {
            if let Some(ref mut f) = cur_font {
                f.name = attr_str(attrs, b"val");
            }
        }
        b"color" => {
            let c = parse_color_attrs(attrs);
            if !c.is_empty() {
                if let (Some(ref mut g), Some(pos)) = (cur_grad, cur_stop_pos) {
                    g.stops.push(GradientStop { position: pos, color: c });
                } else if let Some(ref mut edge) = cur_edge {
                    edge.1.color = Some(c);
                } else if let Some(ref mut f) = cur_font {
                    f.color = Some(c);
                }
            }
        }
        b"fgColor" if cur_fill.is_some() => {
            let c = parse_color_attrs(attrs);
            if !c.is_empty() {
                if let Some(ref mut f) = cur_fill { f.fg_color = Some(c); }
            }
        }
        b"bgColor" if cur_fill.is_some() => {
            let c = parse_color_attrs(attrs);
            if !c.is_empty() {
                if let Some(ref mut f) = cur_fill { f.bg_color = Some(c); }
            }
        }
        b"alignment" if cur_xf.is_some() => {
            if let Some(ref mut x) = cur_xf {
                let wrap = attr_str(attrs, b"wrapText")
                    .map(|v| v == "1" || v.eq_ignore_ascii_case("true"))
                    .unwrap_or(false);
                x.alignment = Some(AlignmentSpec {
                    horizontal: attr_str(attrs, b"horizontal"),
                    vertical: attr_str(attrs, b"vertical"),
                    wrap_text: wrap,
                });
            }
        }
        _ => {}
    }
}

/// Parsuje `xl/theme/theme1.xml` → paleta kolorów motywu (`clrScheme`).
pub fn parse_theme(xml: &[u8]) -> Vec<ThemeColor> {
    let mut out = Vec::with_capacity(12);
    let mut scanner = XmlScanner::new(xml);
    let mut in_clr_scheme = false;
    let mut cur_slot: Option<String> = None;

    const SLOTS: &[&[u8]] = &[
        b"dk1", b"lt1", b"dk2", b"lt2",
        b"accent1", b"accent2", b"accent3", b"accent4", b"accent5", b"accent6",
        b"hlink", b"folHlink",
    ];

    while let Some(ev) = scanner.next_event() {
        match ev {
            XmlEvent::Start { name: raw_name, attrs } => {
                let name = local_name(raw_name);
                if name == b"clrScheme" {
                    in_clr_scheme = true;
                } else if in_clr_scheme && SLOTS.contains(&name) {
                    cur_slot = Some(String::from_utf8_lossy(name).into_owned());
                } else if in_clr_scheme && cur_slot.is_some() {
                    if let Some(rgb) = extract_theme_rgb(name, attrs) {
                        if let Some(slot) = cur_slot.take() {
                            out.push(ThemeColor { name: slot, rgb });
                        }
                    }
                }
            }
            XmlEvent::Empty { name: raw_name, attrs } => {
                if in_clr_scheme && cur_slot.is_some() {
                    let name = local_name(raw_name);
                    if let Some(rgb) = extract_theme_rgb(name, attrs) {
                        if let Some(slot) = cur_slot.take() {
                            out.push(ThemeColor { name: slot, rgb });
                        }
                    }
                }
            }
            XmlEvent::End { name: raw_name } => {
                let name = local_name(raw_name);
                if name == b"clrScheme" {
                    break;
                } else if in_clr_scheme && SLOTS.contains(&name) {
                    cur_slot = None;
                }
            }
            _ => {}
        }
    }
    out
}

fn extract_theme_rgb(name: &[u8], attrs: &[u8]) -> Option<String> {
    match name {
        b"srgbClr" => attr_str(attrs, b"val"),
        b"sysClr" => attr_str(attrs, b"lastClr").or_else(|| attr_str(attrs, b"val")),
        _ => None,
    }
}

/// Zapisuje `Styles` w formacie oczekiwanym przez `app/table.js` i `app/build-rows-core.js`.
pub fn write_styles_json(styles: &WorkbookStyles, out: &mut String) {
    out.push('{');
    // NumberFmt
    out.push_str("\"NumberFmt\":{");
    let mut first = true;
    for (&id, code) in &styles.num_fmts {
        json_comma(out, &mut first);
        let key = id.to_string();
        json_escape(out, &key);
        out.push(':');
        json_escape(out, code);
    }
    out.push_str("},\"Fonts\":[");
    for (i, f) in styles.fonts.iter().enumerate() {
        if i > 0 { out.push(','); }
        out.push('{');
        let mut ff = true;
        if let Some(ref n) = f.name { json_kv_str(out, &mut ff, "name", n); }
        if let Some(sz) = f.sz { json_kv_f64(out, &mut ff, "sz", sz); }
        if f.bold { json_kv_bool(out, &mut ff, "bold", true); }
        if f.italic { json_kv_bool(out, &mut ff, "italic", true); }
        if f.underline { json_kv_bool(out, &mut ff, "underline", true); }
        if let Some(ref c) = f.color {
            json_comma(out, &mut ff);
            out.push_str("\"color\":");
            c.write_json(out);
        }
        out.push('}');
    }
    out.push_str("],\"Fills\":[");
    for (i, f) in styles.fills.iter().enumerate() {
        if i > 0 { out.push(','); }
        out.push('{');
        let mut ff = true;
        if let Some(ref pt) = f.pattern_type { json_kv_str(out, &mut ff, "patternType", pt); }
        if let Some(ref c) = f.fg_color {
            json_comma(out, &mut ff);
            out.push_str("\"fgColor\":");
            c.write_json(out);
        }
        if let Some(ref c) = f.bg_color {
            json_comma(out, &mut ff);
            out.push_str("\"bgColor\":");
            c.write_json(out);
        }
        if let Some(ref g) = f.gradient {
            json_comma(out, &mut ff);
            out.push_str("\"gradient\":{");
            let mut gf = true;
            json_kv_str(out, &mut gf, "type", &g.gtype);
            json_kv_f64(out, &mut gf, "degree", g.degree);
            json_kv_f64(out, &mut gf, "left", g.left);
            json_kv_f64(out, &mut gf, "right", g.right);
            json_kv_f64(out, &mut gf, "top", g.top);
            json_kv_f64(out, &mut gf, "bottom", g.bottom);
            json_comma(out, &mut gf);
            out.push_str("\"stops\":[");
            for (si, st) in g.stops.iter().enumerate() {
                if si > 0 { out.push(','); }
                out.push('{');
                let mut sf = true;
                json_kv_f64(out, &mut sf, "position", st.position);
                json_comma(out, &mut sf);
                out.push_str("\"color\":");
                st.color.write_json(out);
                out.push('}');
            }
            out.push_str("]}");
        }
        out.push('}');
    }
    out.push_str("],\"Borders\":[");
    for (i, b) in styles.borders.iter().enumerate() {
        if i > 0 { out.push(','); }
        out.push('{');
        let mut bf = true;
        let write_edge = |out: &mut String, bf: &mut bool, side: &str, edge: &Option<BorderEdge>| {
            if let Some(ref e) = edge {
                json_comma(out, bf);
                json_escape(out, side);
                out.push_str(":{");
                let mut ef = true;
                json_kv_str(out, &mut ef, "style", &e.style);
                if let Some(ref c) = e.color {
                    json_comma(out, &mut ef);
                    out.push_str("\"color\":");
                    c.write_json(out);
                }
                out.push('}');
            }
        };
        write_edge(out, &mut bf, "top", &b.top);
        write_edge(out, &mut bf, "right", &b.right);
        write_edge(out, &mut bf, "bottom", &b.bottom);
        write_edge(out, &mut bf, "left", &b.left);
        out.push('}');
    }
    out.push_str("],\"CellXf\":[");
    for (i, x) in styles.cell_xfs.iter().enumerate() {
        if i > 0 { out.push(','); }
        out.push('{');
        let mut xf = true;
        json_kv_u32(out, &mut xf, "numFmtId", x.num_fmt_id);
        json_kv_u32(out, &mut xf, "fontId", x.font_id);
        json_kv_u32(out, &mut xf, "fillId", x.fill_id);
        json_kv_u32(out, &mut xf, "borderId", x.border_id);
        if let Some(ref a) = x.alignment {
            json_comma(out, &mut xf);
            out.push_str("\"alignment\":{");
            let mut af = true;
            if let Some(ref h) = a.horizontal { json_kv_str(out, &mut af, "horizontal", h); }
            if let Some(ref v) = a.vertical { json_kv_str(out, &mut af, "vertical", v); }
            if a.wrap_text { json_kv_bool(out, &mut af, "wrapText", true); }
            out.push('}');
        }
        out.push('}');
    }
    out.push_str("]}");
}
