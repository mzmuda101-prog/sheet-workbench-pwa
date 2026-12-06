// Bajtowy patcher szerokości kolumn (`<cols>`) i wysokości wierszy (`<row ht="...">`)
// w arkuszach OOXML — odpowiednik `app/xlsx-layout.js` w czystym Rust (zero regexów).

use std::collections::BTreeMap;

use crate::xml_scan::{local_name, RawAttrIter};

fn format_num(n: f64) -> String {
    if n == 0.0 {
        "0".to_string()
    } else {
        n.to_string()
    }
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

#[derive(Clone)]
struct ColSpan {
    min: u32,
    max: u32,
    attrs: Vec<(String, String)>,
}

impl ColSpan {
    fn set_attr(&mut self, key: &str, val: String) {
        if let Some(slot) = self.attrs.iter_mut().find(|(k, _)| k == key) {
            slot.1 = val;
        } else {
            self.attrs.push((key.to_string(), val));
        }
    }

    fn serialize(&self, prefix: &[u8], out: &mut Vec<u8>) {
        out.push(b'<');
        out.extend_from_slice(prefix);
        out.extend_from_slice(b"col");
        for (k, v) in &self.attrs {
            out.push(b' ');
            out.extend_from_slice(k.as_bytes());
            out.extend_from_slice(b"=\"");
            out.extend_from_slice(v.as_bytes());
            out.push(b'"');
        }
        out.extend_from_slice(b"/>");
    }
}

fn parse_col_spans(body: &[u8]) -> Vec<ColSpan> {
    let mut spans = Vec::new();
    let mut pos = 0usize;
    let len = body.len();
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
            pos = find_tag_end(body, lt + 2).map(|p| p + 1).unwrap_or(len);
            continue;
        }
        let Some(gt) = find_tag_end(body, lt + 1) else {
            break;
        };
        let tag_end = gt + 1;
        if next == b'/' {
            pos = tag_end;
            continue;
        }
        let is_empty = gt > lt + 1 && body[gt - 1] == b'/';
        let content_end = if is_empty { gt - 1 } else { gt };
        let mut np = lt + 1;
        while np < content_end && !body[np].is_ascii_whitespace() {
            np += 1;
        }
        if local_name(&body[lt + 1..np]) == b"col" {
            let mut attrs = Vec::new();
            let mut min = 0u32;
            let mut max = 0u32;
            for (raw_k, _local_k, v) in RawAttrIter::new(&body[np..content_end]) {
                let ks = String::from_utf8_lossy(raw_k).into_owned();
                let vs = String::from_utf8_lossy(v).into_owned();
                if ks == "min" {
                    min = vs.parse().unwrap_or(0);
                } else if ks == "max" {
                    max = vs.parse().unwrap_or(0);
                }
                attrs.push((ks, vs));
            }
            if min > 0 && max >= min {
                spans.push(ColSpan { min, max, attrs });
            }
        }
        pos = tag_end;
    }
    spans
}

/// Nanosi zmienione szerokości kolumn (`cols`: 0-based indeks kolumny -> szerokość w znakach)
/// na `<cols>` arkusza (dzieli istniejące zakresy `<col min max>` z zachowaniem atrybutów).
pub fn patch_cols_xml(xml: &[u8], cols: &BTreeMap<u32, f64>) -> Vec<u8> {
    if cols.is_empty() {
        return xml.to_vec();
    }

    // Szukamy istniejącego `<cols>...</cols>` / `<cols/>` oraz początku `<sheetData`
    let mut pos = 0usize;
    let len = xml.len();
    let mut cols_span: Option<(usize, usize, &[u8], &[u8])> = None; // (start, end, prefix, body)
    let mut sheet_data_pos: Option<(usize, &[u8])> = None;

    while pos < len {
        let Some(rlt) = xml[pos..].iter().position(|&b| b == b'<') else {
            break;
        };
        let lt = pos + rlt;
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
        let lname = local_name(raw_name);
        let prefix = match raw_name.iter().rposition(|&b| b == b':') {
            Some(c) => &raw_name[..=c],
            None => b"",
        };

        if lname == b"cols" && cols_span.is_none() {
            if is_empty {
                cols_span = Some((lt, tag_end, prefix, b""));
            } else {
                let mut close_tag = Vec::with_capacity(prefix.len() + 8);
                close_tag.extend_from_slice(b"</");
                close_tag.extend_from_slice(raw_name);
                close_tag.push(b'>');
                if let Some(close_start) = find_seq(xml, tag_end, &close_tag) {
                    let close_end = close_start + close_tag.len();
                    cols_span = Some((lt, close_end, prefix, &xml[tag_end..close_start]));
                    pos = close_end;
                    continue;
                }
            }
        } else if lname == b"sheetData" {
            sheet_data_pos = Some((lt, prefix));
            break;
        }
        pos = tag_end;
    }

    let (replace_start, replace_end, pfx, existing_body) = match cols_span {
        Some((s, e, p, b)) => (s, e, p, b),
        None => match sheet_data_pos {
            Some((sd, p)) => (sd, sd, p, b"".as_slice()),
            None => return xml.to_vec(),
        },
    };

    let mut spans = parse_col_spans(existing_body);

    for (&c0, &w) in cols {
        if !w.is_finite() {
            continue;
        }
        let n = c0 + 1;
        let w_str = format_num(w);
        if let Some(idx) = spans.iter().position(|s| n >= s.min && n <= s.max) {
            let orig = spans.remove(idx);
            let mut pieces = Vec::with_capacity(3);
            if orig.min < n {
                let mut left = orig.clone();
                left.max = n - 1;
                left.set_attr("min", left.min.to_string());
                left.set_attr("max", left.max.to_string());
                pieces.push(left);
            }
            let mut mid = orig.clone();
            mid.min = n;
            mid.max = n;
            mid.set_attr("min", n.to_string());
            mid.set_attr("max", n.to_string());
            mid.set_attr("width", w_str);
            mid.set_attr("customWidth", "1".to_string());
            pieces.push(mid);
            if n < orig.max {
                let mut right = orig;
                right.min = n + 1;
                right.set_attr("min", right.min.to_string());
                right.set_attr("max", right.max.to_string());
                pieces.push(right);
            }
            for (offset, p) in pieces.into_iter().enumerate() {
                spans.insert(idx + offset, p);
            }
        } else {
            spans.push(ColSpan {
                min: n,
                max: n,
                attrs: vec![
                    ("min".into(), n.to_string()),
                    ("max".into(), n.to_string()),
                    ("width".into(), w_str),
                    ("customWidth".into(), "1".into()),
                ],
            });
        }
    }

    spans.sort_by_key(|s| s.min);

    let mut block = Vec::with_capacity(spans.len() * 64 + 32);
    block.push(b'<');
    block.extend_from_slice(pfx);
    block.extend_from_slice(b"cols>");
    for s in &spans {
        s.serialize(pfx, &mut block);
    }
    block.extend_from_slice(b"</");
    block.extend_from_slice(pfx);
    block.extend_from_slice(b"cols>");

    let mut out = Vec::with_capacity(xml.len() + block.len());
    out.extend_from_slice(&xml[..replace_start]);
    out.extend_from_slice(&block);
    out.extend_from_slice(&xml[replace_end..]);
    out
}

/// Podmienia lub dopisuje `ht="{ht}" customHeight="1"` w tagu otwierającym `<row ...>`
/// (zachowuje wszystkie pozostałe atrybuty, kolejność oraz zamknięcie `>` lub `/>`).
pub fn write_row_open_with_ht(out: &mut Vec<u8>, orig_open_tag: &[u8], ht: f64, force_open: bool) {
    let len = orig_open_tag.len();
    if len < 5 {
        out.extend_from_slice(orig_open_tag);
        return;
    }
    let was_empty = orig_open_tag[len - 2] == b'/';
    let content_end = if was_empty { len - 2 } else { len - 1 };
    let mut np = 1usize;
    while np < content_end && !orig_open_tag[np].is_ascii_whitespace() {
        np += 1;
    }
    let tag_name = &orig_open_tag[1..np];
    let attrs = &orig_open_tag[np..content_end];
    let ht_str = format_num(ht);

    out.push(b'<');
    out.extend_from_slice(tag_name);
    let mut wrote_ht = false;
    let mut wrote_ch = false;
    for (raw_k, local_k, v) in RawAttrIter::new(attrs) {
        if local_k == b"ht" && raw_k == b"ht" {
            out.extend_from_slice(b" ht=\"");
            out.extend_from_slice(ht_str.as_bytes());
            out.push(b'"');
            wrote_ht = true;
        } else if local_k == b"customHeight" && raw_k == b"customHeight" {
            out.extend_from_slice(b" customHeight=\"1\"");
            wrote_ch = true;
        } else {
            out.push(b' ');
            out.extend_from_slice(raw_k);
            out.extend_from_slice(b"=\"");
            out.extend_from_slice(v);
            out.push(b'"');
        }
    }
    if !wrote_ht {
        out.extend_from_slice(b" ht=\"");
        out.extend_from_slice(ht_str.as_bytes());
        out.push(b'"');
    }
    if !wrote_ch {
        out.extend_from_slice(b" customHeight=\"1\"");
    }
    if was_empty && !force_open {
        out.extend_from_slice(b"/>");
    } else {
        out.push(b'>');
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_patch_cols_splits_range_and_preserves_style() {
        let xml = b"<worksheet><cols><col min=\"1\" max=\"5\" width=\"12\" style=\"3\"/></cols><sheetData/></worksheet>";
        let mut cols = BTreeMap::new();
        cols.insert(2, 25.5); // kolumna C (1-based: 3)
        let out = String::from_utf8(patch_cols_xml(xml, &cols)).unwrap();
        assert!(out.contains("<col min=\"1\" max=\"2\" width=\"12\" style=\"3\"/>"));
        assert!(out.contains("<col min=\"3\" max=\"3\" width=\"25.5\" style=\"3\" customWidth=\"1\"/>"));
        assert!(out.contains("<col min=\"4\" max=\"5\" width=\"12\" style=\"3\"/>"));
    }

    #[test]
    fn test_patch_cols_inserts_before_empty_sheetdata() {
        let xml = b"<worksheet><sheetData/></worksheet>";
        let mut cols = BTreeMap::new();
        cols.insert(0, 18.25);
        let out = String::from_utf8(patch_cols_xml(xml, &cols)).unwrap();
        assert_eq!(
            out,
            "<worksheet><cols><col min=\"1\" max=\"1\" width=\"18.25\" customWidth=\"1\"/></cols><sheetData/></worksheet>"
        );
    }
}
