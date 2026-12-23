// Bezalokacyjny, strumieniowy scanner XML w czystym Rust (zero zależności).
// Zaprojektowany specjalnie pod duże pliki OOXML (.xlsx):
//   - Operuje na pożyczonych wycinkach `&'a [u8]` prosto z bufora XML (0 kopiowania podczas skanowania!).
//   - Obsługuje `<tag ...>`, `<tag .../>`, `</tag>`, tekst, `<![CDATA[...]]>`, `<!-- ... -->`, `<?...?>`, `<!...>`.
//   - Zwraca lokalną nazwę znacznika/atrybutu (bez prefiksu przestrzeni nazw, np. `r:id` -> `id`, `x:sheet` -> `sheet`).

use std::borrow::Cow;

#[inline(always)]
pub fn local_name(raw: &[u8]) -> &[u8] {
    match raw.iter().rposition(|&b| b == b':') {
        Some(pos) => &raw[pos + 1..],
        None => raw,
    }
}

/// Zdarzenie XML ze wskaźnikami prosto do oryginalnego wycinka `&'a [u8]`.
pub enum XmlEvent<'a> {
    Start { name: &'a [u8], attrs: &'a [u8] },
    Empty { name: &'a [u8], attrs: &'a [u8] },
    End { name: &'a [u8] },
    Text(&'a [u8]),
    CData(&'a [u8]),
}

pub struct XmlScanner<'a> {
    data: &'a [u8],
    pub pos: usize,
}

impl<'a> XmlScanner<'a> {
    #[inline]
    pub fn new(data: &'a [u8]) -> Self {
        // Pomiń opcjonalny BOM UTF-8 (EF BB BF)
        let pos = if data.len() >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
            3
        } else {
            0
        };
        Self { data, pos }
    }

    #[inline]
    pub fn next_event(&mut self) -> Option<XmlEvent<'a>> {
        let d = self.data;
        let len = d.len();
        loop {
            if self.pos >= len {
                return None;
            }
            if d[self.pos] != b'<' {
                let start = self.pos;
                while self.pos < len && d[self.pos] != b'<' {
                    self.pos += 1;
                }
                return Some(XmlEvent::Text(&d[start..self.pos]));
            }

            // Jesteśmy na `<`
            if self.pos + 1 >= len {
                self.pos = len;
                return None;
            }
            let next = d[self.pos + 1];

            // Instrukcja przetwarzania `<?...?>`
            if next == b'?' {
                self.pos += 2;
                while self.pos + 1 < len && !(d[self.pos] == b'?' && d[self.pos + 1] == b'>') {
                    self.pos += 1;
                }
                self.pos = (self.pos + 2).min(len);
                continue;
            }

            // Komentarz `<!--...-->`, CDATA `<![CDATA[...]]>`, DOCTYPE `<!...>`
            if next == b'!' {
                if self.pos + 9 <= len && &d[self.pos..self.pos + 9] == b"<![CDATA[" {
                    let start = self.pos + 9;
                    let mut p = start;
                    while p + 2 < len && !(d[p] == b']' && d[p + 1] == b']' && d[p + 2] == b'>') {
                        p += 1;
                    }
                    self.pos = (p + 3).min(len);
                    return Some(XmlEvent::CData(&d[start..p]));
                }
                if self.pos + 4 <= len && &d[self.pos..self.pos + 4] == b"<!--" {
                    self.pos += 4;
                    while self.pos + 2 < len && !(d[self.pos] == b'-' && d[self.pos + 1] == b'-' && d[self.pos + 2] == b'>') {
                        self.pos += 1;
                    }
                    self.pos = (self.pos + 3).min(len);
                    continue;
                }
                // Inne `<!...>` (np. DOCTYPE)
                self.pos += 2;
                while self.pos < len && d[self.pos] != b'>' {
                    self.pos += 1;
                }
                self.pos = (self.pos + 1).min(len);
                continue;
            }

            // Tag zamykający `</name>`
            if next == b'/' {
                let start = self.pos + 2;
                let mut p = start;
                while p < len && d[p] != b'>' {
                    p += 1;
                }
                let mut end = p;
                while end > start && d[end - 1].is_ascii_whitespace() {
                    end -= 1;
                }
                self.pos = (p + 1).min(len);
                return Some(XmlEvent::End { name: &d[start..end] });
            }

            // Tag otwierający `<name attrs>` lub samozamykający `<name attrs/>`
            let name_start = self.pos + 1;
            let mut p = name_start;
            while p < len && !d[p].is_ascii_whitespace() && d[p] != b'>' && d[p] != b'/' {
                p += 1;
            }
            let name = &d[name_start..p];
            let attrs_start = p;

            // Szukamy zamykającego `>`, pomijając znaki wewnątrz cudzysłowów `"` lub `'`
            let mut quote: u8 = 0;
            while p < len {
                let b = d[p];
                if quote != 0 {
                    if b == quote { quote = 0; }
                } else if b == b'"' || b == b'\'' {
                    quote = b;
                } else if b == b'>' {
                    break;
                }
                p += 1;
            }
            let tag_end = p;
            self.pos = (tag_end + 1).min(len);

            if tag_end > attrs_start && d[tag_end - 1] == b'/' {
                return Some(XmlEvent::Empty { name, attrs: &d[attrs_start..tag_end - 1] });
            } else {
                return Some(XmlEvent::Start { name, attrs: &d[attrs_start..tag_end] });
            }
        }
    }
}

/// Iterator po atrybutach zachowujący pełną surową nazwę klucza (z prefiksem przestrzeni nazw,
/// np. `x14ac:knownFonts` albo `x14ac:dyDescent`), zwracający `(raw_key, local_key, raw_value)`.
pub struct RawAttrIter<'a> {
    data: &'a [u8],
    pos: usize,
}

impl<'a> RawAttrIter<'a> {
    #[inline(always)]
    pub fn new(attrs: &'a [u8]) -> Self {
        Self { data: attrs, pos: 0 }
    }
}

impl<'a> Iterator for RawAttrIter<'a> {
    type Item = (&'a [u8], &'a [u8], &'a [u8]);

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        let d = self.data;
        let len = d.len();
        while self.pos < len && (d[self.pos].is_ascii_whitespace() || d[self.pos] == b'/') {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        let k_start = self.pos;
        while self.pos < len && d[self.pos] != b'=' && !d[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
        let key = &d[k_start..self.pos];
        while self.pos < len && d[self.pos] != b'=' {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        self.pos += 1;
        while self.pos < len && d[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        let quote = d[self.pos];
        if quote == b'"' || quote == b'\'' {
            self.pos += 1;
            let v_start = self.pos;
            while self.pos < len && d[self.pos] != quote {
                self.pos += 1;
            }
            let val = &d[v_start..self.pos];
            if self.pos < len { self.pos += 1; }
            Some((key, local_name(key), val))
        } else {
            let v_start = self.pos;
            while self.pos < len && !d[self.pos].is_ascii_whitespace() {
                self.pos += 1;
            }
            Some((key, local_name(key), &d[v_start..self.pos]))
        }
    }
}

/// Iterator po atrybutach `(local_key, raw_value)` wewnątrz wycinka `attrs`.
pub struct AttrIter<'a> {
    data: &'a [u8],
    pos: usize,
}

impl<'a> AttrIter<'a> {
    #[inline(always)]
    pub fn new(attrs: &'a [u8]) -> Self {
        Self { data: attrs, pos: 0 }
    }
}

impl<'a> Iterator for AttrIter<'a> {
    type Item = (&'a [u8], &'a [u8]);

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        let d = self.data;
        let len = d.len();
        while self.pos < len && (d[self.pos].is_ascii_whitespace() || d[self.pos] == b'/') {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        let k_start = self.pos;
        while self.pos < len && d[self.pos] != b'=' && !d[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
        let key = &d[k_start..self.pos];
        while self.pos < len && d[self.pos] != b'=' {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        self.pos += 1; // pomiń `=`
        while self.pos < len && d[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
        if self.pos >= len {
            return None;
        }
        let quote = d[self.pos];
        if quote == b'"' || quote == b'\'' {
            self.pos += 1;
            let v_start = self.pos;
            while self.pos < len && d[self.pos] != quote {
                self.pos += 1;
            }
            let val = &d[v_start..self.pos];
            if self.pos < len { self.pos += 1; }
            Some((local_name(key), val))
        } else {
            let v_start = self.pos;
            while self.pos < len && !d[self.pos].is_ascii_whitespace() {
                self.pos += 1;
            }
            Some((local_name(key), &d[v_start..self.pos]))
        }
    }
}

/// Zwraca zdekodowaną wartość pierwszego atrybutu o podanej lokalnej nazwie.
#[inline]
pub fn attr_str(attrs: &[u8], key: &[u8]) -> Option<String> {
    for (k, v) in AttrIter::new(attrs) {
        if k == key {
            return Some(unescape_xml(v).into_owned());
        }
    }
    None
}

/// Zwraca surowy wycinek atrybutu (bez dekodowania encji — zero alokacji!).
#[inline]
pub fn attr_raw<'a>(attrs: &'a [u8], key: &[u8]) -> Option<&'a [u8]> {
    for (k, v) in AttrIter::new(attrs) {
        if k == key {
            return Some(v);
        }
    }
    None
}

/// Dekoduje encje XML (`&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;`, `&#NNN;`, `&#xHHH;`) +
/// zwraca `Cow::Borrowed` bez alokacji, gdy tekst nie zawiera `&`!
pub fn unescape_xml(raw: &[u8]) -> Cow<'_, str> {
    let s = match std::str::from_utf8(raw) {
        Ok(valid) => Cow::Borrowed(valid),
        Err(_) => String::from_utf8_lossy(raw),
    };
    if !s.as_bytes().contains(&b'&') {
        return s;
    }
    let bytes = s.as_bytes();
    let len = bytes.len();
    let mut out = String::with_capacity(len);
    let mut i = 0;
    while i < len {
        if bytes[i] == b'&' {
            if let Some(rel_semi) = bytes[i + 1..].iter().take(12).position(|&b| b == b';') {
                let ent = &s[i + 1..i + 1 + rel_semi];
                let decoded: Option<char> = match ent {
                    "amp" => Some('&'),
                    "lt" => Some('<'),
                    "gt" => Some('>'),
                    "quot" => Some('"'),
                    "apos" => Some('\''),
                    _ if ent.starts_with("#x") || ent.starts_with("#X") => {
                        u32::from_str_radix(&ent[2..], 16).ok().and_then(char::from_u32)
                    }
                    _ if ent.starts_with('#') => {
                        ent[1..].parse::<u32>().ok().and_then(char::from_u32)
                    }
                    _ => None,
                };
                if let Some(ch) = decoded {
                    out.push(ch);
                    i += rel_semi + 2;
                    continue;
                }
            }
        }
        if let Some(ch) = s[i..].chars().next() {
            out.push(ch);
            i += ch.len_utf8();
        } else {
            break;
        }
    }
    Cow::Owned(out)
}
