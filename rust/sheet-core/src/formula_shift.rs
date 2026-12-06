// Przesuwanie referencji komórkowych dla współdzielonych formuł Excela (`<f t="shared">`).
//
// Excel zapisuje powtarzalne formuły (np. w kolumnie 8000 wierszy) tylko RAZ jako formułę
// wzorcową (`si="0" ref="E2:E8000"`), a w pozostałych komórkach wpisuje puste `<f t="shared" si="0"/>`.
// Ten moduł przesuwa względne odwołania (`A2` → `A3`), zostawiając w spokoju:
// - bezwzględne odwołania (`$A$2`, `$A2`, `A$2`),
// - literały tekstowe (`"A2"`),
// - nazwy arkuszy w apostrofach (`'2025-2026'!A2`),
// - nazwy funkcji (`LOG10(...)`, `ATAN2(...)`).

/// Zamienia adres kolumny (`"A"`, `"Z"`, `"AA"`) na indeks 0-bazowy.
#[inline]
pub fn col_to_idx(col: &[u8]) -> Option<u32> {
    if col.is_empty() || col.len() > 3 {
        return None;
    }
    let mut acc: u32 = 0;
    for &b in col {
        if !b.is_ascii_alphabetic() {
            return None;
        }
        let d = (b.to_ascii_uppercase() - b'A') as u32 + 1;
        acc = acc * 26 + d;
    }
    if acc == 0 || acc > 16384 {
        None
    } else {
        Some(acc - 1)
    }
}

/// Zamienia indeks kolumny 0-bazowy na tekst (`0 -> "A"`, `26 -> "AA"`).
#[inline]
pub fn idx_to_col(mut idx: u32, out: &mut String) {
    let mut buf = [0_u8; 4];
    let mut n = 0;
    idx += 1;
    while idx > 0 {
        let rem = (idx - 1) % 26;
        buf[n] = b'A' + (rem as u8);
        n += 1;
        idx = (idx - 1) / 26;
    }
    for i in (0..n).rev() {
        out.push(buf[i] as char);
    }
}

/// Parsuje adres komórki typu `"AB12"` → `(row0, col0)`.
#[inline]
pub fn parse_cell_ref(s: &[u8]) -> Option<(u32, u32)> {
    let mut i = 0;
    while i < s.len() && s[i].is_ascii_alphabetic() {
        i += 1;
    }
    if i == 0 || i == s.len() {
        return None;
    }
    let col = col_to_idx(&s[..i])?;
    let mut row: u32 = 0;
    for &b in &s[i..] {
        if !b.is_ascii_digit() {
            return None;
        }
        row = row.checked_mul(10)?.checked_add((b - b'0') as u32)?;
    }
    if row == 0 {
        None
    } else {
        Some((row - 1, col))
    }
}

/// Parsuje zakres `"A1:C10"` lub pojedynczą komórkę `"A1"` → `(r1, c1, r2, c2)`.
pub fn parse_range(s: &str) -> Option<(u32, u32, u32, u32)> {
    let bytes = s.as_bytes();
    if let Some(colon) = bytes.iter().position(|&b| b == b':') {
        let (r1, c1) = parse_cell_ref(&bytes[..colon])?;
        let (r2, c2) = parse_cell_ref(&bytes[colon + 1..])?;
        Some((r1, c1, r2, c2))
    } else {
        let (r, c) = parse_cell_ref(bytes)?;
        Some((r, c, r, c))
    }
}

#[inline]
fn is_ident_prev(b: u8) -> bool {
    b.is_ascii_alphanumeric() || b == b'_' || b == b'.'
}

/// Przesuwa względne referencje komórkowe w formule o `(dr, dc)`.
pub fn shift_formula(formula: &str, dr: i32, dc: i32) -> String {
    if dr == 0 && dc == 0 {
        return formula.to_string();
    }
    let b = formula.as_bytes();
    let len = b.len();
    let mut out = String::with_capacity(len + 8);
    let mut i = 0;

    while i < len {
        let ch = b[i];
        // Pomiń literał tekstowy `"..."` (podwójny `""` to ucieczka cudzysłowu) — kopiujemy surowy wycinek UTF-8!
        if ch == b'"' {
            let start = i;
            i += 1;
            while i < len {
                if b[i] == b'"' {
                    i += 1;
                    if i < len && b[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }
        // Pomiń nazwę arkusza w apostrofach `'Arkusz 1'` — również jako pełny wycinek UTF-8!
        if ch == b'\'' {
            let start = i;
            i += 1;
            while i < len {
                if b[i] == b'\'' {
                    i += 1;
                    if i < len && b[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }

        // Kandydat na odwołanie komórkowe: `[$]?[A-Za-z]{1,3}[$]?[0-9]+`
        // Nie może być poprzedzony literą/cyfrą/`_`/`.` (np. w nazwie zdefiniowanej lub funkcji).
        let can_start = i == 0 || !is_ident_prev(b[i - 1]);
        if can_start && (ch == b'$' || ch.is_ascii_alphabetic()) {
            let start = i;
            let mut p = i;
            let abs_col = if p < len && b[p] == b'$' {
                p += 1;
                true
            } else {
                false
            };
            let col_start = p;
            while p < len && b[p].is_ascii_alphabetic() && p - col_start < 4 {
                p += 1;
            }
            let col_end = p;
            let abs_row = if p < len && b[p] == b'$' {
                p += 1;
                true
            } else {
                false
            };
            let row_start = p;
            while p < len && b[p].is_ascii_digit() {
                p += 1;
            }
            let row_end = p;

            // Sprawdź, że po liczbie nie ma `(`, `!`, `_`, `.` ani liter (wyklucza `LOG10(`, `Sheet1!`, `R1C1`).
            let valid_after = row_end == len
                || !(b[row_end].is_ascii_alphanumeric()
                    || b[row_end] == b'('
                    || b[row_end] == b'!'
                    || b[row_end] == b'_'
                    || b[row_end] == b'.');

            if col_end > col_start && col_end - col_start <= 3 && row_end > row_start && valid_after {
                if let Some(col_idx) = col_to_idx(&b[col_start..col_end]) {
                    if let Ok(row_1) = std::str::from_utf8(&b[row_start..row_end])
                        .unwrap_or("")
                        .parse::<i32>()
                    {
                        if row_1 >= 1 && row_1 <= 1_048_576 {
                            let new_col = if abs_col { col_idx as i32 } else { (col_idx as i32) + dc };
                            let new_row = if abs_row { row_1 } else { row_1 + dr };
                            if new_col < 0 || new_col >= 16384 || new_row < 1 || new_row > 1_048_576 {
                                out.push_str("#REF!");
                            } else {
                                if abs_col { out.push('$'); }
                                idx_to_col(new_col as u32, &mut out);
                                if abs_row { out.push('$'); }
                                out.push_str(&new_row.to_string());
                            }
                            i = row_end;
                            continue;
                        }
                    }
                }
            }
            // Nie było poprawną referencją — kopiuj 1 bajt (UTF-8 bezpieczne dla ASCII)
            let _ = start;
        }

        // Kopiuj pełny znak UTF-8, żeby nie przeciąć polskich znaków
        let rest = &formula[i..];
        if let Some(c) = rest.chars().next() {
            out.push(c);
            i += c.len_utf8();
        } else {
            break;
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_shift_basic() {
        assert_eq!(shift_formula("A2+$B$2+C$2+$D2", 3, 1), "B5+$B$2+D$2+$D5");
        assert_eq!(shift_formula("SUMIFS('2025-2026'!$G$2:$G$100,A2,\"A2\")", 2, 0), "SUMIFS('2025-2026'!$G$2:$G$100,A4,\"A2\")");
        assert_eq!(shift_formula("LOG10(A2)+Sheet1!B3", 1, 0), "LOG10(A3)+Sheet1!B4");
    }
}
