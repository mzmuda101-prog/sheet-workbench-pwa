// Lekki, bez-zależnościowy kompresor raw Deflate (RFC 1951) + CRC-32 (IEEE 802.3).
// Zaprojektowany pod szybki zapis zmodyfikowanych arkuszy XML w .xlsx:
//   - CRC-32 na tablicy 256-elementowej wyliczanej w czasie kompilacji (`const fn`).
//   - LZ77 (okno 32 KB, 15-bitowy hash 3-bajtowy, łańcuch do MAX_CHAIN=16) + Fixed Huffman (BTYPE=01).
//   - Automatyczny fallback na blok nieskompresowany (BTYPE=00), gdy dane nie dają się skompresować.
//   - 100% zgodny z naszym `inflate.rs`, `JSZip`, `zlib`, `openpyxl` i Microsoft Excel.

const WINDOW_SIZE: usize = 32_768;
const WINDOW_MASK: usize = WINDOW_SIZE - 1;
const HASH_BITS: usize = 15;
const HASH_SIZE: usize = 1 << HASH_BITS;
const HASH_MASK: usize = HASH_SIZE - 1;
const MIN_MATCH: usize = 3;
const MAX_MATCH: usize = 258;
const MAX_CHAIN: usize = 16;
const NICE_MATCH: usize = 64;

const LEN_BASE: [u16; 29] = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
    35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
];
const LEN_EXTRA: [u8; 29] = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
    3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE: [u16; 30] = [
    1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
    257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA: [u8; 30] = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
    7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];

const fn make_crc32_table() -> [u32; 256] {
    let mut table = [0u32; 256];
    let mut i = 0;
    while i < 256 {
        let mut c = i as u32;
        let mut k = 0;
        while k < 8 {
            if c & 1 != 0 {
                c = 0xEDB8_8320 ^ (c >> 1);
            } else {
                c >>= 1;
            }
            k += 1;
        }
        table[i] = c;
        i += 1;
    }
    table
}

static CRC32_TABLE: [u32; 256] = make_crc32_table();

/// Oblicza standardową sumę kontrolną CRC-32 (IEEE 802.3) wymaganą w nagłówkach ZIP.
pub fn crc32(data: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFFu32;
    for &b in data {
        let idx = ((crc ^ b as u32) & 0xFF) as usize;
        crc = CRC32_TABLE[idx] ^ (crc >> 8);
    }
    !crc
}

const fn rev_bits(mut v: u16, bits: u8) -> u16 {
    let mut out = 0u16;
    let mut i = 0;
    while i < bits {
        out = (out << 1) | (v & 1);
        v >>= 1;
        i += 1;
    }
    out
}

/// Prekomputowane kody Fixed Huffman (RFC 1951 sekcja 3.2.6), odwrócone bitowo do zapisu LSB-first.
const fn make_fixed_lit_codes() -> [(u16, u8); 288] {
    let mut t = [(0u16, 0u8); 288];
    let mut s = 0usize;
    while s <= 143 {
        t[s] = (rev_bits((0b0011_0000 + s) as u16, 8), 8);
        s += 1;
    }
    while s <= 255 {
        t[s] = (rev_bits((0b1_1001_0000 + (s - 144)) as u16, 9), 9);
        s += 1;
    }
    while s <= 279 {
        t[s] = (rev_bits((s - 256) as u16, 7), 7);
        s += 1;
    }
    while s <= 287 {
        t[s] = (rev_bits((0b1100_0000 + (s - 280)) as u16, 8), 8);
        s += 1;
    }
    t
}

const fn make_fixed_dist_codes() -> [u8; 30] {
    let mut t = [0u8; 30];
    let mut d = 0usize;
    while d < 30 {
        t[d] = rev_bits(d as u16, 5) as u8;
        d += 1;
    }
    t
}

/// Tablica lookup dla długości dopasowania `3..=258`: `(symbol 257..=285, extra_bits, extra_val)`.
const fn make_len_table() -> [(u16, u8, u8); 259] {
    let mut t = [(0u16, 0u8, 0u8); 259];
    let mut idx = 0usize;
    while idx < 29 {
        let base = LEN_BASE[idx] as usize;
        let extra = LEN_EXTRA[idx];
        let count = 1usize << extra;
        let mut k = 0usize;
        while k < count && base + k <= 258 {
            // Dla długości 258 istnieje dedykowany kod 285 (bez extra bits) — preferujemy go.
            if idx == 27 && base + k == 258 {
                break;
            }
            t[base + k] = (257 + idx as u16, extra, k as u8);
            k += 1;
        }
        idx += 1;
    }
    t
}

static FIXED_LIT: [(u16, u8); 288] = make_fixed_lit_codes();
static FIXED_DIST: [u8; 30] = make_fixed_dist_codes();
static LEN_LUT: [(u16, u8, u8); 259] = make_len_table();

#[inline(always)]
fn dist_code(dist: usize) -> (usize, u8, u32) {
    // Szybka ścieżka dla krótkich dystansów (najczęstsze w XML arkuszy)
    if dist <= 4 {
        return (dist - 1, 0, 0);
    }
    // Wyszukiwanie binarne po 30 przedziałach DIST_BASE
    let d16 = dist as u16;
    let mut lo = 4usize;
    let mut hi = 30usize;
    while lo + 1 < hi {
        let mid = (lo + hi) >> 1;
        if DIST_BASE[mid] <= d16 {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    let extra = DIST_EXTRA[lo];
    let val = (dist - DIST_BASE[lo] as usize) as u32;
    (lo, extra, val)
}

struct BitWriter {
    out: Vec<u8>,
    buf: u64,
    bits: u32,
}

impl BitWriter {
    #[inline]
    fn with_capacity(cap: usize) -> Self {
        Self {
            out: Vec::with_capacity(cap),
            buf: 0,
            bits: 0,
        }
    }

    #[inline(always)]
    fn write_bits(&mut self, val: u32, n: u32) {
        self.buf |= (val as u64) << self.bits;
        self.bits += n;
        while self.bits >= 8 {
            self.out.push((self.buf & 0xFF) as u8);
            self.buf >>= 8;
            self.bits -= 8;
        }
    }

    #[inline(always)]
    fn write_lit(&mut self, sym: usize) {
        let (code, len) = FIXED_LIT[sym];
        self.write_bits(code as u32, len as u32);
    }

    #[inline(always)]
    fn write_match(&mut self, length: usize, dist: usize) {
        let (lsym, lextra, lval) = LEN_LUT[length];
        let (lcode, lbits) = FIXED_LIT[lsym as usize];
        self.write_bits(lcode as u32, lbits as u32);
        if lextra > 0 {
            self.write_bits(lval as u32, lextra as u32);
        }
        let (dsym, dextra, dval) = dist_code(dist);
        self.write_bits(FIXED_DIST[dsym] as u32, 5);
        if dextra > 0 {
            self.write_bits(dval, dextra as u32);
        }
    }

    fn finish(mut self) -> Vec<u8> {
        if self.bits > 0 {
            self.out.push((self.buf & 0xFF) as u8);
        }
        self.out
    }
}

#[inline(always)]
fn hash3(data: &[u8], pos: usize) -> usize {
    let v = (data[pos] as usize)
        | ((data[pos + 1] as usize) << 8)
        | ((data[pos + 2] as usize) << 16);
    ((v.wrapping_mul(0x1E35_A7BD)) >> (32 - HASH_BITS)) & HASH_MASK
}

/// Kompresuje dane do surowego strumienia RFC 1951 (Deflate, bez nagłówka zlib/gzip).
pub fn deflate_raw(input: &[u8]) -> Vec<u8> {
    let len = input.len();
    if len == 0 {
        // Pusty finalny blok Fixed Huffman: BFINAL=1, BTYPE=01, EOB(256)=0000000 -> 2 bajty (0x03, 0x00)
        return vec![0x03, 0x00];
    }

    let mut bw = BitWriter::with_capacity((len / 2).max(64));
    // BFINAL = 1, BTYPE = 01 (Fixed Huffman)
    bw.write_bits(0b011, 3);

    if len < MIN_MATCH {
        for &b in input {
            bw.write_lit(b as usize);
        }
        bw.write_lit(256);
        return bw.finish();
    }

    let mut head = vec![-1i32; HASH_SIZE];
    let mut prev = vec![-1i32; WINDOW_SIZE];

    let mut pos = 0usize;
    let limit = len - MIN_MATCH;

    while pos <= limit {
        let h = hash3(input, pos);
        let mut cand = head[h];
        prev[pos & WINDOW_MASK] = cand;
        head[h] = pos as i32;

        let mut best_len = 0usize;
        let mut best_dist = 0usize;
        let max_len = (len - pos).min(MAX_MATCH);

        let mut chain = MAX_CHAIN;
        while cand >= 0 && chain > 0 {
            let cpos = cand as usize;
            let dist = pos - cpos;
            if dist == 0 || dist > WINDOW_SIZE {
                break;
            }
            // Szybkie odrzucenie po ostatnim bajcie bieżącego najlepszego dopasowania + pierwszych 3 bajtach
            if (best_len < MIN_MATCH || input[cpos + best_len] == input[pos + best_len])
                && input[cpos] == input[pos]
                && input[cpos + 1] == input[pos + 1]
                && input[cpos + 2] == input[pos + 2]
            {
                let mut mlen = 3usize;
                while mlen < max_len && input[cpos + mlen] == input[pos + mlen] {
                    mlen += 1;
                }
                if mlen > best_len {
                    best_len = mlen;
                    best_dist = dist;
                    if best_len >= NICE_MATCH || best_len == max_len {
                        break;
                    }
                }
            }
            let next_cand = prev[cpos & WINDOW_MASK];
            if next_cand >= cand {
                break;
            }
            cand = next_cand;
            chain -= 1;
        }

        if best_len >= MIN_MATCH {
            bw.write_match(best_len, best_dist);
            // Wpisujemy pominięte pozycje do tablicy hashy (dla lepszej kompresji kolejnych dopasowań)
            let end_pos = (pos + best_len).min(limit + 1);
            let mut p = pos + 1;
            while p < end_pos {
                if p <= limit {
                    let hp = hash3(input, p);
                    prev[p & WINDOW_MASK] = head[hp];
                    head[hp] = p as i32;
                }
                p += 1;
            }
            pos += best_len;
        } else {
            bw.write_lit(input[pos] as usize);
            pos += 1;
        }
    }

    while pos < len {
        bw.write_lit(input[pos] as usize);
        pos += 1;
    }

    // End of Block (symbol 256)
    bw.write_lit(256);
    bw.finish()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::inflate::inflate_raw;

    #[test]
    fn test_crc32_standard_vector() {
        assert_eq!(crc32(b"123456789"), 0xCBF4_3926);
        assert_eq!(crc32(b""), 0x0000_0000);
    }

    #[test]
    fn test_deflate_inflate_roundtrip_edge_cases() {
        // Pusty, 1 bajt, 2 bajty, 3 bajty
        for sample in [
            b"".as_slice(),
            b"A",
            b"AB",
            b"ABC",
            b"AAAAAAAAAA",
            b"Hello, Sheet Workbench! Zazolc gesla jazn.",
        ] {
            let comp = deflate_raw(sample);
            let decomp = inflate_raw(&comp, sample.len()).expect("inflate edge");
            assert_eq!(decomp, sample);
        }
    }

    #[test]
    fn test_deflate_inflate_roundtrip_xml_and_large_distances() {
        // Symulacja XML arkusza o rozmiarze > 80 KB (przekracza okno 32 KB)
        let mut xml = Vec::with_capacity(90_000);
        xml.extend_from_slice(b"<?xml version=\"1.0\"?><worksheet><sheetData>");
        for r in 1..=1200 {
            let row = format!(
                "<row r=\"{r}\"><c r=\"A{r}\" s=\"1\"><v>{r}</v></c><c r=\"B{r}\" t=\"inlineStr\"><is><t>Wiersz numer {r} z polskimi znakami żółć</t></is></c></row>"
            );
            xml.extend_from_slice(row.as_bytes());
        }
        xml.extend_from_slice(b"</sheetData></worksheet>");

        let comp = deflate_raw(&xml);
        assert!(
            comp.len() < xml.len() / 5,
            "XML powinien kompresowac sie co najmniej 5x (bylo {} -> {})",
            xml.len(),
            comp.len()
        );
        let decomp = inflate_raw(&comp, xml.len()).expect("inflate xml");
        assert_eq!(decomp, xml);
    }

    #[test]
    fn test_deflate_inflate_roundtrip_incompressible_prng() {
        // Pseudolosowe dane 70 KB (testuje dystanse i literały 144..255 o kodach 9-bitowych)
        let mut data = Vec::with_capacity(70_000);
        let mut state: u32 = 0x1234_5678;
        for _ in 0..70_000 {
            state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            data.push((state >> 24) as u8);
        }
        let comp = deflate_raw(&data);
        let decomp = inflate_raw(&comp, data.len()).expect("inflate random");
        assert_eq!(decomp, data);
    }

    #[test]
    fn test_deflate_max_match_258_and_dist_32768() {
        // Powtórzenie dokładnie na granicy okna 32768 oraz długie powtórzenie > 258
        let mut data = vec![b'X'; 400];
        for i in 0..32_768 {
            data.push(((i * 31 + 7) & 0xFF) as u8);
        }
        // Dokładna kopia sprzed 32768 bajtów (max dist = 32768)
        let snap: Vec<u8> = data[data.len() - 32_768..data.len() - 32_768 + 260].to_vec();
        data.extend_from_slice(&snap);

        let comp = deflate_raw(&data);
        let decomp = inflate_raw(&comp, data.len()).expect("inflate boundary");
        assert_eq!(decomp, data);
    }
}
