// Pełny, szybki dekompresor RFC 1951 (raw Deflate / Inflate) w czystym Rust — zero zależności.
// Obsługuje wszystkie 3 typy bloków ZIP/Deflate:
//   - BTYPE=00: nieskompresowany (stored)
//   - BTYPE=01: stałe kody Huffmana (fixed)
//   - BTYPE=10: dynamiczne kody Huffmana (dynamic)
// Używa 9-bitowej tablicy lookup Huffmana (większość symboli dekoduje się w 1 odczycie tablicy!).

const MAX_BITS: usize = 15;
const FAST_BITS: usize = 9;
const FAST_MASK: u32 = (1 << FAST_BITS) - 1;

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
const CL_ORDER: [usize; 19] = [
    16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
];

struct BitReader<'a> {
    data: &'a [u8],
    pos: usize,
    buf: u64,
    bits: u32,
}

impl<'a> BitReader<'a> {
    #[inline(always)]
    fn new(data: &'a [u8]) -> Self {
        Self { data, pos: 0, buf: 0, bits: 0 }
    }

    #[inline(always)]
    fn refill(&mut self) {
        while self.bits <= 56 && self.pos < self.data.len() {
            self.buf |= (self.data[self.pos] as u64) << self.bits;
            self.pos += 1;
            self.bits += 8;
        }
    }

    #[inline(always)]
    fn ensure(&mut self, n: u32) -> Result<(), String> {
        if self.bits < n {
            self.refill();
            if self.bits < n {
                return Err("Nieoczekiwany koniec strumienia Deflate".into());
            }
        }
        Ok(())
    }

    #[inline(always)]
    fn read_bits(&mut self, n: u32) -> Result<u32, String> {
        if n == 0 {
            return Ok(0);
        }
        self.ensure(n)?;
        let val = (self.buf & ((1_u64 << n) - 1)) as u32;
        self.buf >>= n;
        self.bits -= n;
        Ok(val)
    }

    #[inline(always)]
    fn align_byte(&mut self) {
        let drop = self.bits & 7;
        self.buf >>= drop;
        self.bits -= drop;
    }

    fn read_u16_aligned(&mut self) -> Result<u16, String> {
        self.ensure(16)?;
        let v = (self.buf & 0xFFFF) as u16;
        self.buf >>= 16;
        self.bits -= 16;
        Ok(v)
    }

    fn read_bytes_aligned(&mut self, count: usize, out: &mut Vec<u8>) -> Result<(), String> {
        let mut left = count;
        while left > 0 && self.bits >= 8 {
            out.push((self.buf & 0xFF) as u8);
            self.buf >>= 8;
            self.bits -= 8;
            left -= 1;
        }
        if left > 0 {
            if self.pos + left > self.data.len() {
                return Err("Obcięty blok nieskompresowany Deflate".into());
            }
            out.extend_from_slice(&self.data[self.pos..self.pos + left]);
            self.pos += left;
        }
        Ok(())
    }
}

/// Tablica dekodowania Huffmana z szybką tablicą 9-bitową + klasycznym fallbackiem dla kodów 10..15 bitów.
struct HuffTable {
    /// Wpis: `(symbol << 4) | bit_len` dla kodów o długości `<= FAST_BITS`; `0` jeśli dłuższy niż FAST_BITS.
    fast: [u16; 1 << FAST_BITS],
    counts: [u16; MAX_BITS + 1],
    symbols: Vec<u16>,
    max_len: usize,
}

#[inline(always)]
fn reverse_bits(mut v: u32, len: usize) -> usize {
    let mut r = 0_usize;
    for _ in 0..len {
        r = (r << 1) | ((v & 1) as usize);
        v >>= 1;
    }
    r
}

impl HuffTable {
    fn build(lengths: &[u8]) -> Result<Self, String> {
        let mut counts = [0_u16; MAX_BITS + 1];
        let mut max_len = 0_usize;
        for &l in lengths {
            let lu = l as usize;
            if lu > MAX_BITS {
                return Err("Niepoprawna długość kodu Huffmana".into());
            }
            if lu > 0 {
                counts[lu] += 1;
                if lu > max_len { max_len = lu; }
            }
        }

        let mut offsets = [0_u16; MAX_BITS + 1];
        let mut total = 0_u16;
        for bits in 1..=MAX_BITS {
            offsets[bits] = total;
            total = total.wrapping_add(counts[bits]);
        }

        let mut symbols = vec![0_u16; total as usize];
        let mut next_off = offsets;
        for (sym, &l) in lengths.iter().enumerate() {
            if l > 0 {
                let lu = l as usize;
                symbols[next_off[lu] as usize] = sym as u16;
                next_off[lu] += 1;
            }
        }

        // Wypełnij szybką 9-bitową tablicę (odwrócona kolejność bitów jak w Deflate LSB-first)
        let mut fast = [0_u16; 1 << FAST_BITS];
        let mut code = 0_u32;
        let mut sym_idx = 0_usize;
        for bits in 1..=max_len {
            code <<= 1;
            let cnt = counts[bits] as usize;
            if bits <= FAST_BITS {
                let step = 1_usize << bits;
                let entry_lo = bits as u16;
                for _ in 0..cnt {
                    let sym = symbols[sym_idx];
                    let entry = (sym << 4) | entry_lo;
                    let mut idx = reverse_bits(code, bits);
                    while idx < (1 << FAST_BITS) {
                        fast[idx] = entry;
                        idx += step;
                    }
                    code += 1;
                    sym_idx += 1;
                }
            } else {
                code += cnt as u32;
                sym_idx += cnt;
            }
        }

        Ok(Self { fast, counts, symbols, max_len })
    }

    #[inline(always)]
    fn decode(&self, br: &mut BitReader) -> Result<u16, String> {
        if br.bits < MAX_BITS as u32 {
            br.refill();
        }
        let fast_entry = self.fast[(br.buf as u32 & FAST_MASK) as usize];
        if fast_entry != 0 {
            let blen = (fast_entry & 0xF) as u32;
            if br.bits < blen {
                return Err("Brak bitów w strumieniu Deflate".into());
            }
            br.buf >>= blen;
            br.bits -= blen;
            return Ok(fast_entry >> 4);
        }

        // Wolniejsza ścieżka dla kodów o długości 10..15 bitów
        let mut code: i32 = 0;
        let mut first: i32 = 0;
        let mut index: usize = 0;
        for len in 1..=self.max_len {
            let bit = br.read_bits(1)? as i32;
            code |= bit;
            let count = self.counts[len] as i32;
            if code - count < first {
                return Ok(self.symbols[index + (code - first) as usize]);
            }
            index += count as usize;
            first = (first + count) << 1;
            code <<= 1;
        }
        Err("Nieprawidłowy kod Huffmana w strumieniu Deflate".into())
    }
}

fn fixed_tables() -> Result<(HuffTable, HuffTable), String> {
    let mut ll = [0_u8; 288];
    for i in 0..=143 { ll[i] = 8; }
    for i in 144..=255 { ll[i] = 9; }
    for i in 256..=279 { ll[i] = 7; }
    for i in 280..=287 { ll[i] = 8; }
    let dist = [5_u8; 32];
    Ok((HuffTable::build(&ll)?, HuffTable::build(&dist)?))
}

fn dynamic_tables(br: &mut BitReader) -> Result<(HuffTable, HuffTable), String> {
    let hlit = (br.read_bits(5)? as usize) + 257;
    let hdist = (br.read_bits(5)? as usize) + 1;
    let hclen = (br.read_bits(4)? as usize) + 4;
    if hlit > 286 || hdist > 30 {
        return Err("Niepoprawny nagłówek dynamicznego bloku Huffmana".into());
    }

    let mut cl_lens = [0_u8; 19];
    for i in 0..hclen {
        cl_lens[CL_ORDER[i]] = br.read_bits(3)? as u8;
    }
    let cl_table = HuffTable::build(&cl_lens)?;

    let total = hlit + hdist;
    let mut lens = vec![0_u8; total];
    let mut idx = 0;
    while idx < total {
        let sym = cl_table.decode(br)?;
        if sym < 16 {
            lens[idx] = sym as u8;
            idx += 1;
        } else if sym == 16 {
            if idx == 0 { return Err("Błąd powtórzenia długości Huffmana (sym=16)".into()); }
            let rep = (br.read_bits(2)? as usize) + 3;
            let prev = lens[idx - 1];
            if idx + rep > total { return Err("Przekroczenie tablicy długości Huffmana".into()); }
            for _ in 0..rep { lens[idx] = prev; idx += 1; }
        } else if sym == 17 {
            let rep = (br.read_bits(3)? as usize) + 3;
            if idx + rep > total { return Err("Przekroczenie tablicy długości Huffmana".into()); }
            idx += rep;
        } else if sym == 18 {
            let rep = (br.read_bits(7)? as usize) + 11;
            if idx + rep > total { return Err("Przekroczenie tablicy długości Huffmana".into()); }
            idx += rep;
        } else {
            return Err("Nieznany symbol długości kodu Huffmana".into());
        }
    }

    let ll_table = HuffTable::build(&lens[..hlit])?;
    let dist_table = HuffTable::build(&lens[hlit..total])?;
    Ok((ll_table, dist_table))
}

/// Dekompresuje surowy strumień Deflate (RFC 1951, używany w archiwach ZIP) do `Vec<u8>`.
pub fn inflate_raw(input: &[u8], expected_size: usize) -> Result<Vec<u8>, String> {
    let mut br = BitReader::new(input);
    let cap = if expected_size > 0 && expected_size <= 128 * 1024 * 1024 {
        expected_size
    } else {
        input.len().saturating_mul(3).min(16 * 1024 * 1024)
    };
    let mut out = Vec::with_capacity(cap);
    // „Bomba zip”: Deflate potrafi spuchnąć ok. 1000 razy, a arkusze Excela kurczą się kilkanaście, więc
    // powyżej 200 razy (i 128 MB) to nie jest dokument, tylko zapełnianie pamięci karty.
    let max_out = input.len().saturating_mul(200).max(128 * 1024 * 1024);

    loop {
        let bfinal = br.read_bits(1)?;
        let btype = br.read_bits(2)?;
        match btype {
            0 => {
                br.align_byte();
                let len = br.read_u16_aligned()?;
                let nlen = br.read_u16_aligned()?;
                if len != !nlen {
                    return Err("Błąd sumy kontrolnej długości bloku stored Deflate".into());
                }
                br.read_bytes_aligned(len as usize, &mut out)?;
            }
            1 | 2 => {
                let (ll_tab, dist_tab) = if btype == 1 { fixed_tables()? } else { dynamic_tables(&mut br)? };
                loop {
                    let sym = ll_tab.decode(&mut br)?;
                    if sym < 256 {
                        out.push(sym as u8);
                    } else if sym == 256 {
                        break;
                    } else {
                        let lidx = (sym as usize) - 257;
                        if lidx >= LEN_BASE.len() {
                            return Err("Niepoprawny kod długości LZ77".into());
                        }
                        let length = (LEN_BASE[lidx] as usize) + (br.read_bits(LEN_EXTRA[lidx] as u32)? as usize);
                        let dsym = dist_tab.decode(&mut br)? as usize;
                        if dsym >= DIST_BASE.len() {
                            return Err("Niepoprawny kod odległości LZ77".into());
                        }
                        let dist = (DIST_BASE[dsym] as usize) + (br.read_bits(DIST_EXTRA[dsym] as u32)? as usize);
                        if dist == 0 || dist > out.len() {
                            return Err("Odległość LZ77 wykracza poza zdekodowany bufor".into());
                        }
                        if out.len() > max_out {
                            return Err("dane rozpakowują się do nienaturalnie dużego rozmiaru".into());
                        }
                        let start = out.len() - dist;
                        if dist >= length {
                            // Kopiowanie niepokrywających się wycinków (bardzo szybkie `extend_from_within`)
                            out.extend_from_within(start..start + length);
                        } else if dist == 1 {
                            let b = out[start];
                            out.resize(out.len() + length, b);
                        } else {
                            out.reserve(length);
                            for k in 0..length {
                                let b = out[start + (k % dist)];
                                out.push(b);
                            }
                        }
                    }
                }
            }
            _ => return Err("Niepoprawny typ bloku Deflate (BTYPE=3)".into()),
        }
        if bfinal != 0 {
            break;
        }
    }

    Ok(out)
}
