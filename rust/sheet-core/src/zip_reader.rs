// Lekki, bezalokacyjny czytnik archiwów ZIP (Stored + Deflate + ZIP64).
// Zamiast ciężkiego crate'a `zip` (300 KB dodatkowego WASM z bzip2/zstd/time),
// czytamy katalog centralny (Central Directory) bezpośrednio z wycinka `&[u8]`
// i dekompresujemy tylko te pliki XML, których faktycznie potrzebujemy.

use std::collections::HashMap;

/// Początek opisu błędu, gdy plik jest uszkodzony (a nie: innego rodzaju niż zwykły .xlsx).
pub const DAMAGED: &str = "Uszkodzony plik";

#[derive(Debug, Clone, Copy)]
pub struct ZipEntry {
    pub version_made_by: u16,
    pub version_needed: u16,
    pub flags: u16,
    pub method: u16,
    pub mod_time: u16,
    pub mod_date: u16,
    pub crc32: u32,
    pub comp_size: usize,
    pub uncomp_size: usize,
    pub internal_attrs: u16,
    pub external_attrs: u32,
    pub local_header_offset: usize,
    /// Położenie oryginalnej nazwy pliku w Central Directory (do bezalokacyjnego raw-copy).
    pub cd_name_offset: usize,
    pub cd_name_len: usize,
}

pub struct ZipArchive<'a> {
    data: &'a [u8],
    entries: HashMap<String, ZipEntry>,
    /// Oryginalna kolejność wpisów w Central Directory (zachowywana przy raw-copy).
    order: Vec<String>,
    /// Mapa nazw małymi literami (niektóre generatory piszą `xl/SharedStrings.xml`).
    lower_index: HashMap<String, String>,
}

#[inline(always)]
fn read_u16(b: &[u8], off: usize) -> u16 {
    u16::from_le_bytes([b[off], b[off + 1]])
}

#[inline(always)]
fn read_u32(b: &[u8], off: usize) -> u32 {
    u32::from_le_bytes([b[off], b[off + 1], b[off + 2], b[off + 3]])
}

#[inline(always)]
fn read_u64(b: &[u8], off: usize) -> u64 {
    u64::from_le_bytes([
        b[off], b[off + 1], b[off + 2], b[off + 3],
        b[off + 4], b[off + 5], b[off + 6], b[off + 7],
    ])
}

impl<'a> ZipArchive<'a> {
    /// Parsuje wyłącznie indeks (Central Directory) archiwum ZIP — bez rozpakowywania plików.
    pub fn parse(data: &'a [u8]) -> Result<Self, String> {
        let len = data.len();
        if len < 22 {
            return Err("Plik jest za krótki na archiwum ZIP".into());
        }

        // Szukamy sygnatury End of Central Directory (0x06054b50) od końca pliku (max 64 KB komentarza).
        let search_start = len.saturating_sub(65557);
        let mut eocd_pos: Option<usize> = None;
        let mut i = len - 22;
        loop {
            if data[i] == 0x50 && data[i + 1] == 0x4b && data[i + 2] == 0x05 && data[i + 3] == 0x06 {
                let comment_len = read_u16(data, i + 20) as usize;
                if i + 22 + comment_len == len {
                    eocd_pos = Some(i);
                    break;
                }
            }
            if i == search_start {
                break;
            }
            i -= 1;
        }
        let eocd = eocd_pos.ok_or_else(|| "Brak sygnatury ZIP (EOCD)".to_string())?;

        let mut cd_entries = read_u16(data, eocd + 10) as usize;
        let mut cd_size = read_u32(data, eocd + 12) as usize;
        let mut cd_offset = read_u32(data, eocd + 16) as usize;

        // Obsługa ZIP64 (gdy pola w EOCD są równe 0xFFFF / 0xFFFFFFFF)
        if cd_entries == 0xFFFF || cd_size == 0xFFFF_FFFF || cd_offset == 0xFFFF_FFFF {
            if eocd >= 20
                && data[eocd - 20] == 0x50
                && data[eocd - 19] == 0x4b
                && data[eocd - 18] == 0x06
                && data[eocd - 17] == 0x07
            {
                let z64_off = read_u64(data, eocd - 12) as usize;
                if z64_off + 56 <= len
                    && data[z64_off..z64_off + 4] == [0x50, 0x4b, 0x06, 0x06]
                {
                    cd_entries = read_u64(data, z64_off + 32) as usize;
                    cd_size = read_u64(data, z64_off + 40) as usize;
                    cd_offset = read_u64(data, z64_off + 48) as usize;
                }
            }
        }

        if cd_offset + cd_size > len {
            return Err("Uszkodzony katalog centralny ZIP".into());
        }

        let mut entries = HashMap::with_capacity(cd_entries.min(1024));
        let mut order = Vec::with_capacity(cd_entries.min(1024));
        let mut lower_index = HashMap::with_capacity(cd_entries.min(1024));
        let mut pos = cd_offset;
        let cd_end = cd_offset + cd_size;

        while pos + 46 <= cd_end {
            if data[pos..pos + 4] != [0x50, 0x4b, 0x01, 0x02] {
                break;
            }
            let version_made_by = read_u16(data, pos + 4);
            let version_needed = read_u16(data, pos + 6);
            let flags = read_u16(data, pos + 8);
            let method = read_u16(data, pos + 10);
            let mod_time = read_u16(data, pos + 12);
            let mod_date = read_u16(data, pos + 14);
            let crc32 = read_u32(data, pos + 16);
            let mut comp_size = read_u32(data, pos + 20) as usize;
            let mut uncomp_size = read_u32(data, pos + 24) as usize;
            let name_len = read_u16(data, pos + 28) as usize;
            let extra_len = read_u16(data, pos + 30) as usize;
            let comment_len = read_u16(data, pos + 32) as usize;
            let internal_attrs = read_u16(data, pos + 36);
            let external_attrs = read_u32(data, pos + 38);
            let mut local_header_offset = read_u32(data, pos + 42) as usize;

            let name_start = pos + 46;
            let extra_start = name_start + name_len;
            let next_pos = extra_start + extra_len + comment_len;
            if next_pos > cd_end {
                break;
            }

            // Pole ZIP64 Extra Field (tag 0x0001), jeśli którykolwiek rozmiar przekroczył 32 bity
            if comp_size == 0xFFFF_FFFF || uncomp_size == 0xFFFF_FFFF || local_header_offset == 0xFFFF_FFFF {
                let mut ep = extra_start;
                let extra_end = extra_start + extra_len;
                while ep + 4 <= extra_end {
                    let tag = read_u16(data, ep);
                    let sz = read_u16(data, ep + 2) as usize;
                    let body = ep + 4;
                    if tag == 0x0001 && body + sz <= extra_end {
                        let mut cur = body;
                        if uncomp_size == 0xFFFF_FFFF && cur + 8 <= body + sz {
                            uncomp_size = read_u64(data, cur) as usize;
                            cur += 8;
                        }
                        if comp_size == 0xFFFF_FFFF && cur + 8 <= body + sz {
                            comp_size = read_u64(data, cur) as usize;
                            cur += 8;
                        }
                        if local_header_offset == 0xFFFF_FFFF && cur + 8 <= body + sz {
                            local_header_offset = read_u64(data, cur) as usize;
                        }
                        break;
                    }
                    ep = body + sz;
                }
            }

            let raw_name = String::from_utf8_lossy(&data[name_start..name_start + name_len]);
            let norm_name = raw_name.trim_start_matches('/').replace('\\', "/");
            if !entries.contains_key(&norm_name) {
                order.push(norm_name.clone());
            }
            lower_index.insert(norm_name.to_ascii_lowercase(), norm_name.clone());
            entries.insert(
                norm_name,
                ZipEntry {
                    version_made_by,
                    version_needed,
                    flags,
                    method,
                    mod_time,
                    mod_date,
                    crc32,
                    comp_size,
                    uncomp_size,
                    internal_attrs,
                    external_attrs,
                    local_header_offset,
                    cd_name_offset: name_start,
                    cd_name_len: name_len,
                },
            );
            pos = next_pos;
        }

        Ok(ZipArchive {
            data,
            entries,
            order,
            lower_index,
        })
    }

    /// Zwraca zdekompresowane bajty pliku ze ścieżki (niewrażliwe na wielkość liter).
    pub fn read_bytes(&self, path: &str) -> Result<Option<Vec<u8>>, String> {
        let norm = path.trim_start_matches('/').replace('\\', "/");
        let entry = match self.entries.get(&norm) {
            Some(e) => *e,
            None => match self.lower_index.get(&norm.to_ascii_lowercase()) {
                Some(real) => self.entries[real],
                None => return Ok(None),
            },
        };

        let off = entry.local_header_offset;
        if off + 30 > self.data.len() || self.data[off..off + 4] != [0x50, 0x4b, 0x03, 0x04] {
            return Err(format!("Uszkodzony nagłówek pliku w ZIP: {norm}"));
        }
        let name_len = read_u16(self.data, off + 26) as usize;
        let extra_len = read_u16(self.data, off + 28) as usize;
        let data_start = off + 30 + name_len + extra_len;
        let data_end = data_start + entry.comp_size;
        if data_end > self.data.len() {
            return Err(format!("Obcięte dane pliku w ZIP: {norm}"));
        }
        let slice = &self.data[data_start..data_end];

        match entry.method {
            0 => Ok(Some(slice.to_vec())),
            8 => crate::inflate::inflate_raw(slice, entry.uncomp_size)
                .map(Some)
                .map_err(|e| format!("Błąd dekompresji ZIP ({norm}): {e}")),
            m => Err(format!("Nieobsługiwana metoda kompresji ZIP ({m}) w {norm}")),
        }
    }

    /// Jak `read_bytes`, ale sprawdza też sumę CRC-32: uszkodzone dane potrafią się rozpakować bez
    /// błędu i dać inne liczby. Błąd zaczyna się od `DAMAGED`, po czym poznaje go app/xlsx-wasm.js.
    pub fn read_checked(&self, path: &str) -> Result<Option<Vec<u8>>, String> {
        let bytes = match self.read_bytes(path) {
            Ok(Some(b)) => b,
            Ok(None) => return Ok(None),
            Err(e) => return Err(format!("{DAMAGED}: {e}")),
        };
        let crc = self.canonical_name(path).map(|n| self.entries[n].crc32);
        if crc != Some(crate::deflate::crc32(&bytes)) {
            return Err(format!("{DAMAGED}: zła suma kontrolna {path}"));
        }
        Ok(Some(bytes))
    }

    pub fn file_names(&self) -> impl Iterator<Item = &str> {
        self.entries.keys().map(|s| s.as_str())
    }

    /// Zwraca kanoniczną nazwę wpisu z archiwum (niewrażliwe na wielkość liter).
    pub fn canonical_name(&self, path: &str) -> Option<&str> {
        let norm = path.trim_start_matches('/').replace('\\', "/");
        if let Some((k, _)) = self.entries.get_key_value(&norm) {
            return Some(k.as_str());
        }
        self.lower_index
            .get(&norm.to_ascii_lowercase())
            .map(|s| s.as_str())
    }

    pub fn has_entry(&self, path: &str) -> bool {
        self.canonical_name(path).is_some()
    }

    /// Zwraca listę wpisów w oryginalnej kolejności z Central Directory.
    pub fn ordered_entries(&self) -> impl Iterator<Item = (&str, &ZipEntry)> {
        self.order
            .iter()
            .filter_map(|name| self.entries.get(name).map(|e| (name.as_str(), e)))
    }

    /// Oryginalne bajty nazwy wpisu z Central Directory.
    #[inline]
    pub fn entry_raw_name(&self, entry: &ZipEntry) -> &'a [u8] {
        &self.data[entry.cd_name_offset..entry.cd_name_offset + entry.cd_name_len]
    }

    /// Wycina surowe skompresowane bajty wpisu prosto z archiwum (zero dekompresji i alokacji).
    pub fn raw_compressed_slice(&self, entry: &ZipEntry) -> Result<&'a [u8], String> {
        let off = entry.local_header_offset;
        if off + 30 > self.data.len() || self.data[off..off + 4] != [0x50, 0x4b, 0x03, 0x04] {
            return Err("Uszkodzony nagłówek lokalny w archiwum ZIP".into());
        }
        let name_len = read_u16(self.data, off + 26) as usize;
        let extra_len = read_u16(self.data, off + 28) as usize;
        let data_start = off + 30 + name_len + extra_len;
        let data_end = data_start + entry.comp_size;
        if data_end > self.data.len() {
            return Err("Obcięte surowe dane wpisu ZIP".into());
        }
        Ok(&self.data[data_start..data_end])
    }

    pub fn total_len(&self) -> usize {
        self.data.len()
    }
}
