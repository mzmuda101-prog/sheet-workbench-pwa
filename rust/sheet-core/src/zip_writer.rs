// Szybki writer/patcher archiwów ZIP z surowym kopiowaniem (raw-copy) niezmienionych wpisów.
//
// Zasada działania:
//   - Niezmienione pliki z wejściowego archiwum ZIP kopiowane są bajt-w-bajt BEZ dekompresji
//     i BEZ ponownej kompresji (zachowują oryginalny strumień skompresowany, CRC-32 i kolejność).
//   - Tylko zmienione lub nowo dodane wpisy (np. zmodyfikowany `xl/worksheets/sheet1.xml`,
//     `xl/workbook.xml`, `xl/styles.xml`) przechodzą przez nasz `deflate::deflate_raw` + `crc32`.
//   - Usunięte wpisy (np. `xl/calcChain.xml`) są po prostu pomijane.
//
// Projekt jest w pełni ogólny: ten sam `ZipPatcher` obsłuży później także dodatkowe moduły
// zapisu (formatowanie stylów, notatki VML, layout kolumn, tabele/grow).

use std::collections::{BTreeMap, HashSet};

use crate::deflate::{crc32, deflate_raw};
use crate::zip_reader::ZipArchive;

const DEFAULT_DOS_TIME: u16 = 0;
const DEFAULT_DOS_DATE: u16 = ((2024 - 1980) << 9) | (1 << 5) | 1; // 2024-01-01

struct CdRecord {
    name: Vec<u8>,
    version_made_by: u16,
    version_needed: u16,
    flags: u16,
    method: u16,
    mod_time: u16,
    mod_date: u16,
    crc32: u32,
    comp_size: u32,
    uncomp_size: u32,
    internal_attrs: u16,
    external_attrs: u32,
    local_header_offset: u32,
}

#[inline(always)]
fn push_u16(out: &mut Vec<u8>, v: u16) {
    out.extend_from_slice(&v.to_le_bytes());
}

#[inline(always)]
fn push_u32(out: &mut Vec<u8>, v: u32) {
    out.extend_from_slice(&v.to_le_bytes());
}

fn norm_path(path: &str) -> String {
    path.trim_start_matches('/').replace('\\', "/")
}

pub struct ZipPatcher<'a> {
    archive: &'a ZipArchive<'a>,
    replacements: BTreeMap<String, Vec<u8>>,
    removed: HashSet<String>,
}

impl<'a> ZipPatcher<'a> {
    pub fn new(archive: &'a ZipArchive<'a>) -> Self {
        Self {
            archive,
            replacements: BTreeMap::new(),
            removed: HashSet::new(),
        }
    }

    /// Podmienia istniejący wpis (dopasowany bez wrażliwości na wielkość liter) lub dodaje nowy.
    pub fn replace_or_add(&mut self, path: &str, data: Vec<u8>) {
        let key = match self.archive.canonical_name(path) {
            Some(canon) => canon.to_string(),
            None => norm_path(path),
        };
        self.removed.remove(&key);
        self.replacements.insert(key, data);
    }

    /// Oznacza wpis do usunięcia z wynikowego archiwum.
    pub fn remove(&mut self, path: &str) {
        if let Some(canon) = self.archive.canonical_name(path) {
            let key = canon.to_string();
            self.replacements.remove(&key);
            self.removed.insert(key);
        } else {
            let key = norm_path(path);
            self.replacements.remove(&key);
            self.removed.insert(key);
        }
    }

    /// Składa gotowe archiwum ZIP w pamięci.
    pub fn finish(mut self) -> Result<Vec<u8>, String> {
        let mut out = Vec::with_capacity(self.archive.total_len() + 4096);
        let mut cd: Vec<CdRecord> = Vec::with_capacity(64);

        // 1. Przechodzimy przez istniejące wpisy w oryginalnej kolejności.
        for (name, entry) in self.archive.ordered_entries() {
            if self.removed.contains(name) {
                continue;
            }
            if let Some(new_data) = self.replacements.remove(name) {
                let raw_name = self.archive.entry_raw_name(entry).to_vec();
                write_compressed_entry(
                    &mut out,
                    &mut cd,
                    raw_name,
                    &new_data,
                    entry.mod_time,
                    entry.mod_date,
                    entry.external_attrs,
                )?;
            } else {
                // RAW COPY: zero dekompresji i zero ponownej kompresji!
                let comp_slice = self.archive.raw_compressed_slice(entry)?;
                if out.len() > u32::MAX as usize
                    || entry.comp_size > u32::MAX as usize
                    || entry.uncomp_size > u32::MAX as usize
                {
                    return Err("Archiwum przekracza limit 4 GB (ZIP32)".into());
                }
                let local_offset = out.len() as u32;
                let raw_name = self.archive.entry_raw_name(entry);
                // Zerujemy bit 3 (Data Descriptor), ponieważ wpisujemy jawne CRC i rozmiary w LFH.
                let flags = entry.flags & !0x0008;
                let ver_needed = if entry.method == 8 { 20 } else { 10 };
                let ver_made = (entry.version_made_by & 0xFF00) | 20;

                write_local_header(
                    &mut out,
                    ver_needed,
                    flags,
                    entry.method,
                    entry.mod_time,
                    entry.mod_date,
                    entry.crc32,
                    entry.comp_size as u32,
                    entry.uncomp_size as u32,
                    raw_name,
                );
                out.extend_from_slice(comp_slice);

                cd.push(CdRecord {
                    name: raw_name.to_vec(),
                    version_made_by: ver_made,
                    version_needed: ver_needed,
                    flags,
                    method: entry.method,
                    mod_time: entry.mod_time,
                    mod_date: entry.mod_date,
                    crc32: entry.crc32,
                    comp_size: entry.comp_size as u32,
                    uncomp_size: entry.uncomp_size as u32,
                    internal_attrs: entry.internal_attrs,
                    external_attrs: entry.external_attrs,
                    local_header_offset: local_offset,
                });
            }
        }

        // 2. Nowe wpisy (których nie było w oryginalnym archiwum) w deterministycznej kolejności.
        for (name, data) in self.replacements {
            write_compressed_entry(
                &mut out,
                &mut cd,
                name.into_bytes(),
                &data,
                DEFAULT_DOS_TIME,
                DEFAULT_DOS_DATE,
                0,
            )?;
        }

        // 3. Central Directory
        if out.len() > u32::MAX as usize || cd.len() > u16::MAX as usize {
            return Err("Zbyt duże archiwum ZIP".into());
        }
        let cd_offset = out.len() as u32;
        for rec in &cd {
            out.extend_from_slice(&[0x50, 0x4b, 0x01, 0x02]); // Central File Header signature
            push_u16(&mut out, rec.version_made_by);
            push_u16(&mut out, rec.version_needed);
            push_u16(&mut out, rec.flags);
            push_u16(&mut out, rec.method);
            push_u16(&mut out, rec.mod_time);
            push_u16(&mut out, rec.mod_date);
            push_u32(&mut out, rec.crc32);
            push_u32(&mut out, rec.comp_size);
            push_u32(&mut out, rec.uncomp_size);
            push_u16(&mut out, rec.name.len() as u16);
            push_u16(&mut out, 0); // extra len
            push_u16(&mut out, 0); // comment len
            push_u16(&mut out, 0); // disk number start
            push_u16(&mut out, rec.internal_attrs);
            push_u32(&mut out, rec.external_attrs);
            push_u32(&mut out, rec.local_header_offset);
            out.extend_from_slice(&rec.name);
        }
        let cd_size = (out.len() as u32) - cd_offset;

        // 4. End of Central Directory (EOCD)
        out.extend_from_slice(&[0x50, 0x4b, 0x05, 0x06]);
        push_u16(&mut out, 0); // disk number
        push_u16(&mut out, 0); // cd start disk
        push_u16(&mut out, cd.len() as u16);
        push_u16(&mut out, cd.len() as u16);
        push_u32(&mut out, cd_size);
        push_u32(&mut out, cd_offset);
        push_u16(&mut out, 0); // comment length

        Ok(out)
    }
}

#[allow(clippy::too_many_arguments)]
fn write_local_header(
    out: &mut Vec<u8>,
    version_needed: u16,
    flags: u16,
    method: u16,
    mod_time: u16,
    mod_date: u16,
    crc32: u32,
    comp_size: u32,
    uncomp_size: u32,
    name: &[u8],
) {
    out.extend_from_slice(&[0x50, 0x4b, 0x03, 0x04]); // Local File Header signature
    push_u16(out, version_needed);
    push_u16(out, flags);
    push_u16(out, method);
    push_u16(out, mod_time);
    push_u16(out, mod_date);
    push_u32(out, crc32);
    push_u32(out, comp_size);
    push_u32(out, uncomp_size);
    push_u16(out, name.len() as u16);
    push_u16(out, 0); // extra len
    out.extend_from_slice(name);
}

fn write_compressed_entry(
    out: &mut Vec<u8>,
    cd: &mut Vec<CdRecord>,
    name: Vec<u8>,
    data: &[u8],
    mod_time: u16,
    mod_date: u16,
    external_attrs: u32,
) -> Result<(), String> {
    if out.len() > u32::MAX as usize || data.len() > u32::MAX as usize {
        return Err("Wpis przekracza limit 4 GB".into());
    }
    let local_offset = out.len() as u32;
    let crc = crc32(data);
    let compressed = deflate_raw(data);
    let (method, payload): (u16, &[u8]) = if compressed.len() < data.len() {
        (8, &compressed)
    } else {
        (0, data)
    };
    let ver_needed: u16 = if method == 8 { 20 } else { 10 };
    // Bit 11 (0x0800): UTF-8 nazwa pliku
    let flags: u16 = 0x0800;

    write_local_header(
        out,
        ver_needed,
        flags,
        method,
        mod_time,
        mod_date,
        crc,
        payload.len() as u32,
        data.len() as u32,
        &name,
    );
    out.extend_from_slice(payload);

    cd.push(CdRecord {
        name,
        version_made_by: 20,
        version_needed: ver_needed,
        flags,
        method,
        mod_time,
        mod_date,
        crc32: crc,
        comp_size: payload.len() as u32,
        uncomp_size: data.len() as u32,
        internal_attrs: 0,
        external_attrs,
        local_header_offset: local_offset,
    });
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::Path;

    #[test]
    fn test_raw_copy_and_replace_on_real_xlsx() {
        let path = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../scripts/fixtures/excel-parity.xlsx");
        if !path.exists() {
            return;
        }
        let orig = std::fs::read(&path).expect("read fixture");
        let zip_in = ZipArchive::parse(&orig).expect("parse orig");

        // Zapamiętujemy surowe skompresowane bajty nietkniętego wpisu
        let styles_before = zip_in
            .ordered_entries()
            .find(|(n, _)| *n == "xl/styles.xml")
            .map(|(_, e)| zip_in.raw_compressed_slice(e).unwrap().to_vec())
            .expect("styles.xml present");
        let orig_sheet = zip_in
            .read_bytes("xl/worksheets/sheet1.xml")
            .unwrap()
            .expect("sheet1");

        let mut patcher = ZipPatcher::new(&zip_in);
        let mut modified = orig_sheet.clone();
        modified.extend_from_slice(b"<!-- patched -->");
        patcher.replace_or_add("xl/worksheets/sheet1.xml", modified.clone());
        patcher.remove("xl/calcChain.xml");
        let out_bytes = patcher.finish().expect("finish zip");

        let zip_out = ZipArchive::parse(&out_bytes).expect("parse out");
        // 1. Zmieniony wpis ma nową treść i poprawne CRC
        let sheet_after = zip_out
            .read_bytes("xl/worksheets/sheet1.xml")
            .unwrap()
            .expect("sheet1 after");
        assert_eq!(sheet_after, modified);

        // 2. Niezmieniony wpis ma BAJT-IDENTYCZNE skompresowane bajty (prawdziwe raw-copy!)
        let styles_after = zip_out
            .ordered_entries()
            .find(|(n, _)| *n == "xl/styles.xml")
            .map(|(_, e)| zip_out.raw_compressed_slice(e).unwrap().to_vec())
            .expect("styles.xml after");
        assert_eq!(styles_after, styles_before);

        // 3. calcChain usunięty
        assert!(!zip_out.has_entry("xl/calcChain.xml"));
    }
}
