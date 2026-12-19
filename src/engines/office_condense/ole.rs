//! A small read-only OLE compound-file reader for legacy Word documents.
//!
//! A `.doc` is a compound file: a FAT, a directory of streams and the streams' sectors. Only
//! the header, directory, FAT and the small ranges of `WordDocument`, `1Table` and `Data` a
//! first-pages copy actually uses are read; the rest of a file that can be hundreds of
//! megabytes — its embedded media, for one — is never touched. Stream chains are cached up
//! to the sector a read needs, so walking the same formatted disk page twice costs nothing.

use std::collections::HashMap;
use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::path::Path;

const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
const FREESECT: u32 = 0xFFFF_FFFF;
const FATSECT: u32 = 0xFFFF_FFFD;
const DIFSECT: u32 = 0xFFFF_FFFC;
const HEADER_LEN: usize = 512;
const DIR_ENTRY_LEN: usize = 128;
const MAX_DIRECTORY_BYTES: usize = 16 * 1024 * 1024;
const MAX_MINI_STREAM_BYTES: u64 = 64 * 1024 * 1024;
const MAX_MINI_FAT_SECTORS: u64 = 4096;

#[derive(Clone, Copy)]
struct DirEntry {
    kind: u8,
    start_sector: u32,
    size: u64,
}

struct StreamChain {
    sectors: Vec<u32>,
    next: Option<u32>,
}

impl StreamChain {
    fn new(start: u32) -> Self {
        Self {
            sectors: Vec::new(),
            next: Some(start),
        }
    }

    /// Follow the FAT until the sector at `needed` is in the chain or the chain ends.
    fn ensure(&mut self, fat: &[u32], needed: usize, max_chain: usize) -> Option<()> {
        while self.sectors.len() <= needed {
            let sector = self.next?;
            if sector as usize >= fat.len() || self.sectors.len() >= max_chain {
                return None;
            }
            self.sectors.push(sector);
            let next = fat[sector as usize];
            self.next = match next {
                ENDOFCHAIN | FREESECT => None,
                value if (value as usize) < fat.len() => Some(value),
                _ => return None,
            };
        }
        Some(())
    }
}

/// A read-only compound file opened for partial stream reads.
pub(crate) struct CompoundFile {
    file: File,
    file_len: u64,
    sector_size: usize,
    mini_sector_size: usize,
    mini_cutoff: u64,
    fat: Vec<u32>,
    entries: HashMap<String, DirEntry>,
    root_size: u64,
    mini_fat: Vec<u32>,
    chains: HashMap<String, StreamChain>,
    root_chain: StreamChain,
    mini_stream: Option<Vec<u8>>,
}

impl CompoundFile {
    /// Open a compound file at `path`, reading only its header, FAT and directory.
    pub(crate) fn open(path: &Path) -> Option<Self> {
        let mut file = File::open(path).ok()?;
        let file_len = file.seek(SeekFrom::End(0)).ok()?;
        if file_len < HEADER_LEN as u64 {
            return None;
        }
        file.seek(SeekFrom::Start(0)).ok()?;
        let mut header = [0u8; HEADER_LEN];
        file.read_exact(&mut header).ok()?;
        if header[..8] != [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1] {
            return None;
        }

        let major_version = u16::from_le_bytes([header[26], header[27]]);
        if major_version != 3 && major_version != 4 {
            return None;
        }
        let sector_shift = u16::from_le_bytes([header[30], header[31]]);
        let mini_sector_shift = u16::from_le_bytes([header[32], header[33]]);
        if !(9..=12).contains(&sector_shift) || mini_sector_shift != 6 {
            return None;
        }
        let sector_size = 1usize << sector_shift;
        let mini_sector_size = 1usize << mini_sector_shift;
        if sector_size != if major_version == 4 { 4096 } else { 512 } {
            return None;
        }
        let max_sectors = file_len / sector_size as u64;
        if max_sectors == 0 {
            return None;
        }

        let num_fat_sectors = read_u32(&header, 44)?;
        let first_dir_sector = read_u32(&header, 48)?;
        let mini_cutoff = read_u32(&header, 56)? as u64;
        let first_mini_fat_sector = read_u32(&header, 60)?;
        let num_mini_fat_sectors = read_u32(&header, 64)?;
        let first_difat_sector = read_u32(&header, 68)?;
        let num_difat_sectors = read_u32(&header, 72)?;
        if u64::from(num_fat_sectors) > max_sectors
            || u64::from(num_difat_sectors) > max_sectors
            || u64::from(num_mini_fat_sectors) > MAX_MINI_FAT_SECTORS
        {
            return None;
        }

        // The DIFAT names the FAT's sectors: the 109 in the header, then the chain of
        // DIFAT sectors that follows.
        let mut difat: Vec<u32> = Vec::with_capacity(num_fat_sectors as usize);
        for index in 0..109 {
            if difat.len() >= num_fat_sectors as usize {
                break;
            }
            let value = read_u32(&header, 76 + index * 4)?;
            if value == FREESECT {
                break;
            }
            difat.push(value);
        }
        let mut difat_sector = first_difat_sector;
        for _ in 0..num_difat_sectors {
            if difat_sector == ENDOFCHAIN || difat_sector == FREESECT {
                break;
            }
            let bytes = read_sector_bytes(&mut file, file_len, sector_size, difat_sector)?;
            let entries_per_sector = sector_size / 4;
            for index in 0..entries_per_sector - 1 {
                if difat.len() >= num_fat_sectors as usize {
                    break;
                }
                let value = read_u32(&bytes, index * 4)?;
                if value == FREESECT {
                    break;
                }
                difat.push(value);
            }
            difat_sector = read_u32(&bytes, (entries_per_sector - 1) * 4)?;
        }
        if difat.len() < num_fat_sectors as usize {
            return None;
        }
        difat.truncate(num_fat_sectors as usize);
        let mut seen_fat = std::collections::HashSet::with_capacity(difat.len());
        for &sector in &difat {
            if sector >= max_sectors as u32 || !seen_fat.insert(sector) {
                return None;
            }
        }

        let mut fat: Vec<u32> = Vec::with_capacity(num_fat_sectors as usize * (sector_size / 4));
        for &fat_sector in &difat {
            let bytes = read_sector_bytes(&mut file, file_len, sector_size, fat_sector)?;
            for index in 0..sector_size / 4 {
                fat.push(read_u32(&bytes, index * 4)?);
            }
        }
        // Some writers pad the last FAT sector with free or zero entries past the file's
        // sector count; those entries can never address a real sector.
        while fat.len() > max_sectors as usize {
            match fat.last().copied() {
                Some(FREESECT | 0 | FATSECT | DIFSECT) => {
                    fat.pop();
                }
                _ => break,
            }
        }

        let max_chain = fat.len() + 1;
        let directory = read_chain_all(
            &mut file,
            file_len,
            sector_size,
            &fat,
            first_dir_sector,
            MAX_DIRECTORY_BYTES,
            max_chain,
        )?;

        let mut entries: HashMap<String, DirEntry> = HashMap::new();
        let mut root: Option<DirEntry> = None;
        let mut dir_entries = 0usize;
        for chunk in directory.as_chunks::<DIR_ENTRY_LEN>().0 {
            let kind = chunk[66];
            if kind == 0 {
                continue;
            }
            if dir_entries >= 65_536 {
                return None;
            }
            dir_entries += 1;
            let name_len = u16::from_le_bytes([chunk[64], chunk[65]]) as usize;
            if !(2..=64).contains(&name_len) || !name_len.is_multiple_of(2) {
                continue;
            }
            let units: Vec<u16> = chunk[..name_len - 2]
                .as_chunks::<2>()
                .0
                .iter()
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            let name = String::from_utf16_lossy(&units);
            let start_sector = read_u32(chunk, 116)?;
            let low = read_u32(chunk, 120)? as u64;
            let size = if major_version == 4 {
                low | ((read_u32(chunk, 124)? as u64) << 32)
            } else {
                low
            };
            let entry = DirEntry {
                kind,
                start_sector,
                size,
            };
            if kind == 5 {
                root = Some(entry);
            }
            entries.insert(name.to_ascii_lowercase(), entry);
        }
        let root = root?;

        // The mini FAT holds the sector chains of streams smaller than the cutoff.
        let mut mini_fat = Vec::new();
        if num_mini_fat_sectors > 0 {
            let mut chain = StreamChain::new(first_mini_fat_sector);
            let needed_sectors = num_mini_fat_sectors as usize;
            if needed_sectors > 0 {
                chain.ensure(&fat, needed_sectors - 1, max_chain)?;
                for &sector in &chain.sectors[..needed_sectors] {
                    let bytes = read_sector_bytes(&mut file, file_len, sector_size, sector)?;
                    for index in 0..sector_size / 4 {
                        mini_fat.push(read_u32(&bytes, index * 4)?);
                    }
                }
            }
        }

        Some(Self {
            file,
            file_len,
            sector_size,
            mini_sector_size,
            mini_cutoff,
            fat,
            entries,
            root_size: root.size,
            mini_fat,
            chains: HashMap::new(),
            root_chain: StreamChain::new(root.start_sector),
            mini_stream: None,
        })
    }

    /// The stream's length, if the compound file holds a stream by that name.
    pub(crate) fn stream_len(&self, name: &str) -> Option<u64> {
        let entry = self.entries.get(&name.to_ascii_lowercase())?;
        (entry.kind == 2).then_some(entry.size)
    }

    /// Read `len` bytes at `offset` from the named stream, clamped to the stream's end.
    pub(crate) fn read_stream_range(
        &mut self,
        name: &str,
        offset: u64,
        len: usize,
    ) -> Option<Vec<u8>> {
        let entry = *self.entries.get(&name.to_ascii_lowercase())?;
        if entry.kind != 2 {
            return None;
        }
        if offset >= entry.size || len == 0 {
            return Some(Vec::new());
        }
        let end = entry.size.min(offset.saturating_add(len as u64));
        let length = (end - offset) as usize;

        if entry.size < self.mini_cutoff {
            return self.read_mini_stream(entry.start_sector, offset, length);
        }

        let key = name.to_ascii_lowercase();
        let chain = self
            .chains
            .entry(key)
            .or_insert_with(|| StreamChain::new(entry.start_sector));
        let max_chain = self.fat.len() + 1;
        read_regular_range(
            &mut self.file,
            self.file_len,
            &self.fat,
            chain,
            self.sector_size,
            max_chain,
            offset,
            length,
        )
    }

    fn read_mini_stream(&mut self, start: u32, offset: u64, length: usize) -> Option<Vec<u8>> {
        if self.mini_stream.is_none() {
            if self.root_size > MAX_MINI_STREAM_BYTES {
                return None;
            }
            let max_chain = self.fat.len() + 1;
            let root = read_regular_range(
                &mut self.file,
                self.file_len,
                &self.fat,
                &mut self.root_chain,
                self.sector_size,
                max_chain,
                0,
                self.root_size as usize,
            )?;
            self.mini_stream = Some(root);
        }
        let mini_stream = self.mini_stream.as_deref()?;
        let mini_size = self.mini_sector_size as u64;

        let first_mini = (offset / mini_size) as usize;
        let in_mini = (offset % mini_size) as usize;
        let last_mini = ((offset + length as u64 - 1) / mini_size) as usize;
        let mut mini_sector = start;
        let mut sectors = Vec::with_capacity(last_mini - first_mini + 1);
        for index in 0..=last_mini {
            if mini_sector == ENDOFCHAIN || mini_sector == FREESECT {
                return None;
            }
            if index >= first_mini {
                sectors.push(mini_sector);
            }
            let next_index = mini_sector as usize;
            if next_index >= self.mini_fat.len() {
                return None;
            }
            mini_sector = self.mini_fat[next_index];
        }

        let mut out = Vec::with_capacity(length);
        let mut remaining = length;
        let mut position = in_mini;
        for mini_sector in sectors {
            let start = mini_sector as usize * self.mini_sector_size;
            let take = (self.mini_sector_size - position).min(remaining);
            let slice = mini_stream.get(start + position..start + position + take)?;
            out.extend_from_slice(slice);
            remaining -= take;
            position = 0;
            if remaining == 0 {
                break;
            }
        }
        (remaining == 0).then_some(out)
    }
}

fn read_u32(data: &[u8], offset: usize) -> Option<u32> {
    data.get(offset..offset + 4)
        .map(|bytes| u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

fn read_sector_bytes(
    file: &mut File,
    file_len: u64,
    sector_size: usize,
    sector: u32,
) -> Option<Vec<u8>> {
    let offset = (u64::from(sector) + 1).checked_mul(sector_size as u64)?;
    if offset.checked_add(sector_size as u64)? > file_len {
        return None;
    }
    file.seek(SeekFrom::Start(offset)).ok()?;
    let mut bytes = vec![0u8; sector_size];
    file.read_exact(&mut bytes).ok()?;
    Some(bytes)
}

fn read_chain_all(
    file: &mut File,
    file_len: u64,
    sector_size: usize,
    fat: &[u32],
    start: u32,
    cap: usize,
    max_chain: usize,
) -> Option<Vec<u8>> {
    let mut out = Vec::new();
    let mut sector = start;
    let mut steps = 0usize;
    while sector != ENDOFCHAIN && sector != FREESECT {
        if sector as usize >= fat.len() || steps >= max_chain {
            return None;
        }
        let bytes = read_sector_bytes(file, file_len, sector_size, sector)?;
        if out.len().saturating_add(bytes.len()) > cap {
            return None;
        }
        out.extend_from_slice(&bytes);
        sector = fat[sector as usize];
        steps += 1;
    }
    Some(out)
}

#[allow(clippy::too_many_arguments)]
fn read_regular_range(
    file: &mut File,
    file_len: u64,
    fat: &[u32],
    chain: &mut StreamChain,
    sector_size: usize,
    max_chain: usize,
    offset: u64,
    length: usize,
) -> Option<Vec<u8>> {
    if length == 0 {
        return Some(Vec::new());
    }
    let first_sector = (offset / sector_size as u64) as usize;
    let mut in_sector = (offset % sector_size as u64) as usize;
    let last_sector = ((offset + length as u64 - 1) / sector_size as u64) as usize;
    chain.ensure(fat, last_sector, max_chain)?;

    let mut out = Vec::with_capacity(length);
    let mut remaining = length;
    let mut sector_index = first_sector;
    while remaining > 0 {
        let sector = *chain.sectors.get(sector_index)?;
        let file_offset = (u64::from(sector) + 1).checked_mul(sector_size as u64)?;
        let take = (sector_size - in_sector).min(remaining);
        if file_offset.checked_add((in_sector + take) as u64)? > file_len {
            return None;
        }
        file.seek(SeekFrom::Start(file_offset + in_sector as u64))
            .ok()?;
        let start = out.len();
        out.resize(start + take, 0);
        file.read_exact(&mut out[start..]).ok()?;
        remaining -= take;
        sector_index += 1;
        in_sector = 0;
    }
    Some(out)
}
