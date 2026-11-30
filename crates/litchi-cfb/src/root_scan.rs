//! Bounded, non-validating scan of a compound file's root stream names.
//!
//! [`crate::OleFile::open`] validates the whole container before it exposes
//! a single name. A file whose container fails that validation can still
//! name its host stream (`WordDocument`, `Workbook`, ...) in an intact
//! directory, and a caller that classifies files needs that name to report
//! the failure against the right format instead of calling the file
//! unrecognized. This scan reads only the header, the FAT sectors the
//! directory chain passes through, and the directory chain itself, and
//! stops quietly at the first sector it cannot follow.

use std::io::{Read, Seek, SeekFrom};
use std::sync::Arc;

use litchi_core::ReadAt;

use crate::consts::{
    DIRENTRY_SIZE, HEADER_DIFAT_ENTRIES, HEADER_DIFAT_OFFSET, MAGIC, MAXREGSECT, NOSTREAM,
    SECTOR_SIZE_V3, SECTOR_SIZE_V4, STGTY_ROOT, STGTY_STREAM,
};
use crate::shared::ReadAtCursor;
use crate::{OleError, OleFileLimits};

/// Names of the streams directly below the root storage, read without
/// validating the container.
///
/// The scan is for classification only: a name it returns is evidence that
/// the directory declares such a stream, not that the stream is readable.
/// Open the file with [`crate::OleFile::open`] to read anything.
///
/// It reads the header, locates FAT sectors through the header DIFAT and
/// the DIFAT chain, follows the directory sector chain from its start and
/// walks the root storage's sibling tree. A sector or link it cannot follow
/// (out of range, revisited, past the end of the file) ends that part of the
/// scan; the names found so far are returned. Every read and allocation is
/// bounded by `limits`: the input length, the allocation-table byte budget
/// and the directory byte budget.
///
/// # Errors
///
/// Returns [`OleError::NotOleFile`] when the source does not start with the
/// CFB signature, [`OleError::InvalidFormat`] when the header names no
/// supported major version, [`OleError::LimitExceeded`] when the source is
/// longer than `limits` allow, and [`OleError::Io`] when the reader fails.
pub fn scan_root_stream_names<R: Read + Seek>(
    reader: &mut R,
    limits: OleFileLimits,
) -> Result<Vec<String>, OleError> {
    let file_size = reader.seek(SeekFrom::End(0))?;
    if file_size > limits.max_input_bytes() {
        return Err(OleError::LimitExceeded {
            resource: "input bytes",
            observed: file_size,
            maximum: limits.max_input_bytes(),
        });
    }
    let mut header = [0u8; 512];
    reader.seek(SeekFrom::Start(0))?;
    if file_size < header.len() as u64 {
        return Err(OleError::NotOleFile);
    }
    reader.read_exact(&mut header)?;
    if &header[..MAGIC.len()] != MAGIC {
        return Err(OleError::NotOleFile);
    }
    let sector_size = match u16::from_le_bytes([header[0x1A], header[0x1B]]) {
        3 => SECTOR_SIZE_V3,
        4 => SECTOR_SIZE_V4,
        version => {
            return Err(OleError::InvalidFormat(format!(
                "Unsupported CFB major version {version}"
            )));
        },
    };
    let mut scan = Scan {
        reader,
        file_size,
        sector_size,
        fat_sectors: Vec::new(),
        cached_fat: None,
    };
    scan.locate_fat_sectors(&header, limits)?;
    let directory = scan.directory_bytes(header_u32(&header, 0x30), limits)?;
    root_stream_names(&directory)
}

/// [`scan_root_stream_names`] over a positional source, read in place.
///
/// # Errors
///
/// Returns the errors of [`scan_root_stream_names`], and [`OleError::Io`]
/// when the source cannot report its length.
pub fn scan_root_stream_names_at(
    source: Arc<dyn ReadAt>,
    limits: OleFileLimits,
) -> Result<Vec<String>, OleError> {
    let length = source.len()?;
    scan_root_stream_names(&mut ReadAtCursor::new(source, length), limits)
}

fn header_u32(header: &[u8; 512], offset: usize) -> u32 {
    u32::from_le_bytes([
        header[offset],
        header[offset + 1],
        header[offset + 2],
        header[offset + 3],
    ])
}

fn le_u32(bytes: &[u8], offset: usize) -> Option<u32> {
    let field = bytes.get(offset..offset.checked_add(4)?)?;
    Some(u32::from_le_bytes([field[0], field[1], field[2], field[3]]))
}

struct Scan<'a, R> {
    reader: &'a mut R,
    file_size: u64,
    sector_size: usize,
    fat_sectors: Vec<u32>,
    cached_fat: Option<(u32, Vec<u8>)>,
}

impl<R: Read + Seek> Scan<'_, R> {
    fn physical_sector_count(&self) -> u64 {
        (self.file_size - 1) / self.sector_size as u64
    }

    /// Reads one whole sector, zero-filling a short final one; `None` when
    /// the sector starts at or past the end of the file.
    fn read_sector(&mut self, sector: u32) -> Result<Option<Vec<u8>>, OleError> {
        if sector >= MAXREGSECT || u64::from(sector) >= self.physical_sector_count() {
            return Ok(None);
        }
        let position = (u64::from(sector) + 1) * self.sector_size as u64;
        let available = usize::try_from(self.file_size - position)
            .map_or(self.sector_size, |left| left.min(self.sector_size));
        let mut data = Vec::new();
        data.try_reserve_exact(self.sector_size)
            .map_err(|source| OleError::allocation("root scan sector", source))?;
        data.resize(self.sector_size, 0);
        self.reader.seek(SeekFrom::Start(position))?;
        self.reader.read_exact(&mut data[..available])?;
        Ok(Some(data))
    }

    fn locate_fat_sectors(
        &mut self,
        header: &[u8; 512],
        limits: OleFileLimits,
    ) -> Result<(), OleError> {
        let declared = u64::from(header_u32(header, 0x2C));
        let budget = limits.max_allocation_table_bytes() / self.sector_size as u64;
        let wanted = declared.min(budget).min(self.physical_sector_count());
        let wanted = usize::try_from(wanted).unwrap_or(usize::MAX);
        self.fat_sectors
            .try_reserve_exact(wanted)
            .map_err(|source| OleError::allocation("root scan FAT sectors", source))?;
        for index in 0..HEADER_DIFAT_ENTRIES.min(wanted) {
            let sector = header_u32(header, HEADER_DIFAT_OFFSET + index * 4);
            if sector >= MAXREGSECT {
                return Ok(());
            }
            self.fat_sectors.push(sector);
        }
        let mut difat_sector = header_u32(header, 0x44);
        let mut difat_left = header_u32(header, 0x48);
        let entries_per_sector = self.sector_size / 4 - 1;
        while self.fat_sectors.len() < wanted && difat_left > 0 {
            let Some(data) = self.read_sector(difat_sector)? else {
                return Ok(());
            };
            for index in 0..entries_per_sector {
                let Some(sector) = le_u32(&data, index * 4) else {
                    return Ok(());
                };
                if sector >= MAXREGSECT || self.fat_sectors.len() == wanted {
                    return Ok(());
                }
                self.fat_sectors.push(sector);
            }
            let Some(next) = le_u32(&data, entries_per_sector * 4) else {
                return Ok(());
            };
            difat_sector = next;
            difat_left -= 1;
        }
        Ok(())
    }

    /// The FAT entry for `sector`, or `None` when no located FAT sector
    /// covers it.
    fn fat_entry(&mut self, sector: u32) -> Result<Option<u32>, OleError> {
        let entries_per_sector = self.sector_size / 4;
        let Ok(sector_index) = usize::try_from(sector) else {
            return Ok(None);
        };
        let Some(&fat_sector) = self.fat_sectors.get(sector_index / entries_per_sector) else {
            return Ok(None);
        };
        let cached = matches!(&self.cached_fat, Some((cached, _)) if *cached == fat_sector);
        if !cached {
            let Some(data) = self.read_sector(fat_sector)? else {
                return Ok(None);
            };
            self.cached_fat = Some((fat_sector, data));
        }
        Ok(self
            .cached_fat
            .as_ref()
            .and_then(|(_, data)| le_u32(data, (sector_index % entries_per_sector) * 4)))
    }

    fn directory_bytes(&mut self, start: u32, limits: OleFileLimits) -> Result<Vec<u8>, OleError> {
        let mut directory = Vec::new();
        // One bit per physical sector: every sector the chain can reach is
        // inside the file, so a revisit is found in constant time.
        let sector_count = usize::try_from(self.physical_sector_count())
            .map_err(|_error| OleError::InvalidFormat("Too many physical sectors".to_string()))?;
        let mut visited: Vec<u64> = Vec::new();
        visited
            .try_reserve_exact(sector_count.div_ceil(64))
            .map_err(|source| OleError::allocation("root scan directory chain", source))?;
        visited.resize(sector_count.div_ceil(64), 0);
        let mut sector = start;
        while (directory.len() as u64).saturating_add(self.sector_size as u64)
            <= limits.max_directory_bytes()
        {
            let Some(data) = self.read_sector(sector)? else {
                break;
            };
            // `read_sector` only returns sectors inside the file, which the
            // map covers.
            let Some((word, bit)) = usize::try_from(sector)
                .ok()
                .and_then(|index| Some((visited.get_mut(index / 64)?, 1u64 << (index % 64))))
            else {
                break;
            };
            if *word & bit != 0 {
                break;
            }
            *word |= bit;
            directory
                .try_reserve(data.len())
                .map_err(|source| OleError::allocation("root scan directory", source))?;
            directory.extend_from_slice(&data);
            match self.fat_entry(sector)? {
                Some(next) if next < MAXREGSECT => sector = next,
                _ => break,
            }
        }
        Ok(directory)
    }
}

/// Walks the root's sibling tree in `directory` and returns its stream
/// names in tree order.
fn root_stream_names(directory: &[u8]) -> Result<Vec<String>, OleError> {
    let entry_count = directory.len() / DIRENTRY_SIZE;
    let entry = |sid: u32| -> Option<&[u8]> {
        let start = usize::try_from(sid).ok()?.checked_mul(DIRENTRY_SIZE)?;
        directory.get(start..start.checked_add(DIRENTRY_SIZE)?)
    };
    let mut names = Vec::new();
    let Some(root) = entry(0) else {
        return Ok(names);
    };
    if root[66] != STGTY_ROOT {
        return Ok(names);
    }
    let mut visited = Vec::new();
    visited
        .try_reserve_exact(entry_count)
        .map_err(|source| OleError::allocation("root scan visited entries", source))?;
    visited.resize(entry_count, false);
    let mut pending: Vec<u32> = Vec::new();
    if let Some(child) = le_u32(root, 76) {
        pending.push(child);
    }
    while let Some(sid) = pending.pop() {
        if sid == NOSTREAM || sid == 0 {
            continue;
        }
        let Some(slot) = usize::try_from(sid)
            .ok()
            .and_then(|index| visited.get_mut(index))
        else {
            continue;
        };
        if *slot {
            continue;
        }
        *slot = true;
        let Some(data) = entry(sid) else {
            continue;
        };
        if data[66] == STGTY_STREAM
            && let Some(name) = entry_name(data)
        {
            names
                .try_reserve(1)
                .map_err(|source| OleError::allocation("root scan names", source))?;
            names.push(name);
        }
        // Each entry is visited once, so at most two links per entry wait.
        pending
            .try_reserve(2)
            .map_err(|source| OleError::allocation("root scan pending entries", source))?;
        for offset in [68, 72] {
            if let Some(sibling) = le_u32(data, offset) {
                pending.push(sibling);
            }
        }
    }
    Ok(names)
}

fn entry_name(entry: &[u8]) -> Option<String> {
    let length = usize::from(u16::from_le_bytes([entry[64], entry[65]]));
    if !(2..=64).contains(&length) || length % 2 != 0 {
        return None;
    }
    let units: Vec<u16> = entry[..length - 2]
        .chunks_exact(2)
        .map(|unit| u16::from_le_bytes([unit[0], unit[1]]))
        .collect();
    String::from_utf16(&units).ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::writer::OleWriter;
    use std::io::Cursor;

    fn compound_file(streams: &[&str]) -> Vec<u8> {
        let mut writer = OleWriter::new();
        for name in streams {
            writer.create_stream(&[name], b"payload").unwrap();
        }
        writer.create_stream(&["Storage", "Nested"], b"x").unwrap();
        let mut output = Cursor::new(Vec::new());
        writer.write_to(&mut output).unwrap();
        output.into_inner()
    }

    fn scan(bytes: Vec<u8>) -> Result<Vec<String>, OleError> {
        scan_root_stream_names(&mut Cursor::new(bytes), OleFileLimits::default())
    }

    #[test]
    fn lists_root_streams_only() {
        let mut names = scan(compound_file(&["WordDocument", "1Table"])).unwrap();
        names.sort();
        assert_eq!(names, ["1Table", "WordDocument"]);
    }

    #[test]
    fn scans_a_positional_source_in_place() {
        let bytes = compound_file(&["PowerPoint Document"]);
        let source: Arc<dyn ReadAt> = Arc::new(litchi_core::OwnedSource::new(bytes));
        assert_eq!(
            scan_root_stream_names_at(source, OleFileLimits::default()).unwrap(),
            ["PowerPoint Document"]
        );
    }

    #[test]
    fn stops_at_a_directory_chain_that_revisits_a_sector() {
        let mut bytes = compound_file(&["Workbook"]);
        // Link the directory's only sector to itself.
        let directory = u32::from_le_bytes(bytes[0x30..0x34].try_into().unwrap());
        let fat_sector = u32::from_le_bytes(bytes[0x4C..0x50].try_into().unwrap()) as usize;
        let link = (fat_sector + 1) * 512 + directory as usize * 4;
        bytes[link..link + 4].copy_from_slice(&directory.to_le_bytes());
        assert_eq!(scan(bytes).unwrap(), ["Workbook"]);
    }

    #[test]
    fn still_names_the_host_stream_when_the_container_fails_validation() {
        let mut bytes = compound_file(&["Workbook"]);
        // A MiniFAT count larger than its chain fails container validation
        // but leaves the directory intact.
        let count = u32::from_le_bytes(bytes[0x40..0x44].try_into().unwrap());
        bytes[0x40..0x44].copy_from_slice(&(count + 1).to_le_bytes());
        assert!(
            crate::OleFile::open(Cursor::new(bytes.clone()), OleFileLimits::default()).is_err()
        );
        assert_eq!(scan(bytes).unwrap(), ["Workbook"]);
    }

    #[test]
    fn stops_quietly_at_a_broken_directory_chain() {
        let mut bytes = compound_file(&["Workbook"]);
        bytes[0x30..0x34].copy_from_slice(&0xFFFF_FF00u32.to_le_bytes());
        assert!(scan(bytes).unwrap().is_empty());
    }

    #[test]
    fn rejects_non_compound_and_unsupported_sources() {
        assert!(matches!(scan(vec![0; 1024]), Err(OleError::NotOleFile)));
        let mut bytes = compound_file(&["Workbook"]);
        bytes[0x1A] = 7;
        assert!(matches!(scan(bytes), Err(OleError::InvalidFormat(_))));
        let bytes = compound_file(&["Workbook"]);
        let limits = OleFileLimits::new(512).unwrap();
        assert!(matches!(
            scan_root_stream_names(&mut Cursor::new(bytes), limits),
            Err(OleError::LimitExceeded { .. })
        ));
    }
}
