//! Rewrites a consistent compound file so that its allocation tables,
//! directory tree, stream sizes and header disagree in controlled ways.
//!
//! [`Compound::parse`] decodes the tables of a file produced by the writer.
//! Each [`Defect`] edits the decoded model, and [`Compound::encode`] writes
//! the tables back into their original sectors, so a file with no defects is
//! byte-for-byte the writer's output.

#![allow(dead_code)]

use libfuzzer_sys::arbitrary::{Result, Unstructured};

pub const FREESECT: u32 = 0xFFFF_FFFF;
pub const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
pub const FATSECT: u32 = 0xFFFF_FFFD;
pub const DIFSECT: u32 = 0xFFFF_FFFC;
pub const NOSTREAM: u32 = 0xFFFF_FFFF;
const ENTRY: usize = 128;

fn u16_at(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

fn u32_at(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn put32(bytes: &mut [u8], at: usize, value: u32) {
    bytes[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

/// A stream as described by its directory entry.
#[derive(Clone, Copy, Debug)]
pub struct Stream {
    pub entry: usize,
    pub start: u32,
    pub size: u64,
    pub mini: bool,
}

#[derive(Clone, Debug)]
pub struct Compound {
    pub bytes: Vec<u8>,
    pub sector_size: usize,
    pub fat_sectors: Vec<u32>,
    pub fat: Vec<u32>,
    pub minifat_sectors: Vec<u32>,
    pub minifat: Vec<u32>,
    pub directory_sectors: Vec<u32>,
    pub entries: usize,
    pub cutoff: u64,
}

impl Compound {
    /// Decodes the tables of a consistent compound file.
    pub fn parse(bytes: Vec<u8>) -> Option<Self> {
        if bytes.len() < 512 {
            return None;
        }
        let sector_size = 1usize << u16_at(&bytes, 0x1e);
        let length = bytes.len();
        let sector = move |id: u32| {
            let start = (id as usize + 1) * sector_size;
            (start + sector_size <= length).then_some(start)
        };
        let mut fat_sectors: Vec<u32> = (0..109)
            .map(|i| u32_at(&bytes, 0x4c + 4 * i))
            .filter(|&id| id < DIFSECT)
            .collect();
        let mut difat = u32_at(&bytes, 0x44);
        let mut guard = 0;
        while difat < DIFSECT && guard < 64 {
            let start = sector(difat)?;
            let per = sector_size / 4 - 1;
            fat_sectors.extend(
                (0..per)
                    .map(|i| u32_at(&bytes, start + 4 * i))
                    .filter(|&id| id < DIFSECT),
            );
            difat = u32_at(&bytes, start + 4 * per);
            guard += 1;
        }
        let mut fat = Vec::new();
        for &id in &fat_sectors {
            let start = sector(id)?;
            fat.extend((0..sector_size / 4).map(|i| u32_at(&bytes, start + 4 * i)));
        }
        let mut compound = Self {
            sector_size,
            fat_sectors,
            fat,
            minifat_sectors: Vec::new(),
            minifat: Vec::new(),
            directory_sectors: Vec::new(),
            entries: 0,
            cutoff: u64::from(u32_at(&bytes, 0x38)),
            bytes,
        };
        compound.directory_sectors = compound.chain(u32_at(&compound.bytes, 0x30));
        compound.entries = compound.directory_sectors.len() * sector_size / ENTRY;
        compound.minifat_sectors = compound.chain(u32_at(&compound.bytes, 0x3c));
        for &id in &compound.minifat_sectors {
            let start = sector(id)?;
            compound
                .minifat
                .extend((0..sector_size / 4).map(|i| u32_at(&compound.bytes, start + 4 * i)));
        }
        Some(compound)
    }

    /// Follows a FAT chain, stopping at the first repeated or invalid sector.
    pub fn chain(&self, start: u32) -> Vec<u32> {
        follow(&self.fat, start)
    }

    pub fn mini_chain(&self, start: u32) -> Vec<u32> {
        follow(&self.minifat, start)
    }

    fn entry_offset(&self, entry: usize) -> Option<usize> {
        let sector = *self
            .directory_sectors
            .get(entry * ENTRY / self.sector_size)?;
        let at = (sector as usize + 1) * self.sector_size + entry * ENTRY % self.sector_size;
        (at + ENTRY <= self.bytes.len()).then_some(at)
    }

    pub fn entry_type(&self, entry: usize) -> Option<u8> {
        Some(self.bytes[self.entry_offset(entry)? + 66])
    }

    pub fn streams(&self) -> Vec<Stream> {
        (0..self.entries)
            .filter_map(|entry| {
                let at = self.entry_offset(entry)?;
                let kind = self.bytes[at + 66];
                if kind != 2 && kind != 5 {
                    return None;
                }
                let size = u64::from(u32_at(&self.bytes, at + 120))
                    | if self.sector_size == 4096 {
                        u64::from(u32_at(&self.bytes, at + 124)) << 32
                    } else {
                        0
                    };
                Some(Stream {
                    entry,
                    start: u32_at(&self.bytes, at + 116),
                    size,
                    mini: kind == 2 && size < self.cutoff,
                })
            })
            .collect()
    }

    fn set_field(&mut self, entry: usize, field: usize, value: u32) {
        if let Some(at) = self.entry_offset(entry) {
            put32(&mut self.bytes, at + field, value);
        }
    }

    pub fn physical_sectors(&self) -> u32 {
        (self.bytes.len() / self.sector_size).saturating_sub(1) as u32
    }

    /// Writes the decoded tables back into their sectors.
    pub fn encode(&self) -> Vec<u8> {
        let mut bytes = self.bytes.clone();
        let per = self.sector_size / 4;
        for (index, &id) in self.fat_sectors.iter().enumerate() {
            let start = (id as usize + 1) * self.sector_size;
            if start + self.sector_size > bytes.len() {
                continue;
            }
            for i in 0..per {
                if let Some(&value) = self.fat.get(index * per + i) {
                    put32(&mut bytes, start + 4 * i, value);
                }
            }
        }
        for (index, &id) in self.minifat_sectors.iter().enumerate() {
            let start = (id as usize + 1) * self.sector_size;
            if start + self.sector_size > bytes.len() {
                continue;
            }
            for i in 0..per {
                if let Some(&value) = self.minifat.get(index * per + i) {
                    put32(&mut bytes, start + 4 * i, value);
                }
            }
        }
        bytes
    }
}

fn follow(table: &[u32], start: u32) -> Vec<u32> {
    let mut chain = Vec::new();
    let mut current = start;
    while (current as usize) < table.len() && !chain.contains(&current) && chain.len() < table.len()
    {
        chain.push(current);
        current = table[current as usize];
    }
    chain
}

/// Value written into a directory link field.
#[derive(Clone, Copy, Debug)]
pub enum Link {
    Itself,
    Root,
    Existing(u8),
    Count,
    PastCount(u8),
    Reserved(u8),
}

#[derive(Clone, Copy, Debug)]
pub enum Defect {
    /// The last sector of a stream's chain points back into the chain.
    FatRevisit {
        stream: u8,
        to: u8,
    },
    /// A chain ends before the stream size is covered.
    FatEndEarly {
        stream: u8,
        at: u8,
    },
    /// A chain points past the last physical sector.
    FatPastEnd {
        stream: u8,
        at: u8,
        beyond: u16,
    },
    /// A chain entry is free or a reserved marker.
    FatMarker {
        stream: u8,
        at: u8,
        marker: u32,
    },
    /// One stream's chain joins another's.
    FatCross {
        from: u8,
        into: u8,
    },
    /// The same defects on the mini allocation table.
    MiniRevisit {
        stream: u8,
        to: u8,
    },
    MiniEndEarly {
        stream: u8,
        at: u8,
    },
    MiniPastEnd {
        stream: u8,
        at: u8,
        beyond: u16,
    },
    /// The directory chain loops back to its first sector.
    DirectoryRevisit,
    /// A left, right or child link names a repeated or invalid entry.
    Link {
        entry: u8,
        field: u8,
        link: Link,
    },
    /// A stream size disagrees with its chain.
    Size {
        stream: u8,
        size: SizeChange,
    },
    /// An entry changes type.
    Kind {
        entry: u8,
        kind: u8,
    },
    /// A stream starts at a different sector.
    Start {
        stream: u8,
        start: Start,
    },
    /// A header field changes.
    Header {
        field: HeaderField,
    },
    /// The file loses its last sectors.
    Truncate {
        sectors: u8,
    },
    /// Unreferenced sectors are appended.
    Append {
        sectors: u8,
    },
}

#[derive(Clone, Copy, Debug)]
pub enum SizeChange {
    Grow(u8),
    Shrink(u8),
    /// Move the stream across the mini-stream cutoff.
    AcrossCutoff,
    Huge,
}

#[derive(Clone, Copy, Debug)]
pub enum Start {
    PastEnd(u16),
    EndOfChain,
    Free,
    OtherStream(u8),
}

#[derive(Clone, Copy, Debug)]
pub enum HeaderField {
    FatCount(i8),
    MiniFatCount(i8),
    DifatCount(i8),
    FirstMiniFat(Start),
    FirstDirectory(Start),
    FirstDifat(Start),
    MiniCutoff(u32),
    SectorShift(u16),
    MiniShift(u16),
    Version(u16),
    DifatRepeat,
    DifatPastEnd(u16),
    DirectoryCount(u32),
}

fn start(u: &mut Unstructured<'_>) -> Result<Start> {
    Ok(match u.int_in_range(0..=3)? {
        0 => Start::PastEnd(u.arbitrary()?),
        1 => Start::EndOfChain,
        2 => Start::Free,
        _ => Start::OtherStream(u.arbitrary()?),
    })
}

fn defect(u: &mut Unstructured<'_>) -> Result<Defect> {
    Ok(match u.int_in_range(0..=15)? {
        0 => Defect::FatRevisit {
            stream: u.arbitrary()?,
            to: u.arbitrary()?,
        },
        1 => Defect::FatEndEarly {
            stream: u.arbitrary()?,
            at: u.arbitrary()?,
        },
        2 => Defect::FatPastEnd {
            stream: u.arbitrary()?,
            at: u.arbitrary()?,
            beyond: u.arbitrary()?,
        },
        3 => Defect::FatMarker {
            stream: u.arbitrary()?,
            at: u.arbitrary()?,
            marker: *u.choose(&[FREESECT, FATSECT, DIFSECT, 0xFFFF_FFFB, 0xFFFF_FFFA])?,
        },
        4 => Defect::FatCross {
            from: u.arbitrary()?,
            into: u.arbitrary()?,
        },
        5 => Defect::MiniRevisit {
            stream: u.arbitrary()?,
            to: u.arbitrary()?,
        },
        6 => Defect::MiniEndEarly {
            stream: u.arbitrary()?,
            at: u.arbitrary()?,
        },
        7 => Defect::MiniPastEnd {
            stream: u.arbitrary()?,
            at: u.arbitrary()?,
            beyond: u.arbitrary()?,
        },
        8 => Defect::DirectoryRevisit,
        9 => Defect::Link {
            entry: u.arbitrary()?,
            field: u.int_in_range(0..=2)?,
            link: match u.int_in_range(0..=5)? {
                0 => Link::Itself,
                1 => Link::Root,
                2 => Link::Existing(u.arbitrary()?),
                3 => Link::Count,
                4 => Link::PastCount(u.arbitrary()?),
                _ => Link::Reserved(u.int_in_range(0..=14)?),
            },
        },
        10 => Defect::Size {
            stream: u.arbitrary()?,
            size: match u.int_in_range(0..=3)? {
                0 => SizeChange::Grow(u.arbitrary()?),
                1 => SizeChange::Shrink(u.arbitrary()?),
                2 => SizeChange::AcrossCutoff,
                _ => SizeChange::Huge,
            },
        },
        11 => Defect::Kind {
            entry: u.arbitrary()?,
            kind: u.int_in_range(0..=6)?,
        },
        12 => Defect::Start {
            stream: u.arbitrary()?,
            start: start(u)?,
        },
        13 => Defect::Header {
            field: match u.int_in_range(0..=12)? {
                0 => HeaderField::FatCount(u.int_in_range(-2..=2)?),
                1 => HeaderField::MiniFatCount(u.int_in_range(-2..=2)?),
                2 => HeaderField::DifatCount(u.int_in_range(-1..=2)?),
                3 => HeaderField::FirstMiniFat(start(u)?),
                4 => HeaderField::FirstDirectory(start(u)?),
                5 => HeaderField::FirstDifat(start(u)?),
                6 => {
                    HeaderField::MiniCutoff(*u.choose(&[0, 1, 64, 4095, 4097, 65536, u32::MAX])?)
                },
                7 => HeaderField::SectorShift(*u.choose(&[7, 9, 12, 16])?),
                8 => HeaderField::MiniShift(*u.choose(&[0, 5, 7, 9, 12])?),
                9 => HeaderField::Version(*u.choose(&[2, 3, 4, 5])?),
                10 => HeaderField::DifatRepeat,
                11 => HeaderField::DifatPastEnd(u.arbitrary()?),
                _ => HeaderField::DirectoryCount(*u.choose(&[0, 1, 2, 0xFFFF, u32::MAX])?),
            },
        },
        14 => Defect::Truncate {
            sectors: u.int_in_range(1..=4)?,
        },
        _ => Defect::Append {
            sectors: u.int_in_range(1..=4)?,
        },
    })
}

/// Chooses up to `max` defects.
pub fn defects(u: &mut Unstructured<'_>, max: usize) -> Result<Vec<Defect>> {
    let count = u.int_in_range(0..=max)?;
    (0..count).map(|_| defect(u)).collect()
}

fn pick<T: Copy>(items: &[T], index: u8) -> Option<T> {
    (!items.is_empty()).then(|| items[usize::from(index) % items.len()])
}

impl Compound {
    fn start_value(&self, start: Start) -> u32 {
        match start {
            Start::PastEnd(beyond) => self.physical_sectors().wrapping_add(u32::from(beyond)),
            Start::EndOfChain => ENDOFCHAIN,
            Start::Free => FREESECT,
            Start::OtherStream(index) => pick(&self.streams(), index).map_or(0, |s| s.start),
        }
    }

    fn regular(&self) -> Vec<Stream> {
        self.streams().into_iter().filter(|s| !s.mini).collect()
    }

    fn mini(&self) -> Vec<Stream> {
        self.streams().into_iter().filter(|s| s.mini).collect()
    }

    /// Applies one defect to the model.
    pub fn apply(&mut self, defect: Defect) {
        let physical = self.physical_sectors();
        match defect {
            Defect::FatRevisit { stream, to } => {
                if let Some(s) = pick(&self.regular(), stream) {
                    let chain = self.chain(s.start);
                    if let (Some(&last), Some(target)) = (chain.last(), pick(&chain, to)) {
                        self.fat[last as usize] = target;
                    }
                }
            },
            Defect::FatEndEarly { stream, at } => {
                if let Some(s) = pick(&self.regular(), stream) {
                    if let Some(sector) = pick(&self.chain(s.start), at) {
                        self.fat[sector as usize] = ENDOFCHAIN;
                    }
                }
            },
            Defect::FatPastEnd { stream, at, beyond } => {
                if let Some(s) = pick(&self.regular(), stream) {
                    if let Some(sector) = pick(&self.chain(s.start), at) {
                        self.fat[sector as usize] = physical.wrapping_add(u32::from(beyond));
                    }
                }
            },
            Defect::FatMarker { stream, at, marker } => {
                if let Some(s) = pick(&self.regular(), stream) {
                    if let Some(sector) = pick(&self.chain(s.start), at) {
                        self.fat[sector as usize] = marker;
                    }
                }
            },
            Defect::FatCross { from, into } => {
                let regular = self.regular();
                if let (Some(a), Some(b)) = (pick(&regular, from), pick(&regular, into)) {
                    if let Some(&last) = self.chain(a.start).last() {
                        self.fat[last as usize] = b.start;
                    }
                }
            },
            Defect::MiniRevisit { stream, to } => {
                if let Some(s) = pick(&self.mini(), stream) {
                    let chain = self.mini_chain(s.start);
                    if let (Some(&last), Some(target)) = (chain.last(), pick(&chain, to)) {
                        self.minifat[last as usize] = target;
                    }
                }
            },
            Defect::MiniEndEarly { stream, at } => {
                if let Some(s) = pick(&self.mini(), stream) {
                    if let Some(sector) = pick(&self.mini_chain(s.start), at) {
                        self.minifat[sector as usize] = ENDOFCHAIN;
                    }
                }
            },
            Defect::MiniPastEnd { stream, at, beyond } => {
                if let Some(s) = pick(&self.mini(), stream) {
                    if let Some(sector) = pick(&self.mini_chain(s.start), at) {
                        self.minifat[sector as usize] =
                            (self.minifat.len() as u32).wrapping_add(u32::from(beyond));
                    }
                }
            },
            Defect::DirectoryRevisit => {
                if let (Some(&first), Some(&last)) = (
                    self.directory_sectors.first(),
                    self.directory_sectors.last(),
                ) {
                    self.fat[last as usize] = first;
                }
            },
            Defect::Link { entry, field, link } => {
                let entry = usize::from(entry) % self.entries.max(1);
                let value = match link {
                    Link::Itself => entry as u32,
                    Link::Root => 0,
                    Link::Existing(other) => u32::from(other) % self.entries.max(1) as u32,
                    Link::Count => self.entries as u32,
                    Link::PastCount(extra) => {
                        (self.entries as u32).wrapping_add(1 + u32::from(extra))
                    },
                    Link::Reserved(offset) => 0xFFFF_FFF0 + u32::from(offset),
                };
                self.set_field(entry, 68 + 4 * usize::from(field), value);
            },
            Defect::Size { stream, size } => {
                if let Some(s) = pick(&self.streams(), stream) {
                    let sector = self.sector_size as u64;
                    let new = match size {
                        SizeChange::Grow(n) => s.size.saturating_add((u64::from(n) + 1) * sector),
                        SizeChange::Shrink(n) => s.size.saturating_sub(u64::from(n) + 1),
                        SizeChange::AcrossCutoff if s.size < self.cutoff => {
                            self.cutoff.saturating_add(s.size)
                        },
                        SizeChange::AcrossCutoff => s.size % self.cutoff,
                        SizeChange::Huge => u64::MAX - sector,
                    };
                    self.set_field(s.entry, 120, new as u32);
                    self.set_field(s.entry, 124, (new >> 32) as u32);
                }
            },
            Defect::Kind { entry, kind } => {
                let entry = usize::from(entry) % self.entries.max(1);
                if let Some(at) = self.entry_offset(entry) {
                    self.bytes[at + 66] = kind;
                }
            },
            Defect::Start { stream, start } => {
                if let Some(s) = pick(&self.streams(), stream) {
                    let value = self.start_value(start);
                    self.set_field(s.entry, 116, value);
                }
            },
            Defect::Header { field } => self.header(field),
            Defect::Truncate { sectors } => {
                let keep = self
                    .bytes
                    .len()
                    .saturating_sub(usize::from(sectors) * self.sector_size)
                    .max(512);
                self.bytes.truncate(keep);
            },
            Defect::Append { sectors } => {
                let extra = usize::from(sectors) * self.sector_size;
                self.bytes.resize(self.bytes.len() + extra, 0xA5);
            },
        }
    }

    fn header(&mut self, field: HeaderField) {
        let adjust = |bytes: &mut Vec<u8>, at: usize, delta: i8| {
            let value = u32_at(bytes, at).saturating_add_signed(delta.into());
            put32(bytes, at, value);
        };
        match field {
            HeaderField::FatCount(delta) => adjust(&mut self.bytes, 0x2c, delta),
            HeaderField::MiniFatCount(delta) => adjust(&mut self.bytes, 0x40, delta),
            HeaderField::DifatCount(delta) => adjust(&mut self.bytes, 0x48, delta),
            HeaderField::FirstMiniFat(start) => {
                let value = self.start_value(start);
                put32(&mut self.bytes, 0x3c, value);
            },
            HeaderField::FirstDirectory(start) => {
                let value = self.start_value(start);
                put32(&mut self.bytes, 0x30, value);
            },
            HeaderField::FirstDifat(start) => {
                let value = self.start_value(start);
                put32(&mut self.bytes, 0x44, value);
            },
            HeaderField::MiniCutoff(value) => put32(&mut self.bytes, 0x38, value),
            HeaderField::SectorShift(shift) => {
                self.bytes[0x1e..0x20].copy_from_slice(&shift.to_le_bytes());
            },
            HeaderField::MiniShift(shift) => {
                self.bytes[0x20..0x22].copy_from_slice(&shift.to_le_bytes());
            },
            HeaderField::Version(version) => {
                self.bytes[0x1a..0x1c].copy_from_slice(&version.to_le_bytes());
            },
            HeaderField::DifatRepeat => {
                let first = u32_at(&self.bytes, 0x4c);
                put32(&mut self.bytes, 0x50, first);
            },
            HeaderField::DifatPastEnd(beyond) => {
                let value = self.physical_sectors().wrapping_add(u32::from(beyond));
                let count = self.fat_sectors.len().clamp(1, 109);
                put32(&mut self.bytes, 0x4c + 4 * (count - 1), value);
            },
            HeaderField::DirectoryCount(value) => put32(&mut self.bytes, 0x28, value),
        }
    }

    /// Bytes of the decoded allocation tables, as the reader accounts them.
    pub fn allocation_table_bytes(&self) -> u64 {
        let count = u64::from(u32_at(&self.bytes, 0x2c))
            + u64::from(u32_at(&self.bytes, 0x40))
            + u64::from(u32_at(&self.bytes, 0x48));
        count * (self.sector_size as u64 + 4)
    }
}
