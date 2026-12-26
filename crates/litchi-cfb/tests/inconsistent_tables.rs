//! Allocation tables, directory links, stream sizes and header fields that
//! disagree with the rest of a compound file. Each test edits one field of a
//! file produced by the writer and pins the reader's answer.

#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "focused reader tests use panic-on-failure assertions"
)]

use litchi_cfb::{OleError, OleFile, OleFileLimits, writer::OleWriter};
use std::io::Cursor;

const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
const FREESECT: u32 = 0xFFFF_FFFF;
const FATSECT: u32 = 0xFFFF_FFFD;

const BIG: usize = 9000;
const OTHER: usize = 5000;
const TINY: usize = 200;

fn u32_at(bytes: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap())
}

fn put32(bytes: &mut [u8], offset: usize, value: u32) {
    bytes[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
}

/// A file with `sector_size`-byte sectors, two regular streams, two mini
/// streams and enough entries for a two-sector directory at 512 bytes.
fn file(sector_size: usize) -> Vec<u8> {
    let mut writer = OleWriter::with_sector_size(sector_size).unwrap();
    writer.create_stream(&["Big"], &vec![b'b'; BIG]).unwrap();
    writer
        .create_stream(&["Other"], &vec![b'o'; OTHER])
        .unwrap();
    writer.create_stream(&["Small"], &[b's'; 100]).unwrap();
    writer.create_stream(&["Tiny"], &[b't'; TINY]).unwrap();
    writer.create_stream(&["Extra"], b"extra").unwrap();
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

/// Sector size from the header's sector shift.
fn sector_size(bytes: &[u8]) -> usize {
    1 << u16::from_le_bytes([bytes[0x1E], bytes[0x1F]])
}

/// Byte offset of FAT entry `sector`; the test files have one FAT sector.
fn fat(bytes: &[u8], sector: u32) -> usize {
    (u32_at(bytes, 0x4C) as usize + 1) * sector_size(bytes) + sector as usize * 4
}

fn chain(bytes: &[u8], start: u32) -> Vec<u32> {
    let mut chain = Vec::new();
    let mut sector = start;
    while sector < 0xFFFF_FFFA && chain.len() < 4096 {
        chain.push(sector);
        sector = u32_at(bytes, fat(bytes, sector));
    }
    chain
}

/// Byte offset of directory entry `sid`.
fn entry(bytes: &[u8], sid: usize) -> usize {
    let size = sector_size(bytes);
    let per_sector = size / 128;
    let sectors = chain(bytes, u32_at(bytes, 0x30));
    (sectors[sid / per_sector] as usize + 1) * size + sid % per_sector * 128
}

fn sid(bytes: &[u8], name: &str) -> usize {
    let wide: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
    (0..8)
        .find(|&sid| {
            let at = entry(bytes, sid);
            bytes[at..at + wide.len()] == wide[..]
        })
        .unwrap()
}

fn start(bytes: &[u8], name: &str) -> u32 {
    u32_at(bytes, entry(bytes, sid(bytes, name)) + 116)
}

/// Byte offset of MiniFAT entry `sector`; the test files have one MiniFAT sector.
fn minifat(bytes: &[u8], sector: u32) -> usize {
    (u32_at(bytes, 0x3C) as usize + 1) * sector_size(bytes) + sector as usize * 4
}

fn mini_chain(bytes: &[u8], start: u32) -> Vec<u32> {
    let mut chain = Vec::new();
    let mut sector = start;
    while sector < 0xFFFF_FFFA && chain.len() < 128 {
        chain.push(sector);
        sector = u32_at(bytes, minifat(bytes, sector));
    }
    chain
}

fn open(bytes: &[u8]) -> Result<OleFile<Cursor<&[u8]>>, OleError> {
    OleFile::open(Cursor::new(bytes), OleFileLimits::default())
}

fn read(bytes: &[u8], name: &str) -> Result<Vec<u8>, OleError> {
    open(bytes)?.open_stream(&[name])
}

struct Layout {
    bytes: Vec<u8>,
    physical: u32,
    big: Vec<u32>,
    other: Vec<u32>,
    tiny: Vec<u32>,
    directory: Vec<u32>,
}

fn layout() -> Layout {
    layout_with(512)
}

fn layout_with(size: usize) -> Layout {
    let bytes = file(size);
    let layout = Layout {
        physical: (bytes.len() / size - 1) as u32,
        big: chain(&bytes, start(&bytes, "Big")),
        other: chain(&bytes, start(&bytes, "Other")),
        tiny: mini_chain(&bytes, start(&bytes, "Tiny")),
        directory: chain(&bytes, u32_at(&bytes, 0x30)),
        bytes,
    };
    assert_eq!(layout.big.len(), BIG.div_ceil(size));
    assert_eq!(layout.tiny.len(), TINY.div_ceil(64));
    assert!(layout.directory.len() >= if size == 512 { 2 } else { 1 });
    layout
}

fn corrupt(error: Result<impl std::fmt::Debug, OleError>, expected: &str) {
    match error {
        Err(OleError::CorruptedFile(message)) if message.contains(expected) => {},
        other => panic!("expected a corrupted-file error containing {expected:?}, got {other:?}"),
    }
}

fn invalid(error: Result<impl std::fmt::Debug, OleError>, expected: &str) {
    match error {
        Err(OleError::InvalidFormat(message)) if message.contains(expected) => {},
        other => panic!("expected an invalid-format error containing {expected:?}, got {other:?}"),
    }
}

fn set_fat(bytes: &mut [u8], sector: u32, value: u32) {
    let at = fat(bytes, sector);
    put32(bytes, at, value);
}

fn set_minifat(bytes: &mut [u8], sector: u32, value: u32) {
    let at = minifat(bytes, sector);
    put32(bytes, at, value);
}

fn set_entry(bytes: &mut [u8], name: &str, field: usize, value: u32) {
    let at = entry(bytes, sid(bytes, name)) + field;
    put32(bytes, at, value);
}

fn others_read(bytes: &[u8]) {
    assert_eq!(read(bytes, "Other").unwrap().len(), OTHER);
    assert_eq!(read(bytes, "Tiny").unwrap().len(), TINY);
}

#[test]
fn directory_limit_returns_the_reader_after_the_fat_read() {
    let bytes = file(512);
    let fat_sector = u32_at(&bytes, 0x4C);
    let limits = OleFileLimits::default()
        .with_max_directory_bytes(512)
        .unwrap();
    let failure = OleFile::open_keeping_reader(Cursor::new(&bytes), limits).unwrap_err();
    let (error, reader) = failure.into_parts();
    assert!(matches!(
        error,
        OleError::LimitExceeded {
            resource: "directory bytes",
            observed: 1024,
            maximum: 512,
        }
    ));
    assert_eq!(reader.position(), (u64::from(fat_sector) + 2) * 512);

    let mut parsed = OleFile::open_keeping_reader(reader, OleFileLimits::default()).unwrap();
    assert_eq!(parsed.open_stream(&["big"]).unwrap(), vec![b'b'; BIG]);
    assert_eq!(parsed.open_stream(&["Small"]).unwrap(), vec![b's'; 100]);
    assert!(std::ptr::eq(*parsed.get_ref().get_ref(), &bytes));
}

#[test]
fn a_chain_that_returns_to_its_own_first_sector_is_unreadable() {
    let Layout { mut bytes, big, .. } = layout();
    set_fat(&mut bytes, big[0], big[0]);
    corrupt(read(&bytes, "Big"), "revisits a sector");
    others_read(&bytes);
}

#[test]
fn links_after_the_declared_length_do_not_change_the_stream() {
    // A loop, a join into another chain and a mini loop, each placed after
    // the sector that completes the declared size, are never followed.
    let Layout {
        bytes: base,
        big,
        other,
        tiny,
        ..
    } = layout();
    let edits: [&dyn Fn(&mut Vec<u8>); 3] = [
        &|b| set_fat(b, *big.last().unwrap(), big[0]),
        &|b| set_fat(b, *big.last().unwrap(), other[0]),
        &|b| set_minifat(b, *tiny.last().unwrap(), tiny[0]),
    ];
    for edit in edits {
        let mut bytes = base.clone();
        edit(&mut bytes);
        assert_eq!(read(&bytes, "Big").unwrap(), vec![b'b'; BIG]);
        others_read(&bytes);
    }
}

#[test]
fn a_chain_ending_before_the_declared_size_is_refused_at_open() {
    for size in [512, 4096] {
        let Layout { mut bytes, big, .. } = layout_with(size);
        set_fat(&mut bytes, big[1], ENDOFCHAIN);
        corrupt(
            open(&bytes),
            "regular stream chain ends before its declared length",
        );

        let Layout { mut bytes, .. } = layout_with(size);
        set_entry(&mut bytes, "Big", 120, (BIG + 4 * size) as u32);
        corrupt(
            open(&bytes),
            "regular stream chain ends before its declared length",
        );
    }
}

#[test]
fn chain_links_to_free_reserved_or_unbacked_sectors_are_refused_at_open() {
    let Layout {
        bytes: base,
        big,
        physical,
        ..
    } = layout();
    for (value, marker) in [
        (FREESECT, "0xFFFFFFFF"),
        (FATSECT, "0xFFFFFFFD"),
        // Sector beyond the file whose FAT entry is free.
        (physical + 10, "0xFFFFFFFF"),
    ] {
        let mut bytes = base.clone();
        set_fat(&mut bytes, big[3], value);
        corrupt(
            open(&bytes),
            &format!("Invalid sector marker {marker} in regular stream chain"),
        );
    }
    let mut bytes = base.clone();
    set_entry(&mut bytes, "Big", 116, physical + 3);
    corrupt(open(&bytes), "in regular stream chain");
}

#[test]
fn a_chain_link_past_the_allocation_table_leaves_the_stream_unreadable() {
    let Layout { mut bytes, big, .. } = layout();
    set_fat(&mut bytes, big[3], 1000);
    corrupt(read(&bytes, "Big"), "names a sector outside the file");
    others_read(&bytes);
}

#[test]
fn mini_chains_ending_early_or_leaving_the_table_are_refused_at_open() {
    let Layout {
        bytes: base, tiny, ..
    } = layout();
    let mut bytes = base.clone();
    set_minifat(&mut bytes, tiny[1], ENDOFCHAIN);
    corrupt(
        open(&bytes),
        "mini stream chain ends before its declared length",
    );
    let mut bytes = base;
    set_minifat(&mut bytes, tiny[1], 120);
    corrupt(open(&bytes), "in mini stream chain");
}

#[test]
fn a_looping_directory_chain_is_refused_at_open() {
    let Layout {
        mut bytes,
        directory,
        ..
    } = layout();
    set_fat(&mut bytes, *directory.last().unwrap(), directory[0]);
    corrupt(open(&bytes), "Cycle detected in directory chain");
}

#[test]
fn a_size_across_the_mini_stream_cutoff_makes_sectors_shared() {
    let Layout { mut bytes, .. } = layout();
    set_entry(&mut bytes, "Tiny", 120, 4096 + TINY as u32);
    corrupt(open(&bytes), "is claimed by both");

    let Layout { mut bytes, .. } = layout();
    set_entry(&mut bytes, "Big", 120, 100);
    corrupt(open(&bytes), "is claimed by multiple streams");
}

#[test]
fn a_size_larger_than_the_allocation_table_is_refused_at_open() {
    for size in [512, 4096] {
        let Layout { mut bytes, .. } = layout_with(size);
        set_entry(&mut bytes, "Big", 120, 0xFFFF_FF00);
        corrupt(
            open(&bytes),
            "regular stream chain length exceeds its allocation table",
        );
    }
    // Version-4 files carry a 64-bit size; its high dword alone is enough.
    let Layout { mut bytes, .. } = layout_with(4096);
    set_entry(&mut bytes, "Big", 124, 1);
    corrupt(
        open(&bytes),
        "regular stream chain length exceeds its allocation table",
    );
}

#[test]
fn a_stream_child_link_is_ignored_and_a_sibling_link_to_the_root_is_refused() {
    let Layout { bytes: base, .. } = layout();
    let mut bytes = base.clone();
    let big = sid(&bytes, "Big") as u32;
    set_entry(&mut bytes, "Big", 76, big);
    assert_eq!(read(&bytes, "Big").unwrap().len(), BIG);
    let mut bytes = base;
    set_entry(&mut bytes, "Big", 68, 0);
    corrupt(open(&bytes), "repeated SID 0");
}

#[test]
fn header_counts_and_starts_that_disagree_with_the_tables_are_refused() {
    let Layout {
        bytes: base,
        physical,
        ..
    } = layout();
    let cases: [(&dyn Fn(&mut Vec<u8>), &str); 4] = [
        (&|b| b.truncate(b.len() - 1024), "is outside the file"),
        (
            &|b| {
                let count = u32_at(b, 0x2C) + 1;
                put32(b, 0x2C, count)
            },
            "FAT sector list ends before its declared count",
        ),
        (
            &|b| put32(b, 0x40, 0),
            "mini stream chain length exceeds its allocation table",
        ),
        (
            &|b| put32(b, 0x3C, physical + 4),
            "MiniFAT chain exceeds its declared length",
        ),
    ];
    for (edit, expected) in cases {
        let mut bytes = base.clone();
        edit(&mut bytes);
        corrupt(open(&bytes), expected);
    }
    let cases: [(&dyn Fn(&mut Vec<u8>), &str); 3] = [
        (
            &|b| b[0x1E] = 12,
            "Invalid sector shift 12 for CFB version 3",
        ),
        (&|b| put32(b, 0x38, 64), "Invalid mini stream cutoff 64"),
        (
            &|b| put32(b, 0x30, ENDOFCHAIN),
            "Directory starts at an invalid sector",
        ),
    ];
    for (edit, expected) in cases {
        let mut bytes = base.clone();
        edit(&mut bytes);
        invalid(open(&bytes), expected);
    }
}
