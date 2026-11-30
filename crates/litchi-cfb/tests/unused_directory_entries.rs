//! Fresh output pads its directory with unused entries that follow
//! [MS-CFB] 2.6.3: all zeroes except the left sibling, right sibling and
//! child IDs, which are `NOSTREAM`.

#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "focused writer tests use panic-on-failure assertions"
)]

use litchi_cfb::writer::{OleWriter, SequentialOleWriter};
use std::io::Cursor;

fn u32_at(bytes: &[u8], offset: usize) -> u32 {
    u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap())
}

/// Every 128-byte directory entry of a version-3 image with one FAT sector.
fn directory_entries(bytes: &[u8]) -> Vec<&[u8]> {
    let fat_sector = u32_at(bytes, 0x4C) as usize;
    let fat = |sector: u32| u32_at(bytes, (fat_sector + 1) * 512 + sector as usize * 4);
    let mut sector = u32_at(bytes, 0x30);
    let mut entries = Vec::new();
    while sector < 0xFFFF_FFFA {
        let start = (sector as usize + 1) * 512;
        entries.extend(bytes[start..start + 512].chunks_exact(128));
        sector = fat(sector);
    }
    entries
}

fn assert_unused_entries_conform(bytes: &[u8]) -> usize {
    let mut unused = 0;
    for (sid, entry) in directory_entries(bytes).into_iter().enumerate() {
        if entry[66] != 0 {
            continue;
        }
        unused += 1;
        assert!(entry[..0x44].iter().all(|&byte| byte == 0), "SID {sid}");
        assert!(
            entry[0x44..0x50].iter().all(|&byte| byte == 0xFF),
            "SID {sid}"
        );
        assert!(entry[0x50..].iter().all(|&byte| byte == 0), "SID {sid}");
    }
    unused
}

#[test]
fn the_buffered_writer_pads_its_directory_with_conformant_unused_entries() {
    let mut writer = OleWriter::new();
    writer.create_stream(&["Data"], b"payload").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    // Root and one stream fill two of the sector's four entries.
    assert_eq!(assert_unused_entries_conform(&output.into_inner()), 2);
}

#[test]
fn the_sequential_writer_pads_its_directory_with_conformant_unused_entries() {
    let mut writer = SequentialOleWriter::new();
    writer.create_storage(&["Nested"]).unwrap();
    writer
        .add_stream(&["Nested", "Small"], 3, Cursor::new(vec![1, 2, 3]))
        .unwrap();
    let mut output = Vec::new();
    writer.write_to(&mut output).unwrap();
    assert_eq!(assert_unused_entries_conform(&output), 1);
}
