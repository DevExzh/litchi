#![no_main]

//! Compound files whose allocation tables, directory links, stream sizes and
//! header disagree, read under limits placed at the file's own sizes.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "structure/cfb.rs"]
mod cfb;

use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi_cfb::{OleError, OleFile, OleFileLimits, OleWriter};
use std::io::Cursor;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

fn source(u: &mut Unstructured<'_>) -> libfuzzer_sys::arbitrary::Result<Vec<u8>> {
    let sector_size = if u.arbitrary()? { 4096 } else { 512 };
    let mut writer = OleWriter::with_sector_size(sector_size).unwrap();
    let storages = ["Alpha", "Beta", "Gamma"];
    let depth = u.int_in_range(0..=3)?;
    if depth > 0 {
        writer.create_storage(&storages[..depth]).unwrap();
    }
    for i in 0..u.int_in_range(1..=6)? {
        // Sizes on both sides of the 4096-byte mini-stream cutoff.
        let length = match u.int_in_range(0..=3)? {
            0 => u.int_in_range(0..=64usize)?,
            1 => u.int_in_range(4000..=4200usize)?,
            2 => u.int_in_range(0..=12_000usize)?,
            _ => u.int_in_range(4096..=40_000usize)?,
        };
        let data = vec![b'a' + i as u8; length];
        let name = format!("Stream{i}");
        let mut path = storages[..u.int_in_range(0..=depth)?].to_vec();
        path.push(&name);
        writer.create_stream(&path, &data).unwrap();
    }
    // Padding streams raise the sector and directory counts.
    for i in 0..u.int_in_range(0..=40)? {
        writer
            .create_stream(&[&format!("Pad{i}")], &[0u8; 520])
            .unwrap();
    }
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    Ok(out.into_inner())
}

fn limits(bytes: u64, directory: u64, tables: u64) -> Option<OleFileLimits> {
    OleFileLimits::new(bytes)
        .ok()?
        .with_max_directory_bytes(directory)
        .ok()?
        .with_max_allocation_table_bytes(tables)
        .ok()
}

/// Opens and reads every stream, checking that no stream yields more bytes
/// than the file holds and that no listing exceeds the directory.
fn read(bytes: &[u8], limits: OleFileLimits) -> Result<u64, OleError> {
    let mut file = OleFile::open(Cursor::new(bytes), limits)?;
    let entries = file.directory_entry_count();
    let streams = file.list_streams();
    assert!(streams.len() <= entries);
    let _ = file.list_directory_entries(&[]);
    let mut total = 0;
    for path in streams {
        let path: Vec<&str> = path.iter().map(String::as_str).collect();
        assert!(file.exists(&path));
        let data = file.open_stream(&path)?;
        assert!(
            data.len() <= bytes.len(),
            "{path:?} yielded {} bytes from a {}-byte file",
            data.len(),
            bytes.len()
        );
        total += data.len() as u64;
    }
    Ok(total)
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let Ok(original) = source(&mut u) else {
        return;
    };
    let Ok(defects) = cfb::defects(&mut u, 4) else {
        return;
    };
    let mut compound = cfb::Compound::parse(original.clone()).unwrap();
    assert_eq!(compound.encode(), original);
    let directory = (compound.entries * 128) as u64;
    let tables = compound.allocation_table_bytes();
    for defect in &defects {
        compound.apply(*defect);
    }
    let bytes = compound.encode();
    let size = bytes.len() as u64;
    let bound = 16 * bytes.len() + (8 << 20);
    budget::within(bound, "compound tables", || {
        let exact = limits(size, directory, tables).unwrap();
        let result = read(&bytes, exact);
        if defects.is_empty() {
            result.unwrap();
            for (resource, under) in [
                ("input bytes", limits(size - 1, directory, tables)),
                ("directory bytes", limits(size, directory - 1, tables)),
                (
                    "allocation table bytes",
                    limits(size, directory, tables - 1),
                ),
            ] {
                let error = read(&bytes, under.unwrap()).unwrap_err();
                assert!(
                    matches!(&error, OleError::LimitExceeded { resource: r, .. } if r.ends_with(resource)),
                    "{resource}: {error:?}"
                );
            }
        }
        if let Some(lenient) = limits(size.max(512), u64::from(u32::MAX), u64::from(u32::MAX)) {
            let _ = read(&bytes, lenient);
        }
    });
});
