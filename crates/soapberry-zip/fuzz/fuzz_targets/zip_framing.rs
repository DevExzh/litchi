#![no_main]

//! ZIP archives whose local headers, central directory, data descriptors and
//! ZIP64 fields disagree, read under limits placed at the declared sizes.

#[path = "structure/budget.rs"]
mod budget;
#[path = "structure/zip.rs"]
mod zip;

use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use soapberry_zip::{
    ErrorKind, LimitResource, RECOMMENDED_BUFFER_SIZE,
    office::{ArchiveLimits, ArchiveReader, IndexedArchive},
};
use zip::{Directory, Member, Plan};

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

fn members(u: &mut Unstructured<'_>) -> libfuzzer_sys::arbitrary::Result<Vec<Member>> {
    let mut members = Vec::new();
    for i in 0..u.int_in_range(1..=5)? {
        let length = u.int_in_range(0..=600usize)?;
        let data: Vec<u8> = (0..length).map(|n| b'a' + (n % 23) as u8).collect();
        let name = format!("part{i}.xml");
        members.push(if u.arbitrary()? {
            Member::deflated(&name, &data)
        } else {
            Member::stored(&name, &data)
        });
    }
    if u.ratio(1, 3)? {
        // Expansion ratios near 1000:1 with an expanded size up to 1 MiB.
        members.push(zip::ratio_member("ratio.bin", u.int_in_range(1..=1 << 20)?));
    }
    if u.ratio(1, 4)? {
        let inner = Plan::arbitrary(u, 2, 2)?;
        members.push(Member::stored("nested.zip", &zip::nested(&inner)));
    }
    members.extend(zip::padding(u.int_in_range(0..=64)?));
    Ok(members)
}

/// Limits at the archive's declared values. File count and metadata are
/// charged for the central records as written, so duplicate records and
/// ZIP64 extra fields a plan adds do not exhaust those budgets before the
/// checks for the defects themselves run.
fn declared(members: &[Member], directory: Directory) -> ArchiveLimits {
    ArchiveLimits {
        max_files: members.len().max(directory.records),
        max_member_name_bytes: members
            .iter()
            .map(|m| m.name.len() as u64)
            .max()
            .unwrap_or(1),
        max_metadata_bytes: directory
            .bytes
            .max(members.iter().map(|m| 46 + m.name.len() as u64).sum()),
        max_compressed_size: members
            .iter()
            .map(|m| m.payload.len() as u64)
            .max()
            .unwrap_or(0),
        max_entry_size: members.iter().map(|m| m.expanded).max().unwrap_or(0),
        max_total_size: members.iter().map(|m| m.expanded).sum(),
    }
}

/// Reads every member through the borrowed and positional readers, checking
/// that each success stays inside `limits`.
fn read_all(bytes: &[u8], limits: ArchiveLimits) -> Result<u64, soapberry_zip::Error> {
    let reader = ArchiveReader::new(bytes, limits)?;
    assert!(reader.len() <= limits.max_files);
    let mut total = 0u64;
    for name in reader.file_names() {
        let metadata = reader.metadata(name)?;
        assert!(metadata.uncompressed_size() <= limits.max_entry_size);
        if let Ok(Some(borrowed)) = reader.read_stored_borrowed(name) {
            assert_eq!(borrowed.len() as u64, metadata.uncompressed_size());
        }
        let data = reader.read(name)?;
        assert!(data.len() as u64 <= limits.max_entry_size);
        total += data.len() as u64;
    }
    assert!(total <= limits.max_total_size);

    let indexed = IndexedArchive::from_reader(bytes, bytes.len() as u64, limits)?;
    let mut scratch = vec![0; RECOMMENDED_BUFFER_SIZE];
    if let Ok(index) = indexed.preservation_index(&mut scratch, limits) {
        assert_eq!(index.entries().len(), indexed.preservation_entry_count());
    }
    let mut positional = 0u64;
    for name in indexed.file_names() {
        let data = indexed.read(name)?;
        assert!(data.len() as u64 <= limits.max_entry_size);
        positional += data.len() as u64;
    }
    assert!(positional <= limits.max_total_size);
    Ok(total)
}

fn limit(error: &soapberry_zip::Error) -> Option<LimitResource> {
    match error.kind() {
        ErrorKind::LimitExceeded { resource, .. } => Some(*resource),
        _ => None,
    }
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let Ok(members) = members(&mut u) else {
        return;
    };
    let Ok(plan) = Plan::arbitrary(&mut u, members.len(), 4) else {
        return;
    };
    let (bytes, directory) = zip::build_with_directory(&members, &plan);
    let exact = declared(&members, directory);
    let bound = 8 * (bytes.len() + exact.max_total_size as usize) + (16 << 20);
    budget::within(bound, "framing", || {
        let result = read_all(&bytes, exact);
        if plan.is_clean() {
            let expanded = members.iter().map(|m| m.expanded).sum::<u64>();
            assert_eq!(result.unwrap(), expanded);
            for (resource, under) in [
                (
                    LimitResource::FileCount,
                    ArchiveLimits {
                        max_files: exact.max_files - 1,
                        ..exact
                    },
                ),
                (
                    LimitResource::TotalSize,
                    ArchiveLimits {
                        max_total_size: exact.max_total_size.saturating_sub(1),
                        ..exact
                    },
                ),
                (
                    LimitResource::EntrySize,
                    ArchiveLimits {
                        max_entry_size: exact.max_entry_size.saturating_sub(1),
                        max_total_size: u64::MAX,
                        ..exact
                    },
                ),
            ] {
                if under == exact
                    || (resource != LimitResource::FileCount && exact.max_entry_size == 0)
                {
                    continue;
                }
                let error = read_all(&bytes, under).unwrap_err();
                assert_eq!(limit(&error), Some(resource), "{error}");
            }
        }
    });
});
