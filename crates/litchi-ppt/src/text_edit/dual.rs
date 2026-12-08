//! Lift the complete PowerPoint 97 storage out of a PowerPoint 95 dual file.

use super::PackageError;
use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use std::io::Cursor;

const DUAL: &str = "PP97_DUALSTORAGE";

pub(super) fn modern_storage(bytes: &[u8], maximum: usize) -> crate::package::Result<Vec<u8>> {
    let mut file = OleFile::open(Cursor::new(bytes), OleFileLimits::default())?;
    if !file.exists(&[DUAL, "Current User"])
        || !file.exists(&[DUAL, "PowerPoint Document"])
        || (file.exists(&["PowerPoint Document"])
            && (!file.exists(&["Header"]) || file.directory_exists(&["Header"])))
    {
        return Err(PackageError::DualFormat);
    }
    let mut writer = OleWriter::with_sector_size(file.sector_size())?;
    // PowerPoint.Show.8, the application class registered for a standalone
    // binary PowerPoint presentation. The envelope can have the PP95 class.
    writer.set_root_clsid([
        0x10, 0x8d, 0x81, 0x64, 0x9b, 0x4f, 0xcf, 0x11, 0x86, 0xea, 0x00, 0xaa, 0x00, 0xb9, 0x29,
        0xe8,
    ]);
    let mut pending = vec![Vec::<String>::new()];
    let mut total = 0usize;
    while let Some(parent) = pending.pop() {
        let parent_refs: Vec<_> = parent.iter().map(String::as_str).collect();
        file.visit_directory_entries(&parent_refs, file.directory_entry_count(), |file, sid| {
            let entry = file.directory_entry_by_sid(sid).ok_or_else(|| {
                PackageError::Corrupted("PowerPoint storage entry disappeared".into())
            })?;
            let mut path = parent.clone();
            path.push(entry.name.clone());
            let names: Vec<_> = path.iter().map(String::as_str).collect();
            if parent.is_empty() {
                let name = entry.name.as_str();
                if name.eq_ignore_ascii_case(DUAL) {
                    writer.set_root_state_bits(entry.state_bits);
                    writer.set_root_creation_time_from_source(entry.creation_time);
                    writer.set_root_modified_time(entry.modified_time);
                    pending.push(path);
                    return Ok(());
                }
                if legacy_component(name, entry.entry_type == 1) {
                    return Ok(());
                }
                if file.exists(&[DUAL, name]) {
                    // Both representations can carry independent metadata.
                    // PowerPoint 97 opens the property sets in its own storage.
                    if matches!(
                        name,
                        "\u{5}SummaryInformation" | "\u{5}DocumentSummaryInformation"
                    ) {
                        return Ok(());
                    }
                    return Err(PackageError::DualFormat);
                }
            }
            let dest = if names[0].eq_ignore_ascii_case(DUAL) {
                &names[1..]
            } else {
                &names[..]
            };
            let (state, created, modified) =
                (entry.state_bits, entry.creation_time, entry.modified_time);
            if entry.entry_type == 1 {
                writer.create_storage(dest)?;
                if let Some(clsid) = crate::package::codec::parse_clsid(&entry.clsid) {
                    writer.set_storage_clsid(dest, clsid)?;
                }
                writer.set_storage_metadata(dest, state, created, modified)?;
                pending.push(path);
            } else {
                total = total.saturating_add(usize::try_from(entry.size).unwrap_or(usize::MAX));
                if total > maximum {
                    return Err(PackageError::ResourceLimit(
                        "PowerPoint 97 storage exceeds the package byte limit".into(),
                    ));
                }
                writer.create_stream_owned(dest, file.open_stream(&names)?)?;
                writer.set_stream_metadata(dest, state, created, modified)?;
            }
            Ok::<_, PackageError>(())
        })?;
    }
    crate::embedded::object::write_bounded(writer, maximum)
}

/// Streams and embedded-object storages of the root PowerPoint 95 copy.
fn legacy_component(name: &str, storage: bool) -> bool {
    if storage {
        return name
            .get(..6)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("Object"))
            && name
                .get(6..)
                .is_some_and(|n| !n.is_empty() && n.bytes().all(|b| b.is_ascii_digit()));
    }
    [
        "PowerPoint Document",
        "Current User",
        "Header",
        "PersistentStorage Directory",
        "Text_Content",
        "Pictures",
    ]
    .iter()
    .any(|old| name.eq_ignore_ascii_case(old))
}
