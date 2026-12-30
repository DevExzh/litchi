//! Copy the compound-file entries that are independent of the new key.
//! The encrypted payload itself is never read into a second buffer here.

use std::collections::HashSet;
use std::io::Cursor;

use litchi_cfb::consts::{STGTY_STORAGE, STGTY_STREAM};
use litchi_cfb::{
    Defect, DirectoryDefect, DirectoryNameKey, OleFile, OleWriter, directory_names_equal,
};

use super::{Error, Limits, Result, cfb_limits, map_reader_error, spaces};
use crate::ooxml::{IntegrityPolicy, Profile, profile_with_policy};

fn unsupported(path: &[&str], reason: &str) -> Error {
    Error::Unsupported(format!(
        "cannot preserve outer entry {:?}: {reason}",
        path.join("/")
    ))
}

fn clsid(text: &str, path: &[&str]) -> Result<[u8; 16]> {
    spaces::parse_clsid(text)
        .map(Option::unwrap_or_default)
        .map_err(|_| unsupported(path, "invalid class ID"))
}

// The reader can look up the first match even in an unsorted tree. Reject
// ambiguous siblings before a name lookup can copy one in place of another.
fn children(
    source: &OleFile<Cursor<&[u8]>>,
    parent: &[&str],
    pending: &mut Vec<(usize, u32)>,
) -> Result<()> {
    let entries = source
        .list_directory_entries(parent)
        .map_err(|_| unsupported(parent, "cannot read child entries"))?;
    let mut seen = HashSet::new();
    for entry in entries {
        let name = DirectoryNameKey::new(&entry.name)
            .map_err(|_| unsupported(&[&entry.name], "invalid compound-file name"))?;
        if !seen.insert(name) {
            return Err(unsupported(&[&entry.name], "ambiguous compound-file name"));
        }
        pending.push((parent.len(), entry.sid));
    }
    Ok(())
}

// The CFB reader tolerates stale fields that the writer cannot reproduce.
// Refuse these before a normalized value can replace the producer's bytes.
fn check_directory(source: &OleFile<Cursor<&[u8]>>) -> Result<()> {
    for repair in source.tolerance_report().iter() {
        let reason = match repair.defect {
            Defect::Directory(DirectoryDefect::StreamClassId) => "nonzero stream class ID",
            Defect::Directory(DirectoryDefect::StreamChildLink) => "unexpected stream child link",
            Defect::Directory(DirectoryDefect::StorageAllocationFields) => {
                "unexpected storage allocation"
            },
            Defect::Directory(DirectoryDefect::RootEntryFields) => "invalid root directory fields",
            _ => continue,
        };
        let name = source
            .directory_entry_by_sid(repair.context)
            .map_or("Root Entry", |entry| &entry.name);
        return Err(unsupported(&[name], reason));
    }
    Ok(())
}

/// Return whether the original DataSpaces graph was copied. An admitted
/// older file without one needs a new graph when saved.
pub(super) fn copy(
    writer: &mut OleWriter,
    bytes: &[u8],
    limits: &Limits,
    profile: Profile,
) -> Result<bool> {
    let mut source =
        OleFile::open(Cursor::new(bytes), cfb_limits(limits)?).map_err(map_reader_error)?;
    check_directory(&source)?;
    let info = super::read_descriptor(&mut source, limits)?;
    if profile_with_policy(&info, limits, IntegrityPolicy::AllowUnauthenticated)? != profile {
        return Err(unsupported(
            &["EncryptionInfo"],
            "encryption parameters differ",
        ));
    }
    let has_graph = super::checked_graph(&mut source, limits, profile.mode)?;
    let root = source
        .root_entry()
        .ok_or_else(|| unsupported(&[], "missing root storage"))?;
    writer.set_root_clsid(clsid(&root.clsid, &[&root.name])?);
    writer.set_root_state_bits(root.state_bits);
    writer.set_root_creation_time_from_source(root.creation_time);
    writer.set_root_modified_time(root.modified_time);

    // Walk depth first, keeping just one path and one index per pending entry.
    let mut pending = Vec::new();
    let mut names = Vec::new();
    let mut remaining = limits.max_output_bytes;
    let mut path_budget = limits.max_cfb_directory_bytes;
    children(&source, &[], &mut pending)?;
    while let Some((depth, sid)) = pending.pop() {
        let entry = source
            .directory_entry_by_sid(sid)
            .ok_or_else(|| unsupported(&[], "invalid child index"))?;
        names.truncate(depth);
        names.push(entry.name.clone());
        let path: Vec<_> = names.iter().map(String::as_str).collect();
        let (state, created, modified) =
            (entry.state_bits, entry.creation_time, entry.modified_time);
        // The writer owns a complete path for each entry, even for empty storages.
        let charge = path
            .iter()
            .map(|name| name.len() + size_of::<String>())
            .sum();
        path_budget = path_budget
            .checked_sub(charge)
            .ok_or_else(|| unsupported(&path, "directory paths exceed the directory budget"))?;
        match entry.entry_type {
            STGTY_STORAGE => {
                let id = clsid(&entry.clsid, &path)?;
                writer
                    .create_storage(&path)
                    .and_then(|()| writer.set_storage_clsid(&path, id))
                    .and_then(|()| writer.set_storage_metadata(&path, state, created, modified))
                    .map_err(|_| unsupported(&path, "storage metadata cannot be written"))?;
                children(&source, &path, &mut pending)?;
            },
            STGTY_STREAM => {
                let replaced = depth == 0
                    && ["EncryptionInfo", "EncryptedPackage"]
                        .iter()
                        .any(|name| directory_names_equal(name, &entry.name));
                if !replaced {
                    let size = usize::try_from(entry.size).unwrap_or(usize::MAX);
                    remaining = remaining
                        .checked_sub(size)
                        .ok_or_else(|| unsupported(&path, "stream exceeds the output budget"))?;
                    let data = source
                        .open_stream(&path)
                        .map_err(|_| unsupported(&path, "stream cannot be read"))?;
                    writer
                        .create_stream_owned(&path, data)
                        .map_err(|_| unsupported(&path, "stream cannot be written"))?;
                }
                writer
                    .set_stream_metadata(&path, state, created, modified)
                    .map_err(|_| unsupported(&path, "stream metadata cannot be written"))?;
            },
            _ => return Err(unsupported(&path, "unknown directory entry type")),
        }
    }
    Ok(has_graph)
}
