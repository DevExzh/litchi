//! Validation of a compound file's directory.
//!
//! The functions stand outside the type of the file, which is compiled for
//! every kind of reader.
use std::cmp::Ordering;

use smallvec::SmallVec;
use zerocopy::FromBytes as _;

use super::{
    CheckedBitSet, DirectoryNodeColor, OleError, RawDirectoryEntry, ValidatedDirectoryEntry,
    mask_v3_stream_size, try_push, try_vec_with_capacity,
};
use crate::consts::{
    DIRENTRY_SIZE, ENDOFCHAIN, NOSTREAM, STGTY_EMPTY, STGTY_ROOT, STGTY_STORAGE, STGTY_STREAM,
};
use crate::directory_name::{directory_name_data_allowing_forbidden, has_forbidden_character};
use crate::leniency::{DirectoryDefect, ToleranceReport};

/// Validates every directory entry and the storage tree.
///
/// Returns the validated entries and whether any sibling tree violates
/// the MS-CFB 2.6.4 name ordering; each violation is recorded in
/// `tolerance`.
pub(super) fn validated_entries(
    dir_data: &[u8],
    sector_size: usize,
    tolerance: &mut ToleranceReport,
) -> Result<(Vec<Option<ValidatedDirectoryEntry>>, bool), OleError> {
    let mut misordered = false;
    if dir_data.is_empty() || !dir_data.len().is_multiple_of(DIRENTRY_SIZE) {
        return Err(OleError::CorruptedFile(
            "CFB directory stream must contain complete 128-byte entries".to_string(),
        ));
    }

    let mut entries = try_vec_with_capacity(
        dir_data.len() / DIRENTRY_SIZE,
        "validated directory entries",
    )?;
    for (sid, data) in dir_data.as_chunks::<DIRENTRY_SIZE>().0.iter().enumerate() {
        let entry_sid = u32::try_from(sid).map_err(|_err| {
            OleError::CorruptedFile("CFB directory contains too many entries".to_string())
        })?;
        try_push(
            &mut entries,
            parse_entry(data, entry_sid, sector_size, tolerance)?,
            "validated directory entries",
        )?;
    }

    let root = entries
        .first()
        .and_then(Option::as_ref)
        .ok_or_else(|| OleError::CorruptedFile("CFB root entry is missing".to_string()))?;
    if root.entry_type != STGTY_ROOT {
        return Err(OleError::CorruptedFile(
            "invalid CFB root directory entry".to_string(),
        ));
    }
    // LibreOffice takes SID 0 as the root by position without checking
    // its name (`StgDirStrm::SetupEntry`), and the root has no siblings:
    // traversal starts at its child. Record and ignore.
    if root.name != "Root Entry" || root.sid_left != NOSTREAM || root.sid_right != NOSTREAM {
        tolerance.record(DirectoryDefect::RootEntryFields, 0);
    }

    let mut owned = CheckedBitSet::try_with_capacity(entries.len(), "directory ownership map")?;
    owned.insert(0)?;
    let mut pending_trees = try_vec_with_capacity(1, "directory traversal stack")?;
    try_push(
        &mut pending_trees,
        root.sid_child,
        "directory traversal stack",
    )?;
    while let Some(tree_root) = pending_trees.pop() {
        if tree_root == NOSTREAM {
            continue;
        }
        let mut stack = try_vec_with_capacity(1, "directory traversal stack")?;
        try_push(
            &mut stack,
            (tree_root, None, None, 0usize),
            "directory traversal stack",
        )?;
        while let Some((sid, lower, upper, black_depth)) = stack.pop() {
            if sid == NOSTREAM {
                // Some widely deployed Office producers wrote unbalanced
                // color metadata. Bounds, ordering, acyclicity, and unique
                // ownership are sufficient for safe deterministic traversal.
                continue;
            }

            let entry = entry_at(&entries, sid)?;
            let sid_index = usize::try_from(sid).map_err(|_err| {
                OleError::CorruptedFile("directory SID does not fit usize".to_string())
            })?;
            if owned.contains(sid_index) {
                return Err(OleError::CorruptedFile(format!(
                    "CFB directory tree contains repeated SID {sid} or cross-storage ownership"
                )));
            }
            owned.insert(sid_index)?;

            let violates_lower = if let Some(bound) = lower {
                compare(entry_at(&entries, bound)?, entry) != Ordering::Less
            } else {
                false
            };
            let violates_upper = if let Some(bound) = upper {
                compare(entry, entry_at(&entries, bound)?) != Ordering::Less
            } else {
                false
            };
            if violates_lower || violates_upper {
                // MS-CFB 2.6.4 constrains writers only; LibreOffice never
                // checks the order and POI looks names up linearly.
                // Bounds, acyclicity, and unique ownership above stay
                // enforced; lookups switch to a scan.
                tolerance.record(DirectoryDefect::SiblingNameOrder, sid);
                misordered = true;
            }

            if entry.entry_type == STGTY_STORAGE && entry.sid_child != NOSTREAM {
                try_push(
                    &mut pending_trees,
                    entry.sid_child,
                    "directory traversal stack",
                )?;
            }
            let child_black_depth =
                black_depth + usize::from(entry.node_color == DirectoryNodeColor::Black);
            try_push(
                &mut stack,
                (entry.sid_right, Some(sid), upper, child_black_depth),
                "directory traversal stack",
            )?;
            try_push(
                &mut stack,
                (entry.sid_left, lower, Some(sid), child_black_depth),
                "directory traversal stack",
            )?;
        }
    }

    // MS-CFB never requires every entry to be reachable, and POI and
    // LibreOffice materialize only what the root reaches; orphans are
    // the residue of interrupted saves. An unreachable entry is treated
    // as unused and recorded. Its sectors stay
    // unclaimed, so no reader can reach them either.
    for (sid, slot) in entries.iter_mut().enumerate() {
        if slot.is_some() && !owned.contains(sid) {
            let sid = u32::try_from(sid).map_err(|_err| {
                OleError::CorruptedFile("CFB directory contains too many entries".to_string())
            })?;
            *slot = None;
            tolerance.record(DirectoryDefect::UnreachableEntry, sid);
        }
    }
    Ok((entries, misordered))
}

/// Validates one directory entry.
///
/// MS-CFB 2.6 states its per-entry field rules as producer "MUST"s with
/// no reader behavior. The fields that carry no meaning for reading are
/// repaired and recorded, as LibreOffice
/// (`StgEntry::Load`) and POI do: an undefined node color, a storage's
/// start sector and size, a stream's child link, leftover bytes in an
/// unused entry, and forbidden name characters. Entry type, name length,
/// termination, and encoding stay fatal.
fn parse_entry(
    data: &[u8],
    sid: u32,
    sector_size: usize,
    tolerance: &mut ToleranceReport,
) -> Result<Option<ValidatedDirectoryEntry>, OleError> {
    let raw = RawDirectoryEntry::read_from_bytes(data)
        .map_err(|_err| OleError::InvalidFormat("Failed to parse directory entry".to_string()))?;
    if raw.entry_type == STGTY_EMPTY {
        // LibreOffice treats an unused entry as empty whatever else it
        // holds (tdf#112399); its other fields are never read.
        if raw.name_len.get() != 0 {
            tolerance.record(DirectoryDefect::EmptyEntryResidue, sid);
        }
        return Ok(None);
    }
    if !matches!(raw.entry_type, STGTY_STORAGE | STGTY_STREAM | STGTY_ROOT) {
        return Err(OleError::CorruptedFile(format!(
            "invalid CFB directory entry type {} at SID {sid}",
            raw.entry_type
        )));
    }

    let name_len = usize::from(raw.name_len.get());
    let mut name_utf16 = SmallVec::<[u16; 32]>::with_capacity(name_len / 2);
    if !(2..=64).contains(&name_len) || name_len % 2 != 0 {
        // SID 0 is the root by position and its name is never looked
        // up. Classic Mac writers store it as the 8-bit string
        // "Root Entry" with an odd byte count; LibreOffice
        // (`StgEntry::Load`) reads any length up to 64 there.
        if sid != 0 || raw.entry_type != STGTY_ROOT || name_len > 64 {
            return Err(OleError::CorruptedFile(format!(
                "invalid CFB directory name length {name_len} at SID {sid}"
            )));
        }
        tolerance.record(DirectoryDefect::RootEntryFields, 0);
        name_utf16.extend("Root Entry".encode_utf16());
        name_utf16.push(0);
    } else {
        for pair in raw.name[..name_len].as_chunks::<2>().0.iter() {
            name_utf16.push(u16::from_le_bytes([pair[0], pair[1]]));
        }
    }
    // Some classic Mac Excel writers store SID 0 as the two-byte sequence
    // `00 52` (an abbreviated, byte-swapped "R") instead of a terminated
    // UTF-16LE "Root Entry". Accept only that exact root-entry encoding and
    // canonicalize it; all other directory names remain strictly validated.
    let legacy_mac_root = sid == 0
        && raw.entry_type == STGTY_ROOT
        && name_len == 2
        && raw.name[0] == 0
        && raw.name[1] == b'R'
        && raw.name[2..].iter().all(|&byte| byte == 0);
    if legacy_mac_root {
        name_utf16.clear();
        name_utf16.extend("Root Entry".encode_utf16());
    } else if name_utf16.pop() != Some(0) || name_utf16.contains(&0) {
        // SID 0 is the root by position and its name is never looked up
        // (LibreOffice `StgDirStrm::SetupEntry`); classic Mac writers
        // also store it as an unterminated "R".
        if sid != 0 || raw.entry_type != STGTY_ROOT {
            return Err(OleError::CorruptedFile(format!(
                "CFB directory name at SID {sid} is not correctly NUL-terminated"
            )));
        }
        tolerance.record(DirectoryDefect::RootEntryFields, 0);
        name_utf16.clear();
        name_utf16.extend("Root Entry".encode_utf16());
    }
    let name = String::from_utf16(&name_utf16).map_err(|_err| {
        OleError::CorruptedFile(format!("invalid UTF-16 CFB directory name at SID {sid}"))
    })?;
    let name_data = directory_name_data_allowing_forbidden(&name)
        .map_err(|error| OleError::CorruptedFile(error.to_string()))?;
    if has_forbidden_character(&name) {
        // POI enforces no character rules on read; the name stays an
        // opaque lookup key.
        tolerance.record(DirectoryDefect::NameCharacters, sid);
    }
    if name_data.utf16.as_slice() != name_utf16.as_slice() {
        return Err(OleError::CorruptedFile(format!(
            "CFB directory name encoding mismatch at SID {sid}"
        )));
    }

    // The color only balances the tree; LibreOffice ignores the byte
    // ("0 or 1 (tree balance?)") and lookup never reads it.
    let node_color = DirectoryNodeColor::try_from(raw.node_color).unwrap_or_else(|_| {
        tolerance.record(DirectoryDefect::NodeColor, sid);
        DirectoryNodeColor::Black
    });
    let sid_left = raw.sid_left.get();
    let sid_right = raw.sid_right.get();
    let mut sid_child = raw.sid_child.get();
    // MS-CFB 2.6.1: a version 3 file's stream size must fit in 32 bits, but
    // older writers left the high word uninitialized. The spec explicitly
    // recommends that parsers ignore those bits and treat them as zero
    // rather than reject the file, so mask instead of failing — matching
    // what `DirectoryEntry` reading already does.
    let stream_size = mask_v3_stream_size(raw.stream_size.get(), sector_size);

    // Keep the raw state and FILETIME words available to source-preserving
    // callers. New writers emit zeroes for stream timestamps, but rejecting
    // legacy entries here would make an otherwise readable Office file
    // impossible to round-trip without normalization.

    match raw.entry_type {
        STGTY_ROOT if sid != 0 => {
            return Err(OleError::CorruptedFile(
                "CFB root entry must have SID 0".to_string(),
            ));
        },
        STGTY_STORAGE | STGTY_STREAM if sid == 0 => {
            return Err(OleError::CorruptedFile(format!(
                "invalid CFB {} fields at SID {sid}",
                if raw.entry_type == STGTY_STORAGE {
                    "storage"
                } else {
                    "stream"
                }
            )));
        },
        // A storage has no allocation; its start and size are never read.
        STGTY_STORAGE if !matches!(raw.start_sector.get(), 0 | ENDOFCHAIN) || stream_size != 0 => {
            tolerance.record(DirectoryDefect::StorageAllocationFields, sid);
        },
        STGTY_STREAM => {
            // A stream has no children; the link is never followed.
            if sid_child != NOSTREAM {
                tolerance.record(DirectoryDefect::StreamChildLink, sid);
                sid_child = NOSTREAM;
            }
            // MS-CFB 2.6.1 reserves the CLSID for storages; a stream's is
            // read as all zeroes.
            if raw.clsid != [0; 16] {
                tolerance.record(DirectoryDefect::StreamClassId, sid);
            }
        },
        _ => {},
    }

    Ok(Some(ValidatedDirectoryEntry {
        sid,
        name,
        name_data,
        entry_type: raw.entry_type,
        node_color,
        sid_left,
        sid_right,
        sid_child,
    }))
}

fn entry_at(
    entries: &[Option<ValidatedDirectoryEntry>],
    sid: u32,
) -> Result<&ValidatedDirectoryEntry, OleError> {
    let sid_index = usize::try_from(sid)
        .map_err(|_err| OleError::CorruptedFile("directory SID does not fit usize".to_string()))?;
    entries
        .get(sid_index)
        .and_then(Option::as_ref)
        .ok_or_else(|| OleError::CorruptedFile(format!("invalid or empty CFB directory SID {sid}")))
}

fn compare(left: &ValidatedDirectoryEntry, right: &ValidatedDirectoryEntry) -> Ordering {
    left.name_data.compare(&right.name_data)
}
