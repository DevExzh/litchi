//! Directory identity of an adopted source: the class IDs, state bits and
//! FILETIMEs of its root and storages, and its streams' state bits and
//! FILETIMEs.
//!
//! Layout reuse is refused for a source that opened through read repairs,
//! but its directory identity is still exactly known. Capturing it from the
//! opened file lets a writer that only reproduces the source's streams and
//! storages keep that identity in a from-scratch serialization.

use super::super::consts::{STGTY_STORAGE, STGTY_STREAM};
use super::super::file::{OleError, OleFile};
use super::core::DirectoryMetadata;
use std::io::{Read, Seek};

/// One storage's identity.
pub(super) struct StorageIdentity {
    pub(super) path: Vec<String>,
    pub(super) class_id: [u8; 16],
    pub(super) metadata: DirectoryMetadata,
}

/// The root's and every storage's identity, storages parents first, and
/// every stream's nonzero state bits and FILETIMEs.
pub(super) struct SourceIdentity {
    pub(super) root_class_id: [u8; 16],
    pub(super) root: DirectoryMetadata,
    pub(super) storages: Vec<StorageIdentity>,
    pub(super) streams: Vec<(Vec<String>, DirectoryMetadata)>,
}

impl SourceIdentity {
    /// Reads the identity of every storage reachable from the root of an
    /// opened file.
    ///
    /// # Errors
    ///
    /// Returns [`OleError::Allocation`] when the bounded tables cannot be
    /// reserved, and the directory lookup errors of an inconsistent file.
    pub(super) fn read<R: Read + Seek>(ole: &OleFile<R>) -> Result<Self, OleError> {
        let root = ole
            .root_entry()
            .ok_or_else(|| OleError::CorruptedFile("Missing root directory entry".to_string()))?;
        let mut identity = Self {
            root_class_id: class_id_bytes(&root.clsid)?,
            root: DirectoryMetadata {
                state_bits: root.state_bits,
                creation_time: root.creation_time,
                modified_time: root.modified_time,
            },
            storages: Vec::new(),
            streams: Vec::new(),
        };
        // Breadth first, bounded by the directory's own entry count: each
        // entry is listed under exactly one parent in a validated file.
        let max_entries = ole.directory_entry_count();
        let mut next = 0;
        let mut parent: Vec<String> = Vec::new();
        loop {
            let refs: Vec<&str> = parent.iter().map(String::as_str).collect();
            for entry in ole.list_directory_entries(&refs)? {
                if entry.entry_type == STGTY_STREAM {
                    let metadata = DirectoryMetadata {
                        state_bits: entry.state_bits,
                        creation_time: entry.creation_time,
                        modified_time: entry.modified_time,
                    };
                    if metadata != DirectoryMetadata::default() {
                        let mut path = Vec::new();
                        path.try_reserve_exact(parent.len() + 1)
                            .map_err(|source| OleError::allocation("source stream path", source))?;
                        path.extend(parent.iter().cloned());
                        path.push(entry.name.clone());
                        identity.streams.try_reserve(1).map_err(|source| {
                            OleError::allocation("source stream identities", source)
                        })?;
                        identity.streams.push((path, metadata));
                    }
                    continue;
                }
                if entry.entry_type != STGTY_STORAGE {
                    continue;
                }
                if identity.storages.len() >= max_entries {
                    return Err(OleError::CorruptedFile(
                        "CFB directory lists more storages than entries".to_string(),
                    ));
                }
                let mut path = Vec::new();
                path.try_reserve_exact(parent.len() + 1)
                    .map_err(|source| OleError::allocation("source storage path", source))?;
                path.extend(parent.iter().cloned());
                path.push(entry.name.clone());
                identity
                    .storages
                    .try_reserve(1)
                    .map_err(|source| OleError::allocation("source storage identities", source))?;
                identity.storages.push(StorageIdentity {
                    path,
                    class_id: class_id_bytes(&entry.clsid)?,
                    metadata: DirectoryMetadata {
                        state_bits: entry.state_bits,
                        creation_time: entry.creation_time,
                        modified_time: entry.modified_time,
                    },
                });
            }
            let Some(storage) = identity.storages.get(next) else {
                return Ok(identity);
            };
            parent.clone_from(&storage.path);
            next += 1;
        }
    }
}

/// Encodes a CLSID the reader formatted as
/// `XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX` back into its CFB byte order; an
/// empty string is the all-zero CLSID.
fn class_id_bytes(text: &str) -> Result<[u8; 16], OleError> {
    let mut bytes = [0u8; 16];
    if text.is_empty() {
        return Ok(bytes);
    }
    let malformed = || OleError::InvalidData(format!("malformed CLSID text {text:?}"));
    let groups: Vec<&str> = text.split('-').collect();
    let [data1, data2, data3, data4, data5] = groups.as_slice() else {
        return Err(malformed());
    };
    let hex = |field: &str, out: &mut [u8]| -> Result<(), OleError> {
        if field.len() != out.len() * 2 {
            return Err(malformed());
        }
        for (index, byte) in out.iter_mut().enumerate() {
            *byte = u8::from_str_radix(&field[index * 2..index * 2 + 2], 16)
                .map_err(|_error| malformed())?;
        }
        Ok(())
    };
    hex(data1, &mut bytes[0..4])?;
    hex(data2, &mut bytes[4..6])?;
    hex(data3, &mut bytes[6..8])?;
    hex(data4, &mut bytes[8..10])?;
    hex(data5, &mut bytes[10..16])?;
    // The first three fields are little-endian on disk.
    bytes[0..4].reverse();
    bytes[4..6].reverse();
    bytes[6..8].reverse();
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::class_id_bytes;

    #[test]
    fn class_id_text_round_trips_to_cfb_byte_order() {
        // Word.Document.8, as the reader formats it.
        let bytes = class_id_bytes("00020906-0000-0000-C000-000000000046").unwrap();
        assert_eq!(
            bytes,
            [
                0x06, 0x09, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00,
                0x00, 0x46
            ]
        );
        assert_eq!(class_id_bytes("").unwrap(), [0; 16]);
        assert!(class_id_bytes("not-a-clsid").is_err());
    }
}
