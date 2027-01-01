//! Read a field's storage without opening the other objects in the pool.

use super::codec::{OBJ_INFO_STREAM, corrupted};
use super::storage::OBJECT_POOL;
use super::{CompObj, Info, Ole};
use crate::package::{Package, Result};
use litchi_cfb::{DirectoryEntry, SharedOleFile};

/// Descriptive streams of one embedded or linked object.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Description {
    /// The user type from CompObj.
    pub name: Option<String>,
    /// The storage's default display mode. Word uses content when `ObjInfo`
    /// is absent. Individual fields can override this setting.
    pub icon: Option<bool>,
    /// True if either object stream identifies a link.
    pub linked: bool,
    /// Stored size of the package or the native object’s main data stream.
    pub payload_size: Option<u64>,
}

// The separator stores a number. Some producers pad its directory name
// with zeros. Never substitute a different object when that number is absent.
fn storage_entry(file: &SharedOleFile, id: u32) -> Result<Option<DirectoryEntry>> {
    let mut name = None;
    file.visit_directory_entry_refs(&[OBJECT_POOL], file.directory_entry_count(), |entry| {
        if entry.entry_type == litchi_cfb::consts::STGTY_STORAGE
            && entry
                .name
                .strip_prefix('_')
                .and_then(|n| n.parse::<u32>().ok())
                == Some(id)
            && name.replace(entry.clone()).is_some()
        {
            return Err(corrupted("ambiguous ObjectPool storage number"));
        }
        Ok(())
    })?;
    Ok(name)
}

impl Package {
    /// Read only the small descriptive streams of an ObjectPool storage.
    /// Malformed optional metadata leaves its own property absent.
    ///
    /// # Errors
    /// Returns the source error if the directory or a stream cannot be read.
    pub fn object_description(&self, id: u32) -> Result<Description> {
        let file = self.shared_source();
        let mut storage = format!("_{id}");
        if !file.exists(&[OBJECT_POOL, &storage]) {
            if !file.exists(&[OBJECT_POOL]) {
                return Ok(Description::default());
            }
            let Some(entry) = storage_entry(&file, id)? else {
                return Ok(Description::default());
            };
            storage = entry.name;
        }
        let read = |name: &str, maximum: u64| -> Result<Option<Vec<u8>>> {
            let path = [OBJECT_POOL, &storage, name];
            if !file.exists(&path) || file.stream_len(&path)? > maximum {
                return Ok(None);
            }
            Ok(Some(file.open_stream(&path)?))
        };
        let info = read(OBJ_INFO_STREAM, 6)?.and_then(|bytes| Info::read(&bytes).ok());
        let name = read("\x01CompObj", 65536)?
            .and_then(|bytes| CompObj::read(bytes.into()).ok())
            .map(|c| {
                c.unicode_user_type()
                    .filter(|s| !s.is_empty())
                    .unwrap_or(c.ansi_user_type())
                    .to_owned()
            })
            .filter(|s| !s.is_empty());
        // A link's moniker can be large. The fixed header alone tells
        // whether this is a link, even when its target is unreadable.
        let path = [OBJECT_POOL, &storage, "\x01Ole"];
        let mut linked = info.is_some_and(|i| i.linked);
        if !linked && file.exists(&path) && file.stream_len(&path)? >= 8 {
            let mut header = [0; 8];
            file.read_stream_range(&path, 0, &mut header)?;
            linked = Ole::header(&header).is_ok_and(|(_, _, kind)| kind.is_linked());
        }
        let mut payload_size = None;
        for stream in [
            "Package",
            "package_stream",
            "Workbook",
            "WordDocument",
            "PowerPoint Document",
            "Equation Native",
        ] {
            let path = [OBJECT_POOL, &storage, stream];
            if file.exists(&path) {
                payload_size = Some(file.stream_len(&path)?);
                break;
            }
        }
        Ok(Description {
            name,
            icon: info.map(|i| i.display_as_icon).or_else(|| {
                (!file.exists(&[OBJECT_POOL, &storage, OBJ_INFO_STREAM])).then_some(false)
            }),
            linked,
            payload_size,
        })
    }

    /// Export just the storage selected by an object field as a standalone
    /// compound file. No object server is contacted.
    ///
    /// # Errors
    /// Returns an error for a missing storage or an unreadable compound file.
    pub fn object_compound(&self, id: u32) -> Result<Vec<u8>> {
        let file = self.shared_source();
        let entry =
            storage_entry(&file, id)?.ok_or_else(|| corrupted("missing ObjectPool storage"))?;
        super::storage::export(&file, entry)
    }
}
