//! Read a field's storage without opening the other objects in the pool.

use super::codec::{OBJ_INFO_STREAM, corrupted};
use super::storage::OBJECT_POOL;
use super::{CompObj, Info, Limits, Ole};
use crate::package::{Package, Result};
use litchi_cfb::{OleFile, SharedOleFile};
use litchi_ole_common::object::{Target, Targets, discover};

/// Descriptive streams of one embedded or linked object.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Description {
    /// The user type from CompObj.
    pub name: Option<String>,
    /// Whether Word shows the object as an icon.
    pub icon: Option<bool>,
    /// True if either object stream identifies a link.
    pub linked: bool,
    /// Stored size of the package or the native object’s main data stream.
    pub payload_size: Option<u64>,
}

// The separator stores a number. Some producers pad its directory name
// with zeros. Never substitute a different object when that number is absent.
fn storage_name(file: &SharedOleFile, id: u32) -> Result<String> {
    let canonical = format!("_{id}");
    if file.exists(&[OBJECT_POOL, &canonical]) || !file.exists(&[OBJECT_POOL]) {
        return Ok(canonical);
    }
    let mut name = None;
    file.visit_directory_entry_refs(&[OBJECT_POOL], file.directory_entry_count(), |entry| {
        if entry.entry_type == litchi_cfb::consts::STGTY_STORAGE
            && entry
                .name
                .strip_prefix('_')
                .and_then(|n| n.parse::<u32>().ok())
                == Some(id)
            && name.replace(entry.name.clone()).is_some()
        {
            return Err(corrupted("ambiguous ObjectPool storage number"));
        }
        Ok(())
    })?;
    Ok(name.unwrap_or(canonical))
}

impl Package {
    /// Read only the small descriptive streams of an ObjectPool storage.
    /// Malformed optional metadata leaves its own property absent.
    ///
    /// # Errors
    /// Returns the source error if the directory or a stream cannot be read.
    pub fn object_description(&self, id: u32) -> Result<Description> {
        let file = self.shared_source();
        let storage = storage_name(&file, id)?;
        if !file.exists(&[OBJECT_POOL, &storage]) {
            return Ok(Description::default());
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
        let linked = info.is_some_and(|i| i.linked)
            || read("\x01Ole", 65536)?
                .and_then(|bytes| Ole::read(bytes.into()).ok())
                .is_some_and(|o| o.kind().is_linked());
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
                (!file.exists(&[OBJECT_POOL, &storage, OBJ_INFO_STREAM]))
                .then_some(false)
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
        let shared = self.shared_source();
        let owned;
        let bytes = match shared.owned_bytes() {
            Some(bytes) => bytes,
            None => {
                owned = self.to_bytes()?;
                &owned
            },
        };
        let mut file = OleFile::open_slice(bytes, Default::default())?;
        let target = Target::from_path([OBJECT_POOL.to_owned(), storage_name(&shared, id)?])?;
        let objects = discover(&mut file, &Targets::one(target), Limits::default())?;
        let object = objects
            .at(0)
            .ok_or_else(|| corrupted("missing ObjectPool storage"))?;
        Ok(object.compound().to_vec())
    }
}
