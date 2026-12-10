//! Copy the workbook's MS-OVBA storage as a standalone compound document.

use std::collections::HashSet;
use std::io::Cursor;

use litchi_cfb::{OleFile, OleFileLimits, SharedOleFile, consts, writer::OleWriter};

use super::{Error, Package, PackageState, Result, ensure_source_fence, finish_source_fence};

const ROOT: &str = "_VBA_PROJECT_CUR";

enum Source<'a> {
    Eager(Box<OleFile<Cursor<&'a [u8]>>>),
    Shared(&'a SharedOleFile),
}

impl Package {
    /// Whether the original compound directory contains the VBA project storage.
    ///
    /// # Errors
    ///
    /// Returns a directory or source-version error.
    pub fn has_vba_project(&self) -> Result<bool> {
        if let Some(origin) = &self.inner.legacy {
            return Ok(litchi_cfb::is_ole_file(&origin.bytes)
                && OleFile::open(Cursor::new(&origin.bytes), OleFileLimits::default())?
                    .exists(&[ROOT]));
        }
        ensure_source_fence(&self.inner)?;
        Ok(match &self.inner.state {
            PackageState::Eager { reader, .. } => reader.has_vba_storage(),
            PackageState::Source { cfb, .. } => cfb.exists(&[ROOT]),
        })
    }

    /// Extract the inert project and its form storages for an XLSM VBA part.
    ///
    /// Reads streams under `_VBA_PROJECT_CUR` only. The caller can check
    /// [`Self::has_vba_project`] without accessing any project stream.
    ///
    /// # Errors
    ///
    /// Returns a typed CFB error for an invalid project, or a source-version error.
    pub fn vba_project_bin(&self) -> Result<Option<Vec<u8>>> {
        if !self.has_vba_project()? {
            return Ok(None);
        }
        let bytes = self
            .inner
            .legacy
            .as_ref()
            .map(|origin| origin.bytes.as_slice());
        let source = match (&self.inner.state, bytes) {
            (_, Some(bytes)) => Source::Eager(Box::new(OleFile::open(
                Cursor::new(bytes),
                OleFileLimits::default(),
            )?)),
            (PackageState::Eager { reader, .. }, None) => Source::Eager(Box::new(OleFile::open(
                Cursor::new(reader.get_ref().get_ref().as_slice()),
                OleFileLimits::default(),
            )?)),
            (PackageState::Source { cfb, .. }, None) => Source::Shared(cfb),
        };
        finish_source_fence(&self.inner, copy_project(source).map(Some))
    }
}

fn copy_project(mut source: Source<'_>) -> Result<Vec<u8>> {
    // Check the required MS-OVBA storage entries before copying optional
    // form streams. The project itself remains inert.
    for path in [
        &[ROOT, "PROJECT"][..],
        &[ROOT, "VBA", "dir"],
        &[ROOT, "VBA", "_VBA_PROJECT"],
    ] {
        let len = match &source {
            Source::Eager(ole) => ole.stream_len(path)?,
            Source::Shared(cfb) => cfb.stream_len(path)?,
        };
        if len == 0 {
            return Err(Error::InvalidData(
                "VBA project contains an empty required stream",
            ));
        }
    }
    let mut writer = OleWriter::new();
    let mut directories = vec![vec![ROOT.to_string()]];
    let mut seen = HashSet::new();
    while let Some(path) = directories.pop() {
        let refs: Vec<_> = path.iter().map(String::as_str).collect();
        let mut children = Vec::new();
        let mut collect = |entry: &litchi_cfb::DirectoryEntry| -> Result<()> {
            if !seen.insert(entry.sid) {
                return Err(Error::InvalidData(
                    "a VBA directory entry occurs more than once",
                ));
            }
            children.push((entry.name.clone(), entry.entry_type, entry.clsid.clone()));
            Ok(())
        };
        match &mut source {
            Source::Shared(cfb) => {
                cfb.visit_directory_entry_refs(&refs, cfb.directory_entry_count(), &mut collect)?
            },
            Source::Eager(ole) => {
                ole.visit_directory_entry_refs(&refs, ole.directory_entry_count(), &mut collect)?
            },
        }
        for (name, kind, clsid) in children {
            let mut child = path.clone();
            child.push(name);
            let refs: Vec<_> = child.iter().map(String::as_str).collect();
            if kind == consts::STGTY_STORAGE {
                writer.create_storage(&refs[1..])?;
                if !clsid.is_empty() {
                    let value = u128::from_str_radix(&clsid.replace('-', ""), 16)
                        .map_err(|_| Error::InvalidData("invalid VBA storage class identifier"))?;
                    let mut bytes = value.to_be_bytes();
                    bytes[..4].reverse();
                    bytes[4..6].reverse();
                    bytes[6..8].reverse();
                    writer.set_storage_clsid(&refs[1..], bytes)?;
                }
                directories.push(child);
            } else if kind == consts::STGTY_STREAM {
                let data = match &mut source {
                    Source::Shared(cfb) => cfb.open_stream(&refs)?,
                    Source::Eager(ole) => ole.open_stream(&refs)?,
                };
                writer.create_stream_owned(&refs[1..], data)?;
            }
        }
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output)?;
    Ok(output.into_inner())
}
