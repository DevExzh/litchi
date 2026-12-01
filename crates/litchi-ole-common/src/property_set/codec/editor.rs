//! Transactional semantic editor for OLE Property Set streams.

use super::super::binding::Binding;
use super::super::model::{
    CodePage, Section, Stream, USER_DEFINED_PROPERTIES_FMTID, invalid, try_clone_property_set,
    try_clone_string, try_hash_set_with_capacity, try_vec_with_capacity,
};
use super::package::try_path_refs;
use super::semantic::validate_section;
use super::support::allocation;
use crate::Error;
use crate::protection::{Limits as ProtectionLimits, reject_protected_container};
use litchi_cfb::consts::STGTY_STORAGE;
use litchi_cfb::{OleError, OleFile, OleFileLimits, OleWriter};
use std::collections::HashMap;
use std::io::Cursor;

/// Transactional editor for standard OLE Property Set streams.
pub struct Edit {
    original: Vec<u8>,
    cfb_limits: OleFileLimits,
    /// Every storage of the source, empty and nested ones included, parents
    /// before children.
    storages: Vec<Vec<String>>,
    streams: Vec<(Vec<String>, Vec<u8>)>,
    staged: HashMap<Vec<String>, Option<Vec<u8>>>,
}

impl Edit {
    /// Opens a compound file for transactional Property Set editing under an
    /// explicit finite CFB ingress policy.
    ///
    /// # Errors
    ///
    /// Returns an error if `bytes` are not a readable unprotected compound
    /// file, a contained stream cannot be read, or editor storage cannot be
    /// allocated.
    pub fn new(bytes: Vec<u8>, limits: OleFileLimits) -> Result<Self, Error> {
        let (storages, streams) = {
            let mut ole = OleFile::open(Cursor::new(bytes.as_slice()), limits)?;
            let max_entries = ole.directory_entry_count();
            reject_protected_container(
                &ole,
                "Property Set editing",
                ProtectionLimits { max_entries },
            )?;
            let storages = storage_paths(&ole)?;
            let paths = ole.list_streams();
            let mut streams = try_vec_with_capacity(paths.len(), "property-set editor streams")?;
            for path in paths {
                let refs = try_path_refs(&path)?;
                let data = ole.open_stream(&refs)?;
                streams.push((path, data));
            }
            (storages, streams)
        };
        Ok(Self {
            original: bytes,
            cfb_limits: limits,
            storages,
            streams,
            staged: HashMap::new(),
        })
    }

    /// Loads one property-set section by its standard binding.
    ///
    /// # Errors
    ///
    /// Returns an error if the backing stream cannot be parsed or the selected
    /// section cannot be cloned.
    pub fn property_set(&self, kind: Binding) -> Result<Option<Section>, Error> {
        let Some(stream) = self.load_stream(kind)? else {
            return Ok(None);
        };
        Ok(stream
            .section(kind.format_identifier())
            .map(try_clone_property_set)
            .transpose()?)
    }

    /// Applies an isolated typed edit to one bound property-set section.
    ///
    /// # Errors
    ///
    /// Returns an error if loading, cloning, or validating the stream fails,
    /// `edit` returns an error, or the updated stream cannot be serialized.
    pub fn update<F>(&mut self, kind: Binding, edit: F) -> Result<(), Error>
    where
        F: FnOnce(&mut Section) -> Result<(), Error>,
    {
        // A stream read as holding no section (an all-zero placeholder, a
        // bare header) keeps its header fields and gains the section.
        let mut stream = self
            .load_stream_for_rewrite(kind)?
            .unwrap_or_else(|| Stream {
                version: Stream::VERSION_0,
                system_identifier: 0,
                class_identifier: super::super::model::Guid::from_bytes([0; 16]),
                sections: Vec::new(),
                tolerance: crate::leniency::ToleranceReport::default(),
            });
        if kind == Binding::UserDefinedProperties && stream.sections.is_empty() {
            // The user-defined section lives second in the
            // `DocumentSummaryInformation` stream, whose own section
            // [MS-OSHARED] 2.3.3.2.2 requires to carry a code page: a
            // blank one would make the stream unreadable to the typed
            // `document_summary` owner.
            let mut base = Section::new(Binding::DocumentSummaryInformation.format_identifier());
            base.set_page(CodePage::WINDOWS_1252);
            stream.add_section(base)?;
        }
        if stream.section(kind.format_identifier()).is_none() {
            if kind == Binding::DocumentSummaryInformation {
                // [MS-OLEPS] 2.21: in a two-section stream the
                // document-summary section is the first one, so it goes
                // before a user-defined section the stream already holds.
                stream.add_section(Section::new(kind.format_identifier()))?;
                stream.sections.rotate_right(1);
            } else {
                stream.add_section(Section::new(kind.format_identifier()))?;
            }
        }
        let version = stream.version;
        let section = stream
            .section_mut(kind.format_identifier())
            .ok_or_else(|| invalid("Property Set section was not available after insertion"))?;
        let mut candidate = try_clone_property_set(section)?;
        edit(&mut candidate)?;
        validate_section(&candidate, version)?;
        *section = candidate;
        let bytes = stream.to_bytes_read_back()?;
        self.stage(kind, Some(bytes))?;
        Ok(())
    }

    /// Replaces one bound property-set section after validating the result.
    ///
    /// # Errors
    ///
    /// Returns an error if the section FMTID does not match `kind` or the
    /// replacement cannot be loaded, validated, or serialized.
    pub fn replace(&mut self, kind: Binding, section: Section) -> Result<Option<Section>, Error> {
        if section.format_identifier != kind.format_identifier() {
            return Err(invalid("Replacement section format ID does not match target").into());
        }
        let previous = self.property_set(kind)?;
        self.update(kind, |target| {
            *target = section;
            Ok(())
        })?;
        Ok(previous)
    }

    /// Removes one bound property-set section or its complete stream.
    ///
    /// # Errors
    ///
    /// Returns an error if the existing stream cannot be read or the retained
    /// document-summary stream cannot be serialized.
    pub fn remove(&mut self, kind: Binding) -> Result<Option<Section>, Error> {
        let Some(previous) = self.property_set(kind)? else {
            return Ok(None);
        };
        if kind == Binding::UserDefinedProperties {
            let mut stream = self
                .load_stream_for_rewrite(kind)?
                .ok_or_else(|| invalid("Property Set stream disappeared during removal"))?;
            stream.remove_section(USER_DEFINED_PROPERTIES_FMTID);
            self.stage(kind, Some(stream.to_bytes_read_back()?))?;
        } else {
            self.stage(kind, None)?;
        }
        Ok(Some(previous))
    }

    /// Writes all staged Property Set changes into a replacement compound file.
    ///
    /// # Errors
    ///
    /// Returns an error if composing a stream path, allocating output, or
    /// writing the replacement compound file fails.
    pub fn finish(self) -> Result<Vec<u8>, Error> {
        if self.staged.is_empty() {
            return Ok(self.original);
        }
        let mut writer = OleWriter::new();
        // Adopting the source keeps its root and storage class identifiers
        // (a Word document's `Word.Document.8` CLSID, for one) and lets the
        // writer reuse the source sector layout while the stream set still
        // matches; a source it cannot adopt is serialized from scratch.
        writer.adopt_source_layout(&self.original, self.cfb_limits)?;
        // Storages are recreated explicitly: an empty one has no stream path
        // that would imply it, and the source layout is only reused while the
        // directory keeps its shape.
        for path in &self.storages {
            writer.create_storage(&try_path_refs(path)?)?;
        }
        let written_capacity = self
            .streams
            .len()
            .checked_add(self.staged.len())
            .ok_or_else(|| invalid("written Property Set stream count overflow"))?;
        let mut written = try_hash_set_with_capacity(written_capacity, "written streams")?;
        for (path, data) in &self.streams {
            let replacement = self.staged.get(path);
            if replacement.is_some_and(Option::is_none) {
                continue;
            }
            let bytes = replacement.and_then(Option::as_ref).unwrap_or(data);
            let refs = try_path_refs(path)?;
            writer.create_stream(&refs, bytes)?;
            written.insert(path.as_slice());
        }
        for (path, replacement) in &self.staged {
            if !written.contains(path.as_slice())
                && let Some(data) = replacement
            {
                let refs = try_path_refs(path)?;
                writer.create_stream(&refs, data)?;
            }
        }
        let mut output = Cursor::new(Vec::new());
        writer.write_to(&mut output)?;
        Ok(output.into_inner())
    }

    /// A copy of the staged replacements, for [`Self::restore_staged`].
    pub(crate) fn save_staged(&self) -> Result<HashMap<Vec<String>, Option<Vec<u8>>>, OleError> {
        let mut saved = HashMap::new();
        saved
            .try_reserve(self.staged.len())
            .map_err(|source| allocation("staged property-set streams", source))?;
        for (path, replacement) in &self.staged {
            let mut key = try_vec_with_capacity(path.len(), "staged property-set stream path")?;
            for component in path {
                key.push(try_clone_string(
                    component,
                    "staged property-set stream path",
                )?);
            }
            let replacement = match replacement {
                Some(bytes) => {
                    let mut copy =
                        try_vec_with_capacity(bytes.len(), "staged property-set stream")?;
                    copy.extend_from_slice(bytes);
                    Some(copy)
                },
                None => None,
            };
            saved.insert(key, replacement);
        }
        Ok(saved)
    }

    /// Puts back the staged replacements [`Self::save_staged`] copied,
    /// undoing every staging since.
    pub(crate) fn restore_staged(&mut self, saved: HashMap<Vec<String>, Option<Vec<u8>>>) {
        self.staged = saved;
    }

    fn stage(&mut self, kind: Binding, replacement: Option<Vec<u8>>) -> Result<(), OleError> {
        let name = kind.name();
        let mut key = try_vec_with_capacity(1, "staged property-set stream path")?;
        key.push(try_clone_string(
            name.as_str(),
            "staged property-set stream path",
        )?);
        if !self.staged.contains_key(&key) {
            self.staged
                .try_reserve(1)
                .map_err(|source| allocation("staged property-set streams", source))?;
        }
        self.staged.insert(key, replacement);
        Ok(())
    }

    /// Loads a stream that is about to be re-serialized.
    ///
    /// A read repair that changed content (a lossy decode, a dropped
    /// property) would be written back as if it were the source, so such a
    /// stream is refused here; content-preserving repairs simply rewrite in
    /// canonical form.
    fn load_stream_for_rewrite(&self, kind: Binding) -> Result<Option<Stream>, Error> {
        let stream = self.load_stream(kind)?;
        if let Some(stream) = &stream {
            if !stream.tolerance_report().preserves_content() {
                return Err(Error::lossy_property_set(
                    "the Property Set stream was read with content-changing repairs; refusing to rewrite it",
                ));
            }
        }
        Ok(stream)
    }

    fn load_stream(&self, kind: Binding) -> Result<Option<Stream>, OleError> {
        self.stream_data(kind).map(Stream::parse).transpose()
    }

    /// The current bytes of the stream bound to `kind`: the staged
    /// replacement when there is one, otherwise the source stream; `None`
    /// when the stream is absent or staged for removal.
    pub(crate) fn stream_data(&self, kind: Binding) -> Option<&[u8]> {
        let name = kind.name();
        if let Some((_, staged)) = self.staged.iter().find(|(staged_path, _)| {
            staged_path.len() == 1
                && staged_path
                    .first()
                    .is_some_and(|component| component == name.as_str())
        }) {
            return staged.as_deref();
        }
        self.streams
            .iter()
            .find(|(candidate, _)| candidate.len() == 1 && candidate[0] == name.as_str())
            .map(|(_, data)| data.as_slice())
    }
}

/// Collects every storage path of `ole` in breadth-first order, so a parent
/// always precedes its children.
fn storage_paths(ole: &OleFile<Cursor<&[u8]>>) -> Result<Vec<Vec<String>>, OleError> {
    let max_entries = ole.directory_entry_count();
    let mut storages: Vec<Vec<String>> = Vec::new();
    let mut parent: Vec<String> = Vec::new();
    let mut next = 0;
    loop {
        let mut children = Vec::new();
        ole.visit_directory_entry_refs(&try_path_refs(&parent)?, max_entries, |entry| {
            if entry.entry_type == STGTY_STORAGE {
                let mut path = clone_path(&parent, 1)?;
                path.push(try_clone_string(
                    &entry.name,
                    "property-set editor storage name",
                )?);
                children
                    .try_reserve(1)
                    .map_err(|source| allocation("property-set editor storages", source))?;
                children.push(path);
            }
            Ok::<(), OleError>(())
        })?;
        storages
            .try_reserve(children.len())
            .map_err(|source| allocation("property-set editor storages", source))?;
        storages.extend(children);
        let Some(path) = storages.get(next) else {
            return Ok(storages);
        };
        parent = clone_path(path, 0)?;
        next += 1;
    }
}

fn clone_path(path: &[String], extra: usize) -> Result<Vec<String>, OleError> {
    let mut output = try_vec_with_capacity(
        path.len().saturating_add(extra),
        "property-set editor storage path",
    )?;
    for component in path {
        output.push(try_clone_string(
            component,
            "property-set editor storage path",
        )?);
    }
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::super::super::model::{SUMMARY_INFORMATION_FMTID, Value};
    use super::*;

    const STORAGE_MODIFIED: u64 = 0x01D0_0000_0000_0001;
    /// `Word.Document.8`, `{00020906-0000-0000-C000-000000000046}`.
    const WORD_DOCUMENT_8: [u8; 16] = [
        0x06, 0x09, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x46,
    ];

    /// A Word-like source with an empty root storage, an embedded object
    /// that holds an empty nested storage, and a large host stream.
    fn source_with_empty_storages() -> Vec<u8> {
        let property_set = Stream::new(Section::new(SUMMARY_INFORMATION_FMTID))
            .to_bytes()
            .unwrap();
        let mut writer = OleWriter::new();
        writer.set_root_clsid(WORD_DOCUMENT_8);
        writer
            .create_stream(&["WordDocument"], &[0x5A; 8192])
            .unwrap();
        writer
            .create_stream(&["\u{0005}SummaryInformation"], &property_set)
            .unwrap();
        writer.create_storage(&["Macros"]).unwrap();
        writer.create_storage(&["ObjectPool"]).unwrap();
        writer.create_storage(&["ObjectPool", "_1"]).unwrap();
        writer
            .create_storage(&["ObjectPool", "_1", "ObjectPool"])
            .unwrap();
        writer
            .set_storage_clsid(&["ObjectPool", "_1"], [0x22; 16])
            .unwrap();
        writer
            .set_storage_metadata(&["ObjectPool"], 0, STORAGE_MODIFIED, STORAGE_MODIFIED)
            .unwrap();
        writer
            .create_stream(&["ObjectPool", "_1", "WordDocument"], &[0x33; 600])
            .unwrap();
        let mut output = Cursor::new(Vec::new());
        writer.write_to(&mut output).unwrap();
        output.into_inner()
    }

    #[test]
    fn a_title_edit_keeps_empty_and_nested_storages() {
        let source = source_with_empty_storages();
        let mut editor = Edit::new(source.clone(), OleFileLimits::default()).unwrap();
        editor
            .update(Binding::SummaryInformation, |section| {
                Ok(section.add(2, Value::Lpstr("Edited title".into()))?)
            })
            .unwrap();
        let edited = editor.finish().unwrap();

        let mut before = OleFile::open(Cursor::new(source), OleFileLimits::default()).unwrap();
        let mut after = OleFile::open(Cursor::new(edited), OleFileLimits::default()).unwrap();
        for storage in [
            &["Macros"][..],
            &["ObjectPool"],
            &["ObjectPool", "_1"],
            &["ObjectPool", "_1", "ObjectPool"],
        ] {
            assert!(after.directory_exists(storage), "{storage:?}");
        }
        let nested = after.list_directory_entries(&["ObjectPool"]).unwrap();
        assert_eq!(nested[0].clsid, "22222222-2222-2222-2222-222222222222");
        for stream in [&["WordDocument"][..], &["ObjectPool", "_1", "WordDocument"]] {
            assert_eq!(
                after.open_stream(stream).unwrap(),
                before.open_stream(stream).unwrap(),
                "{stream:?}"
            );
        }
        assert_ne!(
            after.open_stream(&["\u{0005}SummaryInformation"]).unwrap(),
            before.open_stream(&["\u{0005}SummaryInformation"]).unwrap()
        );
        // The directory kept its shape, so the writer reused the source
        // layout: the source directory image, storage timestamps included,
        // and the host stream's sectors are carried over.
        let pool = |file: &OleFile<Cursor<Vec<u8>>>| {
            let roots = file.list_directory_entries(&[]).unwrap();
            let pool = roots
                .iter()
                .find(|entry| entry.name == "ObjectPool")
                .unwrap();
            pool.modified_time
        };
        assert_eq!(pool(&after), STORAGE_MODIFIED);
        let host = |file: &OleFile<Cursor<Vec<u8>>>| {
            let roots = file.list_directory_entries(&[]).unwrap();
            roots
                .iter()
                .find(|entry| entry.name == "WordDocument")
                .unwrap()
                .start_sector
        };
        assert_eq!(host(&after), host(&before));
    }

    /// The byte offset of the directory entry named `name`.
    fn entry_offset(bytes: &[u8], name: &str) -> usize {
        let mut encoded: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        encoded.extend([0, 0]);
        let length = u16::try_from(encoded.len()).unwrap().to_le_bytes();
        (512..bytes.len() - 128)
            .step_by(128)
            .find(|&offset| {
                bytes[offset..].starts_with(&encoded) && bytes[offset + 64..offset + 66] == length
            })
            .unwrap()
    }

    /// A stream CLSID left by the producer makes the source unusable for
    /// layout reuse, but the title edit still keeps the root and storage
    /// class IDs and the storage FILETIMEs, and publishes the stream's CLSID
    /// as all zeroes.
    #[test]
    fn a_title_edit_of_a_source_with_stream_class_id_residue_keeps_directory_identity() {
        let mut source = source_with_empty_storages();
        let host = entry_offset(&source, "WordDocument");
        source[host + 80..host + 96].fill(0xA5);
        let mut editor = Edit::new(source.clone(), OleFileLimits::default()).unwrap();
        editor
            .update(Binding::SummaryInformation, |section| {
                Ok(section.add(2, Value::Lpstr("Edited title".into()))?)
            })
            .unwrap();
        let edited = editor.finish().unwrap();

        let mut before = OleFile::open(Cursor::new(source), OleFileLimits::default()).unwrap();
        let mut after = OleFile::open(Cursor::new(edited), OleFileLimits::default()).unwrap();
        assert!(
            after.tolerance_report().is_clean(),
            "{:?}",
            after.tolerance_report().defects()
        );
        assert_eq!(
            after.root_entry().unwrap().clsid,
            "00020906-0000-0000-C000-000000000046"
        );
        let roots = after.list_directory_entries(&[]).unwrap();
        let pool = roots
            .iter()
            .find(|entry| entry.name == "ObjectPool")
            .unwrap();
        assert_eq!(
            (pool.creation_time, pool.modified_time),
            (STORAGE_MODIFIED, STORAGE_MODIFIED)
        );
        let host = roots
            .iter()
            .find(|entry| entry.name == "WordDocument")
            .unwrap();
        assert!(host.clsid.is_empty());
        let nested = after.list_directory_entries(&["ObjectPool"]).unwrap();
        assert_eq!(nested[0].clsid, "22222222-2222-2222-2222-222222222222");
        assert!(after.directory_exists(&["ObjectPool", "_1", "ObjectPool"]));
        assert!(after.directory_exists(&["Macros"]));
        for stream in [&["WordDocument"][..], &["ObjectPool", "_1", "WordDocument"]] {
            assert_eq!(
                after.open_stream(stream).unwrap(),
                before.open_stream(stream).unwrap()
            );
        }
    }
}
