use super::directory::{SlideDirectory, SlideDirectoryEntry};
use super::notes::{NoteDescriptor, NoteReferenceError};
use crate::consts::RecordType;
/// `SlideFactory` - Creates slides from persist mapping with zero-copy parsing.
///
/// High-performance implementation using lifetimes to avoid data copying.
use crate::package::{Error, Result, SourceLimits};
use crate::persist::PersistMapping;
use crate::records::{PayloadStore, Record};
use std::sync::Arc;

/// Factory for creating slides from document data using persist mapping.
///
/// # Performance
///
/// - Zero-copy: Borrows from original document data
/// - Lazy evaluation: Slides created on-demand via iterator
/// - Minimal allocations: Direct slice access
pub struct SlideFactory<'doc> {
    /// Where the per-slide re-parse reads the document stream, and takes each
    /// record's payload bytes from
    source: PayloadStore<'doc>,
    /// Persist ID to byte offset mapping
    persist_mapping: &'doc PersistMapping,
    /// The slide directory, which also holds the presentation's notes index, so
    /// a factory parses nothing but the slides it is asked for
    slide_directory: &'doc SlideDirectory,
    source_limits: SourceLimits,
}

impl<'doc> SlideFactory<'doc> {
    /// Create a new slide factory.
    #[inline]
    #[must_use]
    pub fn new(
        doc_data: &'doc [u8],
        persist_mapping: &'doc PersistMapping,
        slide_directory: &'doc SlideDirectory,
    ) -> Self {
        Self::new_with_limits(
            doc_data,
            persist_mapping,
            slide_directory,
            SourceLimits::default(),
        )
    }

    pub(crate) fn new_with_limits(
        doc_data: &'doc [u8],
        persist_mapping: &'doc PersistMapping,
        slide_directory: &'doc SlideDirectory,
        source_limits: SourceLimits,
    ) -> Self {
        Self::from_source(
            PayloadStore::Owned(doc_data),
            persist_mapping,
            slide_directory,
            source_limits,
        )
    }

    /// Create a factory whose per-slide re-parse borrows `document` instead of
    /// copying every record's payload out of it.
    ///
    /// The records this factory returns are value-identical to the ones
    /// [`Self::new_with_limits`] returns for the same bytes: the same offsets
    /// are parsed with the same budget and the same limits, and only the
    /// payload storage differs.
    pub(crate) fn new_shared_with_limits(
        document: &'doc Arc<Vec<u8>>,
        persist_mapping: &'doc PersistMapping,
        slide_directory: &'doc SlideDirectory,
        source_limits: SourceLimits,
    ) -> Self {
        Self::from_source(
            PayloadStore::Shared(document),
            persist_mapping,
            slide_directory,
            source_limits,
        )
    }

    fn from_source(
        source: PayloadStore<'doc>,
        persist_mapping: &'doc PersistMapping,
        slide_directory: &'doc SlideDirectory,
        source_limits: SourceLimits,
    ) -> Self {
        Self {
            source,
            persist_mapping,
            slide_directory,
            source_limits,
        }
    }

    /// Get all slide persist IDs in sorted order (filtered to only Slide records).
    pub fn slide_ids(&self) -> Vec<u32> {
        self.slide_directory
            .entries()
            .iter()
            .map(SlideDirectoryEntry::persist_id)
            .collect()
    }

    /// Parse a slide at the given persist ID.
    ///
    /// # Performance
    ///
    /// - Zero-copy: Returns `SlideData` borrowing from `doc_data`
    /// - No intermediate buffers
    /// - Direct record parsing at offset
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn parse_slide(&self, persist_id: u32) -> Result<SlideData<'doc>> {
        let offset = self.persist_mapping.get_offset(persist_id).ok_or_else(|| {
            Error::InvalidFormat(format!("No offset found for persist_id {persist_id}"))
        })?;

        let entry = self
            .slide_directory
            .get_by_persist_id(persist_id)
            .ok_or_else(|| {
                Error::InvalidFormat(format!(
                    "persist ID {persist_id} is not a logical presentation slide"
                ))
            })?;
        self.parse_slide_at_offset(offset, entry)
    }

    /// Parse slide record at specific byte offset.
    fn parse_slide_at_offset(
        &self,
        offset: u32,
        entry: &'doc SlideDirectoryEntry,
    ) -> Result<SlideData<'doc>> {
        let record = self.parse_slide_record(offset)?;

        let note_descriptor = self.slide_directory.notes_index().descriptor(
            &record,
            entry.slide_id(),
            self.persist_mapping,
        );

        Ok(SlideData {
            persist_id: entry.persist_id(),
            slide_id: entry.slide_id(),
            slide_list_text: entry.list_text().to_string(),
            outline_text_interactions: entry.outline_text_interactions().to_vec(),
            outline_text_refs: entry.outline_text_refs().to_vec(),
            outline_text_bodies: entry.outline_text_bodies(),
            offset: offset as usize,
            record,
            doc_data: self.source,
            note_descriptor,
            source_limits: self.source_limits,
        })
    }

    pub(crate) fn record_for_entry(&self, entry: &SlideDirectoryEntry) -> Result<Record> {
        let persist_id = entry.persist_id();
        let offset = self.persist_mapping.get_offset(persist_id).ok_or_else(|| {
            Error::InvalidFormat(format!("No offset found for persist_id {persist_id}"))
        })?;
        self.parse_slide_record(offset)
    }

    fn parse_slide_record(&self, offset: u32) -> Result<Record> {
        let offset_usize = offset as usize;

        if offset_usize + 8 > self.source.bytes().len() {
            return Err(Error::Corrupted(format!(
                "Offset {offset_usize} exceeds document length"
            )));
        }

        // Parse the Slide record at this offset
        let (record, _consumed) =
            Record::parse_from_store_with_limits(self.source, offset_usize, self.source_limits)?;

        if record.record_type != RecordType::Slide {
            return Err(Error::InvalidFormat(format!(
                "Expected Slide record, got {:?}",
                record.record_type
            )));
        }

        Ok(record)
    }

    /// Create iterator over all slides.
    ///
    /// # Performance
    ///
    /// - Lazy: Slides parsed only when iterated
    /// - No allocation until iteration begins
    /// - Short-circuits on error
    pub fn slides(&self) -> impl Iterator<Item = Result<SlideData<'doc>>> + '_ {
        self.slide_ids()
            .into_iter()
            .map(move |persist_id| self.parse_slide(persist_id))
    }
}

/// Parsed slide data with zero-copy references.
///
/// # Lifetimes
///
/// Borrows from the original document data ('doc lifetime).
#[derive(Debug)]
pub struct SlideData<'doc> {
    /// Persist ID for this slide
    pub persist_id: u32,
    /// Stable `SlideId` from `SlidePersistAtom`.
    pub slide_id: u32,
    /// Text records associated with this slide in `SlideListWithText`.
    pub(crate) slide_list_text: String,
    /// Range-anchored actions from `SlideListWithText` text bodies.
    pub(crate) outline_text_interactions: Vec<crate::TextBodyInteractions>,
    pub(crate) outline_text_refs: Vec<crate::OutlineTextRef>,
    /// The slide's slide-list text bodies, borrowed from the directory.
    pub(crate) outline_text_bodies: &'doc [crate::OutlineTextBody],
    /// Byte offset in document stream
    pub offset: usize,
    /// Parsed Slide record
    pub record: Record,
    /// The complete document data, and where per-slide re-parses take their
    /// payload bytes from (for lazy speaker-notes parsing)
    doc_data: PayloadStore<'doc>,
    pub(crate) note_descriptor: std::result::Result<Option<NoteDescriptor>, NoteReferenceError>,
    pub(crate) source_limits: SourceLimits,
}

impl<'doc> SlideData<'doc> {
    /// Get the `SlideAtom` child record containing layout/master info.
    #[inline]
    #[must_use]
    pub fn slide_atom(&self) -> Option<&Record> {
        self.record.find_child(RecordType::SlideAtom)
    }

    /// Get the `PPDrawing` child record containing shapes.
    #[inline]
    #[must_use]
    pub fn ppdrawing(&self) -> Option<&Record> {
        self.record.find_child(RecordType::PPDrawing)
    }

    /// Check if this slide has drawing data (shapes).
    #[inline]
    #[must_use]
    pub fn has_shapes(&self) -> bool {
        self.ppdrawing().is_some()
    }

    /// Get reference to document data for advanced parsing.
    #[inline]
    #[must_use]
    pub fn doc_data(&self) -> &'doc [u8] {
        self.doc_data.bytes()
    }

    /// The document stream, and where a re-parse of it takes payload bytes
    /// from.
    pub(crate) fn source(&self) -> PayloadStore<'doc> {
        self.doc_data
    }

    /// Create a `SlideData` instance for testing purposes.
    ///
    /// # Note
    ///
    /// This is only available in test builds.
    #[cfg(test)]
    #[must_use]
    pub fn new_for_test(
        persist_id: u32,
        offset: usize,
        record: Record,
        doc_data: &'doc [u8],
    ) -> Self {
        Self {
            persist_id,
            slide_id: persist_id,
            slide_list_text: String::new(),
            outline_text_interactions: Vec::new(),
            outline_text_refs: Vec::new(),
            outline_text_bodies: &[],
            offset,
            record,
            doc_data: PayloadStore::Owned(doc_data),
            note_descriptor: Ok(None),
            source_limits: SourceLimits::default(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_slide_factory_creation() {
        let doc_data = vec![0u8; 1024];
        let mapping = PersistMapping::new();

        let directory = SlideDirectory::new_for_test(0);
        let factory = SlideFactory::new(&doc_data, &mapping, &directory);
        assert_eq!(factory.slide_ids().len(), 0);
    }
}
