//! PPT record parser - orchestrates document parsing and text extraction.
//!
//! Based on Apache POI's `HSLFSlideShow` and `QuickButCruddyTextExtractor`.

use crate::consts::RecordType;
use crate::leniency::ToleranceReport;
use crate::package::{Error, Result, SourceLimits};
use crate::records::Record;
use crate::records::record::{FramingHeader, ParseBudget};
use std::sync::{Arc, OnceLock};

/// Parser for PPT binary format that extracts document structure and content.
pub struct RecordParser {
    /// All parsed records
    records: Vec<Record>,
    /// Slide text organized by `SlideAtomsSets` (following POI's architecture),
    /// extracted on first use rather than at every parse.
    slide_atoms_sets: OnceLock<Vec<Vec<u8>>>,
}

impl RecordParser {
    /// Create a new PPT record parser.
    #[must_use]
    pub fn new() -> Self {
        Self {
            records: Vec::new(),
            slide_atoms_sets: OnceLock::new(),
        }
    }

    /// Parse a complete PPT document.
    ///
    /// This method follows POI's parsing approach:
    /// 1. Parse all records in the document
    /// 2. Find the Document record
    /// 3. Extract text from all records
    ///
    /// Parse a complete PPT document with a shared finite record budget.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn parse_document(&mut self, data: &[u8], limits: &SourceLimits) -> Result<()> {
        if data.is_empty() {
            return Ok(());
        }
        let mut budget = ParseBudget::new(*limits, data.len())?;
        // This report-less convenience applies the same skips without
        // enumerating them.
        let mut report = ToleranceReport::default();
        self.parse_top_level(data, &mut budget, &mut report, |offset, budget| {
            Record::parse_with_budget(data, offset, false, budget)
        })
    }

    /// Parse a complete PPT document whose record payloads borrow `data`,
    /// recording every skipped top-level record in `report`.
    ///
    /// The record tree is value-identical to [`Self::parse_document`]
    /// on the same bytes; only the payload storage differs, so no payload byte
    /// is copied at any nesting level.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub(crate) fn parse_shared_document_with_limits(
        &mut self,
        data: &Arc<crate::records::DocumentStream>,
        limits: SourceLimits,
        report: &mut ToleranceReport,
    ) -> Result<()> {
        if data.is_empty() {
            return Ok(());
        }
        let mut budget = ParseBudget::new(limits, data.len())?;
        self.parse_top_level(data, &mut budget, report, |offset, budget| {
            Record::parse_shared_with_budget(data, offset, false, budget)
        })
    }

    /// The lenient top-level record loop shared by both payload sources.
    ///
    /// The loop and the child-record loop of every container it parses
    /// record each run of bytes they skip and each record they read cut
    /// short in `report` ([`crate::leniency::RecordFramingDefect`]).
    fn parse_top_level(
        &mut self,
        data: &[u8],
        budget: &mut ParseBudget,
        report: &mut ToleranceReport,
        mut parse: impl FnMut(usize, &mut ParseBudget) -> Result<(Record, usize)>,
    ) -> Result<()> {
        budget.collect_framing();
        let result = self.parse_top_level_records(data, budget, &mut parse);
        if let Some(framing) = budget.take_framing() {
            report.append(&framing);
        }
        result
    }

    fn parse_top_level_records(
        &mut self,
        data: &[u8],
        budget: &mut ParseBudget,
        mut parse: impl FnMut(usize, &mut ParseBudget) -> Result<(Record, usize)>,
    ) -> Result<()> {
        let len = data.len();
        let mut offset = 0;
        // The header at the first offset of the current skip, if any.
        let mut skip: Option<FramingHeader> = None;
        while offset + 8 <= len {
            // Inside a skip, only a header whose declared length fits the
            // rest of the stream ends it: a misaligned header that overruns
            // would otherwise be read cut short and swallow the records
            // after it.
            let header = FramingHeader::at(data, offset);
            let result = match (&skip, &header) {
                (Some(_), Some(header)) if !header.fits(len) => None,
                _ => Some(parse(offset, budget)),
            };
            match result {
                Some(Ok((record, consumed))) => {
                    if let Some(start) = skip.take() {
                        budget.record_framing(start.unframed(offset), start.offset);
                    }
                    // Outside a skip, a record whose declared length overruns
                    // the stream is read cut short at the end of the stream.
                    if let Some(header) = header.filter(|header| !header.fits(len)) {
                        budget.record_framing(header.truncated(len), header.offset);
                    }
                    self.records
                        .try_reserve(1)
                        .map_err(|_err| Error::AllocationFailed("PPT top-level record table"))?;
                    self.records.push(record);
                    offset += consumed;

                    if consumed == 0 {
                        break;
                    }
                },
                Some(Err(
                    error @ (Error::Limit { .. }
                    | Error::InvalidLimit { .. }
                    | Error::ResourceLimit(_)
                    | Error::AllocationFailed(_)),
                )) => {
                    return Err(error);
                },
                Some(Err(_)) | None => {
                    if skip.is_none() {
                        skip = header;
                    }
                    offset += 1;
                    if offset + 8 > len {
                        break;
                    }
                },
            }
        }
        // A skip that runs to the end of the stream, including a tail of
        // fewer than eight bytes no header fits in.
        match skip {
            Some(start) => budget.record_framing(start.unframed(len), start.offset),
            None if offset < len => {
                let tail = FramingHeader {
                    offset,
                    record_type: 0,
                    declared_length: 0,
                };
                budget.record_framing(tail.unframed(len), offset);
            },
            None => {},
        }

        Ok(())
    }

    /// Parse only the validated live persist objects of an encrypted document,
    /// borrowing their payloads from the decrypted stream.
    #[cfg(feature = "encryption")]
    pub(crate) fn parse_shared_document_at_offsets_with_limits(
        &mut self,
        data: &Arc<crate::records::DocumentStream>,
        offsets: &[usize],
        limits: SourceLimits,
    ) -> Result<()> {
        let mut budget = ParseBudget::new(limits, data.len())?;
        for &offset in offsets {
            let (record, _) = Record::parse_shared_with_budget(data, offset, true, &mut budget)?;
            self.records
                .try_reserve(1)
                .map_err(|_err| Error::AllocationFailed("PPT live-record table"))?;
            self.records.push(record);
        }
        Ok(())
    }

    /// Extract slide text from the document.
    /// Based on POI's `QuickButCruddyTextExtractor` approach.
    fn extract_slide_text_from_document(&self) -> Vec<Vec<u8>> {
        let all_text = self.all_text();

        // For now, treat all text as a single slide
        // Note: Full slide association would require parsing SlideListWithText structure
        if all_text.is_empty() {
            return Vec::new();
        }
        vec![all_text.into_bytes()]
    }

    /// Get all slide text data extracted from the document.
    ///
    /// The text is extracted on the first call and cached, rather than at every
    /// parse; the value is the same either way.
    #[must_use]
    pub fn slides(&self) -> &[Vec<u8>] {
        self.slide_atoms_sets
            .get_or_init(|| self.extract_slide_text_from_document())
    }

    /// Get the number of slides in the document.
    #[must_use]
    pub fn slide_count(&self) -> usize {
        self.slides().len()
    }

    /// Find a record of a specific type.
    #[must_use]
    pub fn find_record(&self, record_type: RecordType) -> Option<&Record> {
        self.records
            .iter()
            .find(|record| record.record_type == record_type)
    }

    /// The top-level record admitted at this exact header offset. Both the
    /// stream walk and the encrypted live-offset walk visit records in order.
    pub(crate) fn shared_record_at(&self, offset: usize) -> Option<&Record> {
        let start = offset.checked_add(8)?;
        let index = self
            .records
            .binary_search_by_key(&Some(start), |r| r.data.stream_start())
            .ok()?;
        self.records.get(index)
    }

    /// A persist reference may point inside a skipped or differently framed
    /// top-level record. In that case parse at its offset with the same limits.
    pub(crate) fn record_at(
        &self,
        stream: &[u8],
        offset: usize,
        limits: &SourceLimits,
    ) -> Result<std::borrow::Cow<'_, Record>> {
        if let Some(record) = self.shared_record_at(offset) {
            return Ok(std::borrow::Cow::Borrowed(record));
        }
        Record::parse(stream, offset, limits).map(|(r, _)| std::borrow::Cow::Owned(r))
    }

    /// Get all records recursively as owned clones.
    ///
    /// This explicit copying view preserves the complete record tree for
    /// callers that need ownership. Use [`Self::find_records_ref`] when a
    /// zero-copy borrowed view is sufficient.
    #[must_use]
    pub fn find_records_owned(&self) -> Vec<Record> {
        // Collect all records recursively
        let mut all_records = Vec::new();
        Self::collect_records_recursive(&self.records, &mut all_records);
        all_records
    }

    /// Get all record references recursively (zero-copy version).
    ///
    /// # Performance
    ///
    /// - Zero-copy: returns references instead of cloning records
    /// - Significantly faster than `find_records_owned()` for large presentations
    /// - Preferred method for building persist mappings and iterating records
    #[must_use]
    pub fn find_records_ref(&self) -> Vec<&Record> {
        let mut all_records = Vec::new();
        Self::collect_records_recursive_ref(&self.records, &mut all_records);
        all_records
    }

    /// Collect all record references with fallible traversal allocation.
    pub(crate) fn try_find_records_ref(&self) -> Result<Vec<&Record>> {
        let mut all_records = Vec::new();
        let mut pending = Vec::new();
        pending
            .try_reserve_exact(self.records.len())
            .map_err(|_err| Error::AllocationFailed("PPT record traversal stack"))?;
        pending.extend(self.records.iter().rev());
        while let Some(record) = pending.pop() {
            all_records
                .try_reserve(1)
                .map_err(|_err| Error::AllocationFailed("PPT record reference table"))?;
            all_records.push(record);
            pending
                .try_reserve(record.children.len())
                .map_err(|_err| Error::AllocationFailed("PPT record traversal stack"))?;
            pending.extend(record.children.iter().rev());
        }
        Ok(all_records)
    }

    /// Recursively collect all records including children (cloning version).
    fn collect_records_recursive(records: &[Record], collector: &mut Vec<Record>) {
        for record in records {
            collector.push(record.clone());
            if !record.children.is_empty() {
                Self::collect_records_recursive(&record.children, collector);
            }
        }
    }

    /// Recursively collect all record references including children (zero-copy).
    fn collect_records_recursive_ref<'a>(records: &'a [Record], collector: &mut Vec<&'a Record>) {
        let mut pending: Vec<&Record> = records.iter().rev().collect();
        while let Some(record) = pending.pop() {
            collector.push(record);
            pending.extend(record.children.iter().rev());
        }
    }

    /// Find all records matching a specific type (filtered).
    pub fn filter_records(&self, record_type: RecordType) -> impl Iterator<Item = &Record> {
        self.records
            .iter()
            .filter(move |record| record.record_type == record_type)
    }

    /// Extract all text content from the document, one trimmed line per
    /// text line; a document without text gives an empty string.
    ///
    /// # Errors
    ///
    /// Never fails: every text atom payload decodes.
    pub fn extract_all_text(&self) -> Result<String> {
        Ok(self.all_text())
    }

    /// [`Self::extract_all_text`], which cannot fail.
    fn all_text(&self) -> String {
        let mut text_parts = Vec::new();
        for record in &self.records {
            for line in record.text().lines() {
                let trimmed = line.trim();
                if !trimmed.is_empty() {
                    text_parts.push(trimmed.to_string());
                }
            }
        }
        text_parts.join("\n")
    }

    /// Extract text content from slide data.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn extract_text_from_slide_data(slide_data: &[u8]) -> Result<String> {
        if slide_data.is_empty() {
            return Ok(String::new());
        }

        String::from_utf8(slide_data.to_vec())
            .map_err(|e| Error::InvalidFormat(format!("Invalid UTF-8 in slide text: {e}")))
    }
}

impl Default for RecordParser {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::leniency::RecordFramingDefect;

    #[test]
    fn persist_lookup_borrows_the_exact_top_level_record_or_parses_at_the_reference() {
        use std::borrow::Cow;
        let atom = header(0, RecordType::EndDocument.as_u16(), 0);
        let mut document = header(15, RecordType::Document.as_u16(), atom.len() as u32);
        document.extend_from_slice(&atom);
        let second = document.len();
        let stream = Arc::new(crate::records::DocumentStream::Owned(
            [document.as_slice(), document.as_slice()].concat(),
        ));
        let limits = SourceLimits::default();
        let mut parser = RecordParser::new();
        parser
            .parse_shared_document_with_limits(&stream, limits, &mut ToleranceReport::default())
            .unwrap();
        for (index, offset) in [(0, 0), (1, second)] {
            let Cow::Borrowed(record) = parser.record_at(&stream, offset, &limits).unwrap() else {
                panic!("an admitted top-level record should be borrowed");
            };
            assert!(std::ptr::eq(record, &parser.records[index]));
        }
        let nested = parser.record_at(&stream, second + 8, &limits).unwrap();
        assert!(matches!(nested, Cow::Owned(_)));
        assert_eq!(nested.record_type, RecordType::EndDocument);
        assert!(parser.record_at(&stream, stream.len(), &limits).is_err());
    }

    /// An 8-byte record header.
    fn header(version_instance: u16, record_type: u16, length: u32) -> Vec<u8> {
        let mut out = version_instance.to_le_bytes().to_vec();
        out.extend_from_slice(&record_type.to_le_bytes());
        out.extend_from_slice(&length.to_le_bytes());
        out
    }

    /// A `CString` atom holding `text`.
    fn atom(text: &[u8]) -> Vec<u8> {
        let mut out = header(0, 0x0FBA, u32::try_from(text.len()).unwrap());
        out.extend_from_slice(text);
        out
    }

    fn parse(stream: Vec<u8>) -> (RecordParser, ToleranceReport) {
        let mut parser = RecordParser::new();
        let mut report = ToleranceReport::default();
        parser
            .parse_shared_document_with_limits(
                &Arc::new(stream.into()),
                SourceLimits::default(),
                &mut report,
            )
            .unwrap();
        (parser, report)
    }

    fn framing(report: &ToleranceReport) -> Vec<(RecordFramingDefect, u32)> {
        report
            .defects()
            .iter()
            .filter_map(|entry| match entry.defect {
                crate::leniency::Defect::RecordFraming(defect) => Some((defect, entry.context)),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn zero_padding_before_a_real_record_is_skipped_up_to_that_record() {
        // The damaged-file pattern: zero padding, then a real record. The
        // padding's first header declares about 3 GB; a header two bytes on
        // declares about 68 MB, under the payload limit, and would swallow
        // the record after it if a header that overruns could end the skip.
        let first = atom(b"first");
        let last = atom(b"last");
        let mut stream = first.clone();
        stream.extend_from_slice(&[0; 5]);
        stream.extend_from_slice(&last);
        let (parser, report) = parse(stream);
        let records = parser.find_records_ref();
        assert_eq!(records.len(), 2, "{records:?}");
        assert_eq!(&*records[1].data, b"last");
        assert_eq!(
            framing(&report),
            [(
                RecordFramingDefect::UnframedBytes {
                    record_type: 0,
                    declared_length: 0xBA00_0000,
                    skipped_bytes: 5,
                },
                u32::try_from(first.len()).unwrap(),
            )]
        );
    }

    #[test]
    fn a_last_record_cut_short_by_the_stream_end_is_recorded() {
        let first = atom(b"first");
        let mut stream = first.clone();
        stream.extend_from_slice(&header(0, 0x0FBA, 100));
        stream.extend_from_slice(b"held");
        let (parser, report) = parse(stream);
        assert_eq!(parser.find_records_ref().len(), 2);
        assert_eq!(
            framing(&report),
            [(
                RecordFramingDefect::TruncatedRecord {
                    record_type: 0x0FBA,
                    declared_length: 100,
                    read_bytes: 4,
                },
                u32::try_from(first.len()).unwrap(),
            )]
        );
    }

    /// A `DocumentContainer` holding `children`.
    fn document(children: &[u8]) -> Vec<u8> {
        let mut out = header(0x000F, 0x03E8, u32::try_from(children.len()).unwrap());
        out.extend_from_slice(children);
        out
    }

    #[test]
    fn bytes_a_container_skips_are_recorded() {
        // A child header that ends the container but declares a payload the
        // container does not hold does not frame; the loop skips it to the
        // container's end.
        let first = atom(b"first");
        let mut children = first.clone();
        children.extend_from_slice(&header(0, 0x0FBA, 4));
        let (parser, report) = parse(document(&children));
        assert_eq!(parser.find_records_ref()[0].children.len(), 1);
        assert_eq!(
            framing(&report),
            [(
                RecordFramingDefect::UnframedBytes {
                    record_type: 0x0FBA,
                    declared_length: 4,
                    skipped_bytes: 8,
                },
                u32::try_from(8 + first.len()).unwrap(),
            )]
        );
    }

    #[test]
    fn a_child_cut_short_and_a_container_tail_are_recorded() {
        // A child declaring more than its container holds is read cut short.
        let mut children = atom(b"kept");
        let short_at = 8 + children.len();
        children.extend_from_slice(&header(0, 0x0FBA, 10));
        children.extend_from_slice(b"abc");
        let (_, report) = parse(document(&children));
        assert_eq!(
            framing(&report),
            [(
                RecordFramingDefect::TruncatedRecord {
                    record_type: 0x0FBA,
                    declared_length: 10,
                    read_bytes: 3,
                },
                u32::try_from(short_at).unwrap(),
            )]
        );

        // Fewer than eight bytes after the last child frame no record.
        let mut children = atom(b"kept");
        let tail_at = 8 + children.len();
        children.extend_from_slice(&[1, 2, 3]);
        let (_, report) = parse(document(&children));
        assert_eq!(
            framing(&report),
            [(
                RecordFramingDefect::UnframedBytes {
                    record_type: 0,
                    declared_length: 0,
                    skipped_bytes: 3,
                },
                u32::try_from(tail_at).unwrap(),
            )]
        );
    }

    #[test]
    fn a_conforming_container_records_nothing() {
        let mut children = atom(b"one");
        children.extend_from_slice(&atom(b"two"));
        let (parser, report) = parse(document(&children));
        assert_eq!(parser.find_records_ref()[0].children.len(), 2);
        assert!(report.is_clean());
    }

    #[test]
    fn a_child_record_beyond_the_payload_limit_keeps_the_limit_error() {
        // The child loop records nothing, so a nested length above the
        // payload limit stays a limit error rather than a silent skip.
        let child = header(0, 0x0FBA, 0x7000_0000);
        let mut stream = header(0x000F, 0x03E8, u32::try_from(child.len()).unwrap());
        stream.extend_from_slice(&child);
        let mut parser = RecordParser::new();
        let error = parser
            .parse_shared_document_with_limits(
                &Arc::new(stream.into()),
                SourceLimits::default(),
                &mut ToleranceReport::default(),
            )
            .unwrap_err();
        assert!(
            matches!(
                error,
                Error::Limit {
                    kind: crate::SourceLimitKind::RecordPayloadBytes,
                    ..
                }
            ),
            "{error:?}"
        );
    }

    #[test]
    fn test_parser_creation() {
        let parser = RecordParser::new();
        assert_eq!(parser.slide_count(), 0);
        assert!(parser.slides().is_empty());
    }

    #[test]
    fn owned_record_view_preserves_the_complete_clone_traversal() {
        fn record(
            record_type: RecordType,
            version: u16,
            instance: u16,
            data: &[u8],
            children: Vec<Record>,
        ) -> Record {
            Record {
                record_type,
                record_type_raw: record_type.as_u16(),
                version,
                instance,
                data_length: u32::try_from(data.len()).expect("small test payload"),
                data: data.into(),
                children,
            }
        }

        let text = record(RecordType::TextCharsAtom, 0, 0, &[0x41, 0x00], Vec::new());
        let slide = record(RecordType::Slide, 0x0f, 2, &[], vec![text.clone()]);
        let metadata = record(
            RecordType::TextHeaderAtom,
            0,
            0,
            &[0x09, 0x00, 0x00, 0x00],
            Vec::new(),
        );
        let document = record(
            RecordType::Document,
            0x0f,
            1,
            &[],
            vec![slide.clone(), metadata.clone()],
        );
        let expected = vec![document.clone(), slide, text, metadata];
        let parser = RecordParser {
            records: vec![document],
            slide_atoms_sets: OnceLock::new(),
        };

        let owned = parser.find_records_owned();
        drop(parser);

        assert_eq!(owned, expected);
        assert_eq!(owned[0].record_type, RecordType::Document);
        assert_eq!(owned[0].children[0].record_type, RecordType::Slide);
        assert_eq!(owned[2].record_type, RecordType::TextCharsAtom);
        assert_eq!(owned[2].data.as_slice(), &[0x41, 0x00]);
        assert_eq!(owned[3].record_type, RecordType::TextHeaderAtom);
        assert_eq!(owned[3].data.as_slice(), &[0x09, 0x00, 0x00, 0x00]);
    }

    #[test]
    fn document_parser_shares_count_across_top_level_records() {
        let mut data = Vec::new();
        for _ in 0..2 {
            data.extend_from_slice(&0u16.to_le_bytes());
            data.extend_from_slice(&0x2222u16.to_le_bytes());
            data.extend_from_slice(&0u32.to_le_bytes());
        }
        let mut parser = RecordParser::new();
        let error = parser
            .parse_document(
                &data,
                &SourceLimits {
                    max_records: 1,
                    ..SourceLimits::default()
                },
            )
            .unwrap_err();
        assert!(matches!(
            error,
            Error::Limit {
                kind: crate::SourceLimitKind::Events,
                ..
            }
        ));
    }
}
