//! PPT record parser - orchestrates document parsing and text extraction.
//!
//! Based on Apache POI's `HSLFSlideShow` and `QuickButCruddyTextExtractor`.

use crate::consts::RecordType;
use crate::leniency::{RecordFramingDefect, ToleranceReport};
use crate::package::{Error, Result, SourceLimits};
use crate::records::Record;
use crate::records::record::ParseBudget;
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
        data: &Arc<Vec<u8>>,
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
    fn parse_top_level(
        &mut self,
        data: &[u8],
        budget: &mut ParseBudget,
        report: &mut ToleranceReport,
        mut parse: impl FnMut(usize, &mut ParseBudget) -> Result<(Record, usize)>,
    ) -> Result<()> {
        let len = data.len();
        let mut offset = 0;
        // The header at the first offset of the current skip, if any.
        let mut skip: Option<Header> = None;
        while offset + 8 <= len {
            // Inside a skip, only a header whose declared length fits the
            // rest of the stream ends it: a misaligned header that overruns
            // would otherwise be read cut short and swallow the records
            // after it.
            let header = Header::at(data, offset);
            let result = match (&skip, &header) {
                (Some(_), Some(header)) if !header.fits(len) => None,
                _ => Some(parse(offset, budget)),
            };
            match result {
                Some(Ok((record, consumed))) => {
                    if let Some(start) = skip.take() {
                        record_skip(report, start, offset);
                    }
                    // Outside a skip, a record whose declared length overruns
                    // the stream is read cut short at the end of the stream.
                    if let Some(header) = header.filter(|header| !header.fits(len)) {
                        report.record(
                            RecordFramingDefect::TruncatedRecord {
                                record_type: header.record_type,
                                declared_length: header.declared_length,
                                read_bytes: u32::try_from(len - header.offset - 8)
                                    .unwrap_or(u32::MAX),
                            },
                            u32::try_from(header.offset).unwrap_or(u32::MAX),
                        );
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
                        skip = Header::at(data, offset);
                    }
                    offset += 1;
                    if offset + 8 > len {
                        break;
                    }
                },
            }
        }
        if let Some(start) = skip {
            record_skip(report, start, len);
        }

        Ok(())
    }

    /// Parse only the validated live persist objects of an encrypted document,
    /// borrowing their payloads from the decrypted stream.
    #[cfg(feature = "encryption")]
    pub(crate) fn parse_shared_document_at_offsets_with_limits(
        &mut self,
        data: &Arc<Vec<u8>>,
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
        // `extract_all_text` reports no failure of its own, so deferring it
        // cannot defer a refusal.
        let Ok(all_text) = self.extract_all_text() else {
            return Vec::new();
        };

        // For now, treat all text as a single slide
        // Note: Full slide association would require parsing SlideListWithText structure
        if all_text.is_empty() || all_text == "No text content found" {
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

    /// Extract all text content from the document.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn extract_all_text(&self) -> Result<String> {
        let mut text_parts = Vec::new();

        for record in &self.records {
            if let Ok(record_text) = record.extract_text()
                && !record_text.is_empty()
            {
                for line in record_text.lines() {
                    let trimmed = line.trim();
                    if !trimmed.is_empty() {
                        text_parts.push(trimmed.to_string());
                    }
                }
            }
        }

        if text_parts.is_empty() {
            Ok("No text content found".to_string())
        } else {
            Ok(text_parts.join("\n"))
        }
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

/// The fields of the record header at one stream offset.
struct Header {
    offset: usize,
    record_type: u16,
    declared_length: u32,
}

impl Header {
    fn at(data: &[u8], offset: usize) -> Option<Self> {
        let header = data.get(offset..offset.checked_add(8)?)?;
        Some(Self {
            offset,
            record_type: u16::from_le_bytes([header[2], header[3]]),
            declared_length: u32::from_le_bytes([header[4], header[5], header[6], header[7]]),
        })
    }

    /// Whether the declared payload fits a stream of `len` bytes.
    fn fits(&self, len: usize) -> bool {
        usize::try_from(self.declared_length)
            .is_ok_and(|declared| declared <= len - self.offset - 8)
    }
}

/// Record the skip from the header `start` to `end`.
fn record_skip(report: &mut ToleranceReport, start: Header, end: usize) {
    report.record(
        RecordFramingDefect::UnframedBytes {
            record_type: start.record_type,
            declared_length: start.declared_length,
            skipped_bytes: u32::try_from(end - start.offset).unwrap_or(u32::MAX),
        },
        u32::try_from(start.offset).unwrap_or(u32::MAX),
    );
}

impl Default for RecordParser {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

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
                &Arc::new(stream),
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
                &Arc::new(stream),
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
