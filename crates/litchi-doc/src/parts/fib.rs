use super::super::package::{Error as PackageError, Result};
/// File Information Block (FIB) parser for DOC files.
///
/// The FIB is located at the beginning of the `WordDocument` stream and contains
/// critical information about the document structure, including:
/// - File format version
/// - Which table stream to use (0Table or 1Table)
/// - Pointers to various data structures
/// - Document flags and properties
use crate::body_text::Story;
use std::sync::Arc;
use zerocopy::{FromBytes, LE, U16, U32};

/// Minimum FIB size in bytes (the base FIB structure)
const FIB_BASE_SIZE: usize = 32;
/// Offset of `cbRgFcLcb` in Word 97 and newer FIBs.
const TABLE_POINTER_COUNT_OFFSET: usize = 152;
/// Offset of the first `FibRgFcLcb` pair in Word 97 and newer FIBs.
const TABLE_POINTERS_OFFSET: usize = 154;
/// Word 6/95 omit `cbRgFcLcb` and contain this fixed number of pairs.
const LEGACY_TABLE_POINTER_COUNT: u16 = 74;
/// One `fc`/`lcb` pair consists of two 32-bit integers.
const TABLE_POINTER_SIZE: usize = 8;
/// Word 8 and newer use the counted `FibRgFcLcb` representation.
const COUNTED_TABLE_POINTER_NFIB: u16 = 0x0069;

/// `nFib` of the first Word 97 binary format, the earliest release MS-DOC
/// describes. Anything lower is a Word 6.0/95 file with a different layout.
pub const WORD_97_NFIB: u16 = 0x00C1;

/// A retained WordDocument or Data stream. A contiguous span is
/// possible only for an immutable, unencrypted compound file.
pub(crate) enum StreamBytes {
    Owned(Vec<u8>),
    Shared(litchi_cfb::ContiguousStream),
}

impl std::ops::Deref for StreamBytes {
    type Target = [u8];

    fn deref(&self) -> &[u8] {
        match self {
            Self::Owned(bytes) => bytes,
            Self::Shared(span) => span.as_ref(),
        }
    }
}

/// File Information Block.
///
/// The FIB is the primary metadata structure in a DOC file.
/// It's located at offset 0 in the `WordDocument` stream.
///
/// # Structure (simplified)
///
/// - Bytes 0-1: wIdent (magic number, should be 0xA5EC)
/// - Bytes 2-3: nFib (version number)
/// - Bytes 10-11: flags (including which table stream to use)
/// - Bytes 32+: Variable length fields pointing to data structures
#[derive(Clone)]
pub struct FileInformationBlock {
    /// File format version
    nfib: u16,
    /// Flags including encryption, table stream selection, etc.
    flags: u16,
    /// XOR password verifier or size of the clear table-stream encryption header.
    l_key: u32,
    /// Whether to use 1Table (true) or 0Table (false)
    which_table_stream: bool,
    /// Language ID
    lid: u16,
    /// Number of complete table pointers, absent if the declared array is truncated.
    table_pointer_count: Option<u16>,
    /// `WordDocument` bytes this FIB reads through, shared with whoever owns them.
    stream: Arc<StreamBytes>,
    /// Byte offset of this FIB within `stream`.
    offset: usize,
}

impl std::fmt::Debug for FileInformationBlock {
    /// Prints the FIB's own bytes, not the shared stream that carries them.
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("FileInformationBlock")
            .field("nfib", &self.nfib)
            .field("flags", &self.flags)
            .field("l_key", &self.l_key)
            .field("which_table_stream", &self.which_table_stream)
            .field("lid", &self.lid)
            .field("data", &self.data())
            .finish()
    }
}

impl FileInformationBlock {
    /// Parse a FIB from the `WordDocument` stream.
    ///
    /// # Arguments
    ///
    /// * `word_document` - The `WordDocument` stream data
    ///
    /// # Returns
    ///
    /// A parsed FIB or an error if the data is invalid.
    pub fn parse(word_document: &[u8]) -> Result<Self> {
        Self::parse_at(word_document, 0)
    }

    /// Parse a FIB at an explicit byte offset in the `WordDocument` stream.
    ///
    /// Secondary glossary FIBs are addressed by `FibBase.pnNext * 512`.
    /// The returned object owns only the suffix beginning at the requested FIB,
    /// rather than copying the prefix that precedes it.
    pub fn parse_at(word_document: &[u8], offset: usize) -> Result<Self> {
        let data = word_document.get(offset..).ok_or_else(|| {
            PackageError::Corrupted(format!(
                "FIB offset {offset} is beyond the WordDocument stream"
            ))
        })?;
        Self::parse_shared(Arc::new(StreamBytes::Owned(data.to_vec())), 0)
    }

    /// Parse a FIB at a byte offset in a `WordDocument` stream the caller shares.
    ///
    /// The returned object reads through the shared stream instead of copying
    /// the suffix that begins at the requested FIB. `raw_data` still yields
    /// exactly that suffix, so every reader sees the same bytes as
    /// [`Self::parse_at`] would have handed it.
    pub(crate) fn parse_shared(word_document: Arc<StreamBytes>, offset: usize) -> Result<Self> {
        let data = word_document.get(offset..).ok_or_else(|| {
            PackageError::Corrupted(format!(
                "FIB offset {offset} is beyond the WordDocument stream"
            ))
        })?;
        if data.len() < FIB_BASE_SIZE {
            return Err(PackageError::Corrupted(
                "WordDocument stream too short for FIB".to_string(),
            ));
        }

        // Read the base FIB fields (little-endian)
        let magic = U16::<LE>::read_from_bytes(&data[0..2]).map_or(0, U16::get);
        let nfib = U16::<LE>::read_from_bytes(&data[2..4]).map_or(0, U16::get);
        let lid = U16::<LE>::read_from_bytes(&data[6..8]).map_or(0, U16::get);
        let flags = U16::<LE>::read_from_bytes(&data[10..12]).map_or(0, U16::get);
        let l_key = U32::<LE>::read_from_bytes(&data[14..18]).map_or(0, U32::get);

        // Validate magic number
        if magic != 0xA5EC && magic != 0xA5DC {
            // 0xA5DC for Word 6.0/95, 0xA5EC for Word 97+
            return Err(PackageError::InvalidFormat(format!(
                "Invalid FIB magic number: 0x{magic:04X}"
            )));
        }

        // Extract which table stream to use (bit 9 of flags at offset 0x0A)
        // This is the fWhichTblStm flag
        let which_table_stream = (flags & 0x0200) != 0;

        let fib = Self {
            nfib,
            flags,
            l_key,
            which_table_stream,
            lid,
            table_pointer_count: Self::validated_pointer_count(nfib, data),
            stream: word_document,
            offset,
        };
        // Encrypted streams expose only the clear base, and earlier Word
        // versions use a different layout for the story counts.
        if nfib >= WORD_97_NFIB && !fib.is_encrypted() && fib.get_document_parts_end().is_none() {
            return Err(PackageError::Corrupted(
                "Combined subdocument character counts exceed the character-position range".into(),
            ));
        }
        Ok(fib)
    }

    /// The FIB's own bytes: the shared stream from this FIB's offset onwards.
    #[inline]
    fn data(&self) -> &[u8] {
        self.stream.get(self.offset..).unwrap_or_default()
    }

    /// Get the file format version.
    ///
    /// Common values:
    /// - 0x0065 (101): Word 6.0
    /// - 0x0068 (104): Word 95
    /// - 0x00C1 (193): Word 97 through Word 2003
    /// - 0x0101 (257): Word 2007
    /// - 0x0112 (274): Word 2010+
    ///
    /// Note: All Word versions use 2-byte SPRM opcodes in the binary format,
    /// regardless of the file version. This is consistent with Apache POI's implementation.
    #[inline]
    #[must_use]
    pub fn version(&self) -> u16 {
        self.nfib
    }

    /// Get a human-readable description of the Word version.
    #[must_use]
    pub fn version_name(&self) -> &'static str {
        match self.nfib {
            0x0021 => "Word 1.0",
            // Word for Windows 2.0 files carry nFib 45 (0x2D).
            0x002D => "Word 2.0",
            nfib @ 0x0065..=0x0069 => match crate::word6::Version::from_nfib(nfib) {
                Some(version) => version.name(),
                None => "Unknown",
            },
            0x00C1 => "Word 97",
            0x00D9 => "Word 2000",
            0x0101 => "Word 2002/2003",
            0x010C => "Word 2007",
            0x0112 => "Word 2010",
            0x0113 => "Word 2013",
            _ if self.nfib >= 0x00C1 => "Word 97+",
            _ => "Unknown",
        }
    }

    /// Get which table stream to use.
    ///
    /// Returns `true` for "1Table", `false` for "0Table".
    #[inline]
    #[must_use]
    pub fn which_table_stream(&self) -> bool {
        self.which_table_stream
    }

    /// Check if the document is encrypted.
    ///
    /// Returns `true` if the document requires a password to open.
    ///
    /// Note: This library currently does not support encrypted documents.
    #[inline]
    #[must_use]
    pub fn is_encrypted(&self) -> bool {
        // fEncrypted flag is bit 8 at offset 0x0A
        (self.flags & 0x0100) != 0
    }

    /// Whether this FIB describes an AutoText-only glossary document.
    #[inline]
    #[must_use]
    pub fn is_glossary_document(&self) -> bool {
        // fGlsy is bit 1 of the FibBase flags field.
        (self.flags & 0x0002) != 0
    }

    /// Whether this FIB describes a document template.
    #[inline]
    #[must_use]
    pub fn is_template(&self) -> bool {
        // fDot is bit 0 of the FibBase flags field.
        (self.flags & 0x0001) != 0
    }

    /// Page number of the attached glossary FIB, or zero when none is attached.
    #[inline]
    #[must_use]
    pub fn next_fib_page(&self) -> u16 {
        U16::<LE>::read_from_bytes(&self.data()[8..10]).map_or(0, U16::get)
    }

    /// `FibRgLw97.cbMac`, shared by a template and its attached glossary FIB.
    #[inline]
    #[must_use]
    pub fn word_document_size(&self) -> Option<u32> {
        self.data()
            .get(64..68)
            .and_then(|bytes| U32::<LE>::read_from_bytes(bytes).ok())
            .map(U32::get)
    }

    /// Check whether the encrypted document uses legacy XOR obfuscation.
    #[inline]
    pub(crate) fn is_obfuscated(&self) -> bool {
        // fObfuscated is bit 15 of the FibBase flags field.
        (self.flags & 0x8000) != 0
    }

    /// Get the size of the clear encryption header at the start of the table stream.
    #[inline]
    pub(crate) fn encryption_header_size(&self) -> u32 {
        self.l_key
    }

    /// Get the 32-bit password verifier used by legacy XOR obfuscation.
    #[inline]
    pub(crate) fn xor_obfuscation_verifier(&self) -> u32 {
        self.l_key
    }

    /// Get the language ID.
    #[inline]
    #[must_use]
    pub fn language_id(&self) -> u16 {
        self.lid
    }

    /// Get a pointer to a structure in the table stream.
    ///
    /// The FIB contains many pairs of (offset, length) values pointing to
    /// structures in the table stream. This is a helper to extract them.
    ///
    /// # Arguments
    ///
    /// * `index` - Index of the field in the `FibRgFcLcb` array
    ///
    /// # Returns
    ///
    /// A tuple of (offset, length) in bytes, or `None` if the requested
    /// entry is outside the FIB-declared array or that array is truncated.
    #[must_use]
    pub fn get_table_pointer(&self, index: usize) -> Option<(u32, u32)> {
        if index >= self.table_pointer_count()? {
            return None;
        }
        // The declared count is a u16 and the complete array was checked
        // when parsing the immutable FIB.
        let entry_offset = Self::table_pointer_start(self.nfib) + index * TABLE_POINTER_SIZE;
        let entry = self
            .data()
            .get(entry_offset..entry_offset + TABLE_POINTER_SIZE)?;

        let offset = U32::<LE>::read_from_bytes(&entry[..4]).map_or(0, U32::get);
        let length = U32::<LE>::read_from_bytes(&entry[4..]).map_or(0, U32::get);

        Some((offset, length))
    }

    /// A bookmark family consists of a name or descriptor table and two
    /// position tables. Check their lengths together so a document without
    /// that family need not enter its record parser.
    pub(crate) fn has_bookmark_tables(
        &self,
        indices: [usize; 3],
        incomplete: &'static str,
    ) -> Result<bool> {
        let present = indices.map(|i| self.get_table_pointer(i).is_some_and(|(_, len)| len != 0));
        match present {
            [false, false, false] => Ok(false),
            [true, true, true] => Ok(true),
            _ => Err(PackageError::Corrupted(incomplete.to_owned())),
        }
    }

    /// Number of `FibRgFcLcb` offset/length pairs declared by this FIB.
    ///
    /// Returns `None` when the declaration itself or its complete array is
    /// truncated. Consumers must not infer additional pairs from subsequent
    /// bytes in the `WordDocument` stream.
    #[must_use]
    pub fn table_pointer_count(&self) -> Option<usize> {
        self.table_pointer_count.map(usize::from)
    }

    fn table_pointer_start(nfib: u16) -> usize {
        if nfib < COUNTED_TABLE_POINTER_NFIB {
            TABLE_POINTER_COUNT_OFFSET
        } else {
            TABLE_POINTERS_OFFSET
        }
    }

    fn validated_pointer_count(nfib: u16, data: &[u8]) -> Option<u16> {
        let count = if nfib < COUNTED_TABLE_POINTER_NFIB {
            LEGACY_TABLE_POINTER_COUNT
        } else {
            let bytes = data.get(TABLE_POINTER_COUNT_OFFSET..TABLE_POINTERS_OFFSET)?;
            U16::<LE>::read_from_bytes(bytes).ok()?.get()
        };
        let bytes = usize::from(count).checked_mul(TABLE_POINTER_SIZE)?;
        let end = Self::table_pointer_start(nfib).checked_add(bytes)?;
        (end <= data.len()).then_some(count)
    }

    /// Minimum byte extent occupied by this FIB through its declared pointer array.
    pub(crate) fn minimum_serialized_size(&self) -> Option<usize> {
        Some(
            Self::table_pointer_start(self.nfib) + self.table_pointer_count()? * TABLE_POINTER_SIZE,
        )
    }

    /// Get access to the raw FIB data.
    #[inline]
    #[must_use]
    pub fn raw_data(&self) -> &[u8] {
        self.data()
    }

    /// Get character count for a subdocument.
    ///
    /// Character counts are stored in the `FibRgLw97` structure.
    /// `FibRgLw97` starts at offset 64 (after FibBase=32, csw=2, FibRgW97=28, cslw=2).
    /// Within `FibRgLw97`, character counts start at offset 0xC (after cbMac, reserved1, reserved2).
    /// Each count is a 4-byte little-endian integer.
    ///
    /// # Arguments
    ///
    /// * `index` - Subdocument index:
    ///   - 0: ccpText (main document) at FibRgLw97+0xC = FIB offset 0x4C (76)
    ///   - 1: ccpFtn (footnotes) at FibRgLw97+0x10 = FIB offset 0x50 (80)
    ///   - 2: ccpHdd (headers/footers) at FibRgLw97+0x14 = FIB offset 0x54 (84)
    ///   - 3: ccpMcr (macros) at FibRgLw97+0x18 = FIB offset 0x58 (88)
    ///   - 4: ccpAtn (annotations/comments) at FibRgLw97+0x1C = FIB offset 0x5C (92)
    ///   - 5: ccpEdn (endnotes) at FibRgLw97+0x20 = FIB offset 0x60 (96)
    ///   - 6: ccpTxbx (text boxes) at FibRgLw97+0x24 = FIB offset 0x64 (100)
    ///   - 7: ccpHdrTxbx (header text boxes) at FibRgLw97+0x28 = FIB offset 0x68 (104)
    ///
    /// # Returns
    ///
    /// Character count, or 0 if out of bounds
    fn get_character_count(&self, index: usize) -> u32 {
        Self::character_count_at(self.data(), index)
    }

    /// One `FibRgLw97` character count read from already resolved FIB bytes.
    fn character_count_at(data: &[u8], index: usize) -> u32 {
        // FibRgLw97 starts at offset 64, character counts start at +0xC
        let offset = 64 + 0xC + (index * 4);
        if offset + 4 > data.len() {
            return 0;
        }
        U32::<LE>::read_from_bytes(&data[offset..offset + 4]).map_or(0, U32::get)
    }

    /// All eight subdocument character counts, resolving the FIB bytes once.
    pub(crate) fn character_counts(&self) -> [u32; 8] {
        let data = self.data();
        std::array::from_fn(|index| Self::character_count_at(data, index))
    }

    fn subdocument_range(counts: &[u32; 8], index: usize) -> Option<(u32, u32)> {
        let length = counts[index];
        if length == 0 {
            return None;
        }
        let start = counts[..index]
            .iter()
            .copied()
            .try_fold(0u32, u32::checked_add)?;
        Some((start, start.checked_add(length)?))
    }

    /// End CP of the concatenated set of all document parts.
    #[must_use]
    pub fn get_document_parts_end(&self) -> Option<u32> {
        self.character_counts()
            .into_iter()
            .try_fold(0u32, u32::checked_add)
    }

    /// Get the main document character position range.
    ///
    /// Returns (`start_cp`, `end_cp`) for the main document text.
    #[must_use]
    pub fn get_main_doc_range(&self) -> (u32, u32) {
        let ccp_text = self.get_character_count(0);
        (0, ccp_text)
    }

    /// Get the footnote subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if footnotes exist, None otherwise.
    #[must_use]
    pub fn get_footnote_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::Footnote.character_count_slot(),
        )
    }

    /// Get the header/footer subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if headers/footers exist, None otherwise.
    #[must_use]
    pub fn get_header_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::Header.character_count_slot(),
        )
    }

    /// Get the annotations/comments subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if comments exist, None otherwise.
    #[must_use]
    pub fn get_comment_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::Comment.character_count_slot(),
        )
    }

    /// Get the endnotes subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if endnotes exist, None otherwise.
    #[must_use]
    pub fn get_endnote_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::Endnote.character_count_slot(),
        )
    }

    /// Get the text box subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if text boxes exist, None otherwise.
    #[must_use]
    pub fn get_textbox_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::Textbox.character_count_slot(),
        )
    }

    /// Get the header text box subdocument character position range.
    ///
    /// Returns `Some((start_cp`, `end_cp`)) if header text boxes exist, None otherwise.
    #[must_use]
    pub fn get_header_textbox_range(&self) -> Option<(u32, u32)> {
        Self::subdocument_range(
            &self.character_counts(),
            Story::HeaderTextbox.character_count_slot(),
        )
    }

    /// Get all subdocument ranges that exist in this document.
    ///
    /// Returns a vector of (name, `start_cp`, `end_cp`) tuples for all non-empty subdocuments.
    ///
    /// All ranges share one read of the eight `FibRgLw97` counts.
    #[must_use]
    pub fn get_all_subdoc_ranges(&self) -> Vec<(&'static str, u32, u32)> {
        let counts = self.character_counts();
        let mut ranges = Vec::new();

        let (start, end) = (0, counts[0]);
        if end > start {
            ranges.push(("Main Document", start, end));
        }

        // Each subdocument follows the concatenation of the ones before it.
        // Macros (index 3) are skipped as a range but still shift the base.
        for (index, name) in [
            (Story::Footnote.character_count_slot(), "Footnotes"),
            (Story::Header.character_count_slot(), "Headers/Footers"),
            (Story::Comment.character_count_slot(), "Comments"),
            (Story::Endnote.character_count_slot(), "Endnotes"),
            (Story::Textbox.character_count_slot(), "Text Boxes"),
            (
                Story::HeaderTextbox.character_count_slot(),
                "Header Text Boxes",
            ),
        ] {
            if let Some((start, end)) = Self::subdocument_range(&counts, index) {
                ranges.push((name, start, end));
            }
        }

        ranges
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn comment_origin_includes_the_retired_macro_slot_only_when_needed() {
        let mut bytes = vec![0u8; 108];
        bytes[..2].copy_from_slice(&0xa5ecu16.to_le_bytes());
        for (i, length) in [17u32, 3, 5, 7, 11].into_iter().enumerate() {
            let start = 76 + i * 4;
            bytes[start..start + 4].copy_from_slice(&length.to_le_bytes());
        }
        let fib = FileInformationBlock::parse(&bytes).unwrap();
        assert_eq!(fib.get_comment_range(), Some((32, 43)));

        // No annotation story exists. Its origin is irrelevant even if
        // unrelated story lengths cannot be added in the CP domain.
        bytes[92..96].fill(0);
        bytes[76..80].fill(0xff);
        let fib = FileInformationBlock::parse(&bytes).unwrap();
        assert_eq!(fib.get_comment_range(), None);
    }

    #[test]
    fn test_fib_min_size() {
        let short_data = vec![0u8; 16];
        let result = FileInformationBlock::parse(&short_data);
        assert!(result.is_err());
    }

    #[test]
    fn test_fib_magic_validation() {
        let mut data = vec![0u8; 512];
        // Set invalid magic number
        data[0] = 0xFF;
        data[1] = 0xFF;

        let result = FileInformationBlock::parse(&data);
        assert!(result.is_err());
    }

    #[test]
    fn subdocument_character_positions_stay_representable() {
        let mut counts = [0; 8];
        counts[0] = u32::MAX - 2;
        counts[1] = 2;
        assert_eq!(
            FileInformationBlock::subdocument_range(&counts, 1),
            Some((u32::MAX - 2, u32::MAX))
        );
        counts[2] = 1;
        assert_eq!(FileInformationBlock::subdocument_range(&counts, 2), None);
        counts[4] = 1;
        assert_eq!(FileInformationBlock::subdocument_range(&counts, 4), None);
    }

    fn fib_with_counts(nfib: u16, flags: u16, counts: [u32; 3]) -> Vec<u8> {
        let mut data = vec![0u8; 512];
        data[0..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
        data[2..4].copy_from_slice(&nfib.to_le_bytes());
        data[10..12].copy_from_slice(&flags.to_le_bytes());
        for (index, count) in counts.into_iter().enumerate() {
            let offset = 64 + 0xC + index * 4;
            data[offset..offset + 4].copy_from_slice(&count.to_le_bytes());
        }
        data
    }

    #[test]
    fn parser_rejects_unrepresentable_subdocument_counts() {
        let overflowing = fib_with_counts(WORD_97_NFIB, 0, [u32::MAX - 2, 2, 1]);
        assert!(matches!(
            FileInformationBlock::parse(&overflowing),
            Err(PackageError::Corrupted(_))
        ));

        let boundary = fib_with_counts(WORD_97_NFIB, 0, [u32::MAX - 2, 2, 0]);
        let fib = FileInformationBlock::parse(&boundary).unwrap();
        assert_eq!(fib.get_document_parts_end(), Some(u32::MAX));
        assert_eq!(fib.get_footnote_range(), Some((u32::MAX - 2, u32::MAX)));

        // An encrypted FIB keeps only its clear base readable, and earlier
        // Word versions lay the counts out differently.
        let encrypted = fib_with_counts(WORD_97_NFIB, 0x0100, [u32::MAX - 2, 2, 1]);
        assert!(
            FileInformationBlock::parse(&encrypted)
                .unwrap()
                .is_encrypted()
        );
        let legacy = fib_with_counts(WORD_97_NFIB - 1, 0, [u32::MAX - 2, 2, 1]);
        assert!(FileInformationBlock::parse(&legacy).is_ok());
    }

    #[test]
    fn test_fib_valid() {
        let mut data = vec![0u8; 512];
        // Set valid magic number for Word 97+
        data[0] = 0xEC;
        data[1] = 0xA5;
        // Set nFib to Word 97 version
        data[2] = 0xC1;
        data[3] = 0x00;

        let result = FileInformationBlock::parse(&data);
        assert!(result.is_ok());

        let fib = result.unwrap();
        assert_eq!(fib.version(), 0x00C1);
        assert!(!fib.is_encrypted());
    }

    #[test]
    fn test_fib_table_stream_flag() {
        let mut data = vec![0u8; 512];
        data[0] = 0xEC;
        data[1] = 0xA5;
        data[2..4].copy_from_slice(&0x00C1u16.to_le_bytes());
        // Set fWhichTblStm flag (bit 9)
        data[10] = 0x00;
        data[11] = 0x02;

        let fib = FileInformationBlock::parse(&data).unwrap();
        assert!(fib.which_table_stream());
    }

    #[test]
    fn table_pointers_stop_at_the_declared_count() {
        let mut data = vec![0u8; TABLE_POINTERS_OFFSET + 2 * TABLE_POINTER_SIZE];
        data[0..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
        data[2..4].copy_from_slice(&0x00C1u16.to_le_bytes());
        data[TABLE_POINTER_COUNT_OFFSET..TABLE_POINTERS_OFFSET]
            .copy_from_slice(&1u16.to_le_bytes());
        data[TABLE_POINTERS_OFFSET..TABLE_POINTERS_OFFSET + 4]
            .copy_from_slice(&17u32.to_le_bytes());
        data[TABLE_POINTERS_OFFSET + 4..TABLE_POINTERS_OFFSET + 8]
            .copy_from_slice(&23u32.to_le_bytes());
        // These bytes follow the declared array and must never be interpreted
        // as a second pointer pair.
        data[TABLE_POINTERS_OFFSET + 8..TABLE_POINTERS_OFFSET + 12]
            .copy_from_slice(&99u32.to_le_bytes());
        data[TABLE_POINTERS_OFFSET + 12..TABLE_POINTERS_OFFSET + 16]
            .copy_from_slice(&101u32.to_le_bytes());

        let fib = FileInformationBlock::parse(&data).unwrap();
        assert_eq!(fib.table_pointer_count(), Some(1));
        assert_eq!(fib.get_table_pointer(0), Some((17, 23)));
        assert_eq!(fib.get_table_pointer(1), None);
    }

    #[test]
    fn shared_pointer_count_uses_the_secondary_fib_offset() {
        let offset = 512;
        let mut data = vec![0; offset + TABLE_POINTERS_OFFSET + TABLE_POINTER_SIZE];
        let fib = &mut data[offset..];
        fib[..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
        fib[2..4].copy_from_slice(&WORD_97_NFIB.to_le_bytes());
        fib[TABLE_POINTER_COUNT_OFFSET..TABLE_POINTERS_OFFSET].copy_from_slice(&1u16.to_le_bytes());
        fib[TABLE_POINTERS_OFFSET..].copy_from_slice(&[7, 0, 0, 0, 9, 0, 0, 0]);
        let complete =
            FileInformationBlock::parse_shared(Arc::new(StreamBytes::Owned(data.clone())), offset)
                .unwrap();
        assert_eq!(
            complete.minimum_serialized_size(),
            Some(data.len() - offset)
        );
        assert_eq!(complete.get_table_pointer(0), Some((7, 9)));
        assert_eq!(complete.get_table_pointer(usize::MAX), None);
        data.pop();
        let truncated =
            FileInformationBlock::parse_shared(Arc::new(StreamBytes::Owned(data)), offset).unwrap();
        assert_eq!(truncated.table_pointer_count(), None);
        assert_eq!(truncated.get_table_pointer(0), None);
    }

    #[test]
    fn parallel_bookmark_tables_are_all_present_or_all_absent() {
        for count in 0..=3u16 {
            for mask in 0..8 {
                let mut data = vec![0; TABLE_POINTERS_OFFSET + 3 * TABLE_POINTER_SIZE];
                data[..2].copy_from_slice(&0xa5ecu16.to_le_bytes());
                data[2..4].copy_from_slice(&WORD_97_NFIB.to_le_bytes());
                data[TABLE_POINTER_COUNT_OFFSET..TABLE_POINTERS_OFFSET]
                    .copy_from_slice(&count.to_le_bytes());
                for index in 0..3 {
                    data[TABLE_POINTERS_OFFSET + index * TABLE_POINTER_SIZE + 4] =
                        (mask >> index) & 1;
                }
                let fib = FileInformationBlock::parse(&data).unwrap();
                let present = fib.has_bookmark_tables([0, 1, 2], "incomplete");
                match mask & ((1 << count) - 1) {
                    0 => assert!(matches!(present, Ok(false))),
                    7 => assert!(matches!(present, Ok(true))),
                    _ => assert!(matches!(present, Err(PackageError::Corrupted(_)))),
                }
            }
        }
    }

    #[test]
    fn truncated_declared_table_pointer_array_is_unavailable() {
        let mut data = vec![0u8; TABLE_POINTERS_OFFSET + TABLE_POINTER_SIZE];
        data[0..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
        data[2..4].copy_from_slice(&0x00C1u16.to_le_bytes());
        data[TABLE_POINTER_COUNT_OFFSET..TABLE_POINTERS_OFFSET]
            .copy_from_slice(&2u16.to_le_bytes());

        let fib = FileInformationBlock::parse(&data).unwrap();
        assert_eq!(fib.table_pointer_count(), None);
        assert_eq!(fib.get_table_pointer(0), None);
    }

    #[test]
    fn word_95_uses_its_fixed_uncounted_pointer_array() {
        let mut data = vec![
            0u8;
            TABLE_POINTER_COUNT_OFFSET
                + usize::from(LEGACY_TABLE_POINTER_COUNT) * TABLE_POINTER_SIZE
        ];
        data[0..2].copy_from_slice(&0xA5DCu16.to_le_bytes());
        data[2..4].copy_from_slice(&0x0067u16.to_le_bytes());
        data[TABLE_POINTER_COUNT_OFFSET..TABLE_POINTER_COUNT_OFFSET + 4]
            .copy_from_slice(&31u32.to_le_bytes());
        data[TABLE_POINTER_COUNT_OFFSET + 4..TABLE_POINTER_COUNT_OFFSET + 8]
            .copy_from_slice(&37u32.to_le_bytes());

        let fib = FileInformationBlock::parse(&data).unwrap();
        assert_eq!(
            fib.table_pointer_count(),
            Some(usize::from(LEGACY_TABLE_POINTER_COUNT))
        );
        assert_eq!(fib.get_table_pointer(0), Some((31, 37)));
    }
}
