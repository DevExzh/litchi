#![allow(
    clippy::cast_possible_truncation,
    clippy::map_err_ignore,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation, normalization into the module's stable typed public error to this codec boundary"
)]

//! Shared strings table writer for XLSB

use crate::builder::CellTextFormats;
use crate::package::SharedString;
use crate::package::error::{Error, Result};
use crate::raw::Encoder;
use crate::raw::kind;
use std::collections::HashMap;
use std::io::Write;
use std::sync::Arc;

enum Item {
    Plain(Arc<str>),
    Formatted(Arc<[u8]>),
}

/// Shared strings table writer
pub(crate) struct SharedStringsWriter {
    strings: Vec<Item>,
    string_map: HashMap<Arc<str>, u32>,
    formatted: HashMap<Arc<[u8]>, u32>,
    formats: CellTextFormats,
    sheet: usize,
    total_count: u64,
}

impl SharedStringsWriter {
    /// Create a new shared strings writer
    pub(crate) fn new() -> Self {
        SharedStringsWriter {
            strings: Vec::new(),
            string_map: HashMap::new(),
            formatted: HashMap::new(),
            formats: CellTextFormats::new(),
            sheet: 0,
            total_count: 0,
        }
    }

    pub(crate) fn with_formats(formats: CellTextFormats, fonts: usize) -> Result<Self> {
        for format in formats.values() {
            if format.runs.len() > 0x7fff || (format.runs.is_empty() && format.phonetic.is_none()) {
                return Err(Error::InvalidFormat("invalid XLSB cell text format"));
            }
            if format
                .runs
                .iter()
                .any(|run| usize::from(run.font_id) >= fonts)
                || format
                    .phonetic
                    .as_ref()
                    .is_some_and(|p| usize::from(p.font_id) >= fonts)
            {
                return Err(Error::InvalidFormat(
                    "XLSB text run references a missing font",
                ));
            }
        }
        Ok(Self {
            formats,
            ..Self::new()
        })
    }

    pub(crate) fn begin_worksheet(&mut self, index: usize) {
        self.sheet = index;
    }

    pub(crate) fn check_run_targets(&self) -> Result<()> {
        if self.formats.is_empty() {
            Ok(())
        } else {
            Err(Error::InvalidFormat("XLSB text runs require a string cell"))
        }
    }

    pub(crate) fn add_cell_string(
        &mut self,
        row: u32,
        col: u32,
        text: &str,
    ) -> Result<(u32, bool)> {
        if self.formats.is_empty() {
            return Ok((self.add_string(text), false));
        }
        let Some(format) = self.formats.remove(&(self.sheet, row, col)) else {
            return Ok((self.add_string(text), false));
        };
        let string = SharedString {
            text: text.to_owned(),
            runs: format.runs.to_vec(),
            phonetic: format.phonetic.map(Arc::unwrap_or_clone),
        };
        // The encoded string includes the text, all font changes and the
        // pronunciation. Only guide visibility belongs to the cell header.
        if let Some(guide) = &string.phonetic {
            guide.validate_ranges(text)?;
        }
        let bytes = string.encode(crate::raw::Limits::DEFAULT)?;
        // RichStr checks the offset order and range. Only a supplementary
        // character can contain an in-range offset that splits a scalar.
        if text.as_bytes().iter().any(|&byte| byte >= 0xf0) {
            string.text_runs()?;
        }
        self.total_count = self.total_count.saturating_add(1);
        if let Some(index) = self.formatted.get(bytes.as_slice()) {
            return Ok((*index, format.show_phonetic));
        }
        let index = u32::try_from(self.strings.len())
            .map_err(|_| Error::Encoding("shared-string unique count exceeds u32"))?;
        let item = Arc::<[u8]>::from(bytes);
        self.formatted.insert(Arc::clone(&item), index);
        self.strings.push(Item::Formatted(item));
        Ok((index, format.show_phonetic))
    }

    /// Add a string to the shared strings table
    ///
    /// Returns the index of the string (existing or newly added)
    pub(crate) fn add_string(&mut self, s: &str) -> u32 {
        self.total_count = self.total_count.saturating_add(1);
        if let Some(&index) = self.string_map.get(s) {
            index
        } else {
            let index = self.strings.len() as u32;
            let s = Arc::<str>::from(s);
            self.string_map.insert(Arc::clone(&s), index);
            self.strings.push(Item::Plain(s));
            index
        }
    }

    /// Get the count of unique strings
    #[cfg(test)]
    pub(crate) fn len(&self) -> usize {
        self.strings.len()
    }

    /// Total number of string-cell occurrences added, including duplicates.
    #[cfg(test)]
    pub(crate) fn total_count(&self) -> u64 {
        self.total_count
    }

    /// Check if the table is empty
    pub(crate) fn is_empty(&self) -> bool {
        self.strings.is_empty()
    }

    /// Write shared strings table to binary format
    pub(crate) fn write<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        // Write BrtBeginSst
        let mut sst_header = Vec::new();
        let mut temp_writer = Encoder::new(&mut sst_header, crate::raw::Limits::DEFAULT);
        let total_count = u32::try_from(self.total_count)
            .map_err(|_| Error::Encoding("shared-string occurrence count exceeds u32"))?;
        let unique_count = u32::try_from(self.strings.len())
            .map_err(|_| Error::Encoding("shared-string unique count exceeds u32"))?;
        if total_count > 0x7FFF_FFFF || unique_count > total_count {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "build_xlsb",
                "shared-string counts are outside the XLSB range",
            ));
        }
        temp_writer.write_u32(total_count)?;
        temp_writer.write_u32(unique_count)?;

        writer.write_record(kind::BEGIN_SST, &sst_header)?;

        // Write each string
        for string in &self.strings {
            match string {
                Item::Plain(text) => self.write_sst_item(writer, text)?,
                Item::Formatted(bytes) => writer.write_record(kind::SST_ITEM, bytes)?,
            }
        }

        // Write BrtEndSst
        writer.write_record(kind::END_SST, &[])?;

        Ok(())
    }

    /// Write a single SST item
    fn write_sst_item<W: Write>(&self, writer: &mut Encoder<W>, s: &str) -> Result<()> {
        let mut data = Vec::new();
        let mut temp_writer = Encoder::new(&mut data, crate::raw::Limits::DEFAULT);

        temp_writer.write_u8(0)?; // Flags (0 for plain text)
        temp_writer.write_wide_string(s)?;

        writer.write_record(kind::SST_ITEM, &data)?;
        Ok(())
    }
}

impl Default for SharedStringsWriter {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_shared_strings_writer_new() {
        let writer = SharedStringsWriter::new();
        assert!(writer.is_empty());
        assert_eq!(writer.len(), 0);
    }

    #[test]
    fn test_shared_strings_writer_default() {
        let writer: SharedStringsWriter = Default::default();
        assert!(writer.is_empty());
        assert_eq!(writer.len(), 0);
    }

    #[test]
    fn test_add_string() {
        let mut writer = SharedStringsWriter::new();
        let idx1 = writer.add_string("Hello");
        let idx2 = writer.add_string("World");

        assert_eq!(idx1, 0);
        assert_eq!(idx2, 1);
        assert_eq!(writer.len(), 2);
        assert!(!writer.is_empty());
    }

    #[test]
    fn test_add_duplicate_string() {
        let mut writer = SharedStringsWriter::new();
        let idx1 = writer.add_string("Test");
        let idx2 = writer.add_string("Test");
        let idx3 = writer.add_string("Other");

        assert_eq!(idx1, 0);
        assert_eq!(idx2, 0); // Same index for duplicate
        assert_eq!(idx3, 1);
        assert_eq!(writer.len(), 2); // Only 2 unique strings
        assert_eq!(writer.total_count(), 3);
    }

    #[test]
    fn test_add_multiple_strings() {
        let mut writer = SharedStringsWriter::new();
        let strings = ["A", "B", "C", "D", "E"];

        for (i, s) in strings.iter().enumerate() {
            let idx = writer.add_string(s);
            assert_eq!(idx, i as u32);
        }

        assert_eq!(writer.len(), 5);
    }

    #[test]
    fn test_add_empty_string() {
        let mut writer = SharedStringsWriter::new();
        let idx = writer.add_string("");

        assert_eq!(idx, 0);
        assert_eq!(writer.len(), 1);
    }

    #[test]
    fn test_add_unicode_string() {
        let mut writer = SharedStringsWriter::new();
        let idx = writer.add_string("Hello 世界 🌍");

        assert_eq!(idx, 0);
        assert_eq!(writer.len(), 1);
    }

    #[test]
    fn formatted_indexes_depend_on_the_font_as_well_as_the_string() {
        let mut runs = CellTextFormats::new();
        for (column, font_id) in [(1, 0), (2, 1), (3, 0)] {
            runs.insert(
                (0, 0, column),
                crate::builder::CellTextFormat {
                    runs: Arc::from([crate::package::SharedStringRun {
                        character_index: 1,
                        font_id,
                    }]),
                    ..Default::default()
                },
            );
        }
        let mut table = SharedStringsWriter::with_formats(runs, 2).unwrap();
        for (column, index) in [(0, 0), (1, 1), (2, 2), (3, 1), (4, 0)] {
            assert_eq!(
                table.add_cell_string(0, column, "word").unwrap(),
                (index, false)
            );
        }
        assert_eq!(table.total_count(), 5);
        assert_eq!(table.len(), 3);
    }

    #[test]
    fn writes_total_and_unique_counts() {
        let mut table = SharedStringsWriter::new();
        table.add_string("same");
        table.add_string("same");
        table.add_string("other");

        let mut bytes = Vec::new();
        table
            .write(&mut Encoder::new(&mut bytes, crate::raw::Limits::DEFAULT))
            .unwrap();
        let mut records = crate::raw::Records::new(bytes.as_slice(), crate::raw::Limits::DEFAULT);
        let begin = records.next().unwrap().unwrap();
        assert_eq!(begin.kind(), kind::BEGIN_SST);
        assert_eq!(&begin.payload()[..4], &3u32.to_le_bytes());
        assert_eq!(&begin.payload()[4..], &2u32.to_le_bytes());
    }
}
