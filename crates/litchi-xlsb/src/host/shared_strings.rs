#![allow(
    clippy::map_err_ignore,
    reason = "legacy module confines normalization into the module's stable typed public error to this codec boundary"
)]

//! XLSB rich shared-string parsing.

#![deny(
    clippy::cast_possible_truncation,
    clippy::cast_possible_wrap,
    clippy::cast_precision_loss,
    clippy::cast_sign_loss,
    clippy::checked_conversions,
    clippy::float_cmp,
    clippy::let_underscore_must_use,
    reason = "shared-string authoring uses checked counts and exact wire indexes"
)]

use crate::package::error::{Error, Result};
use crate::package::records::decode_string_with;
use crate::raw::Encoder;
use litchi_core::binary;

/// A font change within an XLSB shared string.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SharedStringRun {
    /// UTF-16 character index where this formatting run begins.
    pub character_index: u16,
    /// Index into the workbook font table.
    pub font_id: u16,
}

/// A mapping from phonetic text to a range in the base string.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PhoneticRun {
    /// UTF-16 character index where this run begins in the phonetic text.
    pub phonetic_character_index: u16,
    /// UTF-16 character index where the corresponding base-text range begins.
    pub base_character_index: u16,
    /// Number of UTF-16 characters in the corresponding base-text range.
    pub base_character_count: u16,
}

/// The type of phonetic conversion stored with a shared string.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PhoneticType {
    /// Half-width Katakana.
    HalfWidthKatakana,
    /// Full-width Katakana.
    FullWidthKatakana,
    /// Hiragana.
    Hiragana,
    /// Preserve the phonetic text without conversion.
    NoConversion,
}

impl PhoneticType {
    fn from_bits(value: u16) -> Self {
        match value & 3 {
            0 => Self::HalfWidthKatakana,
            1 => Self::FullWidthKatakana,
            2 => Self::Hiragana,
            _ => Self::NoConversion,
        }
    }

    const fn bits(self) -> u16 {
        match self {
            Self::HalfWidthKatakana => 0,
            Self::FullWidthKatakana => 1,
            Self::Hiragana => 2,
            Self::NoConversion => 3,
        }
    }
}

/// Horizontal alignment of phonetic text over its base string.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PhoneticAlignment {
    /// Use the application default.
    NoControl,
    /// Align phonetic text to the left.
    Left,
    /// Center phonetic text.
    Center,
    /// Distribute phonetic text across the base range.
    Distributed,
}

impl PhoneticAlignment {
    fn from_bits(value: u16) -> Self {
        match value & 3 {
            0 => Self::NoControl,
            1 => Self::Left,
            2 => Self::Center,
            _ => Self::Distributed,
        }
    }

    const fn bits(self) -> u16 {
        match self {
            Self::NoControl => 0,
            Self::Left => 1,
            Self::Center => 2,
            Self::Distributed => 3,
        }
    }
}

/// Optional pronunciation metadata stored with an XLSB shared string.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PhoneticString {
    /// Phonetic text associated with the base shared string.
    pub text: String,
    /// Mappings from phonetic-text positions to base-text ranges.
    pub runs: Vec<PhoneticRun>,
    /// Index into the workbook font table used for phonetic text.
    pub font_id: u16,
    /// Phonetic conversion type encoded by `phType`.
    pub phonetic_type: PhoneticType,
    /// Horizontal alignment encoded by `alcH`.
    pub alignment: PhoneticAlignment,
}

/// Advance only forward through the text. Numeric bounds alone cannot tell
/// whether a run boundary splits a surrogate pair.
fn valid_offsets(text: &str, offsets: impl Iterator<Item = usize>) -> bool {
    let mut chars = text.chars();
    let mut position = 0usize;
    for offset in offsets {
        while position < offset {
            let Some(c) = chars.next() else { return false };
            position += c.len_utf16();
        }
        if position != offset {
            return false;
        }
    }
    true
}

impl PhoneticString {
    /// Check that the base ranges and pronunciation offsets are ordered,
    /// nonempty and aligned to UTF-16 character boundaries in the two strings.
    /// A guide with no explicit mappings is allowed.
    ///
    /// # Errors
    ///
    /// Returns a format error for an invalid range or offset.
    pub fn validate_ranges(&self, base: &str) -> Result<()> {
        let base_offsets = self.runs.iter().flat_map(|r| {
            let start = usize::from(r.base_character_index);
            [start, start + usize::from(r.base_character_count)]
        });
        let offsets = self
            .runs
            .iter()
            .map(|r| usize::from(r.phonetic_character_index));
        if self.runs.iter().any(|r| r.base_character_count == 0)
            || self
                .runs
                .windows(2)
                .any(|pair| pair[0].phonetic_character_index >= pair[1].phonetic_character_index)
            || self.runs.last().is_some_and(|last| {
                usize::from(last.phonetic_character_index) >= self.text.encode_utf16().count()
            })
            || !valid_offsets(base, base_offsets)
            || !valid_offsets(&self.text, offsets)
        {
            return Err(Error::InvalidFormat(
                "invalid UTF-16 range in an XLSB pronunciation guide",
            ));
        }
        Ok(())
    }
}

/// An XLSB shared-string entry with optional formatting and pronunciation data.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SharedString {
    /// Plain base text used as the cell value.
    pub text: String,
    /// Formatting runs, empty for an unformatted string.
    pub runs: Vec<SharedStringRun>,
    /// Optional phonetic text, ranges, and display settings.
    pub phonetic: Option<PhoneticString>,
}

impl SharedString {
    /// The nonempty text runs and their workbook font indices. An unformatted
    /// prefix before the first formatting change has no font index.
    pub fn text_runs(&self) -> Result<Vec<(&str, Option<u16>)>> {
        if self.runs.is_empty() {
            return Ok(Vec::new());
        }
        let mut offset = 0;
        let mut chars = self.text.char_indices().peekable();
        let mut start = 0;
        let mut font = None;
        let mut result = Vec::new();
        result
            .try_reserve(self.runs.len() + 1)
            .map_err(|source| Error::Allocation {
                resource: "rich-text runs",
                source,
            })?;
        let invalid =
            || Error::InvalidFormat("a rich-text run starts outside a UTF-16 character boundary");
        for run in &self.runs {
            let next = usize::from(run.character_index);
            while offset < next {
                offset += chars.next().ok_or_else(invalid)?.1.len_utf16();
            }
            if offset != next {
                return Err(invalid());
            }
            let end = chars.peek().map_or(self.text.len(), |(byte, _)| *byte);
            if start < end {
                result.push((&self.text[start..end], font));
            }
            start = end;
            font = Some(run.font_id);
        }
        if start < self.text.len() {
            result.push((&self.text[start..], font));
        }
        Ok(result)
    }

    pub(crate) fn parse(data: &[u8], raw_limits: crate::raw::Limits) -> Result<Self> {
        Self::parse_with(
            data,
            &mut crate::leniency::Tolerance::refusing(),
            crate::raw::kind::SST_ITEM,
            0,
            raw_limits,
        )
    }

    /// Parse a `RichStr`, decoding its strings lossily through `tolerance`
    /// (see [`crate::leniency`]).
    pub(crate) fn parse_with(
        data: &[u8],
        tolerance: &mut crate::leniency::Tolerance<'_>,
        record_type: crate::raw::Kind,
        location: u32,
        raw_limits: crate::raw::Limits,
    ) -> Result<Self> {
        if data.is_empty() {
            return Err(Error::InvalidLength {
                expected: 1,
                found: 0,
            });
        }
        let rich = data[0] & 1 != 0;
        let extended = data[0] & 2 != 0;
        let (text, consumed) =
            decode_string_with(&data[1..], tolerance, record_type, location, raw_limits)?;
        let text_len = text.encode_utf16().count();
        if text_len > 0x7FFF {
            return Err(Error::Unrecognized {
                typ: "RichStr text length",
                val: "unexpected value",
            });
        }
        let mut offset = 1 + consumed;
        let mut runs = Vec::new();
        if rich {
            let count = Self::read_count(data, &mut offset, "StrRun")?;
            let byte_count = count
                .checked_mul(4)
                .ok_or(Error::Encoding("StrRun byte count overflow"))?;
            let end = offset
                .checked_add(byte_count)
                .ok_or(Error::Encoding("StrRun offset overflow"))?;
            if end > data.len() {
                return Err(Error::InvalidLength {
                    expected: end,
                    found: data.len(),
                });
            }
            runs.reserve(count);
            let mut previous = None;
            for chunk in data[offset..end].as_chunks::<4>().0.iter() {
                let character_index = binary::read_u16_le_at(chunk, 0)?;
                if usize::from(character_index) >= text_len
                    || previous.is_some_and(|value| character_index <= value)
                {
                    return Err(Error::Unrecognized {
                        typ: "StrRun ich",
                        val: "unexpected value",
                    });
                }
                previous = Some(character_index);
                runs.push(SharedStringRun {
                    character_index,
                    font_id: binary::read_u16_le_at(chunk, 2)?,
                });
            }
            offset = end;
        }

        let phonetic = if extended {
            let (phonetic_text, consumed) = decode_string_with(
                &data[offset..],
                tolerance,
                record_type,
                location,
                raw_limits,
            )?;
            offset += consumed;
            let phonetic_len = phonetic_text.encode_utf16().count();
            let count = Self::read_count(data, &mut offset, "PhRun")?;
            let byte_count = count
                .checked_mul(6)
                .ok_or(Error::Encoding("PhRun byte count overflow"))?;
            let runs_end = offset
                .checked_add(byte_count)
                .ok_or(Error::Encoding("PhRun offset overflow"))?;
            let end = runs_end
                .checked_add(4)
                .ok_or(Error::Encoding("phonetic settings offset overflow"))?;
            if end > data.len() {
                return Err(Error::InvalidLength {
                    expected: end,
                    found: data.len(),
                });
            }
            let mut phonetic_runs = Vec::with_capacity(count);
            let mut previous_phonetic = None;
            let mut previous_base_end = None;
            for chunk in data[offset..runs_end].as_chunks::<6>().0.iter() {
                let phonetic_character_index = binary::read_u16_le_at(chunk, 0)?;
                let base_character_index = binary::read_u16_le_at(chunk, 2)?;
                let base_character_count = binary::read_u16_le_at(chunk, 4)?;
                let base_end = usize::from(base_character_index)
                    .checked_add(usize::from(base_character_count))
                    .ok_or(Error::Encoding("PhRun range overflow"))?;
                if usize::from(phonetic_character_index) >= phonetic_len
                    || usize::from(base_character_index) >= text_len
                    || base_end > text_len
                    || previous_phonetic.is_some_and(|value| phonetic_character_index <= value)
                    || previous_base_end
                        .is_some_and(|value| usize::from(base_character_index) < value)
                {
                    return Err(Error::Unrecognized {
                        typ: "PhRun index",
                        val: "/",
                    });
                }
                previous_phonetic = Some(phonetic_character_index);
                previous_base_end = Some(base_end);
                phonetic_runs.push(PhoneticRun {
                    phonetic_character_index,
                    base_character_index,
                    base_character_count,
                });
            }
            let font_id = binary::read_u16_le_at(data, runs_end)?;
            let flags = binary::read_u16_le_at(data, runs_end + 2)?;
            offset = end;
            Some(PhoneticString {
                text: phonetic_text,
                runs: phonetic_runs,
                font_id,
                phonetic_type: PhoneticType::from_bits(flags),
                alignment: PhoneticAlignment::from_bits(flags >> 2),
            })
        } else {
            None
        };
        if offset != data.len() {
            let error = || Error::Unrecognized {
                typ: "RichStr",
                val: "trailing bytes",
            };
            if record_type != crate::raw::kind::CELL_R_STRING {
                return Err(error());
            }
            tolerance.tolerate_trailing(record_type, location, data.len() - offset, error)?;
        }
        Ok(Self {
            text,
            runs,
            phonetic,
        })
    }

    pub(crate) fn encode(&self, limits: crate::raw::Limits) -> Result<Vec<u8>> {
        self.validate()?;
        limits.validate()?;
        let mut data = Vec::new();
        let mut flags = 0_u8;
        if !self.runs.is_empty() {
            flags |= 1;
        }
        if self.phonetic.is_some() {
            flags |= 2;
        }
        data.push(flags);
        Encoder::new(&mut data, limits).write_wide_string(&self.text)?;
        if !self.runs.is_empty() {
            let count = u32::try_from(self.runs.len())
                .map_err(|_| Error::Encoding("shared-string formatting-run count overflow"))?;
            data.extend_from_slice(&count.to_le_bytes());
            for run in &self.runs {
                data.extend_from_slice(&run.character_index.to_le_bytes());
                data.extend_from_slice(&run.font_id.to_le_bytes());
            }
        }
        if let Some(phonetic) = &self.phonetic {
            Encoder::new(&mut data, limits).write_wide_string(&phonetic.text)?;
            let count = u32::try_from(phonetic.runs.len())
                .map_err(|_| Error::Encoding("shared-string phonetic-run count overflow"))?;
            data.extend_from_slice(&count.to_le_bytes());
            for run in &phonetic.runs {
                data.extend_from_slice(&run.phonetic_character_index.to_le_bytes());
                data.extend_from_slice(&run.base_character_index.to_le_bytes());
                data.extend_from_slice(&run.base_character_count.to_le_bytes());
            }
            data.extend_from_slice(&phonetic.font_id.to_le_bytes());
            let phonetic_flags = phonetic.phonetic_type.bits() | (phonetic.alignment.bits() << 2);
            data.extend_from_slice(&phonetic_flags.to_le_bytes());
        }
        Ok(data)
    }

    fn validate(&self) -> Result<()> {
        let text_len = self.text.encode_utf16().count();
        if text_len > 0x7FFF {
            return Err(Error::Unrecognized {
                typ: "RichStr text length",
                val: "unexpected value",
            });
        }
        if self.runs.len() > 0x7FFF {
            return Err(Error::Unrecognized {
                typ: "StrRun count",
                val: "unexpected value",
            });
        }
        let mut previous = None;
        for run in &self.runs {
            if usize::from(run.character_index) >= text_len
                || previous.is_some_and(|value| run.character_index <= value)
            {
                return Err(Error::Unrecognized {
                    typ: "StrRun ich",
                    val: "unexpected value",
                });
            }
            previous = Some(run.character_index);
        }
        if let Some(phonetic) = &self.phonetic {
            self.validate_phonetic(phonetic, text_len)?;
        }
        Ok(())
    }

    fn validate_phonetic(&self, phonetic: &PhoneticString, text_len: usize) -> Result<()> {
        let phonetic_len = phonetic.text.encode_utf16().count();
        if phonetic_len > 0x7FFF || phonetic.runs.len() > 0x7FFF {
            return Err(Error::Unrecognized {
                typ: "PhRun count/text",
                val: "/",
            });
        }
        let mut previous_phonetic = None;
        let mut previous_base_end = None;
        for run in &phonetic.runs {
            let base_end = usize::from(run.base_character_index)
                .checked_add(usize::from(run.base_character_count))
                .ok_or(Error::Encoding("PhRun range overflow"))?;
            if usize::from(run.phonetic_character_index) >= phonetic_len
                || usize::from(run.base_character_index) >= text_len
                || base_end > text_len
                || previous_phonetic.is_some_and(|value| run.phonetic_character_index <= value)
                || previous_base_end
                    .is_some_and(|value| usize::from(run.base_character_index) < value)
            {
                return Err(Error::Unrecognized {
                    typ: "PhRun index",
                    val: "/",
                });
            }
            previous_phonetic = Some(run.phonetic_character_index);
            previous_base_end = Some(base_end);
        }
        Ok(())
    }

    fn read_count(data: &[u8], offset: &mut usize, _context: &str) -> Result<usize> {
        let end = offset
            .checked_add(4)
            .ok_or(Error::Encoding("count offset overflow"))?;
        if end > data.len() {
            return Err(Error::InvalidLength {
                expected: end,
                found: data.len(),
            });
        }
        let count = usize::try_from(binary::read_u32_le_at(data, *offset)?)
            .map_err(|_error| Error::Encoding("count does not fit this platform"))?;
        *offset = end;
        if count > 0x7FFF {
            return Err(Error::Unrecognized {
                typ: "count",
                val: "unexpected value",
            });
        }
        Ok(count)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_rich_and_phonetic_shared_string() {
        let mut data = vec![3];
        data.extend_from_slice(&2u32.to_le_bytes());
        data.extend_from_slice(&[b'A', 0, b'B', 0]);
        data.extend_from_slice(&2u32.to_le_bytes());
        data.extend_from_slice(&[0, 0, 1, 0, 1, 0, 2, 0]);
        data.extend_from_slice(&2u32.to_le_bytes());
        data.extend_from_slice(&[b'a', 0, b'b', 0]);
        data.extend_from_slice(&1u32.to_le_bytes());
        data.extend_from_slice(&[0, 0, 0, 0, 2, 0]);
        data.extend_from_slice(&[3, 0, 6, 0]);

        let value = SharedString::parse(&data, crate::raw::Limits::DEFAULT).unwrap();
        assert_eq!(value.text, "AB");
        assert_eq!(value.runs.len(), 2);
        assert_eq!(value.runs[1].font_id, 2);
        let phonetic = value.phonetic.unwrap();
        assert_eq!(phonetic.runs[0].base_character_count, 2);
        assert_eq!(phonetic.font_id, 3);
        assert_eq!(phonetic.alignment, PhoneticAlignment::Left);
    }

    #[test]
    fn rich_and_phonetic_string_encoding_is_an_exact_semantic_round_trip() {
        let value = SharedString {
            text: "AB".to_string(),
            runs: vec![
                SharedStringRun {
                    character_index: 0,
                    font_id: 1,
                },
                SharedStringRun {
                    character_index: 1,
                    font_id: 2,
                },
            ],
            phonetic: Some(PhoneticString {
                text: "ab".to_string(),
                runs: vec![PhoneticRun {
                    phonetic_character_index: 0,
                    base_character_index: 0,
                    base_character_count: 2,
                }],
                font_id: 3,
                phonetic_type: PhoneticType::Hiragana,
                alignment: PhoneticAlignment::Distributed,
            }),
        };
        let encoded = value.encode(crate::raw::Limits::DEFAULT).unwrap();
        assert_eq!(
            SharedString::parse(&encoded, crate::raw::Limits::DEFAULT).unwrap(),
            value
        );
    }
}
