//! Translate quick-xml byte positions to positions in the retained UTF-8 source.

use litchi_core::{Error, Result};

/// Offsets for one reader and the exact input slice passed to it.
///
/// quick-xml consumes an initial UTF-8 signature outside its byte counter.
/// This also happens for an interior slice beginning with U+FEFF. Mapping
/// positions keeps markup ranges correct in either case. A text consumer
/// of an interior fragment must also emit the skipped character as content.
#[derive(Clone, Copy)]
pub struct XmlOffsets<'a> {
    source: &'a [u8],
    prefix: usize,
}

impl<'a> XmlOffsets<'a> {
    #[inline]
    pub fn new(xml: &'a str) -> Self {
        Self::from_bytes(xml.as_bytes())
    }

    // Prologue detection can run before UTF-8 validation. Do not validate
    // or copy the entire part just to inspect its first declaration.
    pub(crate) fn from_bytes(source: &'a [u8]) -> Self {
        let prefix = if source.starts_with(b"\xef\xbb\xbf") {
            3
        } else {
            0
        };
        Self { source, prefix }
    }

    /// Absolute start of the first event, even before reading it.
    #[inline]
    pub fn start(self) -> usize {
        self.prefix
    }

    /// Use a single translation for consumers that only retain event slices.
    /// A range checked with `str::get` on this view maps both ends back
    /// into the original input without inspecting the signature per event.
    pub(super) fn reader_view(xml: &'a str) -> &'a str {
        xml.get(Self::new(xml).start()..).unwrap_or_default()
    }

    /// Return the same checked offset for a compact body index.
    #[inline]
    pub fn position_u32(self, raw: u64) -> Result<u32> {
        u32::try_from(self.position(raw)?).map_err(|_| invalid_position())
    }

    /// Check both the numeric range and the UTF-8 boundary before a
    /// position can be used to index or splice the original source.
    #[inline]
    pub fn position(self, raw: u64) -> Result<usize> {
        let offset = usize::try_from(raw)
            .ok()
            .and_then(|n| n.checked_add(self.prefix))
            .ok_or_else(invalid_position)?;
        // A boundary is EOF or a byte other than a UTF-8 continuation byte.
        if offset == self.source.len()
            || self
                .source
                .get(offset)
                .is_some_and(|byte| byte & 0xc0 != 0x80)
        {
            Ok(offset)
        } else {
            Err(invalid_position())
        }
    }
}

#[cold]
fn invalid_position() -> Error {
    Error::InvalidFormat(
        "XML reader position is outside the source or splits a UTF-8 character".into(),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reader_offsets_are_checked_in_original_coordinates() {
        for prefix in ["", "\u{feff}"] {
            let xml = format!("{prefix}é中🙂");
            let offsets = XmlOffsets::new(&xml);
            assert_eq!(offsets.start(), prefix.len());
            for pos in 0..=xml.len() + 1 {
                assert_eq!(
                    offsets.position(pos as u64).ok(),
                    xml.is_char_boundary(prefix.len() + pos)
                        .then_some(prefix.len() + pos)
                );
            }
            assert!(matches!(
                offsets.position(u64::MAX),
                Err(Error::InvalidFormat(_))
            ));
        }
    }
}
