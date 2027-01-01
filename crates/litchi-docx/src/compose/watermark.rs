//! Watermarks travel with a section's own header, including first and even pages.
use super::CompositionResources;
use crate::document::WatermarkShape;
use crate::header_footer::Kind;

#[derive(Debug, Clone)]
pub(crate) struct HeaderMark {
    pub(crate) owner: (usize, u8),
    pub(crate) shape: WatermarkShape,
    pub(crate) image: Option<usize>,
}

impl CompositionResources {
    /// Assign a watermark to an existing header of a zero-based section.
    /// For a picture, supply its index in [`super::Document::images`] and
    /// both frame dimensions; it is washed out unless its opacity is `1`.
    /// The writer allocates the header relationship.
    pub fn set_header_watermark(
        &mut self,
        section: usize,
        kind: Kind,
        shape: WatermarkShape,
        image: Option<usize>,
    ) {
        let owner = (section, kind as u8);
        let mark = HeaderMark {
            owner,
            shape,
            image,
        };
        match self.watermarks.binary_search_by_key(&owner, |m| m.owner) {
            Ok(i) => self.watermarks[i] = mark,
            Err(i) => self.watermarks.insert(i, mark),
        }
    }

    pub(super) fn watermark(&self, section: usize, kind: Kind) -> Option<&HeaderMark> {
        let key = (section, kind as u8);
        let i = self
            .watermarks
            .binary_search_by_key(&key, |m| m.owner)
            .ok()?;
        Some(&self.watermarks[i])
    }
}
