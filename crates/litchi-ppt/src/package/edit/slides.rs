//! Slide names, color schemes and master fills.
use super::{Edit, Position, Result};

impl Edit {
    /// Apply linear gradients to distinct top-level shapes on one slide.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous shapes and changes to signed presentations.
    pub fn set_gradients(
        &mut self,
        slide: Position,
        changes: &[(Position, crate::slide_order::LinearGradient)],
    ) -> Result<()> {
        let fills = changes
            .iter()
            .map(|(i, g)| (*i, crate::slide_order::DrawingChange::Gradient(*g)))
            .collect::<Vec<_>>();
        let borrowed = fills.iter().map(|(i, g)| (*i, g)).collect::<Vec<_>>();
        self.set_shape_fills(slide, &borrowed)
    }

    /// Apply gradients, pictures, textures or patterns to distinct slide shapes.
    ///
    /// # Errors
    ///
    /// Refuses repeated, missing or ambiguous shapes, other property changes
    /// and changes to signed presentations.
    pub fn set_shape_fills(
        &mut self,
        slide: Position,
        changes: &[(Position, &crate::slide_order::DrawingChange)],
    ) -> Result<()> {
        self.stage(changes.len(), |edit| edit.set_shape_fills(slide, changes))
    }

    /// Replace embedded pictures on top-level slide frames in one edit.
    /// Each source is a PNG, JPEG, BMP or TIFF file in memory.
    /// Matching images reuse their picture slots. Replacing the last live
    /// reference leaves the previous bytes in the Pictures stream because
    /// earlier user edits can still refer to those offsets. Replacement
    /// does not securely erase an image.
    ///
    /// # Errors
    ///
    /// Refuses missing, repeated, linked, or ambiguous frames and sources
    /// that do not fit the presentation's picture store.
    pub fn set_picture_sources(
        &mut self,
        sources: &[(crate::text_edit::Target, &[u8])],
    ) -> Result<()> {
        self.stage(sources.len(), |inner| inner.set_picture_sources(sources))
    }

    /// Set the explicit proofing language of a shape's UTF-16 range.
    /// The implicit final paragraph mark occupies one unit.
    ///
    /// # Errors
    ///
    /// Refuses missing or shared bodies, malformed language runs, ranges
    /// that split surrogate pairs, and changes to signed presentations.
    pub fn set_text_language(
        &mut self,
        target: crate::text_edit::Target,
        range: std::ops::Range<usize>,
        language: crate::text_edit::TextLanguage,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_text_language(target, range, language))
    }

    /// Insert a blank slide with a native slide name.
    ///
    /// # Errors
    ///
    /// As for [`Self::insert_slide`], also refusing invalid names.
    pub fn insert_named_slide(&mut self, position: Position, name: &str) -> Result<()> {
        self.stage(1, |inner| inner.insert_named_slide(position, Some(name)))
    }

    /// Set a native slide name independently of the title placeholder.
    ///
    /// # Errors
    ///
    /// Refuses invalid names, ambiguous slide records and signed changes.
    pub fn set_slide_name(&mut self, position: Position, name: &str) -> Result<()> {
        self.stage(1, |inner| inner.set_slide_name(position, name))
    }

    /// Set the specified RGB entries in each active eight-color scheme.
    /// The index order is that of [`crate::ColorIndexKind`] from background
    /// to the followed hyperlink. Inherited slide schemes stay dormant.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous schemes, round-trip themes or mappings, pending
    /// slide insertions and changes to signed presentations.
    pub fn set_scheme_colors(&mut self, colors: [Option<[u8; 3]>; 8]) -> Result<()> {
        self.stage(1, |inner| inner.set_scheme_colors(colors))
    }

    /// Replace a main or title master's local opaque fill by master ID.
    ///
    /// # Errors
    ///
    /// Refuses inherited, ambiguous or non-solid backgrounds and signed changes.
    pub fn set_master_background(&mut self, id: u32, rgb: [u8; 3]) -> Result<()> {
        self.stage(1, |inner| inner.set_master_background(id, rgb))
    }
}
