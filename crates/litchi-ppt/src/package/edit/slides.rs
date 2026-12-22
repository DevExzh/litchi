//! Slide names, color schemes and master fills.
use super::{Edit, Position, Result};

impl Edit {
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
