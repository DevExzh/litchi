//! A literal replacement can copy an existing page-number marker through
//! an unchanged gap. The wire planner checks every gap and both sides of
//! each match before changing any storage.

use super::{Edit, Error, SlotUse, validate_size};

impl Edit<'_> {
    /// Read the original slot including object markers.
    ///
    /// # Errors
    ///
    /// Returns a selection or storage error if the slot cannot be resolved.
    pub fn original_text(&mut self) -> Result<&str, Error> {
        self.resolve_for(SlotUse::Attachment)?;
        self.before.as_deref().ok_or(Error::InvalidSource)
    }

    /// Stage a slot value for [`Self::commit_replacements`]. Existing
    /// structural markers must remain in the gaps between matches.
    ///
    /// # Errors
    ///
    /// Returns a selection, storage, allocation or text limit error.
    pub fn set_replacements(&mut self, value: &str) -> Result<&mut Self, Error> {
        self.resolve_for(SlotUse::Attachment)?;
        validate_size(value)?;
        self.after.clear();
        self.after
            .try_reserve_exact(value.len())
            .map_err(|_| Error::Allocation {
                amount: value.len(),
            })?;
        self.after.push_str(value);
        Ok(self)
    }
}
