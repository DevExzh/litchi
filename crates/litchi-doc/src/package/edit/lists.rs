//! DOC list instances in the package transaction.
use super::{Edit, Result};

impl Edit<'_> {
    /// Retarget the zero-based LFO at `index` to the zero-based definition,
    /// or append at the current count. Only a new instance accepts level
    /// starts. An empty slice continues the definition's counters.
    ///
    /// # Errors
    ///
    /// Refuses unavailable levels, ambiguous definitions, invalid starts
    /// and changing a multilevel instance to a simple list.
    pub fn write_list_override(
        &mut self,
        index: usize,
        definition: usize,
        starts: &[(u8, u32)],
    ) -> Result<()> {
        self.inner_mut()?
            .write_list_override(index, definition, starts)
            .map_err(Into::into)
    }
}
