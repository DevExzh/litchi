//! Preserve stylesheet allocation order when batching individual cell edits.
use super::{Address, Commit, Edit, HashMap, Result};

impl Edit {
    /// Like [`Self::commit`], allocating new styles on each existing sheet
    /// in command order. Unlisted addresses retain their ordinary order.
    ///
    /// # Errors
    /// As for [`Self::commit`].
    #[doc(hidden)]
    pub fn commit_with_style_order(self, order: &HashMap<Address, usize>) -> Result<Commit> {
        self.finish(None, Some(order))
    }
}
