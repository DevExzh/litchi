//! Relationship targets of the parts that hold a story.

use super::{Package, Result};
use crate::image::link::{Story, target_of};

impl Package {
    /// The target of relationship `id` of the part that holds `story`: an
    /// address, or `#` and a bookmark name. `None` when it has no such
    /// relationship.
    ///
    /// # Errors
    /// Returns an error for an invalid part name, a missing part or a source
    /// that changed.
    pub fn relationship_target(&self, story: Story<'_>, id: &str) -> Result<Option<String>> {
        self.with_main_relationships(|main| {
            story.target(main, id, |name| {
                Ok(match &self.effective {
                    Some(topology) => target_of(topology.part(name)?.rels(), id),
                    None => target_of(self.source_backed_package()?.part(name)?.rels(), id),
                })
            })
        })
    }
}
