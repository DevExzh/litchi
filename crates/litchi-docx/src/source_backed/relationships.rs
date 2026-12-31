//! Relationship targets of the parts that hold a story.

use super::{Package, Result};
use crate::image::link::{Story, target_of};
use crate::object::{EmbeddedPart, embedded_target};

impl Package {
    /// Read direct inlines with the effective relationships of their story.
    ///
    /// # Errors
    /// Returns an error for a missing part, malformed XML or a changed source.
    #[doc(hidden)]
    pub fn story_inlines(
        &self,
        story: Story<'_>,
        paragraph: &crate::Paragraph,
    ) -> Result<Vec<crate::Inline>> {
        self.check_source()?;
        let result = self.with_main_relationships(|main| {
            story
                .read(main, |part| {
                    let links = match (part, &self.effective) {
                        (None, _) => paragraph.inlines_with_relationships(main),
                        (Some(name), Some(topology)) => {
                            paragraph.inlines_with_relationships(topology.part(name)?.rels())
                        },
                        (Some(name), None) => paragraph.inlines_with_relationships(
                            self.source_backed_package()?.part(name)?.rels(),
                        ),
                    };
                    links.map(Some)
                })?
                .ok_or_else(|| crate::Error::PartNotFound("story".to_owned()))
        });
        self.check_source()?;
        result
    }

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

    /// As [`crate::Package::embedded_part`].
    ///
    /// # Errors
    /// Returns an error for an invalid part name, a missing story or a
    /// source that changed.
    pub fn embedded_part(&self, story: Story<'_>, id: &str) -> Result<Option<EmbeddedPart>> {
        self.with_main_relationships(|main| {
            let name = story.read(main, |story| {
                Ok(match (story, &self.effective) {
                    (None, _) => embedded_target(main, id),
                    (Some(name), Some(topology)) => {
                        embedded_target(topology.part(name)?.rels(), id)
                    },
                    (Some(name), None) => {
                        embedded_target(self.source_backed_package()?.part(name)?.rels(), id)
                    },
                })
            })?;
            let Some(name) = name else { return Ok(None) };
            use litchi_ooxml_common::embedded;
            let info = match &self.effective {
                Some(topology) => embedded::prepared_part_info(topology, &name)?,
                None => embedded::source_part_info(self.source_backed_package()?, &name)?,
            };
            Ok(info.map(|(content_type, size)| EmbeddedPart { content_type, size }))
        })
    }
}
