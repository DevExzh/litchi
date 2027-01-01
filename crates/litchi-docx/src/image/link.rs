//! Resolving the click link of a picture.
//!
//! [`InlineImage::hyperlink_relationship_id`](super::InlineImage::hyperlink_relationship_id)
//! names a relationship of the part that holds the picture; the packages
//! resolve it to its target.

use litchi_opc::PackURI;
use litchi_opc::rel::Relationships;

use crate::error::{Error, Result};

/// The part that holds a picture, and so the relationships it uses.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Story<'a> {
    /// The main document part.
    Main,
    /// A header or footer part, by its part name.
    Part(&'a str),
    /// The footnotes part.
    Footnotes,
    /// The endnotes part.
    Endnotes,
}

impl Story<'_> {
    /// The related part of a header, footer or note story.
    #[inline(never)]
    pub(crate) fn related_part(self, main: &Relationships) -> Result<PackURI> {
        self.read(main, |part| Ok(part.cloned()))?
            .ok_or_else(|| Error::PartNotFound("story".to_owned()))
    }

    /// The target of relationship `id` of this story. `read` reads it from
    /// the relationships of another part than the main one.
    pub(crate) fn target(
        self,
        main: &Relationships,
        id: &str,
        read: impl FnOnce(&PackURI) -> Result<Option<String>>,
    ) -> Result<Option<String>> {
        self.read(main, |part| match part {
            None => Ok(target_of(main, id)),
            Some(name) => read(name),
        })
    }

    /// What `read` finds in the part of this story: the main one for `None`.
    pub(crate) fn read<T>(
        self,
        main: &Relationships,
        read: impl FnOnce(Option<&PackURI>) -> Result<Option<T>>,
    ) -> Result<Option<T>> {
        let suffix = match self {
            Self::Main => return read(None),
            Self::Part(name) => {
                return read(Some(&PackURI::new(name.to_owned()).map_err(Error::Uri)?));
            },
            Self::Footnotes => "/footnotes",
            Self::Endnotes => "/endnotes",
        };
        match main
            .iter()
            .find(|edge| !edge.is_external() && edge.reltype().ends_with(suffix))
        {
            Some(edge) => read(Some(&edge.target_partname()?)),
            None => Ok(None),
        }
    }
}

/// The target of relationship `id`, as the relationship writes it.
pub(crate) fn target_of(relationships: &Relationships, id: &str) -> Option<String> {
    Some(relationships.get(id)?.target_ref().to_owned())
}

impl crate::Package {
    /// The target of relationship `id` of the part that holds `story`: an
    /// address, or `#` and a bookmark name. `None` when it has no such
    /// relationship.
    ///
    /// # Errors
    /// Returns an error for an invalid part name or a missing part.
    pub fn relationship_target(&self, story: Story<'_>, id: &str) -> Result<Option<String>> {
        let opc = self.opc_package();
        story.target(opc.main_document_part()?.rels(), id, |name| {
            Ok(target_of(opc.get_part(name)?.rels(), id))
        })
    }
}
