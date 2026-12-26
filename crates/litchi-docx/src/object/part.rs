//! The part that holds an embedded object's file.

use litchi_opc::PackURI;
use litchi_opc::rel::Relationships;

use crate::error::Result;
use crate::image::Story;

/// The content type and the size of an embedded part, read without its
/// content.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EmbeddedPart {
    pub(crate) content_type: String,
    pub(crate) size: u64,
}

impl EmbeddedPart {
    /// The content type of the part.
    #[must_use]
    pub fn content_type(&self) -> &str {
        &self.content_type
    }

    /// The size of the part in bytes, not compressed.
    #[must_use]
    pub const fn size(&self) -> u64 {
        self.size
    }
}

/// The internal part that `id` of `relationships` names.
pub(crate) fn embedded_target(relationships: &Relationships, id: &str) -> Option<PackURI> {
    let relationship = relationships.get(id)?;
    (!relationship.is_external())
        .then(|| relationship.target_partname().ok())
        .flatten()
}

impl crate::Package {
    /// The part that relationship `id` of the part of `story` names, such as
    /// the one of [`super::EmbeddedObject::ole_r_id`]. `None` when there is
    /// no such part in the package.
    ///
    /// # Errors
    /// Returns an error for an invalid part name or a missing story.
    pub fn embedded_part(&self, story: Story<'_>, id: &str) -> Result<Option<EmbeddedPart>> {
        let opc = self.opc_package();
        let name = story.read(opc.main_document_part()?.rels(), |story| match story {
            None => Ok(embedded_target(opc.main_document_part()?.rels(), id)),
            Some(name) => Ok(embedded_target(opc.get_part(name)?.rels(), id)),
        })?;
        Ok(name
            .and_then(|name| opc.get_part(&name).ok())
            .map(|part| EmbeddedPart {
                content_type: part.content_type().to_owned(),
                size: part.blob().len() as u64,
            }))
    }
}
