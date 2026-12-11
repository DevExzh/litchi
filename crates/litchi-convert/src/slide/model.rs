//! The neutral presentation model both directions convert through: the
//! typed authoring model of `litchi-pptx`.

pub(crate) use litchi_pptx::authoring::*;

/// A presentation together with the document properties specific to its source.
pub(crate) struct SourceDeck {
    pub deck: Deck,
    /// At least one native Graph object retained both its storage and a preview.
    pub has_graph_preview: bool,
    pub thumbnail: Option<super::metadata::Thumbnail>,
    pub document_summary: Option<litchi_ole_common::property_set::Stream>,
}

impl From<Deck> for SourceDeck {
    fn from(deck: Deck) -> Self {
        Self {
            deck,
            document_summary: None,
            has_graph_preview: false,
            thumbnail: None,
        }
    }
}
