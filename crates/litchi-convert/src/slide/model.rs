//! The neutral presentation model both directions convert through: the
//! typed authoring model of `litchi-pptx`.

pub(crate) use litchi_pptx::authoring::*;

/// A presentation together with the document properties specific to its source.
pub(crate) struct SourceDeck {
    pub deck: Deck,
    pub media: MediaAssets,
    pub actions: DrawingActions,
    pub output_tips: std::collections::HashMap<ClickSite, String>,
    pub thumbnail: Option<super::metadata::Thumbnail>,
    pub document_summary: Option<litchi_ole_common::property_set::Stream>,
}

impl From<Deck> for SourceDeck {
    fn from(deck: Deck) -> Self {
        Self {
            deck,
            media: Default::default(),
            actions: Default::default(),
            output_tips: Default::default(),
            document_summary: None,
            thumbnail: None,
        }
    }
}
