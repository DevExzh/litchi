//! The neutral presentation model both directions convert through: the
//! typed authoring model of `litchi-pptx`.

pub(crate) use litchi_pptx::authoring::*;

/// A presentation together with the document properties specific to its source.
pub(crate) struct SourceDeck {
    pub deck: Deck,
    /// Imported ODP page names for the PresentationML common slide data.
    #[cfg(feature = "odp")]
    pub slide_names: Vec<(usize, String)>,
    pub thumbnail: Option<super::metadata::Thumbnail>,
    pub document_summary: Option<litchi_ole_common::property_set::Stream>,
}

impl From<Deck> for SourceDeck {
    fn from(deck: Deck) -> Self {
        Self {
            deck,
            #[cfg(feature = "odp")]
            slide_names: Vec::new(),
            document_summary: None,
            thumbnail: None,
        }
    }
}
