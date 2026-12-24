//! Resolve layout hints in the order the masters register their layouts.

use crate::{Error, Result};
use litchi_opc::PackURI;

#[derive(Clone, Copy)]
pub(crate) enum Selector<'a> {
    Exact(&'a str),
    Hint(&'a str),
}

impl<'a> Selector<'a> {
    pub(crate) fn text(self) -> &'a str {
        match self {
            Self::Exact(name) | Self::Hint(name) => name,
        }
    }

    pub(crate) fn resolve(self, presentation: &crate::Presentation<'_>) -> Result<PackURI> {
        let mut search = Search::new(self);
        for candidate in presentation.slide_layouts()? {
            let part = candidate.part().part();
            search.consider(&candidate.name()?, part.blob(), part.partname())?;
        }
        search.finish()
    }
}

#[derive(PartialEq, Eq, PartialOrd, Ord)]
enum Rank {
    Missing,
    Index,
    Type,
    Folded,
    Exact,
}

pub(crate) struct Search<'a> {
    selector: Selector<'a>,
    index: Option<usize>,
    ordinal: usize,
    rank: Rank,
    target: Option<PackURI>,
    matches: usize,
}

impl<'a> Search<'a> {
    pub(crate) fn new(selector: Selector<'a>) -> Self {
        let index = match selector {
            Selector::Hint("") => Some(1),
            Selector::Hint(name) => name.parse().ok(),
            Selector::Exact(_) => None,
        };
        Self {
            selector,
            index,
            ordinal: 0,
            rank: Rank::Missing,
            target: None,
            matches: 0,
        }
    }

    pub(crate) fn consider(&mut self, name: &str, xml: &[u8], uri: &PackURI) -> Result<()> {
        self.ordinal += 1;
        let hint = self.selector.text();
        let rank = if hint == name && !matches!(self.selector, Selector::Hint("")) {
            Rank::Exact
        } else if matches!(self.selector, Selector::Exact(_)) {
            return Ok(());
        } else if !hint.is_empty()
            && (name.eq_ignore_ascii_case(hint)
                || !name.is_ascii() && name.to_lowercase() == hint.to_lowercase())
        {
            Rank::Folded
        } else if !hint.is_empty() && self.rank < Rank::Type && matches_type(xml, hint)? {
            Rank::Type
        } else if Some(self.ordinal) == self.index {
            Rank::Index
        } else {
            return Ok(());
        };
        if rank > self.rank {
            self.target = Some(uri.clone());
            self.rank = rank;
            self.matches = 1;
        } else if rank == self.rank {
            self.matches += 1;
        }
        Ok(())
    }

    pub(crate) fn finish(self) -> Result<PackURI> {
        let name = self.selector.text();
        if self.matches > 1 {
            return Err(Error::AmbiguousSlideLayoutName {
                name: name.to_owned(),
                matches: self.matches,
            });
        }
        self.target
            .ok_or_else(|| Error::SlideLayoutNameNotFound(name.to_owned()))
    }
}

fn matches_type(xml: &[u8], hint: &str) -> Result<bool> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event()? {
            Event::Start(root) | Event::Empty(root) => {
                let kind = litchi_ooxml_common::xml::unqualified_attribute_value(
                    &root,
                    b"type",
                    reader.decoder(),
                )?;
                return Ok(kind.is_some_and(|kind| kind.trim().eq_ignore_ascii_case(hint)));
            },
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}
