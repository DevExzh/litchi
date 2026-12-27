//! Source ranges and authored fragments of a scene splice.
use super::{Range, group};

/// A checked replacement fragment.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Fragment {
    /// Escaped character data.
    Text(String),
    /// Balanced markup.
    Markup(String),
    /// One rewritten start tag.
    StartTag(String),
    /// The closing tag when a line becomes a connector.
    EndTag(String),
    /// Authored group tags around relocated source elements.
    Group(Box<group::GroupMarkup>),
    /// Source markup relocated from another range of the same part.
    Relocated(Range<usize>),
    /// Removal.
    Delete,
}

impl Fragment {
    pub(crate) fn bytes<'a>(&'a self, xml: &'a str) -> &'a str {
        match self {
            Self::Text(text) | Self::Markup(text) | Self::StartTag(text) | Self::EndTag(text) => {
                text
            },
            Self::Group(group) => &group.xml,
            Self::Relocated(range) => &xml[range.clone()],
            Self::Delete => "",
        }
    }
}

/// The splices of one change list, sorted and disjoint.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Plan {
    pub(crate) edits: Vec<(Range<usize>, Fragment)>,
}

impl Plan {
    /// Whether the plan changes nothing.
    pub(crate) fn is_empty(&self) -> bool {
        self.edits.is_empty()
    }

    /// Assemble the changed text.
    pub(crate) fn assemble(&self, xml: &str) -> String {
        let added: usize = self
            .edits
            .iter()
            .map(|(_, fragment)| fragment.bytes(xml).len())
            .sum();
        let mut out = String::with_capacity(xml.len() + added);
        let mut cursor = 0;
        for (range, fragment) in &self.edits {
            out.push_str(&xml[cursor..range.start]);
            out.push_str(fragment.bytes(xml));
            cursor = range.end;
        }
        out.push_str(&xml[cursor..]);
        out
    }
}
