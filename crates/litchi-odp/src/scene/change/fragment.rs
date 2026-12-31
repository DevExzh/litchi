//! Source ranges and authored fragments of a scene splice.
use super::{Range, Result, group};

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
    /// Relocated element with a replacement opening tag.
    Retagged(Box<(Range<usize>, usize, String)>),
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
            Self::Retagged(data) => &data.2,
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
    pub(crate) fn assemble(
        &self,
        xml: &str,
        joins: &mut crate::core::xml_splice::TextJoins,
    ) -> Result<String> {
        let added: usize = self.edits.iter().map(|(_, f)| f.bytes(xml).len()).sum();
        let mut out = String::with_capacity(xml.len() + added);
        let mut cursor = 0;
        for (range, fragment) in &self.edits {
            joins.push_str(&mut out, &xml[cursor..range.start]);
            joins.push_str(&mut out, fragment.bytes(xml));
            cursor = range.end;
        }
        joins.push_str(&mut out, &xml[cursor..]);
        joins.finish_string(out)
    }
}
