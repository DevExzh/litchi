//! Source ranges for review and lazy decoding of the revision text.
use super::{Body, NodeId};
use crate::parser::{TrackChange, TrackedChanges, codec};
use litchi_core::Result;
use std::ops::Range;
use std::sync::OnceLock;

#[derive(Default, Debug)]
pub(super) struct Index {
    pub(super) regions: Vec<Range<u32>>,
    pub(super) markers: Vec<(Range<u32>, NodeId, bool)>,
    changes: OnceLock<(TrackedChanges, Option<String>)>,
}

impl Index {
    pub(super) fn read(&self, xml: &str) -> Result<&TrackedChanges> {
        if let Some(held) = self.changes.get() {
            return Ok(&held.0);
        }
        let mut changes = codec::parse_change_declarations(xml, true)?;
        let problem = codec::correlate_change_ranges(xml, &mut changes.changes)?;
        Ok(&self.changes.get_or_init(|| (changes, problem)).0)
    }
}

impl<'a> Body<'a> {
    /// Number of declared changed regions, without decoding their contents.
    #[must_use]
    pub fn revision_count(self) -> usize {
        self.tree.revisions.as_ref().map_or(0, |r| r.regions.len())
    }

    /// An incomplete range omitted from the most recent revision listing.
    #[doc(hidden)]
    pub fn revision_warning(self) -> Option<&'a str> {
        self.tree.revisions.as_ref()?.changes.get()?.1.as_deref()
    }

    /// Changes in declaration order with live ranges matched by ID.
    ///
    /// # Errors
    /// Returns an error for malformed declarations or invalid range references.
    pub fn revisions(self) -> Result<&'a [TrackChange]> {
        match &self.tree.revisions {
            None => Ok(&[]),
            Some(index) => Ok(&index.read(self.content)?.changes),
        }
    }
}

impl Body<'_> {
    /// Whether the styles part contains revision declarations.
    #[must_use]
    pub fn has_story_changes(self) -> bool {
        self.tree.story_changes
    }

    /// Describe the first change outside the body without numbering it as a body revision.
    #[doc(hidden)]
    pub fn story_warning(self) -> Option<String> {
        use quick_xml::events::Event;
        if !self.has_story_changes() {
            return None;
        }
        let mut reader = quick_xml::Reader::from_str(self.styles);
        let root = loop {
            match reader.read_event().ok()? {
                Event::Start(tag) => break tag,
                Event::Eof => return None,
                _ => {},
            }
        };
        let mut ordinals = [0, 0];
        for region in super::Parts::build(self).ok()?.view(self).regions() {
            let header = region.kind().is_header();
            let ordinal = &mut ordinals[usize::from(header)];
            *ordinal += 1;
            if !region.xml().contains("changed-region") {
                continue;
            }
            let name = if header { "header" } else { "footer" };
            let path = format!("/{name}[{ordinal}]");
            // Use the source root bindings for the existing declaration reader.
            let xml = format!(
                "<{}>{}</{}>",
                std::str::from_utf8(&root).ok()?,
                region.xml(),
                std::str::from_utf8(root.name().as_ref()).ok()?
            );
            let Ok(history) = codec::parse_change_declarations(&xml, true) else {
                return Some(format!("unreadable revision history in {path}"));
            };
            if let Some(change) = history.changes.first() {
                let kind = match change.change_type {
                    crate::parser::ChangeType::Insertion => "insertion",
                    crate::parser::ChangeType::Deletion => "deletion",
                    crate::parser::ChangeType::FormatChange => "format change",
                };
                let author = change
                    .author
                    .as_deref()
                    .filter(|v| !v.is_empty())
                    .unwrap_or("unknown author");
                return Some(format!(
                    "{path} contains an unlisted {kind} {} by {author}",
                    change.id
                ));
            }
        }
        None
    }
}
