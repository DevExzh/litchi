//! Review each related Word story at its own byte offsets. Headers shared
//! between sections occur once in the relationship inventory.

use super::{Docx, Reader, Result, bulk::Review, unsupported};
use crate::format::docx::parts::source_or;
use litchi_core::xml::ReaderOrigin;
use litchi_docx::document::substitute::StoryKind;
use litchi_opc::PackURI;
use std::{collections::HashMap, sync::Arc};

pub(in crate::format::docx) struct StoryEdit {
    pub name: PackURI,
    pub before: Arc<Vec<u8>>,
    pub after: Arc<Vec<u8>>,
}

impl Docx {
    pub(super) fn review_stories(
        &self,
        bulk: &mut Review<'_>,
        accept: bool,
        mut budget: usize,
    ) -> Result<Vec<StoryEdit>> {
        let mut edits = Vec::new();
        let mut parts = source_or(self, |p| p.story_parts(), |p| p.story_parts())?;
        // Relationship iteration order can vary between owners. Keep both
        // the allocation of the remaining budget and warning order stable.
        parts.sort_unstable_by(|a, b| a.name().cmp(b.name()));
        let limits = match self.owner() {
            super::super::DocxOwner::Source(p) => p.semantic_limits(),
            super::super::DocxOwner::Eager(p) => p.semantic_limits(),
        };
        for part in parts {
            let name = part.name();
            let Some(before) = source_or(self, |p| p.part_xml(name), |p| p.part_xml(name))? else {
                bulk.skipped(name, "the related story is missing");
                continue;
            };
            // Check local names without assuming a namespace prefix. The
            // reader resolves any matches, including namespace aliases.
            if ![
                b"ins".as_slice(),
                b"del",
                b"move",
                b"Change",
                b"cellI",
                b"cellD",
                b"cellM",
            ]
            .iter()
            .any(|needle| memchr::memmem::find(&before, needle).is_some())
            {
                continue;
            }
            let records = match Reader::new(limits.revisions_value()).main_xml(&before) {
                Ok(records) => records,
                Err(litchi_docx::Error::InvalidFormat(_) | litchi_docx::Error::Xml(_)) => {
                    bulk.skipped(name, "the story has invalid revision markup");
                    continue;
                },
                Err(litchi_docx::Error::RevisionLimit { .. }) => {
                    bulk.skipped(name, "the story exceeds the revision reader limits");
                    continue;
                },
                Err(error) => return Err(error.into()),
            };
            let mut selected = HashMap::new();
            let origin = ReaderOrigin::of(&before);
            for marker in records.iter().filter(|r| !r.is_historical()) {
                let at = marker
                    .source_offset()
                    .and_then(|n| origin.offset(n as u64))
                    .ok_or_else(|| unsupported("the tracked revision has no source position"))?;
                selected.insert(at, marker.revision_type());
            }
            if selected.is_empty() {
                continue;
            }
            // The relationship alone cannot authorize editing a different kind of part.
            if !matches_root(&before, part.kind())? {
                bulk.skipped(name, "the story root does not match its relationship");
                continue;
            }
            // Direct setters have no warning channel. They only publish
            // a secondary part when its entire selection can be reviewed.
            bulk.boxes = super::boxes::possible(&before, &records);
            let after = match bulk.apply(&before, limits, selected, accept, budget, name) {
                Ok(after) => after,
                Err(error)
                    if matches!(
                        error.code(),
                        crate::Code::UnsupportedCapability
                            | crate::Code::LimitExceeded
                            | crate::Code::CorruptFile
                    ) =>
                {
                    bulk.skipped(name, error.message());
                    continue;
                },
                Err(error) => return Err(error),
            };
            if after != before {
                budget = budget.saturating_sub(before.len() + after.len());
                edits.push(StoryEdit {
                    name: PackURI::new(name.to_owned()).map_err(litchi_docx::Error::Uri)?,
                    before,
                    after,
                });
            }
        }
        Ok(edits)
    }
}

pub(in crate::format::docx) fn matches_root(bytes: &[u8], kind: StoryKind) -> Result<bool> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::NsReader::from_reader(bytes);
    loop {
        match reader.read_event().map_err(super::bad_xml)? {
            Event::Start(tag) => {
                let (ns, local) = reader.resolver().resolve_element(tag.name());
                return Ok(super::word(ns)
                    && matches!(
                        (kind, local.as_ref()),
                        (StoryKind::Header, b"hdr")
                            | (StoryKind::Footer, b"ftr")
                            | (StoryKind::Footnotes, b"footnotes")
                            | (StoryKind::Endnotes, b"endnotes")
                            | (StoryKind::Comments, b"comments")
                    ));
            },
            Event::Empty(_) | Event::Eof => return Ok(false),
            _ => {},
        }
    }
}
