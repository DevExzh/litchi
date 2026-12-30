//! Reserve control identifiers across all the stories of a document.

use std::collections::HashSet;
use std::sync::{
    Arc,
    atomic::{AtomicI32, Ordering},
};

use super::super::marks::source_or;
use super::{Docx, Result, unsupported};

pub(in crate::format::docx) struct Ids {
    used: Arc<HashSet<i32>>,
    last: AtomicI32,
}

impl Clone for Ids {
    fn clone(&self) -> Self {
        Self {
            used: self.used.clone(),
            last: AtomicI32::new(self.last.load(Ordering::Relaxed)),
        }
    }
}

impl Ids {
    // The original ids stay reserved even after removal. Each immutable
    // successor gets its own cursor, so rollback cannot consume an id.
    pub(super) fn next(doc: &Docx, xml: &[u8]) -> Result<i32> {
        Self::after(doc, xml, 0)
    }

    pub(in crate::format::docx) fn after(doc: &Docx, xml: &[u8], previous: i32) -> Result<i32> {
        let cache = &doc.0.control_ids;
        let ids = if let Some(ids) = cache.get() {
            ids
        } else {
            let mut used = HashSet::new();
            collect(xml, &mut used)?;
            for part in source_or(doc, |p| p.story_parts(), |p| p.story_parts())? {
                if let Some(bytes) = source_or(
                    doc,
                    |p| p.part_xml(part.name()),
                    |p| p.part_xml(part.name()),
                )? {
                    collect(&bytes, &mut used)?;
                }
            }
            cache.get_or_init(|| Self {
                used: Arc::new(used),
                last: AtomicI32::new(0),
            })
        };
        (ids.last.load(Ordering::Relaxed).max(previous)..i32::MAX)
            .map(|i| i + 1)
            .find(|id| !ids.used.contains(id))
            .ok_or_else(|| unsupported("no available content control id"))
    }

    pub(in crate::format::docx) fn published(doc: &Docx, id: i32) {
        if let Some(ids) = doc.0.control_ids.get() {
            ids.last.store(id, Ordering::Relaxed);
        }
    }
}

fn collect(xml: &[u8], ids: &mut HashSet<i32>) -> Result<()> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    if memchr::memmem::find(xml, b"sdtPr").is_none() {
        return Ok(());
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader
            .read_event()
            .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?
        {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"id" => {
                for a in e.checked_attributes().flatten() {
                    if a.key.local_name().as_ref() == b"val"
                        && let Ok(s) = a.decoded_and_normalized_value(
                            quick_xml::XmlVersion::Explicit1_0,
                            reader.decoder(),
                        )
                        && let Ok(id) = s.trim().parse::<i32>()
                    {
                        ids.insert(id);
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(())
}
