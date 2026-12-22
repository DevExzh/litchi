//! Resolve drawing ID collisions among authored and preserved body elements.

use super::BodyElement;
use crate::error::{Error, Result};

// Reserve IDs before resolving collisions so a new drawing cannot take an
// existing drawing's ID, even when inserted before it. Only authored drawings
// are eligible for renumbering.
#[derive(Default)]
pub(super) struct DrawingIds {
    claimed: std::collections::HashMap<u32, bool>,
    authored: Vec<(std::ops::Range<usize>, u32)>,
}

impl DrawingIds {
    pub(super) fn observe(&mut self, xml: &str, start: usize, element: &BodyElement) -> Result<()> {
        use quick_xml::events::Event;
        let fragment = &xml[start..];
        if !fragment.contains("docPr") {
            return Ok(());
        }
        let authored = matches!(element, BodyElement::Paragraph(_) | BodyElement::Table(_));
        let mut reader = quick_xml::Reader::from_str(fragment);
        loop {
            let at = start + reader.buffer_position() as usize;
            let tag = match reader.read_event()? {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::Eof => break,
                _ => continue,
            };
            if tag.local_name().as_ref() != b"docPr" {
                continue;
            }
            let end = start + reader.buffer_position() as usize;
            if let Some((range, _)) = crate::picture_spans::find_attribute(&xml[at..end], "id") {
                let range = at + range.start..at + range.end;
                if let Ok(raw) = quick_xml::escape::unescape(&xml[range.clone()])
                    && let Ok(id) = raw.trim().parse::<u32>()
                {
                    if authored && tag.name().as_ref() == b"wp:docPr" {
                        self.claimed.entry(id).or_insert(false);
                        self.authored.push((range, id));
                    } else {
                        self.claimed.insert(id, true);
                    }
                }
            }
        }
        Ok(())
    }

    pub(super) fn finish(mut self, xml: &mut String) -> Result<()> {
        let mut free = 1..=u32::MAX;
        let mut out = String::new();
        let mut offset = 0;
        for (range, id) in self.authored {
            if self.claimed.insert(id, true) == Some(true) {
                let next = free
                    .find(|n| !self.claimed.contains_key(n))
                    .ok_or_else(|| Error::InvalidFormat("drawing ID space exhausted".into()))?;
                out.push_str(&xml[offset..range.start]);
                out.push_str(&next.to_string());
                offset = range.end;
            }
        }
        if offset != 0 {
            out.push_str(&xml[offset..]);
            *xml = out;
        }
        Ok(())
    }
}
