//! Read annotations without another walk over unrelated slide content.
use super::{Info, inventory};
use crate::scene::Scene;
use litchi_odf_common::XmlStreamLimits;
use quick_xml::{Reader, events::Event};

impl Scene {
    /// The page-level comments of this scene. Shape anchors and locally
    /// scoped namespace declarations need the full annotation inventory.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid annotation content or an XML limit.
    pub fn comments(&self, xml: &str, limits: &XmlStreamLimits) -> litchi_core::Result<Vec<Info>> {
        match self.comment_xml(xml) {
            Some(doc) => inventory(&doc, limits),
            None => inventory(xml, limits),
        }
    }

    // Retain the source root and page start tags so the annotation reader
    // sees the same namespace scope and slide positions as in the original.
    fn comment_xml(&self, xml: &str) -> Option<String> {
        let mut reader = Reader::from_str(xml);
        let root = loop {
            match reader.read_event().ok()? {
                Event::Start(t) => break t,
                Event::Eof => return None,
                _ => {},
            }
        };
        let end = litchi_odf_common::core::private::XmlOffsets::new(xml)
            .position(reader.buffer_position())
            .ok()?;
        if xml
            .get(end..self.pages.first()?.range.start)?
            .contains("xmlns")
        {
            return None;
        }
        let mut doc = xml.get(..end)?.to_owned();
        let mut ranges = self.direct.as_ref()?.iter().peekable();
        for page in &self.pages {
            let open = xml.get(page.start_tag.clone())?;
            doc.push_str(open);
            if page.empty {
                continue;
            }
            while let Some(r) = ranges.next_if(|r| r.start < page.range.end) {
                doc.push_str(xml.get(r.clone())?);
            }
            let tail = xml.get(page.range.clone())?;
            doc.push_str(&tail[tail.rfind("</")?..]);
        }
        doc.push_str(&format!(
            "</{}>",
            std::str::from_utf8(root.name().as_ref()).ok()?
        ));
        Some(doc)
    }
}
