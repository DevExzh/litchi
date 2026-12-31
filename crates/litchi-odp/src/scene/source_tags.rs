//! Preserve producer spacing when a source tag moves inside new markup.
//! A normal splice needs one publication. Only when the compact audit fails
//! do we separate the source separators from the authored elements. Audit the
//! compact elements, then splice the exact separators back against checked
//! ranges. Neither publication can change unrelated package members.

use std::ops::Range;

use super::parts::raw_attributes;
use crate::core::{AuthoredXmlFragment, OwnedPackage, XmlSourcePart, XmlSplicePublication};
use litchi_core::{Error, Result};
use litchi_odf_common::package::replace_content_xml_spliced;
use quick_xml::{Reader, events::Event};

#[derive(Default)]
pub(super) struct Layout {
    restore: Vec<(Range<usize>, AuthoredXmlFragment)>,
}

impl Layout {
    pub(super) fn is_empty(&self) -> bool {
        self.restore.is_empty()
    }

    /// Relocate a producer element intact before changing its opening
    /// tag. This also keeps indentation between paragraphs in flat files.
    pub(super) fn retag(&mut self, at: usize, old_len: usize, new: &str) -> Result<()> {
        let fragment = AuthoredXmlFragment::start_tag(new.as_bytes())?;
        self.restore.push((at..at + old_len, fragment));
        Ok(())
    }

    pub(super) fn audit(
        &mut self,
        raw: &mut String,
        at: usize,
        check: fn(Vec<u8>) -> Result<AuthoredXmlFragment>,
    ) -> Result<AuthoredXmlFragment> {
        let error = match check(raw.as_bytes().to_vec()) {
            Ok(fragment) => return Ok(fragment),
            Err(error) => error,
        };
        let mut reader = Reader::from_str(raw);
        let mut compact = String::new();
        let mut cursor = 0;
        // Include the attribute name and equals sign in a separator edit
        // so that it can be audited as nonempty escaped character data.
        let mut separator = |range: Range<usize>, replacement: &str| -> Result<()> {
            compact.push_str(&raw[cursor..range.start]);
            let from = at + compact.len();
            compact.push_str(replacement);
            let source = AuthoredXmlFragment::text(raw.as_bytes()[range.clone()].to_vec())?;
            self.restore.push((from..at + compact.len(), source));
            cursor = range.end;
            Ok(())
        };
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader
                .read_event()
                .map_err(|e| Error::InvalidFormat(e.to_string()))?;
            let end = reader.buffer_position() as usize;
            let tag = &raw[start..end];
            match event {
                Event::Start(e) | Event::Empty(e) => {
                    let mut previous = start + 1 + e.name().as_ref().len();
                    for (key, value) in raw_attributes(&tag.as_bytes()[1..]) {
                        let quote = value.as_ptr() as usize - raw.as_ptr() as usize - 1;
                        let old = &raw[previous..quote];
                        if old.len() != key.len() + 2 || !old.starts_with(' ') {
                            let key = std::str::from_utf8(key)
                                .map_err(|e| Error::InvalidFormat(e.to_string()))?;
                            separator(previous..quote, &format!(" {key}="))?;
                        }
                        previous = quote + value.len() + 2;
                    }
                },
                Event::End(_) => {},
                Event::Eof => break,
                _ => continue,
            }
            let close = end - if tag.ends_with("/>") { 2 } else { 1 };
            let before = raw[start..close].trim_ascii_end();
            if let Some((offset, _)) = before
                .char_indices()
                .next_back()
                .filter(|_| start + before.len() != close)
            {
                separator(start + offset..close, &before[offset..])?;
            }
        }
        if cursor == 0 {
            return Err(error);
        }
        compact.push_str(&raw[cursor..]);
        *raw = compact;
        check(raw.as_bytes().to_vec())
    }

    pub(super) fn finish(
        self,
        bytes: Vec<u8>,
        expected: &str,
        joins: &crate::core::xml_splice::TextJoins,
    ) -> Result<Vec<u8>> {
        let stage = OwnedPackage::from_bytes(bytes)?;
        let part = XmlSourcePart::load(&stage, "content.xml")?;
        let mut publication = XmlSplicePublication::new(part.clone());
        for (at, source) in self.restore {
            let at = joins.offset(at.start)..joins.offset(at.end);
            let proof = part.checked_range(at.clone(), &part.bytes()[at])?;
            publication.replace(proof, source)?;
        }
        replace_content_xml_spliced(&stage, expected, publication)
    }
}
