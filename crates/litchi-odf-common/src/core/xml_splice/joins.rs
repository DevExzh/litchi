//! XML character data cannot contain a literal CDATA closing delimiter.
//! Each input slice is already checked. Only the last two bytes on either
//! side of a join can create a new delimiter.
use super::{MAX_PART_BYTES, invalid_error};
use litchi_core::Result;
use quick_xml::{Reader, events::Event};

/// Candidate offsets of a greater-than sign formed across joined slices.
#[doc(hidden)]
#[derive(Default)]
pub struct TextJoins(Vec<usize>);

impl TextJoins {
    /// Append a source slice or a replacement. Empty slices do not break a join.
    pub fn push_str(&mut self, out: &mut String, text: &str) {
        self.note(out.as_bytes(), text.as_bytes());
        out.push_str(text);
    }

    pub(super) fn append(&mut self, out: &mut Vec<u8>, bytes: &[u8]) {
        self.note(out, bytes);
        out.extend_from_slice(bytes);
    }

    fn note(&mut self, out: &[u8], bytes: &[u8]) {
        if out.ends_with(b"]") {
            if bytes.starts_with(b"]>") {
                self.0.push(out.len() + 1);
            } else if bytes.starts_with(b">") && out.ends_with(b"]]") {
                self.0.push(out.len());
            }
        }
    }

    /// Keep the original string allocation on the normal path.
    pub fn finish_string(&mut self, out: String) -> Result<String> {
        if self.0.is_empty() {
            return Ok(out);
        }
        let mut bytes = out.into_bytes();
        self.finish(&mut bytes)?;
        String::from_utf8(bytes).map_err(|e| invalid_error(e.to_string()))
    }

    /// Escape only joins in character data. CDATA ends, attribute values,
    /// comments and processing instructions keep their original bytes.
    pub(super) fn finish(&mut self, xml: &mut Vec<u8>) -> Result<()> {
        if self.0.is_empty() {
            return Ok(());
        }
        let base = if xml.starts_with(b"\xef\xbb\xbf") {
            3
        } else {
            0
        };
        let mut reader = Reader::from_reader(&xml[base..]);
        let mut next = 0;
        let mut count = 0;
        while next < self.0.len() {
            let event = reader
                .read_event()
                .map_err(|e| invalid_error(e.to_string()))?;
            if matches!(event, Event::Eof) {
                break;
            }
            let end = base + reader.buffer_position() as usize;
            while next < self.0.len() && self.0[next] < end {
                let at = self.0[next];
                if matches!(event, Event::Text(_))
                    && xml.get(at - 2..=at) == Some(b"]]>")
                    && (count == 0 || self.0[count - 1] < at)
                {
                    self.0[count] = at;
                    count += 1;
                }
                next += 1;
            }
        }
        self.0.truncate(count);
        if count == 0 {
            return Ok(());
        }
        let mut end = xml.len();
        let size = end
            .checked_add(3 * count)
            .filter(|&n| n <= MAX_PART_BYTES)
            .ok_or_else(|| invalid_error("spliced XML part exceeds the size limit"))?;
        xml.try_reserve_exact(size - end)
            .map_err(|e| invalid_error(e.to_string()))?;
        xml.resize(size, 0);
        let mut to = size;
        for &at in self.0.iter().rev() {
            to -= end - at - 1;
            xml.copy_within(at + 1..end, to);
            to -= 4;
            xml[to..to + 4].copy_from_slice(b"&gt;");
            end = at;
        }
        Ok(())
    }

    /// Translate a later source-spelling restoration through the escapes.
    pub fn offset(&self, at: usize) -> usize {
        at + 3 * self.0.partition_point(|&pos| pos < at)
    }
}

#[cfg(test)]
mod tests {
    use super::super::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};
    use std::sync::Arc;

    #[test]
    fn character_data_at_splice_boundaries_remains_well_formed() {
        for (source, edits) in [
            ("]x>", vec![("x", "]")]),
            ("]]x>", vec![("x", "")]),
            ("xy>", vec![("x", "]"), ("y", "]")]),
            ("x]>", vec![("x", "]")]),
            ("]x<gap/>y>", vec![("x", "]"), ("<gap/>", ""), ("y", "")]),
            ("]xy", vec![("x", "]"), ("y", ">")]),
        ] {
            let xml = format!("<p>{source}</p>");
            let part = XmlSourcePart {
                archive: Arc::default(),
                bytes: Arc::new(xml.as_bytes().to_vec()),
                media_type: "text/xml".into(),
                path: "content.xml".into(),
            };
            let mut plan = XmlSplicePublication::new(part.clone());
            for (needle, value) in edits {
                let i = xml.find(needle).unwrap();
                let range = i..i + needle.len();
                let proof = part
                    .checked_range(range.clone(), &part.bytes()[range])
                    .unwrap();
                let fragment = if value.is_empty() {
                    AuthoredXmlFragment::deletion()
                } else {
                    AuthoredXmlFragment::text(value.as_bytes()).unwrap()
                };
                plan.replace(proof, fragment).unwrap();
            }
            let (_, actual, _) = plan.assemble().unwrap();
            let _ = xml_minifier::audit::verify_source(&actual, Default::default()).unwrap();
            assert_eq!(actual, b"<p>]]&gt;</p>", "{xml}");
        }
    }

    #[test]
    fn only_escape_joins_in_character_data() {
        let mut joins = super::TextJoins::default();
        let mut out = String::new();
        for part in [
            "<p a=']]",
            ">'><!--]",
            "]><?x ]]",
            ">--><![CDATA[x]]",
            ">a]",
            "]>b]]",
            "></p>",
        ] {
            joins.push_str(&mut out, part);
        }
        let xml = joins.finish_string(out).unwrap();
        assert_eq!(
            xml,
            "<p a=']]>'><!--]]><?x ]]>--><![CDATA[x]]>a]]&gt;b]]&gt;</p>"
        );
        let _ = xml_minifier::audit::verify_source(xml.as_bytes(), Default::default()).unwrap();
    }
}
