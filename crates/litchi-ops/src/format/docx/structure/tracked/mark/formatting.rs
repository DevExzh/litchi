//! Word keeps paragraph formatting and paragraph-mark formatting in
//! separate histories. Neither snapshot may contain live change records.

use super::{Edits, Properties, Result, Snapshot, append, bad_xml, refusal, unsupported};
use quick_xml::{Reader, events::Event};
use std::borrow::Cow;

impl Properties {
    pub(super) fn save(
        &self,
        doc: &Snapshot,
        prior: Option<&Properties>,
        attributes: &str,
        mut first_id: Option<i64>,
        allocate: &mut dyn FnMut() -> Result<i64>,
        edits: &mut Edits,
    ) -> Result<()> {
        if let Some(cause) = prior.and_then(|p| p.blocked) {
            return Err(refusal(cause));
        }
        let xml = doc.xml_bytes();
        let mut changes = String::new();
        let mut id = || first_id.take().map_or_else(&mut *allocate, Ok);
        let mut changed = false;
        for (mark, name) in [(true, "rPr"), (false, "pPr")] {
            let current = self.format(xml, mark, attributes)?;
            let before = prior
                .map(|p| p.format(xml, mark, attributes))
                .transpose()?
                .flatten();
            if current == before {
                continue;
            }
            let seq = id()?;
            let saved = before
                .as_deref()
                .unwrap_or(if mark { "<w:rPr/>" } else { "<w:pPr/>" });
            let change =
                format!(r#"<w:{name}Change {attributes} w:id="{seq}">{saved}</w:{name}Change>"#);
            if mark {
                if let Some(range) = &self.mark {
                    append(xml, range, change, None, edits)?;
                } else {
                    let ns = doc.word_namespace();
                    changes = format!(r#"<w:rPr xmlns:w="{ns}">{change}</w:rPr>"#);
                }
            } else {
                changes.push_str(&change);
            }
            changed = true;
        }
        if !changed && first_id.is_some() {
            return Err(refusal(
                "there is no paragraph break to track in an empty document. Supply text or paragraph formatting",
            ));
        }
        if !changes.is_empty() {
            self.add(doc, changes, edits)?;
        }
        Ok(())
    }

    fn format<'a>(
        &self,
        xml: &'a [u8],
        mark: bool,
        attributes: &str,
    ) -> Result<Option<Cow<'a, str>>> {
        let (range, omit, prior) = if mark {
            (&self.mark, &self.inserted, &self.mark_history)
        } else {
            (&self.properties, &self.mark, &self.history)
        };
        let Some(range) = range else { return Ok(None) };
        let original = if let Some(history) = prior {
            // A second insertion by the same author must restore the
            // formatting from before their first insertion.
            let mut reader = Reader::from_reader(&xml[history.clone()]);
            let Event::Start(start) = reader.read_event().map_err(bad_xml)? else {
                return Err(unsupported());
            };
            let author = attributes
                .split_once(" w:date=")
                .map_or(attributes, |s| s.0);
            let head = &xml[history.start..history.start + reader.buffer_position() as usize];
            let name = if mark { "rPrChange" } else { "pPrChange" };
            if !head.starts_with(format!("<w:{name} {author} ").as_bytes()) {
                return Err(refusal(
                    "the preceding paragraph already has a formatting revision. Review it first or insert before that paragraph",
                ));
            }
            let span = reader.read_to_end(start.name()).map_err(bad_xml)?;
            let raw = &xml[history.start + span.start as usize..history.start + span.end as usize];
            Cow::Borrowed(std::str::from_utf8(raw).map_err(|_| unsupported())?)
        } else {
            let text = std::str::from_utf8(&xml[range.clone()]).map_err(|_| unsupported())?;
            if let Some(span) = omit {
                let mut kept = text.to_owned();
                kept.replace_range(span.start - range.start..span.end - range.start, "");
                Cow::Owned(kept)
            } else {
                Cow::Borrowed(text)
            }
        };
        // An empty property set and an omitted one have the same value.
        if !original.contains("</") || original.matches('<').count() <= 2 {
            return Ok(None);
        }
        if xml[self.paragraph.start..self.head]
            .windows(5)
            .any(|s| s == b"xmlns")
        {
            return Err(refusal(
                "the last paragraph has local namespace bindings. Insert before that paragraph to preserve them",
            ));
        }
        Ok(Some(original))
    }
}
