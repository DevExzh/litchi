//! A paragraph deletion removes its following break, except at story end.
//! There the previous break goes and the final mark inherits the surviving
//! paragraph's formatting. Rejecting restores the old final formatting.

use super::{
    Edits, Position, Properties, Result, Snapshot, anchors, append, paragraph_at, refusal,
    unsupported,
};
use quick_xml::reader::NsReader;
use std::collections::HashSet;

pub(in super::super) fn delete(
    doc: &Snapshot,
    paragraphs: &[(Position, bool)],
    own: &HashSet<usize>,
    attributes: &str,
    allocate: &mut dyn FnMut() -> Result<i64>,
    edits: &mut Edits,
    inline: &mut Edits,
) -> Result<()> {
    let xml = doc.xml_bytes();
    let mut reader = NsReader::from_reader(xml);
    let mut cancelled = Vec::new();
    // For a selected suffix, move every deletion one break to the left.
    // The final paragraph then takes the formatting of the surviving prefix.
    let count = doc.paragraph_count();
    let mut tail = count;
    for &(p, _) in paragraphs.iter().rev() {
        if p.get() + 1 != tail {
            break;
        }
        if tail == count {
            let last = doc.element_range(&paragraph_at(p))?;
            if !anchors(&xml[last.end..doc.body_content_end()])? {
                break;
            }
        }
        tail -= 1;
    }
    let mut survivor = None;
    let mut previous: Option<Properties> = None;
    for &(p, only_own) in paragraphs {
        let range = doc.element_range(&paragraph_at(p))?;
        let suffix = p.get() >= tail;
        if p.get() == tail && tail > 0 {
            let prior = doc.element_range(&paragraph_at(Position::new(tail - 1)))?;
            previous = Some(Properties::read(doc, &mut reader, prior)?);
        }
        let current = Properties::read(doc, &mut reader, range)?;
        if current.blocked.is_some() {
            return Err(refusal(
                "the paragraph has a section break or a pending revision on its mark",
            ));
        }
        if suffix && p.get() == 0 {
            // With no preceding break, Word keeps the final mark and
            // its formatting. Only the text is deleted.
            previous = Some(current);
            continue;
        }
        let owner = previous.as_ref().unwrap_or(&current);
        if suffix
            && !xml[owner.paragraph.end..current.paragraph.start]
                .iter()
                .all(u8::is_ascii_whitespace)
        {
            if paragraphs.len() == 1 {
                // The table or range boundary must stay between the blocks.
                continue;
            }
            return Err(refusal(
                "another block or range boundary separates the paragraphs at the end of the document",
            ));
        }
        if owner.blocked.is_some() {
            return Err(refusal(
                "the preceding break has a section or pending revision",
            ));
        }
        if let Some(inserted) = &owner.inserted {
            if paragraphs.len() == 1 && !own.contains(&inserted.start) {
                // Another author's inserted break stays independently reviewable.
                continue;
            }
            if suffix && count - tail > 1
                || !only_own
                || !own.contains(&inserted.start)
                || current
                    .history
                    .as_ref()
                    .is_some_and(|r| !own.contains(&r.start))
            {
                return Err(refusal(
                    "review the pending paragraph insertion before deleting its break",
                ));
            }
            if suffix {
                edits.push((inserted.clone(), Vec::new()));
            }
            edits.push((current.paragraph.clone(), Vec::new()));
            cancelled.push(current.paragraph);
            continue;
        }
        let marker = format!(r#"<w:del {attributes} w:id="{}"/>"#, allocate()?);
        owner.change_mark(doc, marker, edits)?;
        if suffix {
            if p.get() == tail {
                survivor = previous.take();
            }
            if p.get() + 1 == count {
                current.survive(doc, survivor.as_ref(), attributes, allocate, edits)?;
            }
            previous = Some(current);
        }
    }
    if !cancelled.is_empty() {
        let mut ranges = cancelled.iter().peekable();
        inline.retain(|(r, _)| {
            while ranges.next_if(|p| p.end <= r.start).is_some() {}
            !ranges.peek().is_some_and(|p| p.contains(&r.start))
        });
    }
    Ok(())
}

impl Properties {
    fn survive(
        &self,
        doc: &Snapshot,
        source: Option<&Self>,
        attributes: &str,
        allocate: &mut dyn FnMut() -> Result<i64>,
        edits: &mut Edits,
    ) -> Result<()> {
        let xml = doc.xml_bytes();
        if self.history.is_some() || self.inserted.is_some() {
            return Err(refusal(
                "review the final paragraph's pending changes first",
            ));
        }
        let before = self.format(xml, false)?;
        let after = source.map(|p| p.current_format(xml)).transpose()?.flatten();
        if before == after {
            return Ok(());
        }
        let mut new = after.map_or_else(
            || format!(r#"<w:pPr xmlns:w="{}"></w:pPr>"#, doc.word_namespace()),
            |p| p.into_owned(),
        );
        let end = new.rfind("</").ok_or_else(unsupported)?;
        if self.mark_history.is_some() {
            return Err(refusal(
                "review the pending formatting on the final mark first",
            ));
        }
        let mark = self.format(xml, true)?.unwrap_or_default();
        let saved = before.as_deref().unwrap_or("<w:pPr/>");
        new.insert_str(
            end,
            &format!(
                r#"{mark}<w:pPrChange {attributes} w:id="{}">{saved}</w:pPrChange>"#,
                allocate()?
            ),
        );
        let range = self.properties.clone().unwrap_or(self.head..self.head);
        if xml[self.paragraph.clone()].ends_with(b"/>") {
            append(xml, &self.paragraph, new, None, edits)
        } else {
            edits.push((range, new.into_bytes()));
            Ok(())
        }
    }
}
