//! Preserve the original final mark. Word can leave an rPrChange on this
//! mark pending even after repeated rejection. Only the paragraph's
//! formatting changes when a break is inserted immediately before it.

use super::{Edits, Properties, Result, Snapshot, bad_xml, refusal, unsupported};
use litchi_ooxml_common::mce::InScopeNamespaces;
use quick_xml::{Reader, events::Event};
use std::borrow::Cow;

impl Properties {
    pub(super) fn save(
        &self,
        doc: &Snapshot,
        prior: Option<&Properties>,
        attributes: &str,
        first_id: Option<i64>,
        allocate: &mut dyn FnMut() -> Result<i64>,
        edits: &mut Edits,
    ) -> Result<()> {
        if let Some(cause) = prior.and_then(|p| p.blocked) {
            return Err(refusal(cause));
        }
        let xml = doc.xml_bytes();
        let mut changes = String::new();
        let old_mark = prior.map(|p| p.format(xml, true)).transpose()?.flatten();
        if let Some(mark) = self.format(xml, true)? {
            if Some(mark) != old_mark {
                return Err(refusal(
                    "Word cannot reject a formatting change on the final mark. Insert before the last paragraph or omit markRPr properties",
                ));
            }
        } else if let Some(mark) = old_mark {
            changes.push_str(&mark);
        }
        let before = prior.map(|p| p.format(xml, false)).transpose()?.flatten();
        if self.format(xml, false)? != before {
            let seq = first_id.map_or_else(allocate, Ok)?;
            let saved = before.as_deref().unwrap_or("<w:pPr/>");
            changes.push_str(&format!(
                r#"<w:pPrChange {attributes} w:id="{seq}">{saved}</w:pPrChange>"#
            ));
        } else if first_id.is_some() {
            return Err(refusal(
                "there is no paragraph break to track in an empty document. Supply text or paragraph formatting",
            ));
        }
        if !changes.is_empty() {
            self.add(doc, changes, edits)?;
        }
        Ok(())
    }

    fn format<'a>(&self, xml: &'a [u8], mark: bool) -> Result<Option<Cow<'a, str>>> {
        let (range, omit, prior) = if mark {
            (&self.mark, &self.inserted, &self.mark_history)
        } else {
            (&self.properties, &self.mark, &self.history)
        };
        let Some(range) = range else { return Ok(None) };
        let mut offset = range.start;
        let original = if let Some(history) = prior {
            // A second insertion by the same author must restore the
            // formatting from before their first insertion.
            let mut reader = Reader::from_reader(&xml[history.clone()]);
            let Event::Start(start) = reader.read_event().map_err(bad_xml)? else {
                return Err(unsupported());
            };
            let span = reader.read_to_end(start.name()).map_err(bad_xml)?;
            offset = history.start + span.start as usize;
            let raw = &xml[offset..history.start + span.end as usize];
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
        // A prefix needed by the surviving mark can be local to the
        // preceding paragraph, its pPr or its revision wrapper.
        if memchr::memmem::find(&xml[self.paragraph.start..offset], b"xmlns").is_some() {
            let limits = Default::default();
            let scope = |at| {
                InScopeNamespaces::at_offset(xml, at, &limits).map_err(litchi_docx::Error::from)
            };
            let outer = scope(self.paragraph.start)?;
            let inner = scope(offset)?;
            let extra = InScopeNamespaces::from_declarations(
                inner
                    .iter()
                    .filter(|(prefix, ns)| outer.namespace(prefix) != Some(*ns))
                    .map(|(prefix, ns)| (prefix.into(), ns.into()))
                    .collect(),
            );
            if let Cow::Owned(bytes) = extra
                .make_self_contained(original.as_bytes(), &limits)
                .map_err(litchi_docx::Error::from)?
            {
                return Ok(Some(Cow::Owned(
                    String::from_utf8(bytes).map_err(|_| unsupported())?,
                )));
            }
        }
        Ok(Some(original))
    }
}
