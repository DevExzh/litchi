//! Preserve the original final mark. Word can leave an rPrChange on this
//! mark pending even after repeated rejection. Only the paragraph's
//! formatting changes when a break is inserted immediately before it.

use super::{Properties, Result, bad_xml, refusal, unsupported};
use litchi_ooxml_common::mce::InScopeNamespaces;
use quick_xml::{Reader, events::Event};
use std::borrow::Cow;

#[derive(Default)]
pub(super) struct Original<'a> {
    mark: Option<Cow<'a, str>>,
    paragraph: Option<Cow<'a, str>>,
}

impl<'a> Original<'a> {
    pub(super) fn read(xml: &'a [u8], prior: &Properties) -> Result<Self> {
        if let Some(cause) = prior.blocked {
            return Err(refusal(cause));
        }
        Ok(Self {
            mark: prior.format(xml, true)?,
            paragraph: prior.format(xml, false)?,
        })
    }

    pub(super) fn changes(
        &self,
        xml: &[u8],
        added: &Properties,
        attributes: &str,
        first_id: Option<i64>,
        allocate: &mut dyn FnMut() -> Result<i64>,
    ) -> Result<String> {
        let mut changes = String::new();
        if let Some(mark) = added.format(xml, true)? {
            if Some(mark) != self.mark {
                return Err(refusal(
                    "Word cannot reject a formatting change on the final mark. Insert before the last paragraph or omit markRPr properties",
                ));
            }
        } else if let Some(mark) = &self.mark {
            changes.push_str(mark);
        }
        if added.format(xml, false)? != self.paragraph {
            let seq = first_id.map_or_else(allocate, Ok)?;
            let saved = self.paragraph.as_deref().unwrap_or("<w:pPr/>");
            changes.push_str(&format!(
                r#"<w:pPrChange {attributes} w:id="{seq}">{saved}</w:pPrChange>"#
            ));
        } else if first_id.is_some() {
            return Err(refusal(
                "there is no paragraph break to track in an empty document. Supply text or paragraph formatting",
            ));
        }
        Ok(changes)
    }
}

impl Properties {
    pub(super) fn current_format<'a>(&self, xml: &'a [u8]) -> Result<Option<Cow<'a, str>>> {
        self.properties_xml(xml, false, true)
    }

    pub(super) fn format<'a>(&self, xml: &'a [u8], mark: bool) -> Result<Option<Cow<'a, str>>> {
        self.properties_xml(xml, mark, false)
    }

    fn properties_xml<'a>(
        &self,
        xml: &'a [u8],
        mark: bool,
        current: bool,
    ) -> Result<Option<Cow<'a, str>>> {
        let (range, omit, prior) = if mark {
            (&self.mark, &self.inserted, &self.mark_history)
        } else {
            (&self.properties, &self.mark, &self.history)
        };
        let Some(range) = range else { return Ok(None) };
        let mut offset = range.start;
        let original = if let Some(history) = prior
            && !current
        {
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
            let mut kept = Cow::Borrowed(text);
            if matches!((prior, omit), (Some(a), Some(b)) if a.start < b.end) {
                return Err(unsupported());
            }
            for span in [prior, omit].into_iter().flatten() {
                kept.to_mut()
                    .replace_range(span.start - range.start..span.end - range.start, "");
            }
            kept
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
