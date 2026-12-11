//! Reuse an audited single DrawingML text slot on its exact source allocation.

use super::*;
use std::sync::{Arc, Mutex, Weak};

#[derive(Clone)]
pub(in crate::opened) struct Slot {
    position: usize,
    range: Range<usize>,
    text_usage: usize,
}

type Entry = (Weak<Vec<u8>>, Slot);

#[derive(Default)]
pub(crate) struct SingleTextCache(Mutex<[Option<Entry>; 2]>);

impl SingleTextCache {
    pub(crate) fn admitted_xml(&self, key: &Arc<Vec<u8>>) -> bool {
        let key = Arc::downgrade(key);
        self.0
            .lock()
            .is_ok_and(|entries| entries.iter().flatten().any(|(bytes, _)| key.ptr_eq(bytes)))
    }

    pub(crate) fn replace(
        &self,
        xml: &Arc<Vec<u8>>,
        replacement: crate::opened::ShapeTextReplacement<'_>,
        max_text: usize,
        max_output: usize,
        limits: crate::shape::Limits,
    ) -> Result<(Option<Arc<Vec<u8>>>, usize)> {
        let key = Arc::downgrade(xml);
        let text = replacement.text();
        let cached = self.0.lock().ok().and_then(|entries| {
            entries.iter().flatten().find_map(|(bytes, slot)| {
                (key.ptr_eq(bytes) && matches!(replacement.selector(), crate::shape::Key::Index(index) if index == slot.position))
                    .then(|| slot.clone())
            })
        });
        if let Some(slot) = cached
            && plain(text)
            && text.len() <= max_text
            && let Some(after) = slot.updated(text.len(), limits)
            && let Some(total) = (xml.len() - slot.range.len()).checked_add(text.len())
            && total
                <= max_output
                    .min(limits.input_bytes())
                    .min(limits.output_bytes())
        {
            if xml.get(slot.range.clone()) == Some(text.as_bytes()) {
                return Ok((None, 0));
            }
            let mut out = paragraphs::Output::new(max_output);
            out.append(text_span_bytes(xml, 0..slot.range.start)?)?;
            out.append(text.as_bytes())?;
            out.append(text_span_bytes(xml, slot.range.end..xml.len())?)?;
            let output = Arc::new(out.into_inner());
            self.remember(key, slot, &output, after);
            return Ok((Some(output), 1));
        }

        let mut slot = None;
        let (candidate, changed) = stage_shape_texts_admitted_with_limits(
            xml,
            &[replacement],
            max_text,
            max_output,
            1,
            max_text,
            limits,
            Some(&mut slot),
        )?;
        let candidate = candidate.map(Arc::new);
        if let (Some(output), Some(slot)) = (&candidate, slot)
            && let Some(after) = slot.updated(text.len(), limits)
        {
            self.remember(key, slot, output, after);
        }
        Ok((candidate, changed))
    }

    fn remember(&self, key: Weak<Vec<u8>>, slot: Slot, output: &Arc<Vec<u8>>, after: Slot) {
        if let Ok(mut entries) = self.0.lock() {
            *entries = [Some((key, slot)), Some((Arc::downgrade(output), after))];
        }
    }
}

impl Slot {
    fn updated(&self, len: usize, limits: crate::shape::Limits) -> Option<Self> {
        let text_usage = self
            .text_usage
            .checked_sub(self.range.len())?
            .checked_add(len)?;
        (text_usage <= limits.retained_text_bytes()).then(|| Self {
            position: self.position,
            range: self.range.start..self.range.start + len,
            text_usage,
        })
    }

    pub(super) fn audited(
        index: usize,
        range: Range<usize>,
        scene: &crate::shape::Scene<'_>,
        text_usage: usize,
        text: &str,
    ) -> Option<Self> {
        if scene.is_rewritten()
            || !plain(text)
            || litchi_ooxml_common::mce::mentions_namespace(scene.xml())
        {
            return None;
        }
        let crate::shape::Shape::Auto(shape) = scene.at(index).ok()? else {
            return None;
        };
        let old = shape.common().text()?;
        // Both the semantic reader and lexical writer selected exactly this
        // one nonempty character-data event. Replacing its plain bytes changes
        // both text counters by the same delta and preserves every XML token.
        if !plain(old) || scene.xml().get(range.clone())? != old.as_bytes() {
            return None;
        }
        Some(Self {
            position: index,
            range,
            text_usage,
        })
    }
}

fn plain(text: &str) -> bool {
    !text.is_empty()
        && text.bytes().all(|byte| {
            matches!(byte, b' '..=b'~') && !matches!(byte, b'&' | b'<' | b'>' | b'"' | b'\'')
        })
        && !litchi_ooxml_common::mce::mentions_namespace(text.as_bytes())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::opened::ShapeTextReplacement;
    use crate::shape::Limits;

    #[test]
    fn simple_slot_edits_match_full_readback_and_keep_source_bytes() {
        let p = crate::media_parts::PML;
        let a = crate::media_parts::DML;
        let source = Arc::new(format!(r#"<p:sld xmlns:p="{p}" xmlns:a="{a}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>initial</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#).into_bytes());
        let original = source.as_slice().to_vec();
        let mut current = Arc::clone(&source);
        let cache = SingleTextCache::default();
        let limits = Limits::new(4096, 4096, 32, 100, 8, 64).unwrap();
        for text in [
            "smaller",
            "an ordinary longer run",
            "an ordinary longer run",
            "changed",
            "&\nnew",
            "last",
            "this replacement deliberately exceeds the allowed retained text budget on the slide",
        ] {
            let replacement = ShapeTextReplacement::at(0, text);
            let full = stage_shape_texts_with_limits(&current, &[replacement], 4096, 4096, limits);
            let cached = cache.replace(&current, replacement, 4096, 4096, limits);
            match (full, cached) {
                (Ok((expected, n)), Ok((actual, m))) => {
                    assert_eq!(expected.as_ref(), actual.as_deref());
                    assert_eq!(n, m);
                    if let Some(actual) = actual {
                        current = actual;
                    }
                },
                (Err(left), Err(right)) => assert_eq!(format!("{left:?}"), format!("{right:?}")),
                other => panic!("single-slot and full edits differ: {other:?}"),
            }
        }
        assert_eq!(source.as_slice(), original);
    }
}
