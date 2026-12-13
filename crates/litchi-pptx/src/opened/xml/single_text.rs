//! Reuse an audited single DrawingML text slot on its exact source allocation.

use super::*;
use std::sync::{Arc, Mutex, Weak};

#[derive(Clone)]
pub(super) struct Slot {
    position: usize,
    range: Range<usize>,
    text_usage: usize,
    roots: Option<Roots>,
}

/// Preserve the original namespace context by retaining the XML around the
/// root shapes. A single-shape projection can then use the ordinary text
/// writer and semantic readback on a different selected sibling.
#[derive(Clone)]
struct Roots {
    spans: Arc<[(usize, crate::shape::Span)]>,
    prefix: usize,
    suffix: usize,
    // Byte displacements of edited slots, in shape pre-order.
    shifts: Arc<[(usize, isize)]>,
}

impl Roots {
    fn from_scene(scene: &crate::shape::Scene<'_>) -> Option<Self> {
        const INDEX_BYTES: usize = 1024 * 1024;
        if scene.len() < 2 || scene.len() > INDEX_BYTES / size_of::<(usize, crate::shape::Span)>() {
            return None;
        }
        let first = scene.roots().next()?.span().ok()?;
        let last = scene.roots().last()?.span().ok()?;
        let prefix = first.start() as usize;
        let end = last.end()? as usize;
        let suffix = scene.xml().len().checked_sub(end)?;
        // A declaration among sibling elements could affect the decoder of
        // the following shape. Keep such source bytes together.
        if memchr::memmem::find(scene.xml().get(prefix..end)?, b"<?xml").is_some() {
            return None;
        }
        let mut spans = Vec::new();
        spans.try_reserve_exact(scene.len()).ok()?;
        for shape in scene
            .roots()
            .filter(|shape| matches!(shape, crate::shape::Shape::Auto(_)))
        {
            spans.push((shape.common().index(), shape.span().ok()?));
        }
        Some(Self {
            spans: spans.into(),
            prefix,
            suffix,
            shifts: Arc::from([]),
        })
    }

    fn shifted(&self, position: usize, before: usize, after: usize) -> Option<Self> {
        if before == after {
            return Some(self.clone());
        }
        // Bound retained displacement metadata as well as lookup work. A
        // later full edit can index the current positions afresh.
        if self.shifts.len() >= 128 {
            return None;
        }
        let mut shifts = Vec::new();
        shifts.try_reserve_exact(self.shifts.len() + 1).ok()?;
        shifts.extend_from_slice(&self.shifts);
        shifts.push((
            position,
            isize::try_from(after).ok()? - isize::try_from(before).ok()?,
        ));
        Some(Self {
            shifts: shifts.into(),
            ..self.clone()
        })
    }

    fn range(&self, position: usize) -> Option<Range<usize>> {
        let index = self
            .spans
            .binary_search_by_key(&position, |(i, _)| *i)
            .ok()?;
        let span = self.spans[index].1;
        let mut from = span.start() as usize;
        let mut to = span.end()? as usize;
        for &(i, shift) in self.shifts.iter() {
            if i < position {
                from = from.checked_add_signed(shift)?;
            }
            if i <= position {
                to = to.checked_add_signed(shift)?;
            }
        }
        Some(from..to)
    }

    fn locate(
        &self,
        xml: &[u8],
        position: usize,
        text: &str,
        max_text: usize,
        max_output: usize,
        limits: crate::shape::Limits,
    ) -> Option<Range<usize>> {
        let shape = self.range(position)?;
        let size = self
            .prefix
            .checked_add(self.suffix)?
            .checked_add(shape.len())?;
        if size > 64 * 1024 || size >= xml.len() {
            return None;
        }
        let mut slide = Vec::new();
        slide.try_reserve_exact(size).ok()?;
        slide.extend_from_slice(xml.get(..self.prefix)?);
        slide.extend_from_slice(xml.get(shape.clone())?);
        slide.extend_from_slice(xml.get(xml.len().checked_sub(self.suffix)?..)?);
        let mut slot = None;
        let _ = stage_text_and_slot(
            &slide,
            &[crate::opened::ShapeTextReplacement::at(0, text)],
            max_text,
            max_output,
            1,
            max_text,
            limits,
            Some(&mut slot),
        )
        .ok()?;
        let range = slot?.range;
        let from = shape
            .start
            .checked_add(range.start.checked_sub(self.prefix)?)?;
        let to = from.checked_add(range.len())?;
        (to <= shape.end).then_some(from..to)
    }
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
            entries
                .iter()
                .flatten()
                .find_map(|(bytes, slot)| key.ptr_eq(bytes).then(|| slot.clone()))
        });
        let cached = cached.and_then(|mut slot| {
            let crate::shape::Key::Index(position) = replacement.selector() else {
                return None;
            };
            if slot.position != position {
                if !plain(text) {
                    return None;
                }
                slot.range = slot
                    .roots
                    .as_ref()?
                    .locate(xml, position, text, max_text, max_output, limits)?;
                slot.position = position;
            }
            Some(slot)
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
        let (candidate, changed) = stage_text_and_slot(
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
            // A plain text splice preserves every declaration. Check the
            // original bindings once before admitting both immutable owners.
            crate::namespace::reader::referenced_declarations(xml)?;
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
            roots: self
                .roots
                .as_ref()
                .and_then(|roots| roots.shifted(self.position, self.range.len(), len)),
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
            roots: Roots::from_scene(scene),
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
    fn edits_to_different_siblings_follow_changed_lengths_and_namespace_scopes() {
        let p = crate::media_parts::PML;
        let a = crate::media_parts::DML;
        let mut xml = format!(r#"<s:sld xmlns:s="{p}" xmlns:d="{a}"><s:cSld><s:spTree>"#);
        for id in 1..=9 {
            xml.push_str(&format!(r#"<s:sp><s:nvSpPr><s:cNvPr id="{id}" name="Box {id}"/></s:nvSpPr><s:spPr/><s:txBody><d:bodyPr/><d:p><d:r><d:t>initial {id}</d:t></d:r></d:p></s:txBody></s:sp>"#));
        }
        xml.push_str("</s:spTree></s:cSld></s:sld>");
        let mut current = Arc::new(xml.into_bytes());
        let cache = SingleTextCache::default();
        let limits = Limits::DEFAULT;
        let mut original_spans = None;
        for (i, index) in [5, 8, 2, 0, 5, 7, 4, 6].into_iter().enumerate() {
            let text = format!("edited {i} {}", "X".repeat(i * 11));
            let replacement = ShapeTextReplacement::at(index, &text);
            let expected =
                stage_shape_texts_with_limits(&current, &[replacement], 4096, 32768, limits)
                    .unwrap();
            let (actual, changed) = cache
                .replace(&current, replacement, 4096, 32768, limits)
                .unwrap();
            assert_eq!(actual.as_deref(), expected.0.as_ref());
            assert_eq!(changed, expected.1);
            current = actual.unwrap();
            let entries = cache.0.lock().unwrap();
            let (_, slot) = entries[1].as_ref().unwrap();
            let spans = &slot.roots.as_ref().unwrap().spans;
            if let Some(previous) = &original_spans {
                assert!(Arc::ptr_eq(previous, spans));
            } else {
                original_spans = Some(Arc::clone(spans));
            }
        }
    }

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
