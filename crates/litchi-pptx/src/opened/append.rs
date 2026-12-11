//! Appending a self-contained shape preserves the namespaces, bytes and
//! resource charges of its preceding siblings.

use std::sync::{Arc, Mutex, Weak};

use crate::media_parts::{self, Conformance, XmlUsage};
use crate::shape::{Limits, Scene};
use crate::{Error, Result};
use litchi_drawingml::geom::Preset;

#[derive(Clone, Copy)]
struct Index {
    offset: usize,
    // Strictly above visible IDs and all external shape references.
    next_id: u32,
    conformance: Conformance,
    media: XmlUsage,
    shapes: usize,
    direct_auto_shapes: usize,
    clean: bool,
    text_usage: usize,
}

type Entry = (Weak<Vec<u8>>, Index);

/// Remember the input and output of the last add, without pinning either
/// payload. Both separate edits from one file and chained edits reuse them.
#[derive(Default)]
pub(crate) struct TextBoxCache(Mutex<[Option<Entry>; 2]>);

impl TextBoxCache {
    fn get(&self, key: &Weak<Vec<u8>>) -> Option<Index> {
        let entries = self.0.lock().ok()?;
        entries
            .iter()
            .flatten()
            .find_map(|(bytes, index)| bytes.ptr_eq(key).then_some(*index))
    }

    pub(crate) fn counts(&self, key: &Arc<Vec<u8>>) -> Option<(usize, usize)> {
        let index = self.get(&Arc::downgrade(key))?;
        index
            .clean
            .then_some((index.direct_auto_shapes, index.shapes))
    }

    pub(crate) fn append(
        &self,
        xml: &[u8],
        key: Option<Arc<Vec<u8>>>,
        preset: Option<Preset>,
        text: &str,
        bounds: (i64, i64, i64, i64),
        output_limit: usize,
        limits: Limits,
    ) -> Result<(Arc<Vec<u8>>, u32)> {
        super::text_box_output_bound(xml.len(), text.len(), output_limit)?;
        let key = key.as_ref().map(Arc::downgrade);
        let cached = key.as_ref().and_then(|key| self.get(key));
        let (index, incremental) = match cached {
            Some(index) => (index, true),
            None => {
                let (scene, text_usage) = Scene::read_with_text_usage(xml, limits)?;
                let next_id = super::next_shape_id(&scene, "text box")?;
                let (conformance, media) =
                    media_parts::slide_conformance_usage(xml, media_parts::Limits::DEFAULT)?;
                let (offset, depth) = super::xml::shape_tree_boundary(xml)?;
                // The last indexed root ending at this boundary proves the
                // fragment becomes a direct shape in the same scanner state as
                // a fresh slide's shape tree. More complex owners use readback.
                let incremental = key.is_some()
                    && depth == 3
                    && !litchi_ooxml_common::mce::mentions_namespace(xml)
                    && scene
                        .roots()
                        .last()
                        .and_then(|shape| shape.span().ok())
                        .is_some_and(|span| span.end().map(|end| end as usize) == Some(offset));
                (
                    Index {
                        offset,
                        next_id,
                        conformance,
                        media,
                        shapes: scene.len(),
                        direct_auto_shapes: scene
                            .roots()
                            .filter(|shape| matches!(shape, crate::shape::Shape::Auto(_)))
                            .count(),
                        clean: scene.tolerance_report().is_clean(),
                        text_usage,
                    },
                    incremental,
                )
            },
        };
        let fragment = super::text_shape_fragment(
            preset,
            text,
            bounds,
            index.next_id,
            index.conformance,
            super::Limits::default(),
        )?;
        let output_len = xml
            .len()
            .checked_add(fragment.len())
            .filter(|len| *len <= output_limit)
            .ok_or(Error::Limit {
                kind: super::LimitKind::Codec(super::CodecLimitKind::OutputBytes),
                observed: xml.len().saturating_add(fragment.len()),
                maximum: output_limit,
            })?;
        let after = if incremental {
            index.advance(&fragment, output_len, limits)?
        } else {
            None
        };
        let output = Arc::new(super::xml::append_shape_at(
            xml,
            fragment.as_bytes(),
            index.offset,
        )?);
        if after.is_none() {
            super::transaction::ensure_shape_id(&output, index.next_id, "text box", limits)?;
        }
        if let Some(key) = key
            && incremental
            && let Ok(mut entries) = self.0.lock()
        {
            *entries = [
                Some((key, index)),
                after.map(|after| (Arc::downgrade(&output), after)),
            ];
        }
        Ok((output, index.next_id))
    }
}

impl Index {
    fn advance(self, fragment: &str, output_len: usize, limits: Limits) -> Result<Option<Self>> {
        // Scope-changing MCE input, ID exhaustion and tight limits return to
        // full readback, which retains the established errors and their order.
        if litchi_ooxml_common::mce::mentions_namespace(fragment.as_bytes())
            || output_len
                > limits
                    .input_bytes()
                    .min(limits.output_bytes())
                    .min(media_parts::MAX_XML_BYTES)
            || self.shapes >= limits.shapes()
            || self.next_id == u32::MAX
        {
            return Ok(None);
        }
        let Ok(added) = media_parts::fragment_usage(fragment.as_bytes()) else {
            return Ok(None);
        };
        let nodes = self.media.nodes.saturating_add(added.nodes);
        let strings = self.media.strings.saturating_add(added.strings);
        if nodes
            > limits
                .nodes()
                .min(media_parts::MAX_NODES)
                .min(super::xml::MAX_XML_NODES)
            || strings > media_parts::MAX_STRING_BYTES
        {
            return Ok(None);
        }

        // Each generated fragment declares both namespaces locally. Its
        // shape, text, geometry and depth therefore read identically here.
        let (pml, _, _) = super::transaction::conformance_namespaces(self.conformance);
        let witness = format!(
            r#"<p:sld xmlns:p="{pml}"><p:cSld><p:spTree>{fragment}</p:spTree></p:cSld></p:sld>"#
        );
        let Ok((scene, added_text)) = Scene::read_with_text_usage(witness.as_bytes(), limits)
        else {
            return Ok(None);
        };
        if scene.len() != 1
            || scene.iter().next().and_then(crate::shape::Shape::id) != Some(self.next_id)
        {
            return Ok(None);
        }
        let text_usage = self.text_usage.saturating_add(added_text);
        if text_usage > limits.retained_text_bytes() {
            return Ok(None);
        }
        Ok(Some(Self {
            offset: self.offset + fragment.len(),
            next_id: self.next_id + 1,
            media: XmlUsage { nodes, strings },
            shapes: self.shapes + 1,
            direct_auto_shapes: self.direct_auto_shapes + 1,
            clean: self.clean && scene.tolerance_report().is_clean(),
            text_usage,
            ..self
        }))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn slide() -> Arc<Vec<u8>> {
        Arc::new(format!(r#"<p:sld xmlns:p="{}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="seed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld><p:timing><p:spTgt spid="55"/></p:timing></p:sld>"#, media_parts::PML).into_bytes())
    }

    #[test]
    fn indexed_and_full_appends_agree_across_revisions_and_shape_limits() {
        let cache = TextBoxCache::default();
        let mut source = slide();
        let limits = Limits::new(1 << 20, 1 << 20, 24, 1000, 4, 4096).unwrap();
        for (i, text) in ["A & B", "<new>", "末", "exceeds shape count"]
            .iter()
            .enumerate()
        {
            let append =
                |key| cache.append(&source, key, None, text, (0, 0, 9, 8), 1 << 20, limits);
            let full = append(None);
            let indexed = append(Some(Arc::clone(&source)));
            if i == 3 {
                assert_eq!(
                    format!("{:?}", indexed.unwrap_err()),
                    format!("{:?}", full.unwrap_err())
                );
            } else {
                let (after, id) = indexed.unwrap();
                assert_eq!(full.unwrap(), (Arc::clone(&after), id));
                assert_eq!(id, 56 + i as u32);
                assert_eq!(cache.counts(&after), Some((i + 2, i + 2)));
                source = after;
            }
        }
    }
}
