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
    // Strictly above all declared and referenced shape IDs.
    next_id: u32,
    conformance: Conformance,
    media: XmlUsage,
    shapes: usize,
    direct_auto_shapes: usize,
    clean: bool,
    physical_ok: bool,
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

    pub(crate) fn admitted_xml(&self, key: &Arc<Vec<u8>>) -> bool {
        self.get(&Arc::downgrade(key))
            .is_some_and(|index| index.physical_ok)
    }

    /// The cache entry for the emitted XML proves a single direct auto
    /// shape was appended with this ID. A cache miss requires a scene read.
    pub(crate) fn inserted_location(
        &self,
        xml: &Arc<Vec<u8>>,
        id: u32,
    ) -> Option<(litchi_core::Position, litchi_core::Position)> {
        let entry = self.get(&Arc::downgrade(xml))?;
        if !entry.clean || id.checked_add(1)? != entry.next_id {
            return None;
        }
        Some((
            litchi_core::Position::new(entry.shapes.checked_sub(1)?),
            litchi_core::Position::new(entry.direct_auto_shapes.checked_sub(1)?),
        ))
    }

    pub(crate) fn counts(&self, key: &Arc<Vec<u8>>) -> Option<(usize, usize)> {
        let index = self.get(&Arc::downgrade(key))?;
        index
            .clean
            .then_some((index.direct_auto_shapes, index.shapes))
    }

    // Reuse the singular writer's proof for consecutive, self-contained
    // shapes. Keep the slide prefix in place while validating each new
    // fragment. A cache miss or a tight limit needs the full splice proof.
    pub(crate) fn append_batch(
        &self,
        xml: Arc<Vec<u8>>,
        items: &[super::ShapeAddition<'_>],
        output_limit: usize,
        limits: Limits,
        physical: litchi_opc::SourceLimits,
    ) -> Option<(Arc<Vec<u8>>, usize, usize)> {
        let (first, rest) = items.split_first()?;
        if items.iter().any(|item| item.name.is_some()) {
            return None;
        }
        let (start, _) = self
            .append(
                &xml,
                Some(Arc::clone(&xml)),
                first.preset,
                first.text,
                first.bounds,
                output_limit,
                limits,
                physical,
            )
            .ok()?;
        let mut index = self.get(&Arc::downgrade(&start))?;
        if !index.clean || !index.physical_ok {
            return None;
        }
        let scene = index.shapes - 1;
        let shapes = index.direct_auto_shapes - 1;
        let mut bytes = Arc::try_unwrap(start).ok()?;
        let tail = bytes.split_off(index.offset);
        for item in rest {
            let len = bytes.len().checked_add(tail.len())?;
            super::text_box_output_bound(len, item.text.len(), output_limit).ok()?;
            let fragment = super::text_shape_fragment(
                item.preset,
                item.text,
                item.bounds,
                index.next_id,
                index.conformance,
                super::Limits::default(),
            )
            .ok()?;
            let output_len = len.checked_add(fragment.len())?;
            if output_len > output_limit {
                return None;
            }
            index = index.advance(&fragment, output_len, limits, physical)?;
            if !index.clean || !index.physical_ok {
                return None;
            }
            bytes.try_reserve(fragment.len()).ok()?;
            bytes.extend_from_slice(fragment.as_bytes());
        }
        bytes.try_reserve(tail.len()).ok()?;
        bytes.extend_from_slice(&tail);
        let output = Arc::new(bytes);
        let mut entries = self.0.lock().ok()?;
        entries[1] = Some((Arc::downgrade(&output), index));
        Some((output, scene, shapes))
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
        physical: litchi_opc::SourceLimits,
    ) -> Result<(Arc<Vec<u8>>, u32)> {
        super::text_box_output_bound(xml.len(), text.len(), output_limit)?;
        let key = key.as_ref().map(Arc::downgrade);
        let cached = key.as_ref().and_then(|key| self.get(key));
        let (index, incremental) = match cached {
            Some(index) => (index, true),
            None => {
                let (scene, text_usage) = Scene::read_with_text_usage(xml, limits)?;
                let next_id = super::next_shape_id(&scene, xml, "text box")?;
                let (conformance, media) =
                    media_parts::slide_conformance_usage(xml, media_parts::Limits::DEFAULT)?;
                let last = scene
                    .roots()
                    .last()
                    .filter(|_| !scene.is_rewritten())
                    .map(|shape| shape.span()?.range(xml.len()).map(|range| range.end))
                    .transpose()?;
                let (offset, depth, decoder) =
                    super::removal_proof::check_tree_order(xml, last.unwrap_or(0))?;
                // The last indexed root ending at this boundary proves the
                // fragment becomes a direct shape in the same scanner state as
                // a fresh slide's shape tree. More complex owners use readback.
                let incremental = key.is_some()
                    && depth == 3
                    && decoder == quick_xml::Reader::from_reader(b"".as_slice()).decoder()
                    && !litchi_ooxml_common::mce::mentions_namespace(xml)
                    && last == Some(offset);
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
                        physical_ok: true,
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
            index.advance(&fragment, output_len, limits, physical)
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
    fn advance(
        self,
        fragment: &str,
        output_len: usize,
        limits: Limits,
        physical: litchi_opc::SourceLimits,
    ) -> Option<Self> {
        // Scope-changing MCE input, ID exhaustion and tight limits return to
        // full readback, which retains the established errors and their order.
        if litchi_ooxml_common::mce::mentions_namespace(fragment.as_bytes())
            || output_len
                > limits
                    .input_bytes()
                    .min(limits.output_bytes())
                    .min(media_parts::MAX_XML_BYTES)
            || self.shapes >= limits.shapes()
        {
            return None;
        }
        let next_id = self.next_id.checked_add(1)?;
        let added = media_parts::fragment_usage(fragment.as_bytes()).ok()?;
        let nodes = self.media.nodes.saturating_add(added.nodes);
        let strings = self.media.strings.saturating_add(added.strings);
        if nodes
            > limits
                .nodes()
                .min(media_parts::MAX_NODES)
                .min(super::xml::MAX_XML_NODES)
            || strings > media_parts::MAX_STRING_BYTES
        {
            return None;
        }

        // Each generated fragment declares both namespaces locally. Its
        // shape, text, geometry and depth therefore read identically here.
        let (pml, _, _) = super::transaction::conformance_namespaces(self.conformance);
        let witness = format!(
            r#"<p:sld xmlns:p="{pml}"><p:cSld><p:spTree>{fragment}</p:spTree></p:cSld></p:sld>"#
        );
        let (scene, added_text) = Scene::read_with_text_usage(witness.as_bytes(), limits).ok()?;
        if scene.len() != 1
            || scene.iter().next().and_then(crate::shape::Shape::id) != Some(self.next_id)
        {
            return None;
        }
        let text_usage = self.text_usage.saturating_add(added_text);
        if text_usage > limits.retained_text_bytes() {
            return None;
        }
        let events = self.media.events.saturating_add(added.events);
        // Without MCE the media reader counted the raw XML events. The only
        // new subtree starts at depth four. Each of its attribute values fits
        // in the fragment. Fall back to the full physical scan on tight bounds.
        let physical_ok = events <= physical.max_events()
            && added.nodes.saturating_add(3) <= physical.max_depth()
            && fragment.len() <= physical.max_xml_attribute_bytes();
        Some(Self {
            offset: self.offset + fragment.len(),
            next_id,
            media: XmlUsage {
                events,
                nodes,
                strings,
            },
            physical_ok,
            shapes: self.shapes + 1,
            direct_auto_shapes: self.direct_auto_shapes + 1,
            clean: self.clean && scene.tolerance_report().is_clean(),
            text_usage,
            ..self
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn slide() -> Arc<Vec<u8>> {
        Arc::new(format!(r#"<p:sld xmlns:p="{}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="seed"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree></p:cSld><p:timing><p:spTgt spid="55"/></p:timing></p:sld>"#, media_parts::PML).into_bytes())
    }

    #[test]
    fn shape_tree_identity_sets_the_floor_for_cached_and_uncached_additions() {
        for pml in [media_parts::PML, media_parts::STRICT_PML] {
            let cache = TextBoxCache::default();
            let source = |id: u32| {
                Arc::new(format!(
                    r#"<s:sld xmlns:s="{pml}"><s:cSld><s:spTree><s:nvGrpSpPr><s:cNvPr id="{id}" name="root"/><s:cNvGrpSpPr/><s:nvPr/></s:nvGrpSpPr><s:grpSpPr/><s:sp><s:nvSpPr><s:cNvPr id="2" name="seed"/><s:cNvSpPr/><s:nvPr/></s:nvSpPr><s:spPr/></s:sp></s:spTree></s:cSld></s:sld>"#
                ).into_bytes())
            };
            let append = |xml: &Arc<Vec<u8>>, indexed: bool| {
                cache.append(
                    xml,
                    indexed.then(|| Arc::clone(xml)),
                    None,
                    "new",
                    (0, 0, 3, 4),
                    1 << 20,
                    Limits::DEFAULT,
                    litchi_opc::SourceLimits::default(),
                )
            };
            let mut current = source(4);
            for expected in [5, 6] {
                let ordinary = append(&current, false).unwrap();
                let (next, id) = append(&current, true).unwrap();
                assert_eq!(id, expected);
                assert_eq!(ordinary, (Arc::clone(&next), id));
                assert!(cache.counts(&next).is_some());
                current = next;
            }
            assert!(append(&source(u32::MAX), true).is_err());
        }
    }

    #[test]
    fn escaped_tree_boundaries_and_references_match_on_indexed_and_ordinary_appends() {
        for (pml, dml) in [
            (
                media_parts::PML,
                "http://schemas.openxmlformats.org/drawingml/2006/main",
            ),
            (
                media_parts::STRICT_PML,
                "http://purl.oclc.org/ooxml/drawingml/main",
            ),
        ] {
            let p = pml.replace("/main", "/ma&#105;n");
            let a = dml.replace("/main", "/ma&#x69;n");
            let mut xml = Arc::new(format!(
                r#"<p:sld xmlns:p="{pml}" xmlns:z="{p}" xmlns:d="{a}"><p:cSld><p:spTree><p:nvGrpSpPr><z:cNvPr id="4" name="root"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name="link"/><p:cNvCxnSpPr><d:stCxn id="85" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp><z:extLst/></p:spTree></p:cSld></p:sld>"#
            ).into_bytes());
            let cache = TextBoxCache::default();
            for expected in [86, 87] {
                let append = |key| {
                    cache
                        .append(
                            &xml,
                            key,
                            None,
                            "new",
                            (0, 0, 3, 4),
                            1 << 20,
                            Limits::DEFAULT,
                            litchi_opc::SourceLimits::default(),
                        )
                        .unwrap()
                };
                let ordinary = append(None);
                let (after, id) = append(Some(Arc::clone(&xml)));
                assert_eq!(id, expected);
                assert_eq!(ordinary, (Arc::clone(&after), id));
                assert!(after.ends_with(b"</p:sp><z:extLst/></p:spTree></p:cSld></p:sld>"));
                xml = after;
            }
        }
    }

    #[test]
    fn appended_events_do_not_reuse_the_original_physical_admission() {
        let source = slide();
        let usage = media_parts::fragment_usage(&source).unwrap();
        let physical = litchi_opc::SourceLimits::builder()
            .max_events(usage.events)
            .unwrap()
            .build()
            .unwrap();
        crate::source_limits::validate_xml_limits(&source, physical).unwrap();
        let cache = TextBoxCache::default();
        let (after, _) = cache
            .append(
                &source,
                Some(Arc::clone(&source)),
                None,
                "extra",
                (0, 0, 3, 4),
                1 << 20,
                Limits::DEFAULT,
                physical,
            )
            .unwrap();
        assert!(cache.counts(&after).is_some());
        assert!(!cache.admitted_xml(&after));
        assert!(matches!(
            crate::source_limits::validate_xml_limits(&after, physical),
            Err(Error::Opc(litchi_opc::OpcError::Limit {
                kind: litchi_opc::SourceLimitKind::Events,
                ..
            }))
        ));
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
            let append = |key| {
                cache.append(
                    &source,
                    key,
                    None,
                    text,
                    (0, 0, 9, 8),
                    1 << 20,
                    limits,
                    litchi_opc::SourceLimits::default(),
                )
            };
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
