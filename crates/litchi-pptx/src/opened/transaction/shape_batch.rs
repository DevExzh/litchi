//! One splice for consecutive appends or independent direct removals.
use super::{Edit, invalid, named_text_shape_fragment, next_shape_id};
use crate::Result;
use crate::opened::{Limits, removal_proof, xml};
use crate::shape::{Scene, Shape};
use litchi_core::Position;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use std::collections::BTreeSet;

/// A direct shape appended at the end of a slide.
#[doc(hidden)]
pub struct ShapeAddition<'a> {
    pub preset: Option<litchi_drawingml::geom::Preset>,
    pub name: Option<&'a str>,
    pub text: &'a str,
    pub bounds: (i64, i64, i64, i64),
}

/// A homogeneous sequence of direct shape commands on a single slide.
#[doc(hidden)]
#[derive(Clone, Copy)]
pub enum ShapeBatch<'a> {
    Append(&'a [ShapeAddition<'a>]),
    Remove(&'a [usize]),
}

impl ShapeBatch<'_> {
    pub(crate) fn splice(
        self,
        bytes: &[u8],
        limits: crate::shape::Limits,
        maximum: usize,
    ) -> Result<(Vec<u8>, usize, usize)> {
        let scene = Scene::read(bytes, limits)?;
        if !scene.tolerance_report().is_clean() {
            return Err(invalid("shape commands require a direct slide scene"));
        }
        let shapes = scene.roots().filter(|s| matches!(s, Shape::Auto(_)));
        let updated = match self {
            Self::Append(items) => {
                let first = next_shape_id(&scene, bytes, "text box")?;
                let (conformance, _) = crate::media_parts::slide_conformance_usage(
                    bytes,
                    crate::media_parts::Limits::DEFAULT,
                )?;
                let mut fragments = String::new();
                for (index, item) in items.iter().enumerate() {
                    let id = first
                        .checked_add(u32::try_from(index).map_err(|_| invalid("too many shapes"))?)
                        .ok_or_else(crate::opened::mixed::exhausted)?;
                    let len = bytes.len().saturating_add(fragments.len());
                    if item.name.is_some_and(|n| {
                        n.is_empty()
                            || n.len() > super::picture::MAX_DESCRIPTION_BYTES
                            || !n.chars().all(super::is_xml_char)
                    }) {
                        return Err(invalid("invalid shape name"));
                    }
                    super::text_box_output_bound(
                        len,
                        item.text
                            .len()
                            .saturating_add(item.name.map_or(0, str::len)),
                        maximum,
                    )?;
                    fragments.push_str(&named_text_shape_fragment(
                        item.preset,
                        item.text,
                        item.bounds,
                        id,
                        conformance,
                        Limits::default(),
                        item.name,
                    )?);
                }
                let result = xml::append_shape_with_limit(bytes, fragments.as_bytes(), maximum)?;
                let published = Scene::read(&result, limits)?;
                let appended = published.roots().skip(scene.roots().count());
                if !published.tolerance_report().is_clean()
                    || published.len() != scene.len() + items.len()
                    || appended
                        .enumerate()
                        .filter(|(i, s)| {
                            matches!(s, Shape::Auto(_))
                                && s.id() == first.checked_add(*i as u32)
                                && items.get(*i).is_some_and(|item| {
                                    item.name.is_none() || item.name == s.name()
                                })
                        })
                        .count()
                        != items.len()
                {
                    return Err(invalid("appended shape identities did not round trip"));
                }
                result
            },
            Self::Remove(ordinals) => {
                let targets = crate::opened::mixed::Targets::new(&scene, bytes)?;
                if !scene.is_rewritten() {
                    removal_proof::validate_removal_source(bytes, &scene)?;
                }
                if scene.iter().any(|s| s.id().is_none()) {
                    return Err(invalid("shape removal requires identifiable shapes"));
                }
                let direct: Vec<_> = shapes.clone().map(|s| s.common().index()).collect();
                let mut remaining = Remaining::new(direct.len());
                let mut spans = Vec::new();
                let mut ids = BTreeSet::new();
                for &ordinal in ordinals {
                    let index = remaining
                        .remove(ordinal)
                        .ok_or_else(|| invalid("missing direct shape"))?;
                    let shape = targets.direct(scene.at(direct[index])?, "remove_shape")?;
                    let span = shape.span()?.range(bytes.len())?;
                    // Any qualified attribute may point at a relationship.
                    // Leave those shapes to the dependency-aware single edit.
                    let mut reader = quick_xml::Reader::from_reader(&bytes[span.clone()]);
                    loop {
                        use quick_xml::events::Event;
                        match reader.read_event().map_err(|_| invalid("invalid shape"))? {
                            Event::Start(e) | Event::Empty(e) => {
                                for a in e.checked_attributes() {
                                    let k = a.map_err(|_| invalid("invalid shape attribute"))?.key;
                                    if k.prefix().is_some() && k.as_namespace_binding().is_none() {
                                        return Err(invalid("shape may own relationships"));
                                    }
                                }
                            },
                            Event::Eof => break,
                            _ => {},
                        }
                    }
                    ids.insert(shape.id().ok_or_else(|| invalid("missing shape id"))?);
                    spans.push(span);
                }
                // A reference from a later removal must still block an earlier one.
                xml::validate_shape_removal_dependencies(bytes, &ids)?;
                spans.sort_unstable_by_key(|span| span.start);
                xml::remove_selected(bytes, &scene, &spans, &ids, maximum, limits, None)?
            },
        };
        Ok((updated, scene.len(), shapes.count()))
    }
}

impl Edit {
    /// Apply independent shape commands, returning the original scene and direct shape counts.
    #[doc(hidden)]
    pub fn edit_direct_shapes(
        &mut self,
        slide: Position,
        batch: ShapeBatch<'_>,
    ) -> Result<(usize, usize)> {
        let selected = self.resolve_slide(slide.into())?;
        let limits = self.semantic_limits().shape();
        let part = self.working.get_part(&selected.part_name)?;
        let (xml, count, shapes) = batch.splice(part.blob(), limits, limits.output_bytes())?;
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(xml);
        Ok((count, shapes))
    }
}

/// Fenwick tree of remaining direct shapes. The requested ordinal is in
/// the current slide, but every splice needs an original scene position.
pub(super) struct Remaining(Vec<usize>);

impl Remaining {
    pub(super) fn new(len: usize) -> Self {
        // Initially each interval contains all its positions.
        Self((0..=len).map(|i| i & i.wrapping_neg()).collect())
    }

    pub(super) fn rank(&self, mut before: usize) -> usize {
        let mut rank = 0;
        while before > 0 {
            rank += self.0[before];
            before &= before - 1;
        }
        rank
    }

    pub(super) fn contains(&self, index: usize) -> bool {
        self.rank(index + 1) != self.rank(index)
    }

    pub(super) fn get(&self, mut ordinal: usize) -> Option<usize> {
        let mut start = 0;
        let mut step = self.0.len().next_power_of_two();
        while step != 0 {
            if let Some(&count) = self.0.get(start + step)
                && count <= ordinal
            {
                ordinal -= count;
                start += step;
            }
            step >>= 1;
        }
        (start + 1 < self.0.len()).then_some(start)
    }

    pub(super) fn remove(&mut self, ordinal: usize) -> Option<usize> {
        let start = self.get(ordinal)?;
        let mut i = start + 1;
        while i < self.0.len() {
            self.0[i] -= 1;
            i += i & i.wrapping_neg();
        }
        Some(start)
    }
}
