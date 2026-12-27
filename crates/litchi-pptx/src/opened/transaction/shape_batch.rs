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
        if scene.is_rewritten() || !scene.tolerance_report().is_clean() {
            return Err(invalid("shape commands require a direct slide scene"));
        }
        let shapes = scene.roots().filter(|s| matches!(s, Shape::Auto(_)));
        let updated = match self {
            Self::Append(items) => {
                let first = next_shape_id(&scene, "text box")?;
                let (conformance, _) = crate::media_parts::slide_conformance_usage(
                    bytes,
                    crate::media_parts::Limits::DEFAULT,
                )?;
                let mut fragments = String::new();
                for (index, item) in items.iter().enumerate() {
                    let id = first
                        .checked_add(u32::try_from(index).map_err(|_| invalid("too many shapes"))?)
                        .ok_or_else(|| invalid("shape ID overflow"))?;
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
                    || published.is_rewritten()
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
                removal_proof::validate_removal_source(bytes, &scene)?;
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
                    let shape = scene.at(direct[index])?;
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

/// A table whose frame and cell values need no subsequent edits.
#[doc(hidden)]
pub struct TableAddition {
    pub name: String,
    pub cells: Vec<Vec<String>>,
    pub bounds: (i64, i64, i64, i64),
}

impl Edit {
    /// Append independent table frames in one splice, returning the first table ordinal.
    #[doc(hidden)]
    pub fn append_tables(&mut self, slide: Position, tables: &[TableAddition]) -> Result<usize> {
        let selected = self.resolve_slide(slide.into())?;
        let owner = self.working.get_part(&selected.part_name)?;
        let xml = owner.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let first = next_shape_id(&scene, "table")?;
        let ordinal = scene
            .roots()
            .filter(|s| matches!(s, Shape::Table(_)))
            .count();
        let conformance = crate::media_parts::edit_conformance(
            xml,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let mut fragments = String::new();
        for (i, table) in tables.iter().enumerate() {
            let id = first
                .checked_add(u32::try_from(i).map_err(|_| invalid("too many tables"))?)
                .ok_or_else(|| invalid("table ID overflow"))?;
            if table.name.is_empty()
                || table.name.len() > super::picture::MAX_DESCRIPTION_BYTES
                || !table.name.chars().all(super::is_xml_char)
            {
                return Err(invalid("invalid table name"));
            }
            let fragment = super::table_fragment(
                &table.cells,
                table.bounds,
                id,
                &litchi_drawingml::lexical::escape_attribute(&table.name),
                conformance,
                self.source_ref()?.limits,
            )?;
            crate::table::Table::from_graphic_frame(fragment.as_bytes())?;
            if xml
                .len()
                .saturating_add(fragments.len())
                .saturating_add(fragment.len())
                > limits.output_bytes()
            {
                return Err(invalid("table frames exceed slide size"));
            }
            fragments.push_str(&fragment);
        }
        let result =
            xml::append_shape_with_limit(xml, fragments.as_bytes(), limits.output_bytes())?;
        // Each following insertion would read the preceding slide through
        // the media reader. The final slide bounds every such prefix.
        crate::media_parts::edit_conformance(
            &result,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let published = Scene::read(&result, limits)?;
        if published.is_rewritten()
            || !published.tolerance_report().is_clean()
            || published.len() != scene.len() + tables.len()
        {
            return Err(invalid("the appended tables changed the shape graph"));
        }
        for (i, table) in tables.iter().enumerate() {
            let frame = published.at(scene.len() + i)?;
            if !matches!(frame, Shape::Table(_))
                || frame.id() != Some(first + i as u32)
                || frame.name() != Some(&table.name)
                || frame.common().parent_index().is_some()
            {
                return Err(invalid("table identities did not round trip"));
            }
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(result);
        Ok(ordinal)
    }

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
struct Remaining(Vec<usize>);

impl Remaining {
    fn new(len: usize) -> Self {
        // Initially each interval contains all its positions.
        Self((0..=len).map(|i| i & i.wrapping_neg()).collect())
    }

    fn remove(&mut self, mut ordinal: usize) -> Option<usize> {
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
        let mut i = start + 1;
        self.0.get(i)?;
        while i < self.0.len() {
            self.0[i] -= 1;
            i += i & i.wrapping_neg();
        }
        Some(start)
    }
}
