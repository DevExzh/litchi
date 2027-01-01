//! Locate editable shapes on slides containing alternate representations.
//!
//! Selectors index the semantic scene. Its offsets can point into a rewritten
//! buffer. The physical scanner sees only direct children of the shape tree
//! and groups, so it cannot descend into either branch as a drawing parent.
//! Join the two by a unique nonvisual ID, never by ordinal. A choice may
//! contribute no drawing, a group, or several drawings.

use std::collections::HashMap;

use crate::shape::{Scene, Shape};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

struct Physical<'a> {
    scene: Scene<'a>,
    positions: HashMap<u32, (usize, bool)>,
    alternates: Vec<usize>,
}

/// Built once per edit batch, only when the semantic spans aren't source spans.
pub(super) struct Targets<'a>(Option<Box<Physical<'a>>>);

/// A wrapped tree would put even a direct child inside a branch.
pub(super) fn require_direct_tree(xml: &[u8]) -> Result<()> {
    if litchi_ooxml_common::mce::binds_namespace_by_reference(xml)
        || super::xml::shape_tree_boundary(xml)?.1 != 3
    {
        return Err(refused("edit_shape"));
    }
    Ok(())
}

impl<'a> Targets<'a> {
    #[inline]
    pub(super) fn new(scene: &Scene<'_>, xml: &'a [u8]) -> Result<Self> {
        if !scene.is_rewritten() {
            return Ok(Self(None));
        }
        Self::index(scene, xml)
    }

    fn index(scene: &Scene<'_>, xml: &'a [u8]) -> Result<Self> {
        require_direct_tree(xml)?;
        let mut alternates = Vec::new();
        let physical = scene.physical_shapes(xml, &mut alternates)?;
        let mut positions = HashMap::new();
        positions
            .try_reserve(physical.len())
            .map_err(|source| Error::Allocation {
                resource: "slide drawing identities",
                source,
            })?;
        for shape in physical.iter() {
            if let Some(id) = shape.id() {
                positions.insert(id, (shape.common().index(), false));
            }
        }
        // Two branches can share an ID. Neither may share an editable ID.
        // Only retain counters for the bounded physical drawing set.
        super::transaction::visit_shape_ids(
            xml,
            |id| {
                if let Some((_, seen)) = positions.get_mut(&id) {
                    if *seen {
                        positions.remove(&id);
                    } else {
                        *seen = true;
                    }
                }
            },
            |_| {},
        )?;
        Ok(Self(Some(Box::new(Physical {
            scene: physical,
            alternates,
            positions,
        }))))
    }

    /// Branch selection can change run and paragraph ordinals inside
    /// the same body. Its enclosing drawing still has a writable frame.
    pub(super) fn check_body(&self, shape: Shape<'_>) -> Result<()> {
        if let Some(source) = &self.0 {
            let xml = source.scene.xml();
            let body = shape.common().text_body_span().unwrap_or(shape.span()?);
            let range = body.range(xml.len())?;
            let at = source
                .alternates
                .partition_point(|&start| start < range.start);
            if source
                .alternates
                .get(at)
                .is_some_and(|&start| start < range.end)
            {
                return Err(Error::refused(
                    RefusalKind::UnsupportedContent,
                    "edit_alternate_text",
                    "this text body contains mc:AlternateContent. Edit its text in PowerPoint or select a different drawing",
                ));
            }
        }
        Ok(())
    }

    /// A changed end must identify an ordinary drawing. An unchanged
    /// end can still point at a drawing with two representations.
    pub(super) fn connector(
        &self,
        connector: Shape<'_>,
        changes: [Option<Option<(u32, u32)>>; 2],
    ) -> Result<()> {
        use crate::shape::appearance::{Appearance, Attribute};
        let Some(source) = &self.0 else { return Ok(()) };
        let mut old = [None; 2];
        for attribute in Appearance::attributes(&connector.self_contained_xml()?)? {
            match attribute {
                Attribute::StartConnection(id, _) => old[0] = Some(id),
                Attribute::EndConnection(id, _) => old[1] = Some(id),
                _ => {},
            }
        }
        for (i, change) in changes.into_iter().enumerate() {
            if let Some(site) = change
                && let Some(id) = site.map(|v| v.0).or(old[i])
                && !source.positions.contains_key(&id)
            {
                return Err(Error::refused(
                    RefusalKind::UnsupportedProperty,
                    ["from", "to"][i],
                    "this connector end refers to mc:AlternateContent. Select an ordinary drawing instead",
                ));
            }
        }
        Ok(())
    }

    pub(super) fn direct<'s>(
        &'s self,
        shape: Shape<'s>,
        operation: &'static str,
    ) -> Result<Shape<'s>> {
        let Some(source) = &self.0 else {
            return Ok(shape);
        };
        let Some((index, true)) = shape.id().and_then(|id| source.positions.get(&id)) else {
            return Err(refused(operation));
        };
        let raw = source.scene.at(*index)?;
        if std::mem::discriminant(&shape) != std::mem::discriminant(&raw)
            && !(operation == "remove_shape"
                && matches!(shape, Shape::Ole(_))
                && matches!(raw, Shape::Frame(_)))
        {
            // An embedded object's frame can be direct while the object
            // itself exists only inside the compatibility branches.
            return Err(Error::refused(
                RefusalKind::UnsupportedContent,
                operation,
                "the frame holds different representations in mc:AlternateContent. Edit the embedded object in PowerPoint",
            ));
        }
        Ok(raw)
    }
}

pub(super) fn refused(operation: &'static str) -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        if operation == "remove_shape" {
            operation
        } else {
            "edit_alternate_content"
        },
        "this drawing has no unique editable shape outside mc:AlternateContent. Select an ordinary drawing or edit the alternate representations in PowerPoint",
    )
}

pub(super) fn exhausted() -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "add_shape",
        "too few drawing IDs remain above the highest ID on this slide. Renumber the drawings before adding another",
    )
}

pub(super) fn ambiguous(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedContent, "remove_shape", reason)
}

pub(super) fn removal(
    scene: &Scene<'_>,
    xml: &[u8],
    key: crate::shape::Key<'_>,
) -> Result<(
    std::ops::Range<usize>,
    std::collections::BTreeSet<u32>,
    usize,
)> {
    let (processed, removed, count) = super::xml::shape_removal_plan_in(scene, scene.xml(), key)?;
    let targets = Targets::new(scene, xml)?;
    let selected = scene.shape(key)?;
    let span = match targets.direct(selected, "remove_shape") {
        Ok(raw) => raw.span()?.range(xml.len())?,
        Err(error) if matches!(selected, Shape::Chart(_)) => {
            let raw = crate::tag::shape::selected_raw_span_for_shape(xml, scene, selected)?;
            let block = litchi_drawingml::chart::chartex::frame::removal(xml, raw.clone());
            block.filter(|span| *span != raw).ok_or(error)?
        },
        Err(err)
            if matches!(selected, Shape::Picture(_))
                && selected.common().parent_index().is_some() =>
        {
            // The grouped picture can be a slide zoom's fallback. Remove
            // both representations only when the frame ID and the whole
            // source child agree on the same block.
            let mut block = None;
            crate::shape::zoom::frame::scan_frames(xml, true, &mut |site| {
                if selected.id() == Some(site.frame.id)
                    && site.frame.kind == "slide"
                    && !site.ambiguous
                {
                    if block.is_some() {
                        return Err(refused("remove_shape"));
                    }
                    block = Some(site.block);
                }
                Ok(())
            })?;
            let Some(span) = block else { return Err(err) };
            if !super::enclosed_removal::source_spans(scene, xml, true)?
                .iter()
                .any(|(part, raw)| *part == processed && *raw == span)
            {
                return Err(err);
            }
            span
        },
        #[cfg(feature = "equation")]
        Err(error) if matches!(selected, Shape::Auto(_)) => {
            // A shape with a single equation representation and a matching
            // fallback is one drawing. Never drop a shared branch.
            let span = crate::tag::shape::selected_raw_span_for_shape(xml, scene, selected)?;
            let block = super::xml::drawing_span(xml, span.clone())?;
            if block == span || !crate::shape::math::sites::scan(xml)?.1.iter().any(|b|
                b.range == block && !b.shared && !b.nested && b.choices == 1
                    && matches!(b.choice_shapes.as_slice(), [drawing] if drawing.equations > 0 && drawing.id == selected.id())
                    && matches!(b.fallback_shapes.as_slice(), [fallback] if fallback.id == selected.id() && fallback.range == span)
            ) {
                return Err(error);
            }
            block
        },
        Err(error) => return Err(error),
    };
    Ok((span, removed, count))
}
