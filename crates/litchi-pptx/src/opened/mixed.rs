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
}

/// Built once per edit batch, only when the semantic spans aren't source spans.
pub(super) struct Targets<'a>(Option<Box<Physical<'a>>>);

impl<'a> Targets<'a> {
    #[inline]
    pub(super) fn new(scene: &Scene<'_>, xml: &'a [u8]) -> Result<Self> {
        if !scene.is_rewritten() {
            return Ok(Self(None));
        }
        Self::index(scene, xml)
    }

    fn index(scene: &Scene<'_>, xml: &'a [u8]) -> Result<Self> {
        if litchi_ooxml_common::mce::binds_namespace_by_reference(xml) {
            return Err(refused("edit_shape"));
        }
        let physical = scene.physical_shapes(xml)?;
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
            positions,
        }))))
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
        if std::mem::discriminant(&shape) != std::mem::discriminant(&raw) {
            return Err(refused(operation));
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

pub(super) fn removal(
    scene: &Scene<'_>,
    xml: &[u8],
    key: crate::shape::Key<'_>,
) -> Result<(
    std::ops::Range<usize>,
    std::collections::BTreeSet<u32>,
    usize,
)> {
    let (_, removed, count) = super::xml::shape_removal_plan_in(scene, scene.xml(), key)?;
    let targets = Targets::new(scene, xml)?;
    let selected = scene.shape(key)?;
    let span = targets
        .direct(selected, "remove_shape")?
        .span()?
        .range(xml.len())?;
    Ok((span, removed, count))
}
