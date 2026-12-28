//! Package-facing snapshot relationship and content-type codec helpers.

use super::super::model::{AddIn, Limits, SnapshotResource, SnapshotTarget};
use super::super::package::{PackageGraphIndex, fold_part_name};
use super::super::validation::validate_image_content_type;
use super::super::{IMAGE_RELATIONSHIP_TYPE, STRICT_IMAGE_RELATIONSHIP_TYPE};
use super::semantic::{invalid, limit};
use crate::web::LimitKind;
use crate::{Error, Result};
use litchi_opc::{OpcPackage, PackURI, Part};
use std::collections::HashSet;

pub(in crate::web) fn load_snapshot_resources(
    package: &OpcPackage,
    part: &dyn Part,
    extension: &AddIn,
    total_snapshot_bytes: &mut usize,
    counted_snapshot_parts: &mut HashSet<String>,
    limits: &Limits,
    index: &PackageGraphIndex,
) -> Result<Vec<SnapshotResource>> {
    let snapshot = extension.snapshot.as_ref();
    let embed = snapshot.and_then(|s| s.embedded_relationship_id.as_deref());
    let link = snapshot.and_then(|s| s.linked_relationship_id.as_deref());
    if embed.is_some() && embed == link {
        return invalid("snapshot embed and link IDs must differ".into());
    }
    let rels = part.rels();
    if let Some(id) = rels
        .iter()
        .map(|rel| rel.r_id())
        .filter(|id| Some(*id) != embed && Some(*id) != link)
        .min()
    {
        return invalid(format!(
            "web extension part has unreferenced relationship '{id}'"
        ));
    }
    if let Some(id) = [embed, link]
        .into_iter()
        .flatten()
        .filter(|id| rels.get(id).is_none())
        .min()
    {
        return invalid(format!("snapshot references missing relationship '{id}'"));
    }
    // The public snapshot order is embedded image first, then linked image.
    let mut resources = Vec::with_capacity(rels.len());
    for relationship in [embed, link]
        .into_iter()
        .flatten()
        .filter_map(|id| rels.get(id))
    {
        let linked = Some(relationship.r_id()) == link;
        if !matches!(
            relationship.reltype(),
            IMAGE_RELATIONSHIP_TYPE | STRICT_IMAGE_RELATIONSHIP_TYPE
        ) {
            return invalid(format!(
                "snapshot relationship '{}' is not an image relationship",
                relationship.r_id()
            ));
        }
        if relationship.is_external() {
            if !linked {
                return invalid(format!(
                    "embedded snapshot relationship '{}' must be internal",
                    relationship.r_id()
                ));
            }
            resources.push(SnapshotResource {
                relationship_id: relationship.r_id().to_owned(),
                target: SnapshotTarget::External {
                    target: relationship.target_ref().to_owned(),
                },
            });
            continue;
        }
        let image_target = checked_internal_target(relationship, "snapshot image")?;
        let image_name = index
            .canonical(&image_target)
            .ok_or_else(|| Error::Missing(format!("snapshot image '{}'", image_target.as_str())))?;
        let image = package.get_part(image_name).map_err(|error| {
            Error::Missing(format!("snapshot image '{}': {error}", image_name.as_str()))
        })?;
        validate_image_content_type(image.content_type())?;
        if image.rels().iter().next().is_some() {
            return invalid(format!(
                "snapshot image '{}' must not have relationships",
                image_name.as_str()
            ));
        }
        if image.blob().len() > limits.image_bytes {
            return limit(
                LimitKind::SnapshotBytes,
                limits.image_bytes,
                image.blob().len(),
            );
        }
        let image_name = image.partname().clone();
        if counted_snapshot_parts.insert(fold_part_name(&image_name)) {
            *total_snapshot_bytes = total_snapshot_bytes
                .checked_add(image.blob().len())
                .ok_or_else(|| Error::Invalid("aggregate snapshot byte count overflow".into()))?;
            if *total_snapshot_bytes > limits.total_image_bytes {
                return limit(
                    LimitKind::AggregateSnapshotBytes,
                    limits.total_image_bytes,
                    *total_snapshot_bytes,
                );
            }
        }
        resources.push(SnapshotResource {
            relationship_id: relationship.r_id().to_owned(),
            target: SnapshotTarget::Internal {
                part_name: image_name,
                content_type: image.content_type().to_owned(),
                data: image.blob_arc(),
            },
        });
    }
    Ok(resources)
}

pub(in crate::web) fn require_content_type(part: &dyn Part, expected: &str) -> Result<()> {
    if part.content_type() == expected {
        Ok(())
    } else {
        Err(Error::ContentType {
            expected: expected.into(),
            actual: part.content_type().into(),
        })
    }
}

pub(in crate::web) fn checked_internal_target(
    relationship: &litchi_opc::Relationship,
    label: &str,
) -> Result<PackURI> {
    if relationship.is_external() {
        return Err(Error::Relationship(format!(
            "{label} relationship '{}' must be internal",
            relationship.r_id()
        )));
    }
    if relationship.target_ref().contains(['?', '#']) {
        return Err(Error::Relationship(format!(
            "{label} relationship '{}' has an internal target with a query or fragment",
            relationship.r_id()
        )));
    }
    relationship.target_partname().map_err(|error| {
        Error::Relationship(format!(
            "invalid {label} relationship target '{}': {error}",
            relationship.r_id()
        ))
    })
}
