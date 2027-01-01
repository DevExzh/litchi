//! Remove a drawable's memberships and animation events from a slide.

use litchi_iwa_common::WireLimits;
use litchi_iwa_core::{ArchiveObject, Limits, RawMessage};

use super::wire::{self, Fields};
use super::workspace::Workspace;
use super::{Package, StructureError, metadata, refs};
use crate::package::{SLIDE_MESSAGE_TYPE, SLIDE_NODE_MESSAGE_TYPE, slide_build};

/// The slide payload, objects that must go with it, and the affected node cache.
pub(in crate::package) struct Removal {
    pub data: Vec<u8>,
    pub roots: Vec<u64>,
    pub cache: Option<(u64, usize)>,
}

const INVALID: StructureError = StructureError::Unexpected("slide drawable reference");

pub(in crate::package) fn plan(
    package: &Package,
    staged: Option<&Workspace<'_>>,
    slide: u64,
    payload: &[u8],
    drawable: u64,
    uuid: Option<metadata::Uuid>,
    wire: WireLimits,
) -> Result<Removal, StructureError> {
    let mut fields = Fields::parse(payload, wire)?;
    let mut names = |bytes: &[u8]| Ok(wire::reference_identifier(bytes, wire)? == drawable);
    // Owned drawables, stacking order, and the objects using layout geometry.
    let has_order = fields.all(42).next().is_some();
    if fields.remove_matching(7, &mut names)? != 1
        || (has_order && fields.remove_matching(42, &mut names)? != 1)
    {
        return Err(INVALID);
    }
    fields.remove_matching(44, &mut names)?;
    if fields.remove_matching(39, &mut names)? != 0 {
        fields.remove(40);
    }
    let entry = |bytes: &[u8], tag| {
        Fields::parse(bytes, wire)?
            .unique(tag)?
            .map_or(Ok(false), |f| names(f.message()?))
    };
    fields.remove_matching(28, &mut |entry_bytes| entry(entry_bytes, 2))?;
    if let Some(map) = fields.unique(45)? {
        let mut map = Fields::parse(map.message()?, wire)?;
        if map.remove_matching(1, &mut |entry_bytes| entry(entry_bytes, 1))? != 0 {
            fields.set_message(45, &map.encode());
        }
    }

    // Builds target drawables, while chunks target builds. Neither list
    // needs to have the ordering of the other.
    let mut roots = vec![drawable];
    let target = |id, kind| {
        let object = package.object(id).ok_or(INVALID)?;
        let [message] = object.messages.as_slice() else {
            return Err(INVALID);
        };
        if message.type_ != kind {
            return Err(INVALID);
        }
        let fields = Fields::parse(&message.data, wire)?;
        wire::reference_identifier(fields.unique(1)?.ok_or(INVALID)?.message()?, wire)
    };
    fields.remove_matching(2, &mut |bytes| {
        let build = wire::reference_identifier(bytes, wire)?;
        if target(build, 8)? != drawable {
            return Ok(false);
        }
        roots.push(build);
        Ok(true)
    })?;
    let mut cache = None;
    if roots.len() > 1 {
        roots[1..].sort_unstable();
        let builds = roots.len();
        let mut previous_removed = false;
        fields.remove_matching(43, &mut |bytes| {
            let chunk = wire::reference_identifier(bytes, wire)?;
            let owner = target(chunk, 153)?;
            let remove = roots[1..builds].binary_search(&owner).is_ok();
            if remove {
                roots.push(chunk);
            } else if previous_removed {
                // An automatic event can depend on the step being removed.
                let payload = &package.object(chunk).ok_or(INVALID)?.messages[0].data;
                if Fields::parse(payload, wire)?
                    .unique(5)?
                    .map(|f| f.varint())
                    .transpose()?
                    != Some(0)
                {
                    return Err(StructureError::UnsupportedContent(153));
                }
            }
            previous_removed = remove;
            Ok(remove)
        })?;
        let node = slide_build::slide_node(package, slide).map_err(|_| INVALID)?;
        cache = Some((node, fields.all(43).count()));
    }
    check_dependents(package, staged, slide, &roots, uuid, wire)?;
    let data = fields.encode();
    if refs::object_references(SLIDE_MESSAGE_TYPE, &data, wire)?
        .iter()
        .any(|id| roots.contains(id))
    {
        return Err(StructureError::UnsupportedContent(SLIDE_MESSAGE_TYPE));
    }
    Ok(Removal { data, roots, cache })
}

fn check_dependents(
    package: &Package,
    staged: Option<&Workspace<'_>>,
    slide: u64,
    roots: &[u64],
    uuid: Option<metadata::Uuid>,
    wire: WireLimits,
) -> Result<(), StructureError> {
    // Group children, connector endpoints and build targets can be absent
    // from the aggregate header. A surviving owner must keep its target.
    let owner = package.structure_object_component(slide).ok_or(INVALID)?;
    for component in package.state.source.components().iter() {
        let archive = staged
            .and_then(|work| work.archive(component.name()))
            .unwrap_or_else(|| component.archive());
        for object in &archive.objects {
            for message in &object.messages {
                let tags: &[u32] = match message.type_ {
                    3_008 | 3_009 => &[2, 3],
                    8 | 153 => &[1],
                    _ => continue,
                };
                if object
                    .archive_info
                    .identifier
                    .is_some_and(|id| roots.contains(&id))
                {
                    continue;
                }
                let other = Fields::parse(&message.data, wire)?;
                for tag in tags {
                    for field in other.all(*tag) {
                        if roots.contains(&wire::reference_identifier(field.message()?, wire)?) {
                            return Err(StructureError::UnsupportedContent(message.type_));
                        }
                    }
                }
                if message.type_ == 3_009 {
                    for (tag, endpoint) in [(4, 3), (5, 2)] {
                        let Some(field) = other.unique(tag)? else {
                            continue;
                        };
                        let connected = metadata::decode_uuid(field.message()?, wire)?;
                        if Some(connected) == uuid
                            || (uuid.is_none()
                                && component.name() == owner
                                && other.unique(endpoint)?.is_none())
                        {
                            return Err(StructureError::UnsupportedContent(message.type_));
                        }
                    }
                }
            }
        }
    }
    Ok(())
}

pub(in crate::package) fn update_cache(
    node: &mut ArchiveObject,
    events: usize,
    wire: WireLimits,
    limits: Limits,
) -> Result<(), StructureError> {
    let index = node
        .messages
        .iter()
        .position(|m| m.type_ == SLIDE_NODE_MESSAGE_TYPE)
        .ok_or(INVALID)?;
    let mut fields = Fields::parse(&node.messages[index].data, wire)?;
    slide_build::set_node_cache(&mut fields, events as u64);
    node.replace_message_preserving_header(
        index,
        RawMessage {
            type_: SLIDE_NODE_MESSAGE_TYPE,
            data: fields.encode(),
        },
        limits,
    )?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::structure::test_support::fixture;
    use crate::slide::build::{Settings, Stage};
    use crate::{DrawableSelector, SlideSelector, TableSelector};

    /// Walk payloads too. A slide's placeholder-geometry entry can survive
    /// an edit even when the aggregate in its header has been pruned.
    fn assert_no_stale_references(source: &Package, after: &Package) {
        let wire = after.wire_limits().unwrap();
        for locator in &after.state.object_index {
            let object = after.object(locator.identifier).unwrap();
            let check = |id: &u64| {
                assert!(
                    source.object(*id).is_none() || after.object(*id).is_some(),
                    "{} references removed {id}",
                    locator.identifier
                );
            };
            for info in &object.archive_info.message_infos {
                info.object_references.iter().for_each(check);
                for field in &info.field_infos {
                    field.object_references.iter().for_each(check);
                }
            }
            for message in &object.messages {
                if refs::admitted(message.type_) {
                    refs::object_references(message.type_, &message.data, wire)
                        .unwrap()
                        .iter()
                        .for_each(check);
                }
            }
        }
    }

    #[test]
    fn removal_clears_geometry_and_only_the_targets_builds() {
        let slide = SlideSelector::index(0);
        let base = fixture("table-discovery.key");
        let mut edit = base.edit_slide_builds();
        for i in [3, 0, 3] {
            edit.add(
                slide,
                DrawableSelector::index(i),
                Settings::appear(Stage::In),
            )
            .unwrap();
        }
        let original = edit.commit().unwrap().into_package();
        let removed = original
            .edit_slide_table_lifecycle()
            .remove(slide, TableSelector::index(0))
            .unwrap()
            .commit()
            .unwrap();
        let after = removed.package();
        assert_no_stale_references(&original, after);
        let builds = after.slide_build_list(slide).unwrap();
        assert_eq!(builds.len(), 1);
        assert_eq!(builds[0].drawable(), DrawableSelector::index(0));
        assert_eq!(builds[0].chunks(), 1);
        let mut edit = after.edit_slide_drawables();
        edit.remove(slide, DrawableSelector::index(0)).unwrap();
        let end = edit.commit().unwrap().into_package();
        assert!(end.slide_build_list(slide).unwrap().is_empty());
        assert_no_stale_references(&original, &end);
    }

    #[test]
    fn animated_picture_removal_clears_event_cache_and_inverts() {
        let slide = SlideSelector::index(0);
        let base = fixture("image-adjustments-native.key");
        let picture = base
            .slide_drawable_list(slide)
            .unwrap()
            .into_iter()
            .find(|d| d.kind() == crate::slide::drawable::Kind::Image)
            .unwrap()
            .selector();
        let mut edit = base.edit_slide_builds();
        edit.add(slide, picture, Settings::appear(Stage::In))
            .unwrap();
        let original = edit.commit().unwrap().into_package();
        let mut edit = original.edit_slide_drawables();
        edit.remove(slide, picture).unwrap();
        let removed = edit.commit().unwrap();
        let after = removed.package();
        assert_no_stale_references(&original, after);
        assert!(after.slide_build_list(slide).unwrap().is_empty());
        let node = after.slide_record_at(0).unwrap().unwrap().node_identifier;
        let payload = &after
            .object(node)
            .unwrap()
            .messages
            .iter()
            .find(|message| message.type_ == SLIDE_NODE_MESSAGE_TYPE)
            .unwrap()
            .data;
        let fields = Fields::parse(payload, after.wire_limits().unwrap()).unwrap();
        assert!(fields.unique(15).unwrap().is_none());
        assert_eq!(fields.unique(20).unwrap().unwrap().varint().unwrap(), 0);
        let restored = after
            .apply_slide_drawables(&removed.patch().inverse())
            .unwrap();
        assert_eq!(restored.package().source_bytes(), original.source_bytes());
    }

    #[test]
    fn only_surviving_connectors_block_their_endpoint() {
        let source = fixture("table-discovery.key");
        let mut work = Workspace::new(&source).unwrap();
        let slide = source.slide_record_at(0).unwrap().unwrap().slide_identifier;
        let member = source.structure_object_component(slide).unwrap();
        let id = work.allocate().unwrap();
        let endpoint = wire::Writer::new().varint(1, 12).varint(2, 34);
        let data = wire::Writer::new().message(4, &endpoint).finish();
        let connector = ArchiveObject::new(
            id,
            vec![RawMessage { type_: 3_009, data }],
            work.archive_limits(),
        )
        .unwrap();
        work.insert(member, connector).unwrap();
        let target = source
            .structure_component(member)
            .unwrap()
            .objects
            .iter()
            .find(|object| object.messages.iter().any(|message| message.type_ == 2011))
            .unwrap()
            .archive_info
            .identifier
            .unwrap();
        let check = |work: &Workspace<'_>, uuid| {
            check_dependents(&source, Some(work), slide, &[target], uuid, work.wire)
        };
        assert!(check(&work, None).is_err());
        let uuid = metadata::Uuid {
            lower: 12,
            upper: 34,
        };
        assert!(check(&work, Some(uuid)).is_err());
        assert!(check(&work, Some(metadata::Uuid { lower: 77, ..uuid })).is_ok());
        work.remove_object(id).unwrap();
        assert!(check(&work, Some(uuid)).is_ok());
    }
}
