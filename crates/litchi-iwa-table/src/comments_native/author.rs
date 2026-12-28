//! Release the generated author of a deleted comment thread.

use super::{
    ANNOTATION_AUTHOR_MESSAGE_TYPE, ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE,
    COMMENT_STORAGE_MESSAGE_TYPE, Fault, FaultResult, GENERATED_AUTHOR_NAME, TableLeaf, WireLimits,
    WireView, Working, author_storage_message_index, author_storage_references, map_wire_error,
    replace_message, structure, unique_field,
};

pub(super) fn remove_generated_author_if_unshared<P: TableLeaf>(
    working: &mut Working<'_, P>,
    census: &structure::collect::Census,
    author: u64,
    removed_storages: &[u64],
    removed: &mut Vec<u64>,
) -> FaultResult<()> {
    let mut remaining = census
        .referrers(author)
        .iter()
        .filter(|identifier| !removed_storages.contains(identifier));
    let referrer = remaining.next().copied();
    if remaining.next().is_some() {
        return Ok(());
    }
    let author_object = working.object(author)?;
    let mut author_data = None;
    for message in &author_object.messages {
        if message.type_ == ANNOTATION_AUTHOR_MESSAGE_TYPE {
            if author_data.replace(message.data.as_slice()).is_some() {
                return Err(Fault::Dependency);
            }
        }
    }
    let Some(author_data) = author_data else {
        return Err(Fault::Dependency);
    };
    let author_view = WireView::parse(author_data, WireLimits::DEFAULT).map_err(map_wire_error)?;
    let Some(name) = unique_field(&author_view, 1)? else {
        return Ok(());
    };
    if name.wire_type() != 2 || name.payload() != GENERATED_AUTHOR_NAME.as_bytes() {
        return Ok(());
    }

    let mut storage = None;
    for component in working.component_names() {
        for object in &working.archive(&component)?.objects {
            // Some native headers omit payload references. Keep the author
            // if a surviving storage uses it or its link is ambiguous.
            for message in &object.messages {
                if message.type_ == COMMENT_STORAGE_MESSAGE_TYPE {
                    match structure::wire::single_reference(&message.data, 3) {
                        Ok(id) if id != Some(author) => {},
                        _ => return Ok(()),
                    }
                }
            }
            let Some(message) = object
                .messages
                .iter()
                .find(|message| message.type_ == ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE)
            else {
                continue;
            };
            let references =
                author_storage_references(&message.data, working.source().max_references())?;
            if references.contains(&author) {
                if storage
                    .replace((
                        component.clone(),
                        object.archive_info.identifier.ok_or(Fault::Invalid)?,
                    ))
                    .is_some()
                {
                    return Err(Fault::Dependency);
                }
            }
        }
    }
    // Keynote can record the registry link only in its payload. A lone
    // header reference can therefore belong to a surviving comment.
    if referrer.is_some() && referrer != storage.as_ref().map(|(_, id)| *id) {
        return Ok(());
    }
    if let Some((storage_component, storage_identifier)) = storage {
        let object = working.object(storage_identifier)?;
        let index = author_storage_message_index(object)?;
        let data = &object.messages[index].data;
        let view = WireView::parse(data, WireLimits::DEFAULT).map_err(map_wire_error)?;
        let mut retained = Vec::new();
        structure::reserve(&mut retained, data.len())?;
        for field in view.fields() {
            if field.number() != 1
                || structure::references::reference_identifier(field.payload())? != author
            {
                retained.extend_from_slice(field.raw());
            }
        }
        replace_message(
            working,
            storage_identifier,
            ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE,
            retained,
            storage_component.clone(),
        )?;
        let info = working
            .archive_mut(&storage_component)?
            .object_mut(storage_identifier)
            .and_then(|object| object.archive_info.message_infos.get_mut(index))
            .ok_or(Fault::Invalid)?;
        info.object_references.retain(|id| *id != author);
        for field in &mut info.field_infos {
            if field.path.path == [1] {
                field.object_references.retain(|id| *id != author);
            } else if field.object_references.contains(&author) {
                return Err(Fault::Dependency);
            }
        }
    }
    working.remove(author)?;
    removed.push(author);
    Ok(())
}

/// Validate semantic links, including ones omitted from archive headers.
/// Index only possible targets. A reply or author may be shared or live
/// elsewhere in the package, and some owners have no global object index.
pub(crate) fn validate(
    source: &dyn crate::TableSource,
    object_index: &mut Option<u64>,
) -> litchi_core::Result<()> {
    use super::read::{CommentTarget, comment_target};
    let mut targets = std::collections::HashMap::new();
    for component in source.catalog().iter() {
        for object in &component.archive().objects {
            if let Some(kind) = comment_target(&object.messages)
                && let Some(id) = object.archive_info.identifier
            {
                targets
                    .try_reserve(1)
                    .map_err(|source| litchi_core::Error::Allocation {
                        resource: "iWork comment references",
                        source,
                    })?;
                targets.insert(id, kind);
            }
        }
    }
    for component in source.catalog().iter() {
        for (index, object) in component.archive().objects.iter().enumerate() {
            for message in &object.messages {
                let result = match message.type_ {
                    ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE => {
                        author_storage_references(&message.data, source.max_references()).map(
                            |ids| {
                                ids.iter()
                                    .all(|id| targets.get(id) == Some(&CommentTarget::Author))
                            },
                        )
                    },
                    COMMENT_STORAGE_MESSAGE_TYPE => {
                        check_links(&message.data, source.max_references(), &targets)
                    },
                    _ => continue,
                };
                match result {
                    Ok(true) => {},
                    Err(Fault::Limit {
                        kind,
                        observed,
                        maximum,
                    }) => {
                        use super::LimitKind;
                        use litchi_core::{Resource, ResourceLimit};
                        let resource = match kind {
                            LimitKind::WireWork => Resource::Work,
                            LimitKind::WireNesting => Resource::Depth,
                            LimitKind::WireBytes | LimitKind::TextBytes => Resource::InputBytes,
                            _ => Resource::Objects,
                        };
                        return Err(ResourceLimit {
                            resource,
                            observed,
                            limit: maximum,
                            scope: "iWork comment references".into(),
                        }
                        .into());
                    },
                    _ => {
                        *object_index = Some(index as u64);
                        return Err(litchi_core::Error::InvalidFormat(
                            component.name().to_owned(),
                        ));
                    },
                }
            }
        }
    }
    Ok(())
}

fn check_links(
    data: &[u8],
    max_references: usize,
    targets: &std::collections::HashMap<u64, super::read::CommentTarget>,
) -> FaultResult<bool> {
    use super::read::{CommentTarget, local_reference, storage_options};
    let resolves = |link: super::comment_codec::ReferenceSnapshot, kind| {
        local_reference(link)
            && link.identifier() != 0
            && targets.get(&link.identifier()) == Some(&kind)
    };
    let mut valid = true;
    let (storage, _) = super::comment_codec::visit_comment_storage_replies(
        data,
        storage_options(data.len(), max_references, data.len()),
        &mut |reply| {
            valid &= resolves(reply.reference(), CommentTarget::Reply);
            Ok(())
        },
    )
    .map_err(super::map_comment_decode_error)?;
    Ok(valid
        && storage
            .author()
            .is_none_or(|author| resolves(author, CommentTarget::Author)))
}
