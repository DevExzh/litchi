//! Release the generated author of a deleted comment thread.

use super::{
    ANNOTATION_AUTHOR_MESSAGE_TYPE, ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE, Fault, FaultResult,
    GENERATED_AUTHOR_NAME, TableLeaf, WireLimits, WireView, Working, author_storage_references,
    map_wire_error, replace_message, structure, unique_field,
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
            let Some(message) = object
                .messages
                .iter()
                .find(|message| message.type_ == ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE)
            else {
                continue;
            };
            let references =
                author_storage_references(&message.data, working.source().max_references())?;
            if references == [author] {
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
        replace_message(
            working,
            storage_identifier,
            ANNOTATION_AUTHOR_STORAGE_MESSAGE_TYPE,
            Vec::new(),
            storage_component,
        )?;
    }
    working.remove(author)?;
    removed.push(author);
    Ok(())
}
