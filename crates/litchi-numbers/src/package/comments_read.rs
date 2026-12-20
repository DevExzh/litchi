//! Bounded semantic readers for Numbers comment metadata.
//!
//! Check the document registry separately from the direct author reference.

use std::sync::Arc;

use litchi_iwa_common::WireLimits;
use litchi_iwa_common::color::{RgbColorSpace, Rgba};
use litchi_iwa_common::comment::AuthorId;
use litchi_iwa_protos::annotation_author_codec;

use super::{
    Attachment, AuthorDetails, AuthorIdentity, CommentAuthor, Error, LimitKind, Package, Path,
};
use crate::package::table_headers::resolve::{local_reference_identifier, singular_length_payload};

const MAX_AUTHOR_NESTING: u32 = 64;

fn options(data: &[u8], max_references: usize) -> annotation_author_codec::DecodeOptions {
    let source_bytes = data.len().clamp(1, WireLimits::MAX_INPUT_BYTES);
    let fields = data.len().clamp(1, WireLimits::MAX_FIELDS);
    let work = data
        .len()
        .saturating_mul(64)
        .clamp(1, WireLimits::MAX_REWRITE_WORK);
    annotation_author_codec::DecodeOptions::new(
        source_bytes,
        fields,
        work,
        MAX_AUTHOR_NESTING,
        max_references.max(1),
        // The codec must account for every wire string, including repeated
        // public IDs that are not projected into the returned author. The
        // semantic budget is charged separately while copying the selected
        // name and public ID below.
        source_bytes,
        fields,
    )
}

// A legacy package can have a usable direct author without a registry.
// Follow the embedded TN, TSA and TSK documents to avoid unrelated registries.
fn registered_authors(source: &Package) -> Option<Vec<u64>> {
    let state = &source.state;
    let mut payload = Package::root_document_payload(&state.components).ok()?;
    for field in [8, 1, 7] {
        payload = singular_length_payload(payload, field).ok()?;
    }
    let id = local_reference_identifier(payload).ok()?;
    let storage = state.index.resolve_ref_id(&state.components, id).ok()??;
    let [message] = storage.messages else {
        return None;
    };
    // TSK.AnnotationAuthorStorageArchive
    if message.type_ != 213 {
        return None;
    }
    let registry = annotation_author_codec::decode_annotation_author_storage(
        &message.data,
        options(&message.data, state.options.semantic().max_references()),
    )
    .ok()?;
    let mut ids = Vec::new();
    ids.try_reserve_exact(registry.author_ref_count()).ok()?;
    ids.extend(
        registry
            .author_refs()
            .filter(|r| {
                r.deprecated_is_external() != Some(true) && r.deprecated_type().unwrap_or(0) == 0
            })
            .map(|r| r.identifier()),
    );
    ids.sort_unstable();
    Some(ids)
}

fn rgb(color: annotation_author_codec::ColorSnapshot) -> Option<Rgba> {
    if color.model() != 1 {
        return None;
    }
    let space = match color.rgbspace() {
        None | Some(1) => RgbColorSpace::Srgb,
        Some(2) => RgbColorSpace::DisplayP3,
        _ => return None,
    };
    Rgba::new(
        color.red()?,
        color.green()?,
        color.blue()?,
        color.alpha().unwrap_or(1.0),
        space,
    )
    .ok()
}

/// Decode one strict annotation-author payload into archive-free display
/// metadata. The returned strings are bounded copies; no reference into the
/// source payload escapes this function.
pub(super) fn decode_author(
    source: &Package,
    identifier: u64,
    data: &[u8],
    max_text: usize,
    path: Path,
) -> Result<(CommentAuthor, usize), Error> {
    let options = options(data, source.state.options.semantic().max_references());
    let (snapshot, _report) =
        annotation_author_codec::decode_annotation_author_with_report(data, options)
            .map_err(|error| map_error(error, path))?;

    let mut retained = 0usize;
    let display_name = snapshot
        .name()
        .map(|value| copy_text(value, max_text, &mut retained, path))
        .transpose()?;
    let public_id = snapshot
        .public_id()
        .map(|value| copy_text(value, max_text, &mut retained, path))
        .transpose()?;
    let ids = source
        .state
        .comment_author_ids
        .get_or_init(|| registered_authors(source).unwrap_or_default());
    let identity = AuthorId::new(identifier)
        .filter(|_| ids.binary_search(&identifier).is_ok())
        .map(AuthorIdentity);
    let author = AuthorDetails {
        display_name,
        public_id,
        identity,
        color: snapshot.color().and_then(rgb),
    };
    Ok((CommentAuthor(Arc::new(author)), retained))
}

// CommentStorageArchive has no attachment field. A single-message storage
// declares resource IDs in its message header and may mirror them per field.
pub(super) fn attachments(
    source: &Package,
    component: usize,
    object: usize,
    path: Path,
) -> Result<Option<Arc<[Attachment]>>, Error> {
    let Some(info) = source
        .state
        .components
        .catalog()
        .get_index(component)
        .and_then(|c| c.archive().objects.get(object))
        .and_then(|o| o.archive_info.message_infos.first())
        .filter(|info| info.type_ == super::COMMENT_STORAGE_MESSAGE_TYPE)
    else {
        return Ok(None);
    };
    let mut ids = Vec::new();
    for &id in info
        .data_references
        .iter()
        .chain(info.field_infos.iter().flat_map(|f| &f.data_references))
    {
        if id != 0 {
            ids.try_reserve(1)
                .map_err(|_| Error::Allocation { amount: 1, path })?;
            ids.push(Attachment(id));
        }
    }
    ids.sort_unstable_by_key(|attachment| attachment.0);
    ids.dedup();
    Ok((!ids.is_empty()).then(|| ids.into()))
}

fn copy_text(
    value: &str,
    maximum: usize,
    retained: &mut usize,
    path: Path,
) -> Result<Box<str>, Error> {
    let next = retained.checked_add(value.len()).ok_or(Error::Limit {
        kind: LimitKind::TextBytes,
        observed: usize::MAX,
        maximum,
        path,
    })?;
    if next > maximum {
        return Err(Error::Limit {
            kind: LimitKind::TextBytes,
            observed: next,
            maximum,
            path,
        });
    }
    let mut copied = String::new();
    copied
        .try_reserve_exact(value.len())
        .map_err(|_| Error::Allocation {
            amount: value.len(),
            path,
        })?;
    copied.push_str(value);
    *retained = next;
    Ok(copied.into_boxed_str())
}

fn map_error(error: annotation_author_codec::DecodeError, path: Path) -> Error {
    let Some(limit) = error.resource_limit() else {
        return Error::InvalidSource { path };
    };
    match limit {
        annotation_author_codec::DecodeLimit::Bytes { observed, maximum } => Error::Limit {
            kind: LimitKind::WireBytes,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::OutputBytes { observed, maximum }
        | annotation_author_codec::DecodeLimit::Retained { observed, maximum } => Error::Limit {
            kind: LimitKind::OutputBytes,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::Fields { observed, maximum } => Error::Limit {
            kind: LimitKind::WireFields,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::Work { observed, maximum }
        | annotation_author_codec::DecodeLimit::Scratch { observed, maximum } => Error::Limit {
            kind: LimitKind::WireWork,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::Nesting { observed, maximum } => Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize::try_from(observed).unwrap_or(usize::MAX),
            maximum: usize::try_from(maximum).unwrap_or(usize::MAX),
            path,
        },
        annotation_author_codec::DecodeLimit::References { observed, maximum } => Error::Limit {
            kind: LimitKind::References,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::Text { observed, maximum } => Error::Limit {
            kind: LimitKind::TextBytes,
            observed,
            maximum,
            path,
        },
        annotation_author_codec::DecodeLimit::Allocations { observed, .. } => Error::Allocation {
            amount: observed,
            path,
        },
        _ => Error::InvalidSource { path },
    }
}
