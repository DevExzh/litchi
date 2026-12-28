//! Read a selected table cell's thread and plan direct reply edits.
//! The caller resolves the tile, list object and source comment.

use litchi_iwa_common::{
    WireLimits, decode_varint_from_bytes,
    table::read::{Comment, CommentReply},
    wire::{WireFieldView, WireView},
};
use litchi_iwa_core::{ArchiveObject, RawMessage};

use super::{
    COMMENT_LIST_TYPE, Fault as NativeFault, LimitKind, ReplyOperation,
    TABLE_DATA_LIST_MESSAGE_TYPE, TABLE_ENTRY_KEY_FIELD, TABLE_ENTRY_REFCOUNT_FIELD,
    TABLE_ENTRY_STORAGE_FIELD, TABLE_LIST_ENTRY_FIELD, TABLE_LIST_TYPE_FIELD,
    TABLE_REFERENCE_IDENTIFIER_FIELD, TABLE_TILE_ROW_CELL_COUNT_FIELD,
    TABLE_TILE_ROW_CELL_OFFSETS_FIELD, TABLE_TILE_ROW_CELL_STORAGE_FIELD,
    TABLE_TILE_ROW_WIDE_OFFSETS_FIELD,
};

/// The two kinds of object referenced by a comment storage payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CommentTarget {
    Author,
    Reply,
}

/// A semantic author or reply must have exactly one message of its own type.
#[must_use]
pub fn comment_target(messages: &[RawMessage]) -> Option<CommentTarget> {
    let [message] = messages else { return None };
    match message.type_ {
        super::ANNOTATION_AUTHOR_MESSAGE_TYPE => Some(CommentTarget::Author),
        super::COMMENT_STORAGE_MESSAGE_TYPE => Some(CommentTarget::Reply),
        _ => None,
    }
}

/// Only local references resolve against the package's object identifiers.
#[must_use]
pub fn local_reference(reference: super::comment_codec::ReferenceSnapshot) -> bool {
    reference.deprecated_is_external() != Some(true)
        && reference.deprecated_type().unwrap_or(0) == 0
}

/// The read limits for one native comment, including its direct reply links.
#[must_use]
pub fn storage_options(
    bytes: usize,
    references: usize,
    text: usize,
) -> super::comment_codec::DecodeOptions {
    super::comment_codec::DecodeOptions::new(
        bytes.clamp(1, WireLimits::MAX_INPUT_BYTES),
        bytes.clamp(1, WireLimits::MAX_FIELDS),
        bytes
            .saturating_mul(16)
            .clamp(1, WireLimits::MAX_REWRITE_WORK),
        64,
        references.max(1),
        text.max(1),
    )
}

/// A source selection failure or a missing reply target.
#[doc(hidden)]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Fault {
    Native(NativeFault),
    CommentNotFound,
    ReplyNotFound { index: usize },
}

// Input limits inside a row or list describe wire bytes, not the whole package.
fn wire_fault(fault: NativeFault) -> Fault {
    Fault::Native(match fault {
        NativeFault::Limit {
            kind: LimitKind::InputBytes,
            observed,
            maximum,
        } => NativeFault::Limit {
            kind: LimitKind::WireBytes,
            observed,
            maximum,
        },
        other => other,
    })
}

fn parse(source: &[u8]) -> Result<WireView<'_>, Fault> {
    WireView::parse(source, WireLimits::DEFAULT)
        .map_err(|error| wire_fault(super::map_wire_error(error)))
}

/// A host edit on the selected root or one direct reply.
#[doc(hidden)]
#[derive(Debug, Clone)]
pub enum Operation {
    Set(Box<str>),
    Clear,
    AddReply(Box<str>),
    SetReply { index: usize, text: Box<str> },
    RemoveReply { index: usize },
}

/// Plan the native reply edit and expected readback, retaining metadata on replacement.
#[doc(hidden)]
pub fn plan_reply(
    before: Option<&Comment>,
    operation: &Operation,
) -> Result<(ReplyOperation, Comment), Fault> {
    let comment = before.ok_or(Fault::CommentNotFound)?;
    let source = comment.replies().unwrap_or(&[]);
    let mut replies = Vec::new();
    replies
        .try_reserve_exact(source.len().saturating_add(1))
        .map_err(|_| {
            Fault::Native(NativeFault::Allocation {
                amount: source.len().saturating_add(1),
            })
        })?;
    replies.extend(source.iter().cloned());
    let reply_operation = match operation {
        Operation::AddReply(text) => {
            replies.push(CommentReply::new(text.as_ref()));
            ReplyOperation::Append(text.clone())
        },
        Operation::SetReply { index, text } => {
            let reply = replies
                .get_mut(*index)
                .ok_or(Fault::ReplyNotFound { index: *index })?;
            *reply = CommentReply::with_metadata(
                text.as_ref(),
                reply.timestamp(),
                reply.author().cloned(),
            );
            ReplyOperation::Replace {
                index: *index,
                text: text.clone(),
            }
        },
        Operation::RemoveReply { index } => {
            if *index >= replies.len() {
                return Err(Fault::ReplyNotFound { index: *index });
            }
            replies.remove(*index);
            ReplyOperation::Remove { index: *index }
        },
        Operation::Set(_) | Operation::Clear => {
            return Err(Fault::Native(NativeFault::Verification));
        },
    };
    Ok((
        reply_operation,
        Comment::with_replies(
            comment.text(),
            comment.timestamp(),
            comment.author().cloned(),
            replies,
        ),
    ))
}

/// Compare text and every metadata value supplied by the expected thread.
#[doc(hidden)]
#[must_use]
pub fn snapshot_matches(actual: Option<&Comment>, expected: Option<&Comment>) -> bool {
    match (actual, expected) {
        (None, None) => true,
        (Some(actual), Some(expected)) => {
            actual.text() == expected.text()
                && expected
                    .timestamp()
                    .is_none_or(|timestamp| actual.timestamp() == Some(timestamp))
                && expected
                    .author()
                    .is_none_or(|author| actual.author() == Some(author))
                && expected.replies().is_none_or(|expected_replies| {
                    actual.replies().is_some_and(|actual_replies| {
                        actual_replies.len() == expected_replies.len()
                            && actual_replies.iter().zip(expected_replies).all(
                                |(actual, expected)| {
                                    actual.text() == expected.text()
                                        && expected.timestamp().is_none_or(|timestamp| {
                                            actual.timestamp() == Some(timestamp)
                                        })
                                        && expected
                                            .author()
                                            .is_none_or(|author| actual.author() == Some(author))
                                },
                            )
                    })
                })
        },
        _ => false,
    }
}

/// Read the selected column’s comment key from one tile row.
#[doc(hidden)]
pub fn read_tile_row_comment_key(
    source: &[u8],
    column: u32,
    table_columns: u32,
) -> Result<Option<u32>, Fault> {
    let view = parse(source)?;
    let storage = unique_length(&view, TABLE_TILE_ROW_CELL_STORAGE_FIELD)?;
    let offsets = unique_length(&view, TABLE_TILE_ROW_CELL_OFFSETS_FIELD)?;
    let cell_count = usize::try_from(unique_varint(&view, TABLE_TILE_ROW_CELL_COUNT_FIELD)?)
        .map_err(|_| Fault::Native(NativeFault::Invalid))?;
    let wide = view
        .fields()
        .filter(|field| field.number() == TABLE_TILE_ROW_WIDE_OFFSETS_FIELD)
        .map(|field| unique_field_varint(field))
        .collect::<Result<Vec<_>, _>>()?;
    if wide.len() > 1 {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    let unit = if wide.first().copied().unwrap_or(0) != 0 {
        4
    } else {
        1
    };
    let column = usize::try_from(column).map_err(|_| Fault::Native(NativeFault::Invalid))?;
    let table_columns =
        usize::try_from(table_columns).map_err(|_| Fault::Native(NativeFault::Invalid))?;
    if !offsets.payload().len().is_multiple_of(2) || column >= table_columns {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    let offset_count = offsets.payload().len() / 2;
    if offset_count > WireLimits::MAX_FIELDS {
        return Err(Fault::Native(NativeFault::Limit {
            kind: LimitKind::WireFields,
            observed: offset_count as u64,
            maximum: WireLimits::MAX_FIELDS as u64,
        }));
    }
    let mut starts = Vec::new();
    starts.try_reserve_exact(offset_count).map_err(|_| {
        Fault::Native(NativeFault::Allocation {
            amount: offset_count,
        })
    })?;
    for chunk in offsets.payload().chunks_exact(2) {
        let value = u16::from_le_bytes([chunk[0], chunk[1]]);
        starts.push(if value == u16::MAX {
            None
        } else {
            Some(
                usize::from(value)
                    .checked_mul(unit)
                    .ok_or(Fault::Native(NativeFault::Invalid))?,
            )
        });
    }
    if starts
        .iter()
        .enumerate()
        .any(|(index, start)| index >= table_columns && start.is_some())
        || starts.iter().flatten().count() != cell_count
    {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    let Some(start) = starts.get(column).copied().flatten() else {
        return Ok(None);
    };
    let end = starts
        .iter()
        .skip(column + 1)
        .flatten()
        .next()
        .copied()
        .unwrap_or(storage.payload().len());
    if start >= end || end > storage.payload().len() {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    let cell = litchi_numbers_wire::BncCell::parse(
        &storage.payload()[start..end],
        &litchi_numbers_wire::Limits::DEFAULT,
    )
    .map_err(|error| wire_fault(super::map_bnc_error(error)))?;
    Ok(cell.comment_identifier())
}

/// Resolve one comment key in the selected list object.
#[doc(hidden)]
pub fn read_list_entry(object: &ArchiveObject, key: u32) -> Result<u64, Fault> {
    let messages = object
        .messages
        .iter()
        .filter(|message| message.type_ == TABLE_DATA_LIST_MESSAGE_TYPE)
        .collect::<Vec<_>>();
    if messages.len() != 1 {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    let view = parse(&messages[0].data)?;
    let list_type = unique_varint(&view, TABLE_LIST_TYPE_FIELD)?;
    if list_type != COMMENT_LIST_TYPE {
        return Err(Fault::Native(NativeFault::Dependency));
    }
    let mut result = None;
    for field in view
        .fields()
        .filter(|field| field.number() == TABLE_LIST_ENTRY_FIELD)
    {
        let entry = parse(field.payload())?;
        if entry.fields().any(|entry_field| {
            !matches!(
                entry_field.number(),
                TABLE_ENTRY_KEY_FIELD | TABLE_ENTRY_REFCOUNT_FIELD | TABLE_ENTRY_STORAGE_FIELD
            )
        }) {
            return Err(Fault::Native(NativeFault::Dependency));
        }
        let entry_key = u32::try_from(unique_varint(&entry, TABLE_ENTRY_KEY_FIELD)?)
            .map_err(|_| Fault::Native(NativeFault::Invalid))?;
        if entry_key != key {
            continue;
        }
        if result.is_some() {
            return Err(Fault::Native(NativeFault::Invalid));
        }
        let reference_count = unique_varint(&entry, TABLE_ENTRY_REFCOUNT_FIELD)?;
        if reference_count == 0 {
            return Err(Fault::Native(NativeFault::Invalid));
        }
        let reference = unique_length(&entry, TABLE_ENTRY_STORAGE_FIELD)?;
        result = Some(unique_varint(
            &parse(reference.payload())?,
            TABLE_REFERENCE_IDENTIFIER_FIELD,
        )?);
    }
    let result = result.ok_or(Fault::Native(NativeFault::Invalid))?;
    if result == 0 {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    Ok(result)
}

fn unique_length<'a>(view: &WireView<'a>, number: u32) -> Result<WireFieldView<'a>, Fault> {
    let mut found = None;
    for field in view.fields().filter(|field| field.number() == number) {
        if field.wire_type() != 2 || found.replace(field).is_some() {
            return Err(Fault::Native(NativeFault::Invalid));
        }
    }
    found.ok_or(Fault::Native(NativeFault::Invalid))
}

/// Read exactly one varint field from a row or list.
#[doc(hidden)]
pub fn unique_varint(view: &WireView<'_>, number: u32) -> Result<u64, Fault> {
    let mut found = None;
    for field in view.fields().filter(|field| field.number() == number) {
        if field.wire_type() != 0 || found.is_some() {
            return Err(Fault::Native(NativeFault::Invalid));
        }
        found = Some(unique_field_varint(field)?);
    }
    found.ok_or(Fault::Native(NativeFault::Invalid))
}

fn unique_field_varint(field: WireFieldView<'_>) -> Result<u64, Fault> {
    let (value, used) = decode_varint_from_bytes(field.payload())
        .map_err(|_| Fault::Native(NativeFault::Invalid))?;
    if used != field.payload().len() {
        return Err(Fault::Native(NativeFault::Invalid));
    }
    Ok(value)
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_iwa_core::RawMessage;

    #[test]
    fn reply_plan_requires_root_and_existing_ordinal() {
        let operation = Operation::RemoveReply { index: 1 };
        assert_eq!(plan_reply(None, &operation), Err(Fault::CommentNotFound));
        let root = Comment::new("root");
        assert_eq!(
            plan_reply(Some(&root), &operation),
            Err(Fault::ReplyNotFound { index: 1 })
        );
    }

    #[test]
    fn snapshot_rejects_unexpected_reply_text() {
        let thread =
            |text| Comment::with_replies("root", None, None, vec![CommentReply::new(text)]);
        assert!(!snapshot_matches(Some(&thread("a")), Some(&thread("b"))));
        assert!(snapshot_matches(
            Some(&thread("a")),
            Some(&Comment::new("root"))
        ));
    }

    #[test]
    fn tile_rejects_partial_offset() {
        let row = [0x10, 0, 0x32, 0, 0x3a, 1, 0xff];
        assert_eq!(
            read_tile_row_comment_key(&row, 0, 1),
            Err(Fault::Native(NativeFault::Invalid))
        );
    }

    #[test]
    fn list_rejects_unsupported_type_before_missing_key() {
        let list = ArchiveObject::new(
            1,
            vec![RawMessage {
                type_: TABLE_DATA_LIST_MESSAGE_TYPE,
                data: vec![8, 1],
            }],
            Default::default(),
        )
        .unwrap();
        assert_eq!(
            read_list_entry(&list, 0),
            Err(Fault::Native(NativeFault::Dependency))
        );
    }

    #[test]
    fn nested_input_limit_counts_wire_bytes() {
        let limit = |kind| NativeFault::Limit {
            kind,
            observed: 9,
            maximum: 8,
        };
        assert_eq!(
            wire_fault(limit(LimitKind::InputBytes)),
            Fault::Native(limit(LimitKind::WireBytes))
        );
        assert_eq!(
            wire_fault(limit(LimitKind::PayloadBytes)),
            Fault::Native(limit(LimitKind::PayloadBytes))
        );
    }

    #[test]
    fn duplicate_varints_are_invalid() {
        let view = parse(&[8, 1, 8, 1]).unwrap();
        assert_eq!(
            unique_varint(&view, 1),
            Err(Fault::Native(NativeFault::Invalid))
        );
    }
}
