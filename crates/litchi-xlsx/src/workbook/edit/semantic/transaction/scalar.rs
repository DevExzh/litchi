//! Sparse scalar replacements in independently addressed, compact rows.

use super::{
    Action, Address, BTreeMap, Change, Content, MAX_VALIDATED_STORE_HANDOFF_BYTES, PartChange,
    Payload, State, Workbook, Worksheet, WorksheetKind, allocation, invalid, raw,
};
use crate::Result;
use crate::raw::worksheet::scalar::{RowIndex, RowReplacement};
use crate::workbook::model::SheetData;
use std::sync::Arc;

pub(super) struct Replacement {
    pub(super) part: PartChange,
    pub(super) changes: Vec<Change>,
    pub(super) recalculate: bool,
    pub(super) before_references: usize,
    pub(super) index: RowIndex,
}

pub(super) fn replace(
    base: &Workbook,
    data: &Arc<SheetData>,
    cells: &BTreeMap<Address, Action>,
    strings: &super::super::super::strings::SharedStrings<'_>,
) -> Result<Option<Replacement>> {
    // Dense edits amortize the ordinary whole-part readback.
    if cells.is_empty()
        || cells.len() > 256
        || data.kind != WorksheetKind::Worksheet
        || !cells.values().all(|action| {
            matches!(
                action,
                Action::Update {
                    payload: Some(Payload::Set(Content::Value(_)) | Payload::SharedString { .. }),
                    style: None
                }
            )
        })
    {
        return Ok(None);
    }
    let before = base.inner.package.get_part(&data.part_uri)?.blob_arc();
    if before.len() < 16 * 1024 {
        return Ok(None);
    }
    let sheet = Worksheet {
        owner: Arc::clone(&base.inner),
        data: Arc::clone(data),
        policy: None,
    };
    let Some((&first, _)) = cells.first_key_value() else {
        return Ok(None);
    };
    let mut row = None;
    let store = if cells.len() == 1 {
        sheet.store_for_edit(first, &mut row)?
    } else {
        sheet.store()?
    };
    if cells.keys().any(|address| store.entry(*address).is_none()) {
        return Ok(None);
    }
    let Some(index) = data.scalar_index(&before, &base.inner) else {
        return Ok(None);
    };

    let before_references = index.shared_references;
    let mut replacements = Vec::new();
    let mut changes = Vec::new();
    let mut recalculate = false;
    let (prefix, body, suffix) = index.publication_bounds(&before);
    let mut length = prefix.len() + body.len() + suffix.len();
    let mut pending = cells.iter().peekable();
    while let Some((&at, _)) = pending.peek().copied() {
        let Some(span) = index.range(at.row()) else {
            return Ok(None);
        };
        if span.len() > MAX_VALIDATED_STORE_HANDOFF_BYTES {
            return Ok(None);
        }
        let mut actions = BTreeMap::new();
        while let Some((&at, action)) = pending.next_if(|(address, _)| address.row() == at.row()) {
            actions.insert(at, action.clone());
        }
        // The fragment has the source row's namespace and exact bytes. Use
        // the ordinary writer and independently read the published row back.
        let document = index.fragment(&before[span.clone()]);
        let rewritten = raw::worksheet::edit::rewrite(&document, &data.name, actions.clone())?;
        let compact = raw::compact::changed_worksheet(&rewritten, "compact changed worksheet row")?;
        let (document, _) = compact.into_bytes_and_web()?;
        let Some(row) = index.row_bytes(&document) else {
            return Ok(None);
        };
        let Some(events) = index.replacement_events(row, at.row()) else {
            return Ok(None);
        };
        let parsed = raw::worksheet::parse_refusing_repairs(&document, || strings.strings())?;
        let mut shared_delta = 0;
        for (address, action) in &actions {
            let original = State::read(store.entry(*address), base);
            let expected = State::after(store.entry(*address), action, base);
            if State::read(parsed.entry(*address), base) != expected {
                return Err(invalid(format!(
                    "worksheet edit verification failed at {}!{address}",
                    data.name
                )));
            }
            shared_delta += isize::from(
                parsed
                    .entry(*address)
                    .is_some_and(|cell| cell.shared_string.is_some()),
            ) - isize::from(
                store
                    .entry(*address)
                    .is_some_and(|cell| cell.shared_string.is_some()),
            );
            recalculate |=
                State::calculation_content(&original) != State::calculation_content(&expected);
            changes.push(Change::Cell {
                sheet: data.name.as_str().into(),
                address: *address,
                before: original,
                after: expected,
            });
        }
        length = length - span.len() + row.len();
        replacements.push(RowReplacement {
            span,
            shared_delta,
            bytes: row.to_vec(),
            events,
        });
    }
    if length > raw::web::MAX_XML_BYTES {
        return Ok(None);
    }
    let Some(index) = index.replaced(&replacements) else {
        return Ok(None);
    };
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|source| allocation("edited worksheet", source))?;
    bytes.extend_from_slice(prefix);
    let mut copied = body.start;
    for replacement in replacements {
        let span = replacement.span;
        bytes.extend_from_slice(&before[copied..span.start]);
        bytes.extend_from_slice(&replacement.bytes);
        copied = span.end;
    }
    bytes.extend_from_slice(&before[copied..body.end]);
    bytes.extend_from_slice(suffix);
    Ok(Some(Replacement {
        part: PartChange {
            uri: data.part_uri.clone(),
            before,
            after: Arc::new(bytes),
            before_source: None,
            after_source: None,
        },
        changes,
        before_references,
        recalculate,
        index,
    }))
}
