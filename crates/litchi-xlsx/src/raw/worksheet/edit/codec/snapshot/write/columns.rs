//! Column interval snapshot writer.

use std::collections::{BTreeMap, btree_map};
use std::iter::Peekable;

use litchi_sheet::Column;

use super::super::super::wire::{sibling_name, write_close, write_tag};
use super::super::model::{ColumnSlot, ColumnsSlot, Tag};
use crate::column::Assignments;
use crate::error::{ColumnEditBlock, Error, Result, invalid};
use crate::outline::Outline;
use crate::raw::worksheet::edit::model::{ColumnAction, StyleEffect, WidthEffect};

#[derive(Debug, Clone, Copy)]
enum ColumnPiece {
    Keep(Column, Column),
    Edit(Column, Column, ColumnAction),
}

pub(crate) fn write_columns(
    output: &mut Vec<u8>,
    source: &[u8],
    stored: &ColumnsSlot,
    actions: BTreeMap<Column, ColumnAction>,
    sheet: &str,
) -> Result<()> {
    if stored.empty {
        return Err(invalid("worksheet cols contains no col during edit"));
    }
    // Use the reader's last-record-wins intervals. A later column may
    // cover only the middle of an earlier one.
    let mut owners = Assignments::new();
    for (index, column) in stored.columns.iter().enumerate() {
        owners.assign(column.first, column.last, index)?;
    }
    let blocked = |column| Error::ColumnEditBlocked {
        sheet: sheet.to_owned(),
        column,
        reason: ColumnEditBlock::MarkupCompatibility,
    };
    for (index, slot) in stored.columns.iter().enumerate() {
        if slot.payload && owners.get(slot.first) != Some(index) {
            return Err(blocked(slot.first));
        }
    }
    let ranges = owners.into_ranges()?;
    let mut pending = actions.into_iter().peekable();
    let tag = column_tag(&stored.tag.name);
    output.extend_from_slice(&source[stored.span.start..stored.tag_end]);
    let mut cursor = stored.tag_end;
    // Carry bytes between the original records through exactly once, even
    // when resolving overlaps removes a record or creates more spans.
    for i in 0..ranges.len().max(stored.columns.len()) {
        if let Some(slot) = stored.columns.get(i) {
            output.extend_from_slice(&source[cursor..slot.span.start]);
            cursor = slot.span.end;
        }
        let Some(range) = ranges.get(i) else { continue };
        let slot = &stored.columns[range.value];
        let first = range.first;
        let last = range.last;
        if let Some(column) = write_column_actions(output, &tag, &mut pending, first.get())
            && stored.payload
        {
            return Err(blocked(column));
        }
        let whole = first == slot.first && last == slot.last;
        if whole && pending.peek().is_none_or(|(col, _)| *col > last) {
            output.extend_from_slice(&source[slot.span.start..slot.span.end]);
            continue;
        }
        let mut next = Some(first);
        while let Some((col, action)) = pending.next_if(|(col, _)| *col <= last) {
            let end = run_end(&mut pending, col, action, last.get() + 1);
            if slot.payload && (!whole || col != first || end != last) {
                return Err(blocked(col));
            }
            if let Some(start) = next
                && start < col
            {
                write_column_piece(
                    output,
                    source,
                    slot,
                    ColumnPiece::Keep(start, Column::new(col.get() - 1)?),
                );
            }
            write_column_piece(output, source, slot, ColumnPiece::Edit(col, end, action));
            next = end.next();
        }
        if let Some(start) = next
            && start <= last
        {
            if slot.payload {
                return Err(blocked(first));
            }
            write_column_piece(output, source, slot, ColumnPiece::Keep(start, last));
        }
    }
    output.extend_from_slice(&source[cursor..stored.close_start]);
    if let Some(column) = write_column_actions(output, &tag, &mut pending, u32::MAX)
        && stored.payload
    {
        return Err(blocked(column));
    }
    output.extend_from_slice(&source[stored.close_start..stored.span.end]);
    Ok(())
}

type Actions = Peekable<btree_map::IntoIter<Column, ColumnAction>>;

fn run_end(actions: &mut Actions, mut end: Column, action: ColumnAction, limit: u32) -> Column {
    if action.separate {
        return end;
    }
    while let Some((next, _)) =
        actions.next_if(|&(c, a)| c.get() < limit && end.next() == Some(c) && a == action)
    {
        end = next;
    }
    end
}

fn write_column_piece(
    output: &mut Vec<u8>,
    source: &[u8],
    stored: &ColumnSlot,
    piece: ColumnPiece,
) {
    let (first, last, action) = match piece {
        ColumnPiece::Keep(first, last) => (first, last, None),
        ColumnPiece::Edit(first, last, action) => (first, last, Some(action)),
    };
    let mut removed = vec!["min", "max"];
    let mut appended = vec![
        ("min", (first.get() + 1).to_string()),
        ("max", (last.get() + 1).to_string()),
    ];
    if let Some(action) = action {
        column_effect_attributes(action, &mut removed, &mut appended);
    }
    write_tag(output, &stored.tag, stored.empty, &removed, &appended);
    if !stored.empty {
        output.extend_from_slice(&source[stored.tag_end..stored.close_start]);
        write_close(output, &stored.tag.name);
    }
}

pub(crate) fn write_new_columns(
    output: &mut Vec<u8>,
    sheet_data_name: &str,
    actions: BTreeMap<Column, ColumnAction>,
) {
    if !actions.values().any(|action| action.materializes()) {
        return;
    }
    let name = sibling_name(sheet_data_name, "cols");
    let tag = Tag {
        name: name.clone().into_boxed_str(),
        attributes: Box::new([]),
    };
    write_tag(output, &tag, false, &[], &[]);
    write_column_actions(
        output,
        &column_tag(&name),
        &mut actions.into_iter().peekable(),
        u32::MAX,
    );
    write_close(output, &name);
}

fn column_tag(columns_name: &str) -> Tag {
    Tag {
        name: sibling_name(columns_name, "col").into_boxed_str(),
        attributes: Box::new([]),
    }
}

/// Write the requested columns in the gap before the next stored range.
fn write_column_actions(
    output: &mut Vec<u8>,
    tag: &Tag,
    actions: &mut Actions,
    limit: u32,
) -> Option<Column> {
    let mut added = None;
    while let Some((first, action)) = actions.next_if(|(c, _)| c.get() < limit) {
        if action.materializes() {
            added.get_or_insert(first);
            let last = run_end(actions, first, action, limit);
            write_new_column(output, tag, first, last, action);
        }
    }
    added
}

fn write_new_column(
    output: &mut Vec<u8>,
    tag: &Tag,
    first: Column,
    last: Column,
    action: ColumnAction,
) {
    let mut removed = Vec::new();
    let mut appended = vec![
        ("min", (first.get() + 1).to_string()),
        ("max", (last.get() + 1).to_string()),
    ];
    column_effect_attributes(action, &mut removed, &mut appended);
    write_tag(output, tag, true, &removed, &appended);
}

fn column_effect_attributes(
    action: ColumnAction,
    removed: &mut Vec<&'static str>,
    appended: &mut Vec<(&'static str, String)>,
) {
    if let Some(hidden) = action.hidden {
        removed.push("hidden");
        if hidden {
            appended.push(("hidden", "1".to_owned()));
        }
    }
    if let Some(width) = action.width {
        removed.extend(["width", "customWidth"]);
        match width {
            WidthEffect::Set(width) => {
                appended.push(("width", width.get().to_string()));
                appended.push(("customWidth", "1".to_owned()));
            },
            WidthEffect::Default(width) => appended.push(("width", width.get().to_string())),
            WidthEffect::Reset => {},
        }
    }
    if let Some(style) = action.style {
        removed.push("style");
        if let StyleEffect::Set(key) = style {
            appended.push(("style", key.to_string()));
        }
    }
    if let Some(best_fit) = action.best_fit {
        removed.push("bestFit");
        if best_fit {
            appended.push(("bestFit", "1".to_owned()));
        }
    }
    if let Some(outline) = action.outline {
        removed.push("outlineLevel");
        if outline != Outline::NONE {
            appended.push(("outlineLevel", outline.get().to_string()));
        }
    }
    if let Some(collapsed) = action.collapsed {
        removed.push("collapsed");
        if collapsed {
            appended.push(("collapsed", "1".to_owned()));
        }
    }
    if let Some(phonetic) = action.phonetic {
        removed.push("phonetic");
        if phonetic {
            appended.push(("phonetic", "1".to_owned()));
        }
    }
}
