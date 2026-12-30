//! Resolve DOC move destinations against the original body.

use super::{
    Code, Error, FileFormat, Item, LimitKind, Node, Result, SemanticLimits, limit, rows,
    unsupported,
};
use crate::Placement;
use crate::format::doc::{Nav, WriteCommit};
use litchi_core::Position;

fn ordinal(node: &Node<'_>) -> Result<usize> {
    node.own_position()
        .map(Position::get)
        .ok_or_else(|| unsupported("missing DOC table or row position"))
}

fn owner(node: &Node<'_>) -> Result<litchi_doc::Table> {
    if !matches!(node.item(), Item::Row(_)) {
        return Err(unsupported("choose a DOC row as the anchor"));
    }
    node.row_owner()?
        .ok_or_else(|| unsupported("select a row in a DOC body table"))
}

fn same_table(source: &Node<'_>, target: &litchi_doc::Table) -> Result<bool> {
    let Item::Row(row) = source.item() else {
        return Err(unsupported("select a DOC row"));
    };
    if target
        .cp_range()
        .zip(row.cp_range())
        .is_some_and(|(t, r)| t.encloses(r))
    {
        return Ok(true);
    }
    if super::cells::columns(target.iter_rows().as_slice())?
        != super::cells::columns(owner(source)?.iter_rows().as_slice())?
    {
        return Err(
            unsupported("DOC rows in different tables must have matching cell counts")
                .with_suggestion("choose a table with the same number of columns"),
        );
    }
    Ok(false)
}

pub(in crate::format::doc) fn move_row(
    node: &Node<'_>,
    placement: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let doc = node.doc;
    let nav = Nav::new(doc);
    let Item::Row(row) = node.item() else {
        return Err(unsupported("select a DOC row"));
    };
    let from = ordinal(node)?;
    let parent;
    let owned;
    // An anchor refers to the original row. A numeric index refers to
    // the remaining rows once the source has been detached.
    let (table, numbered, anchor) = match placement {
        Placement::Before(path) | Placement::After(path) => {
            let target = crate::path::resolve::get(&nav, path)?;
            owned = owner(&target)?;
            (
                &owned,
                None,
                Some(ordinal(&target)? + usize::from(matches!(placement, Placement::After(_)))),
            )
        },
        Placement::Into(path, position) => {
            parent = crate::path::resolve::get(&nav, path)?;
            let Item::Table(table) = parent.item() else {
                return Err(unsupported("move a DOC row into a body table"));
            };
            (table.as_ref(), *position, None)
        },
        _ => {
            owned = owner(node)?;
            let position = match placement {
                Placement::Start => Some(Position::new(0)),
                Placement::Position(p) => Some(*p),
                _ => None,
            };
            (&owned, position, None)
        },
    };
    let count = table.row_count()?;
    let local = same_table(node, table)?;
    let last = count.saturating_sub(usize::from(local));
    let gap = match (anchor, numbered) {
        (Some(i), _) => i,
        (_, None) => count,
        (_, Some(p)) if p.get() <= last => p.get() + usize::from(local && from < p.get()),
        _ => {
            return Err(Error::new(
                Code::OutOfRange,
                format!("DOC row index must be in the range 0 to {last}"),
            )
            .with_format(FileFormat::Doc));
        },
    };
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.move_table_row(row, table, Position::new(gap))
        .map_err(rows::failure)?;
    doc.publish(edit, 1, limits)
}

pub(in crate::format::doc) fn swap(
    first: &Node<'_>,
    second: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    limit(LimitKind::Operations, 2, limits.max_operations())?;
    let mut edit = first.doc.native_edit(limits)?;
    match (first.item(), second.item()) {
        (Item::Row(a), Item::Row(b)) => {
            same_table(first, &owner(second)?)?;
            edit.swap_table_rows(a, b)
        },
        (Item::Table(a), Item::Table(b)) => edit.swap_tables(a, b),
        _ => return Err(unsupported("select two DOC rows or two DOC tables to swap")),
    }
    .map_err(rows::failure)?;
    first.doc.publish(edit, 2, limits)
}

pub(in crate::format::doc) fn move_table(
    node: &Node<'_>,
    placement: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    use litchi_doc::StoryBlockKind as Block;
    let doc = node.doc;
    let Item::Table(table) = node.item() else {
        return Err(unsupported("select a DOC table"));
    };
    let nav = Nav::new(doc);
    let blocks = doc.reader()?.body_blocks()?;
    let position = |n: &Node<'_>| {
        let kind = match n.item() {
            Item::Table(_) => Block::Table,
            Item::BodyParagraph { .. } => Block::Paragraph,
            _ => {
                return Err(unsupported(
                    "choose a DOC body paragraph or table as the anchor",
                ));
            },
        };
        blocks
            .get_kind(kind, Position::new(ordinal(n)?))
            .map(|b| b.position())
            .ok_or_else(|| unsupported("missing DOC body block"))
    };
    let from = position(node)?;
    let numbered = |i: usize| i.saturating_add(usize::from(i > from));
    let gap = match placement {
        Placement::Start => 0,
        Placement::End => blocks.len(),
        Placement::Position(p) => numbered(p.get()),
        Placement::Before(path) | Placement::After(path) => {
            position(&crate::path::resolve::get(&nav, path)?)?
                + usize::from(matches!(placement, Placement::After(_)))
        },
        Placement::Into(path, index) => {
            if crate::path::resolve::get(&nav, path)?.element_kind() != super::Kind::Body {
                return Err(unsupported("move a DOC table within the body"));
            }
            index.map_or(blocks.len(), |i| numbered(i.get()))
        },
    };
    if gap > blocks.len() {
        return Err(Error::new(
            Code::OutOfRange,
            format!(
                "DOC table index must be in the range 0 to {}",
                blocks.len().saturating_sub(1)
            ),
        )
        .with_format(FileFormat::Doc));
    }
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.move_table(table, blocks.get(Position::new(gap)).as_ref())
        .map_err(rows::failure)?;
    doc.publish(edit, 1, limits)
}
