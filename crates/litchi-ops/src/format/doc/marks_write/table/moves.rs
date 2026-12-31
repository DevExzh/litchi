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
    let doc = node.doc;
    let Item::Table(table) = node.item() else {
        return Err(unsupported("select a DOC table"));
    };
    let blocks = doc.reader()?.body_blocks()?;
    let from = block(&blocks, node)?.position();
    let gap = body_gap(doc, &blocks, placement, Some(from))?;
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.move_table_at_gap(
        table,
        blocks.get(Position::new(gap)).as_ref(),
        matches!(placement, Placement::After(_)),
    )
    .map_err(rows::failure)?;
    doc.publish(edit, 1, limits)
}

fn block(blocks: &litchi_doc::StoryBlocks<'_>, n: &Node<'_>) -> Result<litchi_doc::StoryBlock> {
    use litchi_doc::StoryBlockKind as Block;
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
        .ok_or_else(|| unsupported("missing DOC body block"))
}

fn body_gap(
    doc: &super::Doc,
    blocks: &litchi_doc::StoryBlocks<'_>,
    placement: &Placement<'_>,
    from: Option<usize>,
) -> Result<usize> {
    let nav = Nav::new(doc);
    let numbered = |i: usize| i.saturating_add(usize::from(from.is_some_and(|f| i > f)));
    let gap = match placement {
        Placement::Start => 0,
        Placement::End => blocks.len(),
        Placement::Position(p) => numbered(p.get()),
        Placement::Before(path) | Placement::After(path) => {
            block(blocks, &crate::path::resolve::get(&nav, path)?)?.position()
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
                blocks.len().saturating_sub(usize::from(from.is_some()))
            ),
        )
        .with_format(FileFormat::Doc));
    }

    Ok(gap)
}

pub(super) fn copy_body(
    parent: &Node<'_>,
    source: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, litchi_core::selector::Path<'static>)> {
    use litchi_core::selector::{Path, Predicate, Step};
    use litchi_doc::StoryBlockKind as Block;
    if parent.element_kind() != super::Kind::Body {
        return Err(unsupported(
            "copy a DOC paragraph or table directly under the body",
        ));
    }
    if let Some((key, _)) = node.props().iter().next() {
        return Err(super::edit::unsupported_property(
            key.as_str(),
            "set properties on the copied DOC block after adding it",
        ));
    }
    let doc = parent.doc;
    let blocks = doc.reader()?.body_blocks()?;
    let source = block(&blocks, source)?;
    let placement = node.placement().unwrap_or(&Placement::End);
    let gap = match (source.kind(), placement) {
        (Block::Paragraph, Placement::Position(p)) => {
            let count = blocks.count(Block::Paragraph);
            if p.get() > count {
                return Err(Error::new(
                    Code::OutOfRange,
                    format!("DOC paragraph index must be in the range 0 to {count}"),
                )
                .with_format(FileFormat::Doc));
            }

            blocks
                .get_kind(Block::Paragraph, *p)
                .map_or(blocks.len(), |b| b.position())
        },
        _ => body_gap(doc, &blocks, placement, None)?,
    };
    let kind = source.kind();
    let index = blocks.iter().take(gap).filter(|b| b.kind() == kind).count();
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.copy_body_block_at_gap(
        &source,
        blocks.get(Position::new(gap)).as_ref(),
        matches!(placement, Placement::After(_)),
    )
    .map_err(rows::failure)?;
    let commit = doc.publish(edit, 1, limits)?;
    if commit.after.reader()?.body_blocks()?.count(kind) != blocks.count(kind) + 1 {
        return Err(unsupported(
            "choose a DOC position that keeps the copy separate",
        ));
    }
    let name = if kind == Block::Table { "tbl" } else { "p" };
    let path = Path::from_steps([
        Step::new("body"),
        Step::new(name).with(Predicate::Index(Position::new(index))),
    ]);
    Ok((commit, path))
}
