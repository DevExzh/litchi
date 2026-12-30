//! Resolve a body slot once, while the anchor's side and kind are known.
//! Only the path returned to the caller uses a kind-relative index.
use super::super::{
    Kind,
    children::{Block, Body},
    node::Item,
};
use super::{
    Commit, Error, LimitKind, NewNode, Node, Path, PathArg, Placement, Position, Result, Rtf,
    SemanticLimits, bound, native_edit, paragraph_path, paragraph_position, publish_format,
    resolve_exact, table,
};
use crate::Code;
use litchi_rtf::edit::{BodyChange, TableTarget};

#[derive(Default)]
pub(super) struct Place {
    pub index: usize,
    pub paragraph: usize,
    pub table: usize,
    pub before_table: Option<usize>,
    after_table: bool,
}

fn matches(block: &Block<'_>, node: Node<'_>) -> bool {
    match block {
        Block::Paragraph(i, _) => {
            node.body_paragraph().is_some()
                && node.paragraph_position().is_some_and(|p| p.get() == *i)
                && node.element_kind() == Kind::Paragraph
        },
        Block::Table(i, _) => matches!(node.item, Item::Table { table, .. } if table == *i),
    }
}

fn index(file: &Rtf, node: Node<'_>) -> Result<usize> {
    if file.package().tables().is_empty() {
        return paragraph_position(node);
    }
    Body::visible(file)
        .position(|b| matches(&b, node))
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedType,
                "choose a paragraph or top-level table in the RTF body",
            )
        })
}

pub(super) fn place(file: &Rtf, at: Option<&Placement<'_>>, from: Option<usize>) -> Result<Place> {
    let count = file.package().paragraph_count();
    let tables = file.package().tables().len();
    let offset = match at {
        None | Some(Placement::End) => None,
        Some(Placement::Start) => Some(0),
        Some(Placement::Position(n)) => Some(n.get()),
        Some(Placement::Into(p, n)) => {
            if resolve_exact(file, p)?.element_kind() != Kind::Body {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "choose the RTF body as parent",
                ));
            }
            n.map(Position::get)
        },
        Some(Placement::Before(p) | Placement::After(p)) => {
            let anchor = index(file, resolve_exact(file, p)?)?;
            let n = anchor + usize::from(matches!(at, Some(Placement::After(_))));
            Some(n - usize::from(from.is_some_and(|i| i < n)))
        },
    };
    if offset.is_none() && from.is_none() {
        return Ok(Place {
            index: count + tables,
            paragraph: count,
            table: tables,
            ..Place::default()
        });
    }
    let mut place = Place::default();
    if tables == 0 {
        place.index = offset.unwrap_or(count - usize::from(from.is_some()));
        place.paragraph = place.index;
    } else {
        for (i, b) in Body::visible(file).enumerate() {
            if Some(i) == from {
                continue;
            }
            if Some(place.index) == offset {
                if let Block::Table(t, _) = b {
                    place.before_table = Some(t);
                }
                break;
            }
            place.after_table = matches!(b, Block::Table(..));
            match b {
                Block::Paragraph(..) => place.paragraph += 1,
                Block::Table(..) => place.table += 1,
            }
            place.index += 1;
        }
    }
    if offset.is_some_and(|n| n != place.index)
        || place.paragraph > count - usize::from(tables == 0 && from.is_some())
    {
        return Err(Error::new(
            Code::OutOfRange,
            "the RTF position is outside the body",
        ));
    }
    Ok(place)
}

fn publish(
    file: &Rtf,
    to: usize,
    change: BodyChange<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let swap = matches!(change, BodyChange::Swap(p) if p.get() != to);
    bound(
        LimitKind::ExpandedTargets,
        1 + usize::from(swap),
        limits.max_expanded_targets(),
    )?;
    let native = native_edit(file, limits)?.commit_body_change(Position::new(to), &change)?;
    publish_format(file, native, limits)
}

pub(super) fn copy(
    file: &Rtf,
    parent: Node<'_>,
    node: &NewNode<'_>,
    path: &str,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if parent.element_kind() != Kind::Body {
        return Err(Error::new(
            Code::UnsupportedType,
            "copy an RTF paragraph or table under the body",
        ));
    }
    if let Some((key, _)) = node.props().iter().next() {
        return Err(super::update::unsupported(
            key.as_str(),
            "set properties after copying the RTF block",
        ));
    }
    let source = resolve_exact(file, &PathArg::parse(path)?)?;
    let from = index(file, source)?;
    let dest = place(file, node.placement(), None)?;
    let path = if source.element_kind() == Kind::Table {
        table::structure::path(TableTarget::Table(dest.table))
    } else {
        paragraph_path(dest.paragraph)
    };
    Ok((
        publish(
            file,
            dest.index,
            BodyChange::Copy(Position::new(from)),
            limits,
        )?,
        path,
    ))
}

// The native paragraph splice checks the paragraph sequence and grid
// contents independently. A grid inside a paragraph can still end up on
// the wrong side of the moved paragraph. Check the mixed sequence too.
fn tables(file: &Rtf) -> impl Iterator<Item = (usize, usize)> {
    Body::visible(file)
        .enumerate()
        .filter_map(|(at, block)| match block {
            Block::Table(t, _) => Some((at, t)),
            Block::Paragraph(..) => None,
        })
}

pub(super) fn move_block(
    file: &Rtf,
    source: Node<'_>,
    at: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let from = index(file, source)?;
    let dest = place(file, Some(at), Some(from))?;
    let block = || {
        publish(
            file,
            dest.index,
            BodyChange::Move(Position::new(from)),
            limits,
        )
    };
    let Some(p) = source.paragraph_position() else {
        return block();
    };
    let paragraph = || {
        let mut edit = native_edit(file, limits)?;
        edit.move_paragraph(p, Position::new(dest.paragraph))?;
        let commit = publish_format(file, edit.commit()?, limits)?;
        if !file.package().tables().is_empty()
            && !tables(file)
                .map(|(i, t)| {
                    let detached = i - usize::from(from < i);
                    (detached + usize::from(dest.index <= detached), t)
                })
                .eq(tables(&commit.after))
        {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "the paragraph would cross the wrong RTF table, separate the row from its surrounding text in Word",
            ));
        }
        Ok(commit)
    };
    // Preserve the original spelling when the paragraph splice lands
    // correctly. Try the more likely splice first and never run either twice.
    if file.package().tables().is_empty() || from == dest.index {
        return paragraph();
    }
    let paragraph_first = p.get() != dest.paragraph
        && if dest.paragraph == 0 {
            dest.before_table.is_none()
        } else {
            !dest.after_table
        };
    let first = if paragraph_first {
        paragraph()
    } else {
        block()
    };
    match first {
        Err(error)
            if error.code() == Code::UnsupportedCapability
                && !matches!(
                    error.leaf(),
                    crate::error::Source::RtfEdit(litchi_rtf::edit::Error::SplitBookmark(_))
                ) =>
        {
            if paragraph_first {
                block()
            } else {
                paragraph()
            }
        },
        result => result,
    }
}

pub(super) fn swap(
    file: &Rtf,
    left: Node<'_>,
    right: Node<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    publish(
        file,
        index(file, right)?,
        BodyChange::Swap(Position::new(index(file, left)?)),
        limits,
    )
}
