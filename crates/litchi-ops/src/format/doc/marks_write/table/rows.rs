//! Positional edits under a top-level DOC table.
use super::{
    Code, Error, FileFormat, Item, Kind, LimitKind, Node, Props, Result, SemanticLimits, edit,
    invalid, limit, parse, spec, text, unsupported,
};
use crate::format::doc::{Nav, WriteCommit};
use crate::{NewNode, Placement, path::PathArg};
use litchi_core::{
    Position,
    selector::{Path, Predicate, Step},
};
use litchi_doc::body_text::{Error as BodyError, Refusal};
use litchi_doc::package::edit::Error as NativeError;

pub(in crate::format::doc) fn failure(error: NativeError) -> Error {
    let NativeError::Body(BodyError::Refused(reason)) = &error else {
        return error.into();
    };
    let message = match reason {
        Refusal::NestedTable => {
            "the DOC edit touches a nested table in this row or at the next row boundary"
        },
        Refusal::VerticallyMergedRow => "the DOC row participates in a vertical merge",
        Refusal::TrackedText => "the DOC selection contains tracked changes",
        Refusal::AnchoredContent => "the DOC edit would detach a drawing, note or anchored range",
        Refusal::TransferDependency { dependency } => {
            return Error::new(
                Code::UnsupportedCapability,
                format!("the DOC edit would split or detach a {dependency}"),
            )
            .with_format(FileFormat::Doc)
            .with_suggestion("select the complete range or resolve it in Word before editing");
        },
        Refusal::ParagraphLayoutDependency => {
            "the DOC row has shared or oversized paragraph formatting"
        },
        Refusal::ExternalTableProperties => {
            "the DOC row has inconsistent external formatting records"
        },
        Refusal::ComplexField => "the DOC edit crosses a field boundary",
        Refusal::ComplexTableCell => "the DOC row has incomplete cell or row marks",
        _ => return error.into(),
    };
    unsupported(message)
        .with_suggestion("choose another range or resolve the dependency in Word first")
}

pub(in crate::format::doc) fn remove(
    node: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = node.doc.native_edit(limits)?;
    match node.item() {
        Item::Table(t) => edit.remove_table(t),
        Item::Row(r) => edit.remove_table_row(r),
        Item::Cell(..) => {
            let missing = || unsupported("DOC cell has no owning row");
            let (table, row, at) = node.cell_owner()?.ok_or_else(missing)?;
            edit.remove_table_cells(
                &table,
                Some(Position::new(row)),
                Position::new(usize::from(at)),
            )
        },
        Item::Column(table, at) => {
            let rows = table.iter_rows().as_slice();
            super::cells::columns(rows)?;
            limit(
                LimitKind::ExpandedTargets,
                rows.len(),
                limits.max_expanded_targets(),
            )?;
            edit.remove_table_cells(table, None, Position::new(*at))
        },
        _ => return Err(unsupported("select a DOC table or row")),
    }
    .map_err(failure)?;
    node.doc.publish(edit, 1, limits)
}

pub(in crate::format::doc) fn add(
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let doc = parent.doc;
    let nav = Nav::new(doc);
    let source = node
        .copy_source()
        .map(|path| crate::path::resolve::get(&nav, &PathArg::parse(path)?))
        .transpose()?;
    let copy = match &source {
        None => None,
        Some(src) => match src.item() {
            Item::Picture(pic) => return doc.add_picture(parent, Some(pic), node, limits),
            Item::Row(row) => Some(row.as_ref()),
            Item::BodyParagraph { .. } | Item::Table(_) => {
                return super::moves::copy_body(parent, src, node, limits);
            },
            _ => return Err(unsupported("copy a DOC body paragraph, table or row")),
        },
    };
    let Item::Table(table) = parent.item() else {
        return Err(unsupported("add a DOC row directly under its table"));
    };
    let count = table.row_count()?;
    let index = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(p)) => p.get(),
        Some(Placement::After(path) | Placement::Before(path)) => {
            let anchor = crate::path::resolve::get(&nav, path)?;
            let Item::Row(row) = anchor.item() else {
                return Err(unsupported("choose a row of this DOC table as the anchor"));
            };
            let at = table
                .iter_rows()
                .position(|r| r.cp_range().is_some() && r.cp_range() == row.cp_range())
                .ok_or_else(|| unsupported("the anchor must be in the destination DOC table"))?;
            at + usize::from(matches!(node.placement(), Some(Placement::After(_))))
        },
        _ => return Err(unsupported("supply a DOC row index or a sibling row")),
    };
    let rows = table.iter_rows().as_slice();
    let template = rows
        .get(index)
        .or_else(|| if index == count { rows.last() } else { None })
        .ok_or_else(|| {
            Error::new(Code::OutOfRange, "row index outside the DOC table")
                .with_format(FileFormat::Doc)
        })?;
    let columns = copy.unwrap_or(template).cell_count()?;
    limit(
        LimitKind::ExpandedTargets,
        columns,
        limits.max_expanded_targets(),
    )?;
    let mut cells = Vec::new();
    let mut formatting = Props::new();
    let mut seen = 0u8;
    for (key, v) in node.props().iter() {
        let name = key.as_str();
        let refused = |why| edit::unsupported_property(name, why);
        let i = spec::ROW_PROPS
            .iter()
            .position(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            .ok_or_else(|| refused("unsupported property on a new DOC row"))?;
        let mask = 1 << if i == 2 { 1 } else { i };
        if seen & mask != 0 {
            return Err(invalid("repeated or conflicting DOC row properties", name));
        }
        seen |= mask;
        if matches!(v, crate::PropValue::Null) {
            return Err(refused("a new DOC row cannot use null"));
        }
        if i == 5 {
            if copy.is_some() {
                return Err(refused("a copied DOC row already supplies its cell text"));
            }
            let s = text(v, name)?;
            limit(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
            if s.chars()
                .any(|c| c != '\t' && (c.is_control() || c == '\u{fffc}'))
            {
                return Err(refused("DOC row data requires plain cell text"));
            }
            cells.extend(s.split(',').take(columns + 1));
            if cells.len() > columns {
                return Err(refused("DOC row data exceeds the number of cells"));
            }
        } else {
            formatting.push(key.clone(), v.reborrow());
        }
    }
    let values = parse(doc, Kind::Row, &formatting)?;
    let operations = 1 + usize::from(!values.is_empty());
    limit(LimitKind::Operations, operations, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    edit.insert_table_row(table, Position::new(index), copy, &cells, &values)
        .map_err(failure)?;
    let commit = doc.publish(edit, operations, limits)?;
    let ordinal = parent
        .own_position()
        .ok_or_else(|| unsupported("missing DOC table position"))?;
    if commit
        .after
        .reader()?
        .body_blocks()?
        .table(ordinal)?
        .is_none_or(|t| t.iter_rows().len() != count + 1)
    {
        return Err(unsupported(
            "the DOC table could not retain the inserted row",
        ));
    }
    let path = Path::from_steps([
        Step::new("body"),
        Step::new("tbl").with(Predicate::Index(ordinal)),
        Step::new("tr").with(Predicate::Index(Position::new(index))),
    ]);
    Ok((commit, path))
}
