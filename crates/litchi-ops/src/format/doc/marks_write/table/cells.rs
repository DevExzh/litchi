//! Insert a cell in one row or at the same ordinal across a DOC table.

use super::{
    Code, Error, FileFormat, Item, Kind, LimitKind, Node, Result, SemanticLimits, distance, edit,
    invalid, limit, rows, text, unsupported,
};
use crate::format::doc::{Nav, WriteCommit};
use crate::{NewNode, Placement};
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_doc::body_text::{Error as BodyError, Refusal};
use litchi_doc::package::edit::Error as NativeError;

pub(in crate::format::doc) fn add(
    parent: &Node<'_>,
    node: &NewNode<'_>,
    kind: Kind,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let doc = parent.doc;
    let owner;
    let (table, selected, rows, segment) = match (kind, parent.item()) {
        (Kind::Cell, Item::Row(row)) => {
            owner = parent
                .row_owner()?
                .ok_or_else(|| unsupported("DOC row has no table"))?;
            let i = parent
                .own_position()
                .ok_or_else(|| unsupported("DOC row has no position"))?;
            (&owner, Some(i), std::slice::from_ref(row.as_ref()), "tc")
        },
        (Kind::Column, Item::Table(table)) => {
            (table.as_ref(), None, table.iter_rows().as_slice(), "col")
        },
        _ => {
            return Err(unsupported(
                "add a DOC cell under a row or a column under a table",
            ));
        },
    };
    let count = columns(rows)?;
    if count >= 63 {
        return Err(
            unsupported("a DOC row has at most 63 cells").with_suggestion("remove a cell first")
        );
    }
    let mut path = parent.path().to_path().into_owned();
    let at = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(p)) => p.get(),
        Some(Placement::After(p) | Placement::Before(p)) => {
            let anchor = crate::path::resolve::get(&Nav::new(doc), p)?;
            let wrong = || unsupported("choose a sibling DOC cell or column as the anchor");
            if anchor.element_kind() != kind
                || anchor.path().steps().split_last().map(|(_, before)| before)
                    != Some(parent.path().steps())
            {
                return Err(wrong());
            }
            anchor.own_position().ok_or_else(wrong)?.get()
                + usize::from(matches!(node.placement(), Some(Placement::After(_))))
        },
        _ => {
            return Err(unsupported(
                "supply a DOC cell or column index or a sibling",
            ));
        },
    };
    if at > count {
        let unit = if selected.is_none() { "column" } else { "cell" };
        return Err(Error::new(
            Code::OutOfRange,
            format!("DOC {unit} index {at} is outside the allowed range 0 to {count}"),
        )
        .with_format(FileFormat::Doc));
    }
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    limit(
        LimitKind::ExpandedTargets,
        rows.len(),
        limits.max_expanded_targets(),
    )?;
    // Warning recovery may drop an unsupported width. Detect a repeated
    // assignment before either spelling can be skipped.
    if let Some((key, _)) = node
        .props()
        .iter()
        .filter(|(key, _)| key.eq_ignore_ascii_case("width"))
        .nth(1)
    {
        return Err(invalid("repeated DOC cell width", key.as_str()));
    }
    let (mut width, mut value) = (None, None);
    for (key, v) in node.props().iter() {
        let name = key.as_str();
        let refused = |why| edit::unsupported_property(name, why);
        if matches!(v, crate::PropValue::Null) {
            return Err(refused("a new DOC cell cannot use null"));
        }
        if name.eq_ignore_ascii_case("width") {
            const RANGE: &str = "use a DOC cell width from 1 to 31680 twips";
            if let Some(s) = v.as_text().map(str::trim)
                && (s.eq_ignore_ascii_case("auto")
                    || s.strip_suffix('%')
                        .and_then(crate::format::word::table_percent)
                        .is_some())
            {
                return Err(refused(RANGE));
            }
            width = Some((
                name,
                distance(v, "width").map_err(|_| invalid(RANGE, name))?,
            ));
        } else if name.eq_ignore_ascii_case("text") {
            if value.is_some() {
                return Err(invalid("repeated DOC cell text", name));
            }
            let s = text(v, name)?;
            if s.chars()
                .any(|c| c != '\t' && (c.is_control() || c == '\u{fffc}'))
            {
                return Err(refused("DOC cells require plain text"));
            }
            limit(
                LimitKind::StagedBytes,
                s.len().saturating_mul(rows.len()),
                limits.max_staged_bytes(),
            )?;
            value = Some(s);
        } else {
            return Err(refused("a new DOC cell accepts text and width"));
        }
    }
    let mut edit = doc.native_edit(limits)?;
    // Default to one inch, or the space left within Word's row limit.
    let mut available = 31680;
    for row in rows {
        if let Some(edges) = row.properties().map(|p| &p.cell_boundaries)
            && let (Some(&first), Some(&end)) = (edges.first(), edges.last())
        {
            available = available.min(31680 - i32::from(end) + i32::from(first.min(0)));
        }
    }
    if available <= 0 {
        return Err(unsupported("no width remains in the DOC row")
            .with_suggestion("narrow the existing cells before inserting another"));
    }
    let (key, w) = width.unwrap_or(("width", i16::try_from(available.min(1440)).unwrap_or(1440)));
    edit.insert_table_cells(
        table,
        selected,
        Position::new(at),
        value.unwrap_or_default(),
        w,
    )
    .map_err(|e| match e {
        NativeError::Body(BodyError::Refused(Refusal::InvalidProperty)) if width.is_some() => {
            edit::unsupported_property(key, "DOC row edges must stay within 31680 twips")
        },
        _ => rows::failure(e),
    })?;
    let commit = doc.publish(edit, 1, limits)?;
    path.push(Step::new(segment).with(Predicate::Index(Position::new(at))))
        .map_err(|_error| unsupported("invalid DOC cell path"))?;
    Ok((commit, path))
}

pub(super) fn columns(rows: &[litchi_doc::Row]) -> Result<usize> {
    let count = rows
        .first()
        .ok_or_else(|| unsupported("the DOC table has no rows"))?
        .cell_count()?;
    for r in rows {
        if r.cell_count()? != count {
            return Err(unsupported(
                "the DOC rows have different cell counts, possibly due to a merge or nested table",
            )
            .with_suggestion("edit each row separately"));
        }
    }
    Ok(count)
}
