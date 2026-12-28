//! One DOC table per insertion, with the same grid and properties on each row.
use super::edit::unsupported_property as refused;
use super::{
    Doc, Kind, Props, SemanticLimits, V, int, invalid, limit, parse, spec, text, unsupported,
};
use crate::format::doc::WriteCommit;
use crate::transaction::LimitKind;
use crate::{Code, Error, NewNode, Placement, Result};
use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_doc::StoryBlockKind as Block;

pub(in crate::format::doc::marks_write) fn add(
    doc: &Doc,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut shape = [None; 2];
    let mut data = None;
    let mut formatting = Props::new();
    let mut seen = 0u32;
    for (key, value) in node.props().iter() {
        let name = key.as_str();
        let index = spec::TABLE_PROPS
            .iter()
            .position(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            .ok_or_else(|| refused(name, "the property cannot seed a new table"))?;
        // border.all addresses the following six sides.
        let mask = if index == 9 { 63 << 10 } else { 1 << index };
        if seen & mask != 0 {
            return Err(refused(
                name,
                "repeated or overlapping DOC table properties",
            ));
        }
        seen |= mask;
        match index {
            0 | 1 => {
                let n = int(value, name)?;
                if n < 1 {
                    return Err(invalid("a table dimension is a positive integer", name));
                }
                shape[index] = Some(usize::try_from(n).unwrap_or(usize::MAX));
            },
            16 => {
                let s = text(value, name)?;
                limit(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
                if s.chars()
                    .any(|c| c != '\t' && (c.is_control() || c == '\u{fffc}'))
                {
                    return Err(refused(name, "DOC table data requires plain cell text"));
                }
                data = Some(s);
            },
            _ => {
                if index == 2
                    && value.as_text().is_some_and(|s| {
                        s == "auto"
                            || s.strip_suffix('%').is_some_and(|p| {
                                p.parse::<f64>().is_ok_and(|v| v.is_finite() && v >= 0.0)
                            })
                    })
                {
                    return Err(refused(name, "use a DOC table width in twips"));
                }
                formatting.push(key.clone(), value.reborrow());
            },
        }
    }
    let values = parse(doc, Kind::Table, &formatting)?;
    let mut total_width = 9360;
    let mut indent = 0;
    let mut widths = None;
    for value in &values {
        match value {
            V::Columns(ws) => widths = Some(ws),
            V::Width(w) => total_width = i32::from(*w),
            V::Indent(w) => indent = i32::from(*w),
            _ => {},
        }
    }
    let mut height = 0;
    let mut width = 0;
    for row in data.into_iter().flat_map(|s| s.split(';')) {
        height += 1;
        width = width.max(row.split(',').count());
    }
    let missing = |key: &'static str| {
        Error::new(Code::MissingProperty, "a new DOC table needs its dimension")
            .with_property_wire(key)
            .with_format(FileFormat::Doc)
    };
    let rows = shape[0]
        .or(data.map(|_| height))
        .ok_or_else(|| missing("rows"))?;
    let cols = shape[1]
        .or(widths.map(Vec::len))
        .or(data.map(|_| width))
        .ok_or_else(|| missing("cols"))?;
    limit(
        LimitKind::ExpandedTargets,
        rows.saturating_mul(cols),
        limits.max_expanded_targets(),
    )?;
    let named = |name: &str, message: &str| {
        let key = node
            .props()
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case(name));
        refused(key.map_or(name, |(k, _)| k.as_str()), message)
    };
    if cols > 63 {
        return Err(named(
            if shape[1].is_some() {
                "cols"
            } else if widths.is_some() {
                "colWidths"
            } else {
                "data"
            },
            "a DOC table has at most 63 columns",
        ));
    }
    if widths.is_some_and(|w| w.len() != cols) {
        return Err(named("colWidths", "a table needs one width per column"));
    }
    if height > rows || width > cols {
        return Err(named("data", "table data exceeds the requested dimensions"));
    }
    if let Some(widths) = widths {
        total_width = widths.iter().map(|w| i32::from(*w)).sum();
        if total_width > 31680 {
            return Err(named("colWidths", "DOC table columns exceed 31680 twips"));
        }
    }
    if total_width < cols as i32 {
        return Err(named(
            "width",
            "allow at least one twip per DOC table column",
        ));
    }
    if total_width + indent > 31680 {
        return Err(named(
            "indent",
            "DOC table edges must stay within 31680 twips",
        ));
    }
    let cells = data
        .into_iter()
        .flat_map(|s| s.split(';'))
        .map(|r| r.split(',').collect())
        .collect::<Vec<_>>();
    insert(doc, node.placement(), limits, rows, cols, &cells, &values)
}

fn insert(
    doc: &Doc,
    placement: Option<&Placement<'_>>,
    limits: &SemanticLimits,
    rows: usize,
    cols: usize,
    cells: &[Vec<&str>],
    values: &[V],
) -> Result<(WriteCommit, Path<'static>)> {
    let reader = doc.reader()?;
    let blocks = reader.body_blocks()?;
    let count = blocks.count(Block::Table);
    let total = blocks.len();
    let position = match placement {
        None | Some(Placement::End) => total,
        Some(Placement::Start) => 0,
        Some(Placement::Position(at)) => at.get(),
        _ => {
            return Err(unsupported("use a body block index to insert a DOC table"));
        },
    };
    let (at, index) = if position == total {
        (None, count)
    } else {
        let block = blocks
            .get(Position::new(position))
            .ok_or_else(|| Error::new(Code::OutOfRange, "table insertion outside the DOC body"))?;
        if block.kind() != Block::Paragraph {
            return Err(unsupported("separate adjacent DOC tables with a paragraph"));
        }
        let slot = doc.slot(Position::new(block.ordinal()))?;
        (Some(slot), position - block.ordinal())
    };
    let mut edit = doc.native_edit(limits)?;
    edit.insert_table(at, rows, cols, cells, values)
        .map_err(|error| {
            use litchi_doc::body_text::{Error::Refused, Refusal};
            use litchi_doc::package::edit::Error::Body;
            match error {
                Body(Refused(Refusal::ComplexTableCell)) => {
                    unsupported("a new DOC table would join the preceding table")
                        .with_suggestion("leave an ordinary paragraph between the tables")
                },
                Body(Refused(Refusal::TrackedText)) => {
                    unsupported("the DOC table insertion point intersects tracked text")
                        .with_suggestion(
                            "choose a paragraph outside the revision or accept or reject it first",
                        )
                },
                Body(Refused(reason @ Refusal::PositionDependency { .. })) => {
                    Error::new(Code::UnsupportedCapability, reason.to_string())
                        .with_format(FileFormat::Doc)
                        .with_suggestion(
                            "insert the table in a copy saved by Word without that dependency",
                        )
                },
                _ => error.into(),
            }
        })?;
    let commit = doc.publish(edit, 1, limits)?;
    let reader = commit.after.reader()?;
    let after = reader.body_blocks()?;
    if after.count(Block::Table) != count + 1
        || after
            .get_kind(Block::Table, Position::new(index))
            .is_none_or(|b| b.position() != position)
    {
        return Err(unsupported(
            "DOC could not retain a separate table at this position",
        ));
    }
    let path = Path::from_steps([
        Step::new("body"),
        Step::new("tbl").with(Predicate::Index(Position::new(index))),
    ]);
    Ok((commit, path))
}
