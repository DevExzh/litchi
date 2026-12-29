//! Validate assignments against the same registry indices on add and set.
use super::super::spec::{CELL_PROPS, ROW_PROPS, TABLE_PROPS, index_of};
use super::{
    Assignment, CELL_REGISTRY, Code, Error, Kind, Operation, Props, ROW_REGISTRY, Result, Setter,
    TABLE_REGISTRY,
};
use litchi_docx::properties::TablePropertyUpdate;

pub(in super::super) fn check_structure(kind: Kind, props: &Props<'_>) -> Result<()> {
    if props.len() <= 1 {
        return Ok(());
    }
    let mut seen = 0_u64;
    let mut claimed = 0_u64;
    let mut resets = 0_u64;
    let mut aliases = 0_u64;
    for (key, input) in props.iter() {
        let found = match kind {
            Kind::Table => TABLE_REGISTRY.lookup(key.as_str()),
            Kind::Row => ROW_REGISTRY.lookup(key.as_str()),
            Kind::Cell => CELL_REGISTRY.lookup(key.as_str()),
            _ => return Ok(()),
        };
        let Some((index, entry)) = found else {
            continue;
        };
        let mask = 1u64 << index;
        if input.is_null() {
            resets |= mask;
        }
        if !key.eq_ignore_ascii_case(entry.spec.name) {
            aliases |= mask;
        }
        if seen & aliases & mask != 0
            && entry.spec.name != "fill"
            && !matches!(
                entry.access,
                crate::registry::Access::SetAndAdd(Setter::TableLayout(
                    super::super::setters::LayoutKey::Flag(_)
                ))
            )
        {
            let names = if kind == Kind::Cell {
                super::super::CELL_ALIASES
            } else {
                super::super::TABLE_ALIASES
            };
            return Err(super::super::aliases::duplicate(
                props,
                names,
                entry.spec.name,
            ));
        }
        let overlaps = match (kind, entry.spec.name) {
            // Clearing any height spelling removes the whole trHeight.
            (Kind::Row, "height" | "height.exact" | "height.atLeast") if input.is_null() => {
                1 << const { index_of(ROW_PROPS, "height") }
                    | 1 << const { index_of(ROW_PROPS, "height.exact") }
                    | 1 << const { index_of(ROW_PROPS, "height.atLeast") }
            },
            (Kind::Table, "padding") => 0b1111 << const { index_of(TABLE_PROPS, "padding.top") },
            (Kind::Table, "tblLook") => 0b11_1111 << const { index_of(TABLE_PROPS, "firstRow") },
            (Kind::Cell, "colspan") => {
                1 << const { index_of(CELL_PROPS, "width") }
                    | 1 << const { index_of(CELL_PROPS, "vmerge") }
            },
            (Kind::Cell, "hmerge" | "vmerge") => 1 << const { index_of(CELL_PROPS, "vmerge") },
            _ => 0,
        };
        // Existing setters accept repeated keys in wire order. Only a
        // newly writable property can introduce a new conflict.
        if seen & mask != 0
            && resets & mask == 0
            && !(entry.spec.name == "fill" && aliases & mask != 0)
            && !matches!(
                (kind, entry.spec.name),
                (
                    Kind::Table,
                    "direction"
                        | "tblLook"
                        | "padding"
                        | "firstRow"
                        | "lastRow"
                        | "firstCol"
                        | "lastCol"
                        | "bandedRows"
                        | "bandedCols"
                ) | (
                    Kind::Row,
                    "gridBefore" | "gridAfter" | "wBefore" | "wAfter" | "cellSpacing" | "cnfStyle"
                ) | (Kind::Cell, "cnfStyle" | "hmerge" | "vmerge" | "width")
            )
        {
            continue;
        }
        if claimed & (mask | overlaps) != 0 {
            // A span cannot displace an explicit width or merge. Retry
            // without the shorthand even when it came first.
            if kind == Kind::Cell
                && matches!(entry.spec.name, "width" | "colspan" | "vmerge" | "hmerge")
                && let Some((span, _)) = props
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case("gridspan"))
            {
                return Err(unsupported(span.as_str(), "conflicting table properties"));
            }
            // A syntactically invalid value must fail even when it also
            // overlaps another assignment in a warning-mode command.
            let mut entry = *entry;
            let input = super::super::setters::table::input(&mut entry, input);
            entry
                .prepare(Operation::Set, &input, |setter, value| match setter {
                    Setter::TableLayout(k) => k.apply(&mut TablePropertyUpdate::default(), value),
                    _ if kind == Kind::Row => setter.apply_row(&mut Default::default(), value),
                    _ if kind == Kind::Cell => setter.apply_cell(&mut Default::default(), value),
                    _ => Ok(()),
                })
                .map_err(|e| super::property_error(e, key))?;
            return Err(unsupported(key.as_str(), "conflicting table properties"));
        }
        seen |= mask;
        claimed |= mask | overlaps;
    }
    Ok(())
}

pub(super) fn format_story(
    story: &mut litchi_docx::document::raw::Tree,
    path: &litchi_docx::document::ElementPath,
    kind: super::TargetKind,
    assignments: &[Assignment<'_>],
    props: &Props<'_>,
) -> Result<()> {
    use super::TargetKind;
    if let Some(update) = super::table_layout(assignments, false, true)? {
        apply_layout(
            &update,
            props,
            kind == TargetKind::Cell,
            Operation::Set,
            &mut |u| {
                story
                    .set_table_properties_at(path, u)
                    .map(|_| ())
                    .map_err(Error::from)
            },
        )?;
        if assignments
            .iter()
            .all(|a| matches!(a.setter(), Setter::TableLayout(_)))
        {
            return Ok(());
        }
    }
    if kind == TargetKind::Cell {
        return super::cell::CellEdit::Story(story).apply(path, assignments);
    }
    let mut result = Ok(());
    let mut apply =
        |change: &mut dyn FnMut(Setter, Option<crate::value::Scalar<'_>>) -> Result<()>| {
            for a in assignments {
                if matches!(a.setter(), Setter::TableLayout(_)) {
                    continue;
                }
                result = a
                    .entry
                    .prepare(Operation::Set, &a.value, &mut *change)
                    .map_err(|e| super::property_error(e, &a.key));
                if result.is_err() {
                    break;
                }
            }
        };
    match kind {
        TargetKind::Row => {
            let change: &mut dyn FnMut(&mut litchi_docx::properties::Row) =
                &mut |row| apply(&mut |s, v| s.apply_row(row, v));
            story
                .format_row_at(path, change)
                .map_err(|e| direct_error(e.into(), assignments))?;
        },
        TargetKind::Table => {
            let change: &mut dyn FnMut(&mut litchi_docx::properties::Table) =
                &mut |t| apply(&mut |s, v| s.apply_table(t, v));
            story
                .format_table_at(path, change)
                .map_err(|e| direct_error(e.into(), assignments))?;
        },
        _ => {},
    }
    result
}

pub(super) fn unsupported(key: &str, message: &str) -> Error {
    Error::new(Code::UnsupportedProperty, message.to_owned())
        .with_format(litchi_core::FileFormat::Docx)
        .with_property_wire(key)
}

pub(in super::super) fn grid_error(props: &Props<'_>) -> Error {
    let key = props
        .iter()
        .filter_map(|(k, _)| {
            ROW_REGISTRY.lookup(k.as_str()).and_then(|(_, e)| {
                matches!(e.spec.name, "gridBefore" | "gridAfter").then_some(k.as_str())
            })
        })
        .last();
    unsupported(
        key.unwrap_or("cols"),
        "the cells and skipped columns must fill the table grid",
    )
}

// Only errors after scalar admission can describe incompatible target markup.
// Never turn malformed values, limits or source failures into a skipped edit.
pub(super) fn direct_error(error: Error, assignments: &[Assignment<'_>]) -> Error {
    if error.property_wire().is_some()
        || !matches!(
            error.code(),
            Code::UnsupportedCapability | Code::InvalidValue | Code::UnsupportedProperty
        )
    {
        return error;
    }
    if let crate::error::Source::DocxTransaction(litchi_docx::document::Error::Document(doc)) =
        error.leaf()
        && let Some(refusal) = doc.refusal()
        && error.code() == Code::UnsupportedProperty
    {
        let local = refusal.operation();
        if let Some(a) = assignments.iter().find(|a| match local {
            "tblStyle" => a.setter() == Setter::TableStyle,
            "trHeight" => matches!(
                a.setter(),
                Setter::RowHeight | Setter::RowHeightExact | Setter::RowHeightAtLeast
            ),
            "tblHeader" => a.setter() == Setter::RowHeader,
            "tblCellSpacing" => a.setter() == Setter::RowCellSpacing,
            "gridSpan" => a.setter() == Setter::CellSpan,
            "shd" => matches!(
                a.setter(),
                Setter::ParagraphShading | Setter::ParagraphShadingFill
            ),
            _ => local.eq_ignore_ascii_case(a.entry.spec.name),
        }) {
            return error.with_property_wire(a.key.as_str());
        }
        return error;
    }
    if let Some(a) = assignments.iter().rev().find(|a| {
        matches!(
            a.setter(),
            Setter::CellSpan
                | Setter::CellVerticalMerge
                | Setter::CellHorizontalMerge
                | Setter::RowGridBefore
                | Setter::RowGridAfter
        )
    }) {
        return unsupported(
            a.key.as_str(),
            if a.setter() == Setter::CellSpan {
                error.message()
            } else {
                "the requested merge or grid offset is incompatible with this table"
            },
        );
    }
    error
}

// A combined layout splice can fail on just one existing XML element. Only
// on failure, identify that element in the discarded edit. The caller drops
// the entire edit before the warning policy retries the remaining keys.
pub(in super::super) fn apply_layout(
    update: &TablePropertyUpdate,
    props: &Props<'_>,
    cell: bool,
    operation: Operation,
    apply: &mut dyn FnMut(&TablePropertyUpdate) -> Result<()>,
) -> Result<()> {
    let Err(error) = apply(update) else {
        return Ok(());
    };
    if matches!(
        error.code(),
        Code::UnsupportedCapability | Code::InvalidValue | Code::UnsupportedProperty
    ) {
        for (key, input) in props.iter() {
            let found = if cell {
                CELL_REGISTRY.lookup(key.as_str())
            } else {
                TABLE_REGISTRY.lookup(key.as_str())
            };
            let Some((_, entry)) = found else { continue };
            let mut probe = TablePropertyUpdate::default();
            let mut entry = *entry;
            let input = super::super::setters::table::input(&mut entry, input);
            let layout = entry.prepare(operation, &input, |setter, value| {
                let Setter::TableLayout(k) = setter else {
                    return Ok(false);
                };
                k.apply(&mut probe, value)?;
                Ok(true)
            })?;
            if layout
                && (props.len() == 1 || apply(&probe).is_err_and(|e| e.code() == error.code()))
            {
                return Err(unsupported(key.as_str(), error.message()));
            }
        }
    }
    Err(error)
}
