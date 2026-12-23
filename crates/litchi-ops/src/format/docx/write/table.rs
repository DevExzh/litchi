//! Validate assignments against the same registry indices on add and set.
use super::super::spec::{CELL_PROPS, ROW_PROPS, TABLE_PROPS, index_of};
use super::{CELL_REGISTRY, Code, Error, Kind, Props, ROW_REGISTRY, Result, TABLE_REGISTRY};

pub(in super::super) fn check_structure(kind: Kind, props: &Props<'_>) -> Result<()> {
    if props.len() <= 1 {
        return Ok(());
    }
    let mut seen = 0_u64;
    for (key, _) in props.iter() {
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
        let overlaps = match (kind, entry.spec.name) {
            (Kind::Table, "padding") => 0b1111 << const { index_of(TABLE_PROPS, "padding.top") },
            (Kind::Table, "tblLook") => 0b11_1111 << const { index_of(TABLE_PROPS, "firstRow") },
            (Kind::Row, "height" | "height.exact" | "height.atLeast") => {
                1 << const { index_of(ROW_PROPS, "height") }
            },
            (Kind::Cell, "width" | "colspan") => 1 << const { index_of(CELL_PROPS, "width") },
            _ => 0,
        };
        if seen & (mask | overlaps) != 0 {
            return Err(Error::new(
                Code::InvalidValue,
                "conflicting or repeated table properties",
            )
            .with_property_wire(key.as_str().to_owned()));
        }
        seen |= mask | overlaps;
    }
    Ok(())
}

pub(super) fn format_story(
    story: &mut litchi_docx::document::raw::Tree,
    path: &litchi_docx::document::ElementPath,
    kind: super::TargetKind,
    assignments: &[super::Assignment<'_>],
) -> Result<()> {
    use super::{Operation, Setter, TargetKind};
    if let Some(update) = super::table_layout(assignments, kind == TargetKind::Cell)? {
        story.set_table_properties_at(path, &update)?;
        if assignments
            .iter()
            .all(|a| matches!(a.setter(), Setter::TableLayout(_)))
        {
            return Ok(());
        }
    }
    let mut result = Ok(());
    let mut apply =
        |change: &mut dyn FnMut(Setter, Option<crate::value::Scalar<'_>>) -> Result<()>| {
            for a in assignments {
                if matches!(a.setter(), Setter::TableLayout(_)) {
                    continue;
                }
                result = a.entry.prepare(Operation::Set, &a.value, &mut *change);
                if result.is_err() {
                    break;
                }
            }
        };
    match kind {
        TargetKind::Row => {
            let change: &mut dyn FnMut(&mut litchi_docx::properties::Row) =
                &mut |row| apply(&mut |s, v| s.apply_row(row, v));
            story.format_row_at(path, change)?;
        },
        TargetKind::Table => {
            let change: &mut dyn FnMut(&mut litchi_docx::properties::Table) =
                &mut |t| apply(&mut |s, v| s.apply_table(t, v));
            story.format_table_at(path, change)?;
        },
        TargetKind::Cell => {
            story.format_cell_at(path, &mut |c| apply(&mut |s, v| s.apply_cell(c, v)))?;
        },
        _ => {},
    }
    result
}
