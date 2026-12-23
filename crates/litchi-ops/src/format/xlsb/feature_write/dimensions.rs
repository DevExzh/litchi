//! Row and column layout commands.

use super::super::{children, spec, write};
use super::{
    Code, Commit, Error, FileFormat, Item, Nav, Operation, Props, Result, Scalar, SemanticLimits,
    TargetArg, Xlsb, authored, xlsb,
};

impl Xlsb {
    pub(in crate::format::xlsb) fn try_set_dimension(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        use crate::format::workbook::dimensions::{COLUMN_WRITE_TABLE, Setter};
        use litchi_sheet::{Column, Row};
        use xlsb::sheet::settings::{EditOptions, Layout};
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path.path().steps().last().is_some_and(|s| {
            ["row", "col", "column"]
                .iter()
                .any(|k| s.name().eq_ignore_ascii_case(k))
        }) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let (index, table) = match node.item() {
            Item::Row(row) => {
                row.grid.check_layout("row", row.index)?;
                (row.index, &spec::ROW_WRITE_TABLE)
            },
            Item::Column(col) => {
                col.grid.check_layout("column", col.index)?;
                (col.index, &COLUMN_WRITE_TABLE)
            },
            _ => return Ok(None),
        };
        let mut change = Layout::default();
        let mut fit = None;
        let mut format = None;
        let mut seen = [false; 6];
        for (key, value) in props.iter() {
            let mut once = |i: usize| {
                if std::mem::replace(&mut seen[i], true) {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "a layout property was assigned twice",
                    )
                    .with_property_wire(key.as_str().to_owned()));
                }
                Ok(())
            };
            if matches!(node.item(), Item::Column(_))
                && let Some((i, entry)) = spec::COLUMN_EXTRA.lookup(key.as_str())
            {
                once(i + 4)?;
                entry.prepare(Operation::Set, value, |_, scalar| {
                    match scalar {
                        Some(Scalar::Bool(value)) => fit = Some(value),
                        Some(Scalar::Text(value)) => format = Some(value.to_owned()),
                        _ => return Err(Error::new(Code::InvalidValue, "invalid column property")),
                    }
                    Ok(())
                })?;
                continue;
            }
            let (i, entry) = table.resolve(key.as_str()).map_err(|error| {
                error
                    .with_format(FileFormat::Xlsb)
                    .with_property_wire(key.as_str().to_owned())
            })?;
            once(i)?;
            entry.prepare(Operation::Set, value, |setter, scalar| {
                match (setter, scalar) {
                    (Setter::Size, Some(Scalar::Number(n))) => {
                        change.size = Some(Some((n * 256.0).round() as u16))
                    },
                    (Setter::Size, Some(Scalar::Length(n))) => {
                        change.size = Some(Some((n.points() * 20.0).round() as u16))
                    },
                    (Setter::Size, None) => change.size = Some(None),
                    (Setter::Hidden, value) => {
                        change.hidden = Some(matches!(value, Some(Scalar::Bool(true))))
                    },
                    (Setter::Collapsed, value) => {
                        change.collapsed = Some(matches!(value, Some(Scalar::Bool(true))))
                    },
                    (Setter::Outline, Some(Scalar::Int(n))) => change.outline = Some(n as u8),
                    (Setter::Outline, None) => change.outline = Some(0),
                    _ => return Err(Error::new(Code::InvalidValue, "invalid dimension value")),
                }
                Ok(())
            })?;
        }
        write::check_layout_limits(format.as_ref().map_or(0, String::len), limits)?;
        let base = self.editor_for_write()?;
        let mut edit = base.edit_worksheet_settings_with_options(
            EditOptions::default().max_snapshot_bytes(limits.max_snapshot_bytes()),
        )?;
        let sheet = node.sheet_position();
        if let Item::Column(col) = node.item() {
            if fit == Some(true) {
                if change.size.is_some() {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "choose either width or autofit",
                    ));
                }
                let width = col.grid.fitted_width(self, index)?;
                if width > 0 {
                    change.size = Some(Some(((width + 2) * 256) as u16));
                }
            }
            edit.set_column_layout(
                sheet,
                Column::new(index).map_err(children::coordinate)?,
                &change,
                fit,
                format.as_deref(),
            )
        } else {
            edit.set_row_layout(
                sheet,
                Row::new(index).map_err(children::coordinate)?,
                &change,
            )
        }
        .map_err(authored)?;
        self.publish(edit.commit()?, 1, limits.max_snapshot_bytes())
            .map(Some)
    }
}
