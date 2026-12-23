//! Row and column layout commands.

use super::super::{children, spec, write};
use super::{
    Code, Commit, Error, FileFormat, Item, Kind, Nav, Node, Operation, Props, Result, Scalar,
    SemanticLimits, TargetArg, Xlsb, authored, xlsb,
};

use crate::path::{Path, PathArg, resolve};
use litchi_sheet::{Column, Row};
use xlsb::sheet::settings::{EditOptions, Layout, Resize};

struct Plan {
    index: u32,
    change: Layout,
    fit: Option<bool>,
    format: Option<String>,
}

impl Xlsb {
    fn dimension(
        node: &Node<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Plan>> {
        use crate::format::workbook::dimensions::{COLUMN_WRITE_TABLE, Setter};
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
        Ok(Some(Plan {
            index,
            change,
            fit,
            format,
        }))
    }

    pub(in crate::format::xlsb) fn try_set_dimension(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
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
        let node = resolve::get(&Nav::new(self), path)?;
        let Some(Plan {
            index,
            mut change,
            fit,
            format,
        }) = Self::dimension(&node, props, limits)?
        else {
            return Ok(None);
        };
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

    pub(crate) fn resize(
        &self,
        sizes: &[(&str, &Props<'_>)],
        limits: &SemanticLimits,
        budget: usize,
        mixed: bool,
    ) -> Result<(Commit, Vec<bool>)> {
        self.admit_edit_for_write()?;
        let invalid = || super::invalid("size", "expected a direct row height or column width");
        let nav = Nav::new(self);
        let (name, _) = sizes[0].0.rsplit_once('/').ok_or_else(invalid)?;
        let parent = resolve::get(&nav, &PathArg::parse(name)?)?;
        let Item::Sheet(sheet) = parent.item() else {
            return Err(invalid());
        };
        // A large grid can exceed the workbook cache. Pin it on the common
        // parent before resolving the individual row and column steps.
        let grid = sheet.grid()?;
        let mut rows = None;
        let mut requests = Vec::with_capacity(sizes.len());
        for &(path, props) in sizes {
            let target = TargetArg::parse(path)?;
            let path = target.path().ok_or_else(invalid)?;
            let [_, step] = path.path().steps() else {
                return Err(invalid());
            };
            let child = PathArg::from(Path::relative([step.clone()]));
            let node = resolve::get_from(&nav, parent.clone(), Kind::Sheet, &child)?;
            let plan = Self::dimension(&node, props, limits)?.ok_or_else(invalid)?;
            let size = plan.change.size.flatten().ok_or_else(invalid)?;
            requests.push(if matches!(node.item(), Item::Column(_)) {
                Resize::Column(Column::new(plan.index).map_err(children::coordinate)?, size)
            } else {
                // A cell insertion and a height insertion can attach the
                // following row's compatibility prefix to different records.
                // Preserve command order for gaps inside the existing rows.
                if mixed {
                    if rows.is_none() {
                        rows = Some(grid.row_indices()?);
                    }
                    if let Some(rows) = &rows
                        && rows.last().is_some_and(|last| plan.index < *last)
                        && rows.binary_search(&plan.index).is_err()
                    {
                        return Err(invalid());
                    }
                }
                Resize::Row(Row::new(plan.index).map_err(children::coordinate)?, size)
            });
        }
        let position = sheet.position;
        drop(parent);
        let base = self.editor()?;
        let mut edit = base.edit_worksheet_settings_with_options(
            EditOptions::default().max_snapshot_bytes(budget),
        )?;
        let changed = edit.set_sizes(position, &requests).map_err(authored)?;
        let commit = self.publish(edit.commit()?, requests.len(), budget)?;
        // Returning to the original bytes skips binary index maintenance.
        // Verify the first actual change still passes the ordinary checks
        // before reporting a successful cancellation.
        if commit.is_noop()
            && let Some(first) = changed.iter().position(|&change| change)
        {
            let (path, props) = sizes[first];
            self.try_set_dimension(
                &TargetArg::parse(path)?,
                props,
                &limits.with_snapshot_budget(budget),
            )?
            .ok_or_else(invalid)?;
        }
        Ok((commit, changed))
    }
}
