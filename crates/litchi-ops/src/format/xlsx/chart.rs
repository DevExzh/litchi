//! Typed worksheet chart CRUD.
//!
//! - `add(/Sheet1, chart, {chartType, title, data | dataRange, categories,
//!   legend, catTitle, axisTitle, name, x, y, width, height})` builds an
//!   authored chart spec ([`crate::format::chart`]) and places it through
//!   the leaf chart family (`litchi_xlsx::chart::edit`). Inline `data` is
//!   written as literals, so no workbook part is needed; `dataRange`
//!   (`Sheet1!A1:E13`: series names in the first row, categories in the
//!   first column) reads the host cells and refers to them, with cached
//!   values. `x`/`y`/`width`/`height` count cells, as OfficeCLI's do.
//! - `get` reads `/Sheet1/chart[N]`, `/Sheet1/chart[N]/series[K]` and
//!   `/Sheet1/chart[N]/axis[@role=ROLE]` from the chart part.
//! - `set` applies chart, series and axis properties through the shared
//!   chart editor. `remove` deletes the chart's anchor and part.

use std::sync::{Arc, OnceLock};

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_xlsx as xlsx;

use super::node::{ChartItem, Item, Node};
use super::write::Commit;
use super::{Nav, Xlsx};
use crate::error::{Code, Error, Result};
use crate::format::chart::{self, ChartEdit};
pub(crate) use crate::format::workbook::chart::*;
use crate::new_node::NewNode;
use crate::node::Value;
use crate::placement::Placement;
use crate::props::Props;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

pub(super) fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Xlsx)
}

/// The value of a series node's key (`name`, `values`, `categories`).
pub(crate) fn series_value(item: &ChartItem, index: usize) -> Option<Value<'_>> {
    let summary = item.summary().ok()?;
    summary
        .series_value(item.child as usize, SERIES_PROPS.get(index)?.name)
        .or_else(|| {
            item.part
                .series(summary.series.get(item.child as usize)?.index, index)
        })
}

/// The value of an axis node's key (`role`, `title`).
pub(crate) fn axis_value(item: &ChartItem, index: usize) -> Option<Value<'_>> {
    let axis = item.summary().ok()?.axes.get(item.child as usize)?;
    item.part
        .axis(axis.id, index)
        .or_else(|| item.summary().ok()?.axis_value(axis, index))
}

mod dump;

/// The workbook a chart edit runs on. Its cells are read from the package
/// the edit is published from, which is opened on first use.
struct Book<'a> {
    file: &'a Xlsx,
    sheet: usize,
    maximum: usize,
    editor: OnceLock<xlsx::Package>,
}

impl<'a> Book<'a> {
    fn new(file: &'a Xlsx, sheet: usize, limits: &SemanticLimits) -> Self {
        Self {
            file,
            sheet,
            maximum: limits.max_snapshot_bytes(),
            editor: OnceLock::new(),
        }
    }

    fn editor(&self) -> Result<&xlsx::Package> {
        if let Some(editor) = self.editor.get() {
            return Ok(editor);
        }
        let editor = self
            .file
            .editor_for_write_with_snapshot_limit(self.maximum)?;
        Ok(self.editor.get_or_init(|| editor))
    }

    fn into_editor(self) -> Result<xlsx::Package> {
        self.editor()?;
        Ok(self.editor.into_inner().expect("opened above"))
    }
}

impl Host for Book<'_> {
    fn format(&self) -> FileFormat {
        FileFormat::Xlsx
    }

    fn sheet(&self, name: Option<&str>) -> Result<Option<Box<dyn Cells + '_>>> {
        let workbook = self.editor()?.workbook();
        let name = name.unwrap_or_else(|| super::node::sheet_name(self.file, self.sheet));
        let date_1904 = matches!(workbook.date_system(), xlsx::DateSystem::Excel1904);
        let Some(sheet) = workbook.sheet(name)? else {
            return Ok(None);
        };
        Ok(Some(Box::new(SheetCells { sheet, date_1904 })))
    }

    fn has_theme(&self) -> Result<bool> {
        Ok(match &self.file.0.owner {
            super::XlsxOwner::Source(workbook) => workbook.has_theme()?,
            super::XlsxOwner::Eager(package) => package.has_theme()?,
        })
    }

    fn chart_count(&self) -> Result<usize> {
        Ok(self.editor()?.chart_count(self.sheet)?)
    }
}

struct SheetCells {
    sheet: xlsx::Worksheet,
    date_1904: bool,
}

fn address(row: u32, column: u32) -> Result<xlsx::Address> {
    xlsx::Address::at(row, column).map_err(|_| {
        error(
            Code::InvalidValue,
            "a chart cell lies outside the worksheet",
        )
    })
}

impl Cells for SheetCells {
    fn name(&self) -> &str {
        self.sheet.name()
    }

    fn stored(&self, row: u32, column: u32) -> Result<Stored> {
        let cell = self.sheet.cell(address(row, column)?)?;
        let Some(cell) = cell.stored() else {
            return Ok(Stored::Empty);
        };
        let value = match cell {
            xlsx::Cell::Value(value) => value,
            xlsx::Cell::Formula(formula) => match formula.cached() {
                Some(cached) => cached.value(),
                None => return Ok(Stored::Empty),
            },
            _ => return Ok(Stored::Empty),
        };
        Ok(match value {
            xlsx::Value::Number(number) => number.as_f64().map_or(Stored::Other, Stored::Number),
            xlsx::Value::Text(text) => Stored::Text(text.as_str().to_owned()),
            xlsx::Value::Bool(value) => Stored::Bool(*value),
            xlsx::Value::Date(_) => {
                match super::sheet::cached_value(cell, "yyyy-mm-dd", self.date_1904) {
                    litchi_core::sheet::CellValue::DateTime(serial) => Stored::Date(Some(serial)),
                    _ => Stored::Date(None),
                }
            },
            _ => Stored::Other,
        })
    }

    fn format_code(&self, row: u32, column: u32) -> Result<String> {
        Ok(match self.sheet.local_style(address(row, column)?)? {
            Some(xlsx::LocalStyle::Shared(style)) => style
                .format()?
                .number_format()
                .code()
                .unwrap_or_default()
                .to_owned(),
            _ => String::new(),
        })
    }
}

impl Xlsx {
    /// The number of ordinary charts on the worksheet at `sheet`.
    pub(super) fn sheet_chart_count(&self, sheet: usize) -> Result<usize> {
        self.0.owner.finish(|| {
            Ok(match &self.0.owner {
                super::XlsxOwner::Source(workbook) => match workbook.sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        worksheet.chart_count()?
                    },
                    _ => 0,
                },
                super::XlsxOwner::Eager(package) => match package.workbook_ref().sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        package.chart_count(sheet)?
                    },
                    _ => 0,
                },
            })
        })
    }

    /// The chart at `index` on the worksheet at `sheet`, read from its part.
    pub(super) fn sheet_chart(
        &self,
        sheet: usize,
        index: usize,
    ) -> Result<Option<Arc<plot::Part>>> {
        let xml = self.0.owner.finish(|| {
            Ok(match &self.0.owner {
                super::XlsxOwner::Source(workbook) => match workbook.sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        worksheet.chart_xml(index)?
                    },
                    _ => None,
                },
                super::XlsxOwner::Eager(package) => match package.workbook_ref().sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        package.chart_xml(sheet, index)?.map(<[u8]>::to_vec)
                    },
                    _ => None,
                },
            })
        })?;
        Ok(xml.map(|xml| {
            Arc::new(plot::Part::new(xml, |xml| {
                xlsx::drawing::edit::plot_properties(xml).ok()
            }))
        }))
    }

    /// Add a chart to a worksheet.
    pub(super) fn add_chart(
        &self,
        parent: &Node<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let Item::Sheet(sheet) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "charts require a worksheet parent",
            ));
        };
        let sheet = sheet.position;
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "chart insertion currently supports end placement",
            ));
        }
        let host = Book::new(self, sheet, limits);
        let chart = new_chart(&host, &CHART_WRITE_TABLE, node.props(), limits)?;
        let source = host.into_editor()?;
        let mut edit = source.edit_charts_with_options(super::feature_write::part_edit_options(
            &source,
            limits.max_snapshot_bytes(),
        ))?;
        let index = edit.add(sheet, &chart.anchor, &chart.name, &chart.xml)?;
        let native = edit.commit()?;
        let native_patch_bytes = native.patch().retained_bytes();
        let target = native.into_package();
        let after = self.adopt_workbook(target.clone());
        Ok((
            Commit::from_metadata(
                self,
                after,
                source,
                target,
                true,
                1,
                native_patch_bytes,
                limits.max_snapshot_bytes(),
            )?,
            Path::from_steps([
                Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
                Step::new("chart").with(Predicate::Index(Position::new(index))),
            ]),
        ))
    }

    /// A `set` on a chart, series or axis path; `None` for other targets.
    pub(super) fn try_set_chart(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path.path().steps().last().is_some_and(|step| {
            ["chart", "series", "axis"]
                .iter()
                .any(|name| step.name().eq_ignore_ascii_case(name))
        }) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let (Item::Chart(item) | Item::Series(item) | Item::Axis(item)) = node.item() else {
            return Ok(None);
        };
        let kind = match node.item() {
            Item::Chart(_) => Target::Chart,
            Item::Series(_) => Target::Series,
            _ => Target::Axis,
        };
        let last = if kind == Target::Chart {
            CHART_WRITE_TABLE.last_values(props)
        } else {
            None
        };
        if last.is_some() {
            use crate::registry::Access;
            use chart::formatting::Field;
            // Existing chart settings take the last value. Check only the
            // extended area paints for repeated writes through aliases.
            let mut assigned = chart::Assigned::default();
            for (key, _) in props.iter() {
                if let Some((i, entry)) = CHART_WRITE_TABLE.lookup(key.as_str())
                    && !assigned.insert(i)
                    && let Access::SetAndAdd(ChartSetter::Format(chart::FormatKey::Formatting(
                        field,
                    ))) = entry.access
                    && matches!(
                        field,
                        Field::ChartFill
                            | Field::ChartAreaFill
                            | Field::PlotFill
                            | Field::ChartBorder
                            | Field::PlotBorder
                    )
                    && item.summary()?.extended
                {
                    return Err(chart::Assigned::duplicate(entry.spec.name, key.as_str()));
                }
            }
        }
        let props = last.as_ref().unwrap_or(props);
        let sheet = node.sheet_position();
        let host = Book::new(self, sheet, limits);
        let change = change(
            &host,
            &CHART_WRITE_TABLE,
            (kind, item.child as usize),
            &item.part,
            props,
            limits,
        )?;
        if matches!(change.scope, Scope::Chart) {
            return self
                .publish_chart(sheet, item, change.edit, &change.geometry, limits)
                .map_err(|e| CHART_WRITE_TABLE.named(e, props))
                .map(Some);
        }

        // A formatting-only child edit needs just the drawing transaction.
        // Select and check the unique chart once for either kind of child.
        let source = host.into_editor()?;
        let mut drawing = source.edit_drawings_with_options(
            super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
        )?;
        let axis_format = matches!(change.scope, Scope::Axes);
        if let Scope::Series(index, formats) = &change.scope {
            drawing.format_series(sheet, item.part.digest, *index, formats)
        } else {
            drawing.format_axes(sheet, item.part.digest, &change.edit.axis_changes)
        }
        .map_err(|err| match err {
            xlsx::Error::Drawing(e) if axis_format => {
                chart::axis::error(e, &change.edit.axis_changes)
            },
            xlsx::Error::Drawing(e) => chart::native(e, change.edit.formats[0].1),
            other => Error::from(other),
        })?;
        let commit = drawing.commit()?;
        let changed = commit.diagnostics().changed();
        let charge = commit.patch().retained_bytes();
        self.publish_with_limit(
            source,
            commit.into_package(),
            changed,
            charge,
            limits.max_snapshot_bytes(),
        )
        .map(Some)
    }

    pub(super) fn add_series(
        &self,
        parent: &Node<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let Item::Chart(item) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "series require a chart parent",
            ));
        };
        let sheet = parent.sheet_position();
        let edit = new_series(&Book::new(self, sheet, limits), &item.part, &node, limits)?;
        let path = Path::from_steps([
            Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
            Step::new("chart").with(Predicate::Index(Position::new(item.chart as usize))),
            Step::new("series").with(Predicate::Index(Position::new(
                item.summary()?.series.len(),
            ))),
        ]);
        Ok((
            self.publish_chart(sheet, item, edit, &Geometry::default(), limits)?,
            path,
        ))
    }

    fn publish_chart(
        &self,
        sheet: usize,
        item: &ChartItem,
        mut edit: ChartEdit,
        geometry: &Geometry,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut native = source.edit_charts_with_options(
            super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
        )?;
        if !geometry.is_empty() {
            let current = self.sheet_chart_anchor(sheet, item.chart as usize)?;
            native.set_anchor(
                sheet,
                item.chart as usize,
                &geometry.resolve(current.as_ref(), FileFormat::Xlsx)?,
            )?;
        }
        let xml = native.chart(sheet, item.chart as usize)?;
        if !edit.formats.is_empty() || !edit.sources.is_empty() || !edit.axis_changes.is_empty() {
            let drawings = source.edit_drawings_with_options(
                super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
            )?;
            if drawings.chart_for_series(sheet, item.part.digest)? != xml {
                return Err(error(
                    Code::UnsupportedCapability,
                    "the chart target is ambiguous",
                ));
            }
        }
        edit.resolve_theme(|| Ok(source.has_theme()?))?;
        if let Some(edited) = edit.apply(xml, false)? {
            native.set(sheet, item.chart as usize, edited.xml)?;
        }
        let commit = native.commit()?;
        let changed = commit.diagnostics().changed();
        let native_patch_bytes = commit.patch().retained_bytes();
        let target = commit.into_package();
        let after = if changed {
            self.adopt_workbook(target.clone())
        } else {
            self.clone()
        };
        Commit::from_metadata(
            self,
            after,
            source,
            target,
            changed,
            1,
            native_patch_bytes,
            limits.max_snapshot_bytes(),
        )
    }

    /// Remove a chart selected by its path; `None` for other targets.
    pub(super) fn try_remove_chart(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path
            .path()
            .steps()
            .last()
            .is_some_and(|step| step.name().eq_ignore_ascii_case("chart"))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::Chart(item) = node.item() else {
            return Ok(None);
        };
        let sheet = node.sheet_position();
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut native = source.edit_charts_with_options(
            super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
        )?;
        native.remove(sheet, item.chart as usize)?;
        let commit = native.commit()?;
        let native_patch_bytes = commit.patch().retained_bytes();
        let target = commit.into_package();
        let after = self.adopt_workbook(target.clone());
        Ok(Some(Commit::from_metadata(
            self,
            after,
            source,
            target,
            true,
            1,
            native_patch_bytes,
            limits.max_snapshot_bytes(),
        )?))
    }
}
