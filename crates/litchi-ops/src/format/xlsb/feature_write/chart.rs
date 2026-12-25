//! Add, change and remove worksheet charts, their series and axes.
//!
//! The keys, cell ranges and defaults are those of the XML workbook. This
//! module resolves the paths, reads the cells and publishes one worksheet
//! drawing transaction.

mod dump;
pub(crate) mod run;

use super::super::XlsbEditor;
use super::super::chart::{CHART_TABLE, ChartItem};
use super::super::node::{Grid, SheetHandle};
use super::*;
use crate::format::chart::{self as shared, ChartEdit};
use crate::format::workbook::chart::{
    self as workbook, Cells, Geometry, Host, Scope, Stored, Target,
};
use litchi_core::sheet::Cell as _;
use xlsb::drawing::edit::{Edit as DrawingEdit, EditOptions};

/// The workbook a chart edit runs on. The editor is opened on first use.
struct Book<'a> {
    file: &'a Xlsb,
    sheet: usize,
    editor: OnceLock<XlsbEditor<'a>>,
    /// Whether the workbook has a theme and how many charts the sheet has,
    /// when a transaction that holds more than the file knows them.
    staged: Option<(bool, usize)>,
    /// Whether a chart took the cached result of a formula.
    read_formula: std::cell::Cell<bool>,
}

impl<'a> Book<'a> {
    fn new(file: &'a Xlsb, sheet: usize) -> Self {
        Self {
            file,
            sheet,
            editor: OnceLock::new(),
            staged: None,
            read_formula: std::cell::Cell::new(false),
        }
    }

    fn staged(file: &'a Xlsb, sheet: usize, staged: (bool, usize)) -> Self {
        Self {
            staged: Some(staged),
            ..Self::new(file, sheet)
        }
    }

    fn editor(&self) -> Result<&xlsb::Package> {
        if let Some(editor) = self.editor.get() {
            return Ok(editor);
        }
        let editor = self.file.editor_for_write()?;
        Ok(self.editor.get_or_init(|| editor))
    }
}

impl Host for Book<'_> {
    fn format(&self) -> FileFormat {
        FileFormat::Xlsb
    }

    fn sheet(&self, name: Option<&str>) -> Result<Option<Box<dyn Cells + '_>>> {
        let handle = match name {
            Some(name) => SheetHandle::named(self.file, name)?,
            None => SheetHandle::at(self.file, self.sheet)?,
        };
        let Some(handle) = handle.filter(SheetHandle::is_grid) else {
            return Ok(None);
        };
        let grid = Grid::from_handle(&handle)?;
        Ok(Some(Box::new(SheetCells {
            handle,
            grid,
            read_formula: &self.read_formula,
        })))
    }

    fn has_theme(&self) -> Result<bool> {
        if let Some((has_theme, _)) = self.staged {
            return Ok(has_theme);
        }
        Ok(shared::has_theme(self.editor()?.opc_package()))
    }

    fn chart_count(&self) -> Result<usize> {
        if let Some((_, count)) = self.staged {
            return Ok(count);
        }
        self.editor()?
            .edit_drawings()
            .and_then(|edit| edit.chart_count(self.sheet))
            .map_err(native)
    }
}

struct SheetCells<'a> {
    handle: SheetHandle,
    grid: Grid,
    read_formula: &'a std::cell::Cell<bool>,
}

impl SheetCells<'_> {
    fn cell(&self, row: u32, column: u32) -> Result<Option<&xlsb::Cell>> {
        self.grid.record((row, column))
    }
}

fn stored(value: &litchi_core::sheet::CellValue) -> Stored {
    use litchi_core::sheet::CellValue;
    match value {
        CellValue::Empty => Stored::Empty,
        CellValue::Bool(value) => Stored::Bool(*value),
        CellValue::Int(value) => Stored::Number(*value as f64),
        CellValue::Float(value) | CellValue::DateTime(value) => Stored::Number(*value),
        CellValue::String(value) => Stored::Text(value.clone()),
        CellValue::Error(_) => Stored::Other,
        CellValue::Formula { cached_value, .. } => {
            cached_value.as_deref().map_or(Stored::Empty, stored)
        },
    }
}

impl Cells for SheetCells<'_> {
    fn name(&self) -> &str {
        self.handle.name()
    }

    fn stored(&self, row: u32, column: u32) -> Result<Stored> {
        let Some(cell) = self.cell(row, column)? else {
            return Ok(Stored::Empty);
        };
        if matches!(cell.value(), litchi_core::sheet::CellValue::Formula { .. }) {
            self.read_formula.set(true);
        }
        Ok(stored(cell.value()))
    }

    fn format_code(&self, row: u32, column: u32) -> Result<String> {
        let Some(cell) = self.cell(row, column)? else {
            return Ok(String::new());
        };
        Ok(self
            .handle
            .style_for_cell(cell)?
            .map_or_else(String::new, |style| style.display_code().to_owned()))
    }
}

/// The node a path names, when its last step is one of `kinds`.
fn chart_node<'f>(
    file: &'f Xlsb,
    target: &TargetArg<'_>,
    kinds: &[&str],
) -> Result<Option<Node<'f>>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let named = path.path().steps().last().is_some_and(|step| {
        kinds
            .iter()
            .any(|kind| step.name().eq_ignore_ascii_case(kind))
    });
    if !named {
        return Ok(None);
    }
    crate::path::resolve::get(&Nav::new(file), path).map(Some)
}

fn edit_drawings(package: &xlsb::Package, limits: &SemanticLimits) -> Result<DrawingEdit> {
    let options = EditOptions::default().max_snapshot_bytes(limits.max_snapshot_bytes());
    package.edit_drawings_with_options(options).map_err(native)
}

fn sheet_step(sheet: usize) -> Step<'static> {
    Step::new("sheet").with(Predicate::Index(Position::new(sheet)))
}

fn chart_step(index: usize) -> Step<'static> {
    Step::new("chart").with(Predicate::Index(Position::new(index)))
}

impl Xlsb {
    pub(in crate::format::xlsb) fn add_chart(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let sheet = parent.sheet_position();
        if parent.element() != Kind::Sheet
            || !SheetHandle::at(self, sheet)?.is_some_and(|handle| handle.is_grid())
        {
            return Err(error(
                Code::UnsupportedType,
                "charts require a worksheet parent",
            ));
        }
        if !matches!(node.placement(), None | Some(NodePlacement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "chart insertion currently supports end placement",
            ));
        }
        let host = Book::new(self, sheet);
        let chart = workbook::new_chart(&host, &CHART_TABLE, node.props(), limits)?;
        let mut edit = edit_drawings(host.editor()?, limits)?;
        let index = edit
            .add_chart(sheet, &chart.anchor, &chart.name, &chart.xml)
            .map_err(authored)?;
        Ok((
            self.publish(
                edit.commit().map_err(native)?,
                1,
                limits.max_snapshot_bytes(),
            )?,
            Path::from_steps([sheet_step(sheet), chart_step(index)]),
        ))
    }

    /// Append a series to a chart.
    pub(in crate::format::xlsb) fn add_series(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let Item::Chart(item) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "series require a chart parent",
            ));
        };
        let sheet = parent.sheet_position();
        let host = Book::new(self, sheet);
        let edit = workbook::new_series(&host, &item.part, node, limits)?;
        let path = Path::from_steps([
            sheet_step(sheet),
            chart_step(item.chart as usize),
            Step::new("series").with(Predicate::Index(Position::new(
                item.summary()?.series.len(),
            ))),
        ]);
        Ok((
            self.publish_chart(&host, item, edit, &Geometry::default(), limits)?,
            path,
        ))
    }

    /// A `set` on a chart, series or axis path; `None` for other targets.
    pub(in crate::format::xlsb) fn try_set_chart(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(node) = chart_node(self, target, &["chart", "series", "axis"])? else {
            return Ok(None);
        };
        let (item, kind) = match node.item() {
            Item::Chart(item) => (item, Target::Chart),
            Item::Series(item) => (item, Target::Series),
            Item::Axis(item) => (item, Target::Axis),
            _ => return Ok(None),
        };
        let last = if kind == Target::Chart {
            CHART_TABLE.last_values(props)
        } else {
            None
        };
        let props = last.as_ref().unwrap_or(props);
        let sheet = node.sheet_position();
        let host = Book::new(self, sheet);
        let change = workbook::change(
            &host,
            &CHART_TABLE,
            (kind, item.child as usize),
            &item.part,
            props,
            limits,
        )?;
        if matches!(change.scope, Scope::Chart) {
            return self
                .publish_chart(&host, item, change.edit, &change.geometry, limits)
                .map_err(|e| CHART_TABLE.named(e, props))
                .map(Some);
        }
        let mut edit = edit_drawings(host.editor()?, limits)?;
        let index = item.chart as usize;
        let axes = &change.edit.axis_changes;
        if let Scope::Series(series, formats) = &change.scope {
            edit.format_chart_series(sheet, index, *series, formats)
        } else {
            edit.format_chart_axes(sheet, index, axes)
        }
        .map_err(|err| match (err, change.edit.formats.first()) {
            (xlsb::package::PackageError::Drawing(e), Some(format)) => shared::native(e, format.1),
            (xlsb::package::PackageError::Drawing(e), None) => shared::axis::error(e, axes),
            (err, Some(format)) => native(err).with_property_wire(format.1),
            (err, None) => native(err),
        })?;
        self.publish(
            edit.commit().map_err(native)?,
            1,
            limits.max_snapshot_bytes(),
        )
        .map(Some)
    }

    fn publish_chart(
        &self,
        host: &Book<'_>,
        item: &ChartItem,
        mut change: ChartEdit,
        geometry: &Geometry,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let (sheet, index) = (host.sheet, item.chart as usize);
        let mut edit = edit_drawings(host.editor()?, limits)?;
        if !geometry.is_empty() {
            let current = edit.chart_anchor(sheet, index).map_err(native)?;
            let anchor = geometry.resolve(current.as_ref(), FileFormat::Xlsb)?;
            edit.move_chart(sheet, index, &anchor).map_err(native)?;
        }
        let formatting = !change.formats.is_empty()
            || !change.sources.is_empty()
            || !change.axis_changes.is_empty();
        change.resolve_theme(|| host.has_theme())?;
        let xml = edit.chart(sheet, index).map_err(native)?.to_vec();
        if let Some(edited) = change.apply(xml, false)? {
            edit.replace_chart(sheet, index, edited.xml, formatting)
                .map_err(native)?;
        }
        self.publish(
            edit.commit().map_err(native)?,
            1,
            limits.max_snapshot_bytes(),
        )
    }

    /// Remove a chart selected by its path; `None` for other targets.
    pub(in crate::format::xlsb) fn try_remove_chart(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(node) = chart_node(self, target, &["chart"])? else {
            return Ok(None);
        };
        let Item::Chart(item) = node.item() else {
            return Ok(None);
        };
        let editor = self.editor_for_write()?;
        let mut edit = edit_drawings(&editor, limits)?;
        edit.remove_chart(node.sheet_position(), item.chart as usize)
            .map_err(native)?;
        self.publish(
            edit.commit().map_err(native)?,
            1,
            limits.max_snapshot_bytes(),
        )
        .map(Some)
    }
}
