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

#[cfg(feature = "xlsb")]
pub(super) use crate::format::xlsb::plot;
#[cfg(not(feature = "xlsb"))]
#[path = "../xlsx_plot.rs"]
pub(super) mod plot;
use std::borrow::Cow;
use std::mem::size_of;
use std::sync::Arc;

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_drawingml::chart::authoring::{Binding, Series};
use litchi_sheet::{COLUMNS, ROWS};
use litchi_xlsx as xlsx;
use xlsx::builder::chart::Anchor;
use xlsx::drawing::edit::{COLUMN_EMU, ROW_EMU};

use super::node::{ChartItem, Item, Node};
use super::write::Commit;
use super::{Nav, Xlsx};
use crate::error::{Code, Error, Result};
use crate::format::chart::{self as shared, AddProps, ChartEdit, Role, Summary};
use crate::new_node::NewNode;
use crate::node::Value;
use crate::node::spec::PropSpec;
use crate::placement::Placement;
use crate::props::Props;
use crate::registry::{Access, Constraint, Entry, Operation};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::{Scalar, ValueType};

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Xlsx)
}

fn staged_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xlsx)
}

fn expanded_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xlsx)
}

#[derive(Debug, Clone, Copy)]
struct StageLedger {
    observed: usize,
    maximum: usize,
}

impl StageLedger {
    const fn new(maximum: usize) -> Self {
        Self {
            observed: 0,
            maximum,
        }
    }

    fn ensure(&self, additional: usize, property: &'static str) -> Result<()> {
        let observed = self.observed.saturating_add(additional);
        if observed > self.maximum {
            return Err(staged_limit(observed, self.maximum).with_property_wire(property));
        }
        Ok(())
    }

    fn add(&mut self, additional: usize, property: &'static str) -> Result<()> {
        self.ensure(additional, property)?;
        self.observed = self.observed.saturating_add(additional);
        Ok(())
    }
}

#[derive(Debug, Clone, Copy)]
struct ExpansionLedger {
    observed: usize,
    maximum: usize,
}

impl ExpansionLedger {
    const fn new(maximum: usize) -> Self {
        Self {
            observed: 0,
            maximum,
        }
    }

    fn add(&mut self, additional: usize, property: &'static str) -> Result<()> {
        let observed = self.observed.saturating_add(additional);
        if observed > self.maximum {
            return Err(expanded_limit(observed, self.maximum).with_property_wire(property));
        }
        self.observed = observed;
        Ok(())
    }
}

fn scalar_text_bytes(scalar: Option<Scalar<'_>>) -> usize {
    match scalar {
        Some(Scalar::Text(value) | Scalar::Token(value)) => value.len(),
        _ => 0,
    }
}

const fn write_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec
}

/// A worksheet chart's readable keys, by index.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartKey {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    SeriesCount,
}

impl ChartKey {
    const ALL: [Self; 6] = [
        Self::ChartType,
        Self::Title,
        Self::Legend,
        Self::Categories,
        Self::CatTitle,
        Self::SeriesCount,
    ];

    pub(crate) fn at(index: usize) -> Option<Self> {
        Self::ALL.get(index).copied()
    }
}

/// A worksheet chart (`/Sheet1/chart[N]`), read from its chart part.
pub(crate) const CHART_PROPS: &[PropSpec] = &[
    PropSpec::new("chartType", ValueType::Text),
    PropSpec::new("title", ValueType::Text),
    PropSpec::new("legend", ValueType::Text),
    PropSpec::new("categories", ValueType::Text),
    PropSpec::new("catTitle", ValueType::Text),
    PropSpec::new("seriesCount", ValueType::Int),
];

const _: () = assert!(ChartKey::ALL.len() == CHART_PROPS.len());

pub(crate) const SERIES_PROPS: &[PropSpec] = shared::SERIES_PROPS;

/// A chart axis (`/Sheet1/chart[N]/axis[@role=ROLE]`).
pub(crate) use shared::axis::PROPS as AXIS_PROPS;

/// Chart assignments.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ChartSetter {
    ChartType,
    Title,
    Legend,
    Categories,
    CatTitle,
    Data,
    DataRange,
    Anchor,
    AxisTitle,
    Name,
    X,
    Y,
    Width,
    Height,
    /// A formatting key ([`shared::FORMAT_PROPS`]).
    Format(shared::FormatKey),
    /// `series{N}`, by its zero-based number.
    Numbered(u8),
    /// `series{N}.name`, `.values` or `.color`, by the zero-based number.
    Dotted(u8, shared::SeriesField),
}

// The outer grid edges have no following cell. Use a full cell offset
// on the last marker, with the same units as other worksheet drawings.
fn chart_bounds([x, y, width, height]: [u32; 4], ranged: bool) -> Result<Anchor> {
    let col = x.saturating_add(width);
    let row = y.saturating_add(height);
    if x >= COLUMNS || y >= ROWS || col > COLUMNS || row > ROWS {
        return Err(
            error(Code::OutOfRange, "the chart extends past the worksheet")
                .with_property_wire(if ranged { "anchor" } else { "width" }),
        );
    }
    let mut anchor = Anchor::new(x, y, col, row);
    if col == COLUMNS {
        anchor.to_col -= 1;
        anchor.to_col_offset = COLUMN_EMU;
    }
    if row == ROWS {
        anchor.to_row -= 1;
        anchor.to_row_offset = ROW_EMU;
    }
    Ok(anchor)
}

const CELL_SPAN: Constraint = Constraint::Int {
    min: 1,
    max: 16_384,
};
const CELL_ORIGIN: Constraint = Constraint::Int {
    min: 0,
    max: 1_048_575,
};

const fn entry(
    spec: PropSpec,
    access: Access<ChartSetter>,
    constraint: Constraint,
    clear: bool,
) -> Entry<ChartSetter> {
    Entry {
        spec,
        access,
        constraint,
        clear,
    }
}

const CHART_BASE_COUNT: usize = 15;
const CHART_FORMAT_START: usize = CHART_BASE_COUNT;
const CHART_NUMBERED_START: usize = CHART_FORMAT_START + shared::FORMAT_PROPS.len();
const CHART_DOTTED_START: usize = CHART_NUMBERED_START + shared::NUMBERED_SERIES_PROPS.len();
const CHART_WRITE_COUNT: usize = CHART_DOTTED_START + shared::DOTTED_SERIES_PROPS.len();
const _: () = assert!(
    CHART_WRITE_COUNT <= shared::MAX_TABLE,
    "chart adds track assignments in an Assigned set"
);

const fn chart_entries() -> [Entry<ChartSetter>; CHART_WRITE_COUNT] {
    let base: [Entry<ChartSetter>; CHART_BASE_COUNT] = [
        entry(
            CHART_PROPS[0],
            Access::SetAndAdd(ChartSetter::ChartType),
            Constraint::None,
            false,
        ),
        entry(
            CHART_PROPS[1],
            Access::SetAndAdd(ChartSetter::Title),
            Constraint::None,
            true,
        ),
        entry(
            CHART_PROPS[2],
            Access::SetAndAdd(ChartSetter::Legend),
            Constraint::None,
            false,
        ),
        entry(
            CHART_PROPS[3],
            Access::SetAndAdd(ChartSetter::Categories),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            CHART_PROPS[4],
            Access::SetAndAdd(ChartSetter::CatTitle),
            Constraint::None,
            true,
        ),
        Entry::read(CHART_PROPS[5]),
        entry(
            write_only("data", ValueType::Text),
            Access::SetAndAdd(ChartSetter::Data),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            write_only("dataRange", ValueType::Text),
            Access::Add(ChartSetter::DataRange),
            Constraint::NotEmpty,
            false,
        ),
        entry(
            write_only("axisTitle", ValueType::Text),
            Access::SetAndAdd(ChartSetter::AxisTitle),
            Constraint::None,
            true,
        ),
        entry(
            write_only("name", ValueType::Text),
            Access::Add(ChartSetter::Name),
            Constraint::None,
            false,
        ),
        entry(
            PropSpec::new("x", ValueType::Int),
            Access::SetAndAdd(ChartSetter::X),
            CELL_ORIGIN,
            false,
        ),
        entry(
            PropSpec::new("y", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Y),
            CELL_ORIGIN,
            false,
        ),
        entry(
            PropSpec::new("width", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Width),
            CELL_SPAN,
            false,
        ),
        entry(
            PropSpec::new("height", ValueType::Int),
            Access::SetAndAdd(ChartSetter::Height),
            Constraint::Int {
                min: 1,
                max: 1_048_576,
            },
            false,
        ),
        entry(
            write_only("anchor", ValueType::Text),
            Access::SetAndAdd(ChartSetter::Anchor),
            Constraint::NotEmpty,
            false,
        ),
    ];
    let mut entries = [base[0]; CHART_WRITE_COUNT];
    let mut index = 0;
    while index < CHART_BASE_COUNT {
        entries[index] = base[index];
        index += 1;
    }
    let mut format = 0;
    while format < shared::FORMAT_PROPS.len() {
        let (key, spec) = shared::FORMAT_PROPS[format];
        entries[CHART_FORMAT_START + format] = entry(
            spec,
            Access::SetAndAdd(ChartSetter::Format(key)),
            Constraint::None,
            false,
        );
        format += 1;
    }
    let mut number = 0;
    while number < shared::NUMBERED_SERIES_PROPS.len() {
        entries[CHART_NUMBERED_START + number] = entry(
            shared::NUMBERED_SERIES_PROPS[number],
            Access::SetAndAdd(ChartSetter::Numbered(number as u8)),
            Constraint::NotEmpty,
            false,
        );
        number += 1;
    }
    let mut dotted = 0;
    while dotted < shared::DOTTED_SERIES_PROPS.len() {
        let field = shared::SERIES_FIELDS[dotted % 3];
        let setter = ChartSetter::Dotted((dotted / 3) as u8, field);
        entries[CHART_DOTTED_START + dotted] = entry(
            shared::DOTTED_SERIES_PROPS[dotted],
            // A series' name, values and color are also settable on the
            // chart (OfficeCLI's chart-level `set`).
            Access::SetAndAdd(setter),
            Constraint::NotEmpty,
            false,
        );
        dotted += 1;
    }
    entries
}

pub(crate) static CHART_WRITE_TABLE: crate::format::chart::ChartTable<
    ChartSetter,
    CHART_WRITE_COUNT,
    10,
> = shared::chart_table(chart_entries(), &[], CHART_FORMAT_START);

pub(crate) const CHART_CAPABILITY_PROPS: &[PropSpec] = &CHART_WRITE_TABLE.props;

pub(crate) const SERIES_CAPABILITY_PROPS: &[PropSpec] = SERIES_PROPS;

pub(crate) use shared::axis::PROPS as AXIS_CAPABILITY_PROPS;

fn text(value: Option<Scalar<'_>>) -> Option<String> {
    match value {
        Some(Scalar::Text(value) | Scalar::Token(value)) => Some(value.to_owned()),
        _ => None,
    }
}

fn int(value: Option<Scalar<'_>>) -> u32 {
    match value {
        Some(Scalar::Int(value)) => u32::try_from(value).unwrap_or(0),
        _ => 0,
    }
}

/// The value of the chart write table's entry at `index`: a chart key, the
/// anchor's cell geometry, or a formatting key read back from the chart.
pub(crate) fn chart_value_at(
    summary: &Summary,
    cells: Option<[u32; 4]>,
    index: usize,
) -> Option<Value<'static>> {
    if let Some(key) = ChartKey::at(index) {
        return chart_value(summary, key);
    }
    match index {
        10..=13 => {
            let cells = cells?;
            Some(Value::Int(i64::from(cells[index - 10])))
        },
        _ => {
            let format = index.checked_sub(CHART_FORMAT_START)?;
            let (key, _) = shared::FORMAT_PROPS.get(format)?;
            summary.format(*key)
        },
    }
}

/// The value of a chart node's key.
pub(crate) fn chart_value(summary: &Summary, key: ChartKey) -> Option<Value<'static>> {
    match key {
        ChartKey::ChartType => summary
            .chart_type()
            .map(|name| Value::Text(Cow::Owned(name))),
        ChartKey::Title => summary
            .title
            .clone()
            .map(|title| Value::Text(Cow::Owned(title))),
        ChartKey::Legend => Some(Value::Text(Cow::Borrowed(shared::legend_name(
            summary.legend,
        )))),
        ChartKey::Categories => summary
            .categories()
            .map(|categories| Value::Text(Cow::Owned(categories.join(",")))),
        ChartKey::CatTitle => summary
            .axis(Role::Category)
            .and_then(|axis| axis.title.clone())
            .map(|title| Value::Text(Cow::Owned(title))),
        ChartKey::SeriesCount => Some(Value::Int(
            i64::try_from(summary.series.len()).unwrap_or(i64::MAX),
        )),
    }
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

    /// The two-cell anchor of the chart at `index` on the worksheet at
    /// `sheet`, as OfficeCLI's cell geometry `[x, y, width, height]`; read
    /// only when a view or a geometry `set` needs it.
    pub(super) fn sheet_chart_cells(&self, sheet: usize, index: usize) -> Result<Option<[u32; 4]>> {
        let anchor = self.0.owner.finish(|| {
            Ok(match &self.0.owner {
                super::XlsxOwner::Source(workbook) => match workbook.sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        worksheet.chart_anchor(index)?
                    },
                    _ => None,
                },
                super::XlsxOwner::Eager(package) => match package.workbook_ref().sheet(sheet)? {
                    Some(worksheet) if worksheet.kind() == xlsx::WorksheetKind::Worksheet => {
                        package.chart_anchor(sheet, index)?
                    },
                    _ => None,
                },
            })
        })?;
        Ok(anchor.map(|anchor| {
            [
                anchor.from_col,
                anchor.from_row,
                anchor.to_col.saturating_sub(anchor.from_col)
                    + u32::from(anchor.to_col == COLUMNS - 1 && anchor.to_col_offset == COLUMN_EMU),
                anchor.to_row.saturating_sub(anchor.from_row)
                    + u32::from(anchor.to_row == ROWS - 1 && anchor.to_row_offset == ROW_EMU),
            ]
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
        let mut props = AddProps::default();
        let mut staged = StageLedger::new(limits.max_staged_bytes());
        let mut expanded = ExpansionLedger::new(limits.max_expanded_targets());
        expanded.add(1, "chart")?;
        let mut range = None;
        let mut name = None;
        let mut origin = [0_u32; 2];
        let mut span = [8_u32, 15];
        let mut placement = None;
        let mut assigned = shared::Assigned::default();
        // `series{N}.values` given as a cell range, on any sheet:
        // the series number and the range's absolute reference.
        let mut references = Vec::new();
        let mut edits = ChartEdit::default();
        // Range-backed series are admitted before the native workbook is
        // promoted.  The promoted owner is then reused for every range read
        // and for the final chart edit.
        let mut range_series: Vec<(usize, String, &'static str)> = Vec::new();
        let mut numbers: Vec<usize> = Vec::new();
        for (key, value) in node.props().iter() {
            let (index, entry) = CHART_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            if !assigned.insert(index) {
                return Err(error(
                    Code::InvalidArgument,
                    "a chart property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            let entry = shared::axis::input(&entry);
            entry.prepare(Operation::Add, value, |setter, scalar| {
                match setter {
                    ChartSetter::ChartType => {
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        props.variant = Some(shared::parse_variant(&value)?);
                    },
                    ChartSetter::Title => {
                        let value = text(scalar);
                        staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                        props.title = value;
                    },
                    ChartSetter::Legend => {
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        props.legend = Some(shared::parse_legend(&value)?);
                    },
                    ChartSetter::Categories => {
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        props.categories = Some(shared::parse_list(&value, "categories")?);
                    },
                    ChartSetter::CatTitle => {
                        let value = text(scalar);
                        staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                        props.category_axis_title = value;
                    },
                    ChartSetter::AxisTitle => {
                        let value = text(scalar);
                        staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                        props.value_axis_title = value;
                    },
                    ChartSetter::Data => {
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        props.data = Some(shared::parse_data(&value)?);
                    },
                    ChartSetter::DataRange => {
                        let value = text(scalar);
                        staged.add(value.as_ref().map_or(0, String::len), entry.spec.name)?;
                        range = value;
                    },
                    ChartSetter::Name => {
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        if value.contains('\0') {
                            return Err(error(Code::InvalidValue, "the name contains NUL")
                                .with_property_wire("name"));
                        }
                        name = Some(value);
                    },
                    ChartSetter::Anchor => {
                        staged.add(scalar_text_bytes(scalar), "anchor")?;
                        placement = Some(super::feature_write::chart_anchor(
                            text(scalar).unwrap_or_default(),
                        )?);
                    },
                    ChartSetter::X => origin[0] = int(scalar),
                    ChartSetter::Y => origin[1] = int(scalar),
                    ChartSetter::Width => span[0] = int(scalar),
                    ChartSetter::Height => span[1] = int(scalar),
                    ChartSetter::Format(key) => {
                        staged.add(scalar_text_bytes(scalar), entry.spec.name)?;
                        props.format(key, scalar)?;
                    },
                    ChartSetter::Numbered(number) => {
                        numbers.push(usize::from(number) + 1);
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        props.numbered_series(usize::from(number) + 1, &value)?;
                    },
                    ChartSetter::Dotted(number, field) => {
                        let number = usize::from(number) + 1;
                        let value = text(scalar).unwrap_or_default();
                        staged.add(value.len(), entry.spec.name)?;
                        if field != shared::SeriesField::Color {
                            numbers.push(number);
                        }
                        if field == shared::SeriesField::Values && is_range(&value) {
                            range_series.push((number, value, entry.spec.name));
                        } else {
                            props.dotted_series(number, field, &value)?;
                        }
                    },
                }
                Ok(())
            })?;
        }
        if let Some([x, y, w, h]) = placement {
            origin = [x, y];
            span = [w, h];
        }
        if range.is_some() && props.data.is_some() {
            return Err(error(
                Code::InvalidArgument,
                "a chart takes data or dataRange, not both",
            )
            .with_property_wire("dataRange"));
        }
        // Admit the range shape and its minimum logical payload before
        // promotion or any worksheet cell is materialized.  The exact text
        // and reference charge is checked again while the promoted owner is
        // read below.
        for (_, range, key) in &range_series {
            Self::admit_series_range(range, key, &mut expanded, &staged)?;
        }
        if let Some(range) = range.as_deref() {
            Self::admit_data_range(range, &mut expanded, &staged)?;
        }
        let source = if range_series.is_empty() && range.is_none() {
            None
        } else {
            Some(self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?)
        };
        if let Some(source) = source.as_ref() {
            for (number, range, key) in range_series {
                let cache = self.series_range(source, sheet, &range, key, &mut staged)?;
                let dense = shared::join_values(&cache.numbers(key)?);
                props.dotted_series(number, shared::SeriesField::Values, &dense)?;
                references.push((number, cache, key));
            }
        }
        let binding = match range {
            Some(range) => Some(self.read_range(
                source.as_ref().expect("dataRange promoted source"),
                sheet,
                &range,
                &mut props,
                &mut staged,
                &mut edits,
            )?),
            None => None,
        };
        if !references.is_empty() {
            let kind = props.variant.map_or(
                litchi_drawingml::chart::authoring::Kind::Column,
                |variant| variant.kind,
            );
            if binding.is_some()
                || !matches!(
                    kind,
                    litchi_drawingml::chart::authoring::Kind::Column
                        | litchi_drawingml::chart::authoring::Kind::Bar
                        | litchi_drawingml::chart::authoring::Kind::Line
                        | litchi_drawingml::chart::authoring::Kind::Area
                        | litchi_drawingml::chart::authoring::Kind::Pie
                        | litchi_drawingml::chart::authoring::Kind::Doughnut
                        | litchi_drawingml::chart::authoring::Kind::Radar
                        | litchi_drawingml::chart::authoring::Kind::Combo
                )
            {
                return Err(error(
                    Code::UnsupportedCapability,
                    "a series bound to a cell range is authored for category charts without dataRange",
                )
                .with_property_wire(references[0].2)
                .with_suggestion("give the values inline (1,2,3), or bind a worksheet range with dataRange"));
            }
        }
        numbers.sort_unstable();
        numbers.dedup();
        props.resolve_theme(|| {
            Ok(match &self.0.owner {
                super::XlsxOwner::Source(w) => w.has_theme()?,
                super::XlsxOwner::Eager(p) => p.has_theme()?,
            })
        })?;
        let (mut spec, axes, formatting) = props.into_chart()?;
        for (number, cache, key) in references {
            let index = numbers.iter().position(|held| *held == number).unwrap_or(0);
            edits.source(index as u32, key, cache);
        }
        if let Some(binding) = binding {
            spec = spec.with_binding(binding);
            spec.validate().map_err(|error| {
                Error::new(Code::InvalidValue, error.to_string()).with_property_wire("dataRange")
            })?;
        }
        let xml = spec
            .to_xml(None)
            .and_then(|xml| litchi_drawingml::chart::edit::apply_worksheet_axis_changes(xml, &axes))
            .map_err(|error| {
                Error::new(Code::InvalidValue, error.to_string()).with_property_wire("data")
            })?;
        let xml = if edits.sources.is_empty() {
            xml
        } else {
            edits
                .apply(xml, false)?
                .ok_or_else(|| error(Code::InvalidValue, "worksheet chart references unchanged"))?
                .xml
        };
        let xml = match formatting {
            Some(change) => change
                .format
                .apply(&xml)
                .map_err(|e| shared::native(e, change.property()))?,
            None => xml,
        };
        let anchor = chart_bounds(
            [origin[0], origin[1], span[0], span[1]],
            placement.is_some(),
        )?;
        let source = match source {
            Some(source) => source,
            None => self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?,
        };
        let name = match name.or_else(|| spec.title().map(str::to_owned)) {
            Some(name) => name,
            // Counting reads the sheet's drawing: only for an unnamed chart.
            None => format!("Chart {}", source.chart_count(sheet)? + 1),
        };
        let mut edit = source.edit_charts_with_options(super::feature_write::part_edit_options(
            &source,
            limits.max_snapshot_bytes(),
        ))?;
        let index = edit.add(sheet, &anchor, &name, &xml)?;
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

    fn range_cell_count(rect: &xlsx::Rect) -> Option<(usize, usize, usize)> {
        let rows = usize::try_from(rect.end().0.saturating_sub(rect.start().row().get())).ok()?;
        let columns =
            usize::try_from(rect.end().1.saturating_sub(rect.start().column().get())).ok()?;
        let cells = rows.checked_mul(columns)?;
        Some((rows, columns, cells))
    }

    fn admit_series_range(
        range: &str,
        key: &'static str,
        expanded: &mut ExpansionLedger,
        staged: &StageLedger,
    ) -> Result<()> {
        let range = range.trim();
        let rect = range
            .rsplit_once('!')
            .map_or(range, |(_, cells)| cells)
            .replace('$', "")
            .parse::<xlsx::Rect>()
            .map_err(|_| {
                Error::new(Code::InvalidValue, "the series range is not an A1 range")
                    .with_property_wire(key)
                    .with_format(FileFormat::Xlsx)
            })?;
        let (rows, columns, cells) = Self::range_cell_count(&rect)
            .ok_or_else(|| expanded_limit(usize::MAX, expanded.maximum))?;
        if rows != 1 && columns != 1 {
            return Err(Error::new(
                Code::InvalidValue,
                "the series range is one row or one column",
            )
            .with_property_wire(key)
            .with_format(FileFormat::Xlsx));
        }
        // Every selected cell contributes at least one byte to the rendered
        // numeric payload.  The exact rendered string and absolute reference are
        // charged again once the worksheet owner has been promoted.
        expanded.add(cells, key)?;
        staged.ensure(cells, key)?;
        Ok(())
    }

    fn admit_data_range(
        range: &str,
        expanded: &mut ExpansionLedger,
        staged: &StageLedger,
    ) -> Result<()> {
        let range = range.trim();
        let rect = range
            .rsplit_once('!')
            .map_or(range, |(_, cells)| cells)
            .replace('$', "")
            .parse::<xlsx::Rect>()
            .map_err(|_| {
                Error::new(Code::InvalidValue, "dataRange is not an A1 range")
                    .with_property_wire("dataRange")
                    .with_format(FileFormat::Xlsx)
            })?;
        let (rows, columns, cells) = Self::range_cell_count(&rect)
            .ok_or_else(|| expanded_limit(usize::MAX, expanded.maximum))?;
        if rows <= 1 || columns <= 1 {
            return Err(Error::new(
                Code::InvalidValue,
                "dataRange needs a header row, a category column and at least one value",
            )
            .with_property_wire("dataRange")
            .with_format(FileFormat::Xlsx));
        }
        expanded.add(cells, "dataRange")?;
        let value_cells = rows
            .saturating_sub(1)
            .saturating_mul(columns.saturating_sub(1));
        let observed = value_cells
            .checked_mul(size_of::<f64>())
            .ok_or_else(|| staged_limit(usize::MAX, staged.maximum))?;
        staged.ensure(observed, "dataRange")?;
        Ok(())
    }

    /// Read the values of a `series{N}.values` cell range (`Sheet1!B2:B13`,
    /// `'My Data'!$C$1:$C$4` or `B2:B5` on the chart's sheet):
    /// including the number format and the position of every blank cell.
    fn series_range(
        &self,
        package: &xlsx::Package,
        sheet: usize,
        range: &str,
        key: &'static str,
        staged: &mut StageLedger,
    ) -> Result<shared::RangeCache> {
        let invalid = |message: &'static str| {
            Error::new(Code::InvalidValue, message)
                .with_property_wire(key)
                .with_format(FileFormat::Xlsx)
        };
        let range = range.trim();
        let (sheet_name, cells) = match range.rsplit_once('!') {
            Some((name, cells)) => {
                let name = name.trim();
                let name = match name
                    .strip_prefix('\'')
                    .and_then(|name| name.strip_suffix('\''))
                {
                    Some(quoted) => quoted.replace("''", "'"),
                    None => name.to_owned(),
                };
                (name, cells)
            },
            None => (super::node::sheet_name(self, sheet).to_owned(), range),
        };
        let rect = cells
            .replace('$', "")
            .parse::<xlsx::Rect>()
            .map_err(|_| invalid("the series range is not an A1 range"))?;
        let (first_row, first_column) = (rect.start().row().get(), rect.start().column().get());
        let (last_row, last_column) = (
            rect.end().0.saturating_sub(1),
            rect.end().1.saturating_sub(1),
        );
        if first_row != last_row && first_column != last_column {
            return Err(invalid("the series range is one row or one column"));
        }
        Self::range_cell_count(&rect).ok_or_else(|| staged_limit(usize::MAX, staged.maximum))?;
        let workbook = package.workbook();
        let worksheet = workbook
            .sheet(sheet_name.as_str())?
            .ok_or_else(|| invalid("the series range names no worksheet"))?;
        Self::cache(
            &worksheet,
            workbook.date_system(),
            (first_row, first_column),
            (last_row, last_column),
            key,
            staged,
        )
    }

    fn cache(
        worksheet: &xlsx::Worksheet,
        dates: xlsx::DateSystem,
        (first_row, first_column): (u32, u32),
        (last_row, last_column): (u32, u32),
        key: &'static str,
        staged: &mut StageLedger,
    ) -> Result<shared::RangeCache> {
        let mut cache = shared::RangeCache::default();
        let mut numeric = true;
        for row in first_row..=last_row {
            for col in first_column..=last_column {
                let at = xlsx::Address::at(row, col)
                    .map_err(|_| error(Code::InvalidValue, "invalid series address"))?;
                let cell = worksheet.cell(at)?;
                let stored = match cell.stored() {
                    Some(xlsx::Cell::Value(v)) => Some(v),
                    Some(xlsx::Cell::Formula(f)) => f.cached().map(|c| c.value()),
                    _ => None,
                };
                let point = match stored {
                    None => String::new(),
                    Some(xlsx::Value::Date(_)) => {
                        let serial = cell.stored().map(|c| {
                            super::sheet::cached_value(
                                c,
                                "yyyy-mm-dd",
                                matches!(dates, xlsx::DateSystem::Excel1904),
                            )
                        });
                        match serial {
                            Some(litchi_core::sheet::CellValue::DateTime(n)) => n.to_string(),
                            _ => {
                                return Err(error(
                                    Code::InvalidValue,
                                    "invalid date in chart range",
                                )
                                .with_property_wire(key));
                            },
                        }
                    },
                    Some(v) if key == "categories" => {
                        let (label, n) = cell_value(v, staged)?;
                        numeric &= label.is_none();
                        label
                            .or_else(|| n.map(|v| v.to_string()))
                            .unwrap_or_default()
                    },
                    Some(v) => match cell_number(v) {
                        Some(n) if n.is_finite() => n.to_string(),
                        _ if matches!(key, "values" | "bubbleSizeRef") => {
                            return Err(error(Code::InvalidValue, "expected numeric series data")
                                .with_property_wire(key));
                        },
                        _ => "0".into(),
                    },
                };
                let mut code = match worksheet.local_style(at)? {
                    Some(xlsx::LocalStyle::Shared(style)) if !point.is_empty() => style
                        .format()?
                        .number_format()
                        .code()
                        .unwrap_or_default()
                        .to_owned(),
                    _ => String::new(),
                };
                if matches!(stored, Some(xlsx::Value::Date(_)))
                    && (code.is_empty() || code == "General")
                {
                    code = "yyyy-mm-dd".into();
                }
                staged.add(
                    point.len() + code.len() + usize::from(!cache.points.is_empty()),
                    key,
                )?;
                cache.points.push(point);
                cache.formats.push(code);
            }
        }
        if !numeric {
            cache.formats.clear();
        }
        let column = |index: u32| litchi_drawingml::chart::authoring::column_name(index as usize);
        let reference = if first_row == last_row && first_column == last_column {
            format!(
                "{}!${}${}",
                quote_sheet(worksheet.name()),
                column(first_column),
                first_row + 1
            )
        } else {
            format!(
                "{}!${}${}:${}${}",
                quote_sheet(worksheet.name()),
                column(first_column),
                first_row + 1,
                column(last_column),
                last_row + 1
            )
        };
        staged.add(reference.len(), key)?;
        cache.formula = Some(reference);
        Ok(cache)
    }

    /// Read `Sheet!A1:E13`: series names in the first row, categories in the
    /// first column, values below; the chart refers to these cells.
    fn read_range(
        &self,
        package: &xlsx::Package,
        sheet: usize,
        range: &str,
        props: &mut AddProps,
        staged: &mut StageLedger,
        edits: &mut ChartEdit,
    ) -> Result<Binding> {
        let invalid = |message: &'static str| {
            Error::new(Code::InvalidValue, message)
                .with_property_wire("dataRange")
                .with_format(FileFormat::Xlsx)
        };
        let range = range.trim();
        let (sheet_name, cells) = match range.rsplit_once('!') {
            Some((name, cells)) => (name.trim_matches('\'').replace("''", "'"), cells),
            None => (super::node::sheet_name(self, sheet).to_owned(), range),
        };
        let rect = cells
            .replace('$', "")
            .parse::<xlsx::Rect>()
            .map_err(|_| invalid("dataRange is not an A1 range"))?;
        let workbook = package.workbook();
        let worksheet = workbook
            .sheet(sheet_name.as_str())?
            .ok_or_else(|| invalid("dataRange names no worksheet"))?;
        let (first_row, first_column) = (rect.start().row().get(), rect.start().column().get());
        // `end` is exclusive.
        let (last_row, last_column) = (
            rect.end().0.saturating_sub(1),
            rect.end().1.saturating_sub(1),
        );
        if last_row <= first_row || last_column <= first_column {
            return Err(invalid(
                "dataRange needs a header row, a category column and at least one value",
            ));
        }
        let (rows, columns, _) = Self::range_cell_count(&rect)
            .ok_or_else(|| staged_limit(usize::MAX, staged.maximum))?;
        let value_cells = rows
            .saturating_sub(1)
            .saturating_mul(columns.saturating_sub(1));
        let minimum_values = value_cells
            .checked_mul(size_of::<f64>())
            .ok_or_else(|| staged_limit(usize::MAX, staged.maximum))?;
        staged.ensure(minimum_values, "dataRange")?;
        let cell = |row: u32,
                    column: u32,
                    staged: &StageLedger|
         -> Result<(Option<String>, Option<f64>)> {
            let address = xlsx::Address::at(row, column)
                .map_err(|_| invalid("dataRange is outside the worksheet"))?;
            Ok(match worksheet.cell(address)?.stored() {
                Some(xlsx::Cell::Value(value)) => cell_value(value, staged)?,
                Some(xlsx::Cell::Formula(formula)) => formula
                    .cached()
                    .map_or(Ok((None, None)), |cache| cell_value(cache.value(), staged))?,
                _ => (None, None),
            })
        };
        let column_cache = |col, key, staged: &mut StageLedger| {
            Self::cache(
                &worksheet,
                workbook.date_system(),
                (first_row + 1, col),
                (last_row, col),
                key,
                staged,
            )
        };
        let categories = if props.categories.is_none() {
            Some(column_cache(first_column, "categories", staged)?)
        } else {
            None
        };
        let classic = props.variant.is_none_or(|v| {
            !v.kind.is_extended()
                && !matches!(
                    v.kind,
                    litchi_drawingml::chart::authoring::Kind::Scatter
                        | litchi_drawingml::chart::authoring::Kind::Bubble
                )
        });
        let mut series = Vec::new();
        for column in first_column + 1..=last_column {
            let (header, value) = cell(first_row, column, staged)?;
            let name = header
                .or_else(|| value.map(|value| value.to_string()))
                .unwrap_or_else(|| format!("Series {}", column - first_column));
            staged.add(name.len(), "dataRange")?;
            let cache = column_cache(column, "dataRange", staged)?;
            let index = column - first_column - 1;
            staged.add(cache.points.len() * size_of::<f64>(), "dataRange")?;
            series.push(Series::new(name, cache.numbers("dataRange")?));
            if classic {
                if cache.points.iter().any(String::is_empty)
                    || cache
                        .formats
                        .iter()
                        .any(|c| !c.is_empty() && c != "General")
                {
                    edits.source(index, "dataRange", cache);
                }
                if let Some(labels) = &categories
                    && (!labels.formats.is_empty() || labels.points.iter().any(String::is_empty))
                {
                    edits.source(index, "categories", labels.clone());
                }
            }
        }
        if let Some(cache) = categories {
            props.categories = Some(cache.points);
        }
        props.data = Some(series);
        let sheet_name = worksheet.name().to_owned();
        staged.add(sheet_name.len(), "dataRange")?;
        Ok(Binding::Sheet {
            sheet: sheet_name,
            row: first_row as usize,
            column: first_column as usize,
        })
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
        let mut edit = ChartEdit::default();
        let mut staged = StageLedger::new(limits.max_staged_bytes());
        let mut expanded = ExpansionLedger::new(limits.max_expanded_targets());
        expanded.add(1, "chart")?;
        if matches!(node.item(), Item::Axis(_)) {
            staged.add(size_of::<litchi_sheet::drawing::plot::Change>(), "axis")?;
        }
        if matches!(node.item(), Item::Series(_)) {
            staged.add(size_of::<litchi_sheet::drawing::plot::Change>(), "series")?;
            for (_, value) in props.iter() {
                staged.add(
                    value
                        .as_text()
                        .map_or_else(|| value.to_string().len(), str::len),
                    "series",
                )?;
            }
        }
        let mut geometry = [None::<u32>; 4];
        let mut placement = None;
        let summary = || item.summary();
        for (key, value) in props.iter() {
            match node.item() {
                Item::Chart(_) => {
                    let (_, entry) = CHART_WRITE_TABLE
                        .resolve(key.as_str())
                        .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
                    let name = entry.spec.name;
                    let entry = shared::axis::input(&entry);
                    entry.prepare(Operation::Set, value, |setter, scalar| {
                        staged.add(scalar_text_bytes(scalar), name)?;
                        match setter {
                            ChartSetter::Title => edit.title = Some(text(scalar)),
                            ChartSetter::Legend => {
                                edit.legend =
                                    Some(shared::parse_legend(&text(scalar).unwrap_or_default())?);
                            },
                            ChartSetter::Categories => {
                                edit.categories = Some(shared::parse_list(
                                    &text(scalar).unwrap_or_default(),
                                    "categories",
                                )?);
                            },
                            ChartSetter::CatTitle | ChartSetter::AxisTitle => {
                                let role = if matches!(setter, ChartSetter::CatTitle) {
                                    Role::Category
                                } else {
                                    Role::Value
                                };
                                let summary = summary()?;
                                let axis = summary.axis(role).ok_or_else(|| {
                                    error(Code::UnsupportedCapability, "the chart has no such axis")
                                        .with_property_wire(name)
                                })?;
                                edit.axis_titles.push((axis.id, text(scalar)));
                            },
                            ChartSetter::Numbered(n) => {
                                edit.numbered_set(summary()?, n, text(scalar).unwrap_or_default())?
                            },
                            ChartSetter::Dotted(number, field) => edit.dotted_series(
                                summary()?,
                                usize::from(number) + 1,
                                field,
                                text(scalar),
                            )?,
                            ChartSetter::ChartType => {
                                edit.chart_type(summary()?, &text(scalar).unwrap_or_default())?;
                            },
                            ChartSetter::Data => {
                                edit.data(summary()?, &text(scalar).unwrap_or_default())?;
                            },
                            ChartSetter::Format(key) => {
                                edit.format(summary()?, key, name, scalar)?
                            },
                            ChartSetter::Anchor => {
                                placement = Some(super::feature_write::chart_anchor(
                                    text(scalar).unwrap_or_default(),
                                )?)
                            },
                            ChartSetter::X => geometry[0] = Some(int(scalar)),
                            ChartSetter::Y => geometry[1] = Some(int(scalar)),
                            ChartSetter::Width => geometry[2] = Some(int(scalar)),
                            ChartSetter::Height => geometry[3] = Some(int(scalar)),
                            ChartSetter::DataRange | ChartSetter::Name => {
                                unreachable!("chart set admission")
                            },
                        }
                        Ok(())
                    })?;
                },
                Item::Series(_) => {
                    let index = item
                        .summary()?
                        .series
                        .get(item.child as usize)
                        .map(|series| series.index)
                        .ok_or_else(|| error(Code::PathNotFound, "the series is missing"))?;
                    let name = key.as_str();
                    let range_key = if name.eq_ignore_ascii_case("values") {
                        Some("values")
                    } else if name.eq_ignore_ascii_case("categories") {
                        Some("categories")
                    } else {
                        None
                    };
                    if let Some(key) = range_key
                        && let Some(range) = value.as_text()
                        && is_range(range)
                    {
                        Self::admit_series_range(range, key, &mut expanded, &staged)?;
                        let source =
                            self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
                        let cache = self.series_range(
                            &source,
                            node.sheet_position(),
                            range,
                            key,
                            &mut staged,
                        )?;
                        edit.source(index, key, cache);
                    } else {
                        edit.set_series(Some(index), name, value)?;
                    }
                },
                _ => {
                    let axis = item
                        .summary()?
                        .axes
                        .get(item.child as usize)
                        .ok_or_else(|| error(Code::PathNotFound, "the axis is missing"))?;
                    let entry = shared::axis::resolve(key.as_str())?;
                    let name = entry.spec.name;
                    entry.prepare(Operation::Set, value, |setter, scalar| {
                        staged.add(
                            value
                                .as_text()
                                .map_or_else(|| value.to_string().len(), str::len),
                            name,
                        )?;
                        edit.set_axis(axis, shared::axis::PROPS[setter].name, scalar)
                    })?;
                },
            }
        }
        let sheet = node.sheet_position();
        let axis_format = matches!(node.item(), Item::Axis(_))
            && !edit.axis_changes.is_empty()
            && edit.axis_ranges.is_empty()
            && edit.axis_titles.is_empty()
            && !item.summary()?.extended;
        if matches!(node.item(), Item::Axis(_)) {
            item.part.check_intervals(&edit.axis_changes)?;
        }
        let series = edit.worksheet_formats();
        if !axis_format && series.is_none() {
            return self
                .publish_chart(sheet, item, edit, geometry, placement, limits)
                .map(Some);
        }

        // A formatting-only child edit needs just the drawing transaction.
        // Select and check the unique chart once for either kind of child.
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut drawing = source.edit_drawings_with_options(
            super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
        )?;
        if let Some((index, formats)) = series {
            drawing.format_series(sheet, item.part.digest, index, &formats)
        } else {
            drawing.format_axes(sheet, item.part.digest, &edit.axis_changes)
        }
        .map_err(|err| match err {
            xlsx::Error::Drawing(e) if axis_format => shared::axis::error(e, &edit.axis_changes),
            xlsx::Error::Drawing(e) => shared::native(e, edit.formats[0].1),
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
        let summary = item.summary()?;
        let mut expanded = ExpansionLedger::new(limits.max_expanded_targets());
        expanded.add(1, "series")?;
        let mut staged = StageLedger::new(limits.max_staged_bytes());
        for (_, value) in node.props().iter() {
            staged.add(value.as_text().map_or(0, str::len), "series")?;
        }
        let package = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let edit = ChartEdit::append(
            summary,
            &node,
            Some(&mut |range, key| {
                Self::admit_series_range(range, key, &mut expanded, &staged)?;
                self.series_range(&package, sheet, range, key, &mut staged)
            }),
        )?;
        let path = Path::from_steps([
            Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
            Step::new("chart").with(Predicate::Index(Position::new(item.chart as usize))),
            Step::new("series").with(Predicate::Index(Position::new(summary.series.len()))),
        ]);
        Ok((
            self.publish_chart(sheet, item, edit, [None; 4], None, limits)?,
            path,
        ))
    }

    fn publish_chart(
        &self,
        sheet: usize,
        item: &ChartItem,
        mut edit: ChartEdit,
        geometry: [Option<u32>; 4],
        placement: Option<[u32; 4]>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut native = source.edit_charts_with_options(
            super::feature_write::part_edit_options(&source, limits.max_snapshot_bytes()),
        )?;
        if placement.is_some() || geometry.iter().any(Option::is_some) {
            let current = self
                .sheet_chart_cells(sheet, item.chart as usize)?
                .ok_or_else(|| {
                    error(
                        Code::UnsupportedCapability,
                        "only a chart placed by a two-cell anchor can be moved",
                    )
                    .with_property_wire(if placement.is_some() {
                        "anchor"
                    } else {
                        "x"
                    })
                })?;
            let cells = placement.unwrap_or_else(|| {
                [0, 1, 2, 3].map(|slot| geometry[slot].unwrap_or(current[slot]))
            });
            native.set_anchor(
                sheet,
                item.chart as usize,
                &chart_bounds(cells, placement.is_some())?,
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

/// Whether a series value is a cell range (`Sheet1!B2:B5`, `B2:B5`), as
/// the shared admission tells one from inline values.
fn is_range(text: &str) -> bool {
    let text = text.trim();
    if text.contains('!') {
        return true;
    }
    let mut cells = text.split(':');
    let cell = |part: Option<&str>| {
        part.is_some_and(|part| {
            let part = part.trim().replace('$', "");
            let letters = part.bytes().take_while(u8::is_ascii_alphabetic).count();
            letters > 0
                && part.len() > letters
                && part.bytes().skip(letters).all(|byte| byte.is_ascii_digit())
        })
    };
    cell(cells.next()) && cell(cells.next()) && cells.next().is_none()
}

/// A sheet name in a formula reference: quoted unless it is a plain name.
fn quote_sheet(name: &str) -> String {
    let plain = name
        .chars()
        .next()
        .is_some_and(|first| first.is_alphabetic() || first == '_')
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '.');
    if plain {
        name.to_owned()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

fn cell_number(value: &xlsx::Value) -> Option<f64> {
    match value {
        xlsx::Value::Number(number) => number.as_f64(),
        xlsx::Value::Text(text) => text.as_str().trim().parse::<f64>().ok(),
        _ => None,
    }
}

fn cell_value(value: &xlsx::Value, staged: &StageLedger) -> Result<(Option<String>, Option<f64>)> {
    match value {
        xlsx::Value::Number(number) => Ok((None, number.as_f64())),
        xlsx::Value::Text(text) => {
            let text = text.as_str();
            staged.ensure(text.len(), "dataRange")?;
            Ok((Some(text.to_owned()), text.trim().parse::<f64>().ok()))
        },
        xlsx::Value::Bool(value) => {
            let text = if *value { "TRUE" } else { "FALSE" };
            staged.ensure(text.len(), "dataRange")?;
            Ok((Some(text.to_owned()), None))
        },
        _ => Ok((None, None)),
    }
}
