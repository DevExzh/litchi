//! Typed workbook nodes backed by the native legacy XLS Package projection.

use std::borrow::Cow;
use std::fmt;
use std::sync::OnceLock;

use litchi_core::Position;
use litchi_core::selector::CellRef;
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::worksheet::StoredCellView;

use super::Xls;
use super::children::Children;
use super::owner::{CellData, ColumnLayout, Grid, LayoutLookup as _, RowLayout, SheetHandle};
use super::spec::{
    CELL_PROPS, COLUMN_PROPS, CellKey, ColumnKey, Kind, NAMED_RANGE_PROPS, NamedRangeKey,
    ROW_PROPS, RowKey, SHEET_PROPS, WORKBOOK_PROPS, WorkbookKey,
};
use crate::error::Result;
use crate::format::workbook::Label;
use crate::node::{
    Children as ViewChildren, Format, NodePath, PathStep, Preview, Project, Source, Value,
    ViewOptions,
};

/// A workbook node. The node keeps only a checked path and a small native
/// owner handle; worksheet payload is pinned lazily by `Sheet::grid`.
#[derive(Clone)]
pub struct Node<'f> {
    file: &'f Xls,
    item: Item<'f>,
    /// The position of the node's worksheet; its path is written from it
    /// and the item when asked for, so walks move a smaller
    /// node.
    sheet: usize,
}

#[derive(Clone)]
pub(super) enum Item<'f> {
    Workbook,
    Sheet(Box<Sheet<'f>>),
    Cell(CellItem<'f>),
    Range(Box<RangeItem>),
    Row(RowItem),
    Column(ColumnItem),
    /// The defined name at this index of the workbook's non-macro names.
    NamedRange(usize),
    /// A worksheet feature: a note, hyperlink, picture, shape, conditional
    /// format, validation, auto-filter or page break.
    Feature(std::sync::Arc<super::features::Feature>),
}

/// The workbook's non-macro defined names, through the eager reader.
///
/// The positional owner does not parse `Lbl` records, so a source-backed
/// workbook materializes its eager reader once (cached by the native owner)
/// when a path, query or view first reaches a defined name.
pub(super) fn defined_names(file: &Xls) -> Result<&[litchi_xls::DefinedName]> {
    Ok(file.owner().reader_ref()?.defined_names())
}

#[derive(Clone)]
pub(super) struct Sheet<'f> {
    pub(super) position: usize,
    pub(super) handle: SheetHandle<'f>,
    grid: OnceLock<Grid>,
}

impl<'f> Sheet<'f> {
    pub(super) fn new(position: usize, handle: SheetHandle<'f>) -> Self {
        Self {
            position,
            handle,
            grid: OnceLock::new(),
        }
    }

    pub(super) fn grid(&self) -> Result<&Grid> {
        if let Some(grid) = self.grid.get() {
            return Ok(grid);
        }
        let grid = self.handle.grid()?;
        Ok(self.grid.get_or_init(|| grid))
    }
}

/// A query can yield every cell in a packed run. Borrow the stored
/// coordinates for eager cells and retain BIFF words for blank views.
#[derive(Clone)]
pub(super) enum CellItem<'f> {
    Eager(&'f litchi_xls::Cell),
    /// A packed blank borrowed from the immutable eager grid.
    Packed(BlankCell),
    /// A blank from the positional cursor still needs its source check.
    Blank(BlankCell),
    Grid((u16, u16), Grid),
    Direct((u16, u16), Option<Box<CellData>>),
    Stub((u32, u32)),
}

/// Every BIFF coordinate and XF index fits one 16-bit field.
#[derive(Clone, Copy)]
pub(super) struct BlankCell {
    row: u16,
    column: u16,
    xf: u16,
}

impl CellItem<'_> {
    pub(super) fn at(&self) -> (u32, u32) {
        match self {
            // The sheet trait on a reference uses one-based coordinates.
            Self::Eager(c) => (litchi_xls::Cell::row(c), litchi_xls::Cell::column(c)),
            Self::Packed(blank) | Self::Blank(blank) => (blank.row.into(), blank.column.into()),
            Self::Grid((row, col), _) | Self::Direct((row, col), _) => {
                (u32::from(*row), u32::from(*col))
            },
            Self::Stub(at) => *at,
        }
    }

    pub(super) fn label(&self) -> Label {
        let (row, col) = self.at();
        Label::cell(col, row)
    }
}

#[derive(Clone)]
pub(super) enum CellSource<'f> {
    Eager(&'f litchi_xls::Cell),
    Blank(u16),
    Grid(Grid),
    Direct(Option<Box<CellData>>),
    Stub,
}

impl CellSource<'_> {
    /// The positional cursor owns its result. Keep ordinary blank cells
    /// inline, just as for a packed eager range.
    pub(super) fn owned(data: CellData) -> Self {
        if !data.formula && data.formula_text.is_none() && matches!(data.value, CellValue::Empty) {
            Self::Blank(data.xf)
        } else {
            Self::Direct(Some(Box::new(data)))
        }
    }
}

#[derive(Clone)]
pub(super) struct RangeItem {
    pub(super) grid: Grid,
    pub(super) rect: Rect,
    pub(super) label: Label,
}

#[derive(Clone)]
pub(super) struct RowItem {
    pub(super) grid: Grid,
    pub(super) index: u32,
}

#[derive(Clone)]
pub(super) struct ColumnItem {
    pub(super) grid: Grid,
    pub(super) index: u32,
}

/// Inclusive zero-based rectangle used by the sparse grid bridge.
pub(super) type Rect = (u32, u32, u32, u32);

impl<'f> Node<'f> {
    pub(super) fn new_workbook(file: &'f Xls) -> Self {
        Self {
            file,
            item: Item::Workbook,
            sheet: 0,
        }
    }

    pub(super) fn new_sheet(file: &'f Xls, sheet: Sheet<'f>) -> Self {
        let position = sheet.position;
        Self {
            file,
            item: Item::Sheet(Box::new(sheet)),
            sheet: position,
        }
    }

    /// An element of the worksheet at `sheet`, for a sibling module.
    pub(super) fn in_sheet_item(file: &'f Xls, sheet: usize, item: Item<'f>) -> Self {
        Self::in_sheet(file, sheet, item)
    }

    fn in_sheet(file: &'f Xls, sheet: usize, item: Item<'f>) -> Self {
        Self { file, item, sheet }
    }

    #[inline]
    pub(super) fn eager_cell(file: &'f Xls, sheet: usize, cell: StoredCellView<'f>) -> Self {
        let item = match cell {
            StoredCellView::Cell(c) => CellItem::Eager(c),
            StoredCellView::Blank {
                row,
                column,
                xf_index,
            } => CellItem::Packed(BlankCell {
                row,
                column,
                xf: xf_index,
            }),
        };
        Self::in_sheet(file, sheet, Item::Cell(item))
    }

    #[inline]
    pub(super) fn new_cell(
        file: &'f Xls,
        sheet: usize,
        at: (u32, u32),
        source: CellSource<'f>,
    ) -> Self {
        // Worksheet cells come from BIFF row/column words. Explicit
        // coordinates are bounded by the navigator before reaching here.
        let pos = (at.0 as u16, at.1 as u16);
        let item = match source {
            CellSource::Eager(c) => CellItem::Eager(c),
            CellSource::Blank(xf) => CellItem::Blank(BlankCell {
                row: pos.0,
                column: pos.1,
                xf,
            }),
            CellSource::Grid(grid) => CellItem::Grid(pos, grid),
            CellSource::Direct(data) => CellItem::Direct(pos, data),
            CellSource::Stub => CellItem::Stub(at),
        };
        Self::in_sheet(file, sheet, Item::Cell(item))
    }

    pub(super) fn new_range(file: &'f Xls, sheet: usize, grid: Grid, rect: Rect) -> Self {
        let (first_row, first_column, last_row, last_column) = rect;
        Self::in_sheet(
            file,
            sheet,
            Item::Range(Box::new(RangeItem {
                grid,
                rect,
                label: Label::range((first_column, first_row), (last_column, last_row)),
            })),
        )
    }

    pub(super) fn new_named_range(file: &'f Xls, index: usize) -> Self {
        Self {
            file,
            item: Item::NamedRange(index),
            sheet: 0,
        }
    }

    /// The name's reference without its leading `=`, else the name.
    pub(super) fn named_range_text(&self) -> Result<Option<String>> {
        let Item::NamedRange(index) = &self.item else {
            return Ok(None);
        };
        Ok(defined_names(self.file)?.get(*index).map(|name| {
            match name
                .formula
                .as_deref()
                .map(|formula| formula.strip_prefix('=').unwrap_or(formula))
            {
                Some(reference) if !reference.is_empty() => reference.to_owned(),
                _ => name.name.clone(),
            }
        }))
    }

    pub(super) fn new_row(file: &'f Xls, sheet: usize, grid: Grid, index: u32) -> Self {
        Self::in_sheet(file, sheet, Item::Row(RowItem { grid, index }))
    }

    pub(super) fn new_column(file: &'f Xls, sheet: usize, grid: Grid, index: u32) -> Self {
        Self::in_sheet(file, sheet, Item::Column(ColumnItem { grid, index }))
    }

    pub(super) fn file(&self) -> &'f Xls {
        self.file
    }

    pub(super) fn item(&self) -> &Item<'f> {
        &self.item
    }

    pub(super) fn sheet_position(&self) -> usize {
        self.sheet
    }

    /// The node's own path step under its parent, written from the item.
    pub(super) fn last_step(&self) -> Option<PathStep<'static>> {
        Some(match &self.item {
            Item::Workbook => return None,
            Item::Sheet(_) => PathStep::at("sheet", Position::new(self.sheet)),
            Item::Cell(cell) => {
                let (row, column) = cell.at();
                PathStep::cell(column, row)
            },
            Item::Range(range) => {
                let (first_row, first_column, last_row, last_column) = range.rect;
                PathStep::range((first_column, first_row), (last_column, last_row))
            },
            Item::Row(row) => PathStep::at("row", Position::new(row.index as usize)),
            Item::Column(column) => PathStep::column("col", column.index),
            Item::NamedRange(index) => PathStep::at("namedrange", Position::new(*index)),
            Item::Feature(feature) => feature.step(),
        })
    }

    pub(super) fn element(&self) -> Kind {
        match self.item {
            Item::Workbook => Kind::Workbook,
            Item::Sheet(_) => Kind::Sheet,
            Item::Cell(_) => Kind::Cell,
            Item::Range(_) => Kind::Range,
            Item::Row(_) => Kind::Row,
            Item::Column(_) => Kind::Column,
            Item::NamedRange(_) => Kind::NamedRange,
            Item::Feature(ref feature) => feature.kind,
        }
    }

    #[must_use]
    pub fn kind(&self) -> &'static str {
        super::spec::SPEC.elements[self.element() as usize].name()
    }

    pub fn sheet_name(&self) -> Result<Option<String>> {
        self.file.finish(|| match &self.item {
            Item::Workbook => Ok(None),
            Item::Sheet(sheet) => Ok(Some(sheet.handle.name().to_owned())),
            _ => SheetHandle::at(self.file, self.sheet)
                .map(|handle| handle.map(|handle| handle.name().to_owned())),
        })
    }

    #[must_use]
    pub fn cell(&self) -> Option<(u32, u32)> {
        match &self.item {
            Item::Cell(cell) => {
                let (row, col) = cell.at();
                Some((col, row))
            },
            _ => None,
        }
    }

    #[must_use]
    pub fn number(&self) -> Option<u32> {
        match &self.item {
            Item::Row(row) => row.index.checked_add(1),
            Item::Column(column) => column.index.checked_add(1),
            _ => None,
        }
    }

    pub(super) fn cell_ref(&self) -> Option<CellRef> {
        match &self.item {
            Item::Cell(cell) => CellRef::parse(cell.label().as_str()),
            _ => None,
        }
    }

    fn sheet_handle(&self) -> Result<Option<SheetHandle<'f>>> {
        SheetHandle::at(self.file, self.sheet)
    }

    /// Plain cells must keep the empty child iterator even in mixed
    /// workbooks. Advancing a feature iterator incurs a source check.
    pub(super) fn has_runs(&self) -> bool {
        if !self.file.0.has_runs {
            return false;
        }
        let slot = match &self.item {
            Item::Cell(item @ CellItem::Grid(_, grid)) => return grid.may_have_runs(item.at()),
            Item::Cell(CellItem::Direct(_, Some(cell))) => cell.sst,
            Item::Cell(CellItem::Eager(cell)) => cell.shared_string_index().unwrap_or(u32::MAX),
            _ => return false,
        };
        slot != u32::MAX && self.file.owner().is_rich_string(slot)
    }

    pub(super) fn cell_state(&self) -> Result<CellState<'_>> {
        let Item::Cell(cell) = &self.item else {
            return Ok(CellState::Missing);
        };
        match cell {
            CellItem::Eager(c) => Ok(CellState::Stored(CellFields {
                value: c.value(),
                formula: c.is_formula(),
                formula_text: c.formula(),
                xf: c.xf_index(),
                sst: c.shared_string_index().unwrap_or(u32::MAX),
            })),
            CellItem::Packed(blank) | CellItem::Blank(blank) => Ok(CellState::Stored(CellFields {
                value: CellValue::EMPTY,
                formula: false,
                formula_text: None,
                xf: blank.xf,
                sst: u32::MAX,
            })),
            CellItem::Stub(_) => Ok(CellState::Stub),
            CellItem::Direct(_, cell) => Ok(cell
                .as_deref()
                .map_or(CellState::Missing, CellState::from_data)),
            CellItem::Grid(_, grid) => Ok(grid
                .record(cell.at())
                .map_or(CellState::Missing, CellState::from_data)),
        }
    }

    fn checked_text(&self) -> Result<Option<Cow<'_, str>>> {
        self.file.finish(|| {
            Ok(match &self.item {
                Item::Cell(_) => self.cell_text()?,
                Item::Row(row) => Some(Cow::Owned(joined_text(&row.grid, row_rect(row.index)?)?)),
                Item::Column(column) => Some(Cow::Owned(joined_text(
                    &column.grid,
                    column_rect(column.index)?,
                )?)),
                Item::Sheet(_) => self.sheet_name()?.map(Cow::Owned),
                Item::NamedRange(_) => self.named_range_text()?.map(Cow::Owned),
                Item::Feature(feature) => feature.text(),
                Item::Workbook | Item::Range(_) => None,
            })
        })
    }

    pub(super) fn cell_text(&self) -> Result<Option<Cow<'_, str>>> {
        // A cached-value walk needs neither formula text nor a format lookup.
        if let Item::Cell(cell) = &self.item {
            match cell {
                CellItem::Eager(c) => return Ok(Some(display_value(c.value()))),
                CellItem::Packed(_) | CellItem::Blank(_) => return Ok(Some(Cow::Borrowed(""))),
                _ => {},
            }
        }
        Ok(match self.cell_state()? {
            CellState::Stored(cell) => Some(display_value(cell.value)),
            CellState::Missing | CellState::Stub => Some(Cow::Borrowed("")),
        })
    }

    fn cell_props(&self, at: (u32, u32)) -> Result<CellProps<'_>> {
        let state = self.cell_state()?;
        let style = match state {
            CellState::Stored(cell) => Some(styles(self.file)?.resolve(cell.xf)),
            CellState::Missing | CellState::Stub => None,
        };
        Ok(CellProps {
            file: self.file,
            sheet: self.sheet,
            at,
            state,
            style,
            dumping: false,
        })
    }

    pub(crate) fn dump_cell(&self) -> Result<CellProps<'_>> {
        self.file.finish(|| {
            let Item::Cell(item) = &self.item else {
                unreachable!("dump visits a cell")
            };
            self.cell_props(item.at())
        })
    }

    pub(super) fn props(&self) -> Result<Format<'_>> {
        self.file.finish(|| self.props_unfenced())
    }

    pub(super) fn props_unfenced(&self) -> Result<Format<'_>> {
        let (table, props) = match &self.item {
            Item::Workbook => {
                let metadata = self.file.owner().metadata()?;
                (
                    WORKBOOK_PROPS,
                    Props::Workbook {
                        metadata: Box::new(metadata),
                        date_1904: self.file.date_1904()?,
                    },
                )
            },
            Item::Sheet(sheet) => {
                let view = sheet
                    .handle
                    .is_grid()
                    .then(|| self.file.owner().sheet_settings_with_print(sheet.position))
                    .transpose()?
                    .unwrap_or_default();
                (
                    SHEET_PROPS,
                    Props::Sheet {
                        name: sheet.handle.name().to_owned(),
                        visibility: sheet.handle.visibility(),
                        settings: view.0,
                        print: view.1,
                    },
                )
            },
            Item::Cell(item) => (CELL_PROPS, Props::Cell(self.cell_props(item.at())?)),
            Item::Range(_) => return Ok(Format::empty()),
            Item::Row(row) => (
                ROW_PROPS,
                Props::Row(self.sheet_handle()?.and_then_row(row.index)?),
            ),
            Item::Column(column) => (
                COLUMN_PROPS,
                Props::Column(self.sheet_handle()?.and_then_column(column.index)?),
            ),
            Item::NamedRange(index) => {
                let names = defined_names(self.file)?;
                let Some(name) = names.get(*index) else {
                    return Ok(Format::empty());
                };
                let scope = match name.scope {
                    litchi_xls::NameScope::Workbook => None,
                    litchi_xls::NameScope::Worksheet(position) => {
                        SheetHandle::at(self.file, position)?
                            .map(|handle| Cow::Owned(handle.name().to_owned()))
                    },
                };
                (NAMED_RANGE_PROPS, Props::NamedRange { name, scope })
            },
            Item::Feature(feature) => {
                let sheet = SheetHandle::at(self.file, self.sheet)?
                    .map(|handle| handle.name().to_owned())
                    .unwrap_or_default();
                (feature.table(), Props::Feature(feature, sheet))
            },
        };
        Ok(Format::new(table, Source::Xls(props)))
    }
}

impl fmt::Debug for Node<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("xls::Node")
            .field("kind", &self.kind())
            .finish_non_exhaustive()
    }
}

#[derive(Clone, Copy)]
pub(super) enum CellState<'a> {
    Stored(CellFields<'a>),
    Missing,
    Stub,
}

/// The same read projection for borrowed workbook cells and owned grid cells.
#[derive(Clone, Copy)]
pub(super) struct CellFields<'a> {
    pub(super) value: &'a CellValue,
    pub(super) formula: bool,
    formula_text: Option<&'a str>,
    pub(super) xf: u16,
    pub(super) sst: u32,
}

impl<'a> CellState<'a> {
    fn from_data(cell: &'a CellData) -> Self {
        Self::Stored(CellFields {
            value: &cell.value,
            formula: cell.formula,
            formula_text: cell.formula_text.as_deref(),
            xf: cell.xf,
            sst: cell.sst,
        })
    }
}

pub(crate) enum Props<'a> {
    Workbook {
        metadata: Box<litchi_core::Metadata>,
        date_1904: bool,
    },
    Sheet {
        name: String,
        visibility: litchi_xls::SheetVisibility,
        settings: litchi_xls::sheet_features::SheetSettings,
        print: litchi_xls::sheet_features::edit::PrintSettings,
    },
    Cell(CellProps<'a>),
    Row(Option<RowLayout>),
    Column(Option<ColumnLayout>),
    NamedRange {
        name: &'a litchi_xls::DefinedName,
        scope: Option<Cow<'a, str>>,
    },
    /// A worksheet feature and its worksheet's name.
    Feature(&'a super::features::Feature, String),
}

#[derive(Clone, Copy)]
pub(crate) struct CellProps<'a> {
    file: &'a Xls,
    sheet: usize,
    at: (u32, u32),
    state: CellState<'a>,
    pub(super) style: Option<super::style::CellStyle<'a>>,
    dumping: bool,
}

/// The formatting tables of a file's cells.
pub(super) fn styles(file: &Xls) -> Result<super::style::Styles<'_>> {
    let (formatting, fonts, palette) = if let Some(source) = file.owner().source_workbook() {
        let cache = &file.0.source_styles;
        let (formatting, tables) = match cache.get() {
            Some(tables) => tables,
            None => {
                let tables = (source.formatting()?, source.style_tables()?);
                cache.get_or_init(|| tables)
            },
        };
        (formatting.as_ref(), tables.fonts(), tables.palette())
    } else {
        let reader = file.owner().reader_ref()?;
        (reader.formatting(), reader.fonts(), reader.palette())
    };
    Ok(super::style::Styles {
        formatting,
        fonts,
        palette,
    })
}

impl fmt::Debug for Props<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        let name = match self {
            Self::Workbook { .. } => "Workbook",
            Self::Sheet { .. } => "Sheet",
            Self::Cell(_) => "Cell",
            Self::Row(_) => "Row",
            Self::Column(_) => "Column",
            Self::NamedRange { .. } => "NamedRange",
            Self::Feature(..) => "Feature",
        };
        formatter.debug_tuple("Props").field(&name).finish()
    }
}

impl<'a> Props<'a> {
    pub(crate) fn get(&self, index: usize) -> Option<Value<'a>> {
        match self {
            Self::Workbook {
                metadata,
                date_1904,
            } => workbook_value(metadata, *date_1904, WorkbookKey::at(index)?),
            Self::Sheet {
                settings, print, ..
            } if index >= 3 => match index {
                3 => settings.frozen_panes.map(|(x, y)| {
                    Value::Text(Cow::Owned(Label::cell(x.into(), y.into()).as_str().into()))
                }),
                4 => settings.protected.then_some(Value::Bool(true)),
                5 => settings
                    .zoom
                    .filter(|&z| z != 100)
                    .map(|z| Value::Int(i64::from(z))),
                6 => settings.right_to_left.then_some(Value::Token("rtl")),
                7 => settings.gridlines_hidden.then_some(Value::Bool(false)),
                8 => settings.headings_hidden.then_some(Value::Bool(false)),
                9 => {
                    let (first, rest) = print.areas.split_first()?;
                    let mut value = super::features::area_label(*first);
                    for area in rest {
                        value.push(',');
                        value.push_str(&super::features::area_label(*area));
                    }
                    Some(Value::Text(value.into()))
                },
                10 => print.rows.map(|(a, b)| {
                    Value::Text(format!("{}:{}", u32::from(a) + 1, u32::from(b) + 1).into())
                }),
                11 => print.columns.map(|(a, b)| {
                    Value::Text(
                        format!(
                            "{}:{}",
                            Label::column(a.into()).as_str(),
                            Label::column(b.into()).as_str()
                        )
                        .into(),
                    )
                }),
                12 if !print.header.is_empty() => Some(Value::Text(print.header.clone().into())),
                13 if !print.footer.is_empty() => Some(Value::Text(print.footer.clone().into())),
                super::spec::TAB_COLOR => print.tab_color.map(super::style::color),
                _ => None,
            },
            Self::Sheet {
                name, visibility, ..
            } => match super::spec::SheetKey::at(index)? {
                super::spec::SheetKey::Name => Some(Value::Text(Cow::Owned(name.clone()))),
                super::spec::SheetKey::Hidden => matches!(
                    visibility,
                    litchi_xls::SheetVisibility::Hidden | litchi_xls::SheetVisibility::VeryHidden
                )
                .then_some(Value::Bool(true)),
                super::spec::SheetKey::Visibility => match visibility {
                    litchi_xls::SheetVisibility::Visible => None,
                    litchi_xls::SheetVisibility::Hidden => Some(Value::Token("hidden")),
                    litchi_xls::SheetVisibility::VeryHidden => Some(Value::Token("veryHidden")),
                },
            },
            Self::Cell(cell) => cell.get(CellKey::at(index)?),
            Self::Feature(feature, sheet) => feature.value(index, sheet),
            Self::Row(row) => row.and_then(|layout| row_value(layout, RowKey::at(index)?)),
            Self::Column(column) => {
                column.and_then(|layout| column_value(layout, ColumnKey::at(index)?))
            },
            Self::NamedRange { name, scope } => match NamedRangeKey::at(index)? {
                NamedRangeKey::Name => Some(Value::Text(Cow::Borrowed(&name.name))),
                NamedRangeKey::Ref => name
                    .formula
                    .as_deref()
                    .map(|formula| formula.strip_prefix('=').unwrap_or(formula))
                    .filter(|reference| !reference.is_empty())
                    .map(|reference| Value::Text(Cow::Borrowed(reference))),
                NamedRangeKey::Scope => match name.scope {
                    litchi_xls::NameScope::Workbook => Some(Value::Text(Cow::Borrowed("workbook"))),
                    litchi_xls::NameScope::Worksheet(_) => scope.clone().map(Value::Text),
                },
                NamedRangeKey::Comment => name
                    .comment
                    .as_deref()
                    .filter(|comment| !comment.is_empty())
                    .map(|comment| Value::Text(Cow::Borrowed(comment))),
                NamedRangeKey::Volatile => name
                    .formula
                    .as_deref()
                    .is_some_and(crate::format::workbook::volatile)
                    .then_some(Value::Bool(true)),
            },
        }
    }
}

fn workbook_value(
    metadata: &litchi_core::Metadata,
    date_1904: bool,
    key: WorkbookKey,
) -> Option<Value<'static>> {
    match key {
        WorkbookKey::Title => metadata.title.as_ref().map(|value| text(value)),
        WorkbookKey::Author => metadata.author.as_ref().map(|value| text(value)),
        WorkbookKey::Subject => metadata.subject.as_ref().map(|value| text(value)),
        WorkbookKey::Keywords => Value::owned_list(&metadata.keywords),
        WorkbookKey::Description => metadata.description.as_ref().map(|value| text(value)),
        WorkbookKey::Category => metadata.category.as_ref().map(|value| text(value)),
        WorkbookKey::LastModifiedBy => metadata.last_modified_by.as_ref().map(|value| text(value)),
        WorkbookKey::RevisionNumber => metadata.revision.as_ref().map(|value| text(value)),
        WorkbookKey::Created => metadata
            .created
            .and_then(litchi_core::metadata::Timestamp::utc)
            .map(|value| Value::Text(Cow::Owned(value.to_string()))),
        WorkbookKey::Modified => metadata
            .modified
            .and_then(litchi_core::metadata::Timestamp::utc)
            .map(|value| Value::Text(Cow::Owned(value.to_string()))),
        WorkbookKey::Date1904 => date_1904.then_some(Value::Bool(true)),
        WorkbookKey::ActiveTab
        | WorkbookKey::ExtendedTemplate
        | WorkbookKey::ExtendedManager
        | WorkbookKey::ExtendedCompany
        | WorkbookKey::ExtendedApplication
        | WorkbookKey::ExtendedPages
        | WorkbookKey::ExtendedWords
        | WorkbookKey::ExtendedCharacters
        | WorkbookKey::ExtendedTotalTime => None,
    }
}

fn text(value: &str) -> Value<'static> {
    Value::Text(Cow::Owned(value.to_owned()))
}

/// BIFF renders every binary expression as a single parenthesized operand.
/// Only simplify nested operands when reparsing preserves their precedence.
fn formula_value(rendered: &str) -> Value<'_> {
    use litchi_sheet::formula::text;

    let formula = rendered.strip_prefix('=').unwrap_or(rendered);
    let body = formula
        .strip_prefix('(')
        .and_then(|s| s.strip_suffix(')'))
        .unwrap_or(formula);
    if formula.matches('(').nth(1).is_some()
        && let Ok(parsed) = text::parse(formula)
    {
        let cleaned = text::clean_rendered(parsed);
        let candidate = text::print(&cleaned);
        if candidate != body && text::parse(&candidate).is_ok_and(|expr| expr == cleaned) {
            return Value::Text(Cow::Owned(candidate));
        }
    }
    Value::Text(Cow::Borrowed(body))
}

impl<'a> CellProps<'a> {
    pub(crate) fn dump_content(&self) -> (Option<String>, Option<String>, Option<&'static str>) {
        let kind = self.get(CellKey::Type).map(|v| v.to_string());
        let formula = self.get(CellKey::Formula).map(|v| v.to_string());
        let builtin = match self.get(CellKey::NumFmtId) {
            Some(Value::Int(id)) if self.get(CellKey::NumberFormat).is_none() => {
                litchi_sheet::number_format::builtin(id as u32)
            },
            _ => None,
        };
        (kind, formula, builtin)
    }

    pub(crate) fn dump_format(mut self, omitted: &mut bool) -> Format<'a> {
        if !*omitted {
            *omitted = self.style.is_some_and(|s| s.has_extended_properties());
        }
        self.dumping = true;
        Format::new(CELL_PROPS, Source::Xls(Props::Cell(self)))
    }

    fn get(&self, key: CellKey) -> Option<Value<'a>> {
        if self.dumping
            && matches!(
                key,
                CellKey::Display
                    | CellKey::Tooltip
                    | CellKey::Link
                    | CellKey::Formula
                    | CellKey::Type
                    | CellKey::CachedValue
                    | CellKey::FontName
                    | CellKey::FontSize
                    | CellKey::TextRotation
                    | CellKey::ReadingOrder
                    | CellKey::BorderLeftColor
                    | CellKey::BorderRightColor
                    | CellKey::BorderTopColor
                    | CellKey::BorderBottomColor
                    | CellKey::BorderDiagonalColor
                    | CellKey::BorderDiagonal
                    | CellKey::DiagonalUp
                    | CellKey::DiagonalDown
            )
        {
            return None;
        }
        if matches!(key, CellKey::Link | CellKey::Tooltip) {
            return self
                .file
                .cell_link(self.sheet, self.at, key == CellKey::Tooltip);
        }
        if matches!(key, CellKey::Display) {
            let CellState::Stored(cell) = self.state else {
                return None;
            };
            let style = self.style.as_ref()?;
            let styles = style.formatting;
            let code =
                crate::view::sheet::display::xls_code(styles, style.format.map(|f| f.direct()));
            let date_1904 = matches!(styles.date_system(), litchi_xls::DateSystem::Excel1904);
            let value = litchi_sheet::number_format::display(cell.value, code, date_1904);
            return Some(Value::Text(Cow::Owned(value.to_string())));
        }
        let value = match self.state {
            CellState::Stored(cell) => cell.value,
            CellState::Stub => {
                return matches!(key, CellKey::Empty).then_some(Value::Bool(true));
            },
            CellState::Missing => return None,
        };
        match key {
            CellKey::Type => Some(Value::Token(cell_type(value))),
            CellKey::Formula => match self.state {
                CellState::Stored(cell) => cell.formula_text.map(formula_value),
                _ => None,
            },
            CellKey::CachedValue => match self.state {
                CellState::Stored(cell) if cell.formula => {
                    let cached = display_value(value);
                    (!cached.is_empty()).then_some(Value::Text(cached))
                },
                _ => None,
            },
            CellKey::Empty => matches!(value, CellValue::Empty).then_some(Value::Bool(true)),
            key => super::style::value(self.style.as_ref()?, key),
        }
    }
}

fn row_value(layout: RowLayout, key: RowKey) -> Option<Value<'static>> {
    match key {
        RowKey::Height => Some(Value::Length(crate::value::Length::from_emu(
            i64::from(layout.height_twips) * 635,
        ))),
        RowKey::Hidden => layout.hidden.then_some(Value::Bool(true)),
        RowKey::OutlineLevel => {
            (layout.outline_level > 0).then_some(Value::Int(i64::from(layout.outline_level)))
        },
        RowKey::Collapsed => layout.collapsed.then_some(Value::Bool(true)),
        RowKey::CustomHeight => layout.custom_height.then_some(Value::Bool(true)),
    }
}

fn column_value(layout: ColumnLayout, key: ColumnKey) -> Option<Value<'static>> {
    match key {
        ColumnKey::Width => Value::number(f64::from(layout.width_256ths) / 256.0),
        ColumnKey::Hidden => layout.hidden.then_some(Value::Bool(true)),
        ColumnKey::CustomWidth => layout.user_set.then_some(Value::Bool(true)),
        ColumnKey::OutlineLevel => {
            (layout.outline_level > 0).then_some(Value::Int(i64::from(layout.outline_level)))
        },
        ColumnKey::Collapsed => layout.collapsed.then_some(Value::Bool(true)),
    }
}

pub(super) fn display_value(value: &CellValue) -> Cow<'_, str> {
    match value {
        CellValue::Empty => Cow::Borrowed(""),
        CellValue::Bool(value) => Cow::Borrowed(if *value { "TRUE" } else { "FALSE" }),
        CellValue::Int(value) => Cow::Owned(value.to_string()),
        CellValue::Float(value) | CellValue::DateTime(value) => Cow::Owned(value.to_string()),
        CellValue::String(value) | CellValue::Error(value) => Cow::Borrowed(value),
        CellValue::Formula { cached_value, .. } => cached_value
            .as_deref()
            .map_or(Cow::Borrowed(""), display_value),
    }
}

pub(super) fn cell_type(value: &CellValue) -> &'static str {
    match value {
        CellValue::Bool(_) => "Boolean",
        CellValue::String(_) => "SharedString",
        CellValue::DateTime(_) => "Date",
        CellValue::Error(_) => "Error",
        CellValue::Formula { cached_value, .. } => {
            cached_value.as_deref().map_or("Number", cell_type)
        },
        CellValue::Empty | CellValue::Int(_) | CellValue::Float(_) => "Number",
    }
}

pub(super) fn raw_value(cell: &CellData) -> Value<'static> {
    match &cell.value {
        CellValue::Int(value) => Value::Int(*value),
        CellValue::Float(value) | CellValue::DateTime(value) => {
            Value::number(*value).unwrap_or_else(|| Value::Text(Cow::Owned(value.to_string())))
        },
        _ => Value::Text(Cow::Owned(display_value(&cell.value).into_owned())),
    }
}

impl<'f> Project<'f> for Node<'f> {
    fn kind(&self) -> crate::vocab::ElementKind {
        super::spec::SPEC.elements[self.element() as usize].element
    }

    fn file_format(&self) -> litchi_core::FileFormat {
        litchi_core::FileFormat::Xls
    }

    fn path(&self) -> NodePath<'_> {
        match (&self.item, self.last_step()) {
            (_, None) => NodePath::ROOT,
            (Item::Sheet(_) | Item::NamedRange(_), Some(step)) => NodePath::short(step, None),
            (Item::Feature(feature), Some(step)) if feature.kind == Kind::Run => {
                let super::features::Data::Run(run) = &feature.data else {
                    return NodePath::ROOT;
                };
                NodePath::inline(&[
                    PathStep::at("sheet", Position::new(self.sheet)),
                    PathStep::cell(run.at.column(), run.at.row()),
                    step,
                ])
                .unwrap_or(NodePath::ROOT)
            },
            (Item::Feature(feature), Some(step)) if feature.parent_chart().is_some() => {
                NodePath::inline(&[
                    PathStep::at("sheet", Position::new(self.sheet)),
                    PathStep::at(
                        "chart",
                        Position::new(feature.parent_chart().unwrap_or_default() as usize),
                    ),
                    step,
                ])
                .unwrap_or(NodePath::ROOT)
            },
            (_, Some(step)) => {
                NodePath::short(PathStep::at("sheet", Position::new(self.sheet)), Some(step))
            },
        }
    }

    #[inline(always)]
    fn text(&self) -> Result<Option<Cow<'_, str>>> {
        if let Item::Cell(cell) = &self.item {
            match cell {
                // Only a memory-only worksheet lends its cell to a node.
                CellItem::Eager(c) => return Ok(Some(display_value(c.value()))),
                CellItem::Packed(_) => {
                    return Ok(Some(Cow::Borrowed("")));
                },
                _ => {},
            }
        }
        self.checked_text()
    }

    fn preview(&self) -> Result<Option<Preview<'_>>> {
        self.file.finish(|| {
            Ok(match &self.item {
                Item::Workbook => None,
                Item::Sheet(sheet) => Some(Preview::Text(Cow::Borrowed(sheet.handle.name()))),
                Item::Cell(cell) => {
                    Some(Preview::Text(Cow::Owned(cell.label().as_str().to_owned())))
                },
                Item::Range(range) => Some(Preview::Text(Cow::Borrowed(range.label.as_str()))),
                Item::Row(row) => Some(Preview::Text(Cow::Owned(
                    Label::row(row.index).as_str().to_owned(),
                ))),
                Item::Column(column) => Some(Preview::Text(Cow::Owned(
                    Label::column(column.index).as_str().to_owned(),
                ))),
                Item::NamedRange(_) => self
                    .named_range_text()?
                    .map(|text| Preview::Text(Cow::Owned(text))),
                Item::Feature(feature) => feature.preview(),
            })
        })
    }

    fn child_count(&self, options: &ViewOptions) -> Result<Option<u32>> {
        self.file.finish(|| {
            let count = match &self.item {
                Item::Workbook => super::nav::tab_count(self.file)?,
                Item::Feature(feature) => feature.chart_children().len(),
                Item::NamedRange(_) => 0,
                Item::Column(_) => 0,
                Item::Cell(_) if self.has_runs() => super::runs::spans(self)?.len(),
                Item::Cell(_) => 0,
                Item::Range(_) => Children::count(self, options)?,
                Item::Sheet(_) | Item::Row(_) => Children::count(self, options)?,
            };
            Ok(Some(u32::try_from(count).unwrap_or(u32::MAX)))
        })
    }

    fn format(&self) -> Result<Format<'_>> {
        self.props()
    }

    fn children(&self, options: &ViewOptions) -> ViewChildren<'_, 'f> {
        if let Err(error) = self.file.check_source() {
            return ViewChildren::failed(error);
        }
        match Children::view(self, options) {
            Ok(children) => ViewChildren::xls(children),
            Err(error) => ViewChildren::failed(error),
        }
    }
}

fn row_rect(index: u32) -> Result<Rect> {
    Ok((index, 0, index, u32::MAX))
}

fn column_rect(index: u32) -> Result<Rect> {
    Ok((0, index, u32::MAX, index))
}

fn joined_text(grid: &Grid, rect: Rect) -> Result<String> {
    let mut out = String::new();
    for (index, (_, cell)) in grid.cells_in(rect).enumerate() {
        if index > 0 {
            out.push(' ');
        }
        out.push_str(&display_value(&cell.value));
    }
    Ok(out)
}
