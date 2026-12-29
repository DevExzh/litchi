//! Table authoring for PPT slides.
//!
//! A table in binary PPT is an OfficeArt group shape ([MS-PPT], [MS-ODRAW])
//! whose header SpContainer carries a TertiaryOpt (0xF122) record with the
//! `GroupTableProperties` (0x039F) flag set and a complex
//! `GroupTableRowProperties` (0x03A0) array of row heights. Each cell is a
//! rectangle SpContainer with a ChildAnchor inside the group coordinate
//! space and a ClientTextbox holding the cell text. This mirrors Apache
//! POI's `HSLFTable`/`HSLFTableCell` construction.
//!
//! # Example
//!
//! ```rust,no_run
//! use litchi_ppt::writer::{Builder, Table};
//!
//! let mut writer = Builder::new();
//! let slide = writer.add_slide()?;
//!
//! let mut table = Table::new(2, 3)?;
//! table.set_cell_text(0, 0, "A1")?;
//! table.set_column_width(0, 120)?;
//! writer.add_table(slide, 50, 50, table)?;
//! let package = writer.build()?;
//! package.save("table.ppt")?;
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

use super::text_format::Paragraph;
use litchi_core::unit::{EMUS_PER_INCH, EMUS_PER_PT, PPT_MASTER_UNITS_PER_INCH, pt_to_emu_i32};
use std::collections::BTreeMap;
use zerocopy::IntoBytes;

use super::core::WriteError;
use super::escher::{
    ChildAnchor, Error, EscherBuilder, EscherProperty, EscherSpData, EscherSpgrData,
    PROPERTY_FLAG_COMPLEX, ShapeFlags, build_client_textbox, header_version, record_type,
    shape_type,
};

/// Default cell width in points (matches POI `HSLFTableCell.DEFAULT_WIDTH`).
pub const DEFAULT_COLUMN_WIDTH_PT: i32 = 100;
/// Default cell height in points (matches POI `HSLFTableCell.DEFAULT_HEIGHT`).
pub const DEFAULT_ROW_HEIGHT_PT: i32 = 40;

/// Upper bound for table rows or columns; keeps allocations and the u16
/// Escher property headers well within format limits.
pub const MAX_TABLE_DIMENSION: usize = 1000;

/// A single cell border. Colors use the PPT RGBX byte order used by
/// [`ShapeColor`](super::shape_style::ShapeColor), and widths are points.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellBorder {
    /// RGBX color value.
    pub color: u32,
    /// Border width in points.
    pub width_pt: i32,
}

/// The four sides of a cell border.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CellBorderSide {
    /// Top edge.
    Top,
    /// Right edge.
    Right,
    /// Bottom edge.
    Bottom,
    /// Left edge.
    Left,
}

#[derive(Debug, Clone, Copy, Default)]
enum CellFill {
    #[default]
    Inherited,
    None,
    Solid(u32),
}

#[derive(Debug, Clone, Copy, Default)]
struct CellStyle {
    fill: CellFill,
    borders: [Option<CellBorder>; 4],
}

/// `TextHeaderAtom` text type used for table cells (4 = Other, same as
/// regular shapes written by this crate).
const CELL_TEXT_TYPE: u32 = 4;

/// `OfficeArt` `TertiaryOpt` record type (0xF122), which hosts the table
/// properties per [MS-ODRAW] and POI `EscherRecordTypes.USER_DEFINED`.
const RECORD_TYPE_TERTIARY_OPT: u16 = 0xF122;
/// `OfficeArt` `ChildAnchor` record type (0xF00F) per [MS-ODRAW].
const RECORD_TYPE_CHILD_ANCHOR: u16 = 0xF00F;
/// `PowerPoint` `OfficeArtClientAnchor` record type (0xF010).
const RECORD_TYPE_CLIENT_ANCHOR: u16 = 0xF010;
/// `OfficeArt` property id marking a group shape as a table ([MS-ODRAW]).
const PROP_GROUP_TABLE_PROPERTIES: u16 = 0x039F;
/// `OfficeArt` complex property id with one i32 row height per row.
const PROP_GROUP_TABLE_ROW_PROPERTIES: u16 = 0x03A0;

/// A table to place on a slide: a grid of text cells with configurable
/// row heights and column widths.
#[derive(Debug, Clone)]
pub struct Table {
    /// Number of rows.
    rows: usize,
    /// Number of columns.
    columns: usize,
    /// Column widths in EMUs, one per column.
    column_widths: Vec<i32>,
    /// Row heights in EMUs, one per row.
    row_heights: Vec<i32>,
    /// Cell texts in row-major order (`rows * columns` entries).
    cells: Vec<String>,
    paragraphs: BTreeMap<usize, (Vec<Paragraph>, Vec<crate::TextInteraction>)>,
    frame: Option<Box<crate::writer::shape_options::GroupFrame>>,
    spans: Vec<(usize, usize)>,
    /// Cell fills and borders in row-major order.
    styles: Vec<CellStyle>,
}

impl Table {
    /// Create a table with `rows` rows and `columns` columns.
    ///
    /// Cells start empty; every column is [`DEFAULT_COLUMN_WIDTH_PT`] points
    /// wide and every row [`DEFAULT_ROW_HEIGHT_PT`] points high.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn new(rows: usize, columns: usize) -> Result<Self, WriteError> {
        if rows == 0 || columns == 0 {
            return Err(invalid("table requires at least one row and one column"));
        }
        if rows > MAX_TABLE_DIMENSION || columns > MAX_TABLE_DIMENSION {
            return Err(invalid(format!(
                "table dimensions are limited to {MAX_TABLE_DIMENSION} rows/columns"
            )));
        }
        Ok(Self {
            rows,
            columns,
            column_widths: vec![pt_to_emu_i32(DEFAULT_COLUMN_WIDTH_PT); columns],
            row_heights: vec![pt_to_emu_i32(DEFAULT_ROW_HEIGHT_PT); rows],
            cells: vec![String::new(); rows * columns],
            paragraphs: BTreeMap::new(),
            frame: None,
            spans: vec![(1, 1); rows * columns],
            styles: vec![CellStyle::default(); rows * columns],
        })
    }

    /// Number of rows.
    #[must_use]
    pub const fn rows(&self) -> usize {
        self.rows
    }

    /// Number of columns.
    #[must_use]
    pub const fn columns(&self) -> usize {
        self.columns
    }

    /// Whether this position emits its own cell, including the origin of a merge.
    #[must_use]
    pub fn has_cell(&self, row: usize, column: usize) -> bool {
        row < self.rows && column < self.columns && self.spans[row * self.columns + column].0 != 0
    }

    /// Text of the cell at (`row`, `column`), or `None` if out of range.
    pub fn cell(&self, row: usize, column: usize) -> Option<&str> {
        if row >= self.rows || column >= self.columns {
            return None;
        }
        self.cells
            .get(row * self.columns + column)
            .map(String::as_str)
    }

    /// Set the text of the cell at (`row`, `column`).
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_cell_text(
        &mut self,
        row: usize,
        column: usize,
        text: impl Into<String>,
    ) -> Result<(), WriteError> {
        if row >= self.rows || column >= self.columns {
            return Err(invalid(format!(
                "cell ({row}, {column}) is outside a {}x{} table",
                self.rows, self.columns
            )));
        }
        self.paragraphs.remove(&(row * self.columns + column));
        self.cells[row * self.columns + column] = text.into();
        Ok(())
    }

    /// Set the cell's formatted paragraphs in reading order.
    pub fn set_cell_paragraphs(
        &mut self,
        row: usize,
        column: usize,
        paragraphs: Vec<Paragraph>,
    ) -> Result<(), WriteError> {
        self.set_cell_content(row, column, paragraphs, Vec::new())
    }

    /// Set the cell paragraphs together with actions on UTF-16 text ranges.
    ///
    /// # Errors
    ///
    /// Returns an error if the cell is outside the grid.
    pub fn set_cell_content(
        &mut self,
        row: usize,
        column: usize,
        paragraphs: Vec<Paragraph>,
        actions: Vec<crate::TextInteraction>,
    ) -> Result<(), WriteError> {
        if row >= self.rows || column >= self.columns {
            return Err(invalid("table cell is outside the grid"));
        }
        let index = row * self.columns + column;
        let mut text = String::new();
        for (n, p) in paragraphs.iter().enumerate() {
            if n > 0 {
                text.push('\r');
            }
            for run in &p.runs {
                text.push_str(&run.text);
            }
        }
        self.cells[index] = text;
        self.paragraphs.insert(index, (paragraphs, actions));
        Ok(())
    }

    /// Set the properties and action owned by the table frame.
    pub fn set_frame(&mut self, frame: super::shape_options::GroupFrame) {
        self.frame = Some(Box::new(frame));
    }

    /// Merge a rectangle of previously unmerged cells at its upper-left cell.
    ///
    /// # Errors
    ///
    /// Returns an error if the rectangle overlaps a merge or extends outside the grid.
    pub fn merge_cells(
        &mut self,
        row: usize,
        column: usize,
        rows: usize,
        columns: usize,
    ) -> Result<(), WriteError> {
        if rows == 0
            || columns == 0
            || rows > self.rows.saturating_sub(row)
            || columns > self.columns.saturating_sub(column)
        {
            return Err(invalid("table merge is outside the grid"));
        }
        for r in row..row + rows {
            if self.spans[r * self.columns + column..r * self.columns + column + columns]
                .iter()
                .any(|span| *span != (1, 1))
            {
                return Err(invalid("table merges overlap"));
            }
        }
        for r in row..row + rows {
            self.spans[r * self.columns + column..r * self.columns + column + columns].fill((0, 0));
        }
        self.spans[row * self.columns + column] = (rows, columns);
        Ok(())
    }

    /// Set a solid RGB fill for one cell.
    pub fn set_cell_fill_rgb(
        &mut self,
        row: usize,
        column: usize,
        color: u32,
    ) -> Result<(), WriteError> {
        let style = self.cell_style_mut(row, column)?;
        style.fill = CellFill::Solid(color);
        Ok(())
    }

    /// Set the line on one edge of a cell.
    pub fn set_cell_border(
        &mut self,
        row: usize,
        column: usize,
        side: CellBorderSide,
        border: CellBorder,
    ) -> Result<(), WriteError> {
        if border.width_pt <= 0 {
            return Err(invalid("cell border width must be positive"));
        }
        let style = self.cell_style_mut(row, column)?;
        style.borders[side.index()] = Some(border);
        Ok(())
    }

    fn cell_style_mut(&mut self, row: usize, column: usize) -> Result<&mut CellStyle, WriteError> {
        if row >= self.rows || column >= self.columns {
            return Err(invalid(format!(
                "cell ({row}, {column}) is outside a {}x{} table",
                self.rows, self.columns
            )));
        }
        Ok(&mut self.styles[row * self.columns + column])
    }

    /// Width of a column in points, or `None` if out of range.
    #[must_use]
    pub fn column_width(&self, column: usize) -> Option<i32> {
        self.column_widths
            .get(column)
            .map(|width| emu_to_pt_i32(*width))
    }

    /// Set the width of a column in points.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_column_width(&mut self, column: usize, width_pt: i32) -> Result<(), WriteError> {
        let Some(slot) = self.column_widths.get_mut(column) else {
            return Err(invalid(format!(
                "column {column} is outside a {}-column table",
                self.columns
            )));
        };
        if width_pt <= 0 {
            return Err(invalid("column width must be positive"));
        }
        *slot = i32::try_from(i64::from(width_pt) * EMUS_PER_PT)
            .map_err(|_err| invalid("column width exceeds the supported EMU range"))?;
        Ok(())
    }

    /// Height of a row in points, or `None` if out of range.
    #[must_use]
    pub fn row_height(&self, row: usize) -> Option<i32> {
        self.row_heights
            .get(row)
            .map(|height| emu_to_pt_i32(*height))
    }

    /// Set the height of a row in points.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_row_height(&mut self, row: usize, height_pt: i32) -> Result<(), WriteError> {
        let Some(slot) = self.row_heights.get_mut(row) else {
            return Err(invalid(format!(
                "row {row} is outside a {}-row table",
                self.rows
            )));
        };
        if height_pt <= 0 {
            return Err(invalid("row height must be positive"));
        }
        *slot = i32::try_from(i64::from(height_pt) * EMUS_PER_PT)
            .map_err(|_err| invalid("row height exceeds the supported EMU range"))?;
        Ok(())
    }

    /// Total table width in EMUs.
    pub(crate) fn width_emu(&self) -> Option<i32> {
        self.column_widths
            .iter()
            .try_fold(0_i32, |total, width| total.checked_add(*width))
    }

    /// Total table height in EMUs.
    pub(crate) fn height_emu(&self) -> Option<i32> {
        self.row_heights
            .iter()
            .try_fold(0_i32, |total, height| total.checked_add(*height))
    }

    /// Number of `OfficeArt` shapes this table occupies in its drawing:
    /// one group shape plus one shape per cell.
    pub(crate) fn shape_count(&self) -> u32 {
        1 + self
            .spans
            .iter()
            .zip(&self.styles)
            .filter(|((rows, _), _)| *rows != 0)
            .map(|(_, style)| {
                1 + if style.uniform() {
                    0
                } else {
                    style.borders.iter().flatten().count() as u32
                }
            })
            .sum::<u32>()
    }
}

/// A table with its top-left corner fixed on a slide.
#[derive(Debug, Clone)]
pub(crate) struct PositionedTable {
    /// X position in EMUs.
    pub x: i32,
    /// Y position in EMUs.
    pub y: i32,
    /// The table itself.
    pub table: Table,
}

impl PositionedTable {
    /// The editor works in master units. Round away from zero for the
    /// writer's truncation back to master units. Even across 1,000 bands
    /// the accumulated rounding is less than one master unit.
    pub(crate) fn grid(
        origin: (i16, i16),
        widths: &[i32],
        heights: &[i32],
        cells: Vec<String>,
    ) -> Option<Self> {
        let emu = |n: i32| {
            let units = i64::from(n) * EMUS_PER_INCH;
            ((units + units.signum() * (PPT_MASTER_UNITS_PER_INCH - 1)) / PPT_MASTER_UNITS_PER_INCH)
                as i32
        };
        if cells.len() != heights.len().checked_mul(widths.len())?
            || cells.iter().any(|s| s.contains(['\0', '\n']))
        {
            return None;
        }
        let mut table = Table::new(heights.len(), widths.len()).ok()?;
        for (sizes, bands) in [
            (&mut table.column_widths, widths),
            (&mut table.row_heights, heights),
        ] {
            for (size, &band) in sizes.iter_mut().zip(bands) {
                if !(1..=i32::from(u16::MAX)).contains(&band) {
                    return None;
                }
                *size = emu(band);
            }
        }
        table.cells = cells;
        // PowerPoint can paint an unspecified fill white even when the
        // slide supplies white text. Let the slide show through new cells.
        let outline = CellBorder {
            color: super::ShapeColor::scheme_line().to_rgbx(),
            width_pt: 1,
        };
        table.styles.fill(CellStyle {
            fill: CellFill::None,
            borders: [Some(outline); 4],
        });
        Some(Self {
            x: emu(origin.0.into()),
            y: emu(origin.1.into()),
            table,
        })
    }
}

/// Convert EMUs to PPT master units (576 per inch) without sign loss.
fn emu_to_master_i32(emu: i32) -> i32 {
    ((i64::from(emu) * PPT_MASTER_UNITS_PER_INCH) / EMUS_PER_INCH) as i32
}

/// Convert EMUs to whole points.
fn emu_to_pt_i32(emu: i32) -> i32 {
    (i64::from(emu) * 72 / EMUS_PER_INCH) as i32
}

fn invalid(message: impl Into<String>) -> WriteError {
    WriteError::InvalidData(message.into())
}

/// Build the `SpgrContainer` for a positioned table.
///
/// `group_spid` is the shape id of the table group; cell shapes are numbered
/// consecutively starting at `group_spid + 1`. Layout:
///
/// ```text
/// SpgrContainer
/// ├── SpContainer (table group header)
/// │   ├── Spgr          child-coordinate bounding box of the grid
/// │   ├── Sp            NOT_PRIMITIVE, GROUP | HAVE_ANCHOR flags
/// │   ├── TertiaryOpt   GroupTableProperties=1, GroupTableRowProperties=[heights]
/// │   └── ClientAnchor  table position on the slide (master units)
/// └── SpContainer × rows*columns (cells, row-major)
///     ├── Sp            RECTANGLE, CHILD | HAVE_ANCHOR | HAVE_SPT flags
///     ├── ChildAnchor   cell rectangle in group child coordinates
///     └── ClientTextbox cell text
/// ```
pub(crate) fn build_table_spgr_container(
    placed: &PositionedTable,
    group_spid: u32,
) -> Result<Vec<u8>, Error> {
    let table = &placed.table;
    let width_emu = table.width_emu().ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "total table width exceeds the supported EMU range",
        )
    })?;
    let height_emu = table.height_emu().ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "total table height exceeds the supported EMU range",
        )
    })?;
    let width_master = emu_to_master_i32(width_emu);
    let height_master = emu_to_master_i32(height_emu);

    let mut group = EscherBuilder::new(header_version::CONTAINER, 0, record_type::SPGR_CONTAINER);

    // Table group header SpContainer.
    let mut header = EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);

    let mut spgr = EscherBuilder::new(header_version::SPGR, 0, record_type::SPGR);
    spgr.add_data(
        EscherSpgrData {
            left: 0,
            top: 0,
            right: width_master,
            bottom: height_master,
        }
        .as_bytes(),
    );
    header.add_data(&spgr.build()?);

    let mut sp = EscherBuilder::new(
        header_version::SP,
        shape_type::NOT_PRIMITIVE,
        record_type::SP,
    );
    sp.add_data(
        EscherSpData::with_flags(group_spid, ShapeFlags::GROUP | ShapeFlags::HAVE_ANCHOR)
            .as_bytes(),
    );
    header.add_data(&sp.build()?);

    if let Some(frame) = &table.frame {
        header.add_data(&super::escher::frame_properties(frame)?);
    }
    header.add_data(&build_table_properties(&table.row_heights)?);

    let left = emu_to_master_i32(placed.x);
    let top = emu_to_master_i32(placed.y);
    let right = left.checked_add(width_master).ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table right edge exceeds the supported master-unit range",
        )
    })?;
    let bottom = top.checked_add(height_master).ok_or_else(|| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table bottom edge exceeds the supported master-unit range",
        )
    })?;
    let top_short = i16::try_from(top).map_err(|_err| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table top edge exceeds the PPT short-anchor range",
        )
    })?;
    let left_short = i16::try_from(left).map_err(|_err| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table left edge exceeds the PPT short-anchor range",
        )
    })?;
    let right_short = i16::try_from(right).map_err(|_err| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table right edge exceeds the PPT short-anchor range",
        )
    })?;
    let bottom_short = i16::try_from(bottom).map_err(|_err| {
        std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            "table bottom edge exceeds the PPT short-anchor range",
        )
    })?;
    let mut anchor = EscherBuilder::new(header_version::SIMPLE, 0, RECORD_TYPE_CLIENT_ANCHOR);
    // PPT's eight-byte SmallRectStruct stores top, left, right, bottom.
    anchor.add_data(&top_short.to_le_bytes());
    anchor.add_data(&left_short.to_le_bytes());
    anchor.add_data(&right_short.to_le_bytes());
    anchor.add_data(&bottom_short.to_le_bytes());
    header.add_data(&anchor.build()?);

    if let Some(click) = table.frame.as_ref().and_then(|f| f.click.as_ref()) {
        header.add_data(&super::escher::interaction_data(click)?);
    }
    group.add_data(&header.build()?);

    let coordinates = |sizes: &[i32]| {
        let mut total = 0;
        std::iter::once(0)
            .chain(sizes.iter().map(|size| {
                total += *size;
                emu_to_master_i32(total)
            }))
            .collect::<Vec<_>>()
    };
    let x = coordinates(&table.column_widths);
    let y = coordinates(&table.row_heights);
    let mut spid = group_spid + 1;
    for (index, &(rows, cols)) in table.spans.iter().enumerate() {
        if rows == 0 {
            continue;
        }
        let (row, col) = (index / table.columns, index % table.columns);
        let bounds = ChildAnchor {
            left: x[col],
            top: y[row],
            right: x[col + cols],
            bottom: y[row + rows],
        };
        let style = table.styles[index];
        group.add_data(&build_cell_container(
            spid,
            &table.cells[index],
            table.paragraphs.get(&index),
            bounds,
            style,
        )?);
        spid += 1;
        if !style.uniform() {
            for (side, border) in style.borders.iter().enumerate() {
                if let Some(border) = border {
                    group.add_data(&border_line(spid, bounds, side, *border)?);
                    spid += 1;
                }
            }
        }
    }

    group.build()
}

/// Build the `TertiaryOpt` record holding the table marker and row heights.
fn build_table_properties(row_heights_emu: &[i32]) -> Result<Vec<u8>, Error> {
    let rows = row_heights_emu.len();
    let rows_u16 = u16::try_from(rows).map_err(|_err| {
        std::io::Error::new(std::io::ErrorKind::InvalidInput, "too many table rows")
    })?;

    // Complex property payload: 6-byte array header + one i32 per row.
    let mut row_data = Vec::with_capacity(6 + rows * 4);
    row_data.extend_from_slice(&rows_u16.to_le_bytes()); // nElems
    row_data.extend_from_slice(&rows_u16.to_le_bytes()); // nElemsAlloc
    row_data.extend_from_slice(&4u16.to_le_bytes()); // cbElem (i32)
    for height in row_heights_emu {
        row_data.extend_from_slice(&emu_to_master_i32(*height).to_le_bytes());
    }

    let properties = [
        EscherProperty::new(PROP_GROUP_TABLE_PROPERTIES, 1),
        EscherProperty::new(
            PROP_GROUP_TABLE_ROW_PROPERTIES | PROPERTY_FLAG_COMPLEX,
            row_data.len() as u32,
        ),
    ];

    let mut opt = EscherBuilder::new(
        header_version::OPT,
        properties.len() as u16,
        RECORD_TYPE_TERTIARY_OPT,
    );
    for property in &properties {
        opt.add_data(property.as_bytes());
    }
    // Complex property data follows the property table, in order.
    opt.add_data(&row_data);
    opt.build()
}

/// Build one cell `SpContainer` (rectangle shape + anchor + text).
fn build_cell_container(
    spid: u32,
    text: &str,
    paragraphs: Option<&(Vec<Paragraph>, Vec<crate::TextInteraction>)>,
    bounds: ChildAnchor,
    style: CellStyle,
) -> Result<Vec<u8>, Error> {
    let mut cell = EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);

    let mut sp = EscherBuilder::new(header_version::SP, shape_type::RECTANGLE, record_type::SP);
    sp.add_data(
        EscherSpData::with_flags(
            spid,
            ShapeFlags::CHILD | ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT,
        )
        .as_bytes(),
    );
    cell.add_data(&sp.build()?);

    let mut anchor = EscherBuilder::new(header_version::SIMPLE, 0, RECORD_TYPE_CHILD_ANCHOR);
    anchor.add_data(bounds.as_bytes());
    cell.add_data(&anchor.build()?);

    let mut properties = Vec::new();
    match style.fill {
        CellFill::Inherited => {},
        CellFill::None => properties.push(EscherProperty::new(0x01BF, 0x0010_0000)),
        CellFill::Solid(color) => {
            properties.push(EscherProperty::new(0x0180, 0));
            properties.push(EscherProperty::new(0x0181, color));
            properties.push(EscherProperty::new(0x01BF, 0x0018_0018));
        },
    }
    let border = style.borders[0].filter(|_| style.uniform());
    if let Some(border) = border {
        properties.push(EscherProperty::new(0x01C0, border.color));
        properties.push(EscherProperty::new(
            0x01CB,
            u32::try_from(i64::from(border.width_pt) * EMUS_PER_PT).unwrap_or(u32::MAX),
        ));
        properties.push(EscherProperty::new(0x01FF, 0x0018_0018));
    }
    if border.is_none() {
        properties.push(EscherProperty::new(0x01ff, 0x0008_0000));
    }
    if !properties.is_empty() {
        let mut opt = EscherBuilder::new(
            header_version::OPT,
            properties.len() as u16,
            record_type::OPT,
        );
        for property in &properties {
            opt.add_data(property.as_bytes());
        }
        cell.add_data(&opt.build()?);
    }

    let body = match paragraphs {
        Some((paragraphs, actions)) => {
            super::escher::build_client_textbox_formatted_with_interactions(
                paragraphs,
                CELL_TEXT_TYPE,
                actions,
            )?
        },
        None => build_client_textbox(text, CELL_TEXT_TYPE)?,
    };
    cell.add_data(&body);

    cell.build()
}

impl CellStyle {
    fn uniform(&self) -> bool {
        self.borders.iter().all(|b| *b == self.borders[0])
    }
}

fn border_line(
    spid: u32,
    mut bounds: ChildAnchor,
    side: usize,
    border: CellBorder,
) -> Result<Vec<u8>, Error> {
    match side {
        0 => bounds.right = bounds.left,
        1 => bounds.bottom = bounds.top,
        2 => bounds.left = bounds.right,
        _ => bounds.top = bounds.bottom,
    }
    let mut line = EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);
    let mut sp = EscherBuilder::new(header_version::SP, 20, record_type::SP);
    sp.add_data(
        EscherSpData::with_flags(
            spid,
            ShapeFlags::CHILD | ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT,
        )
        .as_bytes(),
    );
    line.add_data(&sp.build()?);
    let mut opt = EscherBuilder::new(header_version::OPT, 3, record_type::OPT);
    let width = u32::try_from(i64::from(border.width_pt) * EMUS_PER_PT).unwrap_or(u32::MAX);
    opt.add_data(
        [
            EscherProperty::new(0x01c0, border.color),
            EscherProperty::new(0x01cb, width),
            EscherProperty::new(0x01ff, 0x0008_0008),
        ]
        .as_bytes(),
    );
    line.add_data(&opt.build()?);
    let mut anchor = EscherBuilder::new(0, 0, RECORD_TYPE_CHILD_ANCHOR);
    anchor.add_data(bounds.as_bytes());
    line.add_data(&anchor.build()?);
    line.build()
}

impl CellBorderSide {
    const fn index(self) -> usize {
        match self {
            Self::Left => 0,
            Self::Top => 1,
            Self::Right => 2,
            Self::Bottom => 3,
        }
    }
}

#[cfg(test)]
mod tests;

/// Append a new rectangle with its primary options before its child
/// anchor, as required by the OfficeArtSpContainer record order.
pub(crate) fn append_inserted_cell(
    out: &mut Vec<u8>,
    id: u32,
    text: &str,
    [left, top, right, bottom]: [i32; 4],
    style: &[u8],
) -> Result<(), Error> {
    use litchi_odraw::write::Header;

    let default = EscherProperty::new(0x01ff, 0x0008_0000);
    let opts = if style.is_empty() {
        default.as_bytes()
    } else {
        style
    };
    let body = build_client_textbox(text, CELL_TEXT_TYPE)?;
    // FSP (16), FOPT header (8), ChildAnchor (24), plus options and text.
    let len = (48 + opts.len() + body.len()) as u32;
    out.extend_from_slice(Header::new(15, 0, record_type::SP_CONTAINER, len).as_bytes());
    out.extend_from_slice(Header::new(2, shape_type::RECTANGLE, record_type::SP, 8).as_bytes());
    out.extend_from_slice(
        EscherSpData::with_flags(
            id,
            ShapeFlags::CHILD | ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT,
        )
        .as_bytes(),
    );
    out.extend_from_slice(
        Header::new(
            3,
            (opts.len() / 6) as u16,
            record_type::OPT,
            opts.len() as u32,
        )
        .as_bytes(),
    );
    out.extend_from_slice(opts);
    out.extend_from_slice(Header::new(0, 0, RECORD_TYPE_CHILD_ANCHOR, 16).as_bytes());
    out.extend_from_slice(
        ChildAnchor {
            left,
            top,
            right,
            bottom,
        }
        .as_bytes(),
    );
    out.extend(body);
    Ok(())
}
