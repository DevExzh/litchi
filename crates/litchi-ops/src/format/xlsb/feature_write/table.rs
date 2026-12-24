//! Excel binary ListObjects. Plan the final range and labels before writing
//! either the header cells or the table part.

use super::{
    Code, Commit, Path, Props, Result, SemanticLimits, Xlsb, authored, error, feature_path, invalid,
};
pub(in crate::format::xlsb) mod headers;

use crate::format::xlsb::{node, projection, write};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::ValueType;

use std::collections::HashMap;

use headers::Names;
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xlsb::{
    self as xlsb,
    package::table::{Column, Range, StyleInfo, Table as List, Type},
};

const fn field(i: usize) -> Entry<usize> {
    Entry {
        spec: crate::format::workbook::table::PROPS[i],
        access: Access::SetAndAdd(i),
        clear: i == 3,
        constraint: Constraint::None,
    }
}

const fn alias(name: &'static str, entry: usize) -> Alias {
    Alias { name, entry }
}

static FIELDS: Table<usize, 11, 16> = Table::new(
    [
        field(0),
        field(1),
        field(2),
        field(3),
        field(4),
        field(5),
        field(6),
        field(7),
        field(8),
        field(9),
        field(10),
    ],
    [
        alias("range", 2),
        alias("showrowstripes", 4),
        alias("showbandedrows", 4),
        alias("bandrows", 4),
        alias("showcolumnstripes", 5),
        alias("showbandedcolumns", 5),
        alias("bandedcolumns", 5),
        alias("showcolstripes", 5),
        alias("bandcols", 5),
        alias("firstcolumn", 6),
        alias("showfirstcolumn", 6),
        alias("lastcolumn", 7),
        alias("showlastcolumn", 7),
        alias("showheader", 8),
        alias("totalsrow", 9),
        alias("showtotals", 9),
    ],
);

pub(in crate::format::xlsb) static PROPS: &[PropSpec] = &{
    let mut p = [PropSpec::new("totalFunction", ValueType::Text); 13];
    let fields = FIELDS.readable();
    let mut i = 0;
    while i < fields.len() {
        p[i] = fields[i];
        i += 1;
    }
    p[12] = PropSpec::new("totalLabel", ValueType::Text);
    p
};

fn caption(column: &Column) -> Option<&String> {
    column.caption.as_ref().or(column.name.as_ref())
}

/// Whether a text of at most 255 characters can be stored as a name.
fn is_name(text: &str) -> bool {
    !text.is_empty() && text.encode_utf16().count() <= 255 && !text.contains('\0')
}

pub(in crate::format::xlsb) fn columns(list: &List) -> String {
    let mut text = String::new();
    for (i, name) in list.columns.iter().filter_map(caption).enumerate() {
        if i > 0 {
            text.push(',');
        }
        text.push_str(name);
    }
    text
}

pub(in crate::format::xlsb) fn totals(
    list: &List,
    index: usize,
) -> Option<crate::node::Value<'static>> {
    static FUNCTIONS: [&str; 10] = [
        "none",
        "average",
        "count",
        "countNums",
        "max",
        "min",
        "sum",
        "stdDev",
        "var",
        "custom",
    ];
    let label = index == 12;
    if !list.columns.iter().any(|column| {
        if label {
            column.totals_row_label.is_some()
        } else {
            column.totals_row_function as usize != 0
        }
    }) {
        return None;
    }
    let mut text = String::new();
    for (i, col) in list.columns.iter().enumerate() {
        if i > 0 {
            text.push(',');
        }
        let function = col.totals_row_function as usize;
        text.push_str(if label {
            col.totals_row_label.as_deref().unwrap_or_default()
        } else {
            FUNCTIONS[function]
        });
    }
    Some(crate::node::Value::Text(text.into()))
}

#[cold]
fn unavailable(key: &str, message: &'static str) -> crate::error::Error {
    error(Code::UnsupportedProperty, message).with_property_wire(key)
}

struct Request<'a> {
    keys: [Option<&'a str>; 11],
    table: List,
    columns: Option<String>,
    change: crate::format::workbook::table::Change,
}

impl<'a> Request<'a> {
    fn read(old: Option<&List>, props: &'a Props<'_>) -> Result<Self> {
        let mut table = old.cloned().unwrap_or_else(|| List {
            header_row_count: 1,
            style_info: Some(StyleInfo {
                name: Some("TableStyleMedium2".into()),
                show_row_stripes: true,
                ..StyleInfo::default()
            }),
            comment: Some(String::new()),
            ..List::default()
        });
        let mut keys = [None; 11];
        let mut columns = None;
        let mut layout = Props::new();
        for (key, value) in props.iter() {
            let key = key.as_str();
            let (i, entry) = FIELDS.resolve(key).map_err(|e| e.with_property_wire(key))?;
            if keys[i].replace(key).is_some() {
                return Err(
                    error(Code::InvalidArgument, "a table property was assigned twice")
                        .with_property_wire(key),
                );
            }
            let slot = match i {
                0 => &mut table.name,
                1 => &mut table.display_name,
                10 => &mut columns,
                _ => {
                    layout.push(crate::Key::wire(entry.spec.name), value.reborrow());
                    continue;
                },
            };
            *slot = Some(
                value
                    .as_text()
                    .ok_or_else(|| {
                        error(Code::InvalidValue, "expected text").with_property_wire(key)
                    })?
                    .to_owned(),
            );
        }
        // As in XLSX, a rename sets both identifiers. An unchanged single
        // key leaves a source with distinct identifiers intact.
        if let (Some(_), Some(key)) = (keys[0], keys[1])
            && table.name != table.display_name
        {
            return Err(unavailable(key, "displayName must agree with name"));
        }
        if keys[0].is_some() && old.is_none_or(|t| t.name != table.name) {
            table.display_name = table.name.clone();
        } else if keys[1].is_some() && old.is_none_or(|t| t.display_name != table.display_name) {
            table.name = table.display_name.clone();
        }
        let mut change =
            crate::format::workbook::table::Change::read(&layout).map_err(|error| {
                if let Some((i, _)) = error.property_wire().and_then(|key| FIELDS.lookup(key))
                    && let Some(key) = keys[i]
                {
                    error.with_property_wire(key)
                } else {
                    error
                }
            })?;
        if let Some(Some(name)) = &change.name
            && !is_name(name)
        {
            return Err(invalid(
                "style",
                "expected a table style name of at most 255 characters",
            )
            .with_property_wire(keys[3].unwrap_or("style")));
        }
        // Keep existing data rows when toggling totals. An explicit ref
        // supplies the final bounds, including any visible total row.
        if let (Some(before), Some(total), None) = (old, change.total, change.reference)
            && total != (before.totals_row_count != 0)
        {
            let r = before.range;
            change.reference = Some(
                litchi_sheet::Rect::at(
                    r.first_row,
                    r.first_column,
                    r.last_row + if total { 2 } else { 0 },
                    r.last_column + 1,
                )
                .map_err(|_| {
                    unavailable(keys[9].unwrap_or("totalRow"), "no room for a totals row")
                })?,
            );
        }
        let reference = change.reference;
        if let Some(rect) = reference {
            table.range = Range {
                first_row: rect.start().row().get(),
                first_column: rect.start().column().get(),
                last_row: rect.end().0 - 1,
                last_column: rect.end().1 - 1,
            };
        }
        if let Some(visible) = change.header {
            table.header_row_count = u32::from(visible);
        }
        if let Some(visible) = change.total {
            table.totals_row_count = u32::from(visible);
            table.totals_row_shown = visible;
        }
        let mut style = table.style_info.take().unwrap_or_default();
        if let Some(name) = change.name.clone() {
            style.name = name;
        }
        style.show_row_stripes = change.rows.unwrap_or(style.show_row_stripes);
        style.show_column_stripes = change.columns.unwrap_or(style.show_column_stripes);
        style.show_first_column = change.first.unwrap_or(style.show_first_column);
        style.show_last_column = change.last.unwrap_or(style.show_last_column);
        if old.is_some_and(|t| t.style_info.is_some())
            || style != StyleInfo::default()
            || old.is_none()
        {
            table.style_info = Some(style);
        }
        if old.is_none() && reference.is_none() {
            return Err(invalid("ref", "a table needs a range"));
        }

        Ok(Self {
            keys,
            table,
            columns,
            change,
        })
    }

    fn identity(&mut self, book: &xlsb::Workbook, old: Option<&List>) -> Result<()> {
        let table = &mut self.table;
        // Names are workbook-wide. A manually named table can have the
        // same spelling as the default for a different numeric identifier.
        let mut names = Names::default();
        let mut ids = Vec::new();
        for (_, t) in book.structured_tables() {
            if old.is_some_and(|item| t.id == item.id) {
                continue;
            }
            ids.push(t.id);
            for name in [t.display_name.as_ref(), t.name.as_ref()]
                .into_iter()
                .flatten()
            {
                *names.count(name) += 1;
            }
        }
        for name in book.defined_names() {
            *names.count(name) += 1;
        }
        if old.is_none() {
            // The lowest unused identifier.
            ids.sort_unstable();
            table.id = 1;
            for id in ids {
                table.id += u32::from(id == table.id);
            }
            if table.name.is_none() {
                table.name = (1..u32::MAX)
                    .map(|i| format!("Table{i}"))
                    .find(|s| *names.count(s) == 0);
                table.display_name = table.name.clone();
            }
        }
        if let (Some(key), Some(name)) =
            (self.keys[0].or(self.keys[1]), table.display_name.as_deref())
        {
            let upper = name.to_ascii_uppercase();
            if xlsb::named_ranges::validate_name(name).is_err()
                || matches!(upper.as_str(), "R" | "C")
                || upper
                    .strip_prefix("RC")
                    .is_some_and(|c| c.bytes().all(|b| b.is_ascii_digit()))
                || name.contains(['?', '؟'])
            {
                return Err(
                    error(Code::InvalidValue, "invalid Excel table name").with_property_wire(key)
                );
            }
            if upper.starts_with("_XL") {
                return Err(unavailable(
                    key,
                    "XLSB reserves table names starting with _xl",
                ));
            }
            if *names.count(name) > 0 {
                return Err(unavailable(key, "table name already in use"));
            }
        }
        Ok(())
    }

    /// Move the columns of an existing table below a range that starts at
    /// `first`. A column that keeps its place in the sheet stays as it is.
    fn shift(&mut self, old: u32, first: u32) -> Result<()> {
        let table = &mut self.table;
        if table.table_type != Type::Range {
            return Err(unavailable(
                self.keys[2].unwrap_or("ref"),
                "cannot move mapped or query table columns",
            ));
        }
        let mut id = table.columns.iter().map(|c| c.id).max().unwrap_or(0);
        let before = std::mem::take(&mut table.columns);
        let width = u32::try_from(before.len()).unwrap_or(u32::MAX);
        let mut kept: HashMap<u32, Column> = (old..).zip(before).collect();
        for c in first..first.saturating_add(width) {
            table.columns.push(kept.remove(&c).unwrap_or_else(|| {
                id = id.saturating_add(1);
                Column {
                    id,
                    ..Column::default()
                }
            }));
        }
        Ok(())
    }

    /// Plan the column captions and tell whether any of them changes.
    fn captions(&mut self, shown: Vec<String>) -> Result<bool> {
        let table = &mut self.table;
        let r = table.range;
        let width = (r.last_column - r.first_column + 1) as usize;
        let key = self.keys[10].or(self.keys[2]).unwrap_or("columns");
        let adding = table.columns.is_empty();
        let mut taken = Names::default();
        let texts = match self.columns.take() {
            // The wire value is comma-joined and a source caption itself may
            // contain a comma. Keep the original boundaries on equal input.
            Some(text)
                if !adding
                    && text == columns(table)
                    && table.columns.iter().all(|c| caption(c).is_some()) =>
            {
                return Ok(false);
            },
            Some(text) => text.split(',').map(str::to_owned).collect(),
            None => {
                // A later distinct heading keeps its text: a name made for an
                // empty or repeated one avoids all of them.
                for name in &shown {
                    *taken.count(name) += 1;
                }
                shown
            },
        };
        if texts.len() != width {
            return Err(
                invalid("columns", "expected one caption for each table column")
                    .with_property_wire(key),
            );
        }
        let mut seen = Names::default();
        let mut changed = adding;
        for (id, mut name) in (1..).zip(texts) {
            let blank = name.is_empty();
            if self.keys[10].is_none() && (blank || *seen.count(&name) > 0) {
                let mut suffix = if blank { id } else { 2 };
                loop {
                    let made = format!("{}{suffix}", if blank { "Column" } else { &name });
                    if *seen.count(&made) + *taken.count(&made) == 0 {
                        name = made;
                        break;
                    }
                    suffix += 1;
                }
            }
            if !is_name(&name) || std::mem::replace(seen.count(&name), 1) > 0 {
                return Err(invalid(
                    "columns",
                    "expected distinct, nonempty captions of at most 255 characters",
                )
                .with_property_wire(key));
            }
            if adding {
                table.columns.push(Column {
                    id,
                    ..Column::default()
                });
            }
            let c = &mut table.columns[(id - 1) as usize];
            if caption(c) == Some(&name) {
                continue;
            }
            if table.table_type != Type::Range {
                return Err(unavailable(
                    key,
                    "cannot rename mapped or query table columns",
                ));
            }
            c.name = None;
            c.caption = Some(name);
            changed = true;
        }
        Ok(changed)
    }
}

/// Refuse to show a header row whose cells hold anything but the captions.
fn returnable(book: &xlsb::Workbook, ws: &xlsb::Worksheet, table: &List, key: &str) -> Result<()> {
    let r = table.range;
    for (col, column) in (r.first_column..).zip(&table.columns) {
        let Some(cell) = ws.get_cell(r.first_row, col) else {
            continue;
        };
        let text = shown(book, cell).filter(|_| !cell.is_formula());
        if text.is_none_or(|text| !text.is_empty() && Some(&text) != caption(column)) {
            let at = litchi_sheet::Rect::at(r.first_row, col, r.first_row + 1, col + 1)
                .map_or_else(|_| String::new(), litchi_sheet::Rect::a1);
            return Err(error(
                Code::UnsupportedProperty,
                format!(
                    "cell {at} holds other data than the column name; \
                     move it, or give new names with columns"
                ),
            )
            .with_property_wire(key));
        }
    }
    Ok(())
}

/// A refusal by the XLSB package, for the property that asked for it.
#[cold]
fn refused(key: &str, err: xlsb::package::PackageError) -> crate::error::Error {
    match err {
        xlsb::package::PackageError::Refused(_) => {
            error(Code::UnsupportedProperty, err.to_string()).with_property_wire(key)
        },
        err => authored(err),
    }
}

/// The text a cell shows, or `None` for a formula without a result.
fn shown(book: &xlsb::Workbook, cell: &xlsb::Cell) -> Option<String> {
    if let CellValue::String(text) = cell.value() {
        return Some(text.clone());
    }
    let text = headers::display(book, Some(cell), cell.value());
    (!text.is_empty() || !cell.is_formula()).then_some(text)
}

/// What a table range may neither contain nor cut. A conflict that the
/// previous range already had does not block a change.
fn overlaps(
    r: Range,
    old: Option<&List>,
    book: &xlsb::Workbook,
    (sheet, ordinal): (usize, usize),
    ws: &xlsb::Worksheet,
    blocks: &[Range],
) -> bool {
    let meets = |a: Range, b: Range| {
        a.first_row <= b.last_row
            && a.last_row >= b.first_row
            && a.first_column <= b.last_column
            && a.last_column >= b.first_column
    };
    let clash = |rows: (u32, u32), columns: (u32, u32)| {
        let other = Range {
            first_row: rows.0,
            last_row: rows.1,
            first_column: columns.0,
            last_column: columns.1,
        };
        meets(r, other) && !old.is_some_and(|t| meets(t.range, other))
    };
    book.structured_tables().iter().any(|(s, t)| {
        let o = t.range;
        *s == ordinal
            && old.is_none_or(|old| old.id != t.id)
            && clash((o.first_row, o.last_row), (o.first_column, o.last_column))
    }) || ws
        .auto_filter()
        .is_some_and(|f| clash((f.first_row, f.last_row), (f.first_column, f.last_column)))
        || ws
            .merged_cells()
            .iter()
            .any(|m| clash((m.row_first, m.row_last), (m.col_first, m.col_last)))
        || blocks
            .iter()
            .any(|b| clash((b.first_row, b.last_row), (b.first_column, b.last_column)))
        || book.pivot_views().iter().any(|view| {
            view.sheet_index() == sheet
                && view.location().is_some_and(|p| {
                    let (start, end) = (p.start(), p.end());
                    clash(
                        (start.row().get(), end.0 - 1),
                        (start.column().get(), end.1 - 1),
                    )
                })
        })
}

/// Whether a property of a new table is the range it cannot be made without.
pub(crate) fn is_range(key: &str) -> bool {
    FIELDS.lookup(key).is_some_and(|(i, _)| i == 2)
}

impl Xlsb {
    pub(in crate::format::xlsb) fn write_table(
        &self,
        sheet: usize,
        existing: Option<&node::TableItem>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let old = existing.map(|item| item.part.as_ref());

        let mut request = Request::read(old, props)?;
        let keys = request.keys;
        let base = self.editor_for_write()?;
        let book = projection(&base)?;
        let ordinal = book
            .sheet(sheet)?
            .and_then(|tab| tab.worksheet_position())
            .ok_or_else(|| error(Code::UnsupportedType, "tables belong to worksheets"))?
            .get();
        let index = existing.map_or_else(
            || {
                book.structured_tables()
                    .iter()
                    .filter(|(s, _)| *s == ordinal)
                    .count()
            },
            |item| item.index,
        );
        let table = &request.table;
        let r = table.range;
        let adding = old.is_none();
        let moved = old.is_none_or(|t| t.range != r);
        if !adding && table.columns.len() != (r.last_column - r.first_column + 1) as usize {
            return Err(unavailable(
                keys[2].unwrap_or("ref"),
                "a table resize must keep its column count",
            ));
        }
        if (moved || keys[8].is_some() || keys[9].is_some())
            && r.last_row
                .checked_sub(r.first_row)
                .is_none_or(|rows| rows < table.header_row_count + table.totals_row_count)
        {
            let message = "a table needs at least one data row";
            if !adding && let Some(key) = keys[2].or(keys[9]).or(keys[8]) {
                return Err(unavailable(key, message));
            }
            return Err(invalid("ref", message).with_property_wire(keys[2].unwrap_or("ref")));
        }
        let renamed =
            old.is_none_or(|t| t.name != table.name || t.display_name != table.display_name);
        // What the header cells of a new place hold names the columns. In
        // the old place, the captions return only to cells that are free.
        let header = table.header_row_count == 1;
        let given = keys[10].is_some();
        let away = old.is_none_or(|t| {
            (t.range.first_row, t.range.first_column) != (r.first_row, r.first_column)
        });
        let returns = header && !away && !given && old.is_some_and(|t| t.header_row_count == 0);
        let sync = header && (away || given || returns);
        if renamed {
            request.identity(book, old)?;
        }
        let shifted = old
            .map(|t| t.range.first_column)
            .filter(|first| *first != r.first_column);
        if let Some(first) = shifted {
            request.shift(first, r.first_column)?;
        }
        let shifted = shifted.is_some();
        let maximum = limits.max_snapshot_bytes();
        let mut cells = None;
        let mut warning = None;
        if moved || sync || keys[10].is_some() || renamed {
            let grid = book
                .grid(sheet)?
                .ok_or_else(|| error(Code::PathNotFound, "worksheet is missing"))?;
            let ws = grid.worksheet();
            if keys[2].is_none()
                && moved
                && !adding
                && request.table.totals_row_count == 1
                && (r.first_column..=r.last_column).any(|c| {
                    ws.get_cell(r.last_row, c)
                        .is_some_and(|cell| shown(book, cell).is_none_or(|s| !s.is_empty()))
                })
            {
                return Err(unavailable(
                    keys[9].unwrap_or("totalRow"),
                    "the row below the table is occupied",
                ));
            }
            let blocks = if moved {
                let mut probe = headers::settings(&base, maximum)?;
                if shifted {
                    probe
                        .set_table_columns(sheet, index, &request.table.columns)
                        .map_err(|err| refused(keys[2].unwrap_or("ref"), err))?;
                }
                probe.formula_blocks(sheet).map_err(authored)?
            } else {
                Vec::new()
            };
            if moved && overlaps(r, old, book, (sheet, ordinal), ws, &blocks) {
                return Err(unavailable(
                    keys[2].or(keys[9]).unwrap_or("ref"),
                    "a table range overlapping another table, worksheet filter, merged cells, \
                     array formula, data table or PivotTable",
                ));
            }
            let key = keys[10].or(keys[2]).or(keys[8]).unwrap_or("columns");
            if returns {
                returnable(book, ws, &request.table, keys[8].unwrap_or("headerRow"))?;
            }
            let mut recaptioned = false;
            if adding || given || shifted || (header && away) {
                let mut heads = Vec::new();
                for (i, c) in (r.first_column..=r.last_column).enumerate() {
                    let head = match ws.get_cell(r.first_row, c) {
                        _ if !header => request
                            .table
                            .columns
                            .get(i)
                            .and_then(caption)
                            .cloned()
                            .unwrap_or_default(),
                        Some(cell) => shown(book, cell).ok_or_else(|| {
                            unavailable(
                                keys[2].unwrap_or(key),
                                "a header cell holds a formula without a calculated value",
                            )
                        })?,
                        None => String::new(),
                    };
                    heads.push(head);
                }
                recaptioned = request.captions(heads)?;
            }
            if request.table.totals_row_count == 1 && (moved || keys[9].is_some()) {
                // The text of a visible totals cell is also the column's
                // total ([MS-XLSB] 2.4.101).
                for (c, column) in (r.first_column..).zip(&mut request.table.columns) {
                    if column.totals_row_function as usize == 0
                        && let Some(CellValue::String(text)) =
                            ws.get_cell(r.last_row, c).map(|cell| cell.value())
                        && (1..=8189).contains(&text.encode_utf16().count())
                    {
                        column.totals_row_label = Some(text.clone());
                    }
                }
            }
            let table = &request.table;
            if ws.sheet_protection().is_some_and(|p| p.locked) {
                if adding {
                    return Err(unavailable(
                        keys[2].unwrap_or("ref"),
                        "the worksheet is protected",
                    ));
                }
                if let Some(old) = old {
                    for (i, changed) in [
                        (0, old.name != table.name),
                        (1, old.display_name != table.display_name),
                        (10, recaptioned),
                    ] {
                        if changed && let Some(key) = keys[i] {
                            return Err(unavailable(key, "the worksheet is protected"));
                        }
                    }
                }
            }
            if sync {
                if !given
                    && (r.first_column..=r.last_column).any(|c| {
                        ws.get_cell(r.first_row, c)
                            .is_some_and(|cell| cell.is_formula())
                    })
                {
                    warning = Some(
                        "a table header cell holds text; a formula there was replaced by its value",
                    );
                }
                cells = self.write_headers(&base, sheet, ws, table, key, limits)?;
            }
        }
        let Request { table, change, .. } = request;
        if table.header_row_count == 0
            && old
                .filter(|t| t.header_row_count != 0)
                .and_then(|t| t.auto_filter.as_ref())
                .is_some_and(|f| {
                    f.has_unmodeled_records() || f.columns().iter().any(|c| c.values().is_some())
                })
        {
            warning = Some(
                "a table without a header row has no filter; its filter criteria were removed",
            );
        }
        let commit = headers::publish(self, cells.ok_or(&*base), maximum, &mut |edit| {
            let Some(before) = old else {
                return edit.add_table(sheet, &table);
            };
            if shifted {
                edit.set_table_columns(sheet, index, &table.columns)?;
            }
            edit.set_table_labels(sheet, index, &table)?;
            if table.style_info != before.style_info
                && let Some(style) = &table.style_info
            {
                edit.set_table_style(sheet, index, style)?;
            }
            if change.reference.is_some() || change.header.is_some() || change.total.is_some() {
                edit.set_table_layout(sheet, index, change.reference, change.header, change.total)?;
            }
            Ok(())
        })?;
        Ok((
            commit.with_warning(warning),
            feature_path(sheet, "table", Some(index)),
        ))
    }

    /// Store the captions as text in the header cells of a planned table.
    fn write_headers(
        &self,
        base: &xlsb::Package,
        sheet: usize,
        ws: &xlsb::Worksheet,
        table: &List,
        key: &str,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let row = table.range.first_row;
        let mut formula = false;
        let mut names = Vec::new();
        for (col, name) in (table.range.first_column..).zip(table.columns.iter().map(caption)) {
            let name = name.ok_or_else(|| invalid("columns", "missing column caption"))?;
            let cell = ws.get_cell(row, col);
            formula |= cell.is_some_and(|cell| cell.is_formula());
            if !cell.is_some_and(|c| {
                !c.is_formula() && matches!(c.value(), CellValue::String(s) if s == name)
            }) {
                names.push((col, name));
            }
        }
        if names.is_empty() {
            return Ok(None);
        }
        if ws.sheet_protection().is_some_and(|p| p.locked) {
            return Err(unavailable(key, "the worksheet is protected"));
        }
        let maximum = limits.max_snapshot_bytes();
        let native = write::cell_transfer_limits(write::cell_snapshot_budget(maximum)?, limits)?;
        let unchained;
        let mut source = base;
        if formula {
            let mut chain = headers::settings(base, maximum)?;
            chain.remove_calculation_chain().map_err(authored)?;
            unchained = chain.commit().map_err(authored)?.into_package();
            source = &unchained;
        }
        let mut cells = source.edit_cell_values_with_options(
            sheet,
            xlsb::cell_values::EditOptions::new().transfer_limits(native),
        )?;
        for (col, name) in names {
            let at = xlsb::cell_values::Reference::new(row, col)?;
            cells
                .set_scalar(at, xlsb::cell_values::Scalar::Text(name.clone()))
                .map_err(|err| match err {
                    err @ xlsb::package::PackageError::Refused(_) => refused(key, err),
                    err => authored(err),
                })?;
        }
        Commit::from_cell_native(self, cells.commit()?, sheet, native, maximum, 1).map(Some)
    }
}
