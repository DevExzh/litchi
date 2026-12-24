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

use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xlsb::{
    self as xlsb,
    package::table::{Column, Range, StyleInfo, Table as List, Type},
};
use std::collections::HashSet;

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

fn names(list: &List) -> impl Iterator<Item = &str> {
    list.columns
        .iter()
        .filter_map(|c| c.caption.as_deref().or(c.name.as_deref()))
}

pub(in crate::format::xlsb) fn columns(list: &List) -> String {
    names(list).collect::<Vec<_>>().join(",")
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
            && (name.is_empty() || name.encode_utf16().count() > 255 || name.contains('\0'))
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
        let mut names = HashSet::new();
        let mut ids = HashSet::new();
        for (_, t) in book.structured_tables() {
            if old.is_some_and(|item| t.id == item.id) {
                continue;
            }
            ids.insert(t.id);
            for name in [t.display_name.as_ref(), t.name.as_ref()]
                .into_iter()
                .flatten()
            {
                names.insert(name.to_lowercase());
            }
        }
        names.extend(book.defined_names().iter().map(|n| n.to_lowercase()));
        if old.is_none() {
            table.id = (1..u32::MAX)
                .find(|id| !ids.contains(id))
                .ok_or_else(|| invalid("name", "no unused table id"))?;
            if table.name.is_none() {
                table.name = (1..u32::MAX)
                    .map(|i| format!("Table{i}"))
                    .find(|s| !names.contains(&s.to_lowercase()));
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
            if names.contains(&name.to_lowercase()) {
                return Err(unavailable(key, "table name already in use"));
            }
        }
        Ok(())
    }

    fn captions(&mut self, shown: Vec<String>) -> Result<()> {
        let table = &mut self.table;
        let r = table.range;
        let width = (r.last_column - r.first_column + 1) as usize;
        let key = self.keys[10].or(self.keys[2]).unwrap_or("columns");
        // The wire value is comma-joined and a source caption itself may
        // contain a comma. Keep the original boundaries on equal input.
        if !table.columns.is_empty()
            && self
                .columns
                .as_deref()
                .is_some_and(|text| text == columns(table))
        {
            return Ok(());
        }
        if self
            .columns
            .as_deref()
            .is_some_and(|s| s.split(',').count() != width)
        {
            return Err(
                invalid("columns", "expected one caption for each table column")
                    .with_property_wire(key),
            );
        }
        let mut names = self.columns.as_deref().map(|names| names.split(','));
        let mut seen = HashSet::new();
        let adding = table.columns.is_empty();
        // A later distinct heading keeps its text: a name made for an empty
        // or repeated one avoids all of them.
        let taken: HashSet<_> = shown.iter().map(|s| s.to_lowercase()).collect();
        let mut shown = shown.into_iter();
        for col in r.first_column..=r.last_column {
            let id = col - r.first_column + 1;
            let explicit = names.as_mut().and_then(Iterator::next);
            let name = match explicit {
                Some(name) => name.to_owned(),
                None if adding => {
                    let mut name = shown.next().unwrap_or_default();
                    let blank = name.is_empty();
                    if blank {
                        name = "Column".to_owned();
                    }
                    let free = |s: &str| {
                        let s = s.to_lowercase();
                        !seen.contains(&s) && !taken.contains(&s)
                    };
                    if blank || seen.contains(&name.to_lowercase()) {
                        name = (if blank { id } else { 2 }..)
                            .map(|i| format!("{name}{i}"))
                            .find(|s| free(s))
                            .unwrap_or_default();
                    }
                    name
                },
                None => break,
            };
            if name.is_empty()
                || name.encode_utf16().count() > 255
                || name.contains('\0')
                || !seen.insert(name.to_lowercase())
            {
                return Err(invalid(
                    "columns",
                    "expected distinct, nonempty captions of at most 255 characters",
                )
                .with_property_wire(key));
            }
            if adding {
                table.columns.push(Column {
                    id,
                    caption: Some(name),
                    ..Column::default()
                });
            } else {
                let c = &mut table.columns[(id - 1) as usize];
                if c.caption.as_ref().or(c.name.as_ref()) == Some(&name) {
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
            }
        }
        Ok(())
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
        let sync = table.header_row_count == 1
            && (keys[2].is_some() || keys[8].is_some() || keys[10].is_some());
        if renamed {
            request.identity(book, old)?;
        }
        let mut prior = 0;
        let mut middle = self.clone();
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
                base.edit_worksheet_settings_with_options(Default::default())
                    .and_then(|edit| edit.formula_blocks(sheet))
                    .map_err(authored)?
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
            let mut heads = Vec::new();
            if sync {
                for c in r.first_column..=r.last_column {
                    let head = match ws.get_cell(r.first_row, c) {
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
            }
            if adding || keys[10].is_some() {
                request.captions(heads)?;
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
                        (10, old.columns != table.columns),
                    ] {
                        if changed && let Some(key) = keys[i] {
                            return Err(unavailable(key, "the worksheet is protected"));
                        }
                    }
                }
            }
            if sync {
                let native = write::cell_transfer_limits(
                    write::cell_snapshot_budget(limits.max_snapshot_bytes())?,
                    limits,
                )?;
                let unchained;
                let source = if (r.first_column..=r.last_column).any(|c| {
                    ws.get_cell(r.first_row, c)
                        .is_some_and(|cell| cell.is_formula())
                }) {
                    // A cell that stops being a formula must leave the
                    // calculation order. The part is optional: without it
                    // the application derives the order again.
                    let mut chain = base.edit_calculation_chain().map_err(authored)?;
                    chain.remove().map_err(authored)?;
                    unchained = chain.commit().map_err(authored)?.into_package();
                    &unchained
                } else {
                    &*base
                };
                let mut cells = source.edit_cell_values_with_options(
                    sheet,
                    xlsb::cell_values::EditOptions::new().transfer_limits(native),
                )?;
                let mut changed = false;
                for (col, c) in (r.first_column..=r.last_column).zip(&table.columns) {
                    let name = c
                        .caption
                        .as_ref()
                        .or(c.name.as_ref())
                        .ok_or_else(|| invalid("columns", "missing column caption"))?;
                    if ws.get_cell(r.first_row, col).is_some_and(
                        |cell| matches!(cell.value(), CellValue::String(s) if *s == *name),
                    ) {
                        continue;
                    }
                    if ws.sheet_protection().is_some_and(|p| p.locked) {
                        return Err(unavailable(key, "the worksheet is protected"));
                    }
                    let at = xlsb::cell_values::Reference::new(r.first_row, col)?;
                    changed |= cells
                        .set_scalar(at, xlsb::cell_values::Scalar::Text(name.clone()))
                        .map_err(|err| match err {
                            xlsb::package::PackageError::Refused(_) => {
                                unavailable(key, "cannot update the table header cells")
                            },
                            err => authored(err),
                        })?;
                }
                if changed {
                    let commit = Commit::from_cell_native(
                        self,
                        cells.commit()?,
                        sheet,
                        native,
                        limits.max_snapshot_bytes(),
                        1,
                    )?;
                    prior = commit.snapshot_bytes();
                    middle = commit.into_file();
                }
            }
        }
        let Request { table, change, .. } = request;
        let updated;
        let owner = if prior == 0 {
            &*base
        } else {
            updated = middle.editor_for_write()?;
            &*updated
        };
        let maximum = limits.max_snapshot_bytes();
        let mut edit = owner.edit_worksheet_settings_with_options(
            xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum),
        )?;
        if let Some(before) = old {
            if table.name != before.name
                || table.display_name != before.display_name
                || table.columns != before.columns
            {
                edit.set_table_labels(sheet, index, &table)
                    .map_err(authored)?;
            }
            if table.style_info != before.style_info
                && let Some(style) = &table.style_info
            {
                edit.set_table_style(sheet, index, style)
                    .map_err(authored)?;
            }
            if change.reference.is_some() || change.header.is_some() || change.total.is_some() {
                edit.set_table_layout(sheet, index, change.reference, change.header, change.total)
                    .map_err(authored)?;
            }
        } else {
            edit.add_table(sheet, &table).map_err(authored)?;
        }
        let commit = middle.publish(edit.commit().map_err(authored)?, 1, maximum)?;
        Ok((
            self.combine(prior, commit, limits)?,
            feature_path(sheet, "table", Some(index)),
        ))
    }
}
