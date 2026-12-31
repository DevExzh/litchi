//! Worksheet tables. Resolve the final geometry and headings against the
//! same worksheet snapshot, then publish cell and feature changes together.
use super::{Code, Error, Props, Result, SemanticLimits, WriteCommit, Xls, error, native, sf};
use crate::format::{
    workbook::table,
    xls::{owner::SheetHandle, write},
};
use crate::{
    Key,
    node::spec::PropSpec,
    value::{Scalar, ValueType},
};
use litchi_core::{
    Position,
    sheet::{Cell as _, CellValue, WorkbookTrait as _},
};
use litchi_xls::sheet_name::key as folded;
use litchi_xls::{
    ListColumnId, ListObject, ListObjectColumn, ListObjectId, ListObjectRange,
    ListObjectStyleOptions as Style,
    cell_values::{Reference, Selector, Value},
};
use std::collections::HashSet;

pub(in crate::format::xls) static PROPS: &[PropSpec] = &{
    let mut fields = [PropSpec::new("autoFilter", ValueType::Bool); 12];
    let mut i = 0;
    while i < fields.len() {
        if i < 11 {
            fields[i] = table::PROPS[i];
        }
        fields[i].access.add = true;
        fields[i].access.set = true;
        i += 1;
    }
    fields
};

#[cold]
fn unsupported(key: &str, msg: &str) -> Error {
    error(Code::UnsupportedProperty, msg).with_property_wire(key)
}
#[cold]
fn invalid(key: &str, msg: &str) -> Error {
    error(Code::InvalidValue, msg).with_property_wire(key)
}

struct Request<'a> {
    keys: [Option<&'a str>; 12],
    text: [Option<&'a str>; 12],
    filter: Option<bool>,
    change: table::Change,
}

impl<'a> Request<'a> {
    fn read(props: &'a Props<'_>) -> Result<Self> {
        let mut keys = [None; 12];
        let mut text = [None; 12];
        let mut layout = Props::new();
        let mut filter = None;
        for (k, v) in props.iter() {
            let k = k.as_str();
            let canonical = table::canonical(k);
            let i = PROPS
                .iter()
                .position(|p| p.name.eq_ignore_ascii_case(canonical))
                .ok_or_else(|| unsupported(k, "unknown table property"))?;
            if keys[i].replace(k).is_some() {
                return Err(
                    error(Code::InvalidArgument, "a table property was assigned twice")
                        .with_property_wire(k),
                );
            }
            match i {
                0 | 1 | 2 | 10 => {
                    text[i] = Some(
                        v.as_text()
                            .ok_or_else(|| invalid(k, "expected table property text"))?,
                    )
                },
                11 => {
                    let mut scratch = crate::props::CoerceScratch::new();
                    let Ok(Some(Scalar::Bool(flag))) = v.coerce(ValueType::Bool, &mut scratch)
                    else {
                        return Err(invalid(k, "expected a table flag"));
                    };
                    filter = Some(flag);
                },
                _ => layout.push(Key::wire(PROPS[i].name), v.reborrow()),
            }
        }
        let key = |i: usize| keys[i].unwrap_or(PROPS[i].name);
        if text[0].is_some() && text[1].is_some() && text[0] != text[1] {
            return Err(unsupported(key(1), "displayName must agree with name"));
        }
        let change = table::Change::read(&layout).map_err(|e| {
            if let Some(i) = e
                .property_wire()
                .and_then(|wire| PROPS.iter().position(|p| p.name == wire))
            {
                e.with_property_wire(key(i))
            } else {
                e
            }
        })?;
        Ok(Self {
            keys,
            text,
            filter,
            change,
        })
    }
}

struct Headings {
    cols: Vec<ListObjectColumn>,
    headings: Vec<(u16, String)>,
}

/// Resolve header captions before changing cells. Equal comma-joined
/// captions keep the original column boundaries, even on a range move.
fn headings(
    grid: &litchi_xls::Worksheet,
    old: Option<&ListObject>,
    area: sf::Area,
    header: bool,
    requested: Option<&str>,
    column_key: &str,
) -> Result<Headings> {
    let same = old.is_some_and(|t| {
        t.range().first_row() == area.first_row && t.range().first_column() == area.first_column
    });
    let mut headings = Vec::new();
    let mut cols = Vec::new();
    let mut taken = HashSet::new();
    let names = requested.filter(|s| {
        old.is_none_or(|t| {
            *s != t
                .columns()
                .iter()
                .map(ListObjectColumn::name)
                .collect::<Vec<_>>()
                .join(",")
        })
    });
    let mut supplied = names.into_iter().flat_map(|s| s.split(','));
    let mut duplicates = std::collections::HashMap::new();
    for (i, c) in (area.first_column..=area.last_column).enumerate() {
        let column = old.and_then(|t| t.columns().get(i));
        let cell = grid.get_cell(area.first_row.into(), c.into());
        let displayed;
        let shown = match cell {
            Some(v)
                if header
                    && !v.is_formula()
                    && !matches!(v.value(), CellValue::String(_) | CellValue::Empty) =>
            {
                let formats = grid.formatting();
                let code = crate::view::sheet::display::xls(formats, v.xf_index());
                displayed = litchi_sheet::number_format::display(
                    v.value(),
                    code,
                    formats.date_system() == litchi_xls::DateSystem::Excel1904,
                )
                .to_string();
                displayed.as_str()
            },
            _ => cell.and_then(|v| v.value().as_str()).unwrap_or(""),
        };
        let mut caption = supplied
            .next()
            .unwrap_or_else(|| {
                if requested.is_some() && names.is_none() || same || !header {
                    column.map_or("", ListObjectColumn::name)
                } else {
                    shown
                }
            })
            .to_owned();
        if caption.is_empty() {
            caption = format!("Column{}", i + 1);
        }
        if !taken.insert(folded(&caption)) {
            if requested.is_some() {
                return Err(invalid(column_key, "expected distinct table headings"));
            }
            let base = caption;
            let count = duplicates.entry(folded(&base)).or_insert(1);
            loop {
                *count += 1;
                caption = format!("{base}{count}");
                if taken.insert(folded(&caption)) {
                    break;
                }
            }
        }
        if header
            && (requested.is_some() || !same || old.is_some_and(|t| !t.has_header_row()))
            && cell.and_then(|v| v.value().as_str()) != Some(caption.as_str())
        {
            if same && requested.is_none() && !shown.is_empty() {
                return Err(unsupported(
                    column_key,
                    "clear the header cells before restoring the table headings",
                ));
            }
            if cell.is_some_and(|v| v.is_formula()) {
                return Err(unsupported(
                    column_key,
                    "the table header would overwrite a formula",
                ));
            }
            headings.push((c, caption.clone()));
        }
        let named = match column {
            Some(c) => c.clone().with_name(caption),
            None => ListObjectColumn::try_new(ListColumnId::try_new(i as u32 + 1)?, caption),
        };
        cols.push(named.map_err(|_| invalid(column_key, "invalid table heading"))?);
    }
    if supplied.next().is_some() {
        return Err(invalid(column_key, "too many headings for the table width"));
    }
    Ok(Headings { cols, headings })
}

impl Xls {
    fn identity(
        &self,
        old: Option<&ListObject>,
        name: Option<&str>,
        key: &str,
    ) -> Result<(ListObjectId, String)> {
        if let Some(t) = old
            && name.is_none_or(|s| s == t.name())
        {
            return Ok((t.id(), t.name().into()));
        }
        let book = self.owner().reader_ref()?;
        let mut names = HashSet::new();
        let mut id = 0;
        for i in 0..book.worksheet_count() {
            for t in book.xls_worksheet(i)?.list_objects() {
                if old.is_some_and(|o| std::ptr::eq(o, t)) {
                    continue;
                }
                id = id.max(t.id().value());
                names.insert(folded(t.name()));
            }
        }
        for n in book.defined_names() {
            names.insert(folded(&n.name));
        }
        let id = match old {
            Some(t) => t.id(),
            None => ListObjectId::try_new(id.checked_add(1).unwrap_or(0))
                .map_err(|_| unsupported(key, "no free table identifier"))?,
        };
        if let Some(s) = name {
            if names.contains(&folded(s)) {
                return Err(unsupported(key, "table name already in use"));
            }
            return Ok((id, s.to_owned()));
        }
        let mut n = 1;
        while names.contains(&format!("table{n}")) {
            n += 1;
        }
        Ok((id, format!("Table{n}")))
    }

    fn table_style(
        &self,
        old: Option<&ListObject>,
        change: &table::Change,
        key: &str,
    ) -> Result<Style> {
        let previous = old.and_then(ListObject::style);
        let mut style_name = match &change.name {
            None => previous.map_or("TableStyleMedium2", Style::name),
            Some(Some(s)) if !s.eq_ignore_ascii_case("none") => s.as_str(),
            Some(_) => "",
        };
        if !style_name.is_empty()
            && previous.is_none_or(|s| s.name() != style_name)
            && !Style::is_builtin(style_name)
        {
            style_name = self
                .owner()
                .reader_ref()?
                .table_styles()
                .and_then(|styles| {
                    styles.custom_styles().iter().find(|s| {
                        s.name().eq_ignore_ascii_case(style_name) && s.is_available_for_tables()
                    })
                })
                .ok_or_else(|| {
                    unsupported(
                        key,
                        "choose a built-in table style or a table style in this workbook",
                    )
                })?
                .name();
        }
        let style = if style_name.is_empty() {
            Style::default()
        } else {
            Style::try_new(style_name).map_err(|_| invalid(key, "invalid table style"))?
        };
        Ok(style
            .with_row_stripes(
                change
                    .rows
                    .unwrap_or(previous.is_none_or(Style::shows_row_stripes)),
            )
            .with_column_stripes(
                change
                    .columns
                    .unwrap_or(previous.is_some_and(Style::shows_column_stripes)),
            )
            .with_first_column(
                change
                    .first
                    .unwrap_or(previous.is_some_and(Style::shows_first_column)),
            )
            .with_last_column(
                change
                    .last
                    .unwrap_or(previous.is_some_and(Style::shows_last_column)),
            )
            .with_default_style(
                previous.is_some_and(|s| s.is_default_style() && s.name() == style_name),
            ))
    }

    pub(super) fn table(
        &self,
        sheet: usize,
        index: Option<usize>,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, usize)> {
        let grid = SheetHandle::at(self, sheet)?
            .ok_or_else(|| error(Code::PathNotFound, "missing sheet"))?
            .eager_worksheet()?;
        let tables = grid.list_objects();
        let old = index
            .map(|i| {
                tables
                    .get(i)
                    .ok_or_else(|| error(Code::PathNotFound, "missing table"))
            })
            .transpose()?;
        let index = index.unwrap_or(tables.len());
        let max = limits.max_snapshot_bytes();
        let Some(props) = props else {
            let mut edit = self.feature_edit(max)?;
            edit.change_table(sheet, old, None).map_err(native)?;
            return Ok((self.commit_features(edit, limits)?, index));
        };
        let Request {
            keys,
            text,
            filter,
            change,
        } = Request::read(props)?;
        let key = |i: usize| keys[i].unwrap_or(PROPS[i].name);
        let name_key = keys[0].or(keys[1]).unwrap_or("name");
        let (id, name) = self.identity(old, text[0].or(text[1]), name_key)?;
        let header = change
            .header
            .unwrap_or(old.is_none_or(ListObject::has_header_row));
        let total = change
            .total
            .unwrap_or(old.is_some_and(ListObject::has_totals_row));
        if !header && filter == Some(true) {
            return Err(unsupported(key(11), "AutoFilter requires a header row"));
        }
        let filter = header
            && filter
                .unwrap_or_else(|| old.is_none_or(|t| !t.has_header_row() || t.shows_autofilter()));
        let range_key = keys[2].or(keys[9]).or(keys[8]).unwrap_or("ref");
        let mut area = match (text[2], old) {
            (Some(s), _) => super::parse_area(s)
                .ok_or_else(|| invalid(key(2), "supply a rectangular table range"))?,
            (None, Some(t)) => {
                let r = t.range();
                sf::Area::new(
                    r.first_row(),
                    r.first_column(),
                    r.last_row(),
                    r.last_column(),
                )
            },
            _ => return Err(invalid("ref", "a table needs a range that it can use")),
        };
        if old.map_or(total, |t| text[2].is_none() && total != t.has_totals_row()) {
            area.last_row = if total {
                area.last_row.checked_add(1)
            } else {
                area.last_row.checked_sub(1)
            }
            .ok_or_else(|| unsupported(key(9), "no room for a totals row"))?;
        }
        // Setting ref changes the definition only. A formula left at
        // the old address would disagree with the column's stored total.
        if total
            && let Some(t) = old.filter(|t| t.has_totals_row())
            && (area.last_row, area.first_column)
                != (t.range().last_row(), t.range().first_column())
            && t.columns().iter().any(|c| {
                c.total_aggregation() != litchi_xls::ListTotalAggregation::None
                    || c.total_string().is_some()
            })
        {
            return Err(unsupported(
                range_key,
                "clear the column totals before moving the totals row",
            ));
        }
        // An explicit range already includes its totals row. Only the
        // current totals cells may be occupied, in either key order.
        if total
            && (area.first_column..=area.last_column).any(|c| {
                !old.is_some_and(|t| {
                    t.has_totals_row()
                        && t.range().last_row() == area.last_row
                        && (t.range().first_column()..=t.range().last_column()).contains(&c)
                }) && grid
                    .get_cell(area.last_row.into(), c.into())
                    .is_some_and(|v| v.is_formula() || !matches!(v.value(), CellValue::Empty))
            })
        {
            let field = if old.is_none_or(|t| !t.has_totals_row()) {
                key(9)
            } else {
                key(2)
            };
            return Err(unsupported(
                field,
                "the totals row would take over occupied cells",
            ));
        }
        let range = ListObjectRange::try_new(
            area.first_row,
            area.last_row,
            area.first_column,
            area.last_column,
        )
        .map_err(|_| invalid(range_key, "supply a rectangular table range"))?;
        if old.is_some_and(|t| t.columns().len() != range.column_count()) {
            return Err(unsupported(
                key(2),
                "a table resize must keep its column count",
            ));
        }
        if (area.last_row - area.first_row < u16::from(header) + u16::from(total))
            && old.is_none_or(|t| {
                t.range() != range || t.has_totals_row() != total || t.has_header_row() != header
            })
        {
            return Err(if old.is_some() {
                unsupported(range_key, "a table needs at least one data row")
            } else {
                invalid(range_key, "a table needs at least one data row")
            });
        }
        if old.is_none_or(|t| t.range() != range) {
            if tables
                .iter()
                .any(|t| t.id() != id && t.range().overlaps(range))
                || grid
                    .merged_cells()
                    .iter()
                    .any(|r| area.overlaps((*r).into()))
            {
                return Err(unsupported(
                    range_key,
                    "the table would overlap another table or a merged range",
                ));
            }
            if grid.pivot_tables().iter().any(|p| {
                let v = &p.view;
                area.overlaps(sf::Area::new(
                    v.first_row,
                    v.first_col,
                    v.last_row,
                    v.last_col,
                ))
            }) || grid.array_formulas().any(|a| {
                let r = a.range();
                area.overlaps(sf::Area::new(
                    r.first().row(),
                    r.first().col().into(),
                    r.last().row(),
                    r.last().col().into(),
                ))
            }) || grid.data_tables().iter().any(|t| {
                let r = t.range();
                area.overlaps(sf::Area::new(
                    r.first_row(),
                    r.first_col().into(),
                    r.last_row(),
                    r.last_col().into(),
                ))
            }) {
                return Err(unsupported(
                    range_key,
                    "the table would overlap a pivot table, array formula or data table",
                ));
            }
            if grid.autofilter().is_some()
                && self
                    .owner()
                    .sheet_features(sheet, sf::FeatureSet::AUTO_FILTER)?
                    .auto_filter
                    .is_some_and(|f| f.area.is_none_or(|r| area.overlaps(r)))
            {
                return Err(unsupported(
                    range_key,
                    "the table would overlap the worksheet AutoFilter",
                ));
            }
        }
        let style = self.table_style(old, &change, key(3))?;
        let style_len = style.name().len();
        let column_key = keys[10].unwrap_or(range_key);
        let Headings { mut cols, headings } =
            headings(grid, old, area, header, text[10], column_key)?;
        // The newly exposed totals row was checked empty above. A hidden
        // total left in the column would resurrect a formula the user cleared.
        if total && old.is_some_and(|t| !t.has_totals_row()) {
            for column in &mut cols {
                *column = ListObjectColumn::try_new(column.id(), column.name())?;
            }
        }
        let table = ListObject::try_new(id, name, range, cols, style)
            .map_err(|_| invalid(name_key, "invalid Excel table name"))?
            .with_header_row(header)
            .map_err(|_| invalid(key(8), "invalid table header"))?
            .with_totals_row(total)
            .map_err(|_| invalid(key(9), "no room for a totals row"))?
            .with_autofilter(filter)
            .map_err(|_| invalid(key(11), "AutoFilter requires a header row"))?;
        let column_bytes = table
            .columns()
            .iter()
            .map(|c| c.name().len() + 64)
            .sum::<usize>();
        crate::format::xls::structure::admit(
            1 + headings.len(),
            column_bytes + table.name().len() + style_len,
            limits,
        )?;
        if !headings.is_empty() && grid.protection().is_protected() {
            return Err(unsupported(
                column_key,
                "unprotect the worksheet before changing table headings",
            ));
        }
        let prior = if headings.is_empty() {
            None
        } else {
            let mut edit = self
                .editable_package_for_write_with_snapshot_limit(max)?
                .edit()
                .map_err(write::native_edit_error)?;
            for (c, s) in headings {
                let at = Reference::new(area.first_row.into(), c.into())?;
                let tab = Selector::Position(Position::new(sheet));
                let value = Value::Text(s);
                if edit
                    .source_cell(tab, at)
                    .map_err(write::native_edit_error)?
                    .is_some()
                {
                    edit.set_value(tab, at, value)
                } else {
                    edit.insert_cell(tab, at, value)
                }
                .map_err(write::native_edit_error)?;
            }
            Some(write::finish_commit(
                self,
                edit.commit().map_err(write::native_edit_error)?,
                1,
                limits,
            )?)
        };
        let mut edit = match &prior {
            Some(c) => c.after.feature_edit(max.saturating_sub(c.snapshot_bytes))?,
            None => self.feature_edit(max)?,
        };
        // Warning mode retries the other assignments, including ones
        // that already match. Attribute a refusal to the changed field.
        let field = old
            .and_then(|t| {
                if t.has_header_row() != header {
                    keys[8]
                } else if t.shows_autofilter() != filter {
                    keys[11]
                } else if t.range() != range {
                    Some(range_key)
                } else if t.name() != table.name() {
                    Some(name_key)
                } else if t
                    .columns()
                    .iter()
                    .map(ListObjectColumn::name)
                    .ne(table.columns().iter().map(ListObjectColumn::name))
                {
                    keys[10]
                } else {
                    None
                }
            })
            .or_else(|| keys.iter().flatten().next().copied())
            .unwrap_or("ref");
        edit.change_table(sheet, old, Some(&table))
            .map_err(|e| match e {
                sf::edit::Error::Refused(r)
                    if r.kind() == litchi_core::edit::RefusalKind::InvalidValue =>
                {
                    invalid(name_key, "invalid Excel table name")
                },
                sf::edit::Error::Refused(r) => unsupported(field, r.reason()),
                e => native(e),
            })?;
        let commit = match prior {
            Some(c) => c.with_features(edit, limits)?,
            None => self.commit_features(edit, limits)?,
        };
        Ok((commit, index))
    }
}
