//! Worksheet ListObject creation and removal.

use super::feature_write::part_edit_options;
use super::node::{Item, Node, has_content};
use super::{Xlsx, write::Commit};
use crate::error::{Code, Error, Result};
use crate::node::spec::PropSpec;
use crate::registry::PropAlias;
use crate::value::{Scalar, ValueType};
use crate::{NewNode, Placement, transaction::SemanticLimits};
use litchi_core::{
    Position,
    selector::{Path, Predicate, Step},
};
use litchi_sheet::{Cell, Rect};
use litchi_xlsx as xlsx;

pub(super) fn is_table(name: &str) -> bool {
    name.eq_ignore_ascii_case("table") || name.eq_ignore_ascii_case("listobject")
}

pub(super) static PROPS: &[PropSpec] = &{
    let mut fields = [PropSpec::new("", ValueType::Text); 13];
    let mut i = 0;
    while i < fields.len() {
        fields[i] = match i {
            11 => PropSpec::new("autoExpand", ValueType::Bool),
            12 => PropSpec::new("totalsRowFunction", ValueType::Text),
            _ => crate::format::workbook::table::PROPS[i],
        };
        fields[i].access.get = i < 11;
        fields[i].access.set = i < 10;
        fields[i].access.add = true;
        i += 1;
    }
    fields
};

const fn alias(alias: &'static str, entry: usize) -> PropAlias {
    PropAlias {
        alias,
        name: PROPS[entry].name,
    }
}

pub(crate) static ALIASES: &[PropAlias] = &[
    alias("range", 2),
    alias("tableStyle", 3),
    alias("tableStyleId", 3),
    alias("showRowStripes", 4),
    alias("showBandedRows", 4),
    alias("bandRows", 4),
    alias("showColumnStripes", 5),
    alias("showBandedColumns", 5),
    alias("bandedColumns", 5),
    alias("showColStripes", 5),
    alias("bandCols", 5),
    alias("showFirstColumn", 6),
    alias("firstColumn", 6),
    alias("showLastColumn", 7),
    alias("lastColumn", 7),
    alias("showHeader", 8),
    alias("totalsRow", 9),
    alias("showTotals", 9),
];

pub(super) fn canonical(spelling: &str) -> &str {
    ALIASES
        .iter()
        .find(|p| p.alias.eq_ignore_ascii_case(spelling))
        .map_or(spelling, |p| p.name)
}

#[cold]
#[inline(never)]
fn invalid(key: &str, reason: &'static str) -> Error {
    Error::new(Code::InvalidValue, reason).with_property_wire(key)
}

#[cold]
#[inline(never)]
fn unsupported(key: &str, reason: &str) -> Error {
    Error::new(Code::UnsupportedProperty, reason.to_owned()).with_property_wire(key)
}

fn next_field<'a>(list: &mut Option<&'a str>) -> Option<&'a str> {
    let value = list.take()?;
    if let Some((first, rest)) = value.split_once(',') {
        *list = Some(rest);
        Some(first)
    } else {
        Some(value)
    }
}

impl Xlsx {
    #[cold]
    pub(super) fn add_table(
        &self,
        parent: &Node<'_>,
        node: NewNode<'_>,
        base: xlsx::Package,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let Item::Sheet(sheet) = parent.item() else {
            return Err(Error::new(
                Code::UnsupportedType,
                "add a table under a worksheet",
            ));
        };
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "tables follow worksheet relationship order",
            ));
        }
        let mut keys = [None; 13];
        let mut text = [None; 13];
        let mut flags = [false; 13];
        flags[4] = true;
        flags[8] = true;
        for (key, value) in node.props().iter() {
            let k = key.as_str();
            let name = canonical(k);
            let i = PROPS
                .iter()
                .position(|p| p.name.eq_ignore_ascii_case(name))
                .ok_or_else(|| unsupported(k, "unknown table property"))?;
            if keys[i].replace(k).is_some() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a table property was assigned twice",
                )
                .with_property_wire(k));
            }
            if PROPS[i].ty == ValueType::Bool {
                flags[i] = value
                    .with_coerced(ValueType::Bool, |v| match v {
                        Some(Scalar::Bool(b)) => Ok(b),
                        _ => Err(invalid(k, "expected a table flag")),
                    })
                    .map_err(|e| e.with_property_wire(k))?;
            } else if i == 3 && value.is_null() {
                text[i] = Some("none");
            } else {
                text[i] = Some(
                    value
                        .as_text()
                        .ok_or_else(|| invalid(k, "expected table property text"))?,
                );
            }
        }
        if let (Some(a), Some(b)) = (text[0], text[1])
            && a != b
        {
            return Err(unsupported(
                keys[1].unwrap_or(PROPS[1].name),
                "displayName must agree with name",
            ));
        }
        // The key that supplies a property, for the errors.
        let key = |i: usize| keys[i].unwrap_or(PROPS[i].name);
        let name = text[0].or(text[1]);
        let name_key = keys[1].filter(|_| keys[0].is_none()).unwrap_or(key(0));
        if name == Some("") {
            return Err(invalid(name_key, "expected a nonempty table name"));
        }
        let range_key = key(2);
        let Some(range) = text[2] else {
            return Err(invalid(range_key, "a table needs a range that it can use"));
        };
        let mut area = Rect::from_a1(&range.replace('$', ""))
            .map_err(|_| invalid(range_key, "supply a rectangular table range"))?;
        let book = base.workbook_ref();
        let date_1904 = book.date_system() == xlsx::DateSystem::Excel1904;
        let grid = book
            .sheet(sheet.position)?
            .ok_or_else(|| invalid(range_key, "missing worksheet"))?;
        let original = area;
        let (mut end, right) = area.end();
        if flags[11] && end < litchi_sheet::ROWS {
            let below = Rect::at(end, area.start().column().get(), litchi_sheet::ROWS, right)
                .map_err(|_| invalid(range_key, "invalid table range"))?;
            for (at, value) in grid.cells(below)? {
                if at.row().get() > end {
                    break;
                }
                if at.row().get() == end && has_content(value) {
                    end += 1;
                }
            }
            area = Rect::new(area.start(), end, right)
                .map_err(|_| invalid(range_key, "invalid table range"))?;
        }
        let mut table = xlsx::sheet::settings::NewTable {
            name: name.unwrap_or("").to_owned(),
            range: area,
            header: flags[8],
            total: flags[9],
            reuse_total: text[12].is_some(),
            columns: Vec::new(),
            style: xlsx::TableStyleInfo {
                name: Some(text[3].unwrap_or("TableStyleMedium2").to_owned()),
                show_row_stripes: Some(flags[4]),
                show_column_stripes: Some(flags[5]),
                show_first_column: Some(flags[6]),
                show_last_column: Some(flags[7]),
            },
        };
        let func_key = key(12);
        if !flags[9] && text[12].is_some() {
            return Err(unsupported(
                func_key,
                "totals functions require totalRow=true",
            ));
        }
        let mut headings = text[10];
        let mut functions = text[12];
        for i in 0..area.columns() {
            let at = Cell::at(area.start().row().get(), area.start().column().get() + i)
                .map_err(|_| invalid(range_key, "invalid table range"))?;
            let title = match next_field(&mut headings) {
                Some(s) => s.to_owned(),
                None if flags[8] => match grid.cell(at)?.stored() {
                    Some(cell) => {
                        let format = grid.style(at)?.map(|s| s.format()).transpose()?;
                        let code = crate::view::sheet::display::xlsx(format.as_ref());
                        let value = super::sheet::cached_value(cell, code, date_1904);
                        litchi_sheet::number_format::display(&value, code, date_1904).to_string()
                    },
                    None => String::new(),
                },
                None => String::new(),
            };
            let function = match next_field(&mut functions).map(str::trim) {
                Some(f) if f != "none" => Some(
                    xlsx::TotalsRowFunction::parse(f)
                        .ok_or_else(|| invalid(func_key, "unknown table totals function"))?,
                ),
                _ => None,
            };
            table.columns.push((title, function));
        }
        if headings.is_some() {
            return Err(invalid(key(10), "too many headings for the table width"));
        }
        if functions.is_some() {
            return Err(invalid(func_key, "too many functions for the table width"));
        }
        let sheet = sheet.position;
        let max = limits.max_snapshot_bytes();
        let (index, edit) = base
            .create_table(sheet, table, part_edit_options(&base, max))
            .map_err(|e| {
                let (key, invalid) = match &e {
                    xlsx::Error::Refused(r) => (
                        match r.operation() {
                            "table_total" => func_key,
                            "table_total_row" => key(9),
                            "table_style" => key(3),
                            "table_columns" => keys[10].unwrap_or(range_key),
                            "table_name" => name_key,
                            _ => range_key,
                        },
                        r.kind() == litchi_core::edit::RefusalKind::InvalidValue,
                    ),
                    xlsx::Error::Unsupported { .. } | xlsx::Error::EditBlocked { .. } => (
                        keys[11].filter(|_| area != original).unwrap_or(range_key),
                        false,
                    ),
                    xlsx::Error::Invalid(_) => (range_key, true),
                    _ => return Error::from(e),
                };
                let code = if invalid {
                    Code::InvalidValue
                } else {
                    Code::UnsupportedProperty
                };
                let text = match &e {
                    xlsx::Error::Refused(r) => r.reason().to_owned(),
                    e => e.to_string(),
                };
                Error::new(code, text).with_property_wire(key)
            })?;
        let charge = edit.patch().retained_bytes();
        let commit = self.publish_with_limit(base, edit.into_package(), true, charge, max)?;
        Ok((
            commit,
            Path::from_steps([
                Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
                Step::new("table").with(Predicate::Index(Position::new(index))),
            ]),
        ))
    }

    #[cold]
    pub(super) fn remove_table(&self, node: &Node<'_>, limits: &SemanticLimits) -> Result<Commit> {
        let Item::Table(table) = node.item() else {
            return Err(Error::new(Code::UnsupportedType, "expected a table"));
        };
        let max = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(max)?;
        let mut edit = base.edit_worksheet_settings(part_edit_options(&base, max))?;
        edit.remove_table(node.sheet_position(), table.index)?;
        let commit = edit.commit()?;
        let charge = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), true, charge, max)
    }
}
