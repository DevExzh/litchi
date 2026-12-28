//! XLSX-only layout assignments. The ordinary sheet read table stays unchanged.

use super::spec::write_only;
use crate::format::workbook::settings::DIRECTION;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::value::{Scalar, ValueType};
use crate::{Code, Error, Props, Result};
use litchi_xlsx::page_setup::{Fit, Paper};
use litchi_xlsx::{page_margins::PageMargin, workbook::settings::SheetLayout};

#[derive(Clone, Copy)]
pub(super) enum Setter {
    Direction,
    Gridlines,
    Headings,
    Format,
    Insert,
    Sort,
    Filter,
    Margin(usize),
    Rows,
    Columns,
}

const fn entry(name: &'static str, setter: Setter) -> Entry<Setter> {
    let ty = match setter {
        Setter::Direction => ValueType::Token(&DIRECTION),
        Setter::Rows | Setter::Columns => ValueType::Text,
        _ => ValueType::Bool,
    };
    Entry {
        spec: write_only(name, ty),
        access: Access::Set(setter),
        constraint: Constraint::None,
        clear: false,
    }
}

const fn layout(index: usize, setter: Setter) -> Entry<Setter> {
    let shared = super::spec::print::LAYOUT[index];
    Entry {
        spec: write_only(shared.spec.name, shared.spec.ty),
        access: Access::Set(setter),
        constraint: shared.constraint,
        clear: false,
    }
}

pub(super) const TABLE: Table<Setter, 15, 0> = Table::new(
    [
        entry("direction", Setter::Direction),
        layout(0, Setter::Gridlines),
        layout(1, Setter::Headings),
        entry("protection.formatCells", Setter::Format),
        entry("protection.insertRows", Setter::Insert),
        entry("protection.sort", Setter::Sort),
        entry("protection.autoFilter", Setter::Filter),
        layout(2, Setter::Margin(0)),
        layout(3, Setter::Margin(1)),
        layout(4, Setter::Margin(2)),
        layout(5, Setter::Margin(3)),
        layout(6, Setter::Margin(4)),
        layout(7, Setter::Margin(5)),
        entry("printTitleRows", Setter::Rows),
        entry("printTitleCols", Setter::Columns),
    ],
    [],
);

pub(super) static PAGE: Table<usize, 2, 0> = Table::new(
    [
        Entry {
            access: Access::SetAndAdd(0),
            ..Entry::read(super::spec::print::DETAILS[0])
        },
        Entry {
            access: Access::SetAndAdd(1),
            ..Entry::read(super::spec::print::DETAILS[1])
        },
    ],
    [],
);

#[derive(Default)]
pub(super) struct Assignments {
    pub layout: SheetLayout,
    pub paper: Option<Paper>,
    pub fit: Option<Option<(Fit, Fit)>>,
}

pub(super) fn take<'a>(props: Props<'a>) -> Result<(Assignments, Props<'a>)> {
    let mut assignments = Assignments::default();
    let mut rest = Props::new();
    let mut update = SheetLayout::default();
    let mut seen = [false; TABLE.readable().len()];
    for (key, value) in props {
        if let Some((_, entry)) = PAGE.lookup(key.as_str()) {
            entry
                .prepare(Operation::Set, &value, |index, v| {
                    let bad = || {
                        Error::new(
                            Code::InvalidValue,
                            "expected a paper code or fit dimensions such as 1x0",
                        )
                    };
                    let duplicate = match (index, v) {
                        (0, Some(Scalar::Int(n))) => assignments
                            .paper
                            .replace(
                                Paper::new(n.try_into().map_err(|_| bad())?).map_err(|_| bad())?,
                            )
                            .is_some(),
                        (1, Some(Scalar::Text(t))) => {
                            let t = t.trim();
                            let counts = if let Some((w, h)) = super::spec::print::fit(t) {
                                Some((
                                    Fit::try_from(w).map_err(|_| bad())?,
                                    Fit::try_from(h).map_err(|_| bad())?,
                                ))
                            } else if t.eq_ignore_ascii_case("none") {
                                None
                            } else {
                                crate::value::parse_bool(t)
                                    .map_err(|_| bad())?
                                    .then_some((Fit::ONE, Fit::ONE))
                            };
                            assignments.fit.replace(counts).is_some()
                        },
                        _ => return Err(bad()),
                    };
                    if duplicate {
                        return Err(Error::new(
                            Code::InvalidArgument,
                            "duplicate worksheet print property",
                        ));
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property(key.into_owned()))?;
            continue;
        }
        let Some((index, entry)) = TABLE.lookup(key.as_str()) else {
            rest.push(key, value);
            continue;
        };
        if std::mem::replace(&mut seen[index], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "duplicate worksheet layout assignment",
            )
            .with_property_wire(entry.spec.name));
        }
        let inches;
        let value = if matches!(entry.access, Access::Set(Setter::Margin(_)))
            && let Some(n) = value.as_text().and_then(|s| s.strip_suffix("in"))
        {
            inches = crate::PropValue::Text(n.into());
            &inches
        } else {
            &value
        };
        entry.prepare(Operation::Set, value, |setter, v| {
            let invalid = || Error::new(Code::InvalidValue, "invalid worksheet layout value");
            match (setter, v) {
                (Setter::Direction, Some(Scalar::Token(t))) => {
                    update.right_to_left = Some(t == "rtl")
                },
                (Setter::Gridlines, Some(Scalar::Bool(v))) => update.gridlines = Some(v),
                (Setter::Headings, Some(Scalar::Bool(v))) => update.headings = Some(v),
                (Setter::Format, Some(Scalar::Bool(v))) => update.format_cells = Some(v),
                (Setter::Insert, Some(Scalar::Bool(v))) => update.insert_rows = Some(v),
                (Setter::Sort, Some(Scalar::Bool(v))) => update.sort = Some(v),
                (Setter::Filter, Some(Scalar::Bool(v))) => update.auto_filter = Some(v),
                (Setter::Margin(i), Some(Scalar::Number(v))) => {
                    update.margins[i] = Some(PageMargin::from_inches(v).map_err(|_| invalid())?)
                },
                (Setter::Rows, Some(Scalar::Text(t))) if update.repeat_rows(t) => {},
                (Setter::Columns, Some(Scalar::Text(t))) if update.repeat_columns(t) => {},
                _ => return Err(invalid()),
            }
            Ok(())
        })?;
    }
    assignments.layout = update;
    Ok((assignments, rest))
}
