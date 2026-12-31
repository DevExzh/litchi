//! Keep each totals cell and its ListObject declaration in one edit.

use super::{
    Commit, EditOptions, Function, Package, Result, editable, invalid, subtotal, total_refused,
};
use crate::{Address, Cell, Content, Formula, Rect, Value};

fn function_refused(reason: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "table_total",
        reason,
    )
}

impl Package {
    /// Update the functions and labels of a visible table totals row in column order.
    /// An omitted list preserves that property. An empty slot clears it.
    ///
    /// # Errors
    /// Refuses conflicting totals, protected sheets and custom formulas that
    /// cannot be kept intact.
    #[doc(hidden)]
    #[cold]
    pub fn set_table_totals(
        &self,
        sheet: usize,
        index: usize,
        functions: Option<&[Option<Function>]>,
        labels: Option<&[String]>,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut edit = self.edit_worksheet_settings(options)?;
        let uri = edit.table_uri(sheet, index)?;
        let xml = edit.staged.blob(&uri)?;
        let mut tags = Vec::new();
        let table = crate::table::with_column_tags(xml, &mut tags)?
            .ok_or_else(|| invalid("missing table definition"))?;
        if table.totals_row_count != Some(1) || table.totals_row_shown == Some(false) {
            return Err(total_refused("a visible totals row is required"));
        }
        let area = table.range()?;
        let row = area.end().0 - 1;
        let first = area
            .start()
            .row()
            .get()
            .checked_add(table.header_row_count.unwrap_or(1))
            .filter(|&start| start <= row)
            .ok_or_else(|| total_refused("the totals row overlaps the header"))?;
        let width = table.columns.len();
        if tags.len() != width
            || functions.is_some_and(|v| v.len() != width)
            || labels.is_some_and(|v| v.len() != width)
        {
            return Err(invalid("totals must match the table width"));
        }
        let missing = || invalid("missing table worksheet");
        let grid = self.workbook_ref().sheet(sheet)?.ok_or_else(missing)?;
        let mut cells = self.edit_with_options(options)?;
        let mut ws = cells.sheet(sheet)?.ok_or_else(missing)?;
        let mut output = Vec::new();
        let mut copied = 0;
        let mut written = false;
        for (i, (column, tag)) in table.columns.iter().zip(tags).enumerate() {
            let old = column.total_label()?;
            let label = labels.map_or(old.as_deref(), |v| {
                (!v[i].is_empty()).then_some(v[i].as_str())
            });
            let function = functions.map_or(column.totals_row_function, |v| v[i]);
            let change = function != column.totals_row_function || label != old.as_deref();
            let selected =
                function.is_some() && functions.is_some() || label.is_some() && labels.is_some();
            if !(change || selected) {
                continue;
            }
            if function.is_some() && label.is_some() {
                return Err(total_refused(
                    "a column cannot have both a total function and a label",
                ));
            }
            let col = area.start().column().get() + i as u32;
            let at = Address::at(row, col)?;
            let cell = grid.cell(at)?;
            let stored = cell.stored();
            let empty = matches!(stored, None | Some(Cell::Empty));
            if !change && !empty {
                // The declaration can outlive an independent cell edit.
                continue;
            }
            let range = || {
                Rect::at(first, col, row, col + 1)
                    .map_err(|_| function_refused("a totals function requires data rows"))
            };
            let matches = |f: Option<Function>, label: Option<&str>| match stored {
                Some(Cell::Value(Value::Text(t))) => label == Some(t.as_str()),
                Some(Cell::Formula(formula)) => f.is_some_and(|f| {
                    if f == Function::Custom {
                        return column
                            .totals_row_formula
                            .as_ref()
                            .is_some_and(|old| old.text == formula.text());
                    }
                    range().is_ok_and(|data| {
                        matches_subtotal(
                            formula.text(),
                            f,
                            data,
                            grid.name(),
                            &table.display_name,
                            &column.heading(),
                        )
                    })
                }),
                _ => false,
            };
            let already = !empty && matches(function, label);
            if !empty && !already && !matches(column.totals_row_function, old.as_deref()) {
                return Err(crate::Error::TableTotalOccupied {
                    address: at,
                    key: if function != column.totals_row_function {
                        "totalFunction"
                    } else {
                        "totalLabel"
                    },
                });
            }
            if change && (column.totals_row_formula.is_some() || function == Some(Function::Custom))
            {
                return Err(function_refused(
                    "changing a custom total requires its formula",
                ));
            }
            if change {
                output.extend_from_slice(&xml[copied..tag.start]);
                output.extend_from_slice(&super::attrs(
                    &xml[tag.clone()],
                    &[
                        ("totalsRowFunction", function.map(|v| v.as_str().to_owned())),
                        (
                            "totalsRowLabel",
                            label.map(crate::workbook::edit::encoded_heading),
                        ),
                    ],
                )?);
                copied = tag.end;
            }
            if already || (empty && function.is_none() && label.is_none()) {
                continue;
            }
            if let Some(f) = function {
                let formula = if f == Function::Custom {
                    column
                        .totals_row_formula
                        .as_ref()
                        .filter(|f| f.array != Some(true))
                        .ok_or_else(|| {
                            function_refused("a custom total requires a scalar formula")
                        })?
                        .text
                        .clone()
                } else {
                    format!("SUBTOTAL({},{})", subtotal(f), range()?.a1())
                };
                ws.set(at, Content::Formula(Formula::new(formula)?))?;
            } else if let Some(text) = label {
                ws.set(at, Content::from(text))?;
            } else {
                ws.clear(at)?;
            }
            written = true;
        }
        if written || copied != 0 {
            editable(edit.staged.blob(&edit.staged.worksheet(sheet)?)?)?;
        }
        if copied != 0 {
            output.extend_from_slice(&xml[copied..]);
            crate::parse_table_xml(&output)?.ok_or_else(|| invalid("invalid edited table"))?;
        }
        if written {
            let cells = cells.commit()?.into_package();
            edit.staged.update_all(&mut |opc| {
                *opc = cells.opc().clone();
                Ok(())
            })?;
        }
        if copied != 0 {
            edit.staged.replace_blob(&uri, output)?;
        }
        edit.commit()
    }
}

/// Only the column's data cells, spelled as A1 coordinates or a structured
/// reference, can identify the generated total.
pub(super) fn matches_subtotal(
    text: &str,
    function: Function,
    range: Rect,
    sheet: &str,
    table: &str,
    heading: &str,
) -> bool {
    builtin(text, range, sheet, table, heading) == Some(function)
}

fn builtin(text: &str, range: Rect, sheet: &str, table: &str, heading: &str) -> Option<Function> {
    use litchi_sheet::formula::{Expr, Function::Named, SheetScope, Target, text};
    let Ok(Expr::Call(Named(name), args)) = &text::parse(text) else {
        return None;
    };
    let [Expr::Number(code), arg] = args.as_slice() else {
        return None;
    };
    if !name.eq_ignore_ascii_case("SUBTOTAL") {
        return None;
    }
    let matches = match arg {
        Expr::Structured(reference) => {
            let (owner, field) = reference.split_once('[')?;
            if !owner.is_empty() && !owner.eq_ignore_ascii_case(table) {
                return None;
            }
            let mut escaped = String::new();
            for c in heading.chars() {
                if matches!(c, '[' | ']' | '#' | '\'') {
                    escaped.push('\'');
                }
                escaped.push(c);
            }
            escaped.push(']');
            // Excel doubles the brackets around a name with outer spaces or
            // other special characters: `Table[[Name ]]`.
            field.eq_ignore_ascii_case(&escaped)
                || field
                    .strip_prefix('[')
                    .and_then(|field| field.strip_suffix(']'))
                    .is_some_and(|field| {
                        // An explicit #Data selects the same cells as the plain heading.
                        data_column(field)
                            .unwrap_or(field)
                            .eq_ignore_ascii_case(&escaped)
                    })
        },
        Expr::Reference(r) => {
            if !matches!(&r.scope, SheetScope::Local)
                && !matches!(&r.scope, SheetScope::Sheet(name) if name.eq_ignore_ascii_case(sheet))
            {
                return None;
            }
            let (a, b) = match r.target {
                Target::Cell(a) => (a, a),
                Target::Area(a, b) => (a, b),
                _ => return None,
            };
            let first = range.start();
            a.column == first.column().get()
                && b.column == a.column
                && a.row.min(b.row) == first.row().get()
                && a.row.max(b.row) + 1 == range.end().0
        },
        _ => false,
    };
    if !matches {
        return None;
    }
    use Function::{Average, Count, CountNums, Max, Min, StdDev, Sum, Var};
    [Average, CountNums, Count, Max, Min, StdDev, Sum, Var]
        .into_iter()
        .find(|&f| *code == f64::from(subtotal(f)))
}

fn data_column(field: &str) -> Option<&str> {
    let (section, name) = field.split_once("],[")?;
    section.eq_ignore_ascii_case("#Data").then_some(name)
}

/// Excel rejects an explicit #Data in the formula of a declared total.
/// After matching the table and column, retain the name and its escapes.
pub(super) fn implicit_data(text: &str) -> Option<String> {
    let (start, rest) = text.split_once("[[")?;
    Some(format!("{start}[[{}", data_column(rest)?))
}

impl crate::TableColumn {
    /// Does the stored formula match this column's declared total?
    #[doc(hidden)]
    pub fn holds_total(&self, cell: Option<&Cell>, range: Rect, sheet: &str, table: &str) -> bool {
        if let Some(Cell::Value(value)) = cell {
            return !matches!(value, Value::Text(_))
                && self.totals_row_function == Some(Function::Custom)
                && self.totals_row_formula.is_none();
        }
        let (Some(Cell::Formula(formula)), Some(f)) = (cell, self.totals_row_function) else {
            return false;
        };
        if f == Function::Custom {
            return self
                .totals_row_formula
                .as_ref()
                .is_some_and(|c| c.text == formula.text());
        }
        matches_subtotal(formula.text(), f, range, sheet, table, &self.heading())
    }
}

/// Apply the final cell payloads to the original columns in a single splice.
#[cold]
pub(crate) fn sync_totals(
    xml: &[u8],
    sheet: &str,
    cells: &mut std::collections::BTreeMap<Address, crate::raw::worksheet::edit::Action>,
) -> Result<Option<Vec<u8>>> {
    use crate::raw::worksheet::edit::{Action, Payload};
    let mut tags = Vec::new();
    let table = crate::table::with_column_tags(xml, &mut tags)?
        .ok_or_else(|| invalid("missing table definition"))?;
    let area = table.range()?;
    let row = area.end().0 - 1;
    let first = area.start().row().get() + table.header_row_count.unwrap_or(1);
    let mut output = Vec::new();
    let mut copied = 0;
    for (i, (column, tag)) in table.columns.iter().zip(tags).enumerate() {
        let col = area.start().column().get() + i as u32;
        let Some(action) = cells.get_mut(&Address::at(row, col)?) else {
            continue;
        };
        let mut function = None;
        let mut custom = None;
        let label = match action {
            Action::Remove => None,
            Action::Update { payload, .. } => match payload {
                None | Some(Payload::Cache(_)) => continue,
                Some(Payload::Set(Content::Formula(f)))
                | Some(Payload::SharedFormula {
                    formula: Some(f), ..
                }) => {
                    function = Rect::at(first, col, row, col + 1).ok().and_then(|range| {
                        builtin(
                            f.text(),
                            range,
                            sheet,
                            &table.display_name,
                            &column.heading(),
                        )
                    });
                    if function.is_none() {
                        function = Some(Function::Custom);
                        custom = Some(f.text());
                    } else if let Some(text) = implicit_data(f.text()) {
                        *f = Formula::new(text)?;
                    }
                    None
                },
                Some(
                    Payload::Set(Content::Value(Value::Text(t)))
                    | Payload::SharedString { text: t, .. },
                ) => Some(t.as_str().to_owned()),
                Some(Payload::Rich(t)) => Some(t.text()),
                // Excel needs a function even for a numeric literal, but
                // rejects a formula child when the cell has no formula.
                Some(Payload::Set(Content::Value(_))) => {
                    function = Some(Function::Custom);
                    None
                },
                Some(_) => None,
            },
        };
        let label = label.filter(|s| !s.is_empty() && s.encode_utf16().count() <= 255);
        if column.totals_row_function == function
            && column.total_label()? == label
            && column.totals_row_formula.as_ref().map(|f| f.text.as_str()) == custom
        {
            continue;
        }
        let mut column_xml = super::attrs(
            &xml[tag.clone()],
            &[
                ("totalsRowFunction", function.map(|f| f.as_str().to_owned())),
                (
                    "totalsRowLabel",
                    label.as_deref().map(crate::workbook::edit::encoded_heading),
                ),
            ],
        )?;
        if custom.is_some() || column.totals_row_formula.is_some() {
            column_xml = super::super::set_child(&column_xml, "totalsRowFormula", |_, q| {
                Ok(custom.map(|text| {
                    format!("<{q}>{}</{q}>", quick_xml::escape::escape(text)).into_bytes()
                }))
            })?;
        }
        output.extend_from_slice(&xml[copied..tag.start]);
        output.extend_from_slice(&column_xml);
        copied = tag.end;
    }
    if copied == 0 {
        return Ok(None);
    }
    output.extend_from_slice(&xml[copied..]);
    crate::parse_table_xml(&output)?.ok_or_else(|| invalid("invalid edited table"))?;
    Ok(Some(output))
}
