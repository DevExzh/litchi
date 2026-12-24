//! Add worksheet tables after the cell runs and other required replay items.

use super::{Code, ElementKind, Error, Node, Out, Props};
use crate::{Key, transaction::SemanticLimits};
use litchi_xlsx::{Rect, Table, TotalsRowFunction};

#[derive(Default)]
pub(super) struct Tables {
    items: Vec<(usize, Props<'static>)>,
    names: std::collections::HashSet<String>,
}

impl Tables {
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize, out: &mut Out) {
        let Some(node) = sheet.as_xlsx() else { return };
        let (tables, columns) = node.dump_omissions();
        if columns {
            out.warnings.push(Error::new(
                Code::UnsupportedElement,
                format!("dump skipped XLSX column layout on /sheet[{index}]"),
            ));
        }
        if !tables {
            return;
        }
        let mut skipped = false;
        let mut areas = Vec::new();
        match node.dump_table_parts() {
            Ok(parts) => {
                for part in parts {
                    let table = part.table();
                    if let Some((area, props)) = properties(table)
                        && !areas.iter().any(|other: &Rect| overlaps(*other, area))
                        && self.names.insert(table.name.to_uppercase())
                    {
                        areas.push(area);
                        self.items.push((index, props));
                        skipped |= table.sort_state.is_some()
                            || table.columns.iter().any(|c| {
                                c.calculated_column_formula.is_some()
                                    || c.totals_row_label.is_some()
                            });
                    } else {
                        skipped = true;
                    }
                }
            },
            Err(_) => skipped = true,
        }
        if skipped {
            out.warnings.push(Error::new(
                Code::UnsupportedElement,
                format!("dump skipped XLSX table details on /sheet[{index}]"),
            ));
        }
    }

    pub(super) fn emit(self, out: &mut Out) {
        for (index, props) in self.items {
            if out.items.len() >= SemanticLimits::default().max_operations() {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    "dump omitted XLSX tables at the batch limit",
                ));
                break;
            }
            out.add(&format!("/sheet[{index}]"), ElementKind::Table, props);
        }
    }
}

fn overlaps(a: Rect, b: Rect) -> bool {
    a.start().row().get() < b.end().0
        && b.start().row().get() < a.end().0
        && a.start().column().get() < b.end().1
        && b.start().column().get() < a.end().1
}

fn properties(table: &Table) -> Option<(Rect, Props<'static>)> {
    let area = table.range().ok()?;
    let header = table.header_row_count.unwrap_or(1);
    let total = table.totals_row_count.unwrap_or(0);
    if !table.valid_name()
        || table.name != table.display_name
        || total > 1
        || header > 1
        || area.rows() <= total
        || area.rows() < total + header
        || table.columns.iter().any(|c| {
            c.name.contains([',', '\t', '\r', '\n'])
                || c.name.encode_utf16().count() > 255
                || c.totals_row_function == Some(TotalsRowFunction::Custom)
        })
    {
        return None;
    }
    let style = table.style_info.as_ref();
    if let Some(name) = style.and_then(|s| s.name.as_deref())
        && Table::builtin_style(name).is_none()
    {
        return None;
    }
    let mut props = Props::new()
        .with(Key::wire("ref"), area.a1())
        .with(Key::wire("name"), table.name.clone())
        .with(Key::wire("columns"), table.column_names().join(","))
        .with(Key::wire("headerRow"), header != 0)
        .with(Key::wire("totalRow"), total != 0)
        .with(
            Key::wire("style"),
            style
                .and_then(|s| s.name.clone())
                .unwrap_or_else(|| "none".into()),
        );
    if let Some(s) = style {
        for (k, flag) in [
            ("firstCol", s.show_first_column),
            ("lastCol", s.show_last_column),
            ("bandedRows", s.show_row_stripes),
            ("bandedCols", s.show_column_stripes),
        ] {
            if let Some(flag) = flag {
                props.push(Key::wire(k), flag);
            }
        }
    }
    if total != 0
        && table
            .columns
            .iter()
            .any(|c| c.totals_row_function.is_some())
    {
        if area.rows() <= total + header {
            return None;
        }
        let list = table
            .columns
            .iter()
            .map(|c| c.totals_row_function.map_or("none", |f| f.as_str()))
            .collect::<Vec<_>>();
        props.push(Key::wire("totalsRowFunction"), list.join(","));
    }
    Some((area, props))
}
