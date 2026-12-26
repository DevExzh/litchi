//! Add worksheet tables after the cell runs and other required replay items.

use super::{Code, ElementKind, Error, Node, Out, Props};
use super::{
    budget::{Cost, Xml},
    xlsx::history::Plan,
};
use crate::{Key, transaction::SemanticLimits};
use litchi_xlsx::{Rect, Table};

#[derive(Default)]
pub(super) struct Tables {
    items: Vec<(usize, Props<'static>, usize)>,
    names: std::collections::HashSet<String>,
    truncated: bool,
}

impl Tables {
    #[inline(never)]
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize, out: &mut Out) {
        let Some(node) = sheet.as_xlsx() else { return };
        if !node.dump_has_tables() {
            return;
        }
        let mut skipped = false;
        let mut areas = Vec::new();
        match node.dump_table_parts() {
            Ok(parts) => {
                for part in parts {
                    let table = part.table();
                    if self.items.len() >= SemanticLimits::default().max_operations() {
                        self.truncated = true;
                        break;
                    }
                    if let Some((area, props, complete)) = properties(node, table)
                        && !areas.iter().any(|other: &Rect| overlaps(*other, area))
                        && self.names.insert(table.name.to_uppercase())
                    {
                        areas.push(area);
                        let bytes = 3072
                            + table
                                .columns
                                .iter()
                                .map(|c| 256 + 12 * c.name.len())
                                .sum::<usize>();
                        self.items.push((index, props, bytes));
                        skipped |= !complete
                            || table.sort_state.is_some()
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

    pub(super) fn len(&self) -> usize {
        self.items.len() + usize::from(self.truncated)
    }

    pub(super) fn emit(self, out: &mut Out, plan: &mut Plan) {
        let mut truncated = self.truncated;
        for (index, props, bytes) in self.items {
            let cost = Cost {
                commands: 1,
                patch: bytes,
                xml: Xml::new(256, 4, 6),
                ..Cost::default()
            };
            if !plan.group(index, cost, 1) {
                truncated = true;
                break;
            }
            out.add(&format!("/sheet[{index}]"), ElementKind::Table, props);
        }
        if truncated {
            out.warnings.push(Error::new(
                Code::UnsupportedElement,
                "dump omitted XLSX tables at the replay limit",
            ));
        }
    }
}

fn overlaps(a: Rect, b: Rect) -> bool {
    a.start().row().get() < b.end().0
        && b.start().row().get() < a.end().0
        && a.start().column().get() < b.end().1
        && b.start().column().get() < a.end().1
}

/// The range of a table, the properties that create it again and whether they
/// keep every totals function.
#[cold]
fn properties(
    sheet: &crate::format::xlsx::Node<'_>,
    table: &Table,
) -> Option<(Rect, Props<'static>, bool)> {
    let area = table.range().ok()?;
    let header = table.header_row_count.unwrap_or(1);
    let total = table.totals_row_count.unwrap_or(0);
    if !table.valid_name()
        || table.name != table.display_name
        || total > 1
        || header > 1
        // A new table needs a data row.
        || area.rows() <= total + header
        || table
            .columns
            .iter()
            .any(|c| c.heading().encode_utf16().count() > 255)
    {
        return None;
    }
    let style = table.style_info.as_ref();
    if let Some(name) = style.and_then(|s| s.name.as_deref())
        && Table::builtin_style(name).is_none()
    {
        return None;
    }
    let mut props = Props::new();
    // The totals row is added below the given range.
    let (end, right) = area.end();
    let data = Rect::new(area.start(), end - total, right).ok()?;
    props.push(Key::wire("ref"), data.a1());
    props.push(Key::wire("name"), table.name.clone());
    props.push(
        Key::wire("style"),
        style
            .and_then(|s| s.name.as_deref())
            .unwrap_or("none")
            .to_owned(),
    );
    if sheet.dump_table_columns(table, area)? {
        props.push(Key::wire("columns"), table.column_names().join(","));
    }
    for (key, flag) in [
        ("headerRow", Some(header != 0)),
        ("totalRow", Some(total != 0)),
        ("firstCol", style.and_then(|s| s.show_first_column)),
        ("lastCol", style.and_then(|s| s.show_last_column)),
        ("bandedRows", style.and_then(|s| s.show_row_stripes)),
        ("bandedCols", style.and_then(|s| s.show_column_stripes)),
    ] {
        if let Some(flag) = flag {
            props.push(Key::wire(key), flag);
        }
    }
    let mut complete = true;
    if total != 0 {
        // Replay installs the cells first, so name only the functions whose
        // totals the row holds. The list also says that the row is in use.
        let list = sheet.dump_table_totals(table, area)?;
        complete = list
            .iter()
            .zip(&table.columns)
            .all(|(function, column)| *function == column.totals_row_function);
        let list: Vec<_> = list
            .iter()
            .map(|f| f.map_or("none", |f| f.as_str()))
            .collect();
        props.push(Key::wire("totalsRowFunction"), list.join(","));
    }
    Some((area, props, complete))
}
