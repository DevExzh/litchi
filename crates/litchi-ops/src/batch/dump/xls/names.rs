//! Admit formulas against the tabs and names a fresh XLS replay creates.

use super::super::{ElementKind, Out, Props, omissions, replay_cost};
use crate::format::xls::Xls;
use crate::{Key, PropValue};
use litchi_core::selector::CellRef;
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::sheet_features::edit::FormulaReplay;

fn cache(value: &CellValue) -> PropValue<'static> {
    match value {
        CellValue::Bool(v) => PropValue::Bool(*v),
        CellValue::Float(v) | CellValue::DateTime(v) => PropValue::Number(*v),
        CellValue::Int(v) => PropValue::Number(*v as f64),
        CellValue::String(v) | CellValue::Error(v) => PropValue::from(v.clone()),
        CellValue::Formula { cached_value, .. } => {
            cached_value.as_deref().map_or(PropValue::Null, cache)
        },
        CellValue::Empty => PropValue::Null,
    }
}

fn address(path: &str) -> Option<(usize, CellRef)> {
    let (sheet, at) = path.strip_prefix("/sheet[")?.split_once("]/")?;
    Some((
        sheet.parse::<usize>().ok()?.checked_sub(1)?,
        CellRef::parse(at)?,
    ))
}

pub(in crate::batch::dump) fn emit(out: &mut Out, book: &Xls, source: usize) {
    let Ok(reader) = book.owner().reader_ref() else {
        return;
    };
    // PtgName counts every Lbl, including hidden functions and procedures.
    let names = reader.defined_name_records();
    let tabs = reader.sheets();
    let mut groups = super::groups::Groups::default();
    let mut plan = out
        .xls_runs
        .formulas
        .then(|| FormulaReplay::new(tabs, names));
    let start = out.items.len();
    // Once there is no room for a declaration, estimating the history
    // of every cell cannot change the decision.
    let mut remaining = (start >= crate::transaction::SemanticLimits::default().max_operations())
        .then_some((0, 0, 0));
    let mut compact = None;
    let mut reserve = |n: usize| {
        let (slots, budget, size) = remaining.get_or_insert_with(|| {
            replay_cost::remaining(&out.items, source, 0, &mut out.xls_runs.estimate)
        });
        let name = &names[n];
        let growth = 512 + 8 * name.formula.as_ref().map_or(0, String::len) + 2 * name.name.len();
        let cost = 2 * *size + 2 * start * growth;
        if *slots == 0 || *budget < cost || name.hidden || !name.can_recreate(tabs) {
            return false;
        }
        *slots -= 1;
        *budget -= cost;
        true
    };
    for (i, tab) in tabs.iter().enumerate() {
        let Some(grid) = tab
            .parsed_worksheet_index()
            .and_then(|index| reader.xls_worksheet(index).ok())
        else {
            continue;
        };
        if grid.array_formulas().len() == 0 && grid.data_tables().is_empty() {
            continue;
        }
        // Do not replay thousands of formatted cells just to test one
        // optional command. Keep the original scalar plan when full.
        let room = *compact.get_or_insert_with(|| {
            let (slots, budget, _) = replay_cost::remaining(&out.items, source, 0, &mut None);
            slots != 0 && budget != 0
        });
        let [arrays, tables] = if room {
            groups.collect(grid, i + 1, &mut |cell, text| {
                plan.as_mut()
                    .is_some_and(|r| r.accepts(i, text, cell, &mut reserve))
            })
        } else {
            [
                grid.array_formulas().len() != 0,
                !grid.data_tables().is_empty(),
            ]
        };
        if arrays {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!("dump skipped XLS array formula ranges on /sheet[{}]", i + 1),
            ));
        }
        if tables {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                format!("dump skipped what-if tables on /sheet[{}]", i + 1),
            ));
        }
    }
    if let Some(replay) = &mut plan {
        let mut fallback = Vec::new();
        let mut members = Vec::new();
        for (i, item) in out.items.iter().enumerate() {
            let Some(formula) = item
                .props
                .as_ref()
                .and_then(|p| p.get(Key::wire("formula")))
                .and_then(PropValue::as_text)
            else {
                continue;
            };
            let Some((sheet, at)) = item.path.as_deref().and_then(address) else {
                continue;
            };
            let Some(cell) = tabs
                .get(sheet)
                .and_then(litchi_xls::SheetMetadata::parsed_worksheet_index)
                .and_then(|tab| reader.xls_worksheet(tab).ok())
                .and_then(|ws| ws.get_cell(at.row(), at.column()))
            else {
                continue;
            };
            if cell.is_array_formula() && compact == Some(true) {
                members.push(i);
                continue;
            }
            let accepted = if cell.is_array_formula() {
                FormulaReplay::standalone(formula)
            } else {
                replay.accepts(sheet, formula, cell, &mut reserve)
            };
            if !accepted {
                fallback.push((i, cache(cell.value())));
            }
        }
        if !fallback.is_empty() {
            out.warnings.push(crate::Error::new(crate::Code::UnsupportedProperty,"dump kept stored values for XLS formulas that cannot be replayed independently").with_property_wire("formula"));
            for (i, v) in fallback {
                out.items[i].props = Some(Props::new().with(Key::wire("value"), v));
            }
        }
        // Only a following format assignment needs a physical blank before
        // the group is written. Drop other member commands in one pass.
        for &i in &members {
            out.items[i].props = out
                .items
                .get(i + 1)
                .filter(|next| next.path == out.items[i].path)
                .map(|_| Props::new().with(Key::wire("value"), PropValue::Null));
        }
        if !members.is_empty() {
            let mut slots = members.into_iter().peekable();
            let mut index = 0;
            out.items.retain(|item| {
                let member = slots.next_if_eq(&index).is_some();
                index += 1;
                !member || item.props.is_some()
            });
        }
        let start = out.items.len();
        for (i, name) in names.iter().enumerate() {
            // The first formula using an unresolved name recreates its empty Lbl.
            if !replay.declared(i) || name.formula_tokens.is_empty() {
                continue;
            }
            let formula = name
                .formula
                .as_deref()
                .unwrap_or_default()
                .trim_start_matches('=');
            let mut props = Props::new()
                .with(Key::wire("name"), name.name.clone())
                .with(Key::wire("ref"), formula.to_owned());
            if let litchi_xls::NameScope::Worksheet(index) = name.scope {
                props.push(
                    Key::wire("scope"),
                    format!("'{}'", tabs[index].name().replace('\'', "''")),
                );
            }
            if let Some(comment) = &name.comment
                && !comment.contains('\0')
                && comment.encode_utf16().count() <= 255
            {
                props.push(Key::wire("comment"), comment.clone());
            }
            out.add("/", ElementKind::NamedRange, props);
        }
        if start != out.items.len() || replay.references_sheets() {
            // Keep relative order within the tab catalog, declarations and grid.
            out.items.sort_by_key(|item| match item.kind.as_deref() {
                _ if item.command.as_str() == "meta" => 0,
                Some("sheet") => 0,
                Some("namedrange") => 1,
                _ if item.path.as_deref() == Some("/sheet[1]")
                    && replay_cost::assigns(item, "name") =>
                {
                    0
                },
                _ => 2,
            });
        }
    }
    groups.emit(out, source);
    omissions::names(
        out,
        &mut names
            .iter()
            .enumerate()
            .filter(|(i, n)| {
                !n.is_macro()
                    && matches!(n.kind, litchi_xls::DefinedNameKind::User)
                    && plan.as_ref().is_none_or(|replay| !replay.declared(*i))
            })
            .map(|(_, n)| n.name.as_str()),
    );
}
