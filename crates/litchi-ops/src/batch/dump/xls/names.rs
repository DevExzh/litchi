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
    for (i, sheet) in tabs.iter().enumerate() {
        if let Some(index) = sheet.parsed_worksheet_index()
            && let Ok(ws) = reader.xls_worksheet(index)
            && !ws.data_tables().is_empty()
        {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                format!("dump skipped what-if tables on /sheet[{}]", i + 1),
            ));
        }
    }
    let mut plan = out
        .xls_runs
        .formulas
        .then(|| FormulaReplay::new(tabs, names));
    if let Some(replay) = &mut plan {
        let start = out.items.len();
        // Once there is no room for a declaration, estimating the history
        // of every cell cannot change the decision.
        let mut remaining = (start
            >= crate::transaction::SemanticLimits::default().max_operations())
        .then_some((0, 0, 0));
        let mut fallback = Vec::new();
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
            let accepted = replay.accepts(sheet, formula, cell, &mut |n| {
                let (slots, budget, size) = remaining.get_or_insert_with(|| {
                    replay_cost::remaining(&out.items, source, 0, &mut out.xls_runs.estimate)
                });
                let name = &names[n];
                let growth =
                    512 + 8 * name.formula.as_ref().map_or(0, String::len) + 2 * name.name.len();
                let cost = 2 * *size + 2 * start * growth;
                if *slots == 0 || *budget < cost || name.hidden || !name.can_recreate(tabs) {
                    return false;
                }
                *slots -= 1;
                *budget -= cost;
                true
            });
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
        for (i, name) in names.iter().enumerate() {
            if !replay.declared(i) {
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
