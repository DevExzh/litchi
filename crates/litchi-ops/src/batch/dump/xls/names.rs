//! Declare the names used by XLS cell formulas before those cells.

use super::super::{ElementKind, Out, Props, omissions, replay_cost};
use crate::format::xls::Xls;
use crate::{Key, PropValue};
use litchi_sheet::formula::{Expr, text};
use litchi_sheet::names::{NameScope, NameSyntax, NameTable};

pub(in crate::batch::dump) fn emit(out: &mut Out, book: &Xls, source: usize) {
    let Ok(reader) = book.owner().reader_ref() else {
        return;
    };
    let names = reader.defined_names();
    let tabs = reader.sheets();
    let user = |i: usize| matches!(names[i].kind, litchi_xls::DefinedNameKind::User);
    if !(0..names.len()).any(user) {
        return;
    }
    let mut table = NameTable::default();
    for (i, name) in names.iter().enumerate() {
        table.push_binding(name.binding(i));
    }
    let mut used = vec![false; names.len()];
    let mut dependent = vec![];
    for (i, item) in out.items.iter().enumerate() {
        let Some(formula) = item
            .props
            .as_ref()
            .and_then(|p| p.get(Key::wire("formula")))
            .and_then(PropValue::as_text)
        else {
            continue;
        };
        let Some(sheet) = item
            .path
            .as_deref()
            .and_then(|p| p.strip_prefix("/sheet["))
            .and_then(|p| p.split_once(']'))
            .and_then(|(n, _)| n.parse::<usize>().ok())
            .and_then(|n| n.checked_sub(1))
        else {
            continue;
        };
        let Ok(expr) = text::parse(formula) else {
            continue;
        };
        expr.walk(&mut |node| {
            if let Expr::Name(name) = node {
                let resolved = table.resolve(
                    name,
                    NameScope::Sheet(sheet),
                    |sheet| {
                        tabs.iter()
                            .position(|t| litchi_xls::sheet_name::equivalent(t.name(), sheet))
                    },
                    NameSyntax::Biff,
                );
                if let Some(b) = resolved {
                    used[b.ordinal] = true;
                }
                dependent.push((i, resolved.map(|b| b.ordinal)));
            }
        });
    }
    if !dependent.is_empty() {
        let (mut slots, mut budget, size) =
            replay_cost::remaining(&out.items, source, 0, &mut out.xls_runs.estimate);
        let start = out.items.len();
        for (i, name) in names.iter().enumerate() {
            if !used[i] {
                continue;
            }
            let formula = name
                .formula
                .as_deref()
                .unwrap_or_default()
                .trim_start_matches('=');
            let growth = 512 + 8 * formula.len() + 2 * name.name.len();
            let cost = 2 * size + 2 * start * growth;
            if slots == 0 || budget < cost || !name.can_recreate(tabs) {
                used[i] = false;
                continue;
            }
            slots -= 1;
            budget -= cost;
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
        let mut skipped = false;
        for (i, binding) in dependent {
            if !binding.is_some_and(|n| used[n]) {
                out.items[i].props = None;
                skipped = true;
            }
        }
        if skipped {
            out.warnings.push(
                crate::Error::new(
                    crate::Code::UnsupportedProperty,
                    "dump skipped XLS formulas that need omitted names",
                )
                .with_property_wire("formula"),
            );
            out.items
                .retain(|item| item.command.as_str() != "set" || item.props.is_some());
        }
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
    omissions::names(
        out,
        &mut (0..names.len())
            .filter(|&i| user(i) && !used[i])
            .map(|i| names[i].name.as_str()),
    );
}
