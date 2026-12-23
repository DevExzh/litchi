//! Workbook commands yield to the original replay when its limits are tight.

use super::{Out, Props, Sheet, plan};
use crate::{Key, transaction::SemanticLimits};
use litchi_core::FileFormat;

fn with_values(count: usize) -> Out {
    let mut out = Out::new(FileFormat::Xls);
    for row in 1..=count {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), 1),
        );
    }
    out
}

fn lock() -> Props<'static> {
    Props::new().with(Key::wire("workbook.lockStructure"), true)
}

fn print_settings(protect: bool) -> Props<'static> {
    let mut properties = Props::new()
        .with(Key::wire("printArea"), "A1:C3")
        .with(Key::wire("zoom"), 120);
    if protect {
        properties.push(Key::wire("protect"), true);
    }
    properties
}

fn for_print(protect: bool) -> Vec<Sheet> {
    vec![("/sheet[1]".to_owned(), print_settings(protect))]
}

#[test]
fn item_limit_accounts_for_only_the_required_splits() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 2);
    plan(&mut out, 0, lock(), Props::new(), for_print(false));
    assert_eq!(out.items.len(), limit);
    assert!(out.warnings.is_empty());

    out.items.truncate(limit - 2);
    plan(&mut out, 0, lock(), Props::new(), for_print(true));
    assert_eq!(out.items.len(), limit - 1);
    assert_eq!(out.warnings.len(), 1);
    let last = out.items.last().unwrap().props.as_ref().unwrap();
    for key in ["printArea", "zoom", "protect"] {
        assert!(last.get(Key::wire(key)).is_some());
    }
}

#[test]
fn document_properties_charge_each_key_and_fallback_keeps_existing_fields() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 4);
    let settings = Props::new().with(Key::wire("workbook.date1904"), true);
    let metadata = Props::new()
        .with(Key::wire("author"), "A")
        .with(Key::wire("title"), "Book")
        .with(Key::wire("extended.company"), "Company");
    plan(&mut out, 0, settings, metadata, Vec::new());
    assert_eq!(out.warnings.len(), 1);
    let last = out.items.last().unwrap().props.as_ref().unwrap();
    assert_eq!(last.len(), 2);
    assert!(last.get(Key::wire("title")).is_some());
    assert!(last.get(Key::wire("author")).is_some());
    assert!(
        out.items[limit - 4]
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("workbook.date1904"))
            .is_some()
    );
}

#[test]
fn workbook_lock_cannot_displace_columns_prefixes_or_merges() {
    let limit = SemanticLimits::default().max_operations();
    let mut out = with_values(limit - 3);
    out.set(
        "/sheet[1]/col[B]",
        Props::new().with(Key::wire("numberformat"), "0.00"),
    );
    out.set(
        "/sheet[1]/A1",
        Props::new().with(Key::wire("quotePrefix"), true),
    );
    out.set("/sheet[1]", Props::new().with(Key::wire("merge"), "B1:C1"));
    let expected = out.items[limit - 3..].to_vec();
    plan(&mut out, 0, lock(), Props::new(), Vec::new());
    assert_eq!(out.items[limit - 3..], expected);
    assert_eq!(out.warnings.len(), 1);
}

#[test]
fn long_formulas_leave_no_history_for_an_iteration_change() {
    let mut out = Out::new(FileFormat::Xls);
    let formula = (1..=30)
        .map(|n| n.to_string())
        .collect::<Vec<_>>()
        .join("+");
    for row in 1..=1300 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("formula"), formula.clone()),
        );
    }
    let settings = Props::new().with(Key::wire("calc.iterateCount"), 42);
    plan(&mut out, 198_656, settings, Props::new(), Vec::new());
    assert_eq!(out.items.len(), 1300);
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("replay history"));
}

#[test]
fn split_print_settings_cannot_displace_layout_at_the_history_limit() {
    let mut out = Out::new(FileFormat::Xls);
    let mut sheets = Vec::new();
    for i in 1..=52 {
        let path = format!("/sheet[{i}]");
        if i > 1 {
            out.add(
                "/",
                crate::ElementKind::Sheet,
                Props::new().with(Key::wire("name"), format!("S{i}")),
            );
        }
        out.set(
            &format!("{path}/row[1]"),
            Props::new().with(Key::wire("height"), "20pt"),
        );
        for col in ['A', 'B', 'C'] {
            out.set(
                &format!("{path}/{col}1"),
                Props::new().with(Key::wire("value"), "x".repeat(4000)),
            );
        }
        sheets.push((path, print_settings(true)));
    }
    out.set(
        "/sheet[1]/col[D]",
        Props::new().with(Key::wire("numberformat"), "0.00"),
    );
    out.set("/sheet[1]", Props::new().with(Key::wire("merge"), "E1:F1"));
    let original = out.items.len();
    plan(&mut out, 0, lock(), Props::new(), sheets);
    assert_eq!(out.items.len(), original + 52);
    assert!(super::super::replay_cost::exceeded(&out.items, 0, 0).is_none());
    assert_eq!(out.warnings.len(), 1);
    assert!(out.warnings[0].message().contains("replay history"));
}
