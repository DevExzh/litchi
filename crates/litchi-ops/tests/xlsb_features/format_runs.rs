//! Atomic formatting of disjoint XLSB ranges.

use super::{prop, props, reopen, workbook};
use litchi_ops::{BatchItem, BatchMode, Code, ItemResult, Key, PropValue};

fn set(
    path: impl Into<String>,
    props: [(Key<'static>, PropValue<'static>); 1],
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into().into());
    item.props = Some(props.into_iter().collect());
    item
}

#[test]
fn large_text_dump_replays_sixty_locked_blocks_in_one_format_edit() {
    let mut items: Vec<_> = (1..=5000)
        .map(|row| {
            let text = format!("{row:0200}");
            set(
                format!("/Sheet1/A{row}"),
                props! { Key::wire("value") => text },
            )
        })
        .collect();
    items.push(set(
        "/Sheet1/A1:A5000",
        props! { Key::wire("alignment.vertical") => "top" },
    ));
    for start in (1..=4980).step_by(83) {
        items.push(set(
            format!("/Sheet1/A{start}:A{}", start + 40),
            props! { Key::wire("locked") => true },
        ));
    }
    let source = workbook().batch(items, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    assert!(dump.warnings().is_empty());
    assert_eq!(dump.items().len(), 5062);
    let base = workbook();
    let replay = base.batch(dump.items(), BatchMode::Atomic).unwrap();
    // The sheet name, the values and the formats each use one commit.
    assert_eq!(replay.diagnostics().commits(), 3);
    assert_eq!(replay.file().text().unwrap(), source.file().text().unwrap());
    assert_eq!(
        prop(replay.file(), "/Sheet1/A4938", "protection.locked").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(replay.file(), "/Sheet1/A4939", "protection.locked").as_deref(),
        Some("false")
    );
    let restored = replay.patch().inverse().apply(replay.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), base.to_bytes().unwrap());
}

#[test]
fn disjoint_formats_match_separate_edits_and_report_each_change() {
    let base = workbook()
        .set("/Sheet1/A1:C4", props! { Key::wire("value") => 42 })
        .unwrap();
    let items = [
        set("/Sheet1/B1:B4", props! { Key::wire("bold") => true }),
        set("/Sheet1/A1:A2", props! { Key::wire("locked") => false }),
        set(
            "/Sheet1/A3:C4",
            props! { Key::wire("fillPattern") => "lightGray" },
        ),
        set("/Sheet1/C2", props! { Key::wire("bold") => true }),
        set(
            "/Sheet1/C3",
            props! { Key::wire("fillPattern") => "lightGray" },
        ),
    ];
    for eager in [true, false] {
        let original = reopen(&base, eager);
        let separate = items.iter().fold(original.clone(), |file, item| {
            file.set(item.path.as_deref().unwrap(), item.props.clone().unwrap())
                .unwrap()
        });
        let commit = original.batch(&items, BatchMode::Atomic).unwrap();
        for (result, changed) in commit.value().iter().zip([true, false, true, true, false]) {
            assert!(matches!(result, ItemResult::Applied(item) if item.changed == changed));
        }
        assert_eq!(commit.diagnostics().operations(), 5);
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            separate.to_bytes().unwrap()
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), original.to_bytes().unwrap());
        assert_eq!(
            commit.patch().apply(&original).unwrap().to_bytes().unwrap(),
            separate.to_bytes().unwrap()
        );
    }
}

#[test]
fn a_partially_applicable_range_reports_its_own_item_and_rolls_back() {
    let base = workbook()
        .set(
            "/Sheet1/B1",
            props! { Key::wire("border.diagonal") => "thin" },
        )
        .unwrap();
    let before = base.to_bytes().unwrap();
    let items = [
        set("/Sheet1/A1:A3", props! { Key::wire("bold") => true }),
        set(
            "/Sheet1/B1:B2",
            props! { Key::wire("border.diagonal.color") => "112233" },
        ),
        set("/Sheet1/C1:C3", props! { Key::wire("locked") => true }),
    ];
    let error = base.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("border.diagonal.color"));
    assert_eq!(base.to_bytes().unwrap(), before);
    let partial = base.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&partial.value()[1], ItemResult::Failed(e) if e.item() == Some(1)));
    assert_eq!(
        prop(partial.file(), "/Sheet1/B1", "border.diagonal.color"),
        prop(&base, "/Sheet1/B1", "border.diagonal.color")
    );
}

#[test]
fn a_late_large_block_outweighs_scattered_mixed_formats() {
    let mut items = vec![set("/Sheet1/A1:A3000", props! { Key::wire("value") => 1 })];
    for row in (1..=127).step_by(2) {
        items.push(set(
            format!("/Sheet1/A{row}"),
            props! { Key::wire("superscript") => true },
        ));
    }
    items.push(set(
        "/Sheet1/A200:A3000",
        props! { Key::wire("locked") => true },
    ));
    let source = workbook().batch(items, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    assert!(dump.warnings().is_empty());
    assert_eq!(dump.items().len(), 3066);
    assert_eq!(
        dump.items().last().unwrap().path.as_deref(),
        Some("/sheet[1]/A200:A3000")
    );
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    for (path, key) in [
        ("/Sheet1/A127", "superscript"),
        ("/Sheet1/A200", "protection.locked"),
        ("/Sheet1/A3000", "protection.locked"),
    ] {
        assert_eq!(prop(replay.file(), path, key).as_deref(), Some("true"));
    }
}

/// Cells that hold an empty string take part in the range of their column.
#[test]
fn empty_strings_do_not_split_the_values_of_a_formatted_column() {
    let mut items: Vec<_> = (1..=5000)
        .map(|row| {
            let text = if row % 83 == 1 {
                String::new()
            } else {
                format!("{row:0200}")
            };
            set(
                format!("/Sheet1/A{row}"),
                props! { Key::wire("value") => text },
            )
        })
        .collect();
    for (key, value) in [
        ("alignment.vertical", PropValue::from("center")),
        ("locked", PropValue::from(true)),
    ] {
        items.push(set("/Sheet1/A1:A5000", [(Key::wire(key), value)]));
    }
    let source = workbook().batch(items, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    assert!(dump.warnings().is_empty());
    let formats: Vec<_> = dump
        .items()
        .iter()
        .filter(|item| {
            item.props
                .as_ref()
                .is_some_and(|props| props.get(Key::wire("protection.locked")).is_some())
        })
        .collect();
    assert_eq!(formats.len(), 1);
    assert_eq!(formats[0].path.as_deref(), Some("/sheet[1]/A1:A5000"));
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    for row in [1, 2, 84, 5000] {
        let path = format!("/Sheet1/A{row}");
        for key in ["protection.locked", "alignment.vertical"] {
            assert_eq!(
                prop(replay.file(), &path, key),
                prop(source.file(), &path, key),
                "{path} {key}"
            );
        }
    }
}

/// A mixed format that loses its range slot stays on cells with and without
/// a value.
#[test]
fn dropped_ranges_keep_mixed_formats_of_empty_strings() {
    let mut items = Vec::new();
    for row in (1..=280).step_by(2) {
        let text = if row % 4 == 1 { "" } else { "text" };
        items.push(set(
            format!("/Sheet1/A{row}"),
            props! { Key::wire("value") => text },
        ));
        items.push(set(
            format!("/Sheet1/A{row}"),
            props! { Key::wire("bold") => true },
        ));
        items.push(set(
            format!("/Sheet1/A{row}"),
            props! { Key::wire("locked") => true },
        ));
    }
    let source = workbook().batch(items, BatchMode::Atomic).unwrap();
    let dump = source.file().dump().unwrap();
    assert!(dump.warnings().is_empty());
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(replay.file().text().unwrap(), source.file().text().unwrap());
    for row in (1..=280).step_by(2) {
        let path = format!("/Sheet1/A{row}");
        for key in ["font.bold", "protection.locked"] {
            assert_eq!(
                prop(replay.file(), &path, key).as_deref(),
                Some("true"),
                "{path} {key}"
            );
        }
    }
}
