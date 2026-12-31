//! A row or column fill and its layout belong to the same edit.

use super::{COL_B, COL_D, ROW3, ROW5, fixture, format_property, open_owner, root_query};
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::props::wire_entries;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchItem, BatchMode, Code, EditOptions, File, ItemResult, Key, Props, create};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

#[test]
fn fill_uses_stored_bounds_including_holes_and_translates_from_the_first_cell() {
    let empty = create(FileFormat::Xlsx).unwrap();
    for (path, at) in [(ROW3, "/Sheet1/A3"), (COL_B, "/Sheet1/B1")] {
        let result = empty.apply(&set(path, "value", "first")).unwrap();
        assert_eq!(text(result.file(), at), "first");
    }
    let source = empty
        .set("/Sheet1/B3", wire_entries(["value=seed"]))
        .unwrap()
        .set("/Sheet1/D5", wire_entries(["value=end"]))
        .unwrap();
    for props in [["value=seed", "height=22"], ["height=22", "value=seed"]] {
        let rows = source.set(ROW3, wire_entries(props)).unwrap();
        for cell in ["B3", "C3", "D3"] {
            assert_eq!(text(&rows, &format!("/Sheet1/{cell}")), "seed");
        }
        assert_eq!(format_property(&rows, ROW3, "height").unwrap(), "22pt");
        assert_eq!(
            rows.set(ROW3, wire_entries(props))
                .unwrap()
                .to_bytes()
                .unwrap(),
            rows.to_bytes().unwrap()
        );
        let col = rows
            .set(
                COL_D,
                wire_entries(["formula=LOG10 (B3)+$B3+C$2+$C$2", "width=20"]),
            )
            .unwrap();
        assert_eq!(
            format_property(&col, "/Sheet1/D5", "formula").unwrap(),
            "LOG10 (B5)+$B5+C$2+$C$2"
        );
        for cell in ["A3", "E3", "D2", "D6", "C4"] {
            assert_eq!(text(&col, &format!("/Sheet1/{cell}")), "(empty)");
        }
    }
}

#[test]
fn existing_sheet_fills_round_trip_in_both_modes_with_exact_undo() {
    let bytes = include_bytes!("../../../../test-data/poi/test-data/spreadsheet/chart_sheet.xlsx");
    for eager in [false, true] {
        let file = open_owner(bytes, eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file
                .batch(
                    &[
                        set(ROW3, "value", "first"),
                        set(ROW3, "value", "second"),
                        set(ROW3, "value", "first"),
                        set(COL_B, "formula", "D1+1"),
                        set(COL_B, "formula", "C1+1"),
                        set(COL_B, "formula", "D1+1"),
                    ],
                    mode,
                )
                .unwrap();
            assert!(
                result
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(a) if a.changed))
            );
            let check = |book: &File| {
                assert_eq!(text(book, "/Sheet1/E3"), "first");
                assert_eq!(
                    format_property(book, "/Sheet1/B3", "formula").unwrap(),
                    "D3+1"
                );
            };
            check(result.file());
            let restored = result.patch().inverse().apply(result.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
            let dump = result.file().dump().unwrap();
            let replay = create(FileFormat::Xlsx)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            check(replay.file());
        }
    }
}

#[test]
fn disjoint_rows_use_the_original_selection_and_one_expansion_budget() {
    let file = open_owner(&fixture(), false);
    let selected = root_query("row[1], row[3], row[1]");
    let filled = file
        .set(selected.clone(), wire_entries(["formula=A7+$A$2"]))
        .unwrap();
    assert_eq!(
        format_property(&filled, "/Sheet1/B3", "formula").unwrap(),
        "B9+$A$2"
    );
    assert_eq!(text(&filled, "/Sheet1/B2"), "(empty)");
    let limits = SemanticLimits::builder()
        .max_expanded_targets(3)
        .unwrap()
        .build()
        .unwrap();
    let error = file
        .edit_with_options(EditOptions::new().semantic_limits(limits), |tx| {
            tx.set(selected, wire_entries(["value=large"]))
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    for props in [
        ["value=x", "formula=A1"],
        ["formula=A1", "value=x"],
        ["value=x", "VALUE=y"],
    ] {
        assert!(file.set(ROW5, wire_entries(props)).is_err());
    }
}

#[test]
fn warning_skips_the_entire_blocked_fill_and_applies_layout() {
    let source = open_owner(&fixture(), false)
        .set("/Sheet1/A2:B2", wire_entries(["merge=true"]))
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let mut item = set(COL_B, "VaLuE", "must not leak");
        item.props.as_mut().unwrap().push(Key::wire("width"), 30);
        let commit = source.batch_with(&[item], &options).unwrap();
        let ItemResult::Applied(applied) = &commit.value()[0] else {
            panic!("layout failed")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("VaLuE"));
        assert_eq!(text(commit.file(), "/Sheet1/B1"), "column B");
        assert_eq!(
            format_property(commit.file(), COL_B, "width").unwrap(),
            "30"
        );
    }
}

#[test]
fn whole_array_clear_keeps_the_layout_change() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1:B1", wire_entries(["value=source"]))
        .unwrap()
        .set("/Sheet1/A2:B2", wire_entries(["arrayformula=A1:B1"]))
        .unwrap();
    let clear = Props::new()
        .with(Key::wire("formula"), litchi_ops::PropValue::Null)
        .with(Key::wire("height"), 24);
    let after = file.set("/Sheet1/row[2]", clear).unwrap();
    assert_eq!(
        format_property(&after, "/Sheet1/row[2]", "height").unwrap(),
        "24pt"
    );
    assert_eq!(format_property(&after, "/Sheet1/A2", "formula"), None);
    assert_eq!(text(&after, "/Sheet1/B2"), "");
}

#[test]
fn an_extended_column_can_still_receive_values_when_width_is_skipped() {
    let file = super::with_head(
        r#"<cols><col min="1" max="2" width="12" customWidth="1"><z:future xmlns:z="urn:future"/></col></cols>"#,
    );
    let mut item = set(COL_B, "value", "filled");
    item.props.as_mut().unwrap().push(Key::wire("WiDtH"), 20);
    let options = Options::new().unsupported(Unsupported::Warn);
    let result = file.apply_with(&item, &options).unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("WiDtH"));
    assert_eq!(text(result.file(), "/Sheet1/B1"), "filled");
    assert_eq!(super::columns(result.file()), super::columns(&file));
}

#[test]
fn numeric_input_and_autofit_use_the_resulting_column_format() {
    let source = open_owner(&fixture(), false)
        .set(COL_D, wire_entries(["numberformat=text", "width=12"]))
        .unwrap();
    for args in [
        ["value=305".into(), "autofit=true".into()],
        ["autofit=true".into(), "value=305".into()],
    ] {
        let filled = source.set(COL_D, Props::from_cli(&args).unwrap()).unwrap();
        assert_eq!(format_property(&filled, COL_D, "width").unwrap(), "5");
        for path in ["/Sheet1/D1", "/Sheet1/D2", "/Sheet1/D3"] {
            assert_eq!(
                format_property(&filled, path, "type").unwrap(),
                "SharedString"
            );
        }
        let again = filled.set(COL_D, Props::from_cli(&args).unwrap()).unwrap();
        assert_eq!(filled.to_bytes().unwrap(), again.to_bytes().unwrap());
    }
}
