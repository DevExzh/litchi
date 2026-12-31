//! Excel moves the hyperlink's anchor, but its destination is literal text.
use super::*;
use cell_moves::property;
use litchi_ops::{
    ItemResult, Key,
    batch::{Options, Unsupported},
};

fn insert(kind: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/sheet[1]".into());
    item.kind = Some(kind.into());
    item.index = Some(1);
    item
}

fn remove(path: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

fn linked() -> Vec<u8> {
    let mut file = open_owner(&fixture(), true)
        .set("/Data/D9", props! {Key::wire("value")=>5})
        .unwrap();
    for path in ["/Data/F11", "/Archive/B2"] {
        file = file
            .set(
                path,
                props! {Key::wire("value")=>"Jump", Key::wire("link")=>"#Data!D9"},
            )
            .unwrap();
    }
    for (path, expr) in [("/Data/G12", "D9*$E$9"), ("/Archive/A1", "Data!D9*3")] {
        file = file.set(path, props! {Key::wire("formula")=>expr}).unwrap();
    }
    file.to_bytes().unwrap()
}

fn check(file: &File, path: &str, key: &str, expected: &str) {
    assert_eq!(
        property(file, path, key).as_deref(),
        Some(expected),
        "{path} {key}"
    );
}

#[test]
fn local_and_remote_links_stay_literal_while_formula_references_move() {
    let bytes = linked();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for eager in [true, false] {
        let source = open_owner(&bytes, eager);
        for (kind, axis, link, formula, expr, other) in [
            (
                "row",
                "/Data/row[2]",
                "/Data/F12",
                "/Data/G13",
                "D10*$E$10",
                "'Data'!D10*3",
            ),
            (
                "column",
                "/Data/col[B]",
                "/Data/G11",
                "/Data/H12",
                "E9*$F$9",
                "'Data'!E9*3",
            ),
        ] {
            let add = insert(kind);
            let step = source.apply_with(add.clone(), &warn).unwrap();
            let moved = reopen(step.file());
            check(&moved, link, "link", "#Data!D9");
            check(&moved, "/Archive/B2", "link", "#Data!D9");
            check(&moved, formula, "formula", expr);
            check(&moved, "/Archive/A1", "formula", other);
            assert!(
                step.patch()
                    .inverse()
                    .apply(step.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = source
                    .batch_with([add.clone(), remove(axis)], &warn.mode(mode))
                    .unwrap();
                assert!(result.value().iter().all(
                    |i| matches!(i, ItemResult::Applied(a) if a.changed && a.warnings.is_empty())
                ));
                let restored = reopen(result.file());
                check(&restored, "/Data/F11", "link", "#Data!D9");
                check(&restored, "/Data/G12", "formula", "D9*$E$9");
                assert!(
                    result
                        .patch()
                        .inverse()
                        .apply(result.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}

#[test]
fn another_sheets_link_does_not_block_insertion_on_the_destination() {
    let bytes = test_data("HyperlinksOnManySheets.xls");
    for eager in [true, false] {
        let source = open_owner(&bytes, eager);
        let step = source
            .add("/sheet[1]", NewNode::wire("row").at(Placement::Start))
            .unwrap();
        let moved = reopen(&step.file);
        check(&moved, "/sheet[1]/hyperlink[1]", "ref", "A6");
        check(&moved, "/sheet[3]/A5", "link", "#WebLinks!A1");
        assert_eq!(text(&moved, "/sheet[3]/A5"), "Link To First Sheet");
    }
}

#[test]
fn deleting_a_referenced_line_updates_formulas_links_and_layout_together() {
    for (axis, size, layout, cell, formula, remaining) in [
        (
            "/Data/row[9]",
            "height",
            "/Data/row[10]",
            "/Data/F10",
            "/Data/G11",
            "/Data/row[9]",
        ),
        (
            "/Data/col[D]",
            "width",
            "/Data/col[E]",
            "/Data/E11",
            "/Data/F12",
            "/Data/col[D]",
        ),
    ] {
        let source = open_owner(&linked(), true)
            .set(layout, props! {Key::wire(size)=>23})
            .unwrap();
        let original = source.to_bytes().unwrap();
        let expected = property(&source, layout, size).unwrap();
        let step = source.apply(remove(axis)).unwrap();
        let book = reopen(step.file());
        check(&book, remaining, size, &expected);
        check(&book, cell, "link", "#Data!D9");
        check(&book, "/Archive/B2", "link", "#Data!D9");
        assert!(
            property(&book, formula, "formula")
                .unwrap()
                .contains("#REF!")
        );
        assert!(
            property(&book, "/Archive/A1", "formula")
                .unwrap()
                .contains("#REF!")
        );
        assert!(
            step.patch()
                .inverse()
                .apply(step.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}

#[test]
fn excel_arrays_and_packed_inputs_survive_axis_edits() {
    let bytes = test_data("../../microsoft-office/excel/excel-formula-owners.xls");
    let file = open_owner(&bytes, true)
        .set(
            "/Sheet1/F11",
            props! {Key::wire("value")=>"Jump", Key::wire("link")=>"#Sheet1!D9"},
        )
        .unwrap();
    let before = file.to_bytes().unwrap();
    for (item, owner, range, link) in [
        (insert("column"), "/Sheet1/D4", "D4:D7", "/Sheet1/G11"),
        (
            remove("/Sheet1/col[B]"),
            "/Sheet1/B4",
            "B4:B7",
            "/Sheet1/E11",
        ),
        (
            remove("/Sheet1/row[2]"),
            "/Sheet1/C3",
            "C3:C6",
            "/Sheet1/F10",
        ),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let warn = Options::new().unsupported(Unsupported::Warn).mode(mode);
            let step = file.batch_with([item.clone()], &warn).unwrap();
            let book = reopen(step.file());
            check(&book, owner, "arrayref", range);
            if range == "B4:B7" {
                check(&book, owner, "formula", "A4:A7*#REF!");
            }
            check(&book, link, "link", "#Sheet1!D9");
            assert!(
                step.patch()
                    .inverse()
                    .apply(step.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
        }
    }
}

#[test]
fn rules_use_the_first_surviving_cell_as_their_base() {
    for (kind, key) in [("cf", "formula"), ("validation", "formula1")] {
        for (axis, range, expr, expected) in [
            ("/Data/row[2]", "B2:B5", "A2>0", "B2:B4"),
            ("/Data/col[B]", "B2:E2", "B3>0", "B2:D2"),
        ] {
            let source = cell_moves::with_rule(kind, range, expr);
            let next = reopen(&source.remove(axis).unwrap());
            let path = format!("/Data/{kind}[1]");
            check(&next, &path, "ref", expected);
            check(&next, &path, key, &format!("({expr})"));
        }
    }
}
