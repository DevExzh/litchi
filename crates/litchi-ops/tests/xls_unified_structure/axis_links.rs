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
