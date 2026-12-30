//! Structural edits of DOC cells and columns.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, NewNode, Props, create, open_bytes};

const TABLE: &str = "/body/tbl[1]";
const ROW: &str = "/body/tbl[1]/tr[2]";
const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-mailmerge-source.doc");

fn new_table() -> File {
    create(FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([
                    ("data", "Item,Qty;Apples,3;Pears,5"),
                    ("colWidths", "2400,3600"),
                    ("width", "6000"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file
}

fn cell(file: &File, r: usize, c: usize) -> (String, String) {
    let node = file.get(&format!("{TABLE}/tr[{r}]/tc[{c}]")).unwrap();
    let view = node.view();
    let text = view.text().unwrap().unwrap().into_owned();
    let width = view
        .format()
        .unwrap()
        .find(|v| v.key() == "width")
        .unwrap()
        .to_string();
    (text, width)
}

#[test]
fn middle_insertion_shifts_text_and_width_and_undo_restores_bytes() {
    for file in [new_table(), open_bytes(WORD.to_vec()).unwrap()] {
        let original = file.to_bytes().unwrap();
        for (kind, parent, segment) in [("cell", ROW, "tc"), ("column", TABLE, "col")] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut add = BatchItem::new("add");
                add.parent = Some(parent.into());
                add.kind = Some(kind.into());
                add.index = Some(1);
                add.props = Some(Props::from_wire([("width", "720"), ("text", "茶🍵")]));
                let result = file.batch(&[add], mode).unwrap();
                let saved = open_bytes(result.file().to_bytes().unwrap()).unwrap();
                assert_eq!(cell(&saved, 2, 2), ("茶🍵".into(), "720dxa".into()));
                assert_eq!(cell(&saved, 2, 3), cell(&file, 2, 2));
                if original == WORD {
                    let table = saved.get(TABLE).unwrap();
                    let width = table
                        .view()
                        .format()
                        .unwrap()
                        .find(|v| v.key() == "width")
                        .unwrap();
                    assert_eq!(width.to_string(), "13174dxa", "AutoFit preferred width");
                }
                if kind == "column" {
                    assert_eq!(cell(&saved, 1, 2), cell(&saved, 2, 2));
                } else {
                    assert_eq!(cell(&saved, 1, 2), cell(&file, 1, 2));
                }
                assert!(
                    result
                        .patch()
                        .inverse()
                        .apply(result.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == original
                );
                let mut remove = BatchItem::new("remove");
                remove.path = Some(format!("{parent}/{segment}[2]").into());
                let removed = saved.batch(&[remove], mode).unwrap();
                for r in 1..=2 {
                    for c in 1..=2 {
                        assert_eq!(cell(removed.file(), r, c), cell(&file, r, c));
                    }
                }
                assert!(
                    removed
                        .patch()
                        .inverse()
                        .apply(removed.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == saved.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn ragged_rows_and_columns_replay_in_one_table() {
    for (kind, parent, col) in [("tc", ROW, false), ("col", TABLE, true)] {
        let file = new_table()
            .add(
                parent,
                NewNode::wire(kind)
                    .with_props(Props::from_wire([("text", "南"), ("width", "45pt")]))
                    .unwrap(),
            )
            .unwrap()
            .file;
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| matches!(i.kind.as_deref(), Some("cell" | "column" | "tc" | "col")))
                .count(),
            0
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Doc)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for r in 1..=3 {
                let last = if r == 2 || col { 3 } else { 2 };
                for c in 1..=last {
                    assert_eq!(cell(replay.file(), r, c), cell(&file, r, c));
                }
                assert!(
                    replay
                        .file()
                        .get(&format!("{TABLE}/tr[{r}]/tc[{}]", last + 1))
                        .is_err()
                );
            }
        }
    }
}

#[test]
fn cell_width_and_neighbour_format_survive_column_edits() {
    let path = "/body/tbl[1]/tr[2]/tc[2]";
    let source = new_table()
        .set(
            path,
            Props::from_wire([("fill", "#AABBCC"), ("nowrap", "true"), ("bold", "true")]),
        )
        .unwrap();
    let file = source
        .add(
            TABLE,
            NewNode::wire("column").at(litchi_ops::Placement::Start),
        )
        .unwrap()
        .file;
    let shifted = "/body/tbl[1]/tr[2]/tc[3]";
    let fmt = |file: &File, path: &str| {
        file.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .map(|v| (v.key().to_string(), v.to_string()))
            .collect::<Vec<_>>()
    };
    assert_eq!(fmt(&source, path), fmt(&file, shifted));
    let restored = file.remove("/body/tbl[1]/col[1]").unwrap();
    assert_eq!(fmt(&source, path), fmt(&restored, path));
    assert_eq!(cell(&source, 2, 2), cell(&restored, 2, 2));
}

#[test]
fn structural_refusals_keep_rows_whole() {
    for (input, parent, kind, reason) in [
        (
            include_bytes!("../../../test-data/ole/doc/table-merged-cells.doc").as_slice(),
            TABLE,
            "column",
            "merge",
        ),
        (
            include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc")
                .as_slice(),
            "/body/tbl[1]/tr[4]",
            "cell",
            "nested table",
        ),
    ] {
        let file = open_bytes(input.to_vec()).unwrap();
        let error = file.add(parent, NewNode::wire(kind)).unwrap_err();
        assert!(error.message().contains(reason), "{error}");
        assert!(file.to_bytes().unwrap() == input);
    }
    let ragged = new_table().remove("/body/tbl[1]/tr[2]/tc[1]").unwrap();
    assert!(ragged.remove("/body/tbl[1]/col[1]").is_err());
    assert_eq!(cell(&ragged, 2, 1).0, "3");
}

#[test]
fn warnings_drop_only_the_unsupported_key() {
    use litchi_ops::{
        Code, ItemResult,
        batch::{Options, Unsupported},
    };
    let file = new_table();
    for (kind, parent) in [("column", TABLE), ("cell", ROW)] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let mut item = BatchItem::new("add");
            item.parent = Some(parent.into());
            item.kind = Some(kind.into());
            for (bad, good, expected) in [
                (("TeXt", "a\nb"), ("width", "1200"), ("", "1200dxa")),
                (("WidTH", "50%"), ("text", "yes"), ("yes", "1440dxa")),
                (("widTH", "auto"), ("text", "yes"), ("yes", "1440dxa")),
                (("WiDtH", "31000"), ("text", "yes"), ("yes", "1440dxa")),
                (("badKey", "1"), ("text", "yes"), ("yes", "1440dxa")),
            ] {
                for props in [[bad, good], [good, bad]] {
                    item.props = Some(Props::from_wire(props));
                    let result = file
                        .batch_with(std::slice::from_ref(&item), &options)
                        .unwrap_or_else(|e| panic!("{kind} {mode:?} {bad:?} {e}"));
                    let ItemResult::Applied(add) = &result.value()[0] else {
                        panic!("expected an insertion")
                    };
                    assert_eq!(add.warnings[0].property_wire(), Some(bad.0));
                    assert_eq!(
                        cell(result.file(), 2, 3),
                        (expected.0.into(), expected.1.into())
                    );
                }
            }
            for props in [
                [("text", "bad"), ("width", "0")],
                [("width", "auto"), ("WiDtH", "900")],
                [("WiDtH", "900"), ("width", "auto")],
            ] {
                item.props = Some(Props::from_wire(props));
                let rejected = file.batch_with(std::slice::from_ref(&item), &options);
                if mode == BatchMode::Atomic {
                    assert_eq!(rejected.unwrap_err().code(), Code::InvalidValue);
                } else {
                    let result = rejected.unwrap();
                    assert!(matches!(result.value()[0], ItemResult::Failed(_)));
                    assert!(result.file().get("/body/tbl[1]/tr[2]/tc[3]").is_err());
                }
            }
        }
    }
}

#[test]
fn word_uses_the_total_width_for_every_row() {
    let file = new_table();
    let inserted = file
        .add(
            ROW,
            NewNode::wire("cell")
                .with_props(Props::from_wire([("width", "900")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let width = |f: &File| {
        f.get(TABLE)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|v| v.key() == "width")
            .unwrap()
            .to_string()
    };
    assert_eq!(width(&inserted), "6900dxa");
    let restored = inserted.remove("/body/tbl[1]/tr[2]/tc[3]").unwrap();
    assert_eq!(width(&restored), "6000dxa");
    assert_eq!(
        width(&restored.remove("/body/tbl[1]/col[1]").unwrap()),
        "3600dxa"
    );
}

#[test]
fn wide_rows_move_to_the_data_stream_before_the_inline_limit() {
    let mut file = create(FileFormat::Doc)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([("rows", "1"), ("cols", "16")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    for _ in 16..22 {
        file = file
            .add(
                TABLE,
                NewNode::wire("column")
                    .with_props(Props::from_wire([("text", "Tea"), ("width", "700")]))
                    .unwrap(),
            )
            .unwrap()
            .file;
    }
    let file = open_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(cell(&file, 1, 22), ("Tea".into(), "700dxa".into()));
    let deleted = file.remove("/body/tbl[1]/col[1]").unwrap();
    assert_eq!(cell(&deleted, 1, 21), cell(&file, 1, 22));
}

#[test]
fn column_errors_name_the_index_and_width_ranges() {
    let file = new_table();
    let err = file
        .add(
            TABLE,
            NewNode::wire("column").at(litchi_ops::Placement::Position(
                litchi_core::Position::new(9),
            )),
        )
        .unwrap_err();
    assert!(err.message().contains("column index 9"), "{err}");
    assert!(err.message().contains("0 to 2"), "{err}");
    for value in ["50%", "auto", "0", "31681", "bad"] {
        let err = file
            .add(
                ROW,
                NewNode::wire("cell")
                    .with_props(Props::from_wire([("WidTH", value)]))
                    .unwrap(),
            )
            .unwrap_err();
        assert!(err.message().contains("1 to 31680 twips"), "{err}");
        assert_eq!(err.property_wire(), Some("WidTH"));
    }
}
