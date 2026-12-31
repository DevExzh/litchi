//! Formula groups in Excel's BIFF8 workbooks.

use super::{open_owner, property, text};
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, Key, Props, create, props};

const SHARED: &[u8] =
    include_bytes!("../../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls");
const GROUPS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");

#[test]
fn editing_shared_members_preserves_the_other_formulas_and_results() {
    for eager in [false, true] {
        let book = open_owner(SHARED, eager);
        let anchor = "/sheet[1]/B2";
        let old = property(&book, anchor, "formula").unwrap();
        let same = book
            .set(anchor, props! {Key::wire("formula")=>old.as_str()})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), SHARED);
        for path in [anchor, "/sheet[1]/B5", "/sheet[1]/B8"] {
            let changed = book
                .edit(|e| e.set(path, props! {Key::wire("formula")=>"42"}))
                .unwrap();
            assert_eq!(
                property(changed.file(), path, "formula").as_deref(),
                Some("42")
            );
            for other in [
                anchor,
                "/sheet[1]/B3",
                "/sheet[1]/B5",
                "/sheet[1]/B8",
                "/sheet[1]/B12",
            ] {
                if path == other {
                    continue;
                }
                for key in ["formula", "cachedValue"] {
                    let before = property(&book, other, key).unwrap();
                    assert_eq!(property(changed.file(), other, key), Some(before));
                }
            }
            assert_eq!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                SHARED
            );
        }
        let mut replace = BatchItem::new("set");
        replace.path = Some("/sheet[1]/B5".into());
        replace.props = Some(Props::new().with(Key::wire("value"), "changed"));
        let mut remove = BatchItem::new("remove");
        remove.path = Some(anchor.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = book.batch([replace.clone(), remove.clone()], mode).unwrap();
            assert_eq!(text(batch.file(), anchor), "");
            assert_eq!(text(batch.file(), "/sheet[1]/B5"), "changed");
            let peer = "/sheet[1]/B3";
            let formula = property(&book, peer, "formula").unwrap();
            assert_eq!(
                property(batch.file(), peer, "formula").as_ref(),
                Some(&formula)
            );
            let dump = batch.file().dump().unwrap();
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(property(replay.file(), peer, "formula"), Some(formula));
        }
    }
}

#[test]
fn array_and_what_if_outputs_must_be_edited_together() {
    let book = open_owner(GROUPS, false);
    for (member, range) in [("C5", "C4:C7"), ("J5", "J4:J7"), ("N5", "M4:P7")] {
        let cell = format!("/Sheet1/{member}");
        let area = format!("/Sheet1/{range}");
        for key in ["VaLuE", "FoRmUlA"] {
            let e = book
                .set(cell.as_str(), props! {Key::wire(key)=>"7"})
                .unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some(key));
            assert!(e.message().contains(range), "{e}");
        }
        let error = book.remove(cell.as_str()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().starts_with("remove the entire"));
        assert!(error.message().contains(range));
        let changed = book
            .set(area.as_str(), props! {Key::wire("value")=>"new"})
            .unwrap();
        assert_eq!(text(&changed, &cell), "new");
        let cleared = book.edit(|e| e.remove(area.as_str())).unwrap();
        assert_eq!(text(cleared.file(), &cell), "");
        assert_eq!(
            cleared
                .patch()
                .inverse()
                .apply(cleared.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            GROUPS
        );
    }
}

#[test]
fn partial_group_warnings_leave_the_formatting_in_either_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let book = open_owner(GROUPS, false);
    for (path, content) in [
        ("/Sheet1/C5", ("VaLuE", "9")),
        ("/Sheet1/J5", ("ClEaR", "true")),
    ] {
        let bold = ("font.bold", "true");
        for keys in [[content, bold], [bold, content]] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(keys));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = book
                    .batch_with(std::slice::from_ref(&item), &options)
                    .unwrap();
                let litchi_ops::ItemResult::Applied(applied) = &commit.value()[0] else {
                    panic!("the formatting should be applied");
                };
                assert_eq!(applied.warnings.len(), 1);
                assert_eq!(applied.warnings[0].property_wire(), Some(content.0));
                assert_eq!(text(commit.file(), path), text(&book, path));
                assert_eq!(
                    property(commit.file(), path, "font.bold").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn separate_scalar_edits_to_formulas_share_a_single_snapshot() {
    for eager in [false, true] {
        let book = open_owner(SHARED, eager);
        let commit = book
            .edit(|tx| {
                tx.set("/sheet[1]/B2", props! {Key::wire("value")=>2})?;
                tx.remove("/sheet[1]/B3")?;
                tx.set("/sheet[1]/B4", props! {Key::wire("clear")=>true})?;
                tx.remove("/sheet[1]/B5")
            })
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.diagnostics().operations(), 4);
        assert_eq!(text(commit.file(), "/sheet[1]/B2"), "2");
        for row in 2..=5 {
            assert!(property(commit.file(), &format!("/sheet[1]/B{row}"), "formula").is_none());
        }
        let peer = "/sheet[1]/B6";
        assert_eq!(
            property(commit.file(), peer, "formula"),
            property(&book, peer, "formula")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            SHARED
        );
    }
}

fn assign(path: &str, key: &str, text: &str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(format!("/Sheet1/{path}").into());
    item.props = Some(Props::new().with(Key::wire(key.to_owned()), text.to_owned()));
    item
}

#[test]
fn entire_outputs_recalculate_and_undo_as_one_edit() {
    use litchi_ops::{NewNode, open_bytes};
    for eager in [false, true] {
        let book = open_owner(GROUPS, eager);
        for (area, key, original, next) in [
            ("C4:C7", "ArrayFormula", "A4:A7*B4:B7", "A4:A7*3"),
            ("J4:J7", "FoRmUlA", "TABLE(,H4)", "TABLE(,H5)"),
            ("M4:P7", "formula", "TABLE(H5,H4)", "TABLE(H4,H5)"),
        ] {
            let path = format!("/Sheet1/{area}");
            let same = assign(area, key, original);
            let change = assign(area, key, next);
            assert_eq!(
                book.apply(same.clone()).unwrap().file().to_bytes().unwrap(),
                GROUPS
            );
            let commit = book.apply(change.clone()).unwrap();
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                GROUPS
            );
            let bytes = commit.file().to_bytes().unwrap();
            let saved = open_bytes(bytes.clone()).unwrap();
            let last = format!("/Sheet1/{}", area.split_once(':').unwrap().1);
            assert_eq!(text(&saved, &last), "");
            assert!(
                saved
                    .remove(last.as_str())
                    .unwrap_err()
                    .message()
                    .contains(area)
            );
            assert_eq!(
                saved
                    .apply(change.clone())
                    .unwrap()
                    .file()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            assert!(saved.remove(path.as_str()).is_ok());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = book.batch([change.clone(), same.clone()], mode).unwrap();
                assert_ne!(batch.file().to_bytes().unwrap(), bytes);
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    GROUPS
                );
            }
        }
        let add = NewNode::wire("cell")
            .prop(Key::wire("arrayformula"), "=A4:A7*2")
            .prop(Key::wire("ref"), "R4:R7");
        let added = book.add("/Sheet1", add.clone()).unwrap().file;
        assert_eq!(
            property(&added, "/Sheet1/R7", "arrayref").as_deref(),
            Some("R4:R7")
        );
        assert!(added.add("/Sheet1", add).is_err());
        assert_eq!(text(&added, "/Sheet1/C5"), "60");
    }
}

#[test]
fn new_groups_replay_on_an_empty_sheet() {
    use litchi_ops::{NewNode, open_bytes};
    let sheet = create(FileFormat::Xls)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value")=>5})
        .unwrap()
        .set(
            "/Sheet1/B1",
            props! {Key::wire("arrayformula")=>"A1:A2*2",Key::wire("ref")=>"B1:B2"},
        )
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "E3:F4")
                .prop(Key::wire("formula"), "TABLE(A1,A2)"),
        )
        .unwrap()
        .file
        .set("/Sheet1/E6:F6", props! {Key::wire("formula")=>"TABLE(A1,)"})
        .unwrap();
    let file = open_bytes(sheet.to_bytes().unwrap()).unwrap();
    let check = |book: &litchi_ops::File| {
        assert_eq!(
            property(book, "/Sheet1/B2", "arrayref").as_deref(),
            Some("B1:B2")
        );
        for (member, range) in [("F4", "E3:F4"), ("E6", "E6:F6")] {
            let e = book
                .remove(format!("/Sheet1/{member}").as_str())
                .unwrap_err();
            assert!(e.message().contains(range), "{e}");
        }
    };
    check(&file);
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        check(replay.file());
    }
}

#[test]
fn partial_group_writes_name_the_range_and_keep_independent_formatting() {
    use litchi_ops::batch::{Options, Unsupported};
    let book = open_owner(GROUPS, false);
    for (at, area, key, value) in [
        ("C5", "C4:C7", "ArRayFormula", "B1*2"),
        ("C4", "C4:C7", "ArRayFormula", "A4:A7*B4:B7"),
        ("J5", "J4:J7", "FoRmuLa", "TABLE(,H5)"),
        ("N5", "M4:P7", "ArrayFormula", "3"),
    ] {
        let mut item = assign(at, key, value);
        let error = book.apply(item.clone()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.message().contains(area), "{error}");
        for fields in [
            [(key, value), ("font.bold", "true")],
            [("font.bold", "true"), (key, value)],
        ] {
            item.props = Some(Props::from_wire(fields));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let one = book.apply_with(item.clone(), &warn).unwrap();
            assert_eq!(one.value().warnings[0].property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edited = book.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                let path = format!("/Sheet1/{at}");
                assert_eq!(
                    property(edited.file(), &path, "font.bold").as_deref(),
                    Some("true")
                );
                assert_eq!(text(edited.file(), &path), text(&book, &path));
            }
        }
    }
}

#[test]
fn updates_do_not_consume_neighbouring_packed_cells_or_cached_dependents() {
    use litchi_xls::cell_values::{FormulaCache, Reference, Value};
    let mut w = litchi_xls::Builder::new();
    let tab = w.add_worksheet("Sheet1").unwrap();
    for col in 0..5 {
        w.write_number(tab, 0, col, f64::from(col + 1)).unwrap();
    }
    w.write_formula(tab, 1, 0, "C1+4").unwrap();
    w.write_formula(tab, 1, 1, "E1+4").unwrap();
    let mut e = w.build().unwrap().edit().unwrap();
    for (column, value) in [(0, 7.), (1, 9.)] {
        e.set_value(
            tab,
            Reference::new(1, column).unwrap(),
            Value::FormulaCache(FormulaCache::Number(value)),
        )
        .unwrap();
    }
    let source = e.commit().unwrap().into_package().to_bytes().unwrap();
    let book = open_owner(&source, false);
    let changed = book.apply(assign("B1:D1", "arrayformula", "A1+1")).unwrap();
    for (address, result) in [("A1", "1"), ("E1", "5"), ("A2", ""), ("B2", "9")] {
        assert_eq!(text(changed.file(), &format!("/Sheet1/{address}")), result);
    }
    assert_eq!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn array_formula_names_and_styles_survive_batch_replay() {
    use litchi_ops::NewNode;
    let book = create(FileFormat::Xls)
        .unwrap()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Tax")
                .prop(Key::wire("ref"), "2"),
        )
        .unwrap()
        .file;
    let mut add = BatchItem::new("add");
    add.kind = Some("cell".into());
    add.parent = Some("/Sheet1".into());
    add.props = Some(Props::from_wire([
        ("arrayformula", "'Other'!B1:B2*Tax"),
        ("ref", "A1:A2"),
        ("font.bold", "true"),
    ]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let change = book
            .batch(
                [
                    add.clone(),
                    assign("A1:A2", "arrayformula", "'Other'!B1:B2*Tax"),
                ],
                mode,
            )
            .unwrap();
        let dump = change.file().dump().unwrap();
        let restored = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [change.file(), restored.file()] {
            for (key, value) in [
                ("arrayref", "A1:A2"),
                ("formula", "'Other'!B1:B2*Tax"),
                ("font.bold", "true"),
            ] {
                assert_eq!(property(file, "/Sheet1/A2", key).as_deref(), Some(value));
            }
        }
    }
}

#[test]
fn conflicting_content_and_invalid_inputs_fail_in_either_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let book = open_owner(GROUPS, false);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("ArRayFormula", "2+"),
        ("FoRmuLa", "TABLE(,)"),
        ("FoRmuLa", "TABLE(H4,H4)"),
        ("FoRmuLa", "TABLE(,IW2)"),
    ] {
        let mut item = assign("J4:J7", key, value);
        for fields in [
            [(key, value), ("font.bold", "true")],
            [("font.bold", "true"), (key, value)],
        ] {
            item.props = Some(Props::from_wire(fields));
            let error = book.apply_with(item.clone(), &warn).expect_err(value);
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(key));
            assert!(book.batch_with([item.clone()], &warn).is_err());
            let batch = book
                .batch_with([item.clone()], &warn.mode(BatchMode::BestEffort))
                .unwrap();
            assert!(
                matches!(&batch.value()[0],litchi_ops::ItemResult::Failed(e) if e.code()==Code::InvalidValue)
            );
            assert_eq!(batch.file().to_bytes().unwrap(), GROUPS);
        }
    }
    for other in ["arrayformula", "formula", "value", "clear", "merge"] {
        for fields in [
            [("arrayformula", "A1"), (other, "true")],
            [(other, "true"), ("arrayformula", "A1")],
        ] {
            assert!(book.set("/Sheet1/C4:C7", Props::from_wire(fields)).is_err());
        }
    }
}

/// Excel refuses to open a worksheet whose cache of formula cells (`EntExU2`)
/// lists a cell among the results of a what-if table.
#[test]
fn a_what_if_table_never_covers_a_cell_in_the_formula_cache() {
    // One cached entry of Sheet1. Its cell is H6: row index 5, column index 7.
    let listed = [2, 0, 5, 0, 1, 0, 9, 9, 7, 0, 0, 0];
    let lists_h6 = |bytes: &[u8]| bytes.windows(listed.len()).any(|w| w == listed);
    let book = open_owner(GROUPS, false);
    assert!(lists_h6(GROUPS));

    let mut over = BatchItem::new("set");
    over.path = Some("/Sheet1/H6:H7".into());
    over.props = Some(Props::new().with(Key::wire("formula"), "TABLE(,A20)"));
    // Two new columns move this table from F5:F6 onto H6.
    let mut beside = over.clone();
    beside.path = Some("/Sheet1/F5:F6".into());
    let mut column = BatchItem::new("add");
    column.parent = Some("/Sheet1".into());
    column.kind = Some("column".into());
    column.props = Some(Props::new().with(Key::wire("name"), "A"));

    for items in [vec![over], vec![beside, column.clone(), column]] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = book.batch(items.clone(), mode).unwrap();
            assert!(!lists_h6(&changed.file().to_bytes().unwrap()));
            let undone = changed.patch().inverse().apply(changed.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), GROUPS);
        }
    }
}

#[test]
fn a_cache_collision_cannot_move_to_another_table() {
    let book = open_owner(GROUPS, true);
    let low = assign("H6:H7", "formula", "TABLE(,A20)");
    let high = assign("H32774:H32775", "formula", "TABLE(,A20)");
    for items in [[low.clone(), high.clone()], [high, low]] {
        let step = book.batch(items, BatchMode::Atomic).unwrap();
        let changed = step.file().to_bytes().unwrap();
        for upper in [0, 128] {
            let entry = [2, 0, 5, upper, 1, 0, 9, 9, 7, 0, 0, 0];
            assert!(!changed.windows(entry.len()).any(|w| w == entry));
        }
        assert_eq!(
            step.patch()
                .inverse()
                .apply(step.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            GROUPS
        );
    }
}

#[test]
fn replacing_the_shared_anchor_retargets_every_surviving_pointer() {
    for eager in [true, false] {
        let book = open_owner(SHARED, eager);
        for (range, peer) in [("B2", "B3"), ("B2:B4", "B5"), ("A12:C12", "D12")] {
            let mut item = assign(range, "arrayformula", "A1");
            item.path = Some(format!("/sheet[1]/{range}").into());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let step = book.batch([item.clone()], mode).unwrap();
                let bytes = step.file().to_bytes().unwrap();
                let saved = open_owner(&bytes, eager);
                let at = format!("/sheet[1]/{}", range.split(':').next().unwrap());
                assert_eq!(property(&saved, &at, "arrayref").as_deref(), Some(range));
                for cell in [peer, if peer == "D12" { "H12" } else { "B8" }] {
                    let path = format!("/sheet[1]/{cell}");
                    for key in ["formula", "cachedValue"] {
                        let expected = property(&book, &path, key).unwrap();
                        assert_eq!(property(&saved, &path, key), Some(expected), "{path}");
                    }
                }
                assert_eq!(
                    step.patch()
                        .inverse()
                        .apply(step.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    SHARED
                );
            }
        }
    }
}

#[test]
fn shifts_name_the_group_they_would_split() {
    use litchi_ops::{NewNode, Placement};
    let book = open_owner(GROUPS, false);
    for (axis, index, label) in [("row", 4, "J4:J7"), ("column", 13, "M4:P7")] {
        let err = book
            .add(
                "/Sheet1",
                NewNode::wire(axis).at(Placement::Position(litchi_core::Position::new(index))),
            )
            .unwrap_err();
        assert!(err.message().contains(label), "{err}");
    }
    let array = create(FileFormat::Xls)
        .unwrap()
        .apply(assign("C4:D7", "arrayformula", "A4:B7*2"))
        .unwrap();
    for path in ["/Sheet1/row[5]", "/Sheet1/col[D]"] {
        let err = array.file().remove(path).unwrap_err();
        assert!(err.message().contains("C4:D7"), "{err}");
    }
}

#[test]
fn array_results_fit_the_regenerated_dimensions() {
    let path = "poi/test-data/spreadsheet/SimpleWithColours.xls";
    let bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .unwrap();
    let book = open_owner(&bytes, false);
    let target = "/sheet[1]/A1";
    let step = book
        .edit(|tx| tx.set(target, props! {Key::wire("arrayformula")=>"B2+1"}))
        .unwrap();
    let saved = open_owner(&step.file().to_bytes().unwrap(), true);
    assert_eq!(property(&saved, target, "formula").as_deref(), Some("B2+1"));
    assert_eq!(
        step.patch()
            .inverse()
            .apply(step.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn a_formula_group_cannot_be_published_with_the_older_export_layout() {
    use litchi_ops::batch::{Options, Unsupported};
    let bytes = include_bytes!("../../../../test-data/govdocs1/xls/510875.xls");
    let book = open_owner(bytes, false);
    let path = "/sheet[1]/B2";
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [("ArRayFormula", "A2+1"), ("FoRmuLa", "TABLE(,D5)")] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, value)]));
        let error = book
            .apply(item.clone())
            .expect_err("Excel rejects this export after a formula group write");
        assert_eq!(error.property_wire(), Some(key));
        let format = ("alignment.wrapText", "true");
        for pairs in [[(key, value), format], [format, (key, value)]] {
            item.props = Some(Props::from_wire(pairs));
            let error = book
                .apply(item.clone())
                .expect_err("Excel rejects this export after a formula group write");
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            assert!(error.message().contains("Excel"));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = book.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                let litchi_ops::ItemResult::Applied(applied) = &batch.value()[0] else {
                    panic!("expected the format to be applied");
                };
                assert_eq!(applied.warnings[0].property_wire(), Some(key));
                assert_eq!(
                    property(batch.file(), path, format.0).as_deref(),
                    Some(format.1)
                );
            }
        }
    }
}

#[test]
fn a_constant_array_retains_its_formula_on_read_and_replay() {
    let source = create(FileFormat::Xls).unwrap();
    let step = source
        .apply(assign("B2:C3", "arrayformula", "{1,2;3,4}*A1"))
        .unwrap();
    let book = open_owner(&step.file().to_bytes().unwrap(), false);
    assert_eq!(
        property(&book, "/Sheet1/C3", "formula").as_deref(),
        Some("{1,2;3,4}*A1")
    );
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = source.batch(dump.items(), mode).unwrap();
        assert_eq!(
            property(replay.file(), "/Sheet1/B2", "formula"),
            property(&book, "/Sheet1/C3", "formula")
        );
    }
}
