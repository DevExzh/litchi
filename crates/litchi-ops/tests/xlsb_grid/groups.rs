//! Row and column edits around shared formulas and fixed output blocks.

use super::*;
use litchi_xlsb::raw::{Limits, Records, kind};

const OWNERS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");

fn records(file: &File, kind: litchi_xlsb::raw::Kind) -> Vec<Vec<u8>> {
    let data = file.to_bytes().unwrap();
    let opc = litchi_opc::OpcPackage::from_bytes(&data, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    Records::new(opc.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
        .map(Result::unwrap)
        .filter(|r| r.kind() == kind)
        .map(|r| r.payload().to_vec())
        .collect()
}

#[test]
fn cutting_a_shared_range_shifts_each_members_original_references() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(1, 2, 0.);
    sheet.set_cell(5, 3, 0.);
    sheet.set_shared_formula(1, 2, 5, 3, "A2+$A$1").unwrap();
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let bytes = book.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let items = [
        add("row", Some(3), Props::new()),
        add("column", Some(3), Props::new()),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(items.clone(), mode).unwrap();
        let changed = result.file();
        for (at, expected) in [
            ("C3", "(A3+$A$1)"),
            ("E5", "(B5+$A$1)"),
            ("E7", "(B7+$A$1)"),
        ] {
            assert_eq!(
                read(changed, &format!("/Sheet1/{at}"), "formula").as_deref(),
                Some(expected)
            );
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(changed)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let later = file.apply(add("row", Some(10), Props::new())).unwrap();
    assert_eq!(
        records(later.file(), kind::SHR_FMLA),
        records(&file, kind::SHR_FMLA)
    );
    #[cfg(feature = "eval")]
    {
        // Removing a line below the group changes a separate formula.
        // A relative template must not be mistaken for its dependent.
        let below = file
            .set("/Sheet1/G10", props! {Key::wire("formula")=>"ROW()"})
            .unwrap();
        let shifted = below.remove("/Sheet1/row[8]").unwrap();
        assert_eq!(text(&shifted, "/Sheet1/G9").as_deref(), Some("9"));
        for path in ["/Sheet1/C2", "/Sheet1/D6"] {
            assert_eq!(read(&shifted, path, "cachedValue").as_deref(), Some("0"));
        }
    }
    let changed = file.remove("/Sheet1/col[B]").unwrap();
    assert_eq!(
        read(&changed, "/Sheet1/B4", "formula").as_deref(),
        Some("(A4+$A$1)")
    );
    assert_eq!(
        read(&changed, "/Sheet1/C4", "formula").as_deref(),
        Some("(#REF!+$A$1)")
    );
}

#[test]
fn excel_tables_move_with_both_inputs_and_their_headings() {
    let file = litchi_ops::open_bytes(OWNERS.to_vec()).unwrap();
    let items = [
        add("row", Some(0), Props::new()),
        add("column", Some(6), Props::new()),
        add("row", Some(20), Props::new()),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(items.clone(), mode).unwrap();
        let after = result.file();
        assert_eq!(text(after, "/Sheet1/D22").as_deref(), Some("44"));
        assert_eq!(
            read(after, "/Sheet1/C5", "formula").as_deref(),
            Some("(A5:A8*B5:B8)")
        );
        assert_eq!(text(after, "/Sheet1/K5").as_deref(), Some("7"));
        assert_eq!(text(after, "/Sheet1/N5").as_deref(), Some("15"));
        let mut expected = records(&file, kind::TABLE);
        for table in &mut expected {
            let end = if table[32] & 2 == 0 { 24 } else { 32 };
            for n in table[..end].chunks_exact_mut(4) {
                n[0] += 1;
            }
        }
        assert_eq!(records(after, kind::TABLE), expected);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            OWNERS
        );
    }
    for at in [9, 12, 14] {
        let err = file
            .apply(add("column", Some(at), Props::new()))
            .unwrap_err();
        assert!(err.message().contains("what-if table"), "{err}");
    }
    let err = file.remove("/Sheet1/col[H]").unwrap_err();
    assert!(err.message().contains("input"), "{err}");
}

#[test]
fn what_if_inputs_require_exact_outputs_and_keep_the_table() {
    let file = litchi_ops::open_bytes(OWNERS.to_vec()).unwrap();
    let old = records(&file, kind::TABLE);
    for (i, path, before, after) in [
        (0, "/Sheet1/J4:J7", "=TABLE(,$H$4)", "TABLE(,H5)"),
        (1, "/Sheet1/M4:P7", "TABLE(H5,H4)", "table(H4, H5)"),
    ] {
        let set = |file: &File, formula: &str| {
            file.set(path, props! {Key::wire("formula")=>formula})
                .unwrap()
        };
        assert_eq!(set(&file, before).to_bytes().unwrap(), OWNERS);
        let changed = set(&file, after);
        let new = records(&changed, kind::TABLE);
        let mut expected = old.clone();
        expected[i][16] = if i == 0 { 4 } else { 3 };
        if i == 1 {
            expected[i][24] = 4;
        }
        assert_eq!(new, expected);
        assert_eq!(
            changed.to_bytes().unwrap(),
            set(&changed, after).to_bytes().unwrap()
        );
        assert_eq!(records(&set(&changed, before), kind::TABLE), old);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let items = [after, before].map(|formula| {
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props =
                    Some(Props::from_props(props! {Key::wire("formula")=>formula}).unwrap());
                item
            });
            let result = file.batch(items, mode).unwrap();
            assert!(
                result
                    .value()
                    .iter()
                    .all(|item| matches!(item,ItemResult::Applied(a) if a.changed))
            );
            assert_eq!(records(result.file(), kind::TABLE), old);
            let undo = result.patch().inverse().apply(result.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), OWNERS);
        }
    }
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (path, value) in [
        ("/Sheet1/J4", "TABLE(,H5)"),
        ("/Sheet1/J4:J7", "TABLE(H5,)"),
        ("/Sheet1/J4:J7", "TABLE(,I4)"),
        ("/Sheet1/J4:J7", "TABLE(,J7)"),
        ("/Sheet1/M4:P7", "TABLE(,H4)"),
        ("/Sheet1/H4", "TABLE(,H4)"),
    ] {
        for pairs in [
            props! {Key::wire("FoRmUlA")=>value, Key::wire("bold")=>true},
            props! {Key::wire("bold")=>true, Key::wire("FoRmUlA")=>value},
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_props(pairs).unwrap());
            let result = file.apply_with(item.clone(), &warn).unwrap();
            assert_eq!(result.value().warnings[0].property_wire(), Some("FoRmUlA"));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                assert_eq!(records(batch.file(), kind::TABLE), old);
                assert_eq!(
                    read(batch.file(), path.split(':').next().unwrap(), "font.bold").as_deref(),
                    Some("true")
                );
                assert!(
                    matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("FoRmUlA"))
                );
            }
        }
    }
    for value in ["TABLE(,XFE1)", "TABLE(,)", "TABLE(2,H5)"] {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/J4:J7".into());
        item.props = Some(
            Props::from_props(props! {Key::wire("FoRmUlA")=>value,Key::wire("bold")=>true})
                .unwrap(),
        );
        let err = file.apply_with(item.clone(), &warn).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("FoRmUlA"));
        let batch = file
            .batch_with([item], &warn.mode(BatchMode::BestEffort))
            .unwrap();
        assert!(matches!(&batch.value()[0],ItemResult::Failed(e) if e.code()==Code::InvalidValue));
        assert_eq!(batch.file().to_bytes().unwrap(), OWNERS);
    }
}

#[test]
fn removing_a_cell_preserves_a_different_row_with_a_reserved_record() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    use litchi_xlsb::raw::Kind;
    let mut package = OpcPackage::from_bytes(OWNERS, Default::default()).unwrap();
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let part = package.get_part_mut(&uri).unwrap();
    let mut data = part.blob().to_vec();
    let at = Records::new(&data, Limits::DEFAULT)
        .map(Result::unwrap)
        .find(|r| r.kind() == kind::END_SHEET_DATA)
        .unwrap()
        .offset();
    data.splice(at..at, [12, 4, 0, 0, 0, 0]);
    part.set_blob(data);
    let file = litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap()).unwrap();
    let removed = file.remove("/Sheet1/D5").unwrap();
    assert_eq!(records(&removed, Kind::new(12).unwrap()), [vec![0; 4]]);
    assert_eq!(text(&removed, "/Sheet1/D5").as_deref(), Some("(empty)"));
    let err = file.remove("/Sheet1/D102:D103").unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("reserved cell record"), "{err}");
}

#[test]
fn edits_inside_a_hole_in_a_shared_range_use_the_stored_cell() {
    let file = litchi_ops::open_bytes(OWNERS.to_vec()).unwrap();
    let rich = file
        .set(
            "/Sheet1/D6",
            props! {Key::wire("runs")=>r#"[{"text":"a","bold":true},{"text":"b"}]"#},
        )
        .unwrap();
    let run = "/Sheet1/D6/run[1]";
    let changed = rich.set(run, props! {Key::wire("italic")=>true}).unwrap();
    assert_eq!(read(&changed, run, "italic").as_deref(), Some("true"));
    assert_eq!(
        records(&changed, kind::SHR_FMLA),
        records(&file, kind::SHR_FMLA)
    );
}

#[test]
fn a_known_cell_can_be_overwritten_beside_a_reserved_record() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    let mut package = OpcPackage::from_bytes(OWNERS, Default::default()).unwrap();
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let part = package.get_part_mut(&uri).unwrap();
    let mut data = part.blob().to_vec();
    let at = Records::new(&data, Limits::DEFAULT)
        .map(Result::unwrap)
        .filter(|r| r.kind() == kind::ROW_HDR)
        .nth(4)
        .unwrap()
        .offset();
    data.splice(at..at, [12, 4, 0, 0, 0, 0]);
    part.set_blob(data);
    // Inserting bytes ahead of other rows invalidates the optional index.
    let index = part.rels_mut().remove("rId1").unwrap();
    package.remove_part(&index.target_partname().unwrap());
    let file = litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap()).unwrap();
    let changed = file
        .set("/Sheet1/B4", props! {Key::wire("value")=>42})
        .unwrap();
    assert_eq!(text(&changed, "/Sheet1/B4").as_deref(), Some("42"));
    assert_eq!(
        records(&changed, litchi_xlsb::raw::Kind::new(12).unwrap()),
        [vec![0; 4]]
    );
    assert_eq!(
        records(&changed, kind::ROW_HDR),
        records(&file, kind::ROW_HDR)
    );
    // A whole row moves intact. Edits to its right preserve its original
    // spans, including columns whose cell records are not understood.
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Sheet1/col[Q]".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = changed
            .batch(
                [
                    add("row", Some(1), Props::new()),
                    add("column", Some(16), Props::new()),
                    remove.clone(),
                ],
                mode,
            )
            .unwrap();
        let after = result.file();
        assert_eq!(text(after, "/Sheet1/B5").as_deref(), Some("42"));
        assert_eq!(
            records(after, litchi_xlsb::raw::Kind::new(12).unwrap()),
            [vec![0; 4]]
        );
        assert_eq!(
            &records(after, kind::ROW_HDR)[4][4..],
            &records(&changed, kind::ROW_HDR)[3][4..]
        );
        let undo = result.patch().inverse().apply(after).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), changed.to_bytes().unwrap());
    }
    assert!(changed.apply(add("column", Some(0), Props::new())).is_err());
    for props in [
        props! {Key::wire("NaMe")=>"A", Key::wire("hidden")=>true},
        props! {Key::wire("hidden")=>true, Key::wire("NaMe")=>"A"},
    ] {
        let item = add("column", None, props);
        let warn = Options::new().unsupported(Unsupported::Warn);
        let result = changed.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some("NaMe"));
        assert_eq!(
            read(result.file(), "/Sheet1/col[Q]", "hidden").as_deref(),
            Some("true")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = changed
                .batch_with([item.clone()], &warn.mode(mode))
                .unwrap();
            assert!(
                matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("NaMe"))
            );
            assert_eq!(
                batch.file().to_bytes().unwrap(),
                result.file().to_bytes().unwrap()
            );
        }
    }
    assert!(changed.remove("/Sheet1/B4").is_err());
    assert!(
        changed
            .set("/Sheet1/AAA4", props! {Key::wire("value")=>1})
            .is_err()
    );
}

#[test]
fn a_relative_shared_definition_moves_with_its_members_and_inputs() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_shared_formula(2, 2, 5, 2, "A3+1").unwrap();
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let bytes = book.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let mut expected = records(&file, kind::SHR_FMLA);
    expected[0][0] += 1;
    expected[0][4] += 1;
    expected[0][8] += 1;
    expected[0][12] += 1;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch(
                [
                    add("row", Some(0), Props::new()),
                    add("column", Some(0), Props::new()),
                ],
                mode,
            )
            .unwrap();
        let after = result.file();
        assert_eq!(records(after, kind::SHR_FMLA), expected);
        for n in 4..=7 {
            assert_eq!(
                read(after, &format!("/Sheet1/D{n}"), "formula").unwrap(),
                format!("(B{n}+1)")
            );
        }
        let back = after
            .remove("/Sheet1/row[1]")
            .unwrap()
            .remove("/Sheet1/col[A]")
            .unwrap();
        assert_eq!(
            records(&back, kind::SHR_FMLA),
            records(&file, kind::SHR_FMLA)
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn deleting_an_array_input_discards_every_result_and_its_readers() {
    let file = litchi_ops::open_bytes(OWNERS.to_vec())
        .unwrap()
        .set("/Sheet1/F6", props! {Key::wire("formula")=>"C7+1"})
        .unwrap();
    let before = file.to_bytes().unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Sheet1/col[A]".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch([remove.clone()], mode).unwrap();
        let after = result.file();
        for n in 4..=7 {
            let path = format!("/Sheet1/B{n}");
            assert_eq!(read(after, &path, "arrayref").as_deref(), Some("B4:B7"));
            assert!(read(after, &path, "formula").unwrap().contains("#REF!"));
            assert_eq!(read(after, &path, "cachedValue"), None);
        }
        assert_eq!(read(after, "/Sheet1/E6", "cachedValue"), None);
        assert_eq!(read(after, "/Sheet2/D4", "cachedValue"), None);
        assert_eq!(text(after, "/Sheet1/C5").as_deref(), Some("10"));
        let mut shared = records(&file, kind::SHR_FMLA);
        for definition in &mut shared {
            definition[8] -= 1;
            definition[12] -= 1;
        }
        assert_eq!(records(after, kind::SHR_FMLA), shared);
        assert_eq!(text(after, "/Sheet1/C103").as_deref(), Some("206"));
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn a_cell_added_after_the_layout_block_of_the_next_row_stays_in_its_row() {
    let file = litchi_ops::open_bytes(OWNERS.to_vec())
        .unwrap()
        .set("/Sheet1/F50", props! {Key::wire("value")=>5})
        .unwrap();
    let removed = file.remove("/Sheet1/row[51]").unwrap();
    assert_eq!(text(&removed, "/Sheet1/F50").as_deref(), Some("5"));
    assert_eq!(text(&removed, "/Sheet1/F51").as_deref(), Some("(empty)"));
    for (row, index, expected) in [(50, 59, 60), (51, 59, 50)] {
        let mut item = BatchItem::new("move");
        item.path = Some(format!("/Sheet1/row[{row}]").into());
        item.index = Some(index);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch([item.clone()], mode).unwrap();
            for n in [49, 50, 51, 60, 61] {
                let value = text(result.file(), &format!("/Sheet1/F{n}"));
                let want = if n == expected { "5" } else { "(empty)" };
                assert_eq!(value.as_deref(), Some(want), "row {row} F{n}");
            }
        }
    }
}

#[test]
fn a_result_that_reads_a_reserved_cell_is_left_to_excel() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    let mut package = OpcPackage::from_bytes(OWNERS, Default::default()).unwrap();
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let part = package.get_part_mut(&uri).unwrap();
    let mut data = part.blob().to_vec();
    let at = Records::new(&data, Limits::DEFAULT)
        .map(Result::unwrap)
        .filter(|r| r.kind() == kind::ROW_HDR)
        .nth(50)
        .unwrap()
        .offset();
    // A cell record without a column stands to the right of the cell
    // before it, here in E50. It contains the number 7.
    let mut cell = vec![16, 12, 0, 0, 0, 0];
    cell.extend(7f64.to_le_bytes());
    data.splice(at..at, cell);
    part.set_blob(data);
    let index = part.rels_mut().remove("rId1").unwrap();
    package.remove_part(&index.target_partname().unwrap());
    let file = litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap())
        .unwrap()
        .set(
            "/Sheet1/F60",
            props! {Key::wire("formula")=>"SUM(D50:E50)+ROW()"},
        )
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch([add("row", Some(0), Props::new())], mode)
            .unwrap();
        assert_eq!(read(result.file(), "/Sheet1/F61", "cachedValue"), None);
        // Formulas that the edit does not affect keep their results.
        assert_eq!(text(result.file(), "/Sheet1/C5"), text(&file, "/Sheet1/C4"));
    }
}
