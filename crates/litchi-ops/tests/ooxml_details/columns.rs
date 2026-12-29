//! Number formats on the column and its cells.
use super::{FileFormat, Key, MODES, NewNode, create, prop, props, round_trip, set, unchanged};

#[test]
fn a_column_formats_existing_and_later_values_without_replacing_cell_styles() {
    let mut file = create(FileFormat::Xlsx).unwrap();
    for path in ["/Sheet1/B1", "/Sheet1/C1"] {
        file = file.set(path, props! {Key::wire("value")=>0.5}).unwrap();
    }
    for path in ["/Sheet1/B2", "/Sheet1/C2"] {
        file = file
            .set(
                path,
                props! {Key::wire("value")=>7,Key::wire("bold")=>true,Key::wire("fill")=>"#AABBCC"},
            )
            .unwrap();
    }
    let file = file
        .set(
            "/Sheet1/B3",
            props! {Key::wire("value")=>7,Key::wire("numberformat")=>"0.0%"},
        )
        .unwrap();
    let col = "/Sheet1/col[B]";
    let assign = set(col, &[("numberformat", "0.00"), ("width", "12")]);
    let edit = file.apply(&assign).unwrap();
    let after = edit.file();
    assert_eq!(
        prop(after, "/Sheet1/B1", "display").as_deref(),
        Some("0.50")
    );
    for key in ["font.bold", "fill"] {
        assert_eq!(
            prop(after, "/Sheet1/B2", key),
            prop(&file, "/Sheet1/B2", key)
        );
    }
    assert_eq!(prop(after, "/Sheet1/C2", "numberformat"), None);
    assert_eq!(
        prop(after, "/Sheet1/B3", "numberformat").as_deref(),
        Some("0.0%")
    );
    unchanged(after, &assign);
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(after)
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let file = after
        .set("/Sheet1/B9", props! {Key::wire("value")=>7})
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B10")
                .prop(Key::wire("value"), 9),
        )
        .unwrap()
        .file;
    for path in ["/Sheet1/B2", "/Sheet1/B9", "/Sheet1/B10"] {
        assert_eq!(
            prop(&file, path, "numberformat").as_deref(),
            Some("0.00"),
            "{path}"
        );
    }
    round_trip(&file, "/Sheet1/B9", "display", "7.00");
    let mut items = file.dump().unwrap().into_items();
    let layout = items
        .iter()
        .position(|item| item.path.as_deref() == Some("/sheet[1]/col[B]"))
        .unwrap();
    items[1..=layout].rotate_right(1);
    for mode in MODES {
        let replayed = create(FileFormat::Xlsx)
            .unwrap()
            .batch(&items, mode)
            .unwrap()
            .into_file();
        for key in ["font.bold", "fill", "numberformat"] {
            assert_eq!(
                prop(&replayed, "/Sheet1/B2", key),
                prop(&file, "/Sheet1/B2", key)
            );
        }
        assert_eq!(
            prop(&replayed, "/Sheet1/B3", "numberformat").as_deref(),
            Some("0.0%")
        );
        let updated = file
            .batch(
                &[
                    set(col, &[("numfmt", "0.000")]),
                    set("/Sheet1/B11", &[("value", "9")]),
                    set("/Sheet1/B12", &[("value", "8")]),
                    assign.clone(),
                ],
                mode,
            )
            .unwrap()
            .into_file();
        for at in [
            "/Sheet1/B1",
            "/Sheet1/B2",
            "/Sheet1/B9",
            "/Sheet1/B11",
            "/Sheet1/B12",
        ] {
            assert_eq!(
                prop(&updated, at, "numberformat").as_deref(),
                Some("0.00"),
                "{at}"
            );
        }
        assert_eq!(
            prop(&updated, "/Sheet1/B3", "numberformat").as_deref(),
            Some("0.0%")
        );
    }
    for reset in [
        litchi_ops::PropValue::from("General"),
        litchi_ops::PropValue::Null,
    ] {
        let cleared = file
            .set(col, props! {Key::wire("numberformat")=>reset})
            .unwrap();
        for at in ["/Sheet1/B1", "/Sheet1/B2", "/Sheet1/B9", "/Sheet1/B10"] {
            assert_eq!(prop(&cleared, at, "numberformat"), None, "{at}");
        }
        assert_eq!(
            prop(&cleared, "/Sheet1/B3", "numberformat").as_deref(),
            Some("0.0%")
        );
    }
}

#[test]
fn a_new_value_uses_its_row_number_format_before_the_column_default() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            props! {Key::wire("value")=>1,Key::wire("numberformat")=>"0.0%"},
        )
        .unwrap()
        .set(
            "/Sheet1/col[B]",
            props! {Key::wire("width")=>12,Key::wire("numberformat")=>"0.000"},
        )
        .unwrap();
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("<row r=\"1\"", r#"<row r="1" s="1" customFormat="1""#);
    part.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap())
        .unwrap()
        .set(
            "/Sheet1/B1",
            props! {Key::wire("value")=>2,Key::wire("italic")=>true},
        )
        .unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/B1", "numberformat").as_deref(),
        Some("0.0%")
    );
    assert_eq!(
        prop(&file, "/Sheet1/B1", "font.italic").as_deref(),
        Some("true")
    );
}

#[test]
fn declared_general_is_also_an_unformatted_column() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/col[B]",
            props! {Key::wire("width")=>12,Key::wire("numberformat")=>"0.00000"},
        )
        .unwrap();
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/styles.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("0.00000", "General");
    assert!(xml.contains("General"));
    part.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    assert_eq!(prop(&file, "/Sheet1/col[B]", "numberformat"), None);
}

#[test]
fn a_styled_blank_keeps_general_when_a_value_is_written() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/B:C",
            props! {Key::wire("width")=>12, Key::wire("numberformat")=>"0.00%"},
        )
        .unwrap()
        .set("/Sheet1/B1", props! {Key::wire("bold")=>true})
        .unwrap()
        .set("/Sheet1/B2", props! {Key::wire("bold")=>true})
        .unwrap();
    assert_eq!(prop(&file, "/Sheet1/B1", "numberformat"), None);
    for mode in MODES {
        let changed = file
            .batch(
                &[
                    set("/Sheet1/B1:C1", &[("value", "5")]),
                    set("/Sheet1/B2", &[("formula", "B1*2")]),
                ],
                mode,
            )
            .unwrap();
        let after = changed.file();
        assert_eq!(
            prop(after, "/Sheet1/C1", "numberformat").as_deref(),
            Some("0.00%")
        );
        for path in ["/Sheet1/B1", "/Sheet1/B2"] {
            assert_eq!(prop(after, path, "font.bold").as_deref(), Some("true"));
            assert_eq!(prop(after, path, "numberformat"), None);
        }
    }
}
