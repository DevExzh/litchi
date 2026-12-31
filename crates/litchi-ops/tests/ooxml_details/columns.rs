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

fn compare_cells(source: &super::File, replay: &super::File) {
    for node in source.query("cell").unwrap() {
        let path = node.unwrap().positional_path().to_string();
        for key in ["display", "numberformat"] {
            assert_eq!(
                prop(replay, &path, key),
                prop(source, &path, key),
                "{path} {key}"
            );
        }
    }
}

#[test]
fn general_overrides_column_defaults_in_a_replayed_table() {
    let file = create(FileFormat::Xlsx).unwrap()
        .set("/Sheet1/B:C", props! {Key::wire("width")=>12,Key::wire("numberformat")=>"0.0%"}).unwrap()
        .set("/Sheet1/B2",props!{Key::wire("value")=>28,Key::wire("numberformat")=>"General"}).unwrap()
        .set("/Sheet1/C2",props!{Key::wire("value")=>5,Key::wire("numberformat")=>"General",Key::wire("bold")=>true}).unwrap()
        .set("/Sheet1/B3",props!{Key::wire("formula")=>"B2+C2",Key::wire("numberformat")=>"General"}).unwrap()
        .set("/Sheet1/C3",props!{Key::wire("value")=>0.4}).unwrap()
        .set("/Sheet1/D3",props!{Key::wire("value")=>1}).unwrap()
        .add("/Sheet1",NewNode::wire("table")
            .prop(Key::wire("name"), "Sales")
            .prop(Key::wire("ref"), "B1:C3")
            .prop(Key::wire("columns"), "Amount,Rate"))
        .unwrap().file;
    let file = file
        .set(
            "/Sheet1/B1:C1",
            props! {Key::wire("numberformat")=>"General"},
        )
        .unwrap();
    // The row's own percentage style must not override a stored cell.
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(sheet.blob())
        .unwrap()
        .replace(r#"<row r="2""#, r#"<row r="2" s="1" customFormat="1""#);
    assert!(xml.contains("customFormat"));
    sheet.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    let dump = file.dump().unwrap();
    for mode in MODES {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        compare_cells(&file, replay.file());
        assert_eq!(
            prop(replay.file(), "/Sheet1/col[B]", "numberformat").as_deref(),
            Some("0.0%")
        );
        assert_eq!(
            prop(replay.file(), "/Sheet1/C2", "font.bold").as_deref(),
            Some("true")
        );
    }
    for item in dump.items() {
        if let Some(
            path @ ("/sheet[1]/B1" | "/sheet[1]/C1" | "/sheet[1]/B2" | "/sheet[1]/C2"
            | "/sheet[1]/B3" | "/sheet[1]/D3"),
        ) = item.path.as_deref()
        {
            let code = item
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("numberformat"))
                .and_then(|v| v.as_text());
            assert_eq!(
                code,
                (!path.ends_with("/D3")).then_some("General"),
                "{path}"
            );
        }
    }
}

fn wide_sheet(formatted: bool) -> super::File {
    use std::fmt::Write as _;
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            props! {Key::wire("value")=>1, Key::wire("numberformat")=>"0.00%"},
        )
        .unwrap()
        .set(
            "/Sheet1/B1",
            props! {Key::wire("value")=>2, Key::wire("numberformat")=>"0.00"},
        )
        .unwrap()
        .set("/Sheet1/row[1]", props! {Key::wire("height")=>23})
        .unwrap();
    let mut columns = String::from("<cols>");
    for i in 1..=1800 {
        let style = if formatted { 1 + i % 2 } else { 0 };
        write!(
            columns,
            r#"<col min="{i}" max="{i}" width="14" customWidth="1" style="{style}"/>"#
        )
        .unwrap();
    }
    columns.push_str("</cols><sheetData>");
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&source.to_bytes().unwrap(), Default::default())
            .unwrap();
    let sheet = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let body = std::str::from_utf8(sheet.blob())
        .unwrap()
        .replace("<sheetData>", &columns);
    sheet.set_blob(body.into_bytes());
    litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap()
}

#[test]
fn column_formats_do_not_displace_widths_heights_or_cell_formats() {
    let plain = wide_sheet(false).dump().unwrap();
    let source = wide_sheet(true);
    let dump = source.dump().unwrap();
    let widths = |items: &[super::BatchItem<'_>]| {
        items
            .iter()
            .filter(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("width")).is_some())
            })
            .map(|i| i.path.as_deref().unwrap().to_owned())
            .collect::<Vec<_>>()
    };
    let expected = widths(plain.items());
    assert_eq!(expected.len(), 1);
    assert_eq!(widths(dump.items()).len(), expected.len());
    assert_eq!(widths(dump.items()), expected);
    assert!(dump.warnings().iter().any(|w| {
        w.message()
            .contains("column number formats at the replay limit")
    }));
    for mode in MODES {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        compare_cells(&source, replay.file());
        assert_eq!(
            prop(replay.file(), "/Sheet1/row[1]", "height"),
            prop(&source, "/Sheet1/row[1]", "height")
        );
        for column in source.query("column").unwrap() {
            let path = column.unwrap().positional_path().to_string();
            assert_eq!(
                prop(replay.file(), &path, "width"),
                prop(&source, &path, "width"),
                "{path}"
            );
        }
    }
}

#[test]
fn column_default_and_general_overrides_are_omitted_together() {
    use std::fmt::Write as _;
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/col[B]",
            props! { Key::wire("width")=>12, Key::wire("numberformat")=>"0.0%" },
        )
        .unwrap();
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&source.to_bytes().unwrap(), Default::default())
            .unwrap();
    let sheet = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    // One run of values fits. Separate style assignments exceed history.
    let mut data = String::from("<sheetData>");
    for row in 1..=2400 {
        write!(
            data,
            r#"<row r="{row}"><c r="B{row}"><v>{row}</v></c></row>"#
        )
        .unwrap();
    }
    data.push_str("</sheetData>");
    let xml = std::str::from_utf8(sheet.blob())
        .unwrap()
        .replace("<sheetData/>", &data);
    sheet.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("column number formats"))
    );
    assert!(
        dump.items()
            .iter()
            .filter_map(|i| i.props.as_ref())
            .all(|p| p.get(Key::wire("numberformat")).is_none())
    );
    for mode in MODES {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            prop(replay.file(), "/Sheet1/col[B]", "width"),
            prop(&file, "/Sheet1/col[B]", "width")
        );
        compare_cells(&file, replay.file());
    }
}

#[test]
fn a_full_width_layout_can_keep_the_default_and_general_together() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/45540_classic_Header.xlsx")
            .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    let code = |path: &str| {
        dump.items()
            .iter()
            .find(|item| item.path.as_deref() == Some(path))
            .and_then(|item| item.props.as_ref())
            .and_then(|props| props.get(Key::wire("numberformat")))
            .and_then(|v| v.as_text())
    };
    assert_eq!(code("/sheet[1]/col[B]"), Some("0.0%"));
    assert_eq!(code("/sheet[1]/B36"), Some("General"));
    // The second sheet stores a number format at the standard width.
    let column = "/sheet[2]/col[B]";
    assert_eq!(prop(&file, column, "width"), None);
    assert_eq!(code(column), Some("0%"));
    for mode in MODES {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            prop(replay.file(), column, "numberformat").as_deref(),
            Some("0%")
        );
    }
    assert_eq!(code("/sheet[2]/B6"), Some("0%"));
}

#[cfg(feature = "eval")]
#[test]
fn an_array_written_after_its_cells_keeps_general() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value")=>3})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value")=>5})
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap()
        .set(
            "/Sheet1/C1",
            props! {Key::wire("value")=>0.5,Key::wire("numberformat")=>"0.0%"},
        )
        .unwrap();
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(sheet.blob()).unwrap().replace(
        "<sheetData>",
        r#"<cols><col min="2" max="2" width="14" style="1"/></cols><sheetData>"#,
    );
    sheet.set_blob(xml.into_bytes());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    assert_eq!(
        prop(&file, "/Sheet1/col[B]", "numberformat").as_deref(),
        Some("0.0%")
    );
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("preserve array results"))
    );
    for mode in MODES {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            prop(replay.file(), "/Sheet1/B1", "arrayref").as_deref(),
            Some("B1:B2")
        );
        compare_cells(&file, replay.file());
    }
}
