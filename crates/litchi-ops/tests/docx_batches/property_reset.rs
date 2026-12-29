//! Clearing explicit Word formatting across direct and command-channel writes.

use super::{
    BatchMode, Code, TABLE_PATH, XML, applied, bytes_with_xml, items, layout_value,
    main_document_xml,
};
use litchi_core::FileFormat;
use litchi_ops::{Key, NewNode, PropValue, Props};

const ROW: &str = "/body/tbl[1]/tr[1]";
const CELL: &str = "/body/tbl[1]/tr[1]/tc[1]";

#[test]
fn reset_removes_only_the_selected_override_and_undo_is_exact() {
    let created = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table").prop(Key::wire("data"), "A,B;C,D"),
        )
        .unwrap()
        .file;
    let real = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.docx")
            .to_vec(),
    )
    .unwrap();
    // The Word layout sample contains nested tables. Use an unmerged
    // grid for changes to merge topology.
    let grid = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/ooxml/docx/table-indent.docx").to_vec(),
    )
    .unwrap();
    for (file, merge_grid) in [(&created, &created), (&real, &grid)] {
        for (path, key, value) in [
            (TABLE_PATH, "style", "TableGrid"),
            (TABLE_PATH, "tblLook", "04A0"),
            (TABLE_PATH, "direction", "rtl"),
            (ROW, "height", "440dxa"),
            (ROW, "header", "true"),
            (ROW, "cantSplit", "true"),
            (ROW, "hidden", "true"),
            (ROW, "gridBefore", "0"),
            (ROW, "gridAfter", "0"),
            (ROW, "wBefore", "20dxa"),
            (ROW, "wAfter", "auto"),
            (ROW, "cellSpacing", "20"),
            (ROW, "cnfStyle", "101"),
            (CELL, "width", "420dxa"),
            (CELL, "cnfStyle", "011"),
            (CELL, "hmerge", "restart"),
            (CELL, "vmerge", "restart"),
        ] {
            let file = if matches!(key, "hmerge" | "vmerge") {
                merge_grid
            } else {
                file
            };
            let props = Props::from_wire([(key, value)]);
            let set = file
                .set(path, &props)
                .unwrap_or_else(|e| panic!("{path} {key}: {e}"));
            let before = set.to_bytes().unwrap();
            let clear = Props::new().with(Key::wire(key), PropValue::Null);
            let reset = set
                .set(path, &clear)
                .unwrap_or_else(|e| panic!("{path} {key}: {e}"));
            let bytes = reset.to_bytes().unwrap();
            assert_ne!(bytes, before, "{key}");
            let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
            assert_eq!(layout_value(&reopened, path, key), None, "{key}");
            assert_eq!(
                reopened.set(path, &clear).unwrap().to_bytes().unwrap(),
                bytes
            );
            let mut command = litchi_ops::BatchItem::new("set");
            command.path = Some(path.into());
            command.props = Some(clear);
            let mut restore = command.clone();
            restore.props = Some(props);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = set
                    .batch([&command, &restore, &command], mode)
                    .unwrap_or_else(|e| panic!("{path} {key}: {e}"));
                assert!(commit.value().iter().all(|r| applied(r).changed), "{key}");
                assert_eq!(layout_value(commit.file(), path, key), None);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    before
                );
            }
        }
    }
}

#[test]
fn absent_properties_and_neighbours_survive_reset() {
    let xml = XML.replace(
        "<w:sectPr/>",
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="400"/></w:tblGrid>
        <w:tr><w:trPr><w:tblHeader w:val="0"/></w:trPr><w:tc><w:p/></w:tc></w:tr>
        <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sectPr/>"#,
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let cmd = items(
        r#"[{"command":"set","path":"/body/tbl[1]/tr[1]","props":{"header":null,"height":null}}]"#,
    );
    let cleared = file.batch(&cmd, BatchMode::Atomic).unwrap().into_file();
    assert_eq!(
        main_document_xml(&cleared),
        xml.replace(r#"<w:tblHeader w:val="0"/>"#, "")
    );
    let dump = cleared.dump().unwrap();
    for item in dump.items() {
        if let Some(props) = &item.props {
            assert!(props.iter().all(|(_, v)| !v.is_null()));
        }
    }
    let copy = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(layout_value(copy.file(), ROW, "header"), None);
    assert_eq!(
        layout_value(copy.file(), "/body/tbl[1]/tr[2]", "header").as_deref(),
        Some("true")
    );
}

#[test]
fn a_reset_cannot_compete_with_an_assignment() {
    let file = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table").prop(Key::wire("data"), "A,B"),
        )
        .unwrap()
        .file;
    for (path, reset, key, value) in [
        (ROW, "header", "Header", "true"),
        (TABLE_PATH, "tblLook", "firstColumn", "true"),
    ] {
        for reversed in [false, true] {
            let mut values = [(reset, PropValue::Null), (key, value.into())];
            if reversed {
                values.reverse()
            }
            let error = file.set(path, Props::from_wire(values)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(
                error.property_wire(),
                Some(if reversed { reset } else { key })
            );
        }
    }
}

#[test]
fn reset_preserves_unowned_xml_and_warns_on_the_wire_key() {
    use litchi_ops::batch::{Options, Unsupported};

    let xml = XML.replace("<w:sectPr/>", r#"<w:tbl><w:tblPr>
      <w:tblStyle w:val="Grid" w:extra="style"/><w:bidiVisual w:extra="rtl"/>
      <w:tblLook w:val="04A0" w:extra="look"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="400"/></w:tblGrid>
      <w:tr><w:trPr><w:trHeight w:val="40" w:extra="height"/><w:tblHeader w:extra="header"/></w:trPr>
      <w:tc><w:tcPr><w:tcW w:type="dxa" w:w="400" w:extra="width"/></w:tcPr><w:p/></w:tc></w:tr>
      </w:tbl><w:sectPr/>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    for (path, key, valid, value) in [
        (TABLE_PATH, "STYLE", "caption", "kept"),
        (TABLE_PATH, "TBLLook", "caption", "kept"),
        (TABLE_PATH, "Direction", "caption", "kept"),
        (ROW, "HeigHT", "cantSplit", "true"),
        (ROW, "Header", "cantSplit", "true"),
        (CELL, "Width", "nowrap", "true"),
    ] {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(
            Props::new()
                .with(Key::wire(key), PropValue::Null)
                .with(Key::wire(valid), value),
        );
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.property_wire(), Some(key), "{error}");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&item], &options).unwrap();
            let warnings = &applied(&result.value()[0]).warnings;
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].property_wire(), Some(key));
            assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(
                layout_value(result.file(), path, valid).as_deref(),
                Some(value)
            );
            assert_eq!(
                main_document_xml(result.file()).matches("w:extra=").count(),
                6
            );
        }
    }
}

#[test]
fn switching_the_height_rule_replaces_the_old_height() {
    let file = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table").prop(Key::wire("data"), "A,B"),
        )
        .unwrap()
        .file
        .set(ROW, Props::from_wire([("height.exact", "20pt")]))
        .unwrap();
    for (reset, setting, rule) in [
        ("height.exact", "height.atLeast", Some("atLeast")),
        ("height.atLeast", "height.exact", Some("exact")),
        ("height.exact", "height", None),
        ("height", "height.exact", Some("exact")),
    ] {
        let mut pair = [(reset, PropValue::Null), (setting, "40pt".into())];
        let changed = file.set(ROW, Props::from_wire(pair.clone())).unwrap();
        assert_eq!(
            layout_value(&changed, ROW, "height").as_deref(),
            Some("800dxa")
        );
        assert_eq!(layout_value(&changed, ROW, "height.rule").as_deref(), rule);
        pair.reverse();
        let cleared = file.set(ROW, Props::from_wire(pair)).unwrap();
        assert_eq!(layout_value(&cleared, ROW, "height"), None);
    }
}
