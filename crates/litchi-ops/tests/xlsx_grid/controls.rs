//! Grid edits keep the representations Excel uses for the same control together.

use super::{BatchItem, BatchMode, Options, Props, Unsupported, add, remove, shift};
use litchi_opc::{OpcPackage, PackURI};

const FORM: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-form-controls.xlsx");
const ACTIVE: &[u8] = include_bytes!(
    "../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/activex_checkbox.xlsx"
);
const SHEET: &str = "/xl/worksheets/sheet1.xml";
const VML: &str = "/xl/drawings/vmlDrawing1.vml";
const DRAWING: &str = "/xl/drawings/drawing1.xml";

fn bytes<'a>(package: &'a OpcPackage, part: &str) -> &'a [u8] {
    package
        .get_part(&PackURI::new(part).unwrap())
        .unwrap()
        .blob()
}

fn xml<'a>(package: &'a OpcPackage, part: &str) -> &'a str {
    std::str::from_utf8(bytes(package, part)).unwrap()
}

fn check(before: &[u8], item: BatchItem<'_>) -> OpcPackage {
    let file = litchi_ops::open_bytes(before.to_vec()).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let after = file
        .apply_with(item.clone(), &warn)
        .unwrap()
        .file()
        .to_bytes()
        .unwrap();
    assert_ne!(after, before);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch([&item], mode).unwrap();
        assert_eq!(edit.file().to_bytes().unwrap(), after);
        let undo = edit.patch().inverse().apply(edit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), before);
    }
    OpcPackage::from_bytes(&after, Default::default()).unwrap()
}

#[test]
fn form_anchors_and_both_copies_of_the_links_follow_the_grid() {
    let book = check(FORM, add("row", Some(0), Props::new()));
    for part in [SHEET, DRAWING] {
        assert!(xml(&book, part).contains("<xdr:row>2</xdr:row><xdr:rowOff>25400</xdr:rowOff>"));
        assert!(xml(&book, part).contains("<xdr:col>9</xdr:col><xdr:colOff>812800</xdr:colOff>"));
    }
    assert!(xml(&book, VML).contains("<x:Anchor>4, 5, 2, 2,"));
    for part in [VML, "/xl/ctrlProps/ctrlProp2.xml"] {
        let content = xml(&book, part);
        assert!(content.contains("$B$4") && content.contains("$D$10:$D$12"));
    }
    let book = check(FORM, remove("/Sheet1/A:A"));
    for part in [VML, "/xl/ctrlProps/ctrlProp8.xml"] {
        assert!(xml(&book, part).contains("Sheet1!#REF!"));
    }
    for part in [VML, "/xl/ctrlProps/ctrlProp2.xml"] {
        assert!(xml(&book, part).contains("$C$9:$C$11"));
    }
    let book = check(FORM, shift("/Sheet1/B2", "up"));
    assert!(xml(&book, VML).contains("<x:FmlaLink>#REF!</x:FmlaLink>"));
    assert!(xml(&book, "/xl/ctrlProps/ctrlProp1.xml").contains("fmlaLink=\"#REF!\""));
    assert!(xml(&book, "/xl/ctrlProps/ctrlProp2.xml").contains("fmlaLink=\"$B$2\""));
}

#[test]
fn active_x_moves_without_touching_its_payload_or_preview() {
    let before = OpcPackage::from_bytes(ACTIVE, Default::default()).unwrap();
    for (item, marker) in [
        (add("column", Some(0), Props::new()), "<xdr:col>2</xdr:col>"),
        (shift("/Sheet1/B1", "up"), "<xdr:row>2</xdr:row>"),
    ] {
        let book = check(ACTIVE, item);
        for part in [SHEET, DRAWING] {
            assert!(xml(&book, part).contains(marker));
        }
        assert_ne!(bytes(&book, VML), bytes(&before, VML));
        for part in [
            "/xl/activeX/activeX1.bin",
            "/xl/activeX/activeX1.xml",
            "/xl/media/image1.emf",
        ] {
            assert_eq!(bytes(&book, part), bytes(&before, part));
        }
    }
}

#[test]
fn controls_move_in_parts_that_begin_with_a_byte_order_mark() {
    let item = || add("row", Some(0), Props::new());
    let plain = check(FORM, item());
    for part in [SHEET, DRAWING, VML] {
        let mut package = OpcPackage::from_bytes(FORM, Default::default()).unwrap();
        let marked = [b"\xef\xbb\xbf", bytes(&package, part)].concat();
        package
            .get_part_mut(&PackURI::new(part).unwrap())
            .unwrap()
            .set_blob(marked);
        let mut source = Vec::new();
        package.write_to(&mut source).unwrap();
        let book = check(&source, item());
        for other in [SHEET, DRAWING, VML] {
            assert_eq!(
                xml(&book, other).trim_start_matches('\u{feff}'),
                xml(&plain, other),
                "{part}"
            );
        }
    }
}

#[test]
fn standalone_radio_buttons_and_group_box_keep_their_vml_placement() {
    let source = include_bytes!(
        "../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/tdf111980_radioButtons.xlsx"
    );
    let before = OpcPackage::from_bytes(source, Default::default()).unwrap();
    for (kind, anchor) in [
        ("row", "5, 54, 1, 15, 8, 29, 3, 4"),
        ("column", "6, 54, 0, 15, 9, 29, 2, 4"),
    ] {
        let book = check(source, add(kind, Some(0), Props::new()));
        let vml = xml(&book, VML);
        assert!(vml.contains(anchor), "{vml}");
        assert_eq!(vml.matches("ObjectType=\"Radio\"").count(), 5);
        assert_eq!(vml.matches("ObjectType=\"GBox\"").count(), 1);
        for part in ["/xl/activeX/activeX1.bin", "/xl/media/image1.emf"] {
            assert_eq!(bytes(&book, part), bytes(&before, part));
        }
    }
}

#[test]
fn explicit_control_links_follow_grid_edits_on_a_different_sheet() {
    let book = litchi_ops::open_bytes(FORM.to_vec())
        .unwrap()
        .add(
            "/",
            litchi_ops::NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Other"),
        )
        .unwrap()
        .file;
    let mut source = OpcPackage::from_bytes(&book.to_bytes().unwrap(), Default::default()).unwrap();
    let parts = [
        VML,
        "/xl/ctrlProps/ctrlProp1.xml",
        "/xl/ctrlProps/ctrlProp2.xml",
        "/xl/ctrlProps/ctrlProp3.xml",
    ];
    for part in parts {
        let linked = xml(&source, part)
            .replace("$B$2", "Other!$B$2")
            .replace("$D$9:$D$11", "Other!$D$9:$D$11");
        source
            .get_part_mut(&PackURI::new(part).unwrap())
            .unwrap()
            .set_blob(linked.into_bytes());
    }
    let mut input = Vec::new();
    source.write_to(&mut input).unwrap();
    let mut item = add("row", Some(0), Props::new());
    item.parent = Some("/Other".into());
    let after = check(&input, item);
    for part in parts {
        assert_eq!(
            xml(&after, part),
            xml(&source, part)
                .replace("Other!$B$2", "Other!$B$3")
                .replace("Other!$D$9:$D$11", "Other!$D$10:$D$12")
        );
    }
    for part in [SHEET, DRAWING] {
        assert_eq!(bytes(&after, part), bytes(&source, part));
    }

    let damaged = xml(&source, SHEET).replace("shapeId=", "missingId=");
    source
        .get_part_mut(&PackURI::new(SHEET).unwrap())
        .unwrap()
        .set_blob(damaged.into_bytes());
    let mut input = Vec::new();
    source.write_to(&mut input).unwrap();
    let mut item = add("row", Some(0), Props::new());
    item.parent = Some("/Other".into());
    let error = litchi_ops::open_bytes(input)
        .unwrap()
        .apply(item)
        .unwrap_err();
    assert!(
        error.message().contains("Sheet1") && error.message().contains("Check Box 1"),
        "{}",
        error.message()
    );
}
