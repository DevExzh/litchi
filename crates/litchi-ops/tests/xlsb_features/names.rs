//! Comments and volatility of defined names.

use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{Code, Key, PropValue, open_bytes};

const NAME: &str = "/namedrange[1]";

#[test]
fn comments_are_added_changed_and_cleared() {
    let file = workbook()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("comment"), "first \u{1f600} note")
                .prop(Key::wire("name"), "Total")
                .prop(Key::wire("ref"), "Sheet1!$A$1"),
        )
        .unwrap()
        .file;
    let source = file.to_bytes().unwrap();
    for eager in [true, false] {
        let file = reopen(&file, eager);
        assert_eq!(
            prop(&file, NAME, "comment").as_deref(),
            Some("first \u{1f600} note")
        );
        assert_eq!(prop(&file, NAME, "volatile"), None);
        let same = file
            .set(
                NAME,
                props! {Key::wire("comment") => "first \u{1f600} note"},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), source);
        for both in [
            props! {Key::wire("ref") => "Sheet1!$B$2", Key::wire("comment") => "second"},
            props! {Key::wire("comment") => "second", Key::wire("ref") => "Sheet1!$B$2"},
        ] {
            let edit = file.edit(|tx| tx.set(NAME, both)).unwrap();
            let changed = reopen(edit.file(), eager);
            assert_eq!(prop(&changed, NAME, "comment").as_deref(), Some("second"));
            assert!(prop(&changed, NAME, "ref").unwrap().contains("$B$2"));
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), source);
        }
        let moved = file
            .set(NAME, props! {Key::wire("ref") => "Sheet1!$C$3"})
            .unwrap();
        assert_eq!(
            prop(&moved, NAME, "comment").as_deref(),
            Some("first \u{1f600} note")
        );
        let cleared = file
            .set(NAME, props! {Key::wire("comment") => PropValue::Null})
            .unwrap();
        assert_eq!(prop(&reopen(&cleared, eager), NAME, "comment"), None);
        let error = file
            .set(
                NAME,
                props! {Key::wire("comment") => "x".repeat(256).as_str()},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn names_that_recalculate_are_volatile() {
    let mut book = litchi_xlsb::builder::Builder::new();
    book.add_worksheet(litchi_xlsb::builder::Worksheet::new("Sheet1"));
    // RAND(), as a function call without arguments.
    book.add_named_range(
        litchi_xlsb::named_ranges::Definition::new("Moving".into(), None)
            .with_formula(vec![0x21, 0x3F, 0x00]),
    );
    let file = open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(prop(&file, NAME, "volatile").as_deref(), Some("true"));
    let error = file
        .set(NAME, props! {Key::wire("volatile") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("volatile"));
}

#[test]
fn removing_names_rebases_table_operands_without_changing_other_bytes() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let name = |s| {
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), s)
            .prop(Key::wire("ref"), "Sheet1!$A$1")
    };
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("table").prop(Key::wire("ref"), "A1:B4"),
        )
        .unwrap()
        .file
        .add("/", name("FirstName"))
        .unwrap()
        .file
        .set("/Sheet1", props! {Key::wire("printArea")=>"A1:B4"})
        .unwrap()
        .add("/", name("AnotherName"))
        .unwrap()
        .file;
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let uri = PackURI::new("/xl/tables/table1.bin").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let mut bytes = Vec::new();
    let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
    for r in Records::new(part.blob(), Limits::DEFAULT) {
        let r = r.unwrap();
        if r.kind() == kind::END_LIST_COL {
            writer
                .write_record(
                    kind::LIST_CC_FMLA,
                    &[0, 5, 0, 0, 0, 0x43, 3, 0, 0, 0, 0, 0, 0, 0],
                )
                .unwrap();
        }
        writer.write_record(r.kind(), r.payload()).unwrap();
    }
    part.set_blob(bytes);
    let original = PackageWriter::to_bytes(&opc).unwrap();
    let file = open_bytes(original.clone()).unwrap();
    let result = file
        .edit(|tx| {
            tx.remove(NAME)?;
            tx.set("/Sheet1", props! {Key::wire("printArea")=>"none"})
        })
        .unwrap();
    let after =
        OpcPackage::from_bytes(&result.file().to_bytes().unwrap(), Default::default()).unwrap();
    let mut expected = opc.get_part(&uri).unwrap().blob().to_vec();
    for r in Records::new(opc.get_part(&uri).unwrap().blob(), Limits::DEFAULT) {
        let r = r.unwrap();
        if r.kind() == kind::LIST_CC_FMLA {
            expected[r.offset() + 3 + 6] = 1;
        }
    }
    assert_eq!(after.get_part(&uri).unwrap().blob(), expected);
    assert!(result.file().remove(NAME).is_err());
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}
