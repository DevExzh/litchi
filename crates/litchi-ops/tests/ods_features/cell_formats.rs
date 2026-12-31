//! A range can have several base styles.
use super::{Must, part, prop, workbook};
use litchi_ops::{BatchMode, Key, props};
#[test]
fn mixed_styles_derive_once_per_base_and_keep_unrelated_properties() {
    let file = litchi_ops::open("../../test-data/odf/corpus/calc-cell-styles.ods").must();
    let range = "/sheet[1]/B2:B4";
    let format = props! {Key::wire("font.italic")=>true,Key::wire("numberformat")=>"mm/dd/yyyy"};
    let edit = file.edit(|tx| tx.set(range, format.clone())).must();
    for n in 2..=4 {
        let path = format!("/sheet[1]/B{n}");
        assert_eq!(prop(edit.file(), &path, "fill"), prop(&file, &path, "fill"));
        assert_eq!(
            prop(edit.file(), &path, "font.italic").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(edit.file(), &path, "numberformat").as_deref(),
            Some("mm/dd/yyyy")
        );
    }
    assert_eq!(
        part(edit.file(), "content.xml")
            .matches("<number:date-style")
            .count(),
        1
    );
    assert_eq!(
        edit.file().set(range, format).must().to_bytes().must(),
        edit.file().to_bytes().must()
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}
#[test]
fn date_time_and_decimal_codes_survive_dump_and_replay() {
    let codes = [
        "mm/dd/yyyy",
        "dd-mm-yyyy",
        "h:mm",
        "hh:mm",
        "0.0000%",
        "#,##0.000",
        "yyyy-mm-dd hh:mm",
    ];
    let mut file = workbook();
    for (i, code) in codes.iter().enumerate() {
        let path = format!("/Sheet1/B{}", i + 1);
        let format = props! {Key::wire("numberformat")=>*code,Key::wire("value")=>42};
        file = file.set(&path, format.clone()).must();
        assert_eq!(
            file.set(&path, format).must().to_bytes().must(),
            file.to_bytes().must()
        );
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = workbook().batch(file.dump().must().items(), mode).must();
        for (i, code) in codes.iter().enumerate() {
            let path = format!("/Sheet1/B{}", i + 1);
            assert_eq!(
                prop(replay.file(), &path, "numberformat").as_deref(),
                Some(*code)
            );
        }
    }
}

#[test]
fn three_hundred_base_styles_share_one_publication() {
    use std::fmt::Write;
    let mut styles = String::new();
    let mut rows = String::new();
    for i in 0..300 {
        write!(styles,r##"<style:style style:name="c{i}" style:family="table-cell"><style:table-cell-properties fo:background-color="#{i:06x}"/></style:style>"##).unwrap();
        write!(rows,r#"<table:table-row><table:table-cell table:style-name="c{i}" office:value-type="float" office:value="{i}"/></table:table-row>"#).unwrap();
    }
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">{rows}</table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let file = super::structure::packed(&xml).must();
    let change = props! {Key::wire("font.bold")=>true,Key::wire("numberformat")=>"0.00"};
    let edit = file.edit(|tx| tx.set("/S/A1:A300", change.clone())).must();
    let after = edit.file();
    assert_eq!(
        part(after, "content.xml")
            .matches("<number:number-style")
            .count(),
        1
    );
    for i in 1..=300 {
        let path = format!("/S/A{i}");
        assert_eq!(prop(after, &path, "font.bold").as_deref(), Some("true"));
        assert_eq!(prop(after, &path, "fill"), prop(&file, &path, "fill"));
    }
    assert_eq!(
        after.set("/S/A1:A300", change).must().to_bytes().must(),
        after.to_bytes().must()
    );
    assert_eq!(
        edit.patch().inverse().apply(after).must().to_bytes().must(),
        file.to_bytes().must()
    );
}
