//! Column measurements use the built-in Normal style.
use super::*;
use litchi_ops::{
    BatchItem, BatchMode, Key, NewNode, Props,
    batch::{Options, Unsupported},
};

fn workbook(font: &str, normal: usize, first: usize) -> Vec<u8> {
    settings::modify(
        &create(FileFormat::Xlsx).unwrap().to_bytes().unwrap(),
        |parts| {
            let styles = parts.get_mut("xl/styles.xml").unwrap();
            *styles = styles
            .replace(r#"<fonts count="1"><font/></fonts>"#,
                &format!(r#"<fonts count="2"><font>{font}</font><font><sz val="10"/><name val="Arial"/></font></fonts>"#))
            .replace(r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
                r#"<cellStyleXfs count="2"><xf fontId="0"/><xf fontId="1"/></cellStyleXfs>"#)
            .replace(r#"<cellStyle name="Normal" xfId="0" builtinId="0"/>"#,
                &format!(r#"<cellStyle name="Standard" xfId="{normal}" builtinId="0"/>"#))
            .replace(r#"<cellXfs count="1"><xf numFmtId="0" fontId="0""#,
                &format!(r#"<cellXfs count="1"><xf numFmtId="0" fontId="{first}""#));
        },
    )
}

#[test]
fn physical_width_follows_normal_instead_of_the_first_cell_format() {
    let font = r#"<sz val="12"/><name val="Calibri"/><b val="0"/>"#;
    for (normal, first, expected) in [(0, 1, "12"), (1, 0, "13.7109375")] {
        let original = workbook(font, normal, first);
        for eager in [false, true] {
            let file = open_bytes_owner(original.clone(), eager);
            let path = "/Sheet1/col[B]";
            let physical = file.set(path, props! {Key::wire("width")=>"1in"}).unwrap();
            let numeric = file
                .set(path, props! {Key::wire("width")=>expected})
                .unwrap();
            assert!(
                physical.to_bytes().unwrap() == numeric.to_bytes().unwrap(),
                "normal={normal}, eager={eager}"
            );
        }
    }
}

#[test]
fn unmeasured_normal_fonts_reject_only_the_physical_width() {
    for (font, first) in [
        (r#"<b/><sz val="10"/><name val="Verdana"/>"#, 0),
        (r#"<sz val="10"/><name val="Unknown"/>"#, 1),
    ] {
        let file = open_bytes_owner(workbook(font, 0, first), false);
        let path = "/Sheet1/col[B]";
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("WiDtH", "1in"), ("hidden", "true")]));
        let err = file.apply(item.clone()).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("WiDtH"));
        assert!(err.message().contains("characters"));
        let hidden = file
            .set(path, props! {Key::wire("hidden")=>true})
            .unwrap()
            .to_bytes()
            .unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().unsupported(Unsupported::Warn).mode(mode);
            let batch = file.batch_with([item.clone()], &opts).unwrap();
            assert!(batch.file().to_bytes().unwrap() == hidden);
        }
        file.set(path, props! {Key::wire("width")=>"12"}).unwrap();
        let error = file
            .add(
                "/Sheet1",
                NewNode::wire("column").prop(Key::wire("width"), "1in"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("width"));
    }
}

#[test]
fn theme_mismatch_keeps_the_width_undetermined() {
    let font = r#"<sz val="11"/><name val="Calibri"/><scheme val="minor"/>"#;
    let file = open_bytes_owner(workbook(font, 0, 0), false)
        .set(
            "/",
            props! {Key::wire("theme.font.minor.latin")=>"Other Font"},
        )
        .unwrap();
    let err = file
        .set("/Sheet1/col[B]", props! {Key::wire("WiDtH")=>"1in"})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("WiDtH"));
}

#[test]
fn identical_normal_references_and_a_single_implicit_style_are_unambiguous() {
    for bytes in [
        include_bytes!("../../../../test-data/biff8/workbook-builtins.xlsx").as_slice(),
        include_bytes!("../../../../test-data/ooxml/xlsx/DataValidationListTooLong.xlsx")
            .as_slice(),
    ] {
        let file = open_bytes_owner(bytes.to_vec(), false);
        let apply = |width: &str| {
            file.set("/sheet[1]/col[B]", props! { Key::wire("width") => width })
                .unwrap()
                .to_bytes()
                .unwrap()
        };
        assert!(apply("1in") == apply("13.7109375"));
    }
}

#[test]
fn conflicting_normal_references_do_not_select_the_first_font() {
    let source = workbook(r#"<sz val="12"/><name val="Calibri"/>"#, 0, 0);
    let bytes = settings::modify(&source, |parts| {
        let xml = parts.get_mut("xl/styles.xml").unwrap();
        *xml = xml.replace(
            r#"<cellStyles count="1">"#,
            r#"<cellStyles count="2"><cellStyle name="Normal" xfId="1" builtinId="0"/>"#,
        );
    });
    let error = open_bytes_owner(bytes, false)
        .set("/Sheet1/col[B]", props! { Key::wire("width")=>"1in" })
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("width"));
}
