//! Excel worksheet options set individually or in the same command.

use super::*;
use litchi_ops::{
    BatchItem, Key, Props,
    batch::{Options, Unsupported},
};

const TAB: &str = "/Sheet1";

fn property(file: &File, name: &str) -> Option<String> {
    file.get(TAB)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == name)
        .map(|p| p.to_string())
}

#[test]
fn fit_accepts_dimensions_and_boolean_spellings() {
    use litchi_ops::{NewNode, PropValue};
    let blank = create(FileFormat::Xlsx).unwrap();
    for (value, expected) in [
        ("1X0", "1x0"),
        ("0x1", "0x1"),
        ("True", "1x1"),
        ("YES", "1x1"),
        ("on", "1x1"),
        ("None", ""),
        ("FALSE", ""),
        ("no", ""),
        ("Off", ""),
        ("", ""),
    ] {
        let start = blank
            .set(TAB, Props::from_wire([("fitToPage", "3x2")]))
            .unwrap();
        let fields = Props::from_wire([("orientation", "landscape"), ("fitToPage", value)]);
        let after = start.set(TAB, fields.clone()).unwrap();
        assert_eq!(
            property(&after, "fitToPage").as_deref().unwrap_or(""),
            expected
        );
        assert_eq!(
            property(&after, "orientation").as_deref(),
            Some("landscape")
        );
        assert_eq!(
            after.set(TAB, fields).unwrap().to_bytes().unwrap(),
            after.to_bytes().unwrap()
        );
    }
    for value in [PropValue::Bool(true), PropValue::Int(1)] {
        let book = blank
            .add(
                "/",
                NewNode::wire("sheet")
                    .prop(Key::wire("name"), "New")
                    .prop(Key::wire("fitToPage"), value),
            )
            .unwrap()
            .file;
        assert_eq!(book.query("sheet[fitToPage=1x1]").unwrap().count(), 1);
    }
}

#[test]
fn unrecognised_page_fits_keep_orientation_in_warning_mode() {
    let file = create(FileFormat::Xlsx).unwrap();
    for value in ["maybe", "2x", "32768x1"] {
        let mut item = BatchItem::new("set");
        item.path = Some(TAB.into());
        item.props = Some(Props::from_wire([
            ("FiTtoPage", value),
            ("orientation", "landscape"),
        ]));
        let result = file
            .apply_with(item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(
            result.value().warnings[0].property_wire(),
            Some("FiTtoPage")
        );
        assert_eq!(
            property(result.file(), "orientation").as_deref(),
            Some("landscape")
        );
    }
}

#[test]
fn restating_an_active_fit_on_damaged_setup_keeps_the_bytes() {
    let raw = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for axis in ["fitToWidth", "fitToHeight"] {
        let bytes = settings::modify(&raw, |parts| {
            let grid = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
            *grid = grid
                .replace(
                    "<dimension",
                    r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension"#,
                )
                .replace(
                    "</worksheet>",
                    &format!(r#"<pageSetup {axis}="40000"/></worksheet>"#),
                );
        });
        for eager in [true, false] {
            let source = open_bytes_owner(bytes.clone(), eager);
            assert_eq!(property(&source, "fitToPage").as_deref(), Some("1x1"));
            let same = source
                .set(TAB, Props::from_wire([("fitToPage", "1x1")]))
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            assert!(
                source
                    .set(TAB, Props::from_wire([("fitToPage", "2x1")]))
                    .is_err()
            );
        }
    }
}

#[test]
fn merge_conflict_names_merge_and_keeps_the_view_in_warning_mode() {
    let file = create(FileFormat::Xlsx).unwrap();
    for other in ["freeze", "autoFilter"] {
        let mut item = BatchItem::new("set");
        item.path = Some(TAB.into());
        item.props = Some(Props::from_wire([
            ("MeRgE", "D1:E2"),
            (other, if other == "freeze" { "A3" } else { "A1:B4" }),
        ]));
        let e = file.apply(&item).unwrap_err();
        assert_eq!(e.property_wire(), Some("MeRgE"));
        assert!(e.message().contains("separate"));
        let out = file
            .apply_with(item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert!(property(out.file(), other).is_some());
    }
}
