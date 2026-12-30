//! Cell style edits beside extension data owned by the source workbook.

use super::{FileFormat, create, member, open_bytes_owner, settings};
use litchi_ops::{BatchItem, BatchMode, Code, ItemResult, Props, batch};

const AT: &str = "/Sheet1/A1";
const STYLES: &str = "xl/styles.xml";

#[test]
fn a_hidden_border_color_gets_a_line_and_clearing_keeps_the_unknown_bytes() {
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            AT,
            Props::from_wire([("border.left", "thin"), ("border.left.color", "#123456")]),
        )
        .unwrap();
    let extra = r#" custom='keep'><unknown a="1"/></color>"#;
    let bytes = settings::modify(&source.to_bytes().unwrap(), |parts| {
        let styles = parts.get_mut(STYLES).unwrap();
        *styles = styles.replace(r#"<left style="thin">"#, "<left>").replace(
            r#"<color rgb="FF123456"/>"#,
            &format!(r#"<color rgb="FF123456"{extra}"#),
        );
    });
    let file = open_bytes_owner(bytes, false);
    let colored = file
        .set(AT, Props::from_wire([("border.start.color", "#123456")]))
        .unwrap();
    let styles = String::from_utf8(member(&colored.to_bytes().unwrap(), STYLES)).unwrap();
    assert!(styles.contains(r#"<left style="thin"><color rgb="FF123456" custom='keep'>"#));
    let cleared = colored
        .set(AT, Props::from_wire([("border.start.color", "none")]))
        .unwrap();
    let styles = String::from_utf8(member(&cleared.to_bytes().unwrap(), STYLES)).unwrap();
    assert!(styles.contains(&format!(r#"<left style="thin"><color{extra}"#)));
}

#[test]
fn gradient_recolor_keeps_stop_extensions_and_warns_before_removing_the_stop() {
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            AT,
            Props::from_wire([("fill", "gradient;FF0000;0000FF;45")]),
        )
        .unwrap();
    let bytes = settings::modify(&source.to_bytes().unwrap(), |parts| {
        let styles = parts.get_mut(STYLES).unwrap();
        *styles = styles
            .replace("<gradientFill ", "<gradientFill marker='a>b' ")
            .replace(
                r#"<stop position="0">"#,
                r#"<stop position="0" custom='keep'>"#,
            )
            .replace(
                r#"<color rgb="FFFF0000"/>"#,
                r#"<color rgb="FFFF0000"><extra/></color>"#,
            );
    });
    let file = open_bytes_owner(bytes, false);
    let colored = file
        .set(
            AT,
            Props::from_wire([("fill", "gradient;123456;778899;90")]),
        )
        .unwrap();
    let styles = String::from_utf8(member(&colored.to_bytes().unwrap(), STYLES)).unwrap();
    assert!(
        styles
            .contains(r#"<stop position="0" custom='keep'><color rgb="FF123456"><extra/></color>"#)
    );
    assert_eq!(styles.matches("marker='a>b'").count(), 2);
    let opts = batch::Options::new().unsupported(batch::Unsupported::Warn);
    for (name, color) in [
        ("bG", "#222222"),
        ("FiLl", "radial:#222222-#333333-#444444"),
    ] {
        let err = file.set(AT, Props::from_wire([(name, color)])).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(name));
        for pairs in [
            [(name, color), ("value", "saved")],
            [("value", "saved"), (name, color)],
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(AT.into());
            item.props = Some(Props::from_wire(pairs));
            let single = file.apply_with(&item, &opts).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(name));
            assert_eq!(
                single
                    .file()
                    .get(AT)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap(),
                "saved"
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([&item], &opts.mode(mode)).unwrap();
                let ItemResult::Applied(result) = &batch.value()[0] else {
                    panic!("value edit failed")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(name));
                assert_eq!(
                    batch.file().to_bytes().unwrap(),
                    single.file().to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn pattern_recolor_preserves_extensions_on_the_foreground() {
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set(AT, Props::from_wire([("fill", "#123456")]))
        .unwrap();
    let bytes = settings::modify(&source.to_bytes().unwrap(), |parts| {
        let styles = parts.get_mut(STYLES).unwrap();
        *styles = styles.replace(
            r#"<fgColor rgb="FF123456"/>"#,
            r#"<fgColor rgb="FF123456" custom='keep'><extra/></fgColor>"#,
        );
    });
    let colored = open_bytes_owner(bytes, false)
        .set(AT, Props::from_wire([("fill", "#998877")]))
        .unwrap();
    let styles = String::from_utf8(member(&colored.to_bytes().unwrap(), STYLES)).unwrap();
    assert!(styles.contains(r#"<fgColor rgb="FF998877" custom='keep'><extra/></fgColor>"#));
}
