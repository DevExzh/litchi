//! Cell style edits beside extension data owned by the source workbook.

use super::{File, FileFormat, create, member, open_bytes_owner, settings};
use litchi_ops::{BatchItem, BatchMode, ItemResult, PropValue, Props, batch};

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
fn gradient_changes_preserve_extension_owners_and_keep_the_source_fill() {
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
                r#"<stop position="1">"#,
                r#"<stop position="1" end='keep'>"#,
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
        let changed = file.set(AT, Props::from_wire([(name, color)])).unwrap();
        let after = changed.to_bytes().unwrap();
        assert_eq!(
            changed
                .set(AT, Props::from_wire([(name, color)]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            after
        );
        let styles = String::from_utf8(member(&after, STYLES)).unwrap();
        assert!(styles.contains(r#"<color rgb="FFFF0000"><extra/></color>"#));
        if color.starts_with("radial") {
            assert!(styles.contains(
                r#"<stop position="0" custom='keep'><color rgb="FF222222"><extra/></color>"#
            ));
            assert!(styles.contains(r#"<stop position="0.5"><color rgb="FF333333"/></stop>"#));
            assert!(styles.contains(r#"<stop position="1" end='keep'><color rgb="FF444444"/>"#));
        } else {
            assert!(styles.contains(r#"<fgColor rgb="FF222222"/>"#));
            assert_eq!(styles.matches("custom='keep'").count(), 1);
        }
        for pairs in [
            [(name, color), ("value", "saved")],
            [("value", "saved"), (name, color)],
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(AT.into());
            item.props = Some(Props::from_wire(pairs));
            let single = file.apply_with(&item, &opts).unwrap();
            assert!(single.value().warnings.is_empty());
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
                assert!(result.warnings.is_empty());
                let undone = batch.patch().inverse().apply(batch.file()).unwrap();
                assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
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
    let file = open_bytes_owner(bytes, false);
    let gradient = file
        .set(
            AT,
            Props::from_wire([("fill", "gradient;FF0000;0000FF;45")]),
        )
        .unwrap();
    let styles = String::from_utf8(member(&gradient.to_bytes().unwrap(), STYLES)).unwrap();
    assert_eq!(styles.matches("custom='keep'><extra/>").count(), 1);
    assert!(styles.contains("<gradientFill "));
    let colored = file
        .set(AT, Props::from_wire([("fill", "#998877")]))
        .unwrap();
    let styles = String::from_utf8(member(&colored.to_bytes().unwrap(), STYLES)).unwrap();
    assert!(styles.contains(r#"<fgColor rgb="FF998877" custom='keep'><extra/></fgColor>"#));
}

const CELL: &str = "/sheet[1]/B2";

fn property(book: &File, key: &str) -> Option<String> {
    book.get(CELL)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn edit_and_undo(book: &File, props: Props<'static>) -> File {
    let before = book.to_bytes().unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(CELL.into());
    item.props = Some(props);
    let single = book.apply(&item).unwrap();
    assert!(single.value().changed);
    let bytes = single.file().to_bytes().unwrap();
    assert_eq!(
        single
            .patch()
            .inverse()
            .apply(single.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = book.batch([&item], mode).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
        let undone = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before);
        assert_eq!(
            batch.patch().apply(&undone).unwrap().to_bytes().unwrap(),
            bytes
        );
    }
    let after = open_bytes_owner(bytes.clone(), false);
    assert_eq!(
        after.apply(&item).unwrap().file().to_bytes().unwrap(),
        bytes
    );
    after
}

fn with_logical_edges(strict: bool) -> File {
    let book = if strict {
        let bytes = include_bytes!("../../../../test-data/ooxml/xlsx/SimpleStrict.xlsx");
        open_bytes_owner(bytes.to_vec(), false)
    } else {
        create(FileFormat::Xlsx).unwrap()
    };
    let file = book
        .set(
            CELL,
            Props::from_wire([("border", "thin"), ("border.color", "red")]),
        )
        .unwrap();
    if strict {
        return file;
    }
    let bytes = settings::modify(&file.to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(STYLES).unwrap();
        *xml = xml.replace("left", "start").replace("right", "end");
    });
    open_bytes_owner(bytes, false)
}

#[test]
fn logical_border_line_and_color_clears_work_independently() {
    for strict in [true, false] {
        let book = with_logical_edges(strict);
        for (name, color, sides) in [
            ("border", "border.color", [true, true]),
            ("border.all", "border.all.color", [true, true]),
            ("border.left", "border.left.color", [true, false]),
            ("border.start.style", "border.left.color", [true, false]),
            ("border.start", "border.start.color", [true, false]),
            ("border.right", "border.right.color", [false, true]),
            ("border.end.style", "border.right.color", [false, true]),
            ("border.end", "border.end.color", [false, true]),
        ] {
            for clear_to in [PropValue::from("none"), PropValue::Null] {
                let no_line = edit_and_undo(&book, Props::from_wire([(name, clear_to.clone())]));
                let no_color = edit_and_undo(&book, Props::from_wire([(color, clear_to.clone())]));
                for (side, clear) in ["border.left", "border.right"].into_iter().zip(sides) {
                    assert_eq!(
                        property(&no_line, side).as_deref(),
                        (!clear).then_some("thin")
                    );
                    assert_eq!(property(&no_color, side).as_deref(), Some("thin"));
                    assert_eq!(
                        property(&no_color, &format!("{side}.color")).as_deref(),
                        (!clear).then_some("#FF0000")
                    );
                }
            }
        }
    }
}

fn mixed_edges() -> File {
    let bytes = settings::modify(&with_logical_edges(false).to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(STYLES).unwrap();
        *xml = xml.replace("</end>", r#"</end><left style="double"><color rgb="FF0000FF"/></left><right style="double"><color rgb="FF0000FF"/></right>"#);
    });
    open_bytes_owner(bytes, false)
}

#[test]
fn a_matching_physical_edge_cannot_hide_a_different_logical_edge() {
    let book = mixed_edges();
    for (key, value) in [
        ("border.left", "double"),
        ("border.end.style", "double"),
        ("border.start.color", "#0000FF"),
        ("border.right.color", "#0000FF"),
    ] {
        edit_and_undo(&book, Props::from_wire([(key, value)]));
    }
}

#[test]
fn clearing_all_edges_removes_a_lone_start_line() {
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .set(CELL, Props::from_wire([("border.left", "thin")]))
        .unwrap();
    let bytes = settings::modify(&book.to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(STYLES).unwrap();
        *xml = xml.replace("left", "start");
    });
    let cleared = edit_and_undo(
        &open_bytes_owner(bytes, true),
        Props::from_wire([("border", "none")]),
    );
    assert_eq!(property(&cleared, "border.left"), None);
}

#[test]
fn logical_edges_take_precedence_for_both_lines_and_colors() {
    let book = mixed_edges();
    for side in ["border.left", "border.right"] {
        assert_eq!(property(&book, side).as_deref(), Some("thin"));
        assert_eq!(
            property(&book, &format!("{side}.color")).as_deref(),
            Some("#FF0000")
        );
    }
}

#[test]
fn clearing_a_font_color_keeps_its_extension_bytes() {
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .set(CELL, Props::from_wire([("font.color", "#123456")]))
        .unwrap();
    let extra = r#" xmlns:f="urn:future" f:tag='a>b'><f:extra a="1"/></color>"#;
    let bytes = settings::modify(&book.to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(STYLES).unwrap();
        *xml = xml.replace(
            r#"<color rgb="FF123456"/>"#,
            &format!(r#"<color rgb="FF123456" tint="0.25"{extra}"#),
        );
    });
    let book = open_bytes_owner(bytes, false);
    for key in ["font.color", "color"] {
        let cleared = edit_and_undo(
            &book,
            Props::new().with(litchi_ops::Key::wire(key), PropValue::Null),
        );
        assert_eq!(property(&cleared, "font.color"), None);
        let xml = String::from_utf8(member(&cleared.to_bytes().unwrap(), STYLES)).unwrap();
        assert!(xml.contains(&format!("<color{extra}")));
        assert_eq!(xml.matches(extra).count(), 2);
    }
}

#[test]
fn clearing_a_hidden_color_prevents_it_from_returning_with_the_line() {
    for strict in [false, true] {
        let initial = with_logical_edges(strict)
            .set(CELL, Props::from_wire([("border.diagonal.color", "red")]))
            .unwrap();
        let bytes = settings::modify(&initial.to_bytes().unwrap(), |parts| {
            let xml = parts.get_mut(STYLES).unwrap();
            *xml = xml.replace(
                r#" style="thin""#,
                if strict { r#" style="none""# } else { "" },
            );
        });
        let book = open_bytes_owner(bytes, false);
        for (name, key) in [
            ("border.start.color", "border.left"),
            ("border.right.color", "border.right"),
            ("border.top.color", "border.top"),
            ("border.bottom.color", "border.bottom"),
            ("border.diagonal.color", "border.diagonal"),
        ] {
            let cleared = edit_and_undo(&book, Props::from_wire([(name, "none")]));
            let visible = cleared
                .set(CELL, Props::from_wire([(key, "thick")]))
                .unwrap();
            assert_eq!(property(&visible, key).as_deref(), Some("thick"));
            assert_eq!(property(&visible, &format!("{key}.color")), None);
        }
    }
}

#[test]
fn empty_logical_edges_mask_the_physical_lines() {
    let bytes = settings::modify(&mixed_edges().to_bytes().unwrap(), |parts| {
        let xml = parts.get_mut(STYLES).unwrap();
        *xml = xml.replace(r#" style="thin""#, "");
    });
    let book = open_bytes_owner(bytes, false);
    assert_eq!(property(&book, "border.left"), None);
    assert_eq!(property(&book, "border.right"), None);
    let cleared = edit_and_undo(&book, Props::from_wire([("border.start.color", "none")]));
    let visible = edit_and_undo(&cleared, Props::from_wire([("border.left", "double")]));
    assert_eq!(property(&visible, "border.left").as_deref(), Some("double"));
    assert_eq!(property(&visible, "border.left.color"), None);
}
