//! Effective formatting and ordering within a single shape.
use super::{BOX, FIRST, FLAT, prop, reopen, text_fixture};
use litchi_odf_common::flat::{Limits, Parts};
use litchi_ops::{Code, File, Key, props};

pub(super) fn presentations(mode: &str, paragraphs: &str) -> [File; 2] {
    let shape = format!(
        r#"<style:style style:name="G" style:family="graphic"><style:paragraph-properties style:writing-mode="{mode}"/></style:style><style:style style:name="It" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>"#
    );
    let xml = FLAT
        .replace(
            "</office:automatic-styles>",
            &format!("{shape}</office:automatic-styles>"),
        )
        .replace("<draw:frame ", r#"<draw:frame draw:style-name="G" "#);
    let (before, rest) = xml.split_once("<draw:text-box>").unwrap();
    let (_, after) = rest.split_once("</draw:text-box>").unwrap();
    let xml = format!("{before}<draw:text-box>{paragraphs}</draw:text-box>{after}");
    let limits = Limits::default();
    let zip = Parts::split(xml.as_bytes(), &limits)
        .unwrap()
        .to_bytes(&limits)
        .unwrap();
    [zip, xml.into_bytes()].map(|source| litchi_ops::open_bytes(source).unwrap())
}

#[test]
fn distinct_paragraphs_commit_together_and_match_sequential_edits() {
    let paragraphs =
        r#"<text:p text:style-name="P1">part <text:span>two</text:span></text:p>"#.repeat(32);
    for file in presentations("lr-tb", &paragraphs) {
        for key in ["bold", "size", "align"] {
            let edits: Vec<_> = (1..=32)
                .map(|i| {
                    let value = match key {
                        "bold" => "false".to_owned(),
                        "size" => format!("{}pt", 10 + i % 5),
                        _ => "end".to_owned(),
                    };
                    (format!("{BOX}/p[{i}]"), value)
                })
                .collect();
            let batch = file
                .edit(|tx| {
                    for (path, value) in &edits {
                        tx.set(path.as_str(), props! {Key::wire(key)=>value.as_str()})?;
                    }
                    Ok(())
                })
                .unwrap();
            assert_eq!(batch.diagnostics().commits(), 1, "{key}");
            let mut sequential = reopen(&file);
            for (path, value) in edits {
                sequential = sequential
                    .set(path.as_str(), props! {Key::wire(key)=>value})
                    .unwrap();
            }
            assert!(
                batch.file().to_bytes().unwrap() == sequential.to_bytes().unwrap(),
                "{key}"
            );
            assert!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn paragraph_reads_observe_only_overlapping_changes() {
    let p1 = "/slide[1]/shape[1]/p[1]";
    let p2 = "/slide[1]/shape[1]/p[2]";
    for file in presentations(
        "lr-tb",
        &r#"<text:p text:style-name="P1">first</text:p>"#.repeat(2),
    ) {
        for previous in [BOX, p1, FIRST] {
            let result = file
                .edit(|tx| {
                    tx.set(previous, props! {Key::wire("bold")=>false})?;
                    tx.set(p2, props! {Key::wire("align")=>"end"})?;
                    // True is inherited on the original snapshot. This must be replanned.
                    tx.set(p1, props! {Key::wire("bold")=>true})?;
                    Ok(())
                })
                .unwrap();
            assert_eq!(prop(result.file(), p1, "bold").as_deref(), Some("true"));
            assert_eq!(prop(result.file(), p2, "align").as_deref(), Some("end"));
            assert_eq!(result.diagnostics().commits(), 2);
        }
    }
}

#[test]
fn orientation_change_preserves_explicitly_requested_inherited_direction() {
    for (mode, value) in [("lr-tb", "ltr"), ("rl-tb", "rtl")] {
        for file in presentations(mode, "<text:p>one</text:p><text:p>two</text:p>") {
            assert_eq!(prop(&file, BOX, "direction").as_deref(), Some(value));
            for order in [true, false] {
                let edit = || {
                    if order {
                        props! {Key::wire("direction")=>value, Key::wire("textDirection")=>"eaVert"}
                    } else {
                        props! {Key::wire("textDirection")=>"eaVert",Key::wire("direction")=>value}
                    }
                };
                let changed = reopen(&file.set(BOX, edit()).unwrap());
                assert_eq!(
                    prop(&changed, BOX, "textDirection").as_deref(),
                    Some("eaVert")
                );
                assert_eq!(prop(&changed, BOX, "direction").as_deref(), Some(value));
                assert_eq!(
                    changed.set(BOX, edit()).unwrap().to_bytes().unwrap(),
                    changed.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn agreeing_inner_spans_allow_a_uniform_edit() {
    let styles = r##"<style:style style:name="It" style:family="text"><style:text-properties fo:font-style="italic" fo:color="#ff0000"/></style:style>"##;
    let file = text_fixture(
        styles,
        r#"<text:p><text:span>outer <text:span text:style-name="It">inner</text:span></text:span></text:p>"#,
    );
    for target in [BOX, "/slide[1]/shape[1]/p[1]", FIRST] {
        let edit = || props! {Key::wire("italic")=>true,Key::wire("color")=>"FF0000"};
        let changed = reopen(&file.set(target, edit()).unwrap());
        assert_eq!(prop(&changed, BOX, "italic").as_deref(), Some("true"));
        assert_eq!(prop(&changed, FIRST, "color").as_deref(), Some("#FF0000"));
        assert_eq!(
            changed.set(target, edit()).unwrap().to_bytes().unwrap(),
            changed.to_bytes().unwrap()
        );
        let changed = file
            .set(
                target,
                props! {Key::wire("italic")=>true,Key::wire("color")=>"00FF00"},
            )
            .unwrap();
        assert_eq!(
            prop(&reopen(&changed), FIRST, "color").as_deref(),
            Some("#00FF00")
        );
    }
}

#[test]
fn formatting_in_a_batch_sees_the_replaced_text() {
    let nested = r#"<text:p><text:span>outer <text:span text:style-name="It">inner</text:span></text:span></text:p>"#;
    let paragraph = format!("{BOX}/p[1]");
    for (paragraphs, edits) in [
        (nested, [(paragraph.as_str(), "new"), (&paragraph, "")]),
        (nested, [(BOX, "new"), (BOX, "")]),
        (nested, [(BOX, "new"), (FIRST, "")]),
        ("", [(BOX, "new"), (BOX, "")]),
        ("", [(BOX, "a\nb"), ("/slide[1]/shape[1]/p[2]", "")]),
    ] {
        for file in presentations("lr-tb", paragraphs) {
            let [(first, text), (second, _)] = edits;
            let new_text = || props! {Key::wire("text")=>text};
            let format = || props! {Key::wire("italic")=>false};
            if second.ends_with("/p[2]") {
                assert!(
                    file.set(second, format()).is_err(),
                    "{second} needs the new text"
                );
            } else {
                let styled = file.set(second, format()).unwrap();
                assert_eq!(
                    prop(&reopen(&styled), second, "italic").as_deref(),
                    Some("false")
                );
            }
            let batch = file
                .edit(|tx| {
                    tx.set(first, new_text())?;
                    tx.set(second, format())
                })
                .unwrap();
            let single = file
                .set(first, new_text())
                .unwrap()
                .set(second, format())
                .unwrap();
            assert!(batch.file().to_bytes().unwrap() == single.to_bytes().unwrap());
            assert_eq!(
                prop(&reopen(batch.file()), second, "italic").as_deref(),
                Some("false")
            );

            // A set that stays impossible still undoes the whole batch.
            let failed = file.edit(|tx| {
                tx.set(first, new_text())?;
                tx.set("/slide[1]/shape[1]/p[9]", format())
            });
            assert_eq!(failed.unwrap_err().code(), Code::PathNotFound);
        }
    }
}

#[test]
fn general_font_covers_all_scripts_and_respects_explicit_faces() {
    let file = super::styled_run(r#"style:font-name-asian="Face" style:font-name-complex="CS""#);
    for props in [
        props! { Key::wire("font") => "DejaVu Sans", Key::wire("font.ea") => "Face" },
        props! { Key::wire("font.ea") => "Face", Key::wire("font") => "DejaVu Sans" },
    ] {
        let edited = reopen(&file.set(BOX, props).unwrap());
        for (key, want) in [
            ("font", "DejaVu Sans"),
            ("font.ea", "Face"),
            ("font.cs", "DejaVu Sans"),
        ] {
            assert_eq!(prop(&edited, FIRST, key).as_deref(), Some(want));
        }
        let unified = edited
            .set(BOX, props! {Key::wire("font") => "DejaVu Sans"})
            .unwrap();
        assert_eq!(
            prop(&unified, FIRST, "font.ea").as_deref(),
            Some("DejaVu Sans")
        );
        let same = unified
            .set(BOX, props! {Key::wire("font")=>"DejaVu Sans"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), unified.to_bytes().unwrap());
    }
    let edited = file
        .set(FIRST, props! {Key::wire("font") => "Noto Serif"})
        .unwrap();
    assert_eq!(
        prop(&edited, FIRST, "font.ea").as_deref(),
        Some("Noto Serif")
    );
}

#[test]
fn nested_formatting_keeps_private_markup_and_the_other_style_users() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let body = r#"<text:p><text:span>first<text:span xmlns:q="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:x="urn:ext" x:style-name='keep' q:style-name="It">second<q:span q:style-name="It">third</q:span></text:span></text:span></text:p><text:p><text:span text:style-name="It">control</text:span></text:p>"#;
    for file in presentations("lr-tb", body) {
        let mut fields = [("italic", "false"), ("bold", "true"), ("color", "14622A")];
        for _ in 0..2 {
            let mut item = BatchItem::new("set");
            item.path = Some(FIRST.into());
            item.props = Some(Props::from_wire(fields));
            let single = file.apply(&item).unwrap();
            let saved = reopen(single.file());
            let bytes = saved.to_bytes().unwrap();
            let xml = if bytes.starts_with(b"PK") {
                super::content(&saved)
            } else {
                String::from_utf8(bytes).unwrap()
            };
            assert!(xml.contains("x:style-name='keep' q:style-name="));
            assert_eq!(
                prop(&saved, "/slide[1]/shape[1]/p[2]/r[1]", "italic").as_deref(),
                Some("true")
            );
            for (k, v) in [("italic", "false"), ("bold", "true"), ("color", "#14622A")] {
                assert_eq!(prop(&saved, FIRST, k).as_deref(), Some(v));
            }
            assert_eq!(
                saved.apply(&item).unwrap().file().to_bytes().unwrap(),
                saved.to_bytes().unwrap()
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch(std::slice::from_ref(&item), mode).unwrap();
                assert_eq!(batch.file().to_bytes().unwrap(), saved.to_bytes().unwrap());
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
            fields.reverse();
        }
        let new = file
            .set(
                FIRST,
                props! {Key::wire("text")=>"new\ttext", Key::wire("italic")=>false},
            )
            .unwrap();
        assert_eq!(
            new.get(FIRST).unwrap().view().text().unwrap().as_deref(),
            Some("new\ttext")
        );
        assert_eq!(
            prop(&reopen(&new), FIRST, "italic").as_deref(),
            Some("false")
        );
    }
}
