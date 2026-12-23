//! Effective formatting and ordering within a single shape.
use super::{BOX, FIRST, FLAT, prop, reopen, text_fixture};
use litchi_odf_common::flat::{Limits, Parts};
use litchi_ops::{Code, File, Key, props};

fn presentations(mode: &str, paragraphs: &str) -> [File; 2] {
    let shape = format!(
        r#"<style:style style:name="G" style:family="graphic"><style:paragraph-properties style:writing-mode="{mode}"/></style:style>"#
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
        assert_eq!(
            file.set(
                target,
                props! {Key::wire("italic")=>true,Key::wire("color")=>"00FF00"}
            )
            .unwrap_err()
            .code(),
            Code::UnsupportedCapability
        );
    }
}
