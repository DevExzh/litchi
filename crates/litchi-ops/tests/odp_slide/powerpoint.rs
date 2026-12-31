//! PowerPoint writes the same SVG labels on slide and notes drawings.
use super::{FLAT, check, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
};

const SHAPE: &str = "/slide[1]/shape[1]";
const LABELS: &str = r#"<svg:title xml:lang="en">Title</svg:title><svg:desc/>"#;
const GEOMETRY: &str = r#"<d:enhanced-geometry d:type="non-primitive" svg:viewBox="0 0 21600 21600"><d:equation d:name="a" d:formula="width"/></d:enhanced-geometry>"#;

fn deck(children: &str) -> String {
    FLAT.replace(r#"<d:frame p:class="title">"#, &format!(
        r#"<d:custom-shape svg:x="1cm" svg:y="2cm" svg:width="4cm" svg:height="2cm">{children}</d:custom-shape><d:frame p:class="title">"#))
        .replace("<p:notes>", &format!("<p:notes><d:custom-shape>{LABELS}{GEOMETRY}</d:custom-shape>"))
}

fn set<'a>(props: &[(&'a str, &'a str)]) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(SHAPE.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

#[test]
fn edits_respect_label_and_geometry_positions_and_leave_notes_untouched() {
    let note = format!("<p:notes><d:custom-shape>{LABELS}{GEOMETRY}</d:custom-shape>");
    for children in [
        format!("{LABELS}<text:p>A</text:p>{GEOMETRY}"),
        format!("{GEOMETRY}{LABELS}<text:p>A</text:p>"),
    ] {
        for file in presentations(&deck(&children)) {
            let original = file.to_bytes().unwrap();
            for mut fields in [
                [("title", "T & U"), ("description", "Next")],
                [("description", "Next"), ("title", "T & U")],
            ] {
                let change = file.apply(set(&fields)).unwrap();
                let changed = change.file();
                check(changed, SHAPE, "alt", "T & U");
                check(changed, SHAPE, "description", "Next");
                let expected = children
                    .replace("Title", "T &amp; U")
                    .replace("<svg:desc/>", "<svg:desc>Next</svg:desc>");
                assert_eq!(xml(changed), xml(&file).replacen(&children, &expected, 1));
                let again = changed.apply(set(&fields)).unwrap();
                assert_eq!(
                    again.file().to_bytes().unwrap(),
                    changed.to_bytes().unwrap()
                );
                assert_eq!(
                    change
                        .patch()
                        .inverse()
                        .apply(changed)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    original
                );
                fields.reverse();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file
                        .batch(
                            &[
                                set(&fields),
                                set(&[("title", "Title"), ("description", "")]),
                            ],
                            mode,
                        )
                        .unwrap();
                    check(batch.file(), SHAPE, "title", "Title");
                    check(batch.file(), SHAPE, "description", "");
                    assert_eq!(
                        batch
                            .patch()
                            .inverse()
                            .apply(batch.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        original
                    );
                }
            }
            let edit = file
                .apply(set(&[("x", "3cm"), ("flipH", "true"), ("text", "Updated")]))
                .unwrap();
            let saved = xml(edit.file());
            assert!(saved.contains(&note));
            assert!(saved.contains(LABELS));
            assert!(saved.contains("Updated"));
            check(edit.file(), SHAPE, "x", "3cm");
            check(edit.file(), SHAPE, "flipH", "true");
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original
            );
        }
    }
}

#[test]
fn insert_missing_labels_and_replay_on_a_text_frame() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let source = deck(&format!(
        r#"<svg:title>Foreign</svg:title><text:p>A</text:p>{GEOMETRY}"#
    ))
    .replacen(
        "office:version=",
        r#"xmlns:pos="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="#,
        1,
    )
    .replacen(
        "<d:custom-shape ",
        r#"<d:custom-shape xmlns:svg="urn:foreign" "#,
        1,
    )
    .replace(" svg:", " pos:");
    for file in presentations(&source) {
        let edit = file
            .apply(set(&[("description", "Details"), ("title", "Arrow")]))
            .unwrap();
        let data = xml(edit.file());
        check(edit.file(), SHAPE, "title", "Arrow");
        check(edit.file(), SHAPE, "description", "Details");
        assert!(data.contains(">Arrow</svg:title><svg:desc"), "{data}");
        assert!(
            data.contains(">Details</svg:desc><svg:title>Foreign</svg:title><text:p>A</text:p>"),
            "{data}"
        );
        let dump = edit.file().dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let applied = blank.batch(dump.items(), mode).unwrap();
            assert!(
                applied
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
            check(applied.file(), SHAPE, "title", "Arrow");
            check(applied.file(), SHAPE, "description", "Details");
        }
    }
}

#[test]
fn ambiguous_and_nested_labels_warn_by_wire_key() {
    let data =
        deck("<svg:title>A</svg:title><svg:title>B</svg:title><svg:desc><!--keep-->D</svg:desc>");
    for file in presentations(&data) {
        for key in ["TiTle", "DeScriPtion"] {
            let item = set(&[(key, "Updated"), ("x", "3cm")]);
            assert_eq!(
                file.apply(&item).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let warn = Options::new().unsupported(Unsupported::Warn);
            let edit = file.apply_with(&item, &warn).unwrap();
            assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
            check(edit.file(), SHAPE, "x", "3cm");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file
                    .batch_with(std::slice::from_ref(&item), &warn.mode(mode))
                    .unwrap();
                assert!(
                    matches!(&result.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
                );
                check(result.file(), SHAPE, "x", "3cm");
                assert!(xml(result.file()).contains("<!--keep-->D"));
            }
        }
    }
}

#[test]
fn later_assignments_keep_the_other_label_and_foreign_children() {
    let source = deck(&format!(
        r#"<other:title xmlns:other="urn:foreign">Opaque</other:title><svg:title/><svg:desc/>{GEOMETRY}"#
    ));
    for file in presentations(&source) {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edits = [
                set(&[("title", "A"), ("description", "B")]),
                set(&[("title", "C")]),
                set(&[("x", "3cm"), ("description", "D")]),
            ];
            let result = file.batch(&edits, mode).unwrap();
            check(result.file(), SHAPE, "title", "C");
            check(result.file(), SHAPE, "description", "D");
            check(result.file(), SHAPE, "x", "3cm");
            assert!(xml(result.file()).contains(">Opaque</other:title>"));
        }
        let repeated = set(&[("title", "A"), ("TITLE", "B")]);
        assert!(file.apply(&repeated).is_err());
    }
}

#[test]
fn empty_drawings_expand_before_placement_changes_and_keep_empty_labels() {
    let source = deck("").replacen("></d:custom-shape>", "/>", 1);
    for file in presentations(&source) {
        let edit = file
            .apply(set(&[
                ("x", "4cm"),
                ("description", "Behind"),
                ("title", ""),
            ]))
            .unwrap();
        check(edit.file(), SHAPE, "x", "4cm");
        check(edit.file(), SHAPE, "title", "");
        check(edit.file(), SHAPE, "description", "Behind");
        let dump = edit.file().dump().unwrap();
        let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        check(replay.file(), SHAPE, "title", "");
        check(replay.file(), SHAPE, "description", "Behind");
    }
}

#[test]
fn frame_labels_follow_content_and_preserve_opaque_children() {
    let data = FLAT
        .replace("<d:text-box><text:p>Title", "<svg:title>Original</svg:title><d:text-box><text:p>Title")
        .replace("<p:notes>", concat!(
            r#"<d:frame><d:image xlink:href="Pictures/example.png"/><svg:desc><!--keep-->A</svg:desc></d:frame>"#,
            r#"<d:frame><table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"/><svg:title><!--keep-->B</svg:title></d:frame><p:notes>"#,
        ));
    for file in presentations(&data) {
        let edit = file.apply(set(&[("description", "New")])).unwrap();
        assert!(xml(edit.file()).contains("</d:text-box><svg:desc"));
        check(edit.file(), SHAPE, "description", "New");
        for path in ["/slide[1]/picture[1]", "/slide[1]/table[1]"] {
            let mut item = set(&[("aLt", "Replacement"), ("name", "Frame")]);
            item.path = Some(path.into());
            let warn = Options::new().unsupported(Unsupported::Warn);
            let edit = file.apply_with(&item, &warn).unwrap();
            assert_eq!(edit.value().warnings[0].property_wire(), Some("aLt"));
            check(edit.file(), path, "name", "Frame");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file
                    .batch_with(std::slice::from_ref(&item), &warn.mode(mode))
                    .unwrap();
                assert!(
                    matches!(&result.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("aLt"))
                );
                assert_eq!(xml(result.file()).matches("<!--keep-->").count(), 2);
            }
        }
    }
}

#[test]
fn both_replay_modes_publish_consecutive_labels_together() {
    let shapes = format!(
        r#"<d:custom-shape svg:x="1cm" svg:y="1cm" svg:width="3cm" svg:height="2cm">{LABELS}{GEOMETRY}</d:custom-shape>"#
    ).repeat(100);
    let source = FLAT.replacen("<d:frame ", &format!("{shapes}<d:frame "), 1);
    let file = &presentations(&source)[0];
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let atomic = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let best = blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
    for result in [&atomic, &best] {
        check(result.file(), "/slide[1]/shape[100]", "title", "Title");
    }
    assert!(best.diagnostics().snapshot_bytes() <= 2 * atomic.diagnostics().snapshot_bytes());
}

#[test]
fn replacement_keeps_the_first_run_style_and_explicit_overrides() {
    let events = r#"<office:event-listeners><p:event-listener script:event-name="dom:click" p:action="show" xlink:type="simple" xlink:href="https://example.org/"/></office:event-listeners>"#;
    let data = deck(r#"<text:p><text:span text:style-name="large" xml:id="r1">A</text:span><text:span text:style-name="small">B</text:span></text:p>"#)
        .replace("<p:notes><d:custom-shape>", &format!("<p:notes><d:custom-shape>{events}"))
        .replace("</office:automatic-styles>", concat!(
            r##"<style:style style:name="large" style:family="text"><style:text-properties fo:font-size="44pt" fo:color="#558811"/></style:style>"##,
            r#"<style:style style:name="small" style:family="text"><style:text-properties fo:font-size="9pt"/></style:style></office:automatic-styles>"#));
    for file in presentations(&data) {
        let same = file.apply(set(&[("text", "AB")])).unwrap();
        assert_eq!(same.file().to_bytes().unwrap(), file.to_bytes().unwrap());
        for (props, size) in [
            (&[("text", "One\nTwo")][..], "44pt"),
            (&[("size", "16pt"), ("text", "One\nTwo")], "16pt"),
            (&[("text", "One\nTwo"), ("size", "16pt")], "16pt"),
        ] {
            let edit = file.apply(set(props)).unwrap();
            let out = edit.file();
            check(out, SHAPE, "size", size);
            check(out, SHAPE, "color", "#558811");
            assert!(xml(out).contains(events));
            assert!(!xml(out).contains("r1\""));
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(out)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file
                    .batch(&[set(props), set(&[("text", "AB")])], mode)
                    .unwrap();
                check(batch.file(), SHAPE, "size", size);
                check(batch.file(), SHAPE, "color", "#558811");
                assert_eq!(
                    batch
                        .file()
                        .get(SHAPE)
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some("AB")
                );
            }
        }
    }
}

#[test]
fn drawing_labels_are_independent_of_visible_text_and_other_objects() {
    let source = FLAT.replace("<p:notes>",concat!(
        r#"<d:line svg:x1="1cm" svg:y1="1cm" svg:x2="2cm" svg:y2="2cm"/>"#,
        r#"<d:frame p:class="chart"><d:object xlink:href="Object 1/"/></d:frame>"#,
        r#"<d:frame><d:object xlink:href="Object 2/"/></d:frame>"#,
        r#"<d:frame><d:image xlink:href="Pictures/p.png"/><svg:title>Initial</svg:title></d:frame><p:notes>"#))
        .replace("<d:g>", "<d:g><svg:title>Original</svg:title><svg:desc>Before</svg:desc>");
    for file in presentations(&source) {
        let original = file.to_bytes().unwrap();
        check(&file, "/slide[1]/group[1]", "title", "Original");
        for kind in ["group", "connector", "chart", "ole", "picture"] {
            let path = format!("/slide[1]/{kind}[1]");
            let desc = if kind == "picture" {
                "alt"
            } else {
                "description"
            };
            let item = |props: &[(&'static str, &'static str)]| {
                let mut item = set(props);
                item.path = Some(path.clone().into());
                item
            };
            let invalid = item(&[("TiTle", "bad\u{1}text"), ("name", "Other")]);
            let warning = Options::new().unsupported(Unsupported::Warn);
            let error = file.apply_with(&invalid, &warning).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some("TiTle"));
            if kind == "picture" {
                let same = file.apply(item(&[("alt", "Initial")])).unwrap();
                assert_eq!(same.file().to_bytes().unwrap(), original);
            }
            for props in [
                [("title", "New"), (desc, "Initial")],
                [(desc, "Initial"), ("title", "New")],
            ] {
                let edit = file.apply(item(&props)).unwrap();
                let out = edit.file();
                check(out, &path, "title", "New");
                check(out, &path, desc, "Initial");
                let same = out.apply(item(&props)).unwrap();
                assert_eq!(same.file().to_bytes().unwrap(), out.to_bytes().unwrap());
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(out)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    original
                );
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = out
                        .batch(
                            &[item(&[("title", "Other"), (desc, "Other")]), item(&props)],
                            mode,
                        )
                        .unwrap();
                    check(batch.file(), &path, "title", "New");
                    check(batch.file(), &path, desc, "Initial");
                }
            }
        }
        let mut line = set(&[
            ("title", "Object"),
            ("description", "Explanation"),
            ("text", "Visible"),
            ("name", "Arrow"),
        ]);
        line.path = Some("/slide[1]/connector[1]".into());
        let edited = file.apply(line).unwrap();
        check(
            edited.file(),
            "/slide[1]/connector[1]",
            "description",
            "Explanation",
        );
        assert!(xml(edited.file()).contains("Visible"));
    }
}

#[test]
fn replay_restores_labels_to_group_and_connector_slots() {
    let shape = r#"<d:rect svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"/>"#;
    let line = r#"<d:line svg:x1="1cm" svg:y1="1cm" svg:x2="2cm" svg:y2="2cm"><svg:title>Line</svg:title></d:line>"#;
    let data = FLAT.replace(
        "<d:g><d:rect><text:p>Body</text:p></d:rect></d:g>",
        &format!(
            "<d:g><svg:desc>Team</svg:desc>{shape}{shape}</d:g>{}",
            line.repeat(80)
        ),
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for file in presentations(&data) {
        let dump = file.dump().unwrap();
        let atomic = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let best = blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
        for batch in [&atomic, &best] {
            check(batch.file(), "/slide[1]/group[1]", "description", "Team");
            check(batch.file(), "/slide[1]/connector[80]", "title", "Line");
        }
        assert!(best.diagnostics().snapshot_bytes() <= 2 * atomic.diagnostics().snapshot_bytes());
    }
}
