//! Text entry and frame formatting share the same DrawingML body on all three owners.
use super::{SHAPE, SLIDE, assert_reapply, edit_part, fixture, open_bytes, slide_xml, value};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
};

const SAMPLE: &str = "ooxml/pptx/sample.pptx";
const RECTANGLE: &str = "libreoffice-core/sd/qa/unit/data/pptx/tdf89064.pptx";
const MASTER: &str = "/slideMaster[1]/shape[1]";
const LAYOUT: &str = "/slideMaster[1]/slideLayout[1]/placeholder[1]";

fn set<'a>(path: &'a str, props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

#[test]
fn text_entry_uses_the_empty_paragraph_format_and_preserves_source() {
    for (part, path) in [
        (SLIDE, SHAPE),
        ("/ppt/slideMasters/slideMaster1.xml", MASTER),
        ("/ppt/slideLayouts/slideLayout1.xml", LAYOUT),
    ] {
        let bytes = edit_part(&fixture(SAMPLE), part, |xml| {
            let first = xml.find("<p:txBody>").unwrap();
            let last = xml.find("</p:txBody>").unwrap() + "</p:txBody>".len();
            let mut xml = xml.to_owned();
            xml.replace_range(first..last, r#"<p:extLst><p:ext uri="keep"/></p:extLst>"#);
            xml
        });
        let file = open_bytes(bytes.clone()).unwrap();
        let before = slide_xml(&file);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file
                .batch(
                    [
                        set(path, Props::from_wire([("margin", "4pt")])),
                        set(
                            path,
                            Props::from_wire([("bold", "true"), ("align", "right")]),
                        ),
                        set(path, Props::from_wire([("text", "A & B")])),
                        set(
                            path,
                            Props::from_wire([("wrap", "false"), ("columns", "2")]),
                        ),
                        set(path, Props::from_wire([("columns", "1")])),
                        set(path, Props::from_wire([("columns", "2")])),
                    ],
                    mode,
                )
                .unwrap_or_else(|e| panic!("{path} {mode:?}: {e}"));
            let updated = commit.file().to_bytes().unwrap();
            let after = open_bytes(updated.clone()).unwrap();
            assert_eq!(
                after.get(path).unwrap().view().text().unwrap().as_deref(),
                Some("A & B")
            );
            for (key, wanted) in [
                ("bold", "true"),
                ("align", "right"),
                ("wrap", "false"),
                ("columns", "2"),
            ] {
                assert_eq!(
                    value(&after, path, key).as_deref(),
                    Some(wanted),
                    "{path} {key}"
                );
                assert_reapply(&updated, path, key);
            }
            if path == SHAPE {
                assert!(
                    slide_xml(&after)
                        .contains(r#"</p:txBody><p:extLst><p:ext uri="keep"/></p:extLst>"#)
                );
            } else {
                assert_eq!(slide_xml(&after), before);
            }
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}

#[test]
fn bodyless_rectangle_takes_text_and_formatting_in_either_order() {
    let file = open_bytes(fixture(RECTANGLE)).unwrap();
    let mut props = [("text", "Hi"), ("bold", "true")];
    for _ in 0..2 {
        let changed = file.set(SHAPE, Props::from_wire(props)).unwrap();
        assert_eq!(value(&changed, SHAPE, "bold").as_deref(), Some("true"));
        let bytes = changed.to_bytes().unwrap();
        assert!(
            changed
                .set(SHAPE, Props::from_wire(props))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        props.reverse();
    }
}

#[test]
fn master_and_layout_frame_settings_do_not_override_the_slide() {
    let file = open_bytes(fixture(SAMPLE)).unwrap();
    for path in [MASTER, LAYOUT] {
        let props = [
            ("margin", "10pt"),
            ("valign", "bottom"),
            ("autoFit", "none"),
            ("columns", "2"),
            ("wrap", "false"),
        ];
        let changed = file
            .set(path, Props::from_wire(props))
            .unwrap_or_else(|e| panic!("{path}: {e}"));
        let bytes = changed.to_bytes().unwrap();
        assert_eq!(slide_xml(&file), slide_xml(&changed));
        for (key, _) in props {
            assert_reapply(&bytes, path, key);
        }
        let mixed = set(
            path,
            Props::from_wire([("NaMe", "other"), ("wrap", "false")]),
        );
        let warned = file
            .apply_with(&mixed, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(warned.value().warnings[0].property_wire(), Some("NaMe"));
        assert_eq!(value(warned.file(), path, "wrap").as_deref(), Some("false"));
        let bad = set(
            path,
            Props::from_wire([("CoLuMnS", "17"), ("wrap", "false")]),
        );
        assert_eq!(
            file.apply_with(&bad, &Options::new().unsupported(Unsupported::Warn))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn lines_name_the_text_key_and_allow_other_changes_in_warning_mode() {
    let bytes = edit_part(&fixture(RECTANGLE), SLIDE, |s| {
        s.replacen("prst=\"rect\"", "prst=\"line\"", 1)
    });
    let file = open_bytes(bytes).unwrap();
    for key in ["BoLd", "WrAp", "TeXt"] {
        let item = set(SHAPE, Props::from_wire([(key, "true"), ("fill", "123456")]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let batch = file.batch_with([item.clone()], &options).unwrap();
            let ItemResult::Applied(applied) = &batch.value()[0] else {
                panic!("{:?}", batch.value())
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            let changed = slide_xml(batch.file());
            assert!(changed.contains("123456") && !changed.contains("txBody"));
        }
    }
}

#[test]
fn formatting_only_replays_on_a_fresh_empty_placeholder() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    let slide = blank
        .add("/", litchi_ops::NewNode::wire("slide"))
        .unwrap()
        .file;
    let bytes = edit_part(&slide.to_bytes().unwrap(), SLIDE, |s| {
        s.replacen("<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>", "", 1)
    });
    let deck = open_bytes(bytes)
        .unwrap()
        .set(SHAPE, Props::from_wire([("bold", "true")]))
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let dump = deck.dump().unwrap();
        let copy = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(value(copy.file(), SHAPE, "bold").as_deref(), Some("true"));
    }
    let edited = deck
        .set(MASTER, Props::from_wire([("columns", "2")]))
        .unwrap();
    assert!(
        edited
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("slide masters and layouts"))
    );
}

#[test]
fn design_text_defaults_reach_slide_runs_without_replacing_local_format() {
    let mut deck = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    for _ in 0..2 {
        deck = deck
            .add(
                "/",
                litchi_ops::NewNode::wire("slide")
                    .prop(litchi_ops::Key::wire("layout"), "Title and Content")
                    .prop(litchi_ops::Key::wire("title"), "Title")
                    .prop(litchi_ops::Key::wire("text"), "Body"),
            )
            .unwrap()
            .file;
    }
    let bytes = deck
        .set("/slide[2]/shape[1]", Props::from_wire([("size", "17pt")]))
        .unwrap()
        .to_bytes()
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let deck = open_bytes(bytes.clone()).unwrap();
        let edits = [
            set(
                MASTER,
                Props::from_wire([("size", "24pt"), ("bold", "true")]),
            ),
            set(
                "/slideMaster[1]/shape[2]",
                Props::from_wire([("size", "21pt")]),
            ),
            set(
                "/slideLayout[2]/shape[2]",
                Props::from_wire([("align", "right"), ("italic", "true")]),
            ),
        ];
        let batch = deck.batch(edits.clone(), mode).unwrap();
        let result = batch.file().to_bytes().unwrap();
        let read = open_bytes(result.clone()).unwrap();
        assert_eq!(slide_xml(&read), slide_xml(&deck));
        for (path, key, want) in [
            ("/slide[1]/shape[1]/run[1]", "effective.size", "24pt"),
            ("/slide[2]/shape[1]/run[1]", "size", "17pt"),
            ("/slide[1]/shape[1]/run[1]", "effective.bold", "true"),
            ("/slide[1]/shape[2]/run[1]", "effective.size", "21pt"),
            ("/slide[1]/shape[2]/run[1]", "effective.italic", "true"),
            ("/slide[1]/shape[2]/run[1]", "effective.align", "right"),
        ] {
            assert_eq!(
                value(&read, path, key).as_deref(),
                Some(want),
                "{path} {key}"
            );
        }
        assert!(read.batch(edits, mode).unwrap().file().to_bytes().unwrap() == result);
        assert!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn ambiguous_layout_defaults_leave_frame_settings_writable() {
    let bytes = edit_part(
        &fixture(SAMPLE),
        "/ppt/slideLayouts/slideLayout2.xml",
        |xml| {
            xml.replacen(
                "<a:lstStyle/>",
                "<a:lstStyle><a:lvl1pPr/><a:lvl1pPr/></a:lstStyle>",
                1,
            )
        },
    );
    let file = open_bytes(bytes.clone()).unwrap();
    let path = "/slideLayout[2]/shape[1]";
    for props in [
        [("BoLd", "true"), ("text", "Sample")],
        [("text", "Sample"), ("BoLd", "true")],
    ] {
        let item = set(path, Props::from_wire(props));
        let result = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some("BoLd"));
        assert_eq!(
            result
                .file()
                .get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Sample")
        );
    }
    for props in [
        [("BoLd", "true"), ("margin", "5pt")],
        [("margin", "5pt"), ("BoLd", "true")],
    ] {
        let item = set(path, Props::from_wire(props));
        let options = Options::new().unsupported(Unsupported::Warn);
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("BoLd"));
        let single = file.apply_with(&item, &options).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some("BoLd"));
        assert_eq!(value(single.file(), path, "margin").as_deref(), Some("5pt"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file
                .batch_with([item.clone()], &options.mode(mode))
                .unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("expected the margin to be applied")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some("BoLd"));
            assert!(result.file().to_bytes().unwrap() == single.file().to_bytes().unwrap());
        }
    }
}

#[test]
fn empty_text_box_retains_character_format_in_the_paragraph_mark() {
    for body in ["<a:p/>", r#"<a:p><a:endParaRPr lang="en-US"/></a:p>"#] {
        let bytes = edit_part(&fixture(SAMPLE), SLIDE, |s| {
            let start = s.find("<p:sp>").unwrap();
            let end = s[start..].find("</p:sp>").unwrap() + start;
            let mut xml = s.to_owned();
            xml.replace_range(start..end, &format!(r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Empty"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{body}</p:txBody>"#));
            xml
        });
        let file = open_bytes(bytes.clone()).unwrap();
        let format = set(
            SHAPE,
            Props::from_wire([("bold", "true"), ("size", "24pt")]),
        );
        let changed = file.apply(&format).unwrap();
        assert!(changed.value().changed);
        let result = changed.file().to_bytes().unwrap();
        let reopened = open_bytes(result.clone()).unwrap();
        assert_eq!(value(&reopened, SHAPE, "bold").as_deref(), Some("true"));
        assert_reapply(&result, SHAPE, "size");
        assert!(slide_xml(&reopened).contains("endParaRPr"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([format.clone(), format.clone()], mode).unwrap();
            assert!(batch.file().to_bytes().unwrap() == result);
            assert!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}

#[test]
fn dump_reports_only_the_omitted_placeholder_settings() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    let deck = blank
        .add(
            "/",
            litchi_ops::NewNode::wire("slide").prop(litchi_ops::Key::wire("title"), "Keep"),
        )
        .unwrap()
        .file;
    let original = deck.dump().unwrap();
    assert!(
        !original
            .warnings()
            .iter()
            .any(|w| w.message().contains("text frames and drawings")
                || matches!(w.property_wire(), Some("margin" | "valign")))
    );
    let trivia = edit_part(
        &deck.to_bytes().unwrap(),
        "/ppt/slideLayouts/slideLayout2.xml",
        |xml| xml.replacen("<p:spTree>", "<p:spTree><!--layout-->", 1),
    );
    assert!(
        !open_bytes(trivia)
            .unwrap()
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("text frames and drawings"))
    );
    for (key, val) in [("margin", "8pt"), ("valign", "bottom")] {
        let changed = deck.set(SHAPE, Props::from_wire([(key, val)])).unwrap();
        let dump = changed.dump().unwrap();
        let frames = dump
            .warnings()
            .iter()
            .filter_map(|w| w.property_wire())
            .filter(|k| matches!(*k, "margin" | "valign"))
            .collect::<Vec<_>>();
        assert_eq!(frames, [key]);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let restored = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(
                restored
                    .file()
                    .get(SHAPE)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("Keep")
            );
        }
    }
    let customized = deck
        .set(LAYOUT, Props::from_wire([("margin", "9pt")]))
        .unwrap();
    assert!(
        customized
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("text frames and drawings"))
    );
}

#[test]
fn matching_sample_text_only_changes_an_explicit_conflicting_style() {
    let bytes = edit_part(
        &fixture(SAMPLE),
        "/ppt/slideMasters/slideMaster1.xml",
        |xml| xml.replacen("<a:rPr ", r#"<a:rPr sz="2400" "#, 1),
    );
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(value(&file, MASTER, "size").as_deref(), Some("24pt"));
    assert_reapply(&bytes, MASTER, "lang");
    let bytes = edit_part(&bytes, "/ppt/slideMasters/slideMaster1.xml", |xml| {
        xml.replacen(
            r#"<a:defRPr sz="4400""#,
            r#"<a:defRPr lang="fr-FR" sz="4400""#,
            1,
        )
    });
    let file = open_bytes(bytes.clone()).unwrap();
    let updated = file
        .set(
            MASTER,
            Props::from_wire([("size", "24pt"), ("lang", "en-US")]),
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    assert!(updated != bytes);
    let package = litchi_opc::OpcPackage::from_bytes(&updated, Default::default()).unwrap();
    let part = package
        .get_part(&litchi_opc::PackURI::new("/ppt/slideMasters/slideMaster1.xml").unwrap())
        .unwrap();
    let title = std::str::from_utf8(part.blob())
        .unwrap()
        .split_once("<p:titleStyle>")
        .unwrap()
        .1
        .split_once("</p:titleStyle>")
        .unwrap()
        .0;
    assert!(title.contains(r#"sz="2400""#), "{title}");
    assert!(title.contains(r#"lang="en-US""#), "{title}");
    assert_reapply(&updated, MASTER, "lang");
    assert_reapply(&updated, MASTER, "size");
}

#[test]
fn master_placeholder_with_its_own_list_style_still_reaches_the_slides() {
    // Google Slides writes the defaults into the master placeholder. They
    // override the master's text styles.
    let style = r#"<a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="3000"/></a:lvl1pPr></a:lstStyle>"#;
    let bytes = edit_part(
        &fixture(SAMPLE),
        "/ppt/slideMasters/slideMaster1.xml",
        |xml| {
            xml.replacen("<a:lstStyle/>", style, 1)
                .replacen("<a:rPr ", r#"<a:rPr sz="2400" "#, 1)
        },
    );
    let file = open_bytes(bytes).unwrap();
    assert_eq!(
        value(&file, SHAPE, "effective.size").as_deref(),
        Some("30pt")
    );
    // The sample text of the master already has the wanted size.
    assert_eq!(value(&file, MASTER, "size").as_deref(), Some("24pt"));
    let item = set(
        MASTER,
        Props::from_wire([("size", "24pt"), ("align", "right")]),
    );
    let changed = file.apply(&item).unwrap();
    assert!(changed.value().changed);
    let changed = changed.file();
    for (key, want) in [("effective.size", "24pt"), ("effective.align", "right")] {
        assert_eq!(value(changed, SHAPE, key).as_deref(), Some(want), "{key}");
    }
    assert_eq!(slide_xml(changed), slide_xml(&file));
    assert!(!changed.apply(&item).unwrap().value().changed);
}
