//! Fill, outline and baseline of the glyphs of a text.
use super::three_d::content;
use super::*;
use litchi_ops::PropValue::Null;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

const RUN: &str = "/slide[1]/shape[1]/paragraph[1]/run[1]";
const PARAGRAPH: &str = "/slide[1]/shape[1]/paragraph[1]";

#[test]
fn a_text_fill_is_a_color_a_gradient_or_none() {
    for file in owners(&fixture(SHAPES)) {
        for path in [SHAPE, RUN] {
            for (key, text) in [
                ("textFill", "linear;FF0000;0000FF;45"),
                ("textGradient", "FF0000@0,00FF00@30,0000FF@100,angle=90deg"),
                ("textFill", "none"),
            ] {
                let set = file.set(path, props! { Key::wire(key) => text }).unwrap();
                assert_eq!(value(&set, path, "textFill").as_deref(), Some(text));
                assert_eq!(value(&set, path, "color"), None);
                assert_reapply(&set.to_bytes().unwrap(), path, "textFill");
                let back = set
                    .set(path, props! { Key::wire("textFill") => Null })
                    .unwrap();
                assert_eq!(content(&back), content(&file));
            }
            let solid = file
                .set(path, props! { Key::wire("textFill") => "FF0000" })
                .unwrap();
            assert_eq!(value(&solid, path, "color").as_deref(), Some("#FF0000"));
            assert_eq!(value(&solid, path, "textFill"), None);
            let error = file
                .set(
                    path,
                    props! { Key::wire("color") => "red", Key::wire("textFill") => "none" },
                )
                .unwrap_err();
            assert_eq!(error.property_wire(), Some("textFill"));
            for (text, code) in [
                ("radial:FF0000-0000FF", Code::UnsupportedProperty),
                ("80FF0000-0000FF", Code::UnsupportedProperty),
                ("stripes", Code::InvalidValue),
            ] {
                let error = file
                    .set(path, props! { Key::wire("textFill") => text })
                    .unwrap_err();
                assert_eq!(error.code(), code, "{text}: {error}");
                if code == Code::UnsupportedProperty {
                    assert_eq!(error.property_wire(), Some("textFill"));
                }
            }
        }
    }
}

#[test]
fn a_text_outline_has_a_width_and_a_color() {
    for file in owners(&fixture(SHAPES)) {
        for path in [SHAPE, RUN] {
            for (input, whole, width, color) in [
                (
                    "0.5pt:FF0000",
                    "0.5pt:#FF0000",
                    Some("0.5pt"),
                    Some("#FF0000"),
                ),
                ("2pt", "2pt", Some("2pt"), None),
                ("accent1", "accent1", None, Some("accent1")),
                ("#FF000080", "#FF000080", None, Some("#FF000080")),
                ("true", "true", None, None),
            ] {
                let set = file
                    .set(path, props! { Key::wire("textOutline") => input })
                    .unwrap();
                let read = |key| value(&set, path, key);
                assert_eq!(read("textOutline").as_deref(), Some(whole));
                assert_eq!(read("textOutline.width").as_deref(), width);
                assert_eq!(read("textOutline.color").as_deref(), color);
                assert_reapply(&set.to_bytes().unwrap(), path, "textOutline");
                for gone in [Null, "none".into(), "false".into()] {
                    let back = set
                        .set(path, props! { Key::wire("textOutline") => gone })
                        .unwrap();
                    assert_eq!(content(&back), content(&file));
                }
            }
            let parts = file
                .set(path, props! { Key::wire("textOutline.width") => "1pt" })
                .unwrap()
                .set(path, props! { Key::wire("textOutline.color") => "00FF00" })
                .unwrap();
            assert_eq!(
                value(&parts, path, "textOutline").as_deref(),
                Some("1pt:#00FF00")
            );
            assert!(slide_xml(&parts).contains(
                r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>"#
            ));
            let same = props! {
                Key::wire("textOutline") => "1pt:00FF00",
                Key::wire("textOutline.width") => "1pt",
                Key::wire("textOutline.color") => "00FF00"
            };
            assert_eq!(content(&file.set(path, same).unwrap()), content(&parts));
            for (other, text) in [("textOutline.width", "2pt"), ("textOutline.color", "red")] {
                for whole_first in [true, false] {
                    let mut assigned = Props::new();
                    let whole = (Key::wire("textOutline"), "1pt:00FF00");
                    let part = (Key::wire(other), text);
                    let (a, b) = if whole_first {
                        (whole, part)
                    } else {
                        (part, whole)
                    };
                    assigned.push(a.0, a.1);
                    assigned.push(b.0, b.1);
                    let error = file.set(path, assigned).unwrap_err();
                    assert_eq!(error.code(), Code::UnsupportedProperty);
                }
            }
        }
    }
}

#[test]
fn the_rest_of_an_outline_stays() {
    let line = r#"<a:ln w="9525" cap="rnd"><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:prstDash val="dash"/></a:ln>"#;
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        replace(
            xml,
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
            &format!(r#"<a:rPr lang="en-US" dirty="0" smtClean="0">{line}<a:effectLst/></a:rPr>"#),
        )
    });
    let file = open_bytes(bytes.clone()).unwrap();
    assert_reapply(&bytes, RUN, "textOutline");
    let set = file
        .set(RUN, props! { Key::wire("textOutline.width") => "1pt" })
        .unwrap();
    assert!(slide_xml(&set).contains(r#"cap="rnd""#));
    assert!(slide_xml(&set).contains(r#"<a:prstDash val="dash"/></a:ln><a:effectLst/>"#));
    let color = set
        .set(RUN, props! { Key::wire("textFill") => "FF0000-0000FF" })
        .unwrap();
    assert!(slide_xml(&color).contains("</a:ln><a:gradFill>"));
    assert!(slide_xml(&color).contains("</a:gradFill><a:effectLst/>"));
}

#[test]
fn raised_and_lowered_text_is_a_baseline() {
    for file in owners(&fixture(SHAPES)) {
        for path in [RUN, SHAPE, PARAGRAPH, CELL] {
            // Read the baseline of the run the target holds.
            let read = |file: &File| match path {
                CELL => value(file, CELL, "baseline"),
                _ => value(file, RUN, "baseline"),
            };
            let before = read(&file);
            for (key, expected) in [("superscript", "30%"), ("subscript", "-25%")] {
                let set = file.set(path, props! { Key::wire(key) => true }).unwrap();
                assert_eq!(read(&set).as_deref(), Some(expected), "{path}");
                let again = set.set(path, props! { Key::wire(key) => true }).unwrap();
                assert!(again.to_bytes().unwrap() == set.to_bytes().unwrap());
                let back = set.set(path, props! { Key::wire(key) => false }).unwrap();
                assert_eq!(read(&back), before);
                assert_eq!(content(&back), content(&file), "{path}");
            }
            let error = file
                .set(
                    path,
                    props! { Key::wire("subscript") => true, Key::wire("superscript") => true },
                )
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
        }
    }
}

#[test]
fn paragraphs_and_cells_take_an_outline() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    for path in [PARAGRAPH, CELL] {
        let set = file
            .set(path, props! { Key::wire("textOutline") => "1pt:FF0000" })
            .unwrap();
        assert!(slide_xml(&set).contains(r#"<a:ln w="12700">"#), "{path}");
        let back = set
            .set(path, props! { Key::wire("textOutline") => "none" })
            .unwrap();
        assert_eq!(content(&back), content(&file), "{path}");
    }
}

#[test]
fn new_text_takes_the_glyph_properties() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let keys = [
        ("textOutline", "1pt:#FF0000"),
        ("textFill", "linear;FF0000;0000FF;45"),
    ];
    for (parent, kind) in [("/slide[1]", "shape"), (PARAGRAPH, "run")] {
        let mut node = NewNode::wire(kind)
            .prop(Key::wire("text"), "new")
            .prop(Key::wire("superscript"), true);
        if kind == "shape" {
            node = node
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("height"), "1in");
        }
        for (key, text) in keys {
            node = node.prop(Key::wire(key), text);
        }
        let added = file.add(parent, node).unwrap();
        let path = added.path.to_string();
        for (key, text) in keys {
            assert_eq!(value(&added.file, &path, key).as_deref(), Some(text));
        }
        assert!(slide_xml(&added.file).contains(r#"baseline="30000""#));
    }
}

#[test]
fn refused_glyph_keys_are_skipped_by_their_spelling() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    let file = open_bytes(fixture(SHAPES)).unwrap();
    for path in [SHAPE, RUN] {
        for (key, text) in [
            ("TextGradient", "radial:FF0000-0000FF"),
            ("textoutline", "accent1+lumMod50"),
            ("textOutline.COLOR", "accent1+lumMod50"),
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([(key, text), ("bold", "true")]));
            let saved = file.apply_with(&item, &warn).unwrap();
            assert_eq!(saved.value().warnings.len(), 1);
            assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
            assert_eq!(value(saved.file(), path, "bold").as_deref(), Some("true"));
        }
    }
}

/// Apply `props` in warning mode as one edit and in both kinds of batch.
/// The property `skipped` alone is skipped.
fn skips(file: &File, path: &str, props: &[(&'static str, &'static str)], skipped: &str) -> File {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    let warn = Options::new().unsupported(Unsupported::Warn);
    let one = file.apply_with(&item, &warn).unwrap();
    let names = |applied: &litchi_ops::batch::Applied| -> Vec<Option<String>> {
        let names = applied.warnings.iter();
        names
            .map(|w| w.property_wire().map(str::to_owned))
            .collect()
    };
    assert_eq!(names(one.value()), [Some(skipped.to_owned())], "{props:?}");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let many = file.batch_with([&item], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &many.value()[0] else {
            panic!("the other property is supported");
        };
        assert_eq!(names(applied), [Some(skipped.to_owned())], "{props:?}");
        assert!(many.file().to_bytes().unwrap() == one.file().to_bytes().unwrap());
    }
    one.file().clone()
}

const GLYPHS: [(&str, &str); 5] = [
    ("textOutline", "1pt:FF0000"),
    ("textOutline.color", "FF0000"),
    ("textOutline.width", "2pt"),
    ("superscript", "true"),
    ("subscript", "true"),
];

#[test]
fn a_new_text_of_a_paragraph_is_skipped_beside_a_glyph_key() {
    for file in owners(&fixture(SHAPES)) {
        for glyph in GLYPHS {
            for props in [[("text", "x"), glyph], [glyph, ("text", "x")]] {
                let error = file.set(PARAGRAPH, Props::from_wire(props)).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some("text"));
                let next = skips(&file, PARAGRAPH, &props, "text");
                let alone = file.set(PARAGRAPH, Props::from_wire([glyph])).unwrap();
                assert!(next.to_bytes().unwrap() == alone.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn parts_that_contradict_the_whole_outline_can_be_skipped() {
    let whole = ("textOutline", "1pt:FF0000");
    for file in owners(&fixture(SHAPES)) {
        for path in [SHAPE, PARAGRAPH, RUN] {
            for (whole, part) in [
                (whole, ("textOutline.width", "2pt")),
                (whole, ("textOutline.width", "none")),
                (whole, ("textOutline.color", "00FF00")),
                (whole, ("textOutline.color", "none")),
                (("textOutline", "none"), ("textOutline.width", "2pt")),
                (("textOutline", "none"), ("textOutline.color", "00FF00")),
                (("textOutline", "1pt:none"), ("textOutline.color", "00FF00")),
            ] {
                // The later of the two gives way.
                for props in [[whole, part], [part, whole]] {
                    let next = skips(&file, path, &props, props[1].0);
                    let alone = file.set(path, Props::from_wire([props[0]])).unwrap();
                    assert!(next.to_bytes().unwrap() == alone.to_bytes().unwrap());
                }
            }
            // Parts that repeat the whole agree with it.
            let same = [
                whole,
                ("textOutline.width", "1pt"),
                ("textOutline.color", "FF0000"),
            ];
            file.set(path, Props::from_wire(same)).unwrap();
        }
    }
}

#[test]
fn an_outline_without_its_last_part_is_gone() {
    for file in owners(&fixture(SHAPES)) {
        for (key, text) in [
            ("textOutline.color", "FF0000"),
            ("textOutline.width", "1pt"),
        ] {
            let set = file.set(RUN, Props::from_wire([(key, text)])).unwrap();
            let back = set.set(RUN, Props::from_wire([(key, "none")])).unwrap();
            assert_eq!(value(&back, RUN, "textOutline"), None);
            assert_eq!(content(&back), content(&file));
        }
    }
}

#[test]
fn a_property_of_runs_alone_leaves_a_raised_shape_text_alone() {
    for file in owners(&fixture(SHAPES)) {
        let props = [("superscript", "true"), ("baseline", "30%")];
        let next = skips(&file, SHAPE, &props, "baseline");
        assert_eq!(value(&next, RUN, "baseline").as_deref(), Some("30%"));
    }
}

#[test]
fn a_dump_warns_about_glyph_paint_it_leaves_out() {
    let run = "<a:rPr lang=\"en-US\"><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"><a:alpha val=\"50000\"/></a:srgbClr></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill></a:rPr>";
    let warns = |bytes: &[u8]| {
        let dump = owners(bytes).next().unwrap().dump().unwrap();
        let mut warnings = dump.warnings().iter();
        warnings.any(|w| w.to_string().contains("shape paint"))
    };
    let mut file = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
    if file.query("slide").unwrap().count() == 0 {
        file = file.add("/", NewNode::wire("slide")).unwrap().file;
    }
    let props = [("text", "words"), ("width", "4cm"), ("height", "2cm")];
    let node = props
        .iter()
        .fold(NewNode::wire("shape"), |node, (key, text)| {
            node.prop(Key::wire(*key), *text)
        });
    let bytes = file
        .add("/slide[1]", node)
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    let painted = edit_part(&bytes, SLIDE, |xml| {
        let at = xml.find("<a:t>").unwrap();
        let start = xml[..at].rfind("<a:r>").unwrap() + "<a:r>".len();
        [&xml[..start], run, &xml[at..]].concat()
    });
    assert_eq!((warns(&bytes), warns(&painted)), (false, true));
}
