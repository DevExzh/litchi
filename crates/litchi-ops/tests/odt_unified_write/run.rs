use super::{FileFormat, prop, regressions::document, reopen, text};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Props};

const P: &str = "/body/p[1]";
const RUN: &str = "/body/p[1]/r[1]";
const BODY: &str = r#"<text:p><text:span text:style-name="T">one</text:span><text:span text:style-name="T">two</text:span></text:p><text:p>three</text:p>"#;
const STYLE: &str = r#"<style:style style:name="T" style:family="text"><style:text-properties style:font-name-asian="Original" style:font-size-complex="120%" fo:language="de" fo:country="DE"/></style:style>"#;
const SCRIPT: &[(&str, &str)] = &[
    ("font.latin", "Liberation Serif"),
    ("font.ea", "Noto Sans"),
    ("font.cs", "Amiri"),
    ("bold.cs", "false"),
    ("italic.cs", "true"),
    ("size.cs", "17pt"),
    ("lang.latin", "en-GB"),
    ("lang.ea", "zh-Hant-TW"),
    ("lang.cs", "ar-EG"),
    ("charSpacing", "-1pt"),
];

#[test]
fn script_overrides_apply_together_and_round_trip() {
    for path in [RUN, P] {
        for reverse in [false, true] {
            let file = document(STYLE, BODY);
            let before = file.to_bytes().unwrap();
            let mut pairs = vec![
                ("font", "Ignored"),
                ("bold", "true"),
                ("italic", "false"),
                ("size", "12pt"),
            ];
            pairs.extend_from_slice(SCRIPT);
            if reverse {
                pairs.reverse();
            }
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(pairs.iter().copied()));
            let change = file.batch(&[item], BatchMode::Atomic).unwrap();
            let edited = reopen(change.file());
            let again = edited.set(path, Props::from_wire(pairs)).unwrap();
            assert_eq!(again.to_bytes().unwrap(), edited.to_bytes().unwrap());
            let restored = change.patch().inverse().apply(change.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), before);
            let blank = litchi_ops::create(FileFormat::Odt).unwrap();
            let dump = edited.dump().unwrap();
            let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
            for current in [&edited, replay.file()] {
                for &(key, value) in SCRIPT {
                    assert_eq!(
                        prop(current, path, key).as_deref(),
                        Some(value),
                        "{path} {key}"
                    );
                    let same = current.set(path, Props::from_wire([(key, value)])).unwrap();
                    assert_eq!(
                        same.to_bytes().unwrap(),
                        current.to_bytes().unwrap(),
                        "{path} {key}"
                    );
                }
                assert_eq!(prop(current, path, "bold").as_deref(), Some("true"));
                assert_eq!(
                    prop(current, path, "font").as_deref(),
                    Some("Liberation Serif")
                );
                assert_eq!(prop(current, path, "size").as_deref(), Some("12pt"));
                assert_eq!(text(current, P), "onetwo");
            }
            assert_eq!(
                prop(&edited, "/body/p[1]/r[2]", "font.ea").as_deref(),
                Some("Original")
            );
            assert_eq!(prop(&edited, "/body/p[2]", "font.ea"), None);
        }
    }
}

#[test]
fn later_assignments_compare_with_the_staged_script_values() {
    let file = document(STYLE, BODY)
        .set(RUN, Props::from_wire(SCRIPT.iter().copied()))
        .unwrap();
    let other = [
        "Arial", "SimSun", "Arial", "true", "false", "10pt", "de", "ja-JP", "he-IL", "2pt",
    ];
    for (&(key, a), b) in SCRIPT.iter().zip(other) {
        let items = [b, a].map(|value| {
            let mut item = BatchItem::new("set");
            item.path = Some(RUN.into());
            item.props = Some(Props::from_wire([(key, value)]));
            item
        });
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = file.batch(&items, mode).unwrap();
            assert_eq!(prop(changed.file(), RUN, key).as_deref(), Some(a), "{key}");
        }
    }
}

#[test]
fn cloned_style_drops_only_competing_declarations() {
    let source = document("", BODY).to_bytes().unwrap();
    let source=String::from_utf8(source).unwrap().replace("<office:automatic-styles/>",r##"<office:automatic-styles><style:style style:name="T" style:family="text"><style:text-properties style:font-name="A" fo:font-family="B" style:font-name-asian="East" style:font-name-complex="C" style:font-size-complex="120%" style:font-size-rel-complex="2pt" style:use-window-font-color="true" fo:color="#336699" fo:font-weight="bold" style:font-weight-complex="normal" style:text-scale="118%"/></style:style></office:automatic-styles>"##).replace(" style:", " s:").replace("<style:", "<s:").replace("</style:", "</s:").replace("xmlns:style=","xmlns:s=").replace("xmlns:fo=","xmlns:f=").replace("fo:", "f:");
    let file = super::open_bytes(source.into_bytes()).unwrap();
    assert_eq!(prop(&file, RUN, "size.cs"), None);
    let props = Props::from_wire([
        ("font", "A"),
        ("font.ea", "New"),
        ("font.cs", "Complex"),
        ("size.cs", "14pt"),
        ("color", "#336699"),
        ("bold", "true"),
    ]);
    let edited = file.set(RUN, props.clone()).unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    for key in [
        "s:font-name=",
        "s:font-name-asian=",
        "s:font-name-complex=",
        "s:font-size-rel-complex=",
        "s:use-window-font-color=",
    ] {
        assert_eq!(xml.matches(key).count(), 1, "{key} {xml}");
    }
    assert_eq!(xml.matches("s:text-scale=\"118%\"").count(), 2);
    assert_eq!(prop(&edited, RUN, "bold.cs").as_deref(), Some("true"));
    assert_eq!(
        edited.set(RUN, props).unwrap().to_bytes().unwrap(),
        xml.as_bytes()
    );
}

#[test]
fn decorations_keep_their_color_and_script_through_replay() {
    let args = [
        ("dstrike", "true"),
        ("vanish", "true"),
        ("outline", "true"),
        ("shadow", "true"),
        ("emboss", "true"),
        ("imprint", "false"),
        ("vertAlign", "superscript"),
        ("underline.color", "#114455"),
        ("em", "underDot"),
        ("fill", "#558811"),
    ];
    for path in [P, RUN] {
        let pairs = &args[..if path == P { 8 } else { 10 }];
        let base = document("", r#"<text:p><text:span>one</text:span>two</text:p>"#);
        let file = base
            .set(path, Props::from_wire(pairs.iter().rev().copied()))
            .unwrap();
        let dump = file.dump().unwrap();
        let blank = litchi_ops::create(FileFormat::Odt).unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        for f in [&file, replay.file()] {
            assert_eq!(prop(f, path, "underline").as_deref(), Some("true"));
            for &(key, expected) in pairs {
                assert_eq!(
                    prop(f, path, key).as_deref(),
                    Some(expected),
                    "{path} {key}"
                );
            }
            let same = f
                .set(path, Props::from_wire(pairs.iter().copied()))
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), f.to_bytes().unwrap());
        }
    }
}

#[test]
fn conflicting_effects_report_the_spelling_and_warn_applies_the_other_key() {
    let file = document(STYLE, BODY);
    for pairs in [
        [("emboss", "true"), ("ImPrint", "true")],
        [("fill", "#336699"), ("SHADING", "#665533")],
        [("dstrike", "true"), ("STRIKE", "false")],
        [("superscript", "true"), ("VertAlign", "subscript")],
        [("font.ea", "First"), ("FONT.EA", "Second")],
    ] {
        for order in [pairs, [pairs[1], pairs[0]]] {
            let mut item = BatchItem::new("set");
            item.path = Some(RUN.into());
            item.props = Some(Props::from_wire([order[0], order[1], ("italic", "true")]));
            let items = [item];
            let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedProperty,
                "{order:?}"
            );
            assert!(
                order.iter().any(|&(k, _)| Some(k) == err.property_wire()),
                "{err:?}"
            );
            let commit = file
                .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(prop(commit.file(), RUN, "italic").as_deref(), Some("true"));
        }
    }
}

#[test]
fn a_style_switch_must_keep_explicit_script_values_in_either_order() {
    let file = document(
        &format!(
            r#"{STYLE}<style:style style:name="Next" style:family="text"><style:text-properties style:font-name-asian="New"/></style:style>"#
        ),
        BODY,
    );
    for pairs in [
        [("font.ea", "Original"), ("style", "Next")],
        [("style", "Next"), ("font.ea", "Original")],
    ] {
        let switched = file.set(RUN, Props::from_wire(pairs)).unwrap();
        assert_eq!(prop(&switched, RUN, "font.ea").as_deref(), Some("Original"));
        assert_eq!(prop(&switched, RUN, "style").as_deref(), Some("Next"));
    }
    let edited = file
        .set(RUN, Props::from_wire([("font.ea", "New")]))
        .unwrap();
    let all = edited
        .set(
            "/body/p[1]/r[text~=o]",
            Props::from_wire([("font.ea", "New")]),
        )
        .unwrap();
    assert_eq!(
        prop(&all, "/body/p[1]/r[2]", "font.ea").as_deref(),
        Some("New")
    );
}

#[test]
fn changes_keep_unrelated_relief_strike_and_underline_settings() {
    let file = document(
        r##"<style:style style:name="T" style:family="text"><style:text-properties style:font-relief="embossed" style:text-line-through-type="single" style:text-line-through-style="solid" style:text-underline-style="none" style:text-underline-color="#445566" style:rfc-language-tag="en-US" fo:language="en" fo:country="GB" fo:color="#112233" style:use-window-font-color="false"/></style:style>"##,
        BODY,
    );
    let same = file
        .set(RUN, Props::from_wire([("color", "#112233")]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let edited = file
        .set(RUN, Props::from_wire([("lang.latin", "en-US")]))
        .unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"fo:country="US""#));
    let changed = edited
        .set(
            RUN,
            Props::from_wire([
                ("font.cs", "Amiri"),
                ("imprint", "false"),
                ("dstrike", "false"),
                ("underline.color", "#445566"),
            ]),
        )
        .unwrap();
    for (key, value) in [
        ("emboss", "true"),
        ("strike", "true"),
        ("underline", "false"),
    ] {
        assert_eq!(prop(&changed, RUN, key).as_deref(), Some(value));
    }
}

#[test]
fn flat_run_formatting_can_supply_a_missing_style_container() {
    let file = document("", "<text:p>one</text:p>");
    let xml = String::from_utf8(file.to_bytes().unwrap())
        .unwrap()
        .replace("<office:automatic-styles/>", "");
    let flat = super::open_bytes(xml.clone().into_bytes()).unwrap();
    let changed = flat
        .set(RUN, Props::from_wire([("font.cs", "Amiri")]))
        .unwrap();
    assert_eq!(prop(&changed, RUN, "font.cs").as_deref(), Some("Amiri"));
    let mut item = BatchItem::new("add");
    item.kind = Some("run".into());
    item.parent = Some(P.into());
    item.props = Some(Props::from_wire([("text", "two"), ("em", "dot")]));
    let added = flat.batch(&[item], BatchMode::Atomic).unwrap();
    assert_eq!(
        prop(added.file(), "/body/p[1]/r[2]", "em").as_deref(),
        Some("dot")
    );
    assert_eq!(
        added
            .patch()
            .inverse()
            .apply(added.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        xml.as_bytes()
    );
}

#[test]
fn a_new_link_looks_like_a_link() {
    let wire = litchi_ops::NewNode::wire;
    let file = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .add("/body", wire("paragraph"))
        .unwrap()
        .file;
    let link = wire("hyperlink")
        .prop(litchi_ops::Key::wire("url"), "https://example.com/")
        .prop(litchi_ops::Key::wire("text"), "site");
    let file = file.add("/body/p[1]", link).unwrap().file;
    let run = "/body/p[1]/hyperlink[1]/r[1]";
    assert_eq!(text(&file, "/body/p[1]/hyperlink[1]"), "site");
    assert_eq!(prop(&file, run, "color").as_deref(), Some("#0563C1"));
    assert_eq!(prop(&file, run, "underline").as_deref(), Some("true"));

    let plain = wire("hyperlink")
        .prop(litchi_ops::Key::wire("url"), "https://example.com/")
        .prop(litchi_ops::Key::wire("text"), "site")
        .prop(litchi_ops::Key::wire("underline"), "none");
    let file = file.add("/body/p[1]", plain).unwrap().file;
    let run = "/body/p[1]/hyperlink[2]/r[1]";
    assert_eq!(prop(&file, run, "color"), None);
    assert_eq!(prop(&file, run, "underline").as_deref(), Some("false"));
}

#[test]
fn replayed_contents_entries_stay_plain() {
    let source = include_bytes!("../../../../test-data/odf/corpus/writer-table-of-contents.odt");
    let dump = litchi_ops::open_bytes(source.to_vec())
        .unwrap()
        .dump()
        .unwrap();
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let run = "/body/p[2]/hyperlink[1]/r[1]";
    assert!(text(replay.file(), run).starts_with("1. Lorem"));
    assert_eq!(prop(replay.file(), run, "color"), None);
}
