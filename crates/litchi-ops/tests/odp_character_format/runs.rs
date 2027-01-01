//! Insertion keeps adjacent runs, styles and the original bytes on undo.
use super::{FIRST, prop, reopen, text_fixture};
use litchi_ops::{Code, Key, NewNode, Placement, props};

const P: &str = "/slide[1]/shape[1]/paragraph[1]";

#[test]
fn insert_format_and_undo() {
    let file = text_fixture(
        "",
        r#"<text:p text:style-name="P1">A<text:span>B</text:span></text:p><text:p/>"#,
    );
    let path = "/slide[1]/shape[1]/paragraph[1]/run[2]";
    let commit = file
        .edit(|tx| {
            tx.add(
                P,
                NewNode::wire("r")
                    .at(Placement::after(FIRST).unwrap())
                    .prop(Key::wire("text"), " & <X> ")
                    .prop(Key::wire("font"), "Arial")
                    .prop(Key::wire("size"), "18pt")
                    .prop(Key::wire("bold"), false)
                    .prop(Key::wire("italic"), true)
                    .prop(Key::wire("underline"), "single")
                    .prop(Key::wire("color"), "123456")
                    .prop(Key::wire("cap"), "small")
                    .prop(Key::wire("lang"), "de-DE")
                    .prop(Key::wire("highlight"), "F0BA12")
                    .prop(Key::wire("kern"), 1200)
                    .prop(Key::wire("spacing"), 1.5)
                    .prop(Key::wire("superscript"), true),
            )?;
            tx.set(path, props! {Key::wire("italic")=>true})?;
            Ok(())
        })
        .unwrap();
    let saved = reopen(commit.file());
    assert_eq!(
        saved.get(P).unwrap().view().text().unwrap().as_deref(),
        Some("A & <X> B")
    );
    assert_eq!(prop(&saved, FIRST, "bold").as_deref(), Some("true"));
    assert_eq!(
        prop(&saved, "/slide[1]/shape[1]/p[1]/r[3]", "bold").as_deref(),
        Some("true")
    );
    for (key, want) in [
        ("font", "Arial"),
        ("size", "18pt"),
        ("bold", "false"),
        ("italic", "true"),
        ("underline", "true"),
        ("color", "#123456"),
        ("cap", "small"),
        ("lang", "de-DE"),
        ("highlight", "#F0BA12"),
        ("kern", "1200"),
        ("spacing", "1.5"),
        ("superscript", "true"),
        ("subscript", "false"),
    ] {
        assert_eq!(prop(&saved, path, key).as_deref(), Some(want), "{key}");
        assert_eq!(
            saved
                .set(path, props! {Key::wire(key)=>want})
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap(),
            "{key}"
        );
    }
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    let added = file
        .add(
            "/slide[1]/shape[1]/p[2]",
            NewNode::wire("run").prop(Key::wire("text"), "new"),
        )
        .unwrap();
    assert_eq!(
        added.path.to_string(),
        "/slide[1]/shape[1]/paragraph[2]/run[1]"
    );
    assert_eq!(
        added
            .file
            .get(added.path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("new")
    );
}

#[test]
fn check_run_input_and_placement() {
    let file = text_fixture("", "<text:p>A</text:p><text:p>B</text:p>");
    for (new, expected) in [
        (
            NewNode::wire("run").prop(Key::wire("text"), "a\nb"),
            Code::InvalidValue,
        ),
        (
            NewNode::wire("run").prop(Key::wire("align"), "left"),
            Code::UnsupportedProperty,
        ),
        (
            NewNode::wire("run").at(Placement::before("/slide[1]/shape[1]/p[2]/r[1]").unwrap()),
            Code::InvalidArgument,
        ),
    ] {
        assert_eq!(file.add(P, new).map(drop).unwrap_err().code(), expected);
    }
}

#[test]
fn unsupported_run_values_and_conflicts_name_the_callers_key() {
    use litchi_ops::{
        BatchItem, BatchMode, ItemResult, Props,
        batch::{Options, Unsupported},
    };
    let file = text_fixture("", "<text:p>ABC</text:p>");
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (first, key, value, code) in [
        (
            ("bold", "true"),
            "Color",
            "#11223344",
            Code::UnsupportedProperty,
        ),
        (
            ("bold", "true"),
            "HighLight",
            "80112233",
            Code::UnsupportedProperty,
        ),
        (
            ("bold", "true"),
            "Underline",
            "double",
            Code::UnsupportedProperty,
        ),
        (
            ("bold", "true"),
            "Font",
            "O'Connell",
            Code::UnsupportedProperty,
        ),
        (("bold", "true"), "KeRn", "1500", Code::UnsupportedProperty),
        (("bold", "true"), "KERN", "400001", Code::InvalidValue),
        (("bold", "true"), "kern", "-1", Code::InvalidValue),
        (
            ("kerning", "false"),
            "Kern",
            "1200",
            Code::UnsupportedProperty,
        ),
        (
            ("kern", "1200"),
            "Kerning",
            "false",
            Code::UnsupportedProperty,
        ),
        (
            ("superscript", "true"),
            "Subscript",
            "true",
            Code::UnsupportedProperty,
        ),
        (
            ("baseline", "12%"),
            "Superscript",
            "true",
            Code::UnsupportedProperty,
        ),
    ] {
        let mut cmd = BatchItem::new("set");
        cmd.path = Some(FIRST.into());
        cmd.props = Some(Props::from_wire([first, (key, value), ("italic", "true")]));
        let error = file.apply(&cmd).unwrap_err();
        assert_eq!(error.code(), code, "{error}");
        assert_eq!(error.property_wire(), Some(key));
        let single = file.apply_with(&cmd, &warn);
        let batch = [cmd];
        let atomic = file.batch_with(&batch, &warn);
        let best = file
            .batch_with(&batch, &warn.mode(BatchMode::BestEffort))
            .unwrap();
        if code == Code::UnsupportedProperty {
            let commit = single.unwrap();
            assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            for result in [commit.file(), atomic.unwrap().file(), best.file()] {
                assert_eq!(prop(result, FIRST, "italic").as_deref(), Some("true"));
                assert_eq!(prop(result, FIRST, first.0).as_deref(), Some(first.1));
            }
            assert!(
                matches!(&best.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
            );
        } else {
            assert_eq!(single.unwrap_err().code(), code);
            assert_eq!(atomic.unwrap_err().item(), Some(0));
            assert!(matches!(&best.value()[0], ItemResult::Failed(_)));
        }
    }
}

#[test]
fn point_sizes_reported_from_powerpoint_inches_are_exact_noops() {
    let file = super::styled_run(
        r#"fo:font-size="0.30556in" style:font-size-asian="0.30556in" style:font-size-complex="0.30556in""#,
    );
    let size = prop(&file, FIRST, "size").unwrap();
    assert_eq!(size, "22pt");
    let same = file.set(FIRST, props! {Key::wire("size")=>size}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn an_inactive_script_does_not_reset_the_baseline() {
    let file = super::styled_run("")
        .set(FIRST, props! {Key::wire("baseline")=>"22"})
        .unwrap();
    for fields in [
        props! {Key::wire("subscript")=>false,Key::wire("bold")=>true},
        props! {Key::wire("bold")=>true,Key::wire("subscript")=>false},
    ] {
        let edited = file.set(FIRST, fields).unwrap();
        assert_eq!(prop(&edited, FIRST, "baseline").as_deref(), Some("22%"));
    }
}

#[test]
fn powerpoint_underline_type_must_agree_with_the_style() {
    let file =
        super::styled_run(r#"style:text-underline-style="solid" style:text-underline-type="none""#);
    let repaired = file
        .set(FIRST, props! {Key::wire("underline")=>true})
        .unwrap();
    assert!(
        String::from_utf8(repaired.to_bytes().unwrap())
            .unwrap()
            .contains(r#"style:text-underline-type="single""#)
    );
    let same = repaired
        .set(FIRST, props! {Key::wire("underline")=>true})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), repaired.to_bytes().unwrap());
}

#[test]
fn kerning_switch_round_trips_powerpoint_thresholds() {
    let file = super::styled_run(r#"style:letter-kerning="false""#);
    assert_eq!(prop(&file, FIRST, "kern").as_deref(), Some("0"));
    let same = file.set(FIRST, props! {Key::wire("kern")=>0}).unwrap();
    assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
    let changed = file
        .edit(|tx| {
            tx.set(FIRST, props! {Key::wire("kern")=>1200})?;
            tx.set(FIRST, props! {Key::wire("kern")=>0})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        prop(changed.file(), FIRST, "kerning").as_deref(),
        Some("false")
    );
}

#[test]
fn formatted_links_keep_text_outside_nested_spans() {
    let link = r#"<text:a xlink:href="https://example.com/">Read docs</text:a>"#;
    let file = text_fixture("", &format!("<text:p>{link}</text:p>"));
    for (key, v) in [
        ("kern", "1200"),
        ("bold", "true"),
        ("italic", "true"),
        ("size", "18pt"),
        ("color", "123456"),
        ("font", "Arial"),
        ("underline", "single"),
        ("highlight", "ABCDEF"),
        ("cap", "all"),
        ("spacing", "2"),
        ("lang", "de-DE"),
        ("baseline", "12%"),
        ("strike", "single"),
    ] {
        let edited = file.set(FIRST, props! {Key::wire(key)=>v}).unwrap();
        let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
        assert!(
            !xml.split_once("<text:a ")
                .unwrap()
                .1
                .split_once("</text:a>")
                .unwrap()
                .0
                .contains("<text:span"),
            "{key}"
        );
        assert_eq!(
            prop(&edited, FIRST, "link").as_deref(),
            Some("https://example.com/")
        );
        assert!(prop(&edited, FIRST, key).is_some(), "{key}");
    }
    let styled = super::styled_run(r#"fo:font-weight="bold""#);
    let added = styled
        .add(
            FIRST,
            NewNode::wire("hyperlink").prop(Key::wire("url"), "https://example.com/"),
        )
        .unwrap()
        .file;
    assert_eq!(prop(&added, FIRST, "bold").as_deref(), Some("true"));
    assert!(
        !String::from_utf8(added.to_bytes().unwrap())
            .unwrap()
            .contains("><text:span text:style-name=\"T\">Mixed case</text:span></text:a>")
    );
}

#[test]
fn editing_an_old_nested_link_restores_visible_content() {
    let file = text_fixture(
        r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"<text:p><text:a xlink:href="https://example.com/"><text:span xml:id="retained" text:style-name="T1">Read docs</text:span></text:a></text:p>"#,
    );
    let edited = file.set(FIRST, props! {Key::wire("italic")=>true}).unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(xml.contains("Read docs</text:a>") && xml.contains(r#"xml:id="retained""#));
    assert_eq!(prop(&edited, FIRST, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&edited, FIRST, "italic").as_deref(), Some("true"));
    let unlinked = edited
        .remove("/slide[1]/shape[1]/p[1]/r[1]/hyperlink")
        .unwrap();
    assert_eq!(prop(&unlinked, FIRST, "bold").as_deref(), Some("true"));
}
#[test]
fn nested_kerning_keeps_the_neighbouring_field() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let file = text_fixture(
        r#"<style:style style:name="NoKern" style:family="text"><style:text-properties style:letter-kerning="false"/></style:style>"#,
        r#"<text:p><text:span>outer <text:span text:style-name="NoKern">inner</text:span></text:span><text:page-number>1</text:page-number></text:p>"#,
    );
    let changed = file.set(FIRST, props! {Key::wire("KeRn")=>1200}).unwrap();
    assert_eq!(
        prop(&reopen(&changed), FIRST, "kern").as_deref(),
        Some("1200")
    );
    // A producer-specific element has no known literal replacement.
    let file = text_fixture(
        "",
        r#"<text:p>outer <text:span>inner</text:span><text:unknown>1</text:unknown></text:p>"#,
    );
    for target in ["/slide[1]/shape[1]/p[1]/r[3]", P, super::BOX] {
        let (key, v) = ("TeXt", "bad");
        for fields in [
            [(key, v), ("italic", "true")],
            [("italic", "true"), (key, v)],
        ] {
            let mut cmd = BatchItem::new("set");
            cmd.path = Some(target.into());
            cmd.props = Some(Props::from_wire(fields.iter().copied()));
            let e = file.apply(&cmd).unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some(key));
            let edit = file
                .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(prop(edit.file(), target, "italic").as_deref(), Some("true"));
            assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
        }
    }
}

#[test]
fn impress_outer_link_styles_survive_retarget_text_and_unlink() {
    let file = text_fixture(
        "",
        r#"<text:p><text:a xlink:href="https://example.org/">Read docs</text:a></text:p>"#,
    );
    let edited = file
        .set(
            FIRST,
            props! {Key::wire("bold")=>true,Key::wire("text")=>"New docs"},
        )
        .unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(
        xml.contains(
            r#""><text:a xlink:href="https://example.org/">New docs</text:a></text:span>"#
        )
    );
    let path = "/slide[1]/shape[1]/p[1]/r[1]/hyperlink";
    let edited = edited
        .set(path, props! {Key::wire("url")=>"https://example.net/"})
        .unwrap()
        .set(
            FIRST,
            props! {Key::wire("text")=>"Read now",Key::wire("italic")=>true},
        )
        .unwrap();
    assert_eq!(
        prop(&edited, FIRST, "link").as_deref(),
        Some("https://example.net/")
    );
    let plain = edited.remove(path).unwrap();
    assert_eq!(prop(&plain, FIRST, "link"), None);
    assert_eq!(prop(&plain, FIRST, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&plain, FIRST, "italic").as_deref(), Some("true"));
    assert_eq!(
        plain.get(FIRST).unwrap().view().text().unwrap().as_deref(),
        Some("Read now")
    );
}
