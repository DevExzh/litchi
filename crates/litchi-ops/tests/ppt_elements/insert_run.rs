use super::{NewNode, each_owner, fixture, prop, reopen, text};
use litchi_ops::{Key, Placement, props::wire_entries};

const BODY: &str = "/slide[1]/shape[3]/paragraph[1]";

#[test]
fn adjacent_runs_stay_addressable_even_with_the_same_style() {
    each_owner(&fixture("ole/ppt/text_shapes.ppt"), |source| {
        let first = format!("{BODY}/run[1]");
        let second = format!("{BODY}/run[2]");
        let after = source
            .add(BODY, NewNode::wire("run").prop(Key::wire("text"), " tail"))
            .unwrap();
        let file = reopen(&after.file);
        assert_eq!(text(&file, &first), "Rectangle");
        assert_eq!(text(&file, &second), " tail");
        let request = [
            "text=🦊",
            "font=Georgia",
            "bold=true",
            "italic=true",
            "underline=single",
            "size=14pt",
            "lang=fr-FR",
            "baseline=20%",
            "color=#204060",
        ];
        let node = NewNode::wire("run")
            .at(Placement::before(second.as_str()).unwrap())
            .with_props(wire_entries(&request[..]))
            .unwrap();
        let added = file.add(BODY, node).unwrap();
        let inserted = reopen(&added.file);
        assert_eq!(text(&inserted, &second), "🦊");
        assert_eq!(text(&inserted, &first), "Rectangle");
        assert_eq!(text(&inserted, &format!("{BODY}/run[3]")), " tail");
        for attr in &request[1..] {
            let (key, value) = attr.split_once('=').unwrap();
            assert_eq!(
                prop(&inserted, &second, key).as_deref(),
                Some(value),
                "{key}"
            );
        }
        let same = inserted
            .set(second.as_str(), wire_entries(&request[..]))
            .unwrap();
        assert!(inserted.to_bytes().unwrap() == same.to_bytes().unwrap());
    });
}

#[test]
fn inserted_script_does_not_shift_the_next_paragraph_or_run() {
    let file = fixture("microsoft-office/powerpoint/powerpoint-text-table.ppt");
    let para = "/slide[1]/shape[2]/paragraph[2]";
    each_owner(&file, |source| {
        let first = format!("{para}/run[1]");
        let second = format!("{para}/run[2]");
        let node = NewNode::wire("run")
            .prop(Key::wire("superscript"), true)
            .prop(Key::wire("text"), "New")
            .at(Placement::Start);
        let next = reopen(&source.add(para, node).unwrap().file);
        assert_eq!(text(&next, &first), "New");
        assert_eq!(prop(&next, &first, "superscript").as_deref(), Some("true"));
        assert_eq!(text(&source, &first), text(&next, &second));
        assert_eq!(prop(&source, &first, "font"), prop(&next, &second, "font"));
        let prior = "/slide[1]/shape[2]/paragraph[1]";
        assert_eq!(text(&source, prior), text(&next, prior));
    });
}

#[test]
fn inserting_after_a_link_leaves_the_new_run_independent() {
    let path = "/slide[1]/shape[2]/paragraph[2]";
    let first = format!("{path}/run[1]");
    let second = format!("{path}/run[2]");
    let source = fixture("poi/test-data/slideshow/WithLinks.ppt");
    let first_link = format!("{first}/hyperlink");
    let second_link = format!("{second}/hyperlink");
    for mark in [true, false] {
        let mut file = source.clone();
        if !mark {
            // The first outline link covers 30 units and its paragraph mark.
            let at = file
                .windows(8)
                .position(|w| w == [25, 0, 0, 0, 56, 0, 0, 0])
                .unwrap();
            file[at + 4] = 55;
        }
        let src = super::eager(&file);
        let original = prop(&src, &first_link, "link").unwrap();
        assert_eq!(
            prop(&src, &first, "link").as_deref(),
            Some(original.as_str())
        );
        let same = src
            .set(
                first.as_str(),
                wire_entries(&[format!("link={original}").as_str()][..]),
            )
            .unwrap();
        assert!(same.to_bytes().unwrap() == file);
        let node = NewNode::wire("run")
            .prop(Key::wire("text"), "More🦊")
            .prop(Key::wire("font"), "Georgia")
            .at(Placement::after(first.as_str()).unwrap());
        let added = reopen(&src.add(path, node).unwrap().file);
        assert_eq!(super::paths(&added, "hyperlink").len(), 3);
        assert_eq!(prop(&added, &first, "link"), prop(&src, &first, "link"));
        assert!(added.get(second_link.as_str()).is_err());
        assert_eq!(
            prop(&added, &first_link, "link").as_deref(),
            Some(original.as_str())
        );
        let changed = reopen(
            &added
                .set(
                    second.as_str(),
                    wire_entries(&["link=https://example.org/new"][..]),
                )
                .unwrap(),
        );
        assert_eq!(
            prop(&changed, &first_link, "link").as_deref(),
            Some(original.as_str())
        );
        let changed = changed
            .set(
                first.as_str(),
                wire_entries(&["link=https://example.org/first"][..]),
            )
            .unwrap();
        assert_eq!(
            prop(&changed, &second_link, "link").as_deref(),
            Some("https://example.org/new")
        );
    }
}

#[test]
fn a_link_across_two_styles_is_split_around_a_new_run() {
    use litchi_core::Position;
    use litchi_ppt::text_edit::{RunFormat, Target};
    let source = fixture("poi/test-data/slideshow/WithLinks.ppt");
    let ppt = litchi_ppt::Package::from_bytes(&source).unwrap();
    let mut edit = ppt.edit().unwrap();
    edit.set_run_format(
        Target::new(Position::new(0), Position::new(1)),
        25,
        7,
        &RunFormat {
            bold: Some(true),
            ..Default::default()
        },
    )
    .unwrap();
    let file = super::eager(&edit.commit().unwrap().package().to_bytes().unwrap());
    let path = "/slide[1]/shape[2]/paragraph[2]";
    let first = format!("{path}/run[1]");
    let new = NewNode::wire("run")
        .at(Placement::after(first.as_str()).unwrap())
        .prop(Key::wire("text"), "🦊");
    let edited = reopen(&file.add(path, new).unwrap().file);
    assert!(
        edited
            .get(format!("{path}/run[2]/hyperlink").as_str())
            .is_err()
    );
    for run in [1, 3] {
        assert_eq!(
            prop(&edited, &format!("{path}/run[{run}]/hyperlink"), "link").as_deref(),
            Some("http://jakarta.apache.org/poi/")
        );
    }
}

#[test]
fn unsupported_run_values_warn_and_invalid_values_fail() {
    use litchi_ops::{
        Code,
        batch::{self, Options, Unsupported},
    };
    let src = super::eager(&fixture("ole/ppt/text_shapes.ppt"));
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, val) in [
        ("UnDerLine", "double"),
        ("uNderline", "words"),
        ("UNDERLINE", "wavyDbl"),
        ("LaNg", "en"),
        ("LANG", "eo-001"),
        ("FoNt", "A typeface name of more than thirty-one units"),
        ("BAseline", "10.5%"),
        ("BAseline", " 10.5% "),
        ("BaSeLiNe", "super"),
    ] {
        let json = format!(
            r#"[{{"command":"add","type":"run","parent":"{BODY}","props":{{"text":"Check","bold":true,"{key}":"{val}"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = src.apply(&items[0]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}={val}");
        assert_eq!(error.property_wire(), Some(key));
        let result = src.apply_with(&items[0], &options).unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some(key));
        let file = reopen(result.file());
        let path = format!("{BODY}/run[2]");
        assert_eq!(text(&file, &path), "Check");
        assert_eq!(prop(&file, &path, "bold").as_deref(), Some("true"));
    }
    for (key, val) in [
        ("UnDerLine", "wobble"),
        ("LaNg", "en--GB"),
        ("LANG", "123"),
        ("LaNg", "en GB"),
        ("BaseLine", "100.5%"),
        ("BaseLine", "ten%"),
    ] {
        let json = format!(
            r#"[{{"command":"add","type":"run","parent":"{BODY}","props":{{"text":"Other","{key}":"{val}"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = src.apply_with(&items[0], &options).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[test]
fn a_whole_baseline_percentage_can_have_a_decimal_point_and_spaces() {
    let src = super::eager(&fixture("ole/ppt/text_shapes.ppt"));
    for (value, expected) in [("10.0%", "10%"), (" -25% ", "-25%"), (" 40.00 ", "40%")] {
        for text_first in [true, false] {
            let (text, baseline) = (Key::wire("text"), Key::wire("BaseLine"));
            let node = NewNode::wire("run");
            let node = if text_first {
                node.prop(text, "Up").prop(baseline, value)
            } else {
                node.prop(baseline, value).prop(text, "Up")
            };
            let file = reopen(&src.add(BODY, node).unwrap().file);
            let run = format!("{BODY}/run[2]");
            assert_eq!(prop(&file, &run, "baseline").as_deref(), Some(expected));
        }
    }
}

#[test]
fn boolean_underline_applies_to_added_and_existing_runs() {
    let src = super::eager(&fixture("ole/ppt/text_shapes.ppt"));
    let node = NewNode::wire("run")
        .prop(Key::wire("text"), "Alias")
        .prop(Key::wire("UnDerLine"), "true");
    let new = reopen(&src.add(BODY, node).unwrap().file);
    let path = format!("{BODY}/run[2]");
    assert_eq!(prop(&new, &path, "underline").as_deref(), Some("single"));
    let next = new
        .set(path.as_str(), wire_entries(&["underline=false"][..]))
        .unwrap();
    assert_eq!(prop(&next, &path, "underline").as_deref(), Some("none"));
}

#[test]
fn insert_beside_a_break_checks_the_utf16_position_and_parent() {
    let src = super::eager(&fixture("ole/ppt/text_shapes.ppt"));
    let value = "\u{b}😃\u{b}\u{b}B\rC\u{b}D";
    let src = reopen(
        &src.set(
            "/slide[1]/shape[3]",
            wire_entries(&[format!("text={value}").as_str()][..]),
        )
        .unwrap(),
    );
    let node = || NewNode::wire("run").prop(Key::wire("text"), "X");
    for (n, after, expected) in [
        (1, false, "X\u{b}😃\u{b}\u{b}B"),
        (1, true, "\u{b}X😃\u{b}\u{b}B"),
        (2, false, "\u{b}😃X\u{b}\u{b}B"),
        (2, true, "\u{b}😃\u{b}X\u{b}B"),
        (3, true, "\u{b}😃\u{b}\u{b}XB"),
    ] {
        let path = format!("{BODY}/linebreak[{n}]");
        let placement = if after {
            Placement::after(path.as_str())
        } else {
            Placement::before(path.as_str())
        }
        .unwrap();
        let added = src.add(BODY, node().at(placement)).unwrap();
        let out = reopen(&added.file);
        assert_eq!(text(&out, BODY), expected);
        assert_eq!(super::paths(&out, "linebreak").len(), 4);
        let native = litchi_ppt::Package::from_bytes(&out.to_bytes().unwrap()).unwrap();
        let presentation = native.presentation().unwrap();
        let slide = presentation.slide_at(0).unwrap().unwrap();
        assert_eq!(
            slide
                .shape_text_runs(slide.shapes().unwrap()[2].id())
                .unwrap()
                .unwrap()
                .text()
                .split('\r')
                .next(),
            Some(expected)
        );
        assert_eq!(text(&out, &added.path.to_string()), "X");
        assert_eq!(text(&out, "/slide[1]/shape[3]/paragraph[2]"), "C\u{b}D");
    }
    // A break is all of the last paragraph.
    let last = src
        .set("/slide[1]/shape[3]", wire_entries(&["text=abc\r\u{b}"][..]))
        .unwrap();
    let last = reopen(&last);
    let other = "/slide[1]/shape[3]/paragraph[2]/linebreak[1]";
    assert_eq!(super::paths(&last, "linebreak"), [other]);
    let second = "/slide[1]/shape[3]/paragraph[2]";
    let add = node().at(Placement::after(other).unwrap());
    let out = reopen(&last.add(second, add).unwrap().file);
    assert_eq!(text(&out, second), "\u{b}X");
    let trailing = src
        .set("/slide[1]/shape[3]", wire_entries(&["text=A\u{b}"][..]))
        .unwrap();
    let add = node().at(Placement::after("/slide[1]/shape[3]/paragraph[1]/linebreak[1]").unwrap());
    let out = reopen(&trailing.add(BODY, add).unwrap().file);
    assert_eq!(text(&out, BODY), "A\u{b}X");
    assert_eq!(
        src.add(BODY, node().at(Placement::after(other).unwrap()))
            .unwrap_err()
            .code(),
        litchi_ops::Code::InvalidArgument
    );
}

#[test]
fn conflicting_font_aliases_are_atomic_in_warning_mode() {
    use litchi_ops::{
        Code,
        batch::{self, Options, Unsupported},
    };
    let source = super::eager(&fixture("ole/ppt/text_shapes.ppt"));
    let options = Options::new().unsupported(Unsupported::Warn);
    for (first, second) in [("font", "FoNt.LaTiN"), ("FoNt.LaTiN", "font")] {
        let json = format!(
            r#"[{{"command":"add","type":"run","parent":"{BODY}","props":{{"text":"Check","{first}":"Arial","{second}":"Georgia"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let err = source.apply_with(&items[0], &options).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(second));
    }
}
