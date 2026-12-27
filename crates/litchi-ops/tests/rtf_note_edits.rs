//! Footnotes and endnotes of RTF documents: add, set, remove and dump.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, batch, create, open_bytes};

const PLAIN: &[u8] = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd\pard One {\b bold} rest\par Two {\field{\*\fldinst PAGE}{\fldrslt 1}} end\par}";

fn open(bytes: &[u8]) -> File {
    open_bytes(bytes.to_vec()).unwrap()
}

fn source(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

fn commands(json: &str) -> Vec<litchi_ops::BatchItem<'_>> {
    batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap()
}

fn run(file: &File, json: &str) -> File {
    let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(source(&undone) == source(file));
    open(source(result.file()).as_bytes())
}

fn notes() -> File {
    run(
        &open(PLAIN),
        r##"[
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"End {x} \\ é 😀 שלום"}},
        {"command":"add","parent":"/body/p[1]/r[2]","type":"footnote","props":{"text":"Bold","bold":true,"font":"Georgia","color":"#FF0000","size":12,"align":"center"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"First"},"index":0},
        {"command":"add","parent":"/body/p[2]","type":"endnote","props":{"text":"Last","direction":"rtl"}}
    ]"##,
    )
}

#[test]
fn notes_are_added_changed_and_removed() {
    let file = notes();
    for (path, wanted) in [
        ("/footnote[1]", "First"),
        ("/footnote[2]", "Bold"),
        ("/footnote[3]", "End {x} \\ é 😀 שלום"),
        ("/endnote[1]", "Last"),
        ("/body/p[1]", "One bold rest"),
    ] {
        assert_eq!(text(&file, path), wanted);
    }
    for (key, value) in [
        ("font", "Georgia"),
        ("size", "12pt"),
        ("color", "#FF0000"),
        ("bold", "true"),
    ] {
        assert_eq!(prop(&file, "/footnote[2]", key).as_deref(), Some(value));
    }
    assert_eq!(prop(&file, "/footnote[1]", "size").as_deref(), Some("10pt"));
    let written = source(&file);
    for name in [
        "Footnote Text",
        "Footnote Reference",
        "Endnote Text",
        "Endnote Reference",
    ] {
        assert_eq!(written.matches(name).count(), 1, "{name} in {written}");
    }
    assert_eq!(written.matches(r"\ftnbj").count(), 1);
    assert!(written.contains(r"\footnote\ftnalt") && written.contains(r"\rtlpar"));

    let edited = run(
        &file,
        r#"[
        {"command":"set","path":"/footnote[1]","props":{"text":"Changed","italic":true}},
        {"command":"add","parent":"/footnote[1]","type":"paragraph","props":{"text":"more"}},
        {"command":"remove","path":"/footnote[2]"},
        {"command":"remove","path":"/endnote[1]"}
    ]"#,
    );
    assert_eq!(text(&edited, "/footnote[1]"), "Changed\nmore");
    assert_eq!(
        prop(&edited, "/footnote[1]", "italic").as_deref(),
        Some("true")
    );
    assert_eq!(text(&edited, "/footnote[2]"), "End {x} \\ é 😀 שלום");
    assert!(edited.get("/endnote[1]").is_err());

    let none = run(
        &edited,
        r#"[{"command":"remove","path":"/footnote[2]"},{"command":"remove","path":"/footnote[1]"}]"#,
    );
    assert!(!source(&none).contains(r"\chftn"));
    let body = |text: &str| text.split_once(r"\sectd").unwrap().1.to_owned();
    assert_eq!(
        body(&source(&none)),
        body(std::str::from_utf8(PLAIN).unwrap())
    );
}

#[test]
fn a_note_names_what_it_refuses() {
    let file = open(PLAIN);
    for (item, code) in [
        (
            r#"{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"bold":true}}"#,
            Code::MissingProperty,
        ),
        (
            r#"{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"x","width":"1in"}}"#,
            Code::UnsupportedProperty,
        ),
        (
            r#"{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"x","align":"up"}}"#,
            Code::InvalidValue,
        ),
        (
            r#"{"command":"add","parent":"/body","type":"endnote","props":{"text":"x"}}"#,
            Code::UnsupportedCapability,
        ),
        (
            r#"{"command":"add","parent":"/body/p[1]","type":"endnote","props":{"text":"x"},"index":9}"#,
            Code::UnsupportedCapability,
        ),
    ] {
        let ok = r#"{"command":"set","path":"/body/p[1]","props":{"align":"center"}}"#;
        let json = format!("[{ok},{item}]");
        let error = file.batch(&commands(&json), BatchMode::Atomic).unwrap_err();
        assert_eq!((error.code(), error.item()), (code, Some(1)), "{item}");
    }
}

#[test]
fn a_dump_rebuilds_notes() {
    let file = notes();
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .filter(|item| item
                .kind
                .as_deref()
                .is_some_and(|kind| kind.ends_with("note")))
            .count()
            == 4
    );
    let blank = create(FileFormat::Rtf).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let replay = open(source(replay.file()).as_bytes());
    for path in [
        "/footnote[1]",
        "/footnote[2]",
        "/footnote[3]",
        "/endnote[1]",
    ] {
        assert_eq!(text(&replay, path), text(&file, path));
    }
    assert_eq!(
        prop(&replay, "/footnote[2]", "font").as_deref(),
        Some("Georgia")
    );
}

#[test]
fn stories_of_a_source_with_raw_bytes_keep_their_places() {
    let bytes = b"{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}}\\sectd{\\header caf\xe9 top\\par}\\pard \xe9\xe9 one{\\super\\chftn}{\\footnote\\pard\\plain {\\super\\chftn} r\xe9sum\xe9} two\\par{\\cs1\\super \\chftn{\\footnote\\ftnalt\\pard last \xe9}}\\par}";
    let file = open(bytes);
    let change = |json: &str| {
        let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
        result.file().to_bytes().unwrap()
    };
    let removed = change(
        r#"[{"command":"remove","path":"/endnote[1]"},{"command":"remove","path":"/footnote[1]"},{"command":"remove","path":"/header[1]"}]"#,
    );
    let left = b"{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}}\\sectd\\pard \xe9\xe9 one{\\super} two\\par\\par}";
    assert_eq!(removed, left);
    let edited = change(
        r#"[{"command":"set","path":"/footnote[1]/p[1]/r[1]","props":{"bold":true}},{"command":"add","parent":"/","type":"header","props":{"type":"first","text":"new"}},{"command":"set","path":"/header[1]","props":{"text":"changed"}}]"#,
    );
    let edited = open_bytes(edited).unwrap();
    assert_eq!(text(&edited, "/header[1]"), "changed");
    assert_eq!(text(&edited, "/header[2]"), "new");
    assert_eq!(text(&edited, "/body/p[1]"), "\u{e9}\u{e9} one two");
    assert_eq!(text(&edited, "/endnote[1]"), "last \u{e9}");
}

#[test]
fn numbered_notes_keep_custom_styles_and_script_formatting() {
    let file = open(br"{\rtf1\ansi{\stylesheet{\s7 Footnote Text;}{\*\cs8 Footnote Reference;}}\pard one{\b two}three\par}");
    let file = run(
        &file,
        r#"[{"command":"add","parent":"/body/p[1]","type":"footnote","index":1,"props":{"text":"שלום 😀","italic.cs":true,"size.cs":14,"bold.cs":true,"font.cs":"Arial"}}]"#,
    );
    assert_eq!(text(&file, "/footnote[1]"), "שלום 😀");
    let bytes = source(&file);
    for word in [r"\s7", r"\cs8\super\chftn", r"\afs28", r"\ab", r"\ai"] {
        assert!(bytes.contains(word), "{word} in {bytes}");
    }
    let unchanged = run(
        &file,
        r#"[{"command":"set","path":"/footnote[1]","props":{"text":"שלום 😀"}}]"#,
    );
    assert_eq!(source(&file), source(&unchanged));
}

#[test]
fn index_is_a_run_boundary_in_a_single_byte_document() {
    let file = open(b"{\\rtf1\\ansi\\ansicpg1252\\pard caf\xe9 {\\b deux} fin\\par}");
    let items = commands(
        r#"[{"command":"add","parent":"/body/p[1]","type":"footnote","index":1,"props":{"text":"Foo"}}]"#,
    );
    let file = file.batch(&items, BatchMode::Atomic).unwrap().into_file();
    let bytes = file.to_bytes().unwrap();
    let native = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    assert_eq!(native.notes()[0].position, "café ".len());
}

#[test]
fn repeated_leading_notes_stay_inside_the_document() {
    let source = open(br"{\rtf1\ansi One\par}");
    let first = run(
        &source,
        r#"[{"command":"add","parent":"/body/p[1]","type":"footnote","index":0,"props":{"text":"First"}}]"#,
    );
    let next = run(
        &first,
        r#"[{"command":"add","parent":"/body/p[1]","type":"footnote","index":0,"props":{"text":"Next"}}]"#,
    );
    assert_eq!(text(&next, "/footnote[1]"), "Next");
    assert_eq!(text(&next, "/footnote[2]"), "First");
    assert_eq!(text(&next, "/body/p[1]"), "One");
}

#[test]
fn repeated_run_anchors_match_separate_commands() {
    let base = open(br"{\rtf1\ansi\pard A{\b B}C\par}");
    for (kind, path) in [
        ("footnote", "/footnote"),
        ("endnote", "/endnote"),
        ("comment", "/comments/comment"),
    ] {
        for parent in [
            r#""parent":"/body/p[1]/r[1]""#,
            r#""parent":"/body/p[1]","index":1"#,
        ] {
            let json = format!(
                r#"[
                {{"command":"add",{parent},"type":"{kind}","props":{{"text":"Alpha"}}}},
                {{"command":"add",{parent},"type":"{kind}","props":{{"text":"Beta"}}}},
                {{"command":"set","path":"{path}[2]","props":{{"text":"Edited"}}}}
            ]"#
            );
            let result = run(&base, &json);
            let dump = result.dump().unwrap();
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap();
            for file in [&result, replay.file()] {
                assert_eq!(text(file, &format!("{path}[1]")), "Alpha");
                assert_eq!(text(file, &format!("{path}[2]")), "Edited");
            }
        }
    }
}

#[test]
fn run_anchors_stay_before_following_destinations() {
    for after in [
        r#"{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt Visible}}{\*\bkmkstart B}{\i Tail}{\*\bkmkend B}"#,
        r"{\*\bkmkstart B}{\i Tail}{\*\bkmkend B}",
        r"{\*\atrfstart 7}{\i Tail}{\*\atrfend 7}{\*\atnid AM}\chatn{\*\annotation{\*\atnref 7}Msg}",
        r"{\field{\*\fldinst PAGE}{\fldrslt 1}}",
    ] {
        let input = format!(r"{{\rtf1\ansi\pard {{\b Start}}{after}\par}}");
        for (kind, props, marker) in [
            ("footnote", r#""text":"Note""#, r"\chftn"),
            ("comment", r#""text":"Here""#, r"\chatn"),
            ("pagebreak", r#""type":"column""#, r"\column"),
        ] {
            let json = format!(
                r#"[{{"command":"add","parent":"/body/p[1]/r[1]","type":"{kind}","props":{{{props}}}}}]"#
            );
            let first = run(&open(input.as_bytes()), &json);
            let next = run(
                &first,
                r#"[{"command":"add","parent":"/body/p[1]","index":1,"type":"endnote","props":{"text":"Last"}}]"#,
            );
            let raw = source(&next);
            let offset = raw.find(after).unwrap();
            assert!(raw.find(marker).unwrap() < raw.find(r"\ftnalt").unwrap());
            assert!(raw.find(r"\ftnalt").unwrap() < offset, "{raw}");
        }
    }
}

#[test]
fn run_anchors_follow_their_closing_ranges() {
    for (start, end, annotation) in [
        (r"{\*\bkmkstart Mark}", r"{\*\bkmkend Mark}", ""),
        (
            r"{\*\atrfstart 7}",
            r"{\*\atrfend 7}",
            r"{\*\atnid AM}\chatn{\*\annotation{\*\atnref 7}Msg}",
        ),
    ] {
        for separator in ["", "\r\n"] {
            let raw = format!(
                r"{{\rtf1\ansi\sectd\pard {start}{{\b FIRST}}{separator}{end}{annotation}{{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}} Tail\par}}"
            );
            let next = run(
                &open(raw.as_bytes()),
                r#"[{"command":"add","parent":"/body/p[1]/r[1]","type":"footnote","props":{"text":"A"}}]"#,
            );
            let raw = source(&next);
            let pos = raw.find(r"\chftn").unwrap();
            assert!(
                raw.find(end).unwrap() < pos && pos < raw.find(r"\field").unwrap(),
                "{raw}"
            );
        }
    }
}

#[test]
fn unicode_fallback_escapes_end_before_the_next_run() {
    for fallback in [r"\'3f\'3f", r"\'cf\'f0", "??"] {
        let raw = format!(r"{{\rtf1\ansi\pard\uc2\u937{fallback}\'41\'42\'43\par}}");
        let next = run(
            &open(raw.as_bytes()),
            r#"[{"command":"add","parent":"/body/p[1]/r[1]","type":"footnote","props":{"text":"A"}}]"#,
        );
        assert_eq!(text(&next, "/body/p[1]"), "ΩABC");
        assert!(source(&next).contains(&format!(r"{fallback}{{\cs")));
    }
}

#[test]
fn nested_range_ends_and_formatting_close_before_inline_additions() {
    // Enumerate all nonempty sequences of up to four closing groups.
    // Start the corresponding ranges in the opposite order.
    for depth in 1..=4 {
        for mut pattern in 0..3usize.pow(depth) {
            let mut start = String::new();
            let mut ends = String::new();
            let mut comments = String::new();
            for id in 1..=depth {
                let (open, close) = match pattern % 3 {
                    0 => (r"{\b ".to_owned(), "}".to_owned()),
                    1 => (
                        format!(r"{{\*\bkmkstart M{id}}}"),
                        format!(r"{{\*\bkmkend M{id}}}"),
                    ),
                    _ => {
                        comments.push_str(&format!(
                            r"{{\*\atnid AM}}\chatn{{\*\annotation{{\*\atnref {id}}}Old{id}}}"
                        ));
                        (
                            format!(r"{{\*\atrfstart {id}}}"),
                            format!(r"{{\*\atrfend {id}}}"),
                        )
                    },
                };
                pattern /= 3;
                start.insert_str(0, &open);
                ends.push_str(&close);
                if id < depth {
                    ends.push_str("\r\n");
                }
            }
            let field = r"{\field{\*\fldinst PAGE}{\fldrslt 1}}";
            let input =
                format!(r"{{\rtf1\ansi\sectd\pard {start}Finish{ends}{field} Tail{comments}\par}}");
            let file = open(input.as_bytes());
            for (kind, props, marker) in [
                ("footnote", r#""text":"New""#, r"\chftn"),
                ("comment", r#""text":"New""#, r"\chatn"),
                ("pagebreak", r#""type":"column""#, r"\column"),
            ] {
                let json = format!(
                    r#"[{{"command":"add","parent":"/body/p[1]/r[1]","type":"{kind}","props":{{{props}}}}}]"#
                );
                let edited = run(&file, &json);
                let raw = source(&edited);
                let (_, after) = raw.split_once("Finish").unwrap();
                let (between, _) = after.split_once(field).unwrap();
                assert!(
                    between.starts_with(&ends) && between.contains(marker),
                    "{kind} {input} -> {raw}"
                );
            }
        }
    }
}

#[test]
fn nested_end_marks_stop_at_the_next_range_or_refuse_an_opaque_boundary() {
    let prefix = r"{\rtf1\ansi\sectd\pard {\*\bkmkstart Outer}Start\par\pard {\*\bkmkstart Inner}{\b Finish{\*\bkmkend Inner}}";
    let close = r"{\*\bkmkend Outer}";
    let tail = r"{\*\bkmkstart Next}{\i Next}{\*\bkmkend Next}\par}";
    for target in [
        r#""parent":"/body/p[2]/r[1]""#,
        r#""parent":"/body/p[2]","index":1"#,
    ] {
        let json = format!(
            r#"[{{"command":"add",{target},"type":"footnote","props":{{"text":"Check"}}}}]"#
        );
        let reset = prefix.replace("Inner}}", r"Inner}\b0}");
        for (before, end) in [
            (prefix, close.to_owned()),
            (prefix, format!("{{{close}}}")),
            (prefix, format!(r"{{\i {close}}}")),
            (reset.as_str(), close.to_owned()),
        ] {
            let input = format!("{before}\r\n{end}{tail}");
            let next = run(&open(input.as_bytes()), &json);
            let written = source(&next);
            let (_, after) = written.split_once("Finish").unwrap();
            assert!(after.contains(&format!(r"{end}{{\cs")), "{after}");
            assert!(after.ends_with(tail));
        }
        let input = format!(r"{prefix}{{\*\unrecognized Reserved}}{close}{tail}");
        let file = open(input.as_bytes());
        let refusal = file.batch(&commands(&json), BatchMode::Atomic).unwrap_err();
        let key = if target.contains("index") {
            "index"
        } else {
            "parent"
        };
        assert_eq!(refusal.property_wire(), Some(key));
        assert_eq!(source(&file), input);
    }
}
