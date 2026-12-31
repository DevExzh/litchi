//! Editing retained headers, footers and notes without rebuilding their contents.

use super::{BatchMode, bytes, commands, open, prop, run, source, text};
use litchi_ops::{Code, wire_props};

const PIC: &str = r"{\pict\pngblip\picw1\pich1 89504e47}";
const FIELD: &str = r"{\field{\*\fldinst PAGE}{\fldrslt 1}}";
const ROW: &str = r"\trowd\cellx1600\cellx3200\pard\intbl Cell\cell Two\cell\row\pard ";

pub(super) fn story(kind: &str, content: &str) -> String {
    let group = match kind {
        "footnote" | "endnote" => {
            let alt = if kind == "endnote" { r"\ftnalt" } else { "" };
            format!(r"{{\super\chftn{{\footnote{alt}\pard\plain{{\super\chftn}}{content}}}}}")
        },
        _ => format!(r"{{\{kind}\pard {content}\par}}"),
    };
    format!(r"{{\rtf1\ansi\sectd{group}\pard Body\par}}")
}

#[test]
fn pictures_fields_and_page_breaks_keep_their_source_and_character_positions() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let path = format!("/{kind}[1]");
        for object in [
            PIC,
            FIELD,
            r"\page ",
            &format!(r"{{\*\shppict{PIC}}}{{\nonshppict{PIC}}}"),
        ] {
            let input = story(kind, &format!(r"Left{object}Right"));
            let file = open(input.as_bytes());
            assert_eq!(text(&file, &path), "LeftRight", "{input}");
            let saved = file
                .set(path.as_str(), wire_props! {"text"=>"BlueRiver"})
                .unwrap();
            assert_eq!(
                source(&saved),
                input.replace("Left", "Blue").replace("Right", "River")
            );
            let json =
                format!(r#"[{{"command":"set","path":"{path}","props":{{"text":"BlueRiver"}}}}]"#);
            let items = commands(&json);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edit = file.batch(&items, mode).unwrap();
                assert_eq!(bytes(edit.file()), bytes(&saved));
                let undone = edit.patch().inverse().apply(edit.file()).unwrap();
                assert_eq!(bytes(&undone), input.as_bytes());
                let same = edit.file().batch(&items, mode).unwrap();
                assert_eq!(bytes(same.file()), bytes(&saved));
            }
        }
    }
}

#[test]
fn whole_story_and_paragraph_sets_share_the_same_text_boundaries() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let input = story(
            kind,
            &format!(r"{{\b Left}}{PIC}more\par Second{FIELD}last"),
        );
        let file = open(input.as_bytes());
        let path = format!("/{kind}[1]");
        let original = text(&file, &path);
        assert_eq!(original, "Leftmore\nSecondlast");
        assert_eq!(
            bytes(
                &file
                    .set(path.as_str(), wire_props! {"text"=>original.as_str()})
                    .unwrap()
            ),
            input.as_bytes()
        );
        let edit = run(
            &file,
            &format!(
                r#"[{{"command":"set","path":"{path}","props":{{"text":"Goodnight\nBye"}}}},{{"command":"set","path":"{path}/p[2]","props":{{"text":"Next"}}}}]"#
            ),
        );
        assert_eq!(text(&edit, &path), "Goodnight\nNext");
        assert_eq!(text(&edit, &format!("{path}/p[2]")), "Next");
        assert!(source(&edit).contains(&format!(r"{{\b Good}}{PIC}night")));
        assert!(source(&edit).contains(FIELD));
        let one = run(
            &edit,
            &format!(
                r#"[{{"command":"set","path":"{path}","props":{{"text":"One","italic":true}}}}]"#
            ),
        );
        assert_eq!(text(&one, &path), "One");
        assert!(source(&one).contains(PIC) && source(&one).contains(FIELD));
    }
}

#[test]
fn table_cells_are_independent_of_paragraph_text() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let input = story(kind, &format!(r"Top\par {ROW}After"));
        let file = open(input.as_bytes());
        let path = format!("/{kind}[1]");
        let cell = format!("{path}/tbl[1]/tr[1]/tc[2]");
        assert_eq!(text(&file, &cell), "Two");
        assert!(!text(&file, "/body").contains("Two"));
        let whole = if kind.ends_with("note") {
            "Top\nAfter"
        } else {
            "Top\nCellTwoAfter"
        };
        assert_eq!(text(&file, &path), whole);
        assert_eq!(text(&file, &format!("{path}/p[2]")), "After");
        assert_eq!(
            source(
                &file
                    .set(path.as_str(), wire_props! {"text"=>whole})
                    .unwrap()
            ),
            input
        );
        let collapsed = file
            .set(path.as_str(), wire_props! {"text"=>"Only"})
            .unwrap();
        assert_eq!(
            text(&collapsed, &path),
            if kind.ends_with("note") {
                "Only"
            } else {
                "Only\nCellTwo"
            }
        );
        assert!(source(&collapsed).contains(r"Only\par \trowd"));
        assert_eq!(text(&collapsed, &cell), "Two");
        let edited = run(
            &file,
            &format!(
                r#"[{{"command":"set","path":"{path}","props":{{"text":"New\nLast"}}}},{{"command":"set","path":"{cell}","props":{{"text":"Other"}}}}]"#
            ),
        );
        assert_eq!(
            text(&edited, &path),
            if kind.ends_with("note") {
                "New\nLast"
            } else {
                "New\nCellOtherLast"
            }
        );
        assert_eq!(text(&edited, &cell), "Other");
        if kind.ends_with("note") {
            let raw = litchi_rtf::Package::from_bytes(&bytes(&edited)).unwrap();
            assert_eq!(raw.notes()[0].content, "New\nCellOtherLast");
            let export = serde_json::to_string(&edited.dump().unwrap()).unwrap();
            assert!(export.contains("CellOtherLast"), "{export}");
            let again = collapsed
                .set(path.as_str(), wire_props! {"text"=>"More"})
                .unwrap();
            assert!(source(&again).contains(r"More\par \trowd"));
            let expanded = again
                .set(path.as_str(), wire_props! {"text"=>"More\nLater"})
                .unwrap();
            assert!(source(&expanded).contains(r"\row\pard {Later}"));
        }
        assert!(source(&edited).contains(&ROW.replace("Two", "Other")));
        assert_eq!(text(&edited, "/body/p[1]"), "Body");
    }
}

#[test]
fn removing_unknown_controls_keeps_their_scope_and_neighbouring_format() {
    for middle in [
        r"{\*\future42 keep}Drop",
        r"\future42 Drop",
        r"{\future42 Drop}",
        r"\b\future42 Drop",
    ] {
        let src = format!(r"{{\rtf1\ansi\pard One\par {middle}\par Other\par}}");
        let edited = run(
            &open(src.as_bytes()),
            r#"[{"command":"remove","path":"/body/p[2]"}]"#,
        );
        assert!(source(&edited).contains(r"\future42"));
        assert_eq!(text(&edited, "/body/p[2]"), "Other");
        assert_eq!(text(&edited, "/body/p[1]"), "One");
        assert_eq!(
            prop(&edited, "/body/p[2]/r[1]", "bold").as_deref(),
            Some(if middle.starts_with(r"\b") {
                "true"
            } else {
                "false"
            })
        );
    }
    let src =
        br"{\rtf1\ansi\pard A{\*\bkmkstart tag}\future42 First\par Other{\*\bkmkend tag}\par}";
    assert_eq!(
        open(src).remove("/body/p[1]").unwrap_err().code(),
        Code::UnsupportedCapability
    );
}

#[test]
fn grouped_final_paragraph_can_be_placed_and_removed() {
    let file = open(br"{\rtf1\ansi\pard One\par\pard {\i Two}}");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for (command, expected) in [
            (
                r#"{"command":"swap","path":"/body/p[1]","path2":"/body/p[2]"}"#,
                vec!["Two", "One"],
            ),
            (
                r#"{"command":"move","path":"/body/p[2]","index":0}"#,
                vec!["Two", "One"],
            ),
            (
                r#"{"command":"add","parent":"/body","type":"p","props":{"text":"Next"}}"#,
                vec!["One", "Two", "Next"],
            ),
            (r#"{"command":"remove","path":"/body/p[2]"}"#, vec!["One"]),
        ] {
            let json = format!("[{command}]");
            let batch = commands(&json);
            let out = file.batch(&batch, mode).unwrap();
            for (i, para) in expected.iter().enumerate() {
                let path = format!("/body/p[{}]", i + 1);
                assert_eq!(text(out.file(), &path), *para, "{command}");
                assert_eq!(
                    prop(out.file(), &format!("{path}/r[1]"), "italic").as_deref(),
                    Some(if *para == "Two" { "true" } else { "false" })
                );
            }
            let undo = out.patch().inverse().apply(out.file()).unwrap();
            assert_eq!(bytes(&undo), bytes(&file));
        }
    }
}

#[test]
fn standalone_result_is_editable_without_touching_a_live_field() {
    let data = format!(r"{{\rtf1\ansi\pard Left{{\fldrslt Result}}Right{FIELD}\par}}");
    let file = open(data.as_bytes());
    let path = "/body/p[1]/r[2]";
    for command in [
        r#"{"command":"set","path":"/body/p[1]/r[2]","props":{"text":"New"}}"#,
        r#"{"command":"remove","path":"/body/p[1]/r[2]"}"#,
    ] {
        let edited = run(&file, &format!("[{command}]"));
        assert!(source(&edited).contains(FIELD));
        assert_eq!(
            text(&edited, "/body/p[1]"),
            if command.contains("remove") {
                "LeftRight"
            } else {
                "LeftNewRight"
            }
        );
    }
    assert_eq!(
        bytes(&file.set(path, wire_props! {"text"=>"Result"}).unwrap()),
        bytes(&file)
    );
}

#[test]
fn numbered_notes_keep_the_reference_before_their_first_paragraph() {
    let input = story("footnote", r"{\b Top}\par {\i After}");
    let file = open(input.as_bytes());
    for command in [
        r#"{"command":"remove","path":"/footnote[1]/p[1]"}"#,
        r#"{"command":"swap","path":"/footnote[1]/p[1]","path2":"/footnote[1]/p[2]"}"#,
        r#"{"command":"move","path":"/footnote[1]/p[2]","index":0}"#,
    ] {
        let changed = run(&file, &format!("[{command}]"));
        let output = source(&changed);
        assert_eq!(output.matches(r"\chftn").count(), 2, "{output}");
        assert!(output.contains(r"{\super\chftn}{\i After}"), "{output}");
        assert_eq!(text(&changed, "/footnote[1]/p[1]"), "After");
    }
}

#[test]
fn repeated_story_sets_use_staged_values_in_both_key_orders() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let data = story(kind, &format!(r"First{PIC}\par Last"));
        let file = open(data.as_bytes());
        let path = format!("/{kind}[1]");
        for props in [
            r#""text":"First\nLast","italic":true"#,
            r#""italic":true,"text":"First\nLast""#,
        ] {
            let input = format!(
                r#"[
            {{"command":"set","path":"{path}","props":{{"text":"Other\nText"}}}},
            {{"command":"set","path":"{path}","props":{{{props}}}}}
            ]"#
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edited = file.batch(&commands(&input), mode).unwrap();
                assert_eq!(text(edited.file(), &path), "First\nLast");
                assert_eq!(
                    prop(edited.file(), &path, "italic").as_deref(),
                    Some("true")
                );
                assert!(source(edited.file()).contains(PIC));
                let undo = edited.patch().inverse().apply(edited.file()).unwrap();
                assert_eq!(bytes(&undo), data.as_bytes());
            }
        }
    }
}

#[test]
fn a_body_table_does_not_hide_the_header_count_or_receive_its_edits() {
    let src = format!(r"{{\rtf1\ansi{{\header First\par More\par}}{ROW}Body\par}}");
    let file = open(src.as_bytes());
    assert_eq!(
        file.get("/header[1]")
            .unwrap()
            .view()
            .child_count()
            .unwrap(),
        Some(2)
    );
    let edited = run(
        &file,
        r#"[
        {"command":"set","path":"/header[1]/p[2]/r[1]","props":{"text":"Next"}},
        {"command":"set","path":"/header[1]","props":{"text":"Last","bold":true}}
    ]"#,
    );
    assert_eq!(text(&edited, "/header[1]"), "Last");
    assert_eq!(prop(&edited, "/header[1]", "bold").as_deref(), Some("true"));
    assert!(source(&edited).contains(ROW));
}

#[test]
fn unmarked_header_accepts_a_final_empty_paragraph() {
    for prefix in ["", "Old"] {
        let src = format!(r"{{\rtf1\ansi{{\header {prefix}}}\pard Body\par}}");
        let changed = open(src.as_bytes())
            .set("/header[1]", wire_props! {"text"=>"New\n"})
            .unwrap();
        assert_eq!(text(&changed, "/header[1]"), "New\n");
    }
}

#[test]
fn text_with_a_format_key_is_not_spread_over_the_old_runs() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let file = open(story(kind, r"A {\i it} end words").as_bytes());
        let path = format!("/{kind}[1]");
        for props in [r#""text":"NEW words""#, r#""text":"NEW words","bold":true"#] {
            let edit = run(
                &file,
                &format!(r#"[{{"command":"set","path":"{path}","props":{{{props}}}}}]"#),
            );
            assert_eq!(text(&edit, &path), "NEW words");
            let source = source(&edit);
            assert!(source.contains("NEW words"), "{props}: {source}");
        }
    }
}

#[test]
fn the_first_paragraph_of_a_story_keeps_its_formatting() {
    for kind in ["header", "footer"] {
        for rest in ["", "Second"] {
            let file = open(story(kind, &format!(r"\qc Old\par\pard {rest}")).as_bytes());
            let path = format!("/{kind}[1]");
            assert_eq!(
                prop(&file, &format!("{path}/p[1]"), "align").as_deref(),
                Some("center")
            );
            for props in [r#""text":"NEW""#, r#""text":"NEW","bold":true"#] {
                let edit = run(
                    &file,
                    &format!(r#"[{{"command":"set","path":"{path}","props":{{{props}}}}}]"#),
                );
                assert_eq!(text(&edit, &path), "NEW");
                assert_eq!(
                    prop(&edit, &format!("{path}/p[1]"), "align").as_deref(),
                    Some("center"),
                    "{props}: {}",
                    source(&edit)
                );
            }
        }
    }
}
