use super::{open, rich::story, run, source, text};

#[test]
fn replacement_is_outside_tracked_changes() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        for original in [
            r"Head {\revised ins }{\deleted del }tail",
            r"{\deleted old}{\revised fresh}",
            r"\revised only",
            r"First\par {\deleted old}tail",
        ] {
            let input = story(kind, original);
            let file = open(input.as_bytes());
            let path = format!("/{kind}[1]");
            let value = "completely new words here";
            let edited = run(
                &file,
                &format!(r#"[{{"command":"set","path":"{path}","props":{{"text":"{value}"}}}}]"#),
            );
            assert_eq!(text(&edited, &path), value);
            let bytes = source(&edited);
            for word in ["revised", "deleted"] {
                assert!(!bytes.contains(&format!(r"\{word} etel")), "{bytes}");
                assert!(!bytes.contains(&format!(r"\{word} y ne")), "{bytes}");
                assert!(!bytes.contains(&format!(r"\{word} compl")), "{bytes}");
            }
            if original.starts_with("Head") {
                assert!(
                    bytes.contains(r"compl{\revised }{\deleted del }etely new words here"),
                    "{bytes}"
                );
            } else {
                assert!(bytes.contains(value), "{bytes}");
            }
        }
    }
}
#[test]
fn number_survives_word_line_wrapping() {
    for alt in ["", r"\ftnalt"] {
        let path = if alt.is_empty() {
            "/footnote[1]"
        } else {
            "/endnote[1]"
        };
        let input = format!(
            "{{\\rtf1\\ansi\\pard Body{{\\super\\chftn{{\\footnote{alt}\\pard\\plain\r\n{{\\super\r\n\\chftn }}First\\par {{\\b Second}}}}}}\\par}}"
        );
        let file = open(input.as_bytes());
        for command in [
            format!(r#"{{"command":"remove","path":"{path}/p[1]"}}"#),
            format!(
                r#"{{"command":"add","parent":"{path}","type":"p","props":{{"text":"New"}},"index":0}}"#
            ),
            format!(r#"{{"command":"move","path":"{path}/p[1]","index":1}}"#),
        ] {
            let edited = run(&file, &format!("[{command}]"));
            let s = source(&edited);
            let note = s.split_once(r"\footnote").unwrap().1;
            assert_eq!(note.matches(r"\chftn").count(), 1, "{s}");
            let before = note.split_once(r"\chftn").unwrap().0;
            assert!(!before.contains("New") && !before.contains("Second"), "{s}");
            assert!(note.contains("{\\super\r\n\\chftn }"), "{s}");
        }
    }
}

#[test]
fn word_delimited_note_mark_does_not_add_a_paragraph() {
    let input = story("footnote", r"{\b First\par }{\i Second}");
    let file = open(input.as_bytes());
    let edited = run(
        &file,
        r#"[{"command":"swap","path":"/footnote[1]/p[1]","path2":"/footnote[1]/p[2]"}]"#,
    );
    let p = litchi_rtf::Package::from_bytes(&super::bytes(&edited)).unwrap();
    assert_eq!(p.notes()[0].content, "Second\nFirst");
}

#[test]
fn a_note_ending_in_a_literal_control_keeps_its_text() {
    let input = story("footnote", r"First\par Last\\par");
    let edited = run(
        &open(input.as_bytes()),
        r#"[{"command":"set","path":"/footnote[1]/p[1]","props":{"text":"New"}}]"#,
    );
    assert_eq!(text(&edited, "/footnote[1]"), "New\nLast\\par");
}
#[test]
fn export_keeps_header_and_footer_table_text() {
    for kind in ["header", "footer"] {
        let input = story(
            kind,
            r"Top\par \trowd\cellx1600\cellx3200\pard\intbl A\cell B\cell\row\pard Last",
        );
        let p = litchi_rtf::Package::parse(&input).unwrap();
        assert_eq!(p.sections()[0].headers_footers[0].text(), "Top\nABLast");
    }
}

#[cfg(all(
    feature = "conversion",
    feature = "doc",
    feature = "docx",
    feature = "odt"
))]
#[test]
fn conversions_include_each_header_and_footer_cell_in_order() {
    use litchi_core::FileFormat;
    let file=open(br"{\rtf1\ansi\sectd{\header Top\par\trowd\cellx1600\cellx3200\pard\intbl h1\cell h2\cell\row\pard End\par}{\footer\trowd\cellx1600\cellx3200\pard\intbl f1\cell f2\cell\row\pard Last\par}\pard Body\par}");
    for format in [FileFormat::Docx, FileFormat::Odt, FileFormat::Doc] {
        let converted = open(&file.convert_to(format).unwrap().output);
        for (path, expected) in [("/header[1]", "Toph1h2End"), ("/footer[1]", "f1f2Last")] {
            assert_eq!(
                text(&converted, path).replace('\n', ""),
                expected,
                "{format:?} {path}"
            );
        }
    }
}
#[test]
fn shallow_note_views_do_not_repeat_the_single_paragraph() {
    let file = open(br"{\rtf1\ansi Body{\footnote {\super\chftn} note {\b bold} end}\par}");
    let note = file.query("footnote").unwrap().next().unwrap().unwrap();
    assert_eq!(note.view().children().count(), 0);
    assert_eq!(text(&file, "/footnote[1]/p[1]"), " note bold end");
}

#[test]
fn equal_flat_note_table_text_is_a_noop() {
    let input = story(
        "footnote",
        r"\trowd\cellx1600\cellx3200\pard\intbl NewCell\cell Two\cell\row\pard ",
    );
    let file = open(input.as_bytes());
    let edited = run(
        &file,
        r#"[{"command":"set","path":"/footnote[1]","props":{"text":"NewCellTwo"}}]"#,
    );
    assert_eq!(source(&edited), input);
}

#[test]
fn removing_the_last_note_run_keeps_the_preceding_table() {
    for kind in ["footnote", "endnote"] {
        for end in [r"{\b tail}", r"{\b tail}{\pict\pngblip 89504e47}"] {
            let input = story(
                kind,
                &format!(r"Top\par \trowd\cellx1600\pard\intbl Cell\cell\row\pard {end}"),
            );
            let path = format!("/{kind}[1]");
            let file = open(input.as_bytes());
            let edited = run(
                &file,
                &format!(r#"[{{"command":"remove","path":"{path}/p[2]/r[1]"}}]"#),
            );
            assert_eq!(text(&edited, &format!("{path}/tbl[1]/tr[1]/tc[1]")), "Cell");
            assert!(!source(&edited).contains("tail"));
        }
    }
}

#[test]
fn unknown_scope_refusal_names_the_control() {
    let file=open(br"{\rtf1\ansi\pard One\par\foo3\b Bold \par still bold\par\b0\par {\bar9 in group\par next in group} tail\par}");
    match file.remove("/body/p[2]") {
        Ok(edited) => assert!(source(&edited).contains(r"\foo3")),
        Err(err) => {
            let reason = std::error::Error::source(&err).unwrap().to_string();
            assert!(reason.contains("unknown RTF control"), "{reason}");
        },
    }
}

#[test]
fn tracked_and_table_layout_failures_name_the_obstacle() {
    for (body, reason) in [
        (r"Head {\revised ins }{\deleted del }tail", "tracked"),
        (
            r"Head\par \trowd\cellx1500\intbl Cell\cell\row\pard End",
            "table",
        ),
    ] {
        let data = story("header", body);
        let file = open(data.as_bytes());
        for path in ["/header[1]", "/header[1]/p[1]"] {
            if let Err(err) = file.set(path, litchi_ops::wire_props! {"AlIgN"=>"center"}) {
                assert!(err.message().contains(reason), "{err}");
                assert_eq!(err.property_wire(), Some("AlIgN"));
            }
        }
    }
}

#[test]
fn two_tables_require_a_boundary_or_a_precise_refusal() {
    let row = r"\trowd\cellx1600\pard\intbl Cell\cell\row\pard ";
    let input = story("header", &format!(r"Top\par {row}Middle\par {row}Last"));
    for value in ["NEW", ""] {
        let result =
            open(input.as_bytes()).set("/header[1]", litchi_ops::wire_props! {"TeXt"=>value});
        match result {
            Ok(edited) => assert_eq!(source(&edited).matches("Cell").count(), 2),
            Err(e) => {
                assert!(e.message().contains("table"), "{e}");
                assert_eq!(e.property_wire(), Some("TeXt"));
            },
        }
    }
}

#[test]
fn wholly_revised_text_is_written_before_the_revision_marker() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        for command in [r"\revised", r"\deleted"] {
            for content in ["Old", ""] {
                let input = story(kind, &format!(r"{{{command} {content}}}"));
                let path = format!("/{kind}[1]");
                let file = open(input.as_bytes());
                let next = file
                    .set(path.as_str(), litchi_ops::wire_props! {"text"=>"New"})
                    .unwrap();
                let saved = source(&next);
                assert_eq!(text(&next, &path), "New");
                assert!(saved.contains(&format!(r"{{New}}{command}")), "{saved}");
            }
        }
    }
}

#[test]
fn flattened_table_text_keeps_the_first_cells_formatting() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        let input = story(
            kind,
            r"\trowd\cellx1600\pard\intbl {\b Cell}\cell\row\pard After",
        );
        let package = litchi_rtf::Package::parse(&input).unwrap();
        let format = if kind.ends_with("note") {
            package.notes()[0].formatting
        } else {
            package.sections()[0].headers_footers[0].paragraphs[0].formatting
        };
        assert!(format.bold, "{kind}");
    }
}

#[test]
fn cell_paragraph_edits_use_the_owning_story() {
    let row = r"\trowd\cellx1600\pard\intbl Cell\cell\row\pard ";
    for kind in ["header", "footer", "footnote", "endnote"] {
        let input =
            story(kind, &format!("{row}Tail")).replace(r"\pard Body", &format!("{row}Body"));
        let file = open(input.as_bytes());
        let cell = format!("/{kind}[1]/tbl[1]/tr[1]/tc[1]");
        for suffix in ["p[1]", "p[1]/r[1]"] {
            let path = format!("{cell}/{suffix}");
            assert_eq!(text(&file, &path), "Cell");
            let edited = file
                .set(path.as_str(), litchi_ops::wire_props! {"text"=>"Changed"})
                .unwrap();
            assert_eq!(text(&edited, &cell), "Changed");
            assert!(source(&edited).ends_with(&format!(r"{row}Body\par}}")));
        }
        let edited = run(
            &file,
            &format!(
                r#"[
            {{"command":"add","parent":"{cell}/p[1]","type":"run","props":{{"text":"Added","bold":true}}}},
            {{"command":"remove","path":"{cell}/p[1]/r[1]"}}
        ]"#
            ),
        );
        assert_eq!(text(&edited, &cell), "Added");
        assert!(source(&edited).ends_with(&format!(r"{row}Body\par}}")));
    }
}

#[test]
fn a_story_cell_has_the_same_current_text_as_the_flattened_story() {
    for kind in ["header", "footnote"] {
        let row =
            r"\trowd\cellx1600\pard\intbl Left{\deleted Gone}{\revised New}Right\cell\row\pard ";
        let input = story(kind, row);
        let file = open(input.as_bytes());
        let path = format!("/{kind}[1]/tbl[1]/tr[1]/tc[1]");
        assert_eq!(text(&file, &path), "LeftNewRight");
        let p = litchi_rtf::Package::parse(&input).unwrap();
        let flat = if kind == "header" {
            p.sections()[0].headers_footers[0].text()
        } else {
            p.notes()[0].content.to_string()
        };
        assert_eq!(flat.trim(), "LeftNewRight");
        assert_eq!(source(&file), input);
    }
}
