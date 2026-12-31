//! ODT section content and positions in the rebuilt stories.
use super::{File, FileFormat, create, open_bytes};
use litchi_ops::{BatchMode, ItemResult};

fn source(body: &str, header: &str) -> File {
    let styles = if header.starts_with("<office:styles") {
        ""
    } else {
        "<office:styles/>"
    };
    let automatic = if header.starts_with("<office:automatic-styles") {
        ""
    } else {
        "<office:automatic-styles/>"
    };
    open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
        {styles}{automatic}{header}
        <office:body><office:text>{body}</office:text></office:body></office:document>"#).into_bytes()).unwrap()
}

fn check(source: &File, verify: impl Fn(&File)) {
    let dump = source.dump().unwrap();
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        assert!(
            !commit
                .value()
                .iter()
                .any(|r| matches!(r, ItemResult::Failed(_)))
        );
        verify(&open_bytes(commit.file().to_bytes().unwrap()).unwrap());
    }
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn sections_keep_their_own_block_ordinals() {
    let file = source(
        r#"<text:p>Before</text:p>
    <text:section text:name="Outer" text:display="none" text:protected="true">
      <text:h text:outline-level="2">Title</text:h>
      <text:p>A<draw:frame svg:width="4cm" svg:height="2cm" text:anchor-type="as-char"><draw:text-box><text:p>Box</text:p></draw:text-box></draw:frame>B</text:p>
      <text:list><text:list-item><text:p>List</text:p></text:list-item></text:list>
      <table:table><table:table-row><table:table-cell><text:section text:name="In cell"><text:p>Cell</text:p></text:section><text:p>Tail</text:p></table:table-cell></table:table-row></table:table>
      <text:section text:name="Inner"><text:p>Child</text:p></text:section>
    </text:section><text:p>After</text:p>"#,
        "",
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("Outer") && w.to_string().contains("hidden"))
    );
    check(&file, |copy| {
        assert_eq!(copy.text().unwrap(), file.text().unwrap());
        assert_eq!(text(copy, "/body/p[2]"), "After");
        assert_eq!(text(copy, "/body/section[1]/h[1]"), "Title");
        assert_eq!(
            text(copy, "/body/section[1]/p[1]/frame[1]/textbox[1]"),
            "Box"
        );
        assert_eq!(text(copy, "/body/section[1]/p[2]"), "List");
        assert_eq!(
            text(copy, "/body/section[1]/tbl[1]/tr[1]/tc[1]/section[1]/p[1]"),
            "Cell"
        );
        assert_eq!(text(copy, "/body/section[1]/section[1]/p[1]"), "Child");
        let section = copy.get("/body/section[1]").unwrap();
        for key in ["hidden", "protected"] {
            assert!(
                section
                    .view()
                    .format()
                    .unwrap()
                    .into_iter()
                    .any(|p| p.key() == key && p.to_string() == "true")
            );
        }
    });
}

#[test]
fn sections_in_notes_and_headers_and_unrepresentable_sections() {
    let file = source(
        r#"<text:p>Host<text:note text:note-class="footnote"><text:note-body><text:p>Short</text:p></text:note-body></text:note>
      <text:note text:note-class="footnote"><text:note-body><text:section text:name="Note"><text:p>Note body</text:p></text:section></text:note-body></text:note></text:p>
      <text:section text:display="none"><text:p>Unwrapped</text:p></text:section><text:p>End</text:p>"#,
        r#"<office:master-styles><style:master-page style:name="Standard"><style:header><text:section text:name="HeaderBlock" text:display="none"><text:p>Header</text:p></text:section></style:header></style:master-page></office:master-styles>"#,
    );
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("HeaderBlock") && w.to_string().contains("hidden"))
            .count(),
        1
    );
    check(&file, |copy| {
        assert_eq!(
            text(copy, "/body/p[1]/footnote[2]/section[1]/p[1]"),
            "Note body"
        );
        assert_eq!(text(copy, "/header[1]"), "Header");
        assert_eq!(text(copy, "/body/p[2]"), "Unwrapped");
        assert_eq!(text(copy, "/body/p[3]"), "End");
    });
}

#[test]
fn real_hidden_section_is_not_exposed_and_the_index_text_occurs_once() {
    let file = open_bytes(include_bytes!("../../../../test-data/libreoffice-core/sw/qa/extras/uiwriter/data/IndexElementsInHiddenSections.fodt").to_vec()).unwrap();
    check(&file, |copy| {
        assert_eq!(
            copy.text().unwrap().split_whitespace().collect::<Vec<_>>(),
            file.text().unwrap().split_whitespace().collect::<Vec<_>>()
        );
    });
}

#[test]
fn cached_index_and_field_results_are_not_repeated() {
    let file = source(
        r#"<text:section text:name="Contents">
        <text:table-of-content text:name="Topics"><text:table-of-content-source text:outline-level="3"/>
        <text:index-body><text:p>Chapter one</text:p></text:index-body></text:table-of-content>
        <text:p>Page <text:page-number>5</text:page-number> of ten</text:p>
        </text:section>"#,
        "",
    );
    check(&file, |copy| {
        assert_eq!(
            copy.text().unwrap().lines().collect::<Vec<_>>(),
            ["Chapter one", "Page 5 of ten"]
        );
    });
}

#[test]
fn long_blocks_and_more_paragraphs_than_commands_keep_their_text() {
    for content in [
        "<text:p>item</text:p>".repeat(10_005),
        format!("<text:p>{}</text:p>", "é".repeat(600_000)),
    ] {
        let file = source(
            &format!(
                r#"<text:section text:name="Large" text:display="none">{content}</text:section><text:p>Last</text:p>"#
            ),
            "",
        );
        let dump = file.dump().unwrap();
        assert!(
            dump.items().len()
                <= litchi_ops::transaction::SemanticLimits::default().max_operations()
        );
        if !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("section"))
        {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.to_string().contains("Large") && w.to_string().contains("hidden"))
            );
        }
        let text = |doc: &File| {
            doc.text()
                .unwrap()
                .split_whitespace()
                .collect::<Vec<_>>()
                .join(" ")
        };
        let expected = text(&file);
        check(&file, |copy| assert_eq!(text(copy), expected));
    }
}

const RED: &str = r##"<office:automatic-styles><style:style style:name="Red" style:family="text"><style:text-properties fo:color="#ff0000" fo:font-size="14pt"/></style:style></office:automatic-styles>"##;

#[test]
fn fields_keep_styled_runs_and_repeated_results_in_place() {
    let file = source(
        r#"<text:p>x <text:span text:style-name="Red">red</text:span> y <text:page-number>7</text:page-number> z</text:p>
        <text:section text:name="Captions"><text:p><text:sequence>1</text:sequence><text:span text:style-name="Red">1</text:span><text:sequence>1</text:sequence> cap</text:p></text:section>"#,
        RED,
    );
    check(&file, |copy| {
        for (path, content, red, result) in [
            ("/body/p[1]", "x red y 7 z", "red", 4),
            ("/body/section[1]/p[1]", "111 cap", "1", 3),
        ] {
            assert_eq!(text(copy, path), content);
            let run = format!("{path}/r[2]");
            assert_eq!(text(copy, &run), red);
            for (key, expected) in [("color", "#FF0000"), ("size", "14pt")] {
                assert!(
                    copy.get(&run)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == key && p.to_string() == expected)
                );
            }
            assert_eq!(
                text(copy, &format!("{path}/r[{result}]")),
                if result == 4 { "7" } else { "1" }
            );
        }
    });
}

#[test]
fn a_hidden_header_section_names_the_exposure() {
    let f = source(
        "<text:p>A</text:p>",
        r#"<office:master-styles><style:master-page style:name="Standard"><style:header><text:section text:name="Private" text:display="none"><text:p>Secret</text:p></text:section></style:header></style:master-page></office:master-styles>"#,
    );
    assert!(
        f.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("Private") && w.to_string().contains("visible"))
    );
}

#[test]
fn extra_blocks_cannot_displace_colours_at_the_command_limit() {
    let red = r#"<text:p><text:span text:style-name="Red">red</text:span></text:p>"#;
    let section = format!(
        r#"<text:section text:name="Spare">{}</text:section>"#,
        "<text:p>extra</text:p>".repeat(6)
    );
    for extra in [
        r#"<text:h text:outline-level="1">Title</text:h>"#.repeat(20),
        section.repeat(5),
        "<text:p>x<text:page-number>1</text:page-number>y</text:p>".repeat(3),
    ] {
        let file = source(&format!("{}{extra}", red.repeat(4995)), RED);
        let dump = file.dump().unwrap();
        assert!(dump.items().len() <= 10_000);
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|w| w.to_string().contains("kept field results"))
        );
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(litchi_ops::Key::wire("color")).is_some()))
                .count(),
            4995
        );
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.to_string().contains("limit"))
        );
    }
}

#[test]
fn required_metadata_and_marks_survive_large_sections() {
    let text = "<text:p>Word</text:p>".repeat(2000);
    let host = r#"<text:p text:style-name="Page">Host<office:annotation><text:p>keep</text:p></office:annotation></text:p>"#;
    let style = r#"<office:styles><style:default-style style:family="paragraph"><style:text-properties fo:font-size="12pt"/></style:default-style><style:style style:name="Page" style:family="paragraph"><style:paragraph-properties fo:break-after="page"/></style:style></office:styles>"#;
    let main = source(host, style).dump().unwrap();
    let augmented = source(
        &format!(r#"{host}<text:section text:name="Big">{text}</text:section>"#),
        style,
    )
    .dump()
    .unwrap();
    let items = serde_json::to_value(&main).unwrap();
    let added = serde_json::to_value(&augmented).unwrap();
    for command in items.as_array().unwrap() {
        assert!(
            added.as_array().unwrap().contains(command),
            "missing {command}"
        );
    }
    assert!(items.to_string().contains("docDefaults.fontSize"));
    assert!(items.to_string().contains("breakAfter"));
    assert!(items.to_string().contains("comment"));
}

#[test]
fn headings_keep_their_anchors_around_a_section_and_cached_index() {
    let file = source(
        r#"<text:table-of-content text:name="Contents"><text:table-of-content-source text:outline-level="3"/><text:index-body><text:p>Entries</text:p></text:index-body></text:table-of-content>
    <text:h text:outline-level="1">Before</text:h>
    <text:section text:name="Body"><text:h text:outline-level="2">Inside</text:h></text:section>
    <text:h text:outline-level="1"><text:bookmark text:name="_TocEnd"/>After</text:h><text:p>Last</text:p>"#,
        "",
    );
    check(&file, |copy| {
        assert_eq!(
            copy.text().unwrap().split_whitespace().collect::<Vec<_>>(),
            ["Entries", "Before", "Inside", "After", "Last"]
        );
        assert_eq!(text(copy, "/body/h[2]"), "After");
        copy.get("/body/h[2]/bookmark[1]").unwrap();
    });
}

#[test]
fn section_words_cannot_overflow_best_effort_history() {
    let words = "ten words ".repeat(1000);
    let mut seed = 7u64;
    let mut body = "<text:p>Keep</text:p>".repeat(5);
    for index in 0..80 {
        let content: String = (0..100_000)
            .map(|_| {
                seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1);
                (b'a' + ((seed >> 32) % 26) as u8) as char
            })
            .collect();
        body.push_str(&format!(r#"<text:section text:name="Large{index}"><text:p>{words}{content}</text:p></text:section>"#));
    }
    let file = source(&body, "");
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("limit"))
    );
    check(&file, |copy| {
        let text = copy.text().unwrap();
        assert!(text.starts_with("Keep"));
        assert!(
            text.split_whitespace()
                .filter(|word| word.len() > 5)
                .all(|word| word.len() == 100_000)
        );
    });
}

#[test]
fn a_shorter_section_representation_retains_its_boundary() {
    let mut body = String::new();
    for i in 0..300 {
        body.push_str(&format!(
            r#"<text:section text:name="S{i}">{}</text:section>"#,
            r#"<text:p>t <text:span text:style-name="Red">red</text:span></text:p>"#.repeat(3)
        ));
    }
    let dump = source(&body, RED).dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("section"))
            .count(),
        300
    );
}

#[test]
fn promoted_paragraphs_cannot_retarget_later_fields_or_notes() {
    let file = source(
        r#"<text:section><text:p>lifted</text:p></text:section>
        <text:p>info<text:page-number>7</text:page-number>end</text:p>
        <text:p>host<text:note text:note-class="footnote"><text:note-body><text:section text:name="Note"><text:p>inside</text:p></text:section></text:note-body></text:note></text:p>"#,
        "",
    );
    check(&file, |copy| {
        assert_eq!(text(copy, "/body/p[1]"), "lifted");
        assert_eq!(text(copy, "/body/p[2]"), "info7end");
        assert_eq!(
            text(copy, "/body/p[3]/footnote[1]/section[1]/p[1]"),
            "inside"
        );
    });
}

#[test]
fn deferred_lists_reference_the_replayed_numbering_definition() {
    let file = source(
        r#"<text:section text:name="Items"><text:list text:style-name="litchi_Number1"><text:list-item><text:p>entry</text:p></text:list-item></text:list></text:section>"#,
        r#"<office:automatic-styles><text:list-style style:name="litchi_Number1"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:automatic-styles>"#,
    );
    check(&file, |copy| {
        assert_eq!(text(copy, "/body/section[1]/p[1]"), "entry");
        assert!(
            copy.get("/body/section[1]/p[1]")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "numId" && p.to_string() == "1")
        );
    });
}

#[test]
fn section_replies_count_required_comments() {
    let file = source(
        r#"<text:p>b<office:annotation office:name="c1"><text:p>First</text:p></office:annotation></text:p>
        <text:section text:name="Later"><text:p>a<office:annotation office:name="c2"><text:p>Parent</text:p></office:annotation><office:annotation office:name="reply" loext:parent-name="c2"><text:p>Reply</text:p></office:annotation></text:p></text:section>"#,
        "",
    );
    check(&file, |copy| {
        assert!(
            copy.get("/body/section[1]/p[1]/comment[2]")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "parentId" && p.to_string() == "2")
        );
    });
}

#[test]
fn a_large_literal_paragraph_fits_without_consuming_a_snapshot_per_small_chunk() {
    let words = "text ".repeat(1_000_000);
    let body = format!(
        r#"<text:p>First</text:p><text:section text:name="Long"><text:p>{words}</text:p></text:section><text:p>Last</text:p>"#
    );
    let file = source(&body, "");
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("section"))
    );
    check(&file, |copy| {
        assert_eq!(text(copy, "/body/section[1]/p[1]").len(), words.len())
    });
}

#[test]
fn indexed_sections_and_headings_use_their_actual_replay_neighbours() {
    let index = r#"<text:table-of-content text:name="Contents"><text:table-of-content-source text:outline-level="3"/><text:index-body><text:p>Index</text:p><text:p>Entry</text:p></text:index-body></text:table-of-content>"#;
    let heading = |n| {
        format!(
            r#"<text:h text:outline-level="1"><text:bookmark-start text:name="_Toc{n}"/>h{n}<text:bookmark-end text:name="_Toc{n}"/></text:h>"#
        )
    };
    let (h1, h2, h3, h4, h5) = (heading(1), heading(2), heading(3), heading(4), heading(5));
    let s = r#"<text:section text:name="S"><text:p>s1</text:p></text:section>"#;
    let mixed = format!(
        r#"<text:section text:name="Mix"><text:p>s1</text:p>{h2}<text:p>s2</text:p></text:section>"#
    );
    let u = format!("<text:section><text:p>u1</text:p>{h2}<text:p>u2</text:p></text:section>");
    for body in [
        format!("{index}<text:p>a</text:p>{s}{h1}<text:p>b</text:p>"),
        format!(
            r#"{index}{h1}{mixed}{h3}<text:section text:name="V"><text:p>s3</text:p></text:section>{h4}<text:p>b</text:p>{h5}"#
        ),
        format!("{index}{h1}<text:p>b</text:p>{u}{h3}<text:p>c</text:p>"),
        format!(
            "<text:section>{h1}<text:p>u1</text:p></text:section>{index}{h2}<text:p>c</text:p>"
        ),
        format!("{s}{index}{h1}{u}{h3}"),
        format!("{index}{h1}{s}{h2}"),
    ] {
        let file = source(&body, "");
        check(&file, |copy| {
            assert_eq!(copy.text().unwrap(), file.text().unwrap(), "{body}");
            assert_eq!(copy.query("toc").unwrap().count(), 1);
            for h in copy.query("heading").unwrap() {
                let h = h.unwrap();
                let label = h.view().text().unwrap().unwrap().into_owned();
                let path = format!("{}/bookmark[1]", h.positional_path());
                assert!(
                    copy.get(&path)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "name"
                            && p.to_string() == format!("_Toc{}", &label[1..]))
                );
            }
        });
    }
}
#[test]
fn ordinary_coloured_runs_leave_room_for_a_short_section() {
    let red = r#"<text:p>t <text:span text:style-name="Red">red</text:span> u</text:p>"#;
    let row = format!(
        "<table:table-row>{}</table:table-row>",
        "<table:table-cell><text:p>v</text:p></table:table-cell>".repeat(3)
    );
    let table = format!("<table:table>{}</table:table>", row.repeat(5));
    for body in [red.repeat(700), table.repeat(60)] {
        let file = source(
            &format!(
                r#"{body}<text:section text:name="End"><text:p>a</text:p><text:p>b</text:p><text:p>c</text:p></text:section>"#
            ),
            RED,
        );
        let dump = file.dump().unwrap();
        assert!(
            dump.items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("section"))
        );
    }
}

#[test]
fn compact_body_forgets_old_table_and_index_paths() {
    let table = r#"<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="35"><text:p>35</text:p></table:table-cell></table:table-row></table:table>"#;
    let heading = r#"<text:h text:outline-level="1">Title</text:h>"#;
    let section = r#"<text:section text:name="S"><text:p>End</text:p></text:section>"#;
    let toc = r#"<text:table-of-content text:name="Topics"><text:table-of-content-source text:outline-level="3"/><text:index-body><text:p>Cache</text:p></text:index-body></text:table-of-content>"#;
    let file = source(
        &format!(
            "{heading}{table}{}{section}{toc}",
            "<text:p>x</text:p>".repeat(10_005)
        ),
        "",
    );
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.path.as_deref().is_some_and(|p| p.contains("/tc[")))
    );
    check(&file, |copy| {
        let text = copy.text().unwrap();
        assert_eq!(text.matches("Title").count(), 1);
        assert_eq!(text.matches("35").count(), 1);
        assert_eq!(text.matches("End").count(), 1);
    });
}

#[test]
fn typed_cells_are_published_after_their_section_tables() {
    let table = |value| {
        format!(
            r#"<table:table table:name="Table{value}"><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="{value}"><text:p>{value}</text:p></table:table-cell></table:table-row></table:table>"#
        )
    };
    let file = source(
        &format!(
            r#"{}<text:section text:name="Figures">{}<text:section text:name="Nested">{}</text:section></text:section>"#,
            table(10),
            table(20),
            table(30)
        ),
        "",
    );
    let property = |file: &File, path: &str| {
        file.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "value")
            .map(|p| p.to_string())
    };
    check(&file, |copy| {
        for (prefix, expected) in [
            ("/body", "10"),
            ("/body/section[1]", "20"),
            ("/body/section[1]/section[1]", "30"),
        ] {
            let path = format!("{prefix}/tbl[1]/tr[1]/tc[1]");
            assert_eq!(text(copy, &path), expected);
            assert_eq!(property(copy, &path), property(&file, &path));
        }
    });
}

#[test]
fn compact_section_preserves_the_displayed_text_of_typed_cells() {
    let table = r#"<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell office:value-type="percentage" office:value="0.35"><text:p>35.00%</text:p></table:table-cell></table:table-row></table:table>"#;
    let section = format!(
        r#"<text:section text:name="S">{table}{}<text:h text:outline-level="2">End</text:h></text:section>"#,
        "<text:p>Body</text:p>".repeat(10_005)
    );
    let file = source(&section, "");
    check(&file, |copy| {
        let words = copy.text().unwrap();
        assert_eq!(words.matches("35.00%").count(), 1);
        assert_eq!(text(copy, "/body/section[1]/h[1]"), "End");
    });
}
