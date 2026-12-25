//! Writer list markers and frame text in a reopened Word document.
#![cfg(feature = "odt")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_docx::{Package, list::ListMarker};

fn to_docx(source: &[u8]) -> Package {
    let result = convert(source, FileFormat::Docx, &Options::new()).unwrap();
    Package::from_bytes(&result.output).unwrap()
}

#[test]
fn docx_numbering_reproduces_writer_labels_without_prefixing_run_text() {
    let source = include_bytes!("../../../test-data/odf/odt/list-counters.fodt");
    let pkg = to_docx(source);
    let doc = pkg.document().unwrap();
    let items = doc.list_items().unwrap();
    let markers: Vec<_> = items
        .iter()
        .map(|i| match &i.marker {
            ListMarker::Text(text) => text.as_str(),
            _ => panic!("expected generated counter"),
        })
        .collect();
    assert_eq!(
        markers,
        [
            "I.", "(C)", "C.ii.", "C.ii.1:", "C.iv.", "(D)", "D.ii.", "I.1.", "(E)", "(C)", "6.",
            "V.", "V.1.", "VI.", "7.", "8."
        ]
    );
    assert_eq!(items[1].text, "Alpha");
    assert_eq!(items[10].text, "New style");
    let (model, _) = litchi_docx::compose::read(&pkg).unwrap();
    let restart = model
        .body
        .iter()
        .find_map(|b| {
            let litchi_docx::compose::Block::Paragraph(p) = b else {
                return None;
            };
            match p.inlines.first()? {
                litchi_docx::compose::Inline::Text { text, .. } if text == "Restart" => {
                    p.props.numbering?.instance
                },
                _ => None,
            }
        })
        .unwrap();
    assert_eq!(model.numbering.instances[restart].start_overrides, [(0, 3)]);
}

#[test]
fn docx_keeps_nested_caption_and_table_text_in_the_frame_story() {
    let pkg = to_docx(include_bytes!(
        "../../../test-data/odf/odt/frame-content.fodt"
    ));
    let text = pkg.document().unwrap().text().unwrap();
    assert!(
        text.contains("Before after\nNested caption\nNext line\nWest\tEast\nEnd of frame"),
        "{text:?}"
    );
    assert_eq!(text.matches("Nested caption").count(), 1);
}

#[test]
fn docx_keeps_the_display_of_uncached_fixed_dates_and_numeric_cells() {
    let pkg = to_docx(include_bytes!(
        "../../../test-data/odf/odt/uncached-values.fodt"
    ));
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    use litchi_docx::compose::{Block, Inline};
    let [Block::Paragraph(p), Block::Table(table), ..] = &doc.body[..] else {
        panic!("expected a date and a table")
    };
    let text = |p: &litchi_docx::compose::Paragraph| {
        p.inlines
            .iter()
            .filter_map(|i| match i {
                Inline::Text { text, .. } => Some(text.as_str()),
                _ => None,
            })
            .collect::<String>()
    };
    assert_eq!(text(p), "Day 2025-04-06");
    let cells = table.rows[0]
        .cells
        .iter()
        .map(|cell| {
            let Block::Paragraph(p) = &cell.blocks[0] else {
                panic!("expected a value")
            };
            text(p)
        })
        .collect::<Vec<_>>();
    assert_eq!(cells, ["9,876.50", "12.5%"]);
}

fn numbered_source(styles: &str, body: &str) -> String {
    format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:styles>{styles}</office:styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
    )
}

fn numbered_xml(styles: &str, body: &str) -> Package {
    to_docx(numbered_source(styles, body).as_bytes())
}

const DECIMAL: &str = r#"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"#;

#[test]
fn displaced_lists_resume_in_fresh_instances_seeded_with_their_actual_values() {
    let pkg = numbered_xml(
        DECIMAL,
        r#"
        <text:list text:style-name="L" xml:id="A"><text:list-item><text:p>First</text:p></text:list-item><text:list-item><text:p>Second</text:p></text:list-item></text:list>
        <text:list text:style-name="L" xml:id="B"><text:list-item><text:p>Restart</text:p></text:list-item></text:list>
        <text:list text:style-name="L" text:continue-list="A"><text:list-item><text:p>Third</text:p></text:list-item></text:list>
        <text:list text:style-name="L" text:continue-list="B"><text:list-item><text:p>Other</text:p></text:list-item></text:list>"#,
    );
    let doc = pkg.document().unwrap();
    assert_eq!(
        doc.text_with_list_labels().unwrap().replace('\t', " "),
        "1. First\n2. Second\n1. Restart\n3. Third\n2. Other"
    );
    let (model, _) = litchi_docx::compose::read(&pkg).unwrap();
    let seeds = model
        .numbering
        .instances
        .iter()
        .map(|i| i.start_overrides.as_slice())
        .collect::<Vec<_>>();
    assert_eq!(seeds, [&[][..], &[(0, 1)], &[(0, 3)], &[(0, 2)]]);
}

#[test]
fn frame_lists_keep_separate_counters_and_have_boundaries() {
    let pkg = numbered_xml(
        DECIMAL,
        r#"
        <text:list text:style-name="L"><text:list-item><text:p>Body</text:p></text:list-item></text:list>
        <text:p>Host<draw:frame><draw:text-box><text:list text:style-name="L" text:continue-numbering="true"><text:list-item><text:p>Inside</text:p></text:list-item></text:list></draw:text-box></draw:frame>Tail</text:p>
        <text:list text:style-name="L" text:continue-numbering="true"><text:list-item><text:p>Resume</text:p></text:list-item></text:list>"#,
    );
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "1. Body\nHost\n1. Inside\nTail\n2. Resume"
    );
}

#[test]
fn literal_markers_cover_rollover_consecutive_numbering_and_tenth_level() {
    let alphabet = DECIMAL.replace(
        r#"style:num-format="1""#,
        r#"style:num-format="A" text:start-value="26""#,
    );
    let pkg = numbered_xml(
        &alphabet,
        r#"<text:list text:style-name="L"><text:list-item><text:p>Last</text:p></text:list-item><text:list-item><text:p>First</text:p></text:list-item><text:list-item><text:p>Next</text:p></text:list-item></text:list>"#,
    );
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "Z. Last\nAA. First\nAB. Next"
    );
    let mut body = String::new();
    let mut levels = String::new();
    for i in 1..=10 {
        let format = if i == 2 { "a" } else { "1" };
        levels += &format!(
            r#"<text:list-level-style-number text:level="{i}" style:num-format="{format}" text:display-levels="{i}" style:num-suffix="."/>"#
        );
        body +=
            &format!(r#"<text:list text:style-name="L"><text:list-item><text:p>Item{i}</text:p>"#);
    }
    body += &"</text:list-item></text:list>".repeat(10);
    for (consecutive, expected) in [
        (true, "1.b.3.4.5.6.7.8.9.10. Item10"),
        (false, "1.a.1.1.1.1.1.1.1.1. Item10"),
    ] {
        let styles = format!(
            r#"<text:list-style style:name="L" text:consecutive-numbering="{consecutive}">{levels}</text:list-style>"#
        );
        let pkg = numbered_xml(&styles, &body);
        assert!(pkg.document().unwrap().text().unwrap().ends_with(expected));
    }
}

#[test]
fn fixed_date_keeps_its_cached_spans_and_does_not_refresh() {
    let pkg = numbered_xml(
        "",
        r#"<text:p>Day <text:date text:fixed="true" text:date-value="2025-04-06"><text:span>Cached</text:span> date</text:date></text:p>"#,
    );
    assert_eq!(pkg.document().unwrap().text().unwrap(), "Day Cached date");
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    let litchi_docx::compose::Block::Paragraph(p) = &doc.body[0] else {
        panic!("expected date paragraph")
    };
    assert!(
        !p.inlines
            .iter()
            .any(|i| matches!(i, litchi_docx::compose::Inline::FieldCode { .. }))
    );
}

#[test]
fn consecutive_bullets_remain_native_word_list_items() {
    let pkg = numbered_xml(
        r#"<text:list-style style:name="L" text:consecutive-numbering="true"><text:list-level-style-bullet text:level="1" text:bullet-char="◆"/></text:list-style>"#,
        r#"<text:list text:style-name="L"><text:list-item><text:p>First</text:p></text:list-item><text:list-item><text:p>Second</text:p></text:list-item></text:list>"#,
    );
    let doc = pkg.document().unwrap();
    let items = doc.list_items().unwrap();
    assert_eq!(items.len(), 2);
    assert_eq!(items[0].text, "First");
    assert_eq!(items[1].text, "Second");
    for item in items {
        assert_eq!(item.marker, ListMarker::Text("◆".into()));
    }
}

#[test]
fn alphabetic_parents_restart_native_children_after_rollover() {
    let styles = r#"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="A" text:start-value="26" style:num-suffix="."/><text:list-level-style-number text:level="2" style:num-format="1" style:num-suffix="."/></text:list-style>"#;
    let body = r#"<text:list-item><text:p>Parent</text:p><text:list><text:list-item><text:p>Child</text:p></text:list-item></text:list></text:list-item>"#;
    let pkg = numbered_xml(
        styles,
        &format!(
            r#"<text:list text:style-name="L">{}</text:list>"#,
            body.repeat(3)
        ),
    );
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "Z. Parent\n1. Child\nAA. Parent\n1. Child\nAB. Parent\n1. Child"
    );
}

#[test]
fn incomplete_outline_and_continuation_headings_agree_with_writer() {
    let styles = format!(
        r#"{DECIMAL}<text:outline-style style:name="Outline"><text:outline-level-style text:level="1" style:num-suffix="."/><text:outline-level-style text:level="3" style:num-format="i" style:num-suffix="." text:display-levels="3"/></text:outline-style>"#
    );
    let body = r#"<text:list text:style-name="L"><text:list-item><text:h text:outline-level="1" text:is-list-header="true">Header</text:h></text:list-item><text:list-item><text:p>Item</text:p><text:h text:outline-level="1">More</text:h></text:list-item></text:list><text:h text:outline-level="1">First</text:h><text:h text:outline-level="2">Gap</text:h><text:h text:outline-level="3">Child</text:h><text:h text:outline-level="1">Second</text:h>"#;
    let pkg = numbered_xml(&styles, body);
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "Header\n1. Item\nMore\n1. First\nGap\n1.i. Child\n2. Second"
    );
}

#[test]
fn structural_parent_keeps_the_previous_child_sequence() {
    let styles = DECIMAL.replace("</text:list-style>",r#"<text:list-level-style-number text:level="2" text:display-levels="2" style:num-format="a" style:num-suffix="."/></text:list-style>"#);
    let body = r#"<text:list text:style-name="L"><text:list-item><text:p>A</text:p><text:list><text:list-item><text:p>B</text:p></text:list-item></text:list></text:list-item><text:list-item><text:list><text:list-item><text:p>C</text:p></text:list-item></text:list></text:list-item></text:list>"#;
    let pkg = numbered_xml(&styles, body);
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "1. A\n1.a. B\n1.b. C"
    );
}

#[test]
fn tenth_outline_level_is_a_literal_in_word() {
    let styles = r#"<text:outline-style style:name="Outline"><text:outline-level-style text:level="1" style:num-format="1" style:num-suffix="."/><text:outline-level-style text:level="10" style:num-format="i" style:num-suffix="."/></text:outline-style>"#;
    let pkg = numbered_xml(
        styles,
        r#"<text:h text:outline-level="1">Parent</text:h><text:h text:outline-level="10">Deep</text:h>"#,
    );
    assert_eq!(
        pkg.document()
            .unwrap()
            .text_with_list_labels()
            .unwrap()
            .replace('\t', " "),
        "1. Parent\ni. Deep"
    );
}

#[test]
fn note_citation_suppresses_a_literal_but_advances_the_counter() {
    use litchi_docx::compose::{Block, Inline};
    let styles = DECIMAL.replace(
        r#"style:num-format="1""#,
        r#"style:num-format="A" text:start-value="27""#,
    );
    let body = r#"<text:p>Host<text:note text:id="n" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:list text:style-name="L"><text:list-item><text:p>First</text:p></text:list-item><text:list-item><text:p>Next</text:p></text:list-item></text:list></text:note-body></text:note></text:p>"#;
    let (model, _) = litchi_docx::compose::read(&numbered_xml(&styles, body)).unwrap();
    let rows = model.endnotes[0]
        .blocks
        .iter()
        .map(|block| {
            let Block::Paragraph(p) = block else {
                panic!("expected note paragraph")
            };
            p.inlines
                .iter()
                .filter_map(|i| match i {
                    Inline::Text { text, .. } => Some(text.as_str()),
                    _ => None,
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>();
    assert_eq!(rows, ["First", "AB. Next"]);
}

fn with_note(kind: &str, content: &str) -> String {
    format!(
        r#"<text:p>Host<text:note text:id="n" text:note-class="{kind}"><text:note-citation>i</text:note-citation><text:note-body>{content}</text:note-body></text:note></text:p>"#
    )
}

// Writer reads starts directly from the abstract definitions in a note.
// Group consecutive paragraphs by instance to check both the start value
// and the levels that continue from it.
fn note_sequences(pkg: &Package, kind: &str) -> Vec<(u32, Vec<u8>)> {
    use litchi_docx::compose::Block;
    let (doc, _) = litchi_docx::compose::read(pkg).unwrap();
    let note = match kind {
        "footnote" => &doc.footnotes[0],
        "endnote" => &doc.endnotes[0],
        _ => unreachable!(),
    };
    let mut sequences = Vec::new();
    let mut previous = None;
    for block in &note.blocks {
        let Block::Paragraph(p) = block else {
            panic!("expected note paragraph")
        };
        let Some(numbering) = p.props.numbering else {
            continue;
        };
        let id = numbering.instance.unwrap();
        let instance = &doc.numbering.instances[id];
        assert!(instance.start_overrides.is_empty());
        let definition = &doc.numbering.definitions[instance.definition];
        if previous != Some(id) {
            sequences.push((definition.levels[0].start, Vec::new()));
            previous = Some(id);
        }
        sequences.last_mut().unwrap().1.push(numbering.level);
    }
    sequences
}

#[test]
fn note_restarts_use_distinct_definitions_while_body_restarts_keep_overrides() {
    for (first, second, expected) in [
        (
            "",
            r#"text:start-value="4""#,
            vec![(1, vec![0]), (4, vec![0, 0])],
        ),
        (r#"text:start-value="4""#, "", vec![(4, vec![0, 0, 0])]),
    ] {
        let list = format!(
            r#"<text:list text:style-name="L">
            <text:list-header><text:p>Title</text:p></text:list-header>
            <text:list-item {first}><text:p>Alpha</text:p></text:list-item>
            <text:list-item {second}><text:p>Beta</text:p></text:list-item>
            <text:list-item><text:p>Gamma</text:p></text:list-item></text:list>"#
        );
        for kind in ["footnote", "endnote"] {
            let pkg = numbered_xml(DECIMAL, &with_note(kind, &list));
            assert_eq!(note_sequences(&pkg, kind), expected);
        }
        let body = numbered_xml(DECIMAL, &list);
        let (doc, _) = litchi_docx::compose::read(&body).unwrap();
        assert_eq!(doc.numbering.definitions.len(), 1);
        assert_eq!(doc.numbering.definitions[0].levels[0].start, 1);
        assert_eq!(
            doc.numbering.instances.last().unwrap().start_overrides,
            [(0, 4)]
        );
    }
}

#[test]
fn combined_note_restarts_survive_headers_nesting_and_alphabetic_rollover() {
    let title = "<text:list-header><text:p>Title</text:p></text:list-header>";
    let nested = "<text:list-header><text:p>Title</text:p><text:list><text:list-item><text:p>SubTitle</text:p></text:list-item></text:list></text:list-header>";
    let header = r#"<text:list-header><text:h text:outline-level="1" text:is-list-header="true">Header</text:h><text:p>Subtitle</text:p></text:list-header>"#;
    for kind in ["footnote", "endnote"] {
        for (format, start) in [("1", ""), ("A", r#"text:start-value="27""#)] {
            let styles = format!(
                r#"{DECIMAL}
                <text:list-style style:name="K">
                 <text:list-level-style-number text:level="1" style:num-format="{format}" style:num-suffix="."/>
                 <text:list-level-style-number text:level="2" style:num-format="1" style:num-suffix="." text:display-levels="2"/>
                </text:list-style>
                <text:outline-style style:name="Outline"><text:outline-level-style text:level="1" style:num-format="1" style:num-suffix="."/></text:outline-style>"#
            );
            for (lead, head) in [
                ("", title),
                ("", nested),
                ("", header),
                ("<text:p>Lead</text:p>", title),
            ] {
                let note = with_note(
                    kind,
                    &format!(
                        r#"{lead}<text:list text:style-name="K">{head}
                    <text:list-item {start}><text:p>NoteA</text:p><text:list><text:list-item><text:p>SubA</text:p></text:list-item></text:list></text:list-item>
                    <text:list-item><text:p>NoteB</text:p></text:list-item>
                    <text:list-item text:start-value="4"><text:p>NoteC</text:p></text:list-item></text:list>"#
                    ),
                );
                let resume = if head == title {
                    r#"text:continue-numbering="true""#
                } else {
                    r#"text:continue-list="body""#
                };
                let body = format!(
                    r#"<text:list text:style-name="L" xml:id="body"><text:list-item><text:p>First</text:p></text:list-item></text:list>{note}
                    <text:list text:style-name="L" {resume}><text:list-item><text:p>Second</text:p></text:list-item></text:list>"#
                );
                let source = numbered_source(&styles, &body);
                let packed = litchi_odt::flat::Document::from_bytes(source.as_bytes())
                    .unwrap()
                    .to_package()
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                let mut expected = Vec::new();
                if head == nested {
                    expected.push((1, vec![1]));
                }
                // Word cannot express Writer's AA, AA.1, AB as native labels.
                if format == "1" {
                    expected.push((if head == nested { 2 } else { 1 }, vec![0, 1, 0]));
                }
                expected.push((4, vec![0]));
                for bytes in [source.as_bytes(), packed.as_slice()] {
                    let pkg = to_docx(bytes);
                    assert_eq!(
                        note_sequences(&pkg, kind),
                        expected,
                        "{kind} {format} {head}"
                    );
                }
            }
        }
    }
}

#[test]
fn nested_note_restarts_keep_the_parent_start_and_leave_the_shared_style_intact() {
    let styles = DECIMAL.replace("</text:list-style>",r#"<text:list-level-style-number text:level="2" style:num-format="1" text:display-levels="2" style:num-suffix="."/></text:list-style>"#);
    let note = with_note(
        "footnote",
        r#"<text:p>Lead</text:p><text:list text:style-name="L">
        <text:list-item text:start-value="3"><text:p>Parent</text:p><text:list>
        <text:list-item text:start-value="7"><text:p>Child</text:p></text:list-item>
        <text:list-item><text:p>Next</text:p></text:list-item>
        </text:list></text:list-item></text:list>"#,
    );
    let body = format!(
        r#"<text:list text:style-name="L"><text:list-item><text:p>Body</text:p></text:list-item></text:list>{note}"#
    );
    let (doc, _) = litchi_docx::compose::read(&numbered_xml(&styles, &body)).unwrap();
    let definitions = &doc.numbering.definitions;
    let starts = definitions
        .iter()
        .map(|d| (d.id, d.levels[0].start, d.levels[1].start))
        .collect::<Vec<_>>();
    assert_eq!(starts, [(1, 1, 1), (2, 3, 1), (3, 3, 7)]);
    assert_eq!(doc.numbering.instances[0].definition, 0);
    assert_eq!(doc.numbering.instances[2].definition, 2);
}

fn numbered_note(kind: &str, index: usize, list: &str) -> String {
    format!(
        r#"<text:p>Host{index}<text:note text:id="n{index}" text:note-class="{kind}"><text:note-citation>{index}</text:note-citation><text:note-body>{list}</text:note-body></text:note></text:p>"#
    )
}

#[test]
fn repeated_notes_share_only_definitions_with_equivalent_starts() {
    for (count, restart, definitions) in [
        (512, "", 1),
        (512, r#"text:start-value="4""#, 2),
        (4096, "", 1),
    ] {
        let levels = (1..=9).map(|level| format!(r#"<text:list-level-style-number text:level="{level}" style:num-format="1" style:num-suffix="."/>"#)).collect::<String>();
        let styles = format!(r#"<text:list-style style:name="L">{levels}</text:list-style>"#);
        let list = format!(
            r#"<text:list text:style-name="L"><text:list-header><text:p>Title</text:p></text:list-header><text:list-item><text:p>First</text:p></text:list-item><text:list-item {restart}><text:p>Second</text:p></text:list-item></text:list>"#
        );
        let body = (1..=count)
            .map(|i| numbered_note("endnote", i, &list))
            .collect::<String>();
        let pkg = numbered_xml(&styles, &body);
        let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
        assert_eq!(doc.endnotes.len(), count);
        assert_eq!(doc.numbering.definitions.len(), definitions);
        assert_eq!(doc.numbering.instances.len(), count * definitions);
        for (i, instance) in doc.numbering.instances.iter().enumerate() {
            assert!(instance.start_overrides.is_empty());
            assert_eq!(instance.definition, i % definitions);
            assert_eq!(
                doc.numbering.definitions[instance.definition].levels[0].start,
                if i % definitions == 0 { 1 } else { 4 }
            );
        }
    }
}

#[test]
fn note_start_cache_distinguishes_styles_and_ancestor_counters() {
    let styles = ["L","K"].iter().map(|name|format!(r#"<text:list-style style:name="{name}"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/><text:list-level-style-number text:level="2" style:num-format="1" text:display-levels="2" style:num-suffix="."/></text:list-style>"#)).collect::<String>();
    let mut body = String::new();
    for (i, (name, start)) in [("L", 1), ("L", 4), ("K", 4), ("L", 4)]
        .into_iter()
        .enumerate()
    {
        let list = format!(
            r#"<text:list text:style-name="{name}"><text:list-header><text:p>Title</text:p></text:list-header><text:list-item text:start-value="{start}"><text:p>First</text:p><text:list><text:list-item text:start-value="7"><text:p>Child</text:p></text:list-item></text:list></text:list-item></text:list>"#
        );
        body.push_str(&numbered_note("footnote", i + 1, &list));
    }
    let (doc, _) = litchi_docx::compose::read(&numbered_xml(&styles, &body)).unwrap();
    let instances = doc
        .numbering
        .instances
        .iter()
        .map(|i| i.definition)
        .collect::<Vec<_>>();
    assert_eq!(instances, [0, 2, 3, 4, 5, 6, 3, 4]);
    let defs = &doc.numbering.definitions;
    assert_eq!(defs.len(), 7);
    assert_eq!(defs[2].levels[0].start, 1);
    assert_eq!(defs[4].levels[0].start, 4);
    assert_eq!(defs[4].levels[1].start, 7);
}

fn note_list(index: usize, attr: &str, inner: &str) -> String {
    format!(
        r#"<text:list text:style-name="L" {attr}><text:list-header><text:p>Head{index}</text:p></text:list-header>{inner}</text:list>"#
    )
}

fn check_note_continuation(styles: &str, body: &str, first: u32, nested: bool) {
    use litchi_docx::compose::{Block, Inline};
    let xml = numbered_source(styles, body);
    let flat = litchi_odt::flat::Document::from_bytes(xml.as_bytes()).unwrap();
    let text = flat.text().unwrap();
    assert!(
        text.lines().any(|l| l == format!("{first}. N2Alpha")),
        "{text}"
    );
    assert!(
        text.lines().any(|l| l == format!("{}. N2Beta", first + 1)),
        "{text}"
    );
    if nested {
        assert!(text.contains("6.6. N2Child\n6.6.vii. N2Deep"), "{text}");
    }
    let packed = flat.to_package().unwrap();
    assert_eq!(packed.document().unwrap().text().unwrap(), text);
    for bytes in [xml.as_bytes(), packed.to_bytes().unwrap().as_slice()] {
        let (doc, _) = litchi_docx::compose::read(&to_docx(bytes)).unwrap();
        let note_start = |name: &str| {
            let p = doc
                .footnotes
                .iter()
                .chain(&doc.endnotes)
                .flat_map(|n| &n.blocks)
                .find_map(|block| {
                    let Block::Paragraph(p) = block else {
                        return None;
                    };
                    p.inlines
                        .iter()
                        .any(|v| matches!(v, Inline::Text { text, .. } if text==name))
                        .then_some(p)
                })
                .unwrap();
            let num = p.props.numbering.unwrap();
            let id = num.instance.unwrap();
            let instance = &doc.numbering.instances[id];
            assert!(instance.start_overrides.is_empty());
            let levels = &doc.numbering.definitions[instance.definition].levels;
            (
                id,
                levels[..=usize::from(num.level)]
                    .iter()
                    .map(|l| l.start)
                    .collect::<Vec<_>>(),
            )
        };
        let (id, starts) = note_start("N2Alpha");
        assert_ne!(note_start("N1Alpha").0, id);
        assert_eq!(starts, [first]);
        if nested {
            assert_eq!(note_start("N2Child").1, [6, 6]);
            assert_eq!(note_start("N2Deep").1, [6, 6, 7]);
        }
    }
}

#[test]
fn implicit_note_continuation_breaks_on_an_independent_body_list_but_ids_survive() {
    let interrupt = r#"<text:list text:style-name="L"><text:list-item text:start-value="7"><text:p>Body</text:p></text:list-item></text:list>"#;
    for kind in ["footnote", "endnote"] {
        let first = numbered_note(
            kind,
            1,
            &note_list(
                1,
                r#"xml:id="first""#,
                "<text:list-item><text:p>N1Alpha</text:p></text:list-item><text:list-item><text:p>N1Beta</text:p></text:list-item>",
            ),
        );
        for (attr, expected, interrupted) in [
            (r#"text:continue-numbering="true""#, 3, 1),
            (r#"text:continue-list="first""#, 3, 3),
            ("", 1, 1),
        ] {
            let second = numbered_note(
                kind,
                2,
                &note_list(
                    2,
                    attr,
                    "<text:list-item><text:p>N2Alpha</text:p></text:list-item><text:list-item><text:p>N2Beta</text:p></text:list-item>",
                ),
            );
            for (between, start) in [("", expected), (interrupt, interrupted)] {
                check_note_continuation(
                    DECIMAL,
                    &format!("{first}{between}{second}"),
                    start,
                    false,
                );
            }
        }
    }
}

#[test]
fn completed_note_counters_continue_across_classes_and_seed_nested_starts() {
    let styles = DECIMAL.replace("</text:list-style>", r#"<text:list-level-style-number text:level="2" text:display-levels="2" style:num-format="1" style:num-suffix="."/><text:list-level-style-number text:level="3" text:display-levels="3" style:num-format="i" style:num-suffix="."/></text:list-style>"#);
    let resume = r#"text:continue-numbering="true""#;
    let child = r#"<text:list><text:list-item text:start-value="6"><text:p>N2Child</text:p><text:list><text:list-item text:start-value="7"><text:p>N2Deep</text:p></text:list-item></text:list></text:list-item></text:list>"#;
    for (kind, other) in [("footnote", "endnote"), ("endnote", "footnote")] {
        for (first_attr, second_kind, inner) in [
            (resume, kind, ""),
            ("", kind, ""),
            ("", other, ""),
            (resume, kind, child),
        ] {
            let first = numbered_note(
                kind,
                1,
                &note_list(
                    1,
                    first_attr,
                    r#"<text:list-item><text:p>N1Alpha</text:p></text:list-item><text:list-item text:start-value="4"><text:p>N1Beta</text:p></text:list-item><text:list-item><text:p>N1Gamma</text:p></text:list-item>"#,
                ),
            );
            let second = numbered_note(
                second_kind,
                2,
                &note_list(
                    2,
                    resume,
                    &format!(
                        "<text:list-item><text:p>N2Alpha</text:p>{inner}</text:list-item><text:list-item><text:p>N2Beta</text:p></text:list-item>"
                    ),
                ),
            );
            let body = format!(
                r#"<text:list text:style-name="L" xml:id="body"><text:list-item text:start-value="8"><text:p>Before</text:p></text:list-item></text:list>{first}{second}<text:list text:style-name="L" {resume}><text:list-item><text:p>After</text:p></text:list-item></text:list>"#
            );
            check_note_continuation(&styles, &body, 6, !inner.is_empty());
            let source = numbered_source(&styles, &body);
            let text = litchi_odt::flat::Document::from_bytes(source.as_bytes())
                .unwrap()
                .text()
                .unwrap();
            assert!(
                text.ends_with(if first_attr.is_empty() {
                    "1. After"
                } else {
                    "9. After"
                }),
                "{text}"
            );
        }
    }
}

#[test]
fn an_intervening_list_must_match_the_implicit_style_in_both_directions() {
    let styles = format!(
        r#"{DECIMAL}<text:list-style style:name="K"><text:list-level-style-number text:level="1" style:num-format="A" style:num-suffix="."/></text:list-style>"#
    );
    let resume = r#"text:continue-numbering="true""#;
    let body_list = |style: &str, attr: &str, start: &str, text: &str| {
        format!(
            r#"<text:list text:style-name="{style}" {attr}><text:list-item {start}><text:p>{text}</text:p></text:list-item></text:list>"#
        )
    };
    let note = |i, style: &str, attr: &str| {
        let items = format!(
            "<text:list-item><text:p>N{i}Alpha</text:p></text:list-item><text:list-item><text:p>N{i}Beta</text:p></text:list-item>"
        );
        numbered_note(
            "endnote",
            i,
            &note_list(i, attr, &items)
                .replace(r#"style-name="L""#, &format!(r#"style-name="{style}""#)),
        )
    };
    for style in ["L", "K"] {
        for intervening in ["L", "K"] {
            for request in ["", resume] {
                let continued = request == resume && style == intervening;
                let body = body_list(style, "", r#"text:start-value="4""#, "First")
                    + &note(1, intervening, request)
                    + &body_list(style, resume, "", "After");
                let expected = match (style, continued) {
                    ("K", true) => "E. After",
                    ("K", false) => "A. After",
                    (_, true) => "5. After",
                    (_, false) => "1. After",
                };
                let source = numbered_source(&styles, &body);
                let flat = litchi_odt::flat::Document::from_bytes(source.as_bytes()).unwrap();
                assert!(flat.text().unwrap().ends_with(expected));
                let docx = to_docx(source.as_bytes());
                assert!(
                    docx.document()
                        .unwrap()
                        .text_with_list_labels()
                        .unwrap()
                        .replace('\t', " ")
                        .ends_with(expected)
                );

                let body = note(1, style, "")
                    + &body_list(intervening, request, "", "Between")
                    + &note(2, style, resume);
                let source = numbered_source(&styles, &body);
                let flat = litchi_odt::flat::Document::from_bytes(source.as_bytes()).unwrap();
                let expected = match (style, continued) {
                    ("K", true) => "C. N2Alpha",
                    ("K", false) => "A. N2Alpha",
                    (_, true) => "3. N2Alpha",
                    (_, false) => "1. N2Alpha",
                };
                assert!(flat.text().unwrap().contains(expected));
                let (doc, _) = litchi_docx::compose::read(&to_docx(source.as_bytes())).unwrap();
                let instance = doc.numbering.instances.last().unwrap();
                assert_eq!(
                    doc.numbering.definitions[instance.definition].levels[0].start,
                    if continued { 3 } else { 1 }
                );
            }
        }
    }
}

#[test]
fn explicit_note_ids_remain_usable_after_incompatible_body_lists() {
    let styles = format!(
        r#"{DECIMAL}<text:list-style style:name="K"><text:list-level-style-number text:level="1" style:num-format="A" style:num-suffix="."/></text:list-style>
        <text:list-style style:name="M"><text:list-level-style-number text:level="1" style:num-format="1" text:start-value="3" style:num-suffix="."/></text:list-style>"#
    );
    let resume = r#"text:continue-numbering="true""#;
    let pair = |i, attr: &str| {
        numbered_note(
            "endnote",
            i,
            &note_list(
                i,
                attr,
                &format!(
                    "<text:list-item><text:p>N{i}Alpha</text:p></text:list-item><text:list-item><text:p>N{i}Beta</text:p></text:list-item>"
                ),
            ),
        )
    };
    for initial in ["", "K", "L"] {
        let first = if initial.is_empty() {
            String::new()
        } else {
            format!(
                r#"<text:list text:style-name="{initial}"><text:list-item text:start-value="4"><text:p>First</text:p></text:list-item></text:list>"#
            )
        };
        for between in ["L", "K", "M"] {
            let jump = format!(
                r#"<text:list text:style-name="{between}" {resume}><text:list-item><text:p>Jump</text:p></text:list-item></text:list>"#
            );
            for request in ["", resume] {
                let before = pair(1, &format!(r#"xml:id="seed" {request}"#));
                for attr in [resume, r#"text:continue-list="seed""#] {
                    let after = pair(2, attr);
                    let body = format!("{first}{before}{jump}{after}");
                    let start = if between == "L" || attr != resume {
                        3
                    } else {
                        1
                    };
                    check_note_continuation(&styles, &body, start, false);
                }
            }
        }
    }
}

#[test]
fn note_tables_continue_at_the_resolved_start_without_a_boundary_marker() {
    use litchi_docx::compose::Block;
    let first = note_list(
        1,
        r#"xml:id="seed""#,
        r#"<text:list-item text:start-value="3"><text:p>Three</text:p></text:list-item>
        <text:list-item text:start-value="6"><text:p>Six</text:p></text:list-item>
        <text:list-item><text:p>Seven</text:p></text:list-item>"#,
    );
    for kind in ["footnote", "endnote"] {
        for attr in [
            r#"text:continue-numbering="true""#,
            r#"text:continue-list="seed""#,
        ] {
            let next = note_list(
                2,
                attr,
                "<text:list-item><text:p>Eight</text:p></text:list-item><text:list-item><text:p>Nine</text:p></text:list-item><text:list-item><text:p>Ten</text:p></text:list-item>",
            );
            let table = format!(
                r#"<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell>{next}</table:table-cell></table:table-row></table:table>"#
            );
            let source = numbered_source(DECIMAL, &with_note(kind, &format!("{first}{table}")));
            let flat = litchi_odt::flat::Document::from_bytes(source.as_bytes()).unwrap();
            assert!(flat.text().unwrap().contains("8. Eight\n9. Nine\n10. Ten"));
            let packed = flat.to_package().unwrap().to_bytes().unwrap();
            for bytes in [source.as_bytes(), packed.as_slice()] {
                let (doc, _) = litchi_docx::compose::read(&to_docx(bytes)).unwrap();
                let note = if kind == "footnote" {
                    &doc.footnotes[0]
                } else {
                    &doc.endnotes[0]
                };
                let [
                    ..,
                    Block::Paragraph(seven),
                    Block::Paragraph(separator),
                    Block::Table(table),
                    Block::Paragraph(_),
                ] = note.blocks.as_slice()
                else {
                    panic!("missing note table boundary")
                };
                assert!(separator.inlines.is_empty());
                assert!(separator.props.numbering.is_none());
                let before = seven.props.numbering.unwrap().instance.unwrap();
                let mut ids =
                    table.rows[0].cells[0]
                        .blocks
                        .iter()
                        .filter_map(|block| match block {
                            Block::Paragraph(p) => p.props.numbering?.instance,
                            _ => None,
                        });
                let id = ids.next().unwrap();
                assert_ne!(before, id);
                assert_eq!(ids.collect::<Vec<_>>(), [id, id]);
                let instance = &doc.numbering.instances[id];
                assert!(instance.start_overrides.is_empty());
                assert_eq!(
                    doc.numbering.definitions[instance.definition].levels[0].start,
                    8
                );
            }
        }
    }
}

#[test]
fn cross_story_ids_and_named_jumps_restore_independent_counters() {
    let resume = r#"text:continue-numbering="true""#;
    let named = r#"text:continue-list="seed""#;
    let seed = r#"xml:id="seed""#;
    let list = |attr: &str, start: &str, text: &str| {
        format!(
            r#"<text:list text:style-name="L" {attr}><text:list-item {start}><text:p>{text}</text:p></text:list-item></text:list>"#
        )
    };
    let note = |i: usize, attr: &str, start: &str| {
        numbered_note(
            "endnote",
            i,
            &format!(
                "<text:p>Head{i}</text:p>{}",
                list(attr, start, &format!("Note{i}"))
            ),
        )
    };
    let five = r#"text:start-value="5""#;
    let after = list(resume, "", "After");
    let body_id = list(seed, five, "Before") + &note(1, named, "") + &after;
    let note_id = note(1, seed, five) + &list(named, "", "Between") + &note(2, resume, "");
    let jump = |attr: &str| {
        note(1, seed, "")
            + &list(attr, r#"text:start-value="2""#, "Before")
            + &note(2, "", "")
            + &note(3, named, "")
            + &after
    };
    for (body, expected, note_starts) in [
        (body_id, "6. After", vec![1]),
        (note_id, "6. Note2", vec![5, 6]),
        (jump(resume), "3. After", vec![1, 1, 2]),
        (jump(""), "1. After", vec![1, 1, 2]),
    ] {
        let source = numbered_source(DECIMAL, &body);
        let flat = litchi_odt::flat::Document::from_bytes(source.as_bytes()).unwrap();
        assert!(flat.text().unwrap().ends_with(expected));
        let packed = flat.to_package().unwrap().to_bytes().unwrap();
        for bytes in [source.as_bytes(), packed.as_slice()] {
            let package = to_docx(bytes);
            let (doc, _) = litchi_docx::compose::read(&package).unwrap();
            let starts = doc
                .endnotes
                .iter()
                .map(|n| {
                    let litchi_docx::compose::Block::Paragraph(p) = &n.blocks[1] else {
                        panic!("expected numbered note paragraph")
                    };
                    let instance =
                        &doc.numbering.instances[p.props.numbering.unwrap().instance.unwrap()];
                    doc.numbering.definitions[instance.definition].levels[0].start
                })
                .collect::<Vec<_>>();
            assert_eq!(starts, note_starts);
            if expected.ends_with("After") {
                assert!(
                    package
                        .document()
                        .unwrap()
                        .text_with_list_labels()
                        .unwrap()
                        .replace('\t', " ")
                        .ends_with(expected)
                );
            }
        }
    }
}

#[test]
fn an_anonymous_note_cannot_reset_a_body_list_that_resumed_its_identity() {
    let styles = format!(
        r#"{DECIMAL}<text:list-style style:name="K"><text:list-level-style-number text:level="1" style:num-format="A" style:num-suffix="."/></text:list-style>"#
    );
    let resume = r#"text:continue-numbering="true""#;
    let list = |style: &str, attr: &str, items: &str| {
        format!(r#"<text:list text:style-name="{style}" {attr}>{items}</text:list>"#)
    };
    let item = |text: &str| format!("<text:list-item><text:p>{text}</text:p></text:list-item>");
    for first_kind in ["endnote", "footnote"] {
        let first = numbered_note(
            first_kind,
            1,
            &format!(
                "<text:p>Head1</text:p>{}",
                list("L", "", &item("FirstNote"))
            ),
        );
        for second_kind in ["endnote", "footnote"] {
            for (style, attr, next) in [("L", "", 1), ("K", "", 1), ("L", resume, 3)] {
                let second = format!(
                    r#"<text:note text:id="n2" text:note-class="{second_kind}"><text:note-citation>2</text:note-citation><text:note-body><text:p>Head2</text:p>{}</text:note-body></text:note>"#,
                    list(style, attr, &item("SecondNote"))
                );
                let main = list(
                    "L",
                    resume,
                    &(item(&format!("Before{second}")) + &item("After")),
                );
                let tail = list("L", resume, &item("Next"));
                let xml = numbered_source(&styles, &format!("{first}{main}{tail}"));
                let flat = litchi_odt::flat::Document::from_bytes(xml.as_bytes()).unwrap();
                let packed = flat.to_package().unwrap();
                let text = flat.text().unwrap();
                assert_eq!(text, packed.document().unwrap().text().unwrap());
                assert!(text.contains("1. Before"), "{text}");
                let end = format!("2. After\n{next}. Next");
                assert!(text.ends_with(&end), "{text}");
                for bytes in [xml.as_bytes(), packed.to_bytes().unwrap().as_slice()] {
                    let pkg = to_docx(bytes);
                    let text = pkg
                        .document()
                        .unwrap()
                        .text_with_list_labels()
                        .unwrap()
                        .replace('\t', " ");
                    assert!(text.ends_with(&end), "{text}");
                }
            }
        }
    }
}

#[test]
fn inline_note_lists_do_not_displace_a_live_body_instance() {
    use litchi_docx::compose::Block;
    let items = r#"<text:p>Heading</text:p><text:list text:style-name="L"><text:list-item><text:p>Alpha</text:p></text:list-item><text:list-item><text:p>Beta</text:p></text:list-item></text:list>"#;
    for kind in ["footnote", "endnote"] {
        let mut body = numbered_note(kind, 0, items);
        for i in 1..=128 {
            let note = numbered_note(kind, i, items);
            body.push_str(&format!(r#"<text:list text:style-name="L" text:continue-numbering="true"><text:list-item>{note}</text:list-item><text:list-item><text:p>Tail</text:p></text:list-item></text:list>"#));
        }
        body.push_str(r#"<text:list text:style-name="L" text:continue-numbering="true"><text:list-item><text:p>Last</text:p></text:list-item></text:list>"#);
        let (doc, _) = litchi_docx::compose::read(&numbered_xml(DECIMAL, &body)).unwrap();
        assert_eq!(doc.numbering.definitions.len(), 1);
        assert_eq!(doc.numbering.instances.len(), 2 * 128 + 2);
        let notes = doc.footnotes.iter().chain(&doc.endnotes);
        let headings = notes.map(|note| {
            assert_eq!(note.blocks.capacity(), note.blocks.len());
            &note.blocks[0]
        });
        for block in doc.body.iter().chain(headings) {
            let Block::Paragraph(p) = block else {
                panic!("expected a paragraph")
            };
            // Readback should allocate only the text and citation slots.
            assert_eq!(p.inlines.capacity(), p.inlines.len());
        }
        let ids = doc
            .body
            .iter()
            .filter_map(|block| match block {
                Block::Paragraph(p) => p.props.numbering?.instance,
                _ => None,
            })
            .collect::<Vec<_>>();
        assert_eq!(ids.len(), 2 * 128 + 1);
        for (i, pair) in ids.chunks_exact(2).enumerate() {
            assert_eq!(pair[0], pair[1]);
            assert_ne!(pair[1], ids[i * 2 + 2]);
        }
    }
}

#[test]
fn columns_without_widths_share_the_text_area() {
    let table = |column: &str| {
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:automatic-styles><style:style style:name="C" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style></office:automatic-styles><office:body><office:text><table:table table:name="T"><table:table-column/><table:table-column {column}/><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:text></office:body></office:document>"#
        );
        let package = to_docx(xml.as_bytes());
        let uri = litchi_opc::packuri::PackURI::new("/word/document.xml").unwrap();
        let part = package.opc_package().get_part(&uri).unwrap();
        String::from_utf8(part.blob().to_vec()).unwrap()
    };
    // Word cannot lay out a grid of zero-width columns.
    let equal = table("");
    assert!(equal.contains("<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"));
    assert!(equal.contains(r#"<w:tblW w:w="5000" w:type="pct"/>"#));
    assert!(equal.contains(r#"<w:tblLayout w:type="fixed"/>"#));
    let mixed = table(r#"table:style-name="C""#);
    assert!(mixed.contains(r#"<w:tblGrid><w:gridCol/><w:gridCol w:w="1440"/></w:tblGrid>"#));
    assert!(!mixed.contains("tblLayout"));
}
