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

fn numbered_xml(styles: &str, body: &str) -> Package {
    let xml = format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:styles>{styles}</office:styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
    );
    to_docx(xml.as_bytes())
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
