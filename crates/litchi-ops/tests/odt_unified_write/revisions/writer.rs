//! Writer's saved revision contexts.
use super::{BOLD, document, prop, review, text};

#[test]
fn stacked_history_uses_the_first_change_and_keeps_the_inserted_text() {
    let file = document(
        BOLD,
        r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="edit"><text:format-change><office:change-info><dc:creator>Bob</dc:creator></office:change-info></text:format-change><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="edit"/><text:span text:style-name="B">BBB</text:span><text:change-end text:change-id="edit"/></text:p>"#,
    );
    assert_eq!(
        file.query("revision")
            .unwrap()
            .collect::<Result<Vec<_>, _>>()
            .unwrap()
            .len(),
        1
    );
    assert_eq!(
        prop(&file, "/revision[1]", "author").as_deref(),
        Some("Bob")
    );
    assert_eq!(
        prop(&file, "/revision[1]", "type").as_deref(),
        Some("format")
    );
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "BBB"
    );
}

#[test]
fn unclosed_history_does_not_hide_the_document() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="open"><text:insertion><office:change-info/></text:insertion></text:changed-region></text:tracked-changes><text:change-start text:change-id="open"/><text:p>kept</text:p>"#,
    );
    assert!(file.get("/").unwrap().view().children().all(|c| c.is_ok()));
    let view = file.view(litchi_ops::view::Mode::Annotated).unwrap();
    assert!(view.contains("kept") && view.contains("revision"));
}

#[test]
fn a_format_change_can_store_the_text_in_an_underlying_deletion() {
    let file = document(
        BOLD,
        r#"<text:tracked-changes><text:changed-region text:id="f"><text:format-change><office:change-info/></text:format-change><text:deletion><office:change-info/><text:p><text:span text:style-name="B">word</text:span></text:p></text:deletion></text:changed-region></text:tracked-changes><text:p><text:change text:change-id="f"/></text:p>"#,
    );
    assert_eq!(text(&file, "/revision[1]"), "word");
    for action in ["accept", "reject"] {
        let result = review(&file, "/revision", action);
        assert_eq!(text(&result, "/body/p[1]"), "word");
        assert_eq!(
            String::from_utf8(result.to_bytes().unwrap())
                .unwrap()
                .contains("text:style-name=\"B\""),
            action == "accept"
        );
    }
}

#[test]
fn noncanonical_archive_keeps_audited_splices_for_reviews_and_adjacent_text() {
    use super::super::list_regressions::part;
    use litchi_ops::{Props, create, open_bytes};
    use std::io::{Cursor, Write};
    let blank = create(litchi_core::FileFormat::Odt).unwrap();
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for name in [
        "styles.xml",
        "mimetype",
        "meta.xml",
        "META-INF/manifest.xml",
        "content.xml",
    ] {
        let data = part(&blank, name).replace(
            "</office:text>",
            &format!("{}{}\n</office:text>", super::CHANGES, super::BODY),
        );
        package
            .start_file(
                name,
                zip::write::SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Stored),
            )
            .unwrap();
        package.write_all(data.as_bytes()).unwrap();
    }
    let file = open_bytes(package.finish().unwrap().into_inner()).unwrap();
    let changed = "A longer prefix new word here";
    let edited = file
        .set("/body/p[1]", Props::from_wire([("text", changed)]))
        .unwrap();
    assert_eq!(text(&edited, "/body/p[1]"), changed);
    assert_eq!(text(&edited, "/revision[2]"), "new");
    for doc in [&file, &edited] {
        for action in ["accept", "reject"] {
            let after = review(doc, "/revision", action);
            assert_eq!(after.query("revision").unwrap().count(), 0);
            assert_eq!(part(doc, "styles.xml"), part(&after, "styles.xml"));
        }
    }
}

#[test]
fn removing_text_retains_spaces_across_invisible_marks_and_span_boundaries() {
    for (left, right, expected) in [
        ("Alpha ", " two", "Alpha  two"),
        ("", " two", " two"),
        (
            "<text:span>Alpha </text:span>",
            "<text:span> two</text:span>",
            "Alpha  two",
        ),
        ("Alpha", " two", "Alpha two"),
    ] {
        for (kind, action) in [("insertion", "reject"), ("deletion", "accept")] {
            let file = document(
                "",
                &format!(
                    r#"<text:tracked-changes><text:changed-region text:id="a"><text:{kind}><office:change-info/></text:{kind}></text:changed-region></text:tracked-changes><text:p>{left}<text:change-start text:change-id="a"/>one<text:change-end text:change-id="a"/>{right}</text:p>"#
                ),
            );
            assert_eq!(
                text(&review(&file, "/revision", action), "/body/p[1]"),
                expected
            );
        }
    }
}

#[test]
fn rejecting_a_replacement_in_two_calls_keeps_the_space_after_the_deletion() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:insertion><office:change-info/></text:insertion></text:changed-region><text:changed-region text:id="b"><text:deletion><office:change-info/><text:p>one</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p>Alpha <text:change-start text:change-id="a"/>uno<text:change-end text:change-id="a"/><text:change text:change-id="b"/> two</text:p>"#,
    );
    let retained = review(&file, "/revision[1]", "reject");
    assert_eq!(text(&retained, "/body/p[1]"), "Alpha  two");
    assert_eq!(
        text(&review(&retained, "/revision", "reject"), "/body/p[1]"),
        "Alpha one two"
    );
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "Alpha one two"
    );
}

#[test]
fn restored_leading_space_does_not_merge_with_the_live_prefix() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:deletion><office:change-info/><text:p> one</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p>Alpha <text:change text:change-id="a"/> two</text:p>"#,
    );
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "Alpha  one two"
    );
}
