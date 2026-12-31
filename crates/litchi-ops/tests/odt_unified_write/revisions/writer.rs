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
