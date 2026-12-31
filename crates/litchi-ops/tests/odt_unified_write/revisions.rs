//! Writer stores deleted paragraphs in the declaration and live text between markers.
use super::{File, FileFormat, prop, regressions::document, text};
use litchi_ops::{BatchMode, create};

const CHANGES: &str = r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/">
<text:changed-region xml:id="gone"><text:deletion><office:change-info><dc:creator>Ada</dc:creator><dc:date>2026-01-02T10:15:00</dc:date><text:p>reason</text:p></office:change-info><text:p>o&amp;ld</text:p></text:deletion></text:changed-region>
<text:changed-region text:id="new"><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region>
<text:changed-region text:id="font"><text:format-change><office:change-info><dc:creator>Bob</dc:creator></office:change-info></text:format-change></text:changed-region>
</text:tracked-changes>"#;
const BODY: &str = r#"<text:p>First <text:change-start text:change-id="new"/>new<text:change-end text:change-id="new"/><text:change text:change-id="gone"/> <text:change-start text:change-id="font"/><text:span text:style-name="B">word</text:span><text:change-end text:change-id="font"/> here</text:p>"#;
const BOLD: &str = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#;

fn tracked() -> File {
    document(BOLD, &format!("{CHANGES}{BODY}"))
}

#[test]
fn declarations_resolve_ids_and_exclude_review_comments_from_text() {
    let doc = tracked();
    assert_eq!(doc.get("/").unwrap().view().children().count(), 6);
    assert_eq!(doc.query("revision[@author=Ada]").unwrap().count(), 2);
    assert_eq!(doc.query("revision[@type=format]").unwrap().count(), 1);
    assert_eq!(text(&doc, "/revision[1]"), "o&ld");
    assert_eq!(
        prop(&doc, "/revision[1]", "date").as_deref(),
        Some("2026-01-02T10:15:00")
    );
    assert_eq!(text(&doc, "/revision[@id=new]"), "new");
    assert_eq!(text(&doc, "/revision[@author=Bob]"), "word");
    assert_eq!(text(&doc, "/body/p[1]"), "First new word here");
    let dump = doc.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("tracked changes"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(text(replay.file(), "/body/p[1]"), "First new word here");
    }
}
