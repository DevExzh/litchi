//! Which paragraph survives when a range over a paragraph break goes away.
use super::{document, prop, review, text};

const STYLES: &str = r#"<style:style style:name="New" style:family="paragraph"/><style:style style:name="Other" style:family="paragraph"/><style:style style:name="Old" style:family="paragraph"/><style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#;

fn region(id: &str, kinds: &str) -> String {
    format!(r#"<text:changed-region text:id="{id}">{kinds}</text:changed-region>"#)
}

fn changes(regions: &[String], body: &str) -> litchi_ops::File {
    document(
        STYLES,
        &format!(
            "<text:tracked-changes>{}</text:tracked-changes>{body}",
            regions.concat()
        ),
    )
}

const INSERTED: &str = "<text:insertion><office:change-info/></text:insertion>";
const DELETED: &str = "<text:deletion><office:change-info/></text:deletion>";

#[test]
fn rejecting_new_paragraphs_keeps_the_style_of_the_paragraph_below() {
    let file = changes(
        &[region("a", INSERTED), region("b", INSERTED)],
        r#"<text:p>Top</text:p><text:p text:style-name="New"><text:change-start text:change-id="a"/>one</text:p><text:p text:style-name="Other"><text:change-end text:change-id="a"/><text:change-start text:change-id="b"/>two</text:p><text:h text:style-name="Old" text:outline-level="2"><text:change-end text:change-id="b"/>Title</text:h>"#,
    );
    let result = review(&file, "/revision", "reject");
    assert_eq!(result.text().unwrap().trim_end(), "Top\nTitle");
    assert_eq!(
        prop(&result, "/body/heading[1]", "style").as_deref(),
        Some("Old")
    );
    let result = review(&file, "/revision[1]", "reject");
    assert_eq!(text(&result, "/body/p[2]"), "two");
    assert_eq!(
        prop(&result, "/body/p[2]", "style").as_deref(),
        Some("Other")
    );
}

#[test]
fn a_restored_break_before_a_rejected_paragraph_takes_the_style_below() {
    let deletion = r#"<text:deletion><office:change-info/><text:p text:style-name="Old"/><text:p text:style-name="New"/></text:deletion>"#;
    let file = changes(
        &[region("d", deletion), region("a", INSERTED)],
        r#"<text:p text:style-name="Old">Top<text:change text:change-id="d"/><text:change-start text:change-id="a"/>new</text:p><text:p text:style-name="Other"><text:change-end text:change-id="a"/>Below</text:p>"#,
    );
    let result = review(&file, "/revision", "reject");
    assert_eq!(result.text().unwrap().trim_end(), "Top\nBelow");
    assert_eq!(
        prop(&result, "/body/p[2]", "style").as_deref(),
        Some("Other")
    );
}

#[test]
fn rejecting_a_break_keeps_the_picture_anchored_to_the_paragraph() {
    for before in ["", "Top"] {
        let file = changes(
            &[region("a", INSERTED)],
            &format!(
                r#"<text:p>{before}<text:change-start text:change-id="a"/>new</text:p><text:p><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="Kept" text:anchor-type="paragraph"><draw:text-box><text:p>inside</text:p></draw:text-box></draw:frame><text:change-end text:change-id="a"/>Below</text:p>"#
            ),
        );
        let result = review(&file, "/revision", "reject");
        let xml = String::from_utf8(result.to_bytes().unwrap()).unwrap();
        assert!(xml.contains("draw:name=\"Kept\"") && xml.contains("inside"));
        assert!(xml.contains("</draw:frame>Below</text:p>"));
        assert!(!xml.contains("new"));
    }
}

#[test]
fn an_anchored_picture_without_text_behind_the_range_is_refused() {
    let change =
        r#"<text:change-start text:change-id="b"/>inner<text:change-end text:change-id="b"/>"#;
    for (inside, after) in [("inside", ""), (change, "Below")] {
        let file = changes(
            &[region("a", INSERTED), region("b", INSERTED)],
            &format!(
                r#"<text:p>Top<text:change-start text:change-id="a"/></text:p><text:p><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" text:anchor-type="paragraph"><draw:text-box><text:p>{inside}</text:p></draw:text-box></draw:frame><text:change-end text:change-id="a"/>{after}</text:p>"#
            ),
        );
        let error = file
            .set(
                "/revision[1]",
                litchi_ops::Props::from_wire([("action", "reject")]),
            )
            .unwrap_err();
        assert!(error.message().contains("/revision[1] (insertion a"));
    }
}

#[test]
fn rejecting_a_live_deletion_uncovers_the_insertion_below() {
    let file = changes(
        &[region("a", &format!("{DELETED}{INSERTED}"))],
        r#"<text:p>Keep <text:change-start text:change-id="a"/>new<text:change-end text:change-id="a"/> tail</text:p>"#,
    );
    let one = review(&file, "/revision[1]", "reject");
    assert_eq!(prop(&one, "/revision[1]", "type").as_deref(), Some("ins"));
    assert_eq!(text(&one, "/revision[1]"), "new");
    for (file, path) in [(&file, "/revision"), (&one, "/revision[1]")] {
        let result = review(file, path, "reject");
        assert_eq!(text(&result, "/body/p[1]"), "Keep  tail");
        assert_eq!(result.query("revision").unwrap().count(), 0);
    }
}

#[test]
fn a_format_held_by_the_paragraph_is_not_reported_as_removed() {
    let format = r#"<text:format-change loext:style-name="B" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"><office:change-info/></text:format-change>"#;
    let file = changes(
        &[region("f", format)],
        r#"<text:p text:style-name="Slant"><text:change-start text:change-id="f"/><text:span text:style-name="B">word</text:span><text:change-end text:change-id="f"/> rest</text:p>"#,
    );
    let automatic = r#"<office:automatic-styles><style:style style:name="Slant" style:family="paragraph"><style:text-properties fo:font-style="italic"/></style:style></office:automatic-styles>"#;
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    let xml = xml.replace("<office:automatic-styles/>", automatic);
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let error = file
        .set(
            "/revision[1]",
            litchi_ops::Props::from_wire([("action", "reject")]),
        )
        .unwrap_err();
    assert!(error.message().contains("/revision[1] (format change f"));
}
