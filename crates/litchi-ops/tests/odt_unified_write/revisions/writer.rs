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

#[test]
fn rejecting_list_deletions_restores_siblings_in_the_live_list() {
    for (last, tail) in [("<text:p>Delta</text:p>", "Delta"), ("<text:p/>", "")] {
        let file = document(
            "",
            &format!(
                r#"<text:tracked-changes><text:changed-region text:id="d"><text:deletion><office:change-info/><text:list><text:list-item><text:p>four</text:p></text:list-item><text:list-item><text:p>Gamma</text:p></text:list-item><text:list-item>{last}</text:list-item></text:list></text:deletion></text:changed-region></text:tracked-changes><text:list><text:list-item><text:p>Beta <text:change text:change-id="d"/><text:s/>ten</text:p></text:list-item></text:list>"#
            ),
        );
        let result = review(&file, "/revision", "reject");
        assert_eq!(result.query("list").unwrap().count(), 1);
        assert_eq!(result.query("listItem").unwrap().count(), 3);
        let lines = result
            .query("p")
            .unwrap()
            .map(|n| n.unwrap().view().text().unwrap().unwrap().into_owned())
            .collect::<Vec<_>>();
        assert_eq!(lines, ["Beta four", "Gamma", &format!("{tail} ten")]);
    }
}

#[test]
fn rejecting_an_inserted_list_item_keeps_the_original_suffix() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:insertion><office:change-info/></text:insertion></text:changed-region></text:tracked-changes><text:list><text:list-item><text:p>Gamma<text:change-start text:change-id="a"/></text:p></text:list-item><text:list-item><text:p>item<text:change-end text:change-id="a"/> seven</text:p></text:list-item></text:list>"#,
    );
    let result = review(&file, "/revision", "reject");
    assert_eq!(result.query("listItem").unwrap().count(), 1);
    assert_eq!(
        result.view(litchi_ops::view::Mode::Text).unwrap().trim(),
        "Gamma seven"
    );
}

#[test]
fn refusal_identifies_the_change_that_blocked_all() {
    let file = document(
        "",
        r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="plain"><text:insertion><office:change-info/></text:insertion></text:changed-region><text:changed-region text:id="lost"><text:deletion><office:change-info><dc:creator>Ada</dc:creator></office:change-info><text:list><text:list-item><text:p>one</text:p></text:list-item></text:list></text:deletion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="plain"/>text<text:change-end text:change-id="plain"/><text:change text:change-id="lost"/></text:p>"#,
    );
    let err = file
        .set(
            "/revision",
            litchi_ops::Props::from_wire([("AcTion", "reject")]),
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("AcTion"));
    for word in ["Ada", "lost", "deletion", "/revision[2]"] {
        assert!(err.message().contains(word), "{}", err.message());
    }
}

fn formatted(style: &str, old: &str, run: &str) -> super::File {
    let current = document(
        BOLD,
        &format!(
            r#"<text:tracked-changes><text:changed-region text:id="f"><text:format-change {old}><office:change-info/></text:format-change></text:changed-region></text:tracked-changes><text:p text:style-name="P"><text:change-start text:change-id="f"/>{run}<text:change-end text:change-id="f"/></text:p><text:p text:style-name="P">neighbour</text:p>"#
        ),
    );
    let xml = String::from_utf8(current.to_bytes().unwrap())
        .unwrap()
        .replace(
            "<office:automatic-styles/>",
            &format!("<office:automatic-styles>{style}</office:automatic-styles>"),
        );
    super::super::open_bytes(xml.into_bytes()).unwrap()
}

#[test]
fn reject_restores_the_paragraph_without_changing_a_shared_style() {
    let f = formatted(
        r#"<style:style style:name="P" style:family="paragraph"><style:text-properties fo:font-style="italic"/></style:style>"#,
        "",
        "entire",
    );
    assert_eq!(prop(&f, "/body/p[1]", "italic").as_deref(), Some("true"));
    let result = review(&f, "/revision", "reject");
    assert_eq!(prop(&result, "/body/p[1]", "italic"), None);
    assert_eq!(
        prop(&result, "/body/p[2]", "italic").as_deref(),
        Some("true")
    );
}

#[test]
fn reject_replaces_nested_character_styles_instead_of_leaving_the_inner_override() {
    let f = formatted(
        r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-size="36pt"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties fo:font-size="24pt"/></style:style>"#,
        r#"text:style-name="T2""#,
        r#"<text:span text:style-name="B"><text:span text:style-name="T1">word</text:span></text:span>"#,
    );
    let result = review(&f, "/revision", "reject");
    let xml = String::from_utf8(result.to_bytes().unwrap()).unwrap();
    assert!(!xml.contains(r#"text:style-name="T1""#));
    assert_eq!(
        prop(&result, "/body/p[1]/r[1]", "size").as_deref(),
        Some("24pt")
    );
}

#[test]
fn reject_refuses_ambiguous_paragraph_properties_before_dropping_marks() {
    let f = formatted(
        r#"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:text-align="justify"/></style:style>"#,
        "",
        "marked",
    );
    let err = f
        .set(
            "/revision",
            litchi_ops::Props::from_wire([("action", "reject")]),
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert!(err.message().contains("/revision[1]"));
    assert_eq!(text(&f, "/revision[1]"), "marked");
}

fn tracked_row(kind: &str, extra: &str, structural: bool) -> super::File {
    let file = super::super::flat_table(
        &format!(
            r#"<style:style style:name="R" style:family="table-row"><style:table-row-properties xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" loext:text-changes-only="{}"/></style:style>"#,
            !structural
        ),
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        &format!(
            r#"<table:table-row table:style-name="R"><table:table-cell><text:p><text:change-start text:change-id="r"/>value<text:change-end text:change-id="r"/></text:p></table:table-cell><table:table-cell><text:p/></table:table-cell></table:table-row>{extra}"#
        ),
    );
    let xml=String::from_utf8(file.to_bytes().unwrap()).unwrap().replace("xmlns:table=",r#"xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:table="#).replace("<office:text>",&format!(r#"<office:text><text:tracked-changes><text:changed-region text:id="r"><text:{kind}><office:change-info/></text:{kind}></text:changed-region></text:tracked-changes>"#));
    super::super::open_bytes(xml.into_bytes()).unwrap()
}

#[test]
fn writer_removes_whole_tracked_rows_but_keeps_rows_with_text_only_changes() {
    let next = "<table:table-row><table:table-cell><text:p>next</text:p></table:table-cell><table:table-cell><text:p/></table:table-cell></table:table-row>";
    for (kind, action) in [("insertion", "reject"), ("deletion", "accept")] {
        let file = tracked_row(kind, next, true);
        let result = review(&file, "/revision", action);
        assert_eq!(result.query("tr").unwrap().count(), 1);
        assert_eq!(text(&result, "/body/tbl[1]/tr[1]/tc[1]"), "next");
        let only = review(&tracked_row(kind, "", true), "/revision", action);
        assert_eq!(only.query("table").unwrap().count(), 0);
        let ordinary = review(&tracked_row(kind, next, false), "/revision", action);
        assert_eq!(ordinary.query("tr").unwrap().count(), 2);
    }
}

#[test]
fn review_all_never_leaves_header_or_footer_history_silently() {
    use litchi_ops::{Props, view::Mode};
    for story in ["header", "footer"] {
        for body in ["", &format!("{}{}", super::CHANGES, super::BODY)] {
            let original = document("", body).to_bytes().unwrap();
            let xml=String::from_utf8(original).unwrap().replace("<office:body>", &format!(r#"<office:master-styles><style:master-page style:name="Standard"><style:{story}><text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="extra"><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="extra"/>keep<text:change-end text:change-id="extra"/></text:p></style:{story}></style:master-page></office:master-styles><office:body>"#));
            let file = super::super::open_bytes(xml.into_bytes()).unwrap();
            let before = file.to_bytes().unwrap();
            let view = file.view(Mode::Annotated).unwrap();
            let path = format!("/{story}[1]");
            assert!(view.contains(&path), "{view}");
            for action in ["accept", "reject"] {
                let error = file
                    .set("/revision", Props::from_wire([("Action", action)]))
                    .unwrap_err();
                assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some("Action"));
                for word in [&*path, "extra", "Ada", "insertion"] {
                    assert!(error.message().contains(word), "{}", error.message());
                }
                assert_eq!(file.to_bytes().unwrap(), before);
            }
            if !body.is_empty() {
                let result = review(&file, "/revision[1]", "accept");
                assert_eq!(result.query("revision").unwrap().count(), 2);
                assert!(result.view(Mode::Annotated).unwrap().contains(&path));
            }
        }
    }
}

#[test]
fn accepting_a_deleted_break_at_the_start_inherits_the_next_paragraph_style() {
    let styles = r#"<style:style style:name="A" style:family="paragraph"/><style:style style:name="B" style:family="paragraph"/>"#;
    for (prefix, expected) in [("", "B"), ("lead", "A")] {
        let file = document(
            styles,
            &format!(
                r#"<text:tracked-changes><text:changed-region text:id="delete"><text:deletion><office:change-info/><text:p text:style-name="A"/><text:p text:style-name="B">removed</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p text:style-name="A">{prefix}<text:change text:change-id="delete"/></text:p>"#
            ),
        );
        let after = review(&file, "/revision", "accept");
        assert_eq!(
            prop(&after, "/body/p[1]", "style").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn accepting_a_deleted_heading_break_restores_the_empty_paragraph_kind() {
    let file = document(
        r#"<style:style style:name="Heading" style:family="paragraph"/><style:style style:name="Body" style:family="paragraph"/>"#,
        r#"<text:tracked-changes><text:changed-region text:id="delete"><text:deletion><office:change-info/><text:h text:style-name="Heading" text:outline-level="2"/><text:p text:style-name="Body"/></text:deletion></text:changed-region></text:tracked-changes><text:h text:outline-level="2" text:style-name="Heading"><text:change text:change-id="delete"/></text:h>"#,
    );
    let result = review(&file, "/revision", "accept");
    assert_eq!(result.query("h").unwrap().count(), 0);
    assert_eq!(
        prop(&result, "/body/p[1]", "style").as_deref(),
        Some("Body")
    );
}

#[test]
fn a_mixed_list_deletion_cannot_abandon_an_ambiguous_picture_anchor() {
    let original = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="anchor"><text:deletion><office:change-info/><text:list><text:list-item><text:p>deleted</text:p></text:list-item></text:list><text:p>end</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" text:anchor-type="paragraph"><draw:image/></draw:frame>lead<text:change text:change-id="anchor"/></text:p>"#,
    );
    let bytes = String::from_utf8(original.to_bytes().unwrap())
        .unwrap()
        .replace(
            "xmlns:office=",
            r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:office="#,
        );
    let doc = super::super::open_bytes(bytes.as_bytes().to_vec()).unwrap();
    for action in ["accept", "reject"] {
        let err = doc
            .set(
                "/revision",
                litchi_ops::Props::from_wire([("action", action)]),
            )
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
        assert!(err.message().contains("anchor"));
        assert_eq!(bytes.as_bytes(), doc.to_bytes().unwrap());
    }
}

#[test]
fn a_partial_cell_range_cannot_remove_its_structurally_marked_row() {
    let src = tracked_row("insertion", "", true);
    let xml = String::from_utf8(src.to_bytes().unwrap())
        .unwrap()
        .replace("<text:change-start", "retained<text:change-start");
    let file = super::super::open_bytes(xml.into_bytes()).unwrap();
    let result = review(&file, "/revision[1]", "reject");
    assert_eq!(text(&result, "/body/tbl[1]/tr[1]/tc[1]"), "retained");
}

#[test]
fn an_incomplete_change_is_named_and_does_not_hide_complete_ones() {
    let file = document(
        "",
        r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="live"><text:insertion><office:change-info/></text:insertion></text:changed-region><text:changed-region text:id="incomplete"><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="live"/>first<text:change-end text:change-id="live"/><text:change-start text:change-id="incomplete"/>later</text:p>"#,
    );
    assert_eq!(text(&file, "/revision[1]"), "first");
    let err = file
        .set(
            "/revision",
            litchi_ops::Props::from_wire([("action", "accept")]),
        )
        .unwrap_err();
    for part in ["Ada", "/revision[2]", "insertion", "incomplete"] {
        assert!(err.message().contains(part), "{}", err.message());
    }
}

#[test]
fn rejecting_a_deletion_of_inserted_text_reveals_the_insertion_until_reviewed() {
    let file = document(
        "",
        r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="stack"><text:deletion><office:change-info><dc:creator>Second</dc:creator></office:change-info><text:p>added</text:p></text:deletion><text:insertion><office:change-info><dc:creator>First</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p>A<text:change text:change-id="stack"/>B</text:p>"#,
    );
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "AB"
    );
    let one = review(&file, "/revision[1]", "reject");
    assert_eq!(text(&one, "/body/p[1]"), "AaddedB");
    assert_eq!(text(&one, "/revision[1]"), "added");
    assert_eq!(
        prop(&one, "/revision[1]", "author").as_deref(),
        Some("First")
    );
    assert_eq!(prop(&one, "/revision[1]", "type").as_deref(), Some("ins"));
    assert_eq!(
        text(&review(&one, "/revision", "reject"), "/body/p[1]"),
        "AB"
    );
    assert_eq!(
        text(&review(&file, "/revision[1]", "accept"), "/body/p[1]"),
        "AB"
    );
}

#[test]
fn rejecting_touching_deletions_keeps_the_following_words_inherited_style() {
    let file = document(
        BOLD,
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:format-change><office:change-info/></text:format-change><text:deletion><office:change-info/><text:p><text:span text:style-name="B">styled</text:span></text:p></text:deletion></text:changed-region><text:changed-region text:id="b"><text:deletion><office:change-info/><text:p>after</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p><text:change text:change-id="a"/><text:change text:change-id="b"/></text:p>"#,
    );
    let after = review(&file, "/revision", "reject");
    assert_eq!(text(&after, "/body/p[1]"), "styledafter");
    let xml = String::from_utf8(after.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"styled<text:span text:style-name="B">after</text:span>"#));
    let last = review(&file, "/revision[2]", "reject");
    let live = String::from_utf8(last.to_bytes().unwrap()).unwrap();
    assert!(live.contains(r#"<text:span text:style-name="B">after</text:span>"#));
    let err = file
        .set(
            "/revision[1]",
            litchi_ops::Props::from_wire([("action", "reject")]),
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert!(err.message().contains("/revision[1]"));
}

#[test]
fn removing_a_tracked_row_moves_formula_addresses_with_the_surviving_cells() {
    let rows = r#"<table:table-row><table:table-cell office:value-type="float" office:value="21"><text:p>21</text:p></table:table-cell><table:table-cell table:formula="ooow:&lt;A2&gt;*2" office:value-type="float" office:value="42"><text:p>42</text:p></table:table-cell></table:table-row>"#;
    for (kind, action) in [("insertion", "reject"), ("deletion", "accept")] {
        let doc = tracked_row(kind, rows, true);
        assert_eq!(
            prop(&doc, "/body/tbl[1]/tr[2]/tc[2]", "formula").as_deref(),
            Some("<A2>*2")
        );
        let result = review(&doc, "/revision", action);
        assert_eq!(
            prop(&result, "/body/tbl[1]/tr[1]/tc[2]", "formula").as_deref(),
            Some("<A1>*2")
        );
        assert_eq!(text(&result, "/body/tbl[1]/tr[1]/tc[2]"), "42");
    }
}

#[test]
fn the_warning_uses_the_smallest_unclosed_id_and_its_own_declaration_path() {
    let file = document(
        "",
        r#"<text:tracked-changes xmlns:dc="http://purl.org/dc/elements/1.1/"><text:changed-region text:id="zzz"><text:insertion><office:change-info><dc:creator>Bob</dc:creator></office:change-info></text:insertion></text:changed-region><text:changed-region text:id="aaa"><text:insertion><office:change-info><dc:creator>Ada</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="zzz"/>first<text:change-start text:change-id="aaa"/>second</text:p>"#,
    );
    let error = file
        .set(
            "/revision",
            litchi_ops::Props::from_wire([("action", "reject")]),
        )
        .unwrap_err();
    assert!(
        error
            .message()
            .contains("/revision[2] (insertion aaa by Ada)"),
        "{}",
        error.message()
    );
}

#[test]
fn indentation_between_deleted_inline_runs_supplies_one_space() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:deletion><office:change-info/><text:p>
            <text:span>one</text:span>
            <text:span>two</text:span>
        </text:p></text:deletion></text:changed-region></text:tracked-changes><text:p>before<text:change text:change-id="a"/>after</text:p>"#,
    );
    assert_eq!(
        text(&review(&file, "/revision", "reject"), "/body/p[1]"),
        "beforeone two after"
    );
}

#[test]
fn restoring_text_in_an_empty_paragraph_keeps_indentation_out_of_the_text() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="a"><text:deletion><office:change-info/><text:p>restored</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p>
            <text:change text:change-id="a"/>
        </text:p>"#,
    );
    let reviewed = review(&file, "/revision", "reject");
    let xml = String::from_utf8(reviewed.to_bytes().unwrap()).unwrap();
    assert!(xml.contains("restored</text:p>"));
}
