//! What dumps of headers, notes and links replay, and what they report as lost.
use super::marks::{add, apply, check, set};
use super::{File, FileFormat, prop, reopen, text};
use litchi_ops::{
    BatchMode, Code,
    batch::{Dump, Options, Unsupported},
    create,
};

const AUTOMATIC: &str = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="U" style:family="paragraph"><style:paragraph-properties fo:margin-top="2cm"/></style:style><style:style style:name="H" style:family="paragraph" style:parent-style-name="Header"/>"#;

/// A flat file with the paragraphs `body` and `region` on its master page.
fn page(region: &str, body: &str) -> File {
    super::open_bytes(format!(r##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:xlink="http://www.w3.org/1999/xlink">
        <office:styles><style:style style:name="Header" style:family="paragraph"/></office:styles>
        <office:automatic-styles><style:page-layout style:name="pm1"/>{AUTOMATIC}</office:automatic-styles>
        <office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">{region}</style:master-page></office:master-styles>
        <office:body><office:text>{body}</office:text></office:body></office:document>"##).into_bytes()).unwrap()
}

fn header(content: &str) -> File {
    page(
        &format!("<style:header>{content}</style:header>"),
        "<text:p>body</text:p>",
    )
}

fn note(body: &str) -> File {
    page(
        "",
        &format!(
            r#"<text:p>a<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body>{body}</text:note-body></text:note>b</text:p>"#
        ),
    )
}

/// Whether a warning that contains `what` is given, once.
fn warned(dump: &Dump, what: &str) -> bool {
    let count = dump
        .warnings()
        .iter()
        .filter(|warning| warning.to_string().contains(what))
        .count();
    assert!(count < 2);
    count == 1
}

fn replay(dump: &Dump) -> File {
    reopen(&apply(&create(FileFormat::Odt).unwrap(), dump.items()))
}

fn styles(file: &File) -> String {
    let package =
        litchi_odf_common::core::OwnedPackage::from_bytes(file.to_bytes().unwrap()).unwrap();
    String::from_utf8(package.get_file("styles.xml").unwrap()).unwrap()
}

#[test]
fn headers_with_several_lines_replay_the_same_paragraphs() {
    for (region, lines, markup) in [
        (
            "<text:p>one</text:p><text:p>two</text:p>",
            "one\ntwo",
            "<text:p>one</text:p><text:p>two</text:p>",
        ),
        (
            "<text:p>one<text:line-break/>two</text:p>",
            "one\ntwo",
            "<text:p>one<text:line-break/>two</text:p>",
        ),
        (
            "<text:p/><text:p/><text:p>end</text:p><text:p/>",
            "\nend",
            "<text:p></text:p><text:p></text:p><text:p>end</text:p><text:p></text:p>",
        ),
    ] {
        for role in ["header", "footer"] {
            let source = page(
                &format!("<style:{role}>{region}</style:{role}>"),
                "<text:p>body</text:p>",
            );
            let dump = source.dump().unwrap();
            assert!(!warned(&dump, "headers and footers"));
            let copy = replay(&dump);
            assert_eq!(text(&copy, "/body/p[1]"), "body");
            assert_eq!(text(&copy, &format!("/{role}[1]")), lines);
            let found = styles(&copy).replace("<text:p/>", "<text:p></text:p>");
            assert!(found.contains(markup), "{found}");
            assert_eq!(copy.dump().unwrap().items(), dump.items());
        }
    }
}

#[test]
fn every_paragraph_of_a_new_header_takes_the_formatting() {
    let file = create(FileFormat::Odt).unwrap();
    let new = add(
        "/",
        "footer",
        &[
            ("text", "one\r\ntwo\u{b}three"),
            ("bold", "true"),
            ("align", "right"),
            ("field", "page"),
        ],
    );
    let copy = reopen(&apply(&file, &[new]));
    let xml = styles(&copy);
    assert_eq!(xml.matches("<text:p text:style-name=").count(), 2);
    assert_eq!(xml.matches("<text:line-break/>").count(), 1);
    assert_eq!(xml.matches("<text:page-number/></text:p>").count(), 1);
    check(&copy, "/footer[1]", &[("bold", "true"), ("align", "right")]);
}

#[test]
fn text_longer_than_a_command_takes_is_left_out() {
    let long = "w".repeat(1024 * 1024 + 1);
    let source = note(&format!("<text:p>{long}</text:p>"));
    let dump = source.dump().unwrap();
    assert!(warned(&dump, "skipped the footnote"));
    let copy = replay(&dump);
    assert_eq!(text(&copy, "/body/p[1]"), "ab");
    assert_eq!(copy.query("footnote").unwrap().count(), 0);
    // The longest text still replays.
    let dump = note(&format!("<text:p>{}</text:p>", &long[1..]))
        .dump()
        .unwrap();
    assert_eq!(replay(&dump).query("footnote").unwrap().count(), 1);

    let source = header(&format!("<text:p>{long}</text:p>"));
    let dump = source.dump().unwrap();
    assert!(warned(&dump, "headers and footers"));
    assert_eq!(replay(&dump).query("header").unwrap().count(), 0);

    for link in [
        format!(r#"<text:a xlink:href="u">{long}</text:a>"#),
        format!(r#"<text:a xlink:href="u" office:title="{long}">l</text:a>"#),
        format!(r#"<text:a xlink:href="{}">l</text:a>"#, &long[..8193]),
    ] {
        let dump = page("", &format!("<text:p>a{link}b</text:p>"))
            .dump()
            .unwrap();
        assert!(!dump.warnings().is_empty());
        let shown = text(&replay(&dump), "/body/p[1]");
        assert!(shown.starts_with('a') && shown.ends_with('b'));
    }

    let name = "n".repeat(1025);
    let source = page(
        "",
        &format!(r#"<text:p>a<text:bookmark text:name="{name}"/></text:p>"#),
    );
    let dump = source.dump().unwrap();
    assert!(warned(&dump, "skipped the bookmark"));
    assert_eq!(text(&replay(&dump), "/body/p[1]"), "a");
}

const NOTE: &str = "dump keeps ODT notes as one";
const REGION: &str = "headers and footers";

#[test]
fn a_dump_names_what_it_leaves_out_of_notes_and_headers() {
    let list = "<text:list><text:list-item><text:p>x</text:p></text:list-item></text:list>";
    let table = "<table:table><table:table-column/><table:table-row><table:table-cell><text:p>x</text:p></table:table-cell></table:table-row></table:table>";
    let lossy = [
        list,
        table,
        r#"<text:p>a<text:a xlink:href="http://example.com/">b</text:a></text:p>"#,
        r#"<text:p>a<draw:frame><draw:text-box><text:p>t</text:p></draw:text-box></draw:frame></text:p>"#,
        r#"<text:p>a <text:span text:style-name="B">b</text:span></text:p>"#,
        r#"<text:p text:style-name="U">b</text:p>"#,
        r#"<text:p text:style-name="H">b</text:p>"#,
        r#"<text:p>a<text:bookmark text:name="m"/></text:p>"#,
        r#"<text:p>a <text:page-number>1</text:page-number> b</text:p>"#,
        r#"<text:h text:outline-level="1">b</text:h>"#,
    ];
    for content in lossy {
        assert!(warned(&note(content).dump().unwrap(), NOTE), "{content}");
        let dump = header(content).dump().unwrap();
        assert!(warned(&dump, REGION), "{content}");
        assert_eq!(text(&replay(&dump), "/body/p[1]"), "body");
    }
    for content in [
        "<text:p>a</text:p>",
        r#"<text:p>a<text:s text:c="3"/><text:tab/>b</text:p>"#,
        r#"<text:p><text:span text:style-name="B">all</text:span></text:p>"#,
    ] {
        assert!(!warned(&note(content).dump().unwrap(), NOTE), "{content}");
        assert!(
            !warned(&header(content).dump().unwrap(), REGION),
            "{content}"
        );
    }
    let field = |attributes: &str| {
        header(&format!(
            "<text:p>a <text:page-number{attributes}>1</text:page-number></text:p>"
        ))
        .dump()
        .unwrap()
    };
    assert!(!warned(&field(r#" text:select-page="current""#), REGION));
    assert!(warned(&field(r#" text:select-page="next""#), REGION));
}

#[test]
fn a_dump_names_the_own_mark_of_a_note_and_the_content_of_a_link() {
    let source = page(
        "",
        r#"<text:p>a<text:note text:note-class="footnote"><text:note-citation text:label="*">*</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note></text:p>"#,
    );
    assert!(warned(&source.dump().unwrap(), NOTE));
    let link = |content: &str| {
        page(
            "",
            &format!(
                r#"<text:p>a<text:a xlink:href="http://example.com/">{content}</text:a></text:p>"#
            ),
        )
        .dump()
        .unwrap()
    };
    assert!(warned(
        &link(r#"l<text:bookmark text:name="m"/>"#),
        "the text of an ODT hyperlink"
    ));
    assert!(!warned(&link("l"), "the text of an ODT hyperlink"));
}

#[test]
fn headers_given_up_at_the_operation_limit_are_reported_as_such() {
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    // Each of these paragraphs replays as two items after the declaration.
    let body = "<text:p>t</text:p>".repeat(limit / 2 - 1);
    let region = "<style:header><text:p>h</text:p></style:header><style:footer><text:p>f</text:p></style:footer>";
    let dump = page(region, &body).dump().unwrap();
    assert!(dump.items().len() <= limit + 1);
    assert_eq!(
        warned(&dump, "within the replay limits"),
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("footer"))
    );
    assert!(warned(&dump, "within the replay limits"));
}

#[test]
fn values_that_contradict_or_do_not_fit_can_be_skipped() {
    let base = page(
        "<style:header><text:p>h</text:p></style:header>",
        "<text:p>body</text:p>",
    );
    let font = "x".repeat(300);
    let link = [("url", "http://example.com/"), ("text", "t")];
    let note = [("text", "t"), ("italic", "true")];
    for (kind, base_pairs, key, value) in [
        ("hyperlink", link, "Anchor", "b"),
        ("hyperlink", link, "font", &font),
        ("hyperlink", link, "color", "accent1"),
        ("footnote", note, "font", &font),
        ("endnote", note, "Color", "accent1"),
    ] {
        let mut pairs = base_pairs.to_vec();
        pairs.push((key, value));
        let item = [add("/body/p[1]", kind, &pairs)];
        let error = base.batch(&item, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{kind} {key}");
        assert_eq!(error.property_wire(), Some(key), "{kind}");
        let options = Options::new().unsupported(Unsupported::Warn);
        let done = base.batch_with(&item, &options).unwrap();
        let path = format!("/body/p[1]/{kind}[1]");
        assert_eq!(text(done.file(), &path), "t");
    }
}

#[test]
fn notes_take_the_word_spelling_of_an_underline() {
    let file = page("", "<text:p>body</text:p>");
    let path = "/body/p[1]/footnote[1]";
    for (value, read) in [("single", "single"), ("none", "none"), ("true", "single")] {
        let pairs = [("text", "t"), ("underline", value)];
        let added = apply(&file, &[add("/body/p[1]", "footnote", &pairs)]);
        check(&added, path, &[("underline", read)]);
        let same = apply(&added, &[set(path, &[("underline", read)])]);
        assert!(same.to_bytes().unwrap() == added.to_bytes().unwrap());
        check(
            &replay(&added.dump().unwrap()),
            path,
            &[("underline", read)],
        );
    }
}

#[test]
fn formatting_a_note_without_a_paragraph_is_refused() {
    let file = note("");
    let item = [set("/body/p[1]/footnote[1]", &[("bold", "true")])];
    let error = file.batch(&item, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("bold"));
}

#[test]
fn text_beside_unstyled_text_is_not_reported_as_formatted() {
    let source = page(
        "",
        r#"<text:p>x<text:a xlink:href="u">a<text:span text:style-name="B">b</text:span></text:a><text:a xlink:href="u"><text:span text:style-name="B">b</text:span></text:a><text:a xlink:href="u">c</text:a></text:p>"#,
    );
    for (index, bold) in [(1, None), (2, Some("true")), (3, None)] {
        let path = format!("/body/p[1]/hyperlink[{index}]");
        assert_eq!(prop(&source, &path, "bold").as_deref(), bold);
    }
}

#[test]
fn named_points_keep_adjacent_markers_for_word() {
    let file = super::regressions::document(
        "",
        "<text:p><office:annotation><text:p>parent</text:p></office:annotation>body</text:p>",
    );
    let edited = apply(
        &file,
        &[add(
            "/body/p[1]",
            "comment",
            &[("text", "reply"), ("parentId", "1")],
        )],
    );
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(
        xml.matches("</office:annotation><office:annotation-end ")
            .count(),
        2
    );
    check(
        &edited,
        "/body/p[1]/comment[2]",
        &[("range", "false"), ("parentId", "1")],
    );
    let copy = apply(
        &create(FileFormat::Odt).unwrap(),
        edited.dump().unwrap().items(),
    );
    check(
        &copy,
        "/body/p[1]/comment[2]",
        &[("range", "false"), ("parentId", "1")],
    );
    let removed = edited.remove("/body/p[1]/comment[2]").unwrap();
    assert_eq!(
        String::from_utf8(removed.to_bytes().unwrap())
            .unwrap()
            .matches("annotation-end")
            .count(),
        1
    );
}

#[test]
fn a_comment_field_blocks_only_the_text_assignment() {
    let file = super::regressions::document(
        "",
        "<text:p><office:annotation><text:p><text:page-number>23</text:page-number></text:p></office:annotation></text:p>",
    );
    let path = "/body/p[1]/comment[1]";
    for pairs in [
        [("TeXt", "replacement"), ("author", "Ann")],
        [("author", "Ann"), ("TeXt", "replacement")],
    ] {
        let item = set(path, &pairs);
        let err = file.apply(&item).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("TeXt"))
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&item], &opts).unwrap();
            check(result.file(), path, &[("text", "23"), ("author", "Ann")]);
        }
    }
}

#[test]
fn header_comment_names_are_reserved() {
    let file = header(
        r#"<text:p>H<office:annotation office:name="1"><text:p>note</text:p></office:annotation>ead<office:annotation-end office:name="1"/>er</text:p>"#,
    );
    let file = apply(
        &file,
        &[add(
            "/body/p[1]",
            "comment",
            &[("range", "true"), ("text", "body note")],
        )],
    );
    check(&file, "/body/p[1]/comment[1]", &[("id", "2")]);
}

#[test]
fn comment_dump_allows_exact_operation_limit() {
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let mut body = "<text:p>x</text:p>".repeat(limit / 2 - 2);
    body.push_str("<text:p>y<office:annotation><text:p>n</text:p></office:annotation></text:p>");
    let dump = super::regressions::document("", &body).dump().unwrap();
    assert_eq!(dump.items().len(), limit);
    assert_eq!(
        dump.items().last().unwrap().kind.as_deref(),
        Some("comment")
    );
}

#[test]
fn comment_dump_keeps_the_prefix_that_fits_after_existing_items() {
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let mut body = "<text:p>x</text:p>".repeat(limit / 2 - 2);
    let note = "<office:annotation><text:p>n</text:p></office:annotation>";
    body.push_str(&format!("<text:p>y{note}{note}</text:p>"));
    let dump = super::regressions::document("", &body).dump().unwrap();
    assert_eq!(dump.items().len(), limit);
    assert_eq!(
        dump.items().last().unwrap().kind.as_deref(),
        Some("comment")
    );
    assert!(warned(&dump, "comment"));
    let dump = page("<style:header><text:p>H</text:p></style:header>", &body)
        .dump()
        .unwrap();
    let has = |kind| {
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some(kind))
    };
    assert!(has("header") && !has("comment"), "{:?}", dump.warnings());
    assert!(warned(&dump, "comment"));
}

#[test]
fn comment_dump_skips_escaped_payloads_above_the_event_budget() {
    for repeated in ["&", "&x", "\""] {
        let text = repeated.repeat(1_000_000 / repeated.len());
        let file = super::regressions::document(
            "",
            &format!(
                "<text:p>body<office:annotation><text:p><![CDATA[{text}]]></text:p></office:annotation></text:p>"
            ),
        );
        let dump = file.dump().unwrap();
        assert!(warned(&dump, "comment"));
        assert_eq!(text_at_first(&dump), "body");
    }
    fn text_at_first(dump: &Dump) -> String {
        text(&replay(dump), "/body/p[1]")
    }
}

#[test]
fn comment_dump_preserves_a_full_link_and_warns_for_an_inner_endpoint() {
    let start = r#"<office:annotation office:name="A"><text:p>c</text:p></office:annotation>"#;
    let end = r#"<office:annotation-end office:name="A"/>"#;
    let link = r#"<text:a xlink:href="http://example.com">link</text:a>"#;
    let exact =
        super::regressions::document("", &format!("<text:p>{start}{link}text{end}</text:p>"));
    let dump = exact.dump().unwrap();
    let copy = replay(&dump);
    let native = copy.get("/body/p[1]").unwrap();
    let xml = native.as_odt().unwrap().leaf().unwrap().xml();
    assert!(
        xml.find("office:annotation").unwrap() < xml.find("text:a").unwrap(),
        "{xml}"
    );
    for body in [
        format!("<text:p>A{start}<text:span>B{end}C</text:span></text:p>"),
        format!("<text:p>A{start}{link}{end}tail</text:p>"),
    ] {
        let file = super::regressions::document("", &body);
        let dump = file.dump().unwrap();
        assert!(warned(&dump, "comment"));
        check(
            &replay(&dump),
            "/body/p[1]/comment[1]",
            &[("range", "false"), ("runStart", "1")],
        );
    }
}

#[test]
fn heading_omissions_name_comments_and_breaks() {
    let file = super::regressions::document(
        r#"<style:style style:name="WithBreak" style:family="paragraph"><style:paragraph-properties fo:break-before="page"/></style:style>"#,
        r#"<text:h text:style-name="WithBreak" text:outline-level="1">Title<office:annotation><text:p>note</text:p></office:annotation></text:h>"#,
    );
    let dump = file.dump().unwrap();
    assert!(warned(&dump, "comment") && warned(&dump, "break"));
}

#[test]
fn comment_dump_counts_long_runs_at_both_ends_of_a_range() {
    let long = format!(
        "<text:span>{}</text:span><text:span>more</text:span>",
        "x".repeat(600_000)
    );
    let note = r#"<office:annotation office:name="a"><text:p>c</text:p></office:annotation>"#;
    let end = r#"<office:annotation-end office:name="a"/>"#;
    let file = super::regressions::document(
        "",
        &format!("<text:p>{long}{note}a</text:p><text:p>{long}{end}z</text:p>"),
    );
    let dump = file.dump().unwrap();
    let copy = replay(&dump);
    check(
        &copy,
        "/body/p[1]/comment[1]",
        &[("runStart", "2"), ("endParagraph", "2"), ("runEnd", "2")],
    );
}

#[test]
fn comment_dump_counts_a_link_replayed_as_plain_text() {
    let file = super::regressions::document(
        "",
        r#"<text:p><text:a>x</text:a><office:annotation office:name="a"><text:p>c</text:p></office:annotation>y<office:annotation-end office:name="a"/></text:p>"#,
    );
    let copy = replay(&file.dump().unwrap());
    check(
        &copy,
        "/body/p[1]/comment[1]",
        &[("runStart", "1"), ("runEnd", "2")],
    );
}

#[test]
fn escaped_comment_that_fits_real_replay_is_retained() {
    let message = "&".repeat(375_000);
    let file = super::regressions::document(
        "",
        &format!(
            "<text:p>body<office:annotation><text:p><![CDATA[{message}]]></text:p></office:annotation></text:p>"
        ),
    );
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(copy.file().query("comment").unwrap().count(), 1);
        assert!(text(copy.file(), "/body/p[1]/comment[1]") == message);
    }
    assert!(!warned(&dump, "comment"));
}
