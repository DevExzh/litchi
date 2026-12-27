//! ODT document properties and their single-XML equivalents.

#![cfg(feature = "odt")]
#[path = "odt_document/defaults.rs"]
mod defaults;

use litchi_core::FileFormat;
use litchi_ops::batch::{self, Options, Unsupported};
use litchi_ops::{BatchMode, Code, File, Key, PropValue, create, keys, open_bytes, props};

fn flat(meta: &str) -> File {
    with_body(meta, "<t:p>Keep me</t:p>")
}

fn with_body(meta: &str, body: &str) -> File {
    with_styles(meta, "", body)
}

fn with_styles(meta: &str, styles: &str, body: &str) -> File {
    open_bytes(format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:m="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:d="http://purl.org/dc/elements/1.1/" o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">{meta}{styles}<o:body><o:text>{body}</o:text></o:body></o:document>"#
    ).into_bytes()).unwrap()
}

fn property(file: &File, name: &str) -> Option<String> {
    let root = file.get("/").unwrap();
    root.view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == name)
        .map(|p| p.to_string())
}

#[test]
fn document_set_reopens_replays_and_inverts() {
    for file in [create(FileFormat::Odt).unwrap(), flat("")] {
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                tx.set(
                    "/",
                    props! {
                        keys::TITLE => "Title & <more>", keys::AUTHOR => "Ada",
                        keys::SUBJECT => "Travel", keys::DESCRIPTION => "First\nSecond",
                        keys::LAST_MODIFIED_BY => "Sue", keys::KEYWORDS => vec!["one, two", "三"]
                    },
                )?;
                Ok(())
            })
            .unwrap();
        let after = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(property(&after, "title").as_deref(), Some("Title & <more>"));
        assert_eq!(property(&after, "subject").as_deref(), Some("Travel"));
        assert_eq!(
            property(&after, "description").as_deref(),
            Some("First\nSecond")
        );
        assert_eq!(property(&after, "author").as_deref(), Some("Ada"));
        assert_eq!(property(&after, "lastModifiedBy").as_deref(), Some("Sue"));
        assert_eq!(
            after.metadata().unwrap().unwrap().keywords,
            ["one, two", "三"]
        );
        let dump = after.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(property(replay.file(), "title"), property(&after, "title"));
        assert_eq!(
            replay.file().metadata().unwrap().unwrap().keywords,
            ["one, two", "三"]
        );
        let cleared = after
            .set("/", props! {Key::wire("title") => PropValue::Null})
            .unwrap();
        assert_eq!(property(&cleared, "title"), None);
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), before);
    }
}

#[test]
fn unchanged_metadata_keeps_lexical_spelling_and_authorship_in_both_orders() {
    let xml = r#"<o:meta><d:title>A&#x26;B</d:title><d:creator>Ada</d:creator><m:keyword>one</m:keyword>  <m:keyword>two</m:keyword><m:editing-cycles>42</m:editing-cycles><d:date>2024-11-02T10:12:13Z</d:date><m:creation-date>2020-01-02T01:02:03Z</m:creation-date><m:user-defined m:name="keep">x&amp;y</m:user-defined></o:meta>"#;
    let file = flat(xml);
    let before = file.to_bytes().unwrap();
    assert_eq!(property(&file, "revisionNumber").as_deref(), Some("42"));
    assert!(
        property(&file, "created")
            .unwrap()
            .starts_with("2020-01-02")
    );
    assert!(
        property(&file, "modified")
            .unwrap()
            .starts_with("2024-11-02")
    );
    assert_eq!(property(&file, "author").as_deref(), Some("Ada"));
    let same = file
        .set(
            "/",
            props! {keys::TITLE => "A&B",keys::AUTHOR => "Ada",Key::wire("keywords") => "one; two"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), before);
    for props in [
        props! {keys::AUTHOR => "Ada",keys::LAST_MODIFIED_BY => "Bob"},
        props! {keys::LAST_MODIFIED_BY => "Bob",keys::AUTHOR => "Ada"},
    ] {
        let next = file.set("/", props.clone()).unwrap();
        assert_eq!(property(&next, "author").as_deref(), Some("Ada"));
        assert_eq!(property(&next, "lastModifiedBy").as_deref(), Some("Bob"));
        let bytes = next.to_bytes().unwrap();
        assert_eq!(next.set("/", props).unwrap().to_bytes().unwrap(), bytes);
        let text = String::from_utf8(bytes).unwrap();
        assert!(text.contains("<d:title>A&#x26;B</d:title>"));
        assert!(text.contains(r#"<m:user-defined m:name="keep">x&amp;y</m:user-defined>"#));
        assert!(text.contains("<t:p>Keep me</t:p>"));
    }
}

#[test]
fn repeated_keys_fail_atomically_and_warning_mode_applies_the_rest() {
    let file = create(FileFormat::Odt).unwrap();
    let err = file
        .set(
            "/",
            props! {keys::TITLE => "first",Key::wire("TITLE") => "second"},
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidArgument);
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/","props":{"title":"first","category":"unused"}},
        {"command":"set","path":"/","props":{"modified":"later","subject":"second"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let commit = file
        .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(property(commit.file(), "title").as_deref(), Some("first"));
    assert_eq!(
        property(commit.file(), "subject").as_deref(),
        Some("second")
    );
    assert_eq!(property(&file, "title"), None);
}

#[test]
fn document_set_keeps_previous_appends_and_reports_its_own_failure() {
    let file = flat("<o:meta><d:title>Old</d:title></o:meta>");
    let items = batch::from_bytes(
        br#"[
            {"command":"add","parent":"/body","type":"p","props":{"text":"added"}},
            {"command":"set","path":"/","props":{"title":"Old"}},
            {"command":"set","path":"/","props":{"title":"new","subject":"\u0001"}}
        ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let commit = file.batch(&items[..2], BatchMode::Atomic).unwrap();
    assert!(commit.file().text().unwrap().contains("added"));
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2));
    assert_eq!(property(&file, "title").as_deref(), Some("Old"));
}

#[test]
fn oversized_metadata_is_reported_once_and_replay_keeps_the_body() {
    let file = flat(&format!(
        "<o:meta><d:title>{}</d:title><m:editing-cycles>7</m:editing-cycles></o:meta>",
        "a".repeat(1024 * 1024 + 1)
    ));
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("metadata"))
            .count(),
        1
    );
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert!(replay.file().text().unwrap().contains("Keep me"));
}

#[test]
fn changing_an_existing_metadata_part_keeps_the_original_manifest() {
    let source = include_bytes!("../../../test-data/odf/corpus/writer-paragraph-styles.odt");
    let file = open_bytes(source.to_vec()).unwrap();
    let edited = file
        .set("/", props! {keys::SUBJECT => "Test subject"})
        .unwrap();
    let original = litchi_odt::Package::from_bytes(source)
        .unwrap()
        .document()
        .unwrap();
    let next = litchi_odt::Package::from_bytes(&edited.to_bytes().unwrap())
        .unwrap()
        .document()
        .unwrap();
    for name in ["META-INF/manifest.xml", "content.xml", "styles.xml"] {
        assert!(
            original.get_file(name).unwrap() == next.get_file(name).unwrap(),
            "{name}"
        );
    }
}

#[test]
fn metadata_path_validates_each_assignment_and_the_last_one_wins() {
    for file in [create(FileFormat::Odt).unwrap(), flat("")] {
        for second in ["title", "TITLE"] {
            let edited = file
                .set(
                    "/metadata",
                    props! {
                        keys::TITLE => "old", Key::wire(second) => "new",
                        keys::KEYWORDS => vec!["one"], keys::KEYWORDS => vec!["two"]
                    },
                )
                .unwrap();
            let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
            assert_eq!(property(&reopened, "title").as_deref(), Some("new"));
            assert_eq!(reopened.metadata().unwrap().unwrap().keywords, ["two"]);
        }
        let bad = file
            .set(
                "/metadata",
                props! {keys::TITLE => "\u{1}",keys::TITLE => "new"},
            )
            .unwrap_err();
        assert_eq!(bad.property_wire(), Some("title"));
        let unknown = file
            .set("/metadata", props! {Key::wire("oops") => "y"})
            .unwrap_err();
        assert!(unknown.suggestion().unwrap().contains("language"));
    }
}

#[test]
fn invalid_metadata_names_its_field_even_in_warning_mode() {
    let file = create(FileFormat::Odt).unwrap();
    for path in ["/", "/metadata"] {
        for (key, bad) in [
            ("description", "\u{1}".to_owned()),
            ("keywords", "too\u{1}bad".to_owned()),
            ("title", "a".repeat(1024 * 1024 + 1)),
        ] {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(litchi_ops::Props::from_wire([
                ("subject", "ok"),
                (key, bad.as_str()),
            ]));
            let error = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap_err();
            assert_eq!(error.property_wire(), Some(key));
            assert!(error.message().contains(key), "{}", error.message());
            assert_ne!(error.code(), Code::UnsupportedProperty);
            assert_eq!(property(&file, "subject"), None);
        }
    }
}

#[test]
fn metadata_warnings_match_elements_not_template_attributes() {
    for (element, omitted) in [
        ("<d:language>en</d:language>", true),
        (
            r#"<m:user-defined m:name="X">custom</m:user-defined>"#,
            true,
        ),
        (
            r#"<m:template xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:title="Example" m:date="2020-01-01T00:00:00"/>"#,
            false,
        ),
    ] {
        let file = flat(&format!("<o:meta>{element}</o:meta>"));
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.property_wire() == Some("metadata"))
                .count(),
            usize::from(omitted),
            "{element}"
        );
    }
}

const METADATA: &str =
    "<o:meta><d:title>Report</d:title><m:initial-creator>Ada</m:initial-creator></o:meta>";

fn table(rows: usize, columns: usize) -> String {
    let cell = "<table:table-cell><t:p>cell</t:p></table:table-cell>";
    let row = format!(
        "<table:table-row>{}</table:table-row>",
        cell.repeat(columns)
    );
    format!(
        r#"<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="Data"><table:table-column table:number-columns-repeated="{columns}"/>{}</table:table>"#,
        row.repeat(rows)
    )
}

#[test]
fn document_properties_replay_after_paragraphs_and_table_cells() {
    let body = format!(
        "{}{}<t:p>end</t:p>",
        format!("<t:p>{}</t:p>", "x".repeat(3000)).repeat(300),
        table(30, 10)
    );
    let source = with_body(METADATA, &body);
    let dump = source.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("table"))
    );
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
    assert_eq!(property(replay.file(), "author").as_deref(), Some("Ada"));
    assert_eq!(replay.file().text().unwrap(), source.text().unwrap());
    assert!(replay.diagnostics().commits() < 12);
}

#[test]
fn the_last_batch_slot_fits_metadata_but_never_displaces_content() {
    let body = "<t:p>ok</t:p>".repeat(4999);
    let dump = with_body(METADATA, &body).dump().unwrap();
    assert_eq!(dump.items().len(), 10000);
    assert_eq!(dump.items()[2].kind.as_deref(), Some("run"));
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
    assert!(replay.diagnostics().commits() <= 6);
    let full = with_body(METADATA, &format!("{body}<t:p/>"))
        .dump()
        .unwrap();
    assert_eq!(full.items().len(), 10000);
    assert_eq!(
        full.items().last().unwrap().kind.as_deref(),
        Some("paragraph")
    );
    assert!(
        full.warnings()
            .iter()
            .any(|w| w.message().contains("operation limit"))
    );
}

#[test]
fn formatted_cell_runs_share_history_and_keep_the_document_properties() {
    let table = table(100, 10).replace("<t:p>", r#"<t:p t:style-name="Body">"#);
    let styles = r#"<o:automatic-styles xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <style:style style:name="Body" style:family="paragraph">
            <style:text-properties fo:font-weight="bold"/>
        </style:style></o:automatic-styles>"#;
    let file = with_styles(METADATA, styles, &table);
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.path.as_deref().is_some_and(|p| p.ends_with("/p[1]")))
            .count(),
        1000
    );
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
    assert!(replay.diagnostics().commits() < 10);
}

#[test]
fn table_snapshots_near_the_history_limit_keep_every_body_item() {
    // The text of the first table is retained after each subsequent table
    // add and rename. Keep the dump independent of ZIP compression ratios.
    let mut state = 7_u32;
    let text: String = (0..950_000)
        .map(|_| {
            state = state.wrapping_mul(1664525).wrapping_add(1013904223);
            char::from(b'A' + ((state >> 24) % 26) as u8)
        })
        .collect();
    let template = table(1, 1);
    let mut body = template.replace(">cell<", &format!(">{text}<"));
    let empty = template.replace(">cell<", "><");
    for i in 1..=200 {
        body.push_str(&empty.replace("Data", &format!("Grid{i}")));
    }
    let dump = with_body(METADATA, &body).dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("history limit"))
    );
    let plain = with_body("", &body).dump().unwrap();
    assert_eq!(dump.items(), plain.items());
}

#[test]
fn a_bare_run_does_not_hide_an_unrepresented_field_in_its_paragraph() {
    let file = with_body(
        METADATA,
        "<t:p>A &amp; B</t:p><t:p>x<t:page-number>1</t:page-number></t:p>",
    );
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert!(dump.warnings()[0].message().contains("/body/p[2]"));
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert!(replay.file().text().unwrap().contains("A & B"));
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
}

#[test]
fn replay_body_with_more_plain_pairs_than_operation_slots() {
    let file = with_body(METADATA, &"<t:p>two words</t:p>".repeat(5000));
    let dump = file.dump().unwrap();
    assert!(dump.items().len() <= 10000);
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), file.text().unwrap());
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
}

#[test]
fn over_budget_replay_keeps_all_visible_text_and_warns_about_structure() {
    let file = with_body(
        METADATA,
        &format!(
            "{}{}",
            table(1, 2),
            "<t:p>One<t:span> two</t:span></t:p>".repeat(10_000)
        ),
    );
    let overflow = file.dump().unwrap();
    assert!(overflow.items().len() <= 10_000);
    let replay = create(FileFormat::Odt)
        .unwrap()
        .batch(overflow.items(), BatchMode::Atomic)
        .unwrap();
    let mode = litchi_ops::view::Mode::Text;
    assert!(replay.file().view(mode).unwrap() == file.view(mode).unwrap());
    assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
    assert!(
        overflow
            .warnings()
            .iter()
            .any(|w| w.message().contains("operation limit"))
    );
}

#[test]
fn replay_body_splits_oversize_and_entity_dense_runs() {
    for text in [
        format!("a{}", "字".repeat(350_000)),
        "&amp;".repeat(600_000),
        format!("<t:span>{}</t:span>", "x".repeat((1 << 20) + 1)),
    ] {
        let file = with_body(METADATA, &format!("<t:p>{text}</t:p>"));
        let dump = file.dump().unwrap();
        assert!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("run"))
                .count()
                > 1
        );
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert!(replay.file().text().unwrap() == file.text().unwrap());
        assert_eq!(property(replay.file(), "title").as_deref(), Some("Report"));
    }
}
