//! ODT document properties and their single-XML equivalents.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::batch::{self, Options, Unsupported};
use litchi_ops::{BatchMode, Code, File, Key, PropValue, create, keys, open_bytes, props};

fn flat(meta: &str) -> File {
    open_bytes(format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:m="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:d="http://purl.org/dc/elements/1.1/" o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">{meta}<o:body><o:text><t:p>Keep me</t:p></o:text></o:body></o:document>"#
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
            assert_ne!(error.code(), Code::UnsupportedProperty);
            assert_eq!(property(&file, "subject"), None);
        }
    }
}
