//! The document root exposes Word's information group.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::batch::{self, Options, Unsupported};
use litchi_ops::{BatchMode, Code, File, create, open_bytes, wire_props};

const SOURCE: &[u8] = br"{\rtf1\ansi{\info{\title Old}{\keywords one;two}{\creatim\yr2024\mo2\dy29}{\*\unknown keep}{\nofpages3}}\pard Body\par}";

fn root(file: &File) -> serde_json::Value {
    file.get("/")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key().to_owned(), serde_json::to_value(p.value()).unwrap()))
        .collect()
}

#[test]
fn properties_splice_one_group_and_replay_together() {
    let source = open_bytes(SOURCE).unwrap();
    let values = serde_json::json!({
        "title":"Café {Test}", "author":"Ada", "subject":"Office",
        "keywords":["one","two"], "description":"A note", "category":"Report",
        "lastModifiedBy":"Grace", "revisionNumber":"7",
        "created":"2024-02-29T00:00:00Z", "modified":"2025-06-05T14:35:00Z",
        "extended.company":"Litchi", "extended.manager":"Bob"
    });
    let command = |v| serde_json::json!({"command":"set","path":"/","props":v});
    let commands = serde_json::to_vec(&[command(&values)]).unwrap();
    let items = batch::from_bytes(&commands, &batch::SourceLimits::default()).unwrap();
    let commit = source.apply(&items[0]).unwrap();
    let file = commit.file();
    let bytes = file.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    assert!(
        text.contains(
            r"{\keywords one;two}{\creatim\yr2024\mo2\dy29}{\*\unknown keep}{\nofpages3}"
        )
    );
    assert!(text.ends_with(r"\pard Body\par}"));
    assert_eq!(root(&open_bytes(bytes.clone()).unwrap()), values);
    assert_eq!(
        file.query("document[author=Ada] > body").unwrap().count(),
        1
    );
    assert_eq!(
        file.query("document[author=Bob] > body").unwrap().count(),
        0
    );
    assert_eq!(
        file.apply(&items[0]).unwrap().file().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        SOURCE
    );

    let dump = file.dump().unwrap();
    let clear = values
        .as_object()
        .unwrap()
        .keys()
        .map(|k| (k.clone(), serde_json::Value::Null))
        .collect::<serde_json::Value>();
    let commands = serde_json::to_vec(&[command(&clear), command(&values)]).unwrap();
    let changes = batch::from_bytes(&commands, &batch::SourceLimits::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(root(result.file()), values);
        assert_eq!(result.file().text().unwrap(), file.text().unwrap());
        let restored = file.batch(&changes, mode).unwrap();
        assert_eq!(root(restored.file()), values);
    }
}

#[test]
fn aliases_conflict_and_warnings_keep_valid_properties() {
    let source = open_bytes(SOURCE).unwrap();
    for (a, b) in [
        ("Title", "title"),
        ("company", "extended.company"),
        ("extended.manager", "manager"),
    ] {
        for (first, second) in [(a, b), (b, a)] {
            let error = source
                .set("/", wire_props! { first=>"one", second=>"two" })
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidArgument);
        }
    }
    let items = batch::from_bytes(br#"[{"command":"set","path":"/","props":{"title":"New","Custom.Name":"x","DeScription":"a\nb"}}]"#, &batch::SourceLimits::default()).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let repeated = batch::from_bytes(
        br#"[{"command":"set","path":"/","props":{"TITLE":"bad\nvalue","title":"OK","subject":"other"}}]"#,
        &batch::SourceLimits::default(),
    ).unwrap();
    assert_eq!(
        source
            .apply_with(&repeated[0], &options)
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
    let result = source.apply_with(&items[0], &options).unwrap();
    let warnings = &result.value().warnings;
    assert_eq!(warnings.len(), 2);
    assert_eq!(warnings[0].property_wire(), Some("Custom.Name"));
    assert_eq!(warnings[1].property_wire(), Some("DeScription"));
    assert_eq!(root(result.file())["title"], "New");
    for (key, value) in [
        ("created", "yesterday"),
        ("revisionNumber", "-1"),
        ("revisionNumber", "32767"),
    ] {
        let error = source
            .set("/", wire_props! {key=>value,"title"=>"New"})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[test]
fn explicit_document_queries_include_only_the_root() {
    let file = open_bytes(SOURCE).unwrap();
    for selector in [
        "document",
        "document[title=Old]",
        "document[1]",
        "document[last()]",
        "document:has(p)",
    ] {
        let hits = file
            .query(selector)
            .unwrap()
            .collect::<Result<Vec<_>, _>>()
            .unwrap();
        assert_eq!(hits.len(), 1, "{selector}");
        assert_eq!(hits[0].path().to_string(), "/");
    }
    for selector in ["document[title=Other]", "document[2]", "[title=Old]"] {
        assert_eq!(file.query(selector).unwrap().count(), 0, "{selector}");
    }
    assert_eq!(file.query("document, p").unwrap().count(), 2);
}

#[test]
fn dump_warns_once_for_unrepresentable_members_and_keeps_the_rest() {
    let input = format!(
        r"{{\rtf1{{\info{{\title {}}}{{\author Ada}}{{\revtim\yr2024\mo2\dy29\hr12\min34\sec56}}{{\version65535}}}}Text\par}}",
        "a".repeat(256)
    );
    let source = open_bytes(input.as_bytes().to_vec()).unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(root(result.file()), serde_json::json!({"author":"Ada"}));
    }
}

#[test]
fn word_limits_and_warning_retries_are_independent_of_key_order() {
    use litchi_ops::{BatchItem, ItemResult, Props};
    let title = format!("{}😀", "a".repeat(253));
    let source = open_bytes(SOURCE).unwrap().set("/",wire_props!{
        "title"=>title.clone(),"description"=>"D".repeat(256),
        "created"=>"1900-01-02T01:00:00+01:00","modified"=>"2411-12-31T23:59:00Z","revisionNumber"=>31681
    }).unwrap();
    assert_eq!(root(&source)["title"], title);
    assert_eq!(root(&source)["created"], "1900-01-02T00:00:00Z");
    for (key, value) in [
        ("TiTle", title + "x"),
        ("CrEated", "2020-01-01T00:00:01Z".into()),
        ("MoDified", "1899-12-31T00:00:00Z".into()),
    ] {
        let mut props = [(key, value.as_str()), ("subject", "keep")];
        for _ in 0..2 {
            props.reverse();
            let mut item = BatchItem::new("set");
            item.path = Some("/".into());
            item.props = Some(Props::from_wire(props));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = source.batch_with([&item], &options).unwrap();
                let ItemResult::Applied(applied) = &commit.value()[0] else {
                    panic!("lost valid subject")
                };
                assert_eq!(applied.warnings[0].property_wire(), Some(key));
                assert_eq!(root(commit.file())["subject"], "keep");
            }
        }
    }
}

const WORD: &[u8] = include_bytes!("../../../test-data/rtf/document-info/word.rtf");
const LIBREOFFICE: &[u8] = include_bytes!("../../../test-data/rtf/document-info/libreoffice.rtf");

#[test]
fn unicode_info_survives_metadata_query_dump_and_edit() {
    for (input, title, author) in [(WORD, "aα中😀", "Me"), (LIBREOFFICE, "Report 中", "Anna Ł")]
    {
        let file = open_bytes(input).unwrap();
        let meta = file.metadata().unwrap().unwrap();
        assert_eq!(meta.title.as_deref(), Some(title));
        assert_eq!(meta.author.as_deref(), Some(author));
        assert_eq!(root(&file)["title"], title);
        assert_eq!(file.query("document[title]").unwrap().count(), 1);
        assert_eq!(
            file.set("/", wire_props! {"title"=>title,"author"=>author})
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(file.dump().unwrap().items(), mode)
                .unwrap();
            assert_eq!(root(replay.file()), root(&file));
        }
        let edited = file
            .edit(|e| e.set("/", wire_props! {"title"=>"New"}).map(|_| ()))
            .unwrap();
        let bytes = edited.file().to_bytes().unwrap();
        let text = std::str::from_utf8(&bytes).unwrap();
        assert!(text.contains(r"{\title New}"));
        assert!(!text.contains(r"{\upr{\title"));
        assert_eq!(root(edited.file())["author"], author);
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
        let cleared = file
            .set(
                "/",
                wire_props! {"title"=>litchi_ops::props::PropValue::Null},
            )
            .unwrap();
        let bytes = cleared.to_bytes().unwrap();
        assert!(
            !std::str::from_utf8(&bytes)
                .unwrap()
                .contains(r"{\upr{\title")
        );
        assert!(root(&open_bytes(bytes).unwrap()).get("title").is_none());
    }
}

#[cfg(feature = "conversion")]
#[test]
fn unicode_document_info_reaches_conversions() {
    let file = open_bytes(LIBREOFFICE).unwrap();
    for target in [FileFormat::Docx, FileFormat::Odt] {
        let output = file.convert_to(target).unwrap().output;
        let meta = open_bytes(output).unwrap().metadata().unwrap().unwrap();
        assert_eq!(meta.title.as_deref(), Some("Report 中"), "{target:?}");
        assert_eq!(meta.author.as_deref(), Some("Anna Ł"), "{target:?}");
    }
}

#[test]
fn word_revision_boundary_limits_writes_but_not_reads() {
    let file = open_bytes(br"{\rtf1{\info{\version32000}}Body}").unwrap();
    assert_eq!(root(&file)["revisionNumber"], "32000");
    assert_eq!(file.dump().unwrap().warnings().len(), 1);
    let changed = file
        .set("/", wire_props! {"revisionNumber"=>31681})
        .unwrap();
    assert_eq!(root(&changed)["revisionNumber"], "31681");
    for path in ["/", "/metadata"] {
        let same = file
            .set(path, wire_props! {"revisionNumber"=>32000})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        for n in [31682, 32000, 32766] {
            let error = changed
                .set(path, wire_props! {"title"=>"New", "RevisionNumber"=>n})
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some("RevisionNumber"));
            assert!(error.to_string().contains("31681"));
        }
    }
}

#[test]
fn oversized_properties_warn_once_in_dump_and_keep_the_rest() {
    let huge = "a".repeat(65_537);
    for extra in [
        String::new(),
        r"\!".repeat(litchi_rtf::leniency::MAX_RECORDED_DEFECTS + 1),
    ] {
        let input = format!(
            r"{{\rtf1{{\info{{\upr{{\title ANSI}}{{\*\ud{{\title {huge}}}}}}}{{\author {huge}}}{{\subject Good}}}}Body{extra}}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|e| e.message().contains("RTF document properties"))
                .count(),
            1
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(root(replay.file()), serde_json::json!({"subject":"Good"}));
        }
    }
}
