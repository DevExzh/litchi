//! Unified PPTX slide name and visibility writes through the public API.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_core::selector::{Path as SelectorPath, Query, Scope};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, OpenOptions, Props, SourceMode, props,
};

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().expect("create PPTX builder");
    {
        let presentation = builder.presentation().expect("presentation writer");
        for text in ["first", "second", "third"] {
            let slide = presentation.add_slide().expect("add slide");
            slide.add_text_box(text, 0, 0, 914_400, 914_400);
        }
    }
    builder
        .build()
        .expect("build presentation")
        .to_bytes()
        .expect("serialize presentation")
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .expect("open PPTX")
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .expect("read slide properties")
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn hidden(file: &File, path: &str) -> bool {
    property(file, path, "hidden").as_deref() == Some("true")
}

fn scoped_slide_query(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .expect("parse slide selector")
        .with_scope(Scope::Path(Box::new(
            SelectorPath::parse("/").expect("root selector scope"),
        )))
}

fn batch_set(path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

#[test]
fn slide_name_and_hidden_round_trip_for_source_and_eager_owners() {
    let bytes = fixture();
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let original_bytes = source.to_bytes().expect("serialize source");

        let updated = source
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => "Roadmap", litchi_ops::Key::wire("hidden") => true },
            )
            .expect("set slide name and hidden state");
        assert_eq!(
            property(&updated, "/slide[1]", "name").as_deref(),
            Some("Roadmap")
        );
        assert!(hidden(&updated, "/slide[1]"));
        assert_eq!(
            source.to_bytes().expect("source remains unchanged"),
            original_bytes
        );

        // Element aliases are ASCII case-insensitive, including after a
        // metadata rename; positional paths continue to identify the slide.
        assert_eq!(
            property(&updated, "/SLIDE[1]", "name").as_deref(),
            Some("Roadmap")
        );

        let reopened = open(&updated.to_bytes().expect("serialize update"), eager);
        assert_eq!(
            property(&reopened, "/slide[1]", "name").as_deref(),
            Some("Roadmap")
        );
        assert!(hidden(&reopened, "/slide[1]"));

        let visible = updated
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => false },
            )
            .expect("show slide");
        assert!(!hidden(&visible, "/slide[1]"));
        assert_eq!(
            property(&visible, "/slide[1]", "name").as_deref(),
            Some("Roadmap")
        );

        let noop = updated
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => "Roadmap", litchi_ops::Key::wire("hidden") => true },
            )
            .expect("equal slide properties are a no-op");
        assert_eq!(
            noop.to_bytes().expect("serialize no-op"),
            updated.to_bytes().expect("serialize update")
        );
    }
}

#[test]
fn slide_queries_transactions_replay_inverse_and_reopen_preserve_metadata() {
    let bytes = fixture();
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let original_bytes = source.to_bytes().expect("serialize source");
        let commit = source
            .edit(|edit| {
                edit.set(
                    "/slide[1]",
                    props! { litchi_ops::Key::wire("name") => "Agenda" },
                )?;
                edit.set(
                    "/slide[2]",
                    props! { litchi_ops::Key::wire("name") => "Risks" },
                )?;
                edit.set(
                    scoped_slide_query("slide[name='Agenda'], slide[name='Risks']"),
                    props! { litchi_ops::Key::wire("hidden") => true },
                )
            })
            .expect("transactional slide metadata update");

        assert_eq!(
            property(commit.file(), "/slide[1]", "name").as_deref(),
            Some("Agenda")
        );
        assert_eq!(
            property(commit.file(), "/slide[2]", "name").as_deref(),
            Some("Risks")
        );
        assert!(hidden(commit.file(), "/slide[1]"));
        assert!(hidden(commit.file(), "/slide[2]"));
        assert!(!hidden(commit.file(), "/slide[3]"));
        assert!(commit.diagnostics().changed());

        let replayed = commit.patch().apply(&source).expect("replay slide patch");
        assert_eq!(
            replayed.to_bytes().expect("serialize replay"),
            commit.file().to_bytes().expect("serialize target")
        );
        let restored = commit
            .patch()
            .inverse()
            .apply(commit.file())
            .expect("inverse slide patch");
        assert_eq!(
            restored.to_bytes().expect("serialize inverse"),
            original_bytes
        );

        let reopened = open(&commit.file().to_bytes().expect("serialize commit"), eager);
        assert_eq!(
            property(&reopened, "/slide[1]", "name").as_deref(),
            Some("Agenda")
        );
        assert!(hidden(&reopened, "/slide[2]"));

        let noop = commit
            .file()
            .edit(|edit| {
                edit.set(
                    "/slide[1]",
                    props! { litchi_ops::Key::wire("name") => "Agenda" },
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("equal slide metadata is a transaction no-op");
        assert!(!noop.diagnostics().changed());
        assert!(noop.patch().is_noop());
    }
}

#[test]
fn mixed_slide_properties_validate_atomically_and_batch_modes_report_failures() {
    let bytes = fixture();
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let original_bytes = source.to_bytes().expect("serialize source");
        let original_name = property(&source, "/slide[1]", "name");

        let invalid = source
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => "must not publish", litchi_ops::Key::wire("hidden") => "not-a-bool" },
            )
            .expect_err("invalid mixed slide properties");
        assert_eq!(invalid.code(), Code::InvalidValue);
        assert_eq!(
            source.to_bytes().expect("source remains unchanged"),
            original_bytes
        );
        assert_eq!(property(&source, "/slide[1]", "name"), original_name);
        assert!(!hidden(&source, "/slide[1]"));

        let commands = || {
            [
                batch_set(
                    "/slide[1]",
                    Props::new()
                        .with(litchi_ops::Key::wire("name"), "Batch Agenda")
                        .with(litchi_ops::Key::wire("hidden"), true),
                ),
                batch_set(
                    "/slide[2]",
                    Props::new().with(litchi_ops::Key::wire("unsupported"), true),
                ),
                batch_set(
                    "/slide[3]",
                    Props::new().with(litchi_ops::Key::wire("name"), "Batch Closing"),
                ),
            ]
        };

        let atomic = source
            .batch(commands(), BatchMode::Atomic)
            .expect_err("atomic batch must discard earlier slide updates");
        assert_eq!(atomic.item(), Some(1));
        assert_eq!(
            source.to_bytes().expect("source remains unchanged"),
            original_bytes
        );

        let best_effort = source
            .batch(commands(), BatchMode::BestEffort)
            .expect("best-effort batch");
        assert!(matches!(
            &best_effort.value()[0],
            ItemResult::Applied(applied) if applied.changed
        ));
        assert!(matches!(
            &best_effort.value()[1],
            ItemResult::Failed(error) if error.item() == Some(1)
        ));
        assert!(matches!(
            &best_effort.value()[2],
            ItemResult::Applied(applied) if applied.changed
        ));
        assert_eq!(
            property(best_effort.file(), "/slide[1]", "name").as_deref(),
            Some("Batch Agenda")
        );
        assert!(hidden(best_effort.file(), "/slide[1]"));
        assert_eq!(
            property(best_effort.file(), "/slide[3]", "name").as_deref(),
            Some("Batch Closing")
        );
        assert_eq!(
            source.to_bytes().expect("source remains unchanged"),
            original_bytes
        );
    }
}

#[test]
fn slide_metadata_noops_do_not_consume_transaction_changes() {
    let source = open(&fixture(), false);
    let named = source
        .set(
            "/slide[1]",
            props! { litchi_ops::Key::wire("name") => "Temporary" },
        )
        .expect("seed slide name");
    let before = named.to_bytes().expect("serialize named source");
    let commit = named
        .edit(|edit| {
            edit.set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => "Temporary" },
            )?;
            edit.set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => "Temporary" },
            )
        })
        .expect("stage equal metadata twice");
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(
        commit.file().to_bytes().expect("serialize net no-op"),
        before
    );
}

#[test]
fn pptx_slide_properties_are_exposed_by_the_pptx_file_facade() {
    let file = open(&fixture(), false)
        .set("/slide[1]", props! { litchi_ops::Key::wire("name") => "Named", litchi_ops::Key::wire("hidden") => true })
        .expect("set slide properties");
    assert_eq!(file.format(), Some(FileFormat::Pptx));
    let slide = file.get("/slide[1]").expect("first slide");
    let properties: Vec<_> = slide
        .view()
        .format()
        .expect("slide format")
        .map(|property| property.key().to_owned())
        .collect();
    assert!(properties.iter().any(|key| key == "name"));
    assert!(properties.iter().any(|key| key == "hidden"));
}

#[test]
fn ordered_effects_sections_and_explicit_master_flags_are_read_on_both_owners() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/legacy-conversion/results.pptx");
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert_eq!(
            property(&file, "/section[1]", "name").as_deref(),
            Some("Results")
        );
        assert_eq!(
            property(&file, "/section[1]", "slideCount").as_deref(),
            Some("2")
        );
        assert_eq!(
            property(&file, "/slide[1]/animation[2]", "effect").as_deref(),
            Some("spin")
        );
        assert_eq!(
            property(&file, "/slide[1]/shape[1]/animation[3]", "order").as_deref(),
            Some("3")
        );
        assert_eq!(
            property(&file, "/slidemaster[1]", "showFooter").as_deref(),
            Some("true")
        );
        assert_eq!(
            property(&file, "/slidemaster[1]", "showHeader").as_deref(),
            Some("false")
        );
        assert_eq!(
            file.query("animation")
                .unwrap()
                .collect::<litchi_ops::Result<Vec<_>>>()
                .unwrap()
                .len(),
            3
        );
    }
}

#[test]
fn slide_query_uses_each_original_transition_and_fill() {
    use litchi_ops::Key;
    for eager in [true, false] {
        let file = open(&fixture(), eager);
        let file = file
            .set(
                "/slide[1]",
                props! {
                    Key::wire("background")=>"003366",
                    Key::wire("advanceTime")=>900,
                    Key::wire("transition")=>"fade",
                },
            )
            .unwrap()
            .set(
                "/slide[2]",
                props! {
                    Key::wire("transition")=>"wipe",
                    Key::wire("advanceClick")=>false,
                },
            )
            .unwrap();
        let changes = || props! {Key::wire("advanceTime")=>900,Key::wire("background")=>"#003366"};
        let changed = file.set(scoped_slide_query("slide"), changes()).unwrap();
        let bytes = changed.to_bytes().unwrap();
        let deck = open(&bytes, eager);
        for i in 1..=3 {
            let path = format!("/slide[{i}]");
            assert_eq!(
                property(&deck, &path, "background").as_deref(),
                Some("#003366")
            );
            assert_eq!(
                property(&deck, &path, "advanceTime").as_deref(),
                Some("900")
            );
        }
        assert_eq!(
            property(&deck, "/slide[1]", "transition").as_deref(),
            Some("fade")
        );
        assert_eq!(
            property(&deck, "/slide[2]", "transition").as_deref(),
            Some("wipe")
        );
        assert_eq!(
            property(&deck, "/slide[2]", "advanceClick").as_deref(),
            Some("false")
        );
        assert_eq!(
            deck.set(scoped_slide_query("slide"), changes())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let cleared = deck
            .set("/slide[2]", props! {Key::wire("advanceTime")=>"none"})
            .unwrap();
        assert_eq!(property(&cleared, "/slide[2]", "advanceTime"), None);
        assert_eq!(
            property(&cleared, "/slide[2]", "transition").as_deref(),
            Some("wipe")
        );
    }
}

#[test]
fn notes_on_non_slide_selectors_are_refused() {
    let bytes = std::fs::read("../../test-data/ooxml/pptx/shapes.pptx").unwrap();
    let file = open(&bytes, false);
    for kind in [
        "table",
        "picture",
        "notes",
        "shape",
        "connector",
        "paragraph",
        "run",
        "tc",
    ] {
        let selector = format!("/slide[1] {kind}");
        for fields in [
            [("notes", "hi"), ("name", "zz")],
            [("name", "zz"), ("notes", "hi")],
        ] {
            let key = if matches!(kind, "paragraph" | "run" | "tc") {
                fields[0].0
            } else {
                "notes"
            };
            let err = file
                .set(selector.as_str(), Props::from_wire(fields))
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{kind}");
            assert_eq!(err.property_wire(), Some(key), "{kind}");
        }
    }
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn transition_details_follow_the_active_branch_and_the_replay_shorthand() {
    use litchi_ops::{Key, NewNode};
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let file = blank
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("transition"), "morph-byword-slow-1250"),
        )
        .unwrap()
        .file;
    let check = |file: &File| {
        for (key, value) in [
            ("transitionSpeed", "slow"),
            ("transitionDuration", "1250"),
            ("morphMode", "byWord"),
        ] {
            assert_eq!(property(file, "/slide[1]", key).as_deref(), Some(value));
            let query = format!("slide[{key}={value}]");
            assert_eq!(file.query(query.as_str()).unwrap().count(), 1);
            let error = file
                .set("/slide[1]", props! {Key::wire(key) => value})
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
        }
    };
    let bytes = file.to_bytes().unwrap();
    for eager in [true, false] {
        let file = open(&bytes, eager);
        check(&file);
        let changed = file
            .set("/slide[1]", props! {Key::wire("transition") => "fade-fast"})
            .unwrap();
        assert_eq!(
            property(&changed, "/slide[1]", "transitionSpeed").as_deref(),
            Some("fast")
        );
        for key in ["morphMode", "transitionDuration"] {
            assert_eq!(property(&changed, "/slide[1]", key), None);
        }
        let cleared = changed
            .set("/slide[1]", props! {Key::wire("transition") => "none"})
            .unwrap();
        assert_eq!(property(&cleared, "/slide[1]", "transitionSpeed"), None);
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank
            .batch(file.dump().unwrap().into_items(), mode)
            .unwrap();
        check(replay.file());
    }
}
