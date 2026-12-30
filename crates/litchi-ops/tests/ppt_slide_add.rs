//! Unified blank-slide insertion for legacy PowerPoint.

#![cfg(feature = "ppt")]

use std::io::Cursor;
use std::path::PathBuf;

use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, OpenOptions, Placement, SourceMode};

#[path = "ppt_slide_add/bulk.rs"]
mod bulk;
#[path = "ppt_slide_add/drawings.rs"]
mod drawings;
#[path = "ppt_slide_add/duplicate.rs"]
mod duplicate;
#[path = "ppt_slide_add/dump.rs"]
mod dump;
#[path = "ppt_slide_add/hidden.rs"]
mod hidden;
#[path = "ppt_slide_add/placement.rs"]
mod placement;
#[path = "ppt_slide_add/tables.rs"]
mod tables;

const SAMPLE: &str = "ole/ppt/SampleShow.ppt";

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .expect("PPT fixture")
}

fn eager(bytes: &[u8]) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .expect("open eager PPT")
}

fn each_owner(bytes: &[u8], mut test: impl FnMut(File)) {
    test(eager(bytes));
    let directory = tempfile::tempdir().expect("PPT source directory");
    let path = directory.path().join("source.ppt");
    std::fs::write(&path, bytes).expect("write PPT source");
    test(
        litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
            .expect("open positional PPT"),
    );
}

/// The preview of every slide, in order.
fn previews(file: &File) -> Vec<String> {
    file.query("slide")
        .expect("slide query")
        .map(|node| {
            let node = node.expect("slide");
            node.view()
                .preview()
                .expect("preview")
                .map(|preview| preview.to_string())
                .unwrap_or_default()
        })
        .collect()
}

#[test]
fn blank_slides_add_at_every_placement() {
    each_owner(&fixture(SAMPLE), |source| {
        let before = source.to_bytes().expect("source bytes");
        let titles = previews(&source);
        let cases: [(NewNode<'_>, usize); 5] = [
            (NewNode::wire("slide"), titles.len()),
            (NewNode::wire("slide").at(Placement::Start), 0),
            (
                NewNode::wire("slide").at(Placement::Position(litchi_core::Position::new(1))),
                1,
            ),
            (
                NewNode::wire("slide").at(Placement::after("/slide[1]").unwrap()),
                1,
            ),
            (
                NewNode::wire("slide")
                    .prop(litchi_ops::Key::wire("layout"), "blank")
                    .at(Placement::before("/slide[2]").unwrap()),
                1,
            ),
        ];
        for (node, position) in cases {
            let added = source.add("/", node).expect("blank slide");
            assert_eq!(added.path.to_string(), format!("/slide[{}]", position + 1));
            let mut expected = titles.clone();
            expected.insert(position, "(untitled)".to_owned());
            assert_eq!(previews(&added.file), expected);
            let node = added.file.get(&added.path).expect("new slide");
            assert_eq!(node.view().child_count().unwrap(), Some(0));
            let reopened = eager(&added.file.to_bytes().expect("published"));
            assert_eq!(previews(&reopened), expected);
        }
        assert_eq!(source.to_bytes().expect("unchanged source"), before);
    });
}

#[test]
fn slide_add_composes_in_edits_and_batches_with_exact_history() {
    let source = eager(&fixture(SAMPLE));
    let before = source.to_bytes().unwrap();
    let commit = source
        .edit(|edit| {
            edit.set(
                "/slide[1]/shape[1]",
                litchi_ops::props! { litchi_ops::Key::wire("text") => "Retitled" },
            )?;
            let path = edit.add("/", NewNode::wire("slide").at(Placement::Start))?;
            assert_eq!(path.to_string(), "/slide[1]");
            edit.move_to("/slide[1]", Placement::End)
        })
        .expect("transaction");
    let titles = previews(commit.file());
    assert_eq!(titles.last().map(String::as_str), Some("(untitled)"));
    assert_eq!(titles[0], "Retitled");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );

    let mut add = BatchItem::new("add");
    add.parent = Some("/".into());
    add.kind = Some("slide".into());
    let batch = source
        .batch([add.clone(), add], BatchMode::Atomic)
        .expect("batch insertion");
    assert_eq!(previews(batch.file()).len(), previews(&source).len() + 2);
}

#[test]
fn invalid_protected_and_released_insertions_are_typed_refusals() {
    let bytes = fixture(SAMPLE);
    let source = eager(&bytes);
    let refusal = |node: NewNode<'_>, parent: &str| {
        source
            .add(parent, node)
            .map(|_| ())
            .expect_err("refused insertion")
            .code()
    };
    assert_eq!(
        refusal(NewNode::wire("picture"), "/"),
        Code::UnsupportedType
    );
    assert_eq!(refusal(NewNode::wire("shape"), "/"), Code::UnsupportedType);
    assert_eq!(
        refusal(NewNode::wire("slide"), "/slide[1]"),
        Code::UnsupportedType
    );
    assert_eq!(
        refusal(
            NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "999"),
            "/"
        ),
        Code::InvalidValue
    );
    assert_eq!(
        refusal(
            NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "custom"),
            "/"
        ),
        Code::UnsupportedProperty
    );
    assert_eq!(
        refusal(
            NewNode::wire("slide").at(Placement::Position(litchi_core::Position::new(9))),
            "/"
        ),
        Code::OutOfRange
    );
    assert_eq!(source.to_bytes().unwrap(), bytes);

    let released =
        litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().retain_source(false))
            .expect("released PPT");
    assert_eq!(
        released
            .add("/", NewNode::wire("slide"))
            .map(|_| ())
            .expect_err("released source")
            .code(),
        Code::UnsupportedCapability
    );

    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(bytes.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        writer
            .create_stream(&names, &ole.open_stream(&names).unwrap())
            .unwrap();
    }
    writer
        .create_stream(&["_signatures"], b"signature")
        .unwrap();
    let mut signed = Cursor::new(Vec::new());
    writer.write_to(&mut signed).unwrap();
    let signed = litchi_ops::open_bytes(signed.into_inner()).unwrap();
    assert_eq!(
        signed
            .add("/", NewNode::wire("slide"))
            .map(|_| ())
            .expect_err("signed source")
            .code(),
        Code::DocumentProtected
    );
}

#[test]
fn created_presentations_accept_slides() {
    let created = litchi_ops::create(litchi_core::FileFormat::Ppt).expect("create PPT");
    let count = previews(&created).len();
    let added = created
        .add("/", NewNode::wire("slide"))
        .expect("blank slide");
    assert_eq!(previews(&added.file).len(), count + 1);
    let reopened = eager(&added.file.to_bytes().unwrap());
    assert_eq!(previews(&reopened).len(), count + 1);
}

#[test]
fn a_duplicate_owns_its_drawing_and_text_at_the_insertion_position() {
    let original = fixture("ole/ppt/text_shapes.ppt");
    each_owner(&original, |file| {
        let add = NewNode::wire("slide")
            .prop(litchi_ops::Key::wire("duplicateFrom"), 1i64)
            .at(Placement::Start);
        let result = file.add("/", add).unwrap();
        assert_eq!(result.path.to_string(), "/slide[1]");
        let reopened = eager(&result.file.to_bytes().unwrap());
        let slides = previews(&reopened);
        assert_eq!(slides.len(), 2);
        assert_eq!(slides[0], slides[1]);
        let next = reopened
            .set(
                "/slide[1]/shape[3]",
                litchi_ops::props! {litchi_ops::Key::wire("text")=>"Independent"},
            )
            .unwrap();
        let inspect = |path: &str| {
            next.get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                .into_owned()
        };
        assert_eq!(inspect("/slide[1]/shape[3]"), "Independent");
        assert_eq!(inspect("/slide[2]/shape[3]"), "Rectangle");
        for source in [0i64, 2] {
            assert!(
                file.add(
                    "/",
                    NewNode::wire("slide").prop(litchi_ops::Key::wire("duplicateFrom"), source)
                )
                .is_err()
            );
        }
        assert!(file.to_bytes().unwrap() == original);
    });
    let source = eager(&fixture(SAMPLE));
    assert!(
        source
            .add(
                "/",
                NewNode::wire("slide").prop(litchi_ops::Key::wire("duplicateFrom"), 1i64)
            )
            .is_err()
    );
}

#[test]
fn slide_add_charges_the_authored_value_and_destination_before_coercion() {
    use litchi_ops::{EditOptions, Key, transaction::SemanticLimits};
    let bytes = fixture("ole/ppt/text_shapes.ppt");
    let file = eager(&bytes);
    let add = |limit, node| {
        let limits = SemanticLimits::builder()
            .max_staged_bytes(limit)
            .unwrap()
            .build()
            .unwrap();
        file.edit_with_options(EditOptions::new().semantic_limits(limits), |edit| {
            edit.add("/", node)
        })
        .map(|_| ())
        .map_err(|error| error.code())
    };
    let action = size_of::<usize>();
    let padded = "0".repeat(4000) + "1";
    for (node, payload) in [
        (NewNode::wire("slide"), 0),
        (NewNode::wire("slide").prop(Key::wire("layout"), "blank"), 5),
        (
            NewNode::wire("slide").prop(Key::wire("duplicateFrom"), 1i64),
            size_of::<i64>(),
        ),
        (
            NewNode::wire("slide").prop(Key::wire("duplicateFrom"), "1"),
            1,
        ),
        (
            NewNode::wire("slide").prop(Key::wire("duplicateFrom"), padded.as_str()),
            padded.len(),
        ),
    ] {
        assert_eq!(
            add(action + payload - 1, node.clone()),
            Err(Code::LimitExceeded)
        );
        assert_eq!(add(action + payload, node), Ok(()));
    }
    let too_long = NewNode::wire("slide").prop(Key::wire("duplicateFrom"), padded.as_str());
    assert_eq!(add(action, too_long), Err(Code::LimitExceeded));
    let invalid = NewNode::wire("slide").prop(Key::wire("duplicateFrom"), "unknown");
    assert_eq!(add(action, invalid), Err(Code::LimitExceeded));
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn inserted_titles_share_the_office_outline_and_survive_subsequent_edits() {
    use litchi_ops::{Key, props::wire_entries};
    use litchi_ppt::Package;
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    for (layout, roles) in [
        ("Title and Content", [0, 1]),
        ("titleBody", [0, 1]),
        ("1", [0, 1]),
        ("blank", [0, 1]),
        ("title", [6, 5]),
    ] {
        let added = source
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("text"), "First\n第二")
                    .prop(Key::wire("name"), "Intro")
                    .prop(Key::wire("layout"), layout)
                    .prop(Key::wire("title"), "Résumé 📊"),
            )
            .unwrap();
        let bytes = added.file.to_bytes().unwrap();
        let package = Package::from_bytes(&bytes).unwrap();
        let reader = package.presentation().unwrap();
        let page = reader.slide_at(0).unwrap().unwrap();
        assert_eq!(page.name().as_deref(), Some("Intro"));
        let bodies = page.outline_text_bodies();
        assert_eq!(bodies.len(), 2);
        for (index, body) in bodies.iter().enumerate() {
            assert_eq!(body.text_header_instance() as usize, index);
            assert_eq!(body.text_type().value(), roles[index]);
            assert_eq!(body.text().unwrap(), ["Résumé 📊", "First\r第二"][index]);
        }
        each_owner(&bytes, |file| {
            let title = "/slide[1]";
            assert_eq!(
                file.set(title, wire_entries(&["title=Résumé 📊"][..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            let commit = file
                .edit(|edit| {
                    edit.set(title, wire_entries(&["title=Changed"][..]))?;
                    edit.set(title, wire_entries(&["title=Résumé 📊"][..]))
                })
                .unwrap();
            assert_eq!(previews(commit.file()), ["Résumé 📊"]);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        });
    }
}

#[test]
fn text_and_layout_additions_replay_and_undo_as_slides() {
    use litchi_ops::{Key, props::wire_entries};
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let change = source
        .edit(|edit| {
            edit.add("/", NewNode::wire("slide").prop(Key::wire("title"), "A"))?;
            edit.add(
                "/",
                NewNode::wire("slide").prop(Key::wire("text"), "B\nLine two"),
            )?;
            edit.add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("layout"), "titleOnly")
                    .prop(Key::wire("text"), "C"),
            )?;
            edit.set("/slide[2]", wire_entries(&["title=Added later"][..]))
        })
        .unwrap();
    let file = change.file();
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    assert_eq!(dump.items().len(), 4);
    let replay = source.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(replay.file().text().unwrap(), file.text().unwrap());
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
    assert!(file.text().unwrap().contains("Added later"));
    assert!(file.text().unwrap().contains('C'));
}

#[test]
fn unavailable_slide_properties_leave_the_other_assignments_in_warning_mode() {
    use litchi_ops::batch::{self, ItemResult, Options, Unsupported};
    let file = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    for (props, skipped) in [
        (r#""LaYoUt":"custom","title":"First""#, "LaYoUt"),
        (r#""title":"First","LaYoUt":"custom""#, "LaYoUt"),
        (r#""layout":"bigObject","Title":"A""#, "Title"),
        (r#""TeXt":"A","layout":"bigObject""#, "TeXt"),
    ] {
        let input = format!(
            r#"[{{"command":"add","parent":"/","type":"slide","props":{{{props},"name":"Keep"}}}}]"#
        );
        let items = batch::from_bytes(input.as_bytes(), &batch::SourceLimits::default()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let change = file
                .batch_with(
                    &items,
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(applied) = &change.value()[0] else {
                panic!("the slide name should still apply");
            };
            assert_eq!(applied.warnings.len(), 1);
            assert_eq!(applied.warnings[0].property_wire(), Some(skipped));
            let slide = change.file().get("/slide[1]").unwrap();
            assert!(
                slide
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "name" && p.value().to_string() == "Keep")
            );
        }
    }
}

#[test]
fn replay_groups_keep_paths_undo_and_failing_indices() {
    use litchi_ops::{Key, Props, batch::ItemResult};
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let mut items = source.dump().unwrap().into_items();
    for i in 1..=20 {
        let mut item = BatchItem::new("add");
        item.kind = Some("slide".into());
        item.parent = Some("/".into());
        item.props = Some(Props::new().with(Key::wire("title"), format!("Title {i}")));
        items.push(item);
    }
    let change = source.batch(&items, BatchMode::Atomic).unwrap();
    for (i, result) in change.value().iter().enumerate().skip(1) {
        let ItemResult::Applied(added) = result else {
            panic!("missing slide {i}")
        };
        assert_eq!(
            added.path.as_ref().unwrap().to_string(),
            format!("/slide[{i}]")
        );
    }
    assert_eq!(change.file().dump().unwrap().items().len(), items.len());
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    items[7].props = Some(Props::new().with(Key::wire("layout"), "999"));
    let error = source.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!((error.code(), error.item()), (Code::InvalidValue, Some(7)));
    let partial = source.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&partial.value()[7], ItemResult::Failed(_)));
    assert_eq!(previews(partial.file()).len(), 19);
}

#[test]
fn two_content_uses_separate_half_body_slots_after_the_title() {
    use litchi_ops::{Key, props::wire_entries};
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let added = source
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("layout"), "twoObj")
                .prop(Key::wire("title"), "Columns")
                .prop(Key::wire("text"), "Left"),
        )
        .unwrap();
    let file = added
        .file
        .set("/slide[1]", wire_entries(&["title=Updated"][..]))
        .unwrap();
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let page = reader.slide_at(0).unwrap().unwrap();
    let bodies = page.outline_text_bodies();
    assert_eq!(
        bodies
            .iter()
            .map(|b| b.text_type().value())
            .collect::<Vec<_>>(),
        [0, 7, 7]
    );
    assert_eq!(bodies[1].text().unwrap(), "Left");
    assert!(bodies[2].text().unwrap().is_empty());
}

#[test]
fn an_unknown_layout_lists_the_names_and_an_empty_slide_name_is_no_name() {
    let source = eager(&fixture(SAMPLE));
    let add = |key: &str, value: &str| {
        source.add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire(key), value),
        )
    };
    let error = add("layout", "nope").expect_err("unknown layout");
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let suggestion = error.suggestion().expect("suggestion");
    assert!(
        suggestion.contains("Title Slide, Title and Content"),
        "{suggestion}"
    );
    let commit = add("name", "").expect("empty name");
    assert_eq!(previews(&commit.file).len(), previews(&source).len() + 1);
}
