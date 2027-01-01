//! The copy has its own drawing and outline even when its text is unchanged.
use super::{BatchItem, BatchMode, File, NewNode, Placement, eager, fixture};
use litchi_ops::{Key, Props};

fn created() -> File {
    litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap()
}

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn copy_overrides_are_local_reversible_and_replayable() {
    let template = created()
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("title"), "Keep")
                .prop(Key::wire("text"), "Source"),
        )
        .unwrap()
        .file;
    let blank = created().add("/", NewNode::wire("slide")).unwrap().file;
    for file in [template, blank, eager(&fixture("ole/ppt/text_shapes.ppt"))] {
        let before = file.to_bytes().unwrap();
        let original = value(&file, "/slide[1]", "title");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let mut add = BatchItem::new("add");
            add.kind = Some("slide".into());
            add.parent = Some("/".into());
            add.props = Some(
                Props::new()
                    .with(Key::wire("text"), "One\nTwo")
                    .with(Key::wire("layout"), "titleBody")
                    .with(Key::wire("duplicateFrom"), 1)
                    .with(Key::wire("title"), "Copy"),
            );
            let result = file.batch([add], mode).unwrap();
            let copy = eager(&result.file().to_bytes().unwrap());
            let undone = result.patch().inverse().apply(&copy).unwrap();
            assert!(undone.to_bytes().unwrap() == before);
            assert_eq!(value(&copy, "/slide[1]", "title"), original);
            assert_eq!(value(&copy, "/slide[2]", "title").as_deref(), Some("Copy"));
            assert_eq!(
                value(&copy, "/slide[2]", "layoutType").as_deref(),
                Some("titleBody")
            );
            assert_eq!(copy.text().unwrap().matches("Two").count(), 1);
            let dump = copy.dump().unwrap();
            let replay = created().batch(dump.items(), mode).unwrap();
            assert_eq!(
                value(replay.file(), "/slide[2]", "title").as_deref(),
                Some("Copy")
            );
            assert!(replay.file().text().unwrap().contains("Two"));
        }
        let mut add = NewNode::wire("slide")
            .prop(Key::wire("duplicateFrom"), 1)
            .at(Placement::Start);
        if let Some(title) = original.as_deref() {
            add = add.prop(Key::wire("title"), title);
        }
        let commit = file
            .edit(|tx| {
                tx.add("/", add)?;
                Ok(())
            })
            .unwrap();
        assert_eq!(commit.file().query("slide").unwrap().count(), 2);
        assert_eq!(value(commit.file(), "/slide[1]", "title"), original);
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
    }
}

#[test]
fn a_deleted_subtitle_recovers_its_own_outline_entry() {
    let source = eager(&fixture(
        "poi/test-data/slideshow/bug58144-headers-footers-2003.ppt",
    ));
    let slide = NewNode::wire("slide")
        .prop(Key::wire("duplicateFrom"), 1)
        .prop(Key::wire("text"), "Restored subtitle");
    let result = source.add("/", slide).unwrap();
    let pkg = litchi_ppt::Package::from_bytes(&result.file.to_bytes().unwrap()).unwrap();
    let reader = pkg.presentation().unwrap();
    for (index, expected) in [(0, ""), (1, "Restored subtitle")] {
        let page = reader.slide_at(index).unwrap().unwrap();
        let bodies = page.outline_text_bodies();
        assert_eq!(bodies.len(), 2);
        assert_eq!(bodies[0].text().unwrap(), "Test");
        assert_eq!(bodies[1].text().unwrap(), expected);
    }
}

const MODERN: &str = "microsoft-office/powerpoint/powerpoint-fonts-math-handout.ppt";

#[test]
fn warning_mode_never_turns_a_refused_copy_into_a_new_slide() {
    use litchi_ops::Code;
    use litchi_ops::batch::{ItemResult, Options, Unsupported};

    let path = "govdocs1/ppt/123307.ppt";
    let original = fixture(path);
    let source = eager(&original);
    let copy = ("DuPlicateFrom", "1");
    for field in [("title", "T"), ("text", "B"), ("layout", "blank")] {
        for props in [[copy, field], [field, copy]] {
            let mut item = BatchItem::new("add");
            item.kind = Some("slide".into());
            item.parent = Some("/".into());
            item.props = Some(Props::from_wire(props));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let strict = source.apply(&item).unwrap_err();
            let single = source.apply_with(&item, &warn).unwrap_err();
            let atomic = source
                .batch_with([&item], &warn.mode(BatchMode::Atomic))
                .unwrap_err();
            let partial = source
                .batch_with([&item], &warn.mode(BatchMode::BestEffort))
                .unwrap();
            let ItemResult::Failed(failed) = &partial.value()[0] else {
                panic!("a refused copy was published on {path}");
            };
            for error in [&strict, &single, &atomic, failed] {
                assert_eq!(
                    error.code(),
                    Code::UnsupportedCapability,
                    "{path} {props:?}"
                );
                assert_eq!(error.property_wire(), None);
                assert_eq!(error.item(), Some(0));
            }
            assert!(partial.file().to_bytes().unwrap() == original);
        }
    }
}

#[test]
fn copies_preserve_powerpoint_slides_and_allocate_separate_objects() {
    use litchi_ppt::embedded::object::ExternalObject;
    for (name, numbers) in [
        (MODERN, &[1][..]),
        (
            "microsoft-office/powerpoint/powerpoint-text-table.ppt",
            &[2, 3],
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
            &[2, 3, 4, 5],
        ),
        (
            "microsoft-office/powerpoint/powerpoint-media-objects.ppt",
            &[2, 3, 4],
        ),
        (
            "microsoft-office/powerpoint/powerpoint-navigation-review.ppt",
            &[2],
        ),
        (
            "microsoft-office/powerpoint/powerpoint-master-motion.ppt",
            &[2],
        ),
        ("poi/test-data/slideshow/sound.ppt", &[1]),
    ] {
        let bytes = fixture(name);
        let source = eager(&bytes);
        for &number in numbers {
            let mut item = BatchItem::new("add");
            item.kind = Some("slide".into());
            item.parent = Some("/".into());
            item.props = Some(Props::new().with(Key::wire("duplicateFrom"), number));
            let result = source
                .apply(&item)
                .unwrap_or_else(|e| panic!("{name} {number}: {e}"));
            let written = result.file().to_bytes().unwrap();
            let pkg = litchi_ppt::Package::from_bytes(&written).unwrap();
            let reader = pkg.presentation().unwrap();
            let pages = reader.slides().unwrap();
            let old = &pages[number as usize - 1];
            let copy = pages.last().unwrap();
            assert_ne!(old.slide_id(), copy.slide_id());
            assert_eq!(old.text().unwrap(), copy.text().unwrap());
            assert_eq!(old.layout(), copy.layout());
            if name.ends_with("powerpoint-text-table.ppt") && number == 2 {
                let effects = old.animations().unwrap();
                assert!(!effects.is_empty());
                let copied = copy.animations().unwrap();
                assert_eq!(effects.len(), copied.len());
                for (old, new) in effects.iter().zip(copied) {
                    assert_ne!(old.shape_id, new.shape_id);
                    assert_eq!(old.animation.legacy_atom, new.animation.legacy_atom);
                    assert!(copy.shape_by_id(new.shape_id).unwrap().is_some());
                }
            }
            let shapes = old.shapes().unwrap();
            let others = copy.shapes().unwrap();
            assert_eq!(shapes.len(), others.len());
            for (a, b) in shapes.iter().zip(others) {
                assert_ne!(a.id(), b.id());
                if let Some(pic) = a.as_picture() {
                    let other = b.as_picture().unwrap();
                    assert_eq!(pic.blip_id(), other.blip_id());
                    if let Some(id) = pic.external_object_id() {
                        let new = other.external_object_id().unwrap();
                        assert_ne!(id, new);
                        if let Some(list) = reader.ole_objects().unwrap()
                            && let Some(ExternalObject::Object(o)) = list.get(id)
                        {
                            let Some(ExternalObject::Object(n)) = list.get(new) else {
                                panic!("no copied object")
                            };
                            assert_ne!(o.object.persist_id, n.object.persist_id);
                            assert_eq!(
                                reader.ole_storage(o.object.persist_id).unwrap(),
                                reader.ole_storage(n.object.persist_id).unwrap()
                            );
                        }
                    }
                }
            }
            let undo = result.patch().inverse().apply(&eager(&written)).unwrap();
            assert!(undo.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn an_extra_body_on_a_copy_stays_below_the_title_and_existing_text() {
    use litchi_ppt::{Package, odraw};
    let file = eager(&fixture("ole/ppt/photo-album.ppt"));
    for layout in ["blank", "titleOnly", "titleBody", "twoObj"] {
        let node = NewNode::wire("slide")
            .prop(Key::wire("duplicateFrom"), 1)
            .prop(Key::wire("layout"), layout)
            .prop(Key::wire("title"), "New title")
            .prop(Key::wire("text"), "New body");
        let added = file.add("/", node).unwrap().file;
        let package = Package::from_bytes(&added.to_bytes().unwrap()).unwrap();
        let reader = package.presentation().unwrap();
        let page = reader.slide_at(1).unwrap().unwrap();
        let drawing = page.officeart_drawing().unwrap().unwrap();
        let shapes = drawing.shapes();
        assert_eq!(shapes.len(), 3);
        let body = odraw::anchor(&shapes[2]).unwrap().unwrap();
        for prior in &shapes[..2] {
            assert!(
                body.top() >= odraw::anchor(prior).unwrap().unwrap().bottom(),
                "{layout}"
            );
        }
        assert!(body.height() > 0);
        assert_eq!(page.shapes().unwrap()[2].paragraph_text(), Some("New body"));
    }
}

#[test]
fn text_lower_on_the_slide_does_not_squeeze_an_extra_body_against_the_footer() {
    use litchi_ppt::{Package, odraw};
    let source = eager(&fixture("ole/ppt/text_shapes.ppt"));
    let node = NewNode::wire("slide")
        .prop(Key::wire("duplicateFrom"), 1)
        .prop(Key::wire("text"), "One\nTwo");
    let added = source.add("/", node).unwrap().file;
    let package = Package::from_bytes(&added.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let page = reader.slide_at(1).unwrap().unwrap();
    let drawing = page.officeart_drawing().unwrap().unwrap();
    let body = odraw::anchor(drawing.shapes().last().unwrap())
        .unwrap()
        .unwrap();
    assert_eq!((body.top(), body.bottom()), (1008, 3859));
}

#[test]
fn notes_are_copied_with_their_own_drawing_and_slide_link() {
    for path in [
        super::SAMPLE,
        "poi/test-data/slideshow/basic_test_ppt_file.ppt",
        "microsoft-office/powerpoint/powerpoint-text-table.ppt",
    ] {
        let original = fixture(path);
        let file = eager(&original);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let mut item = BatchItem::new("add");
            item.kind = Some("slide".into());
            item.parent = Some("/".into());
            item.props = Some(Props::from_wire([
                ("duplicateFrom", "1"),
                ("title", "Copy"),
            ]));
            let result = file.batch([item], mode).unwrap();
            let written = result.file().to_bytes().unwrap();
            let pkg = litchi_ppt::Package::from_bytes(&written).unwrap();
            let reader = pkg.presentation().unwrap();
            let slides = reader.slides().unwrap();
            let copy = slides.last().unwrap();
            assert_eq!(
                value(result.file(), &format!("/slide[{}]", slides.len()), "title").as_deref(),
                Some("Copy")
            );
            let first = slides[0].speaker_notes().unwrap().unwrap();
            let other = copy.speaker_notes().unwrap().unwrap();
            assert_eq!(copy.name(), slides[0].name());
            assert_eq!(other.slide_id_ref(), copy.slide_id());
            assert_ne!(first.persist_id(), other.persist_id());
            assert_ne!(first.notes_id(), other.notes_id());
            assert_eq!(first.text().unwrap(), other.text().unwrap());
            assert_ne!(
                first.shapes().unwrap()[0].id(),
                other.shapes().unwrap()[0].id()
            );
            assert!(
                result
                    .patch()
                    .inverse()
                    .apply(&eager(&written))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == original
            );
        }
    }
}

#[test]
fn a_smaller_layout_keeps_text_and_allows_overrides_in_either_order() {
    for path in [
        MODERN,
        super::SAMPLE,
        "poi/test-data/slideshow/basic_test_ppt_file.ppt",
    ] {
        let bytes = fixture(path);
        let file = eager(&bytes);
        let n = file.query("slide").unwrap().count() + 1;
        let last = format!("/slide[{n}]");
        let mut props = [
            ("duplicateFrom", "1"),
            ("title", "New title"),
            ("text", "New body"),
            ("layout", "titleOnly"),
        ];
        for _ in 0..2 {
            props.reverse();
            let mut item = BatchItem::new("add");
            item.kind = Some("slide".into());
            item.parent = Some("/".into());
            item.props = Some(Props::from_wire(props));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file
                    .batch([&item], mode)
                    .unwrap_or_else(|e| panic!("{path}: {e}"));
                let copy = eager(&result.file().to_bytes().unwrap());
                assert_eq!(
                    value(&copy, &last, "layoutType").as_deref(),
                    Some("titleOnly")
                );
                assert_eq!(value(&copy, &last, "title").as_deref(), Some("New title"));
                assert_eq!(copy.text().unwrap().matches("New body").count(), 1);
                assert_eq!(
                    value(&copy, "/slide[1]", "title"),
                    value(&file, "/slide[1]", "title")
                );
                assert!(
                    result
                        .patch()
                        .inverse()
                        .apply(&copy)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}

#[test]
fn copy_text_respects_the_table_and_reports_removed_animation_targets() {
    let deck = eager(&fixture(
        "microsoft-office/powerpoint/powerpoint-text-table.ppt",
    ));
    let mut item = BatchItem::new("add");
    item.kind = Some("slide".into());
    item.parent = Some("/".into());
    let fields = |index| {
        Props::from_wire([
            ("duplicateFrom", index),
            ("layout", "titleOnly"),
            ("text", "Supplement"),
        ])
    };
    item.props = Some(fields("2"));
    let animated = deck.apply(&item).unwrap();
    assert!(
        animated
            .value()
            .warnings
            .iter()
            .any(|w| w.message().contains("slide 4"))
    );
    item.props = Some(fields("3"));
    let table = deck.apply(item).unwrap();
    let pkg = litchi_ppt::Package::from_bytes(&table.file().to_bytes().unwrap()).unwrap();
    let view = pkg.presentation().unwrap();
    let copy = view.slide_at(3).unwrap().unwrap();
    let art = copy.officeart_drawing().unwrap().unwrap();
    let bounds = |i| {
        litchi_ppt::odraw::anchor(&art.shapes()[i])
            .unwrap()
            .unwrap()
    };
    assert!(bounds(2).top() >= bounds(1).bottom());
}

#[test]
fn explicit_blank_replaces_the_modern_layout_on_the_requested_slide_only() {
    let file = eager(&fixture(
        "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
    ));
    let bound = |file: &File, index| {
        let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let deck = package.presentation().unwrap();
        deck.slide_at(index)
            .unwrap()
            .unwrap()
            .record()
            .children
            .iter()
            .any(|c| c.record_type == litchi_ppt::RecordType::RoundTripContentMasterId12Atom)
    };
    assert!(bound(&file, 0));
    for (key, layout) in [("layout", "Blank"), ("layoutType", "blank")] {
        let props = Props::from_wire([(key, layout)]);
        let edited = file.set("/slide[1]", props.clone()).unwrap();
        assert!(!bound(&edited, 0));
        assert!(bound(&edited, 1));
        let repeated = edited.set("/slide[1]", props).unwrap();
        assert!(edited.to_bytes().unwrap() == repeated.to_bytes().unwrap());
    }
    let copy = file
        .add(
            "/",
            NewNode::wire("slide")
                .prop(Key::wire("duplicateFrom"), 1)
                .prop(Key::wire("layout"), "blank"),
        )
        .unwrap()
        .file;
    assert!(bound(&copy, 0));
    assert!(!bound(&copy, 5));
}

#[test]
fn copied_comments_keep_their_content_with_independent_author_indexes() {
    let mut fresh = created().add("/", NewNode::wire("slide")).unwrap().file;
    for author in ["Anne", "Ben", "Anne"] {
        fresh = fresh
            .add(
                "/slide[1]",
                NewNode::wire("comment")
                    .prop(Key::wire("author"), author)
                    .prop(Key::wire("text"), "Please check"),
            )
            .unwrap()
            .file;
    }
    for source in [
        fresh,
        eager(&fixture("poi/test-data/slideshow/WithComments.ppt")),
    ] {
        let before = source.to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let mut copy = BatchItem::new("add");
            copy.kind = Some("slide".into());
            copy.parent = Some("/".into());
            copy.props = Some(Props::from_wire([("duplicateFrom", "1")]));
            let commit = source.batch([&copy, &copy], mode).unwrap();
            let after = commit.file().to_bytes().unwrap();
            let file = eager(&after);
            let pkg = litchi_ppt::Package::from_bytes(&after).unwrap();
            let catalog = pkg.presentation().unwrap().comment_catalog().unwrap();
            let [original, first, second] = catalog.slides() else {
                panic!("expected three reviewed slides")
            };
            for slide in [first, second] {
                assert_eq!(slide.comments.len(), original.comments.len());
                for (old, copied) in original.comments.iter().zip(&slide.comments) {
                    let mut expected = old.clone();
                    assert!(copied.index > old.index);
                    expected.index = copied.index;
                    assert_eq!(*copied, expected);
                }
            }
            let mut keys = std::collections::HashSet::new();
            for comment in catalog.comments() {
                assert!(keys.insert((&comment.author, comment.index)));
            }
            let changed = file
                .set(
                    "/slide[2]/comment[1]",
                    litchi_ops::props::wire_entries(["text=Checked"]),
                )
                .unwrap();
            assert_eq!(
                value(&changed, "/slide[1]/comment[1]", "text"),
                value(&source, "/slide[1]/comment[1]", "text")
            );
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(&file)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
            let dump = file.dump().unwrap();
            let replay = created().batch(dump.items(), mode).unwrap();
            assert_eq!(super::previews(replay.file()).len(), 3);
        }
    }
}
