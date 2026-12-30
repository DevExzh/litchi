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

    for path in [super::SAMPLE, MODERN] {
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
}

#[test]
fn a_modern_slide_copy_names_the_powerpoint_version_limit() {
    let source = eager(&fixture(MODERN));
    let copy = || NewNode::wire("slide").prop(Key::wire("duplicateFrom"), 1);
    for node in [copy(), copy().prop(Key::wire("layout"), "titleBody")] {
        let error = source.add("/", node).unwrap_err();
        assert_eq!(error.code(), super::Code::UnsupportedCapability);
        assert_eq!(error.property_wire(), None);
        assert!(
            error.message().contains("PowerPoint 2007 or later"),
            "{}",
            error.message()
        );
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
