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
