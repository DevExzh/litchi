//! Notes links in binary PowerPoint presentations.
use super::PATH as SLIDE;
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, Props, create, open_bytes};

const OFFICE: &[u8] = include_bytes!(
    "../../../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.ppt"
);
const PAGE: &str = "/slide[1]/notes";

fn fresh() -> File {
    create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn body(f: &File, path: &str) -> String {
    f.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn first_page_creates_one_master_and_undo_restores_the_original() {
    for source in [fresh(), open_bytes(OFFICE).unwrap()] {
        let before = source.to_bytes().unwrap();
        assert_eq!(source.query("notesMaster").unwrap().count(), 0);
        let mut add = BatchItem::new("add");
        add.parent = Some(SLIDE.into());
        add.kind = Some("notes".into());
        add.props = Some(Props::from_wire([("text", "Résumé"), ("lang", "fr-FR")]));
        let single = source.apply(&add).unwrap();
        let expected = single.file().to_bytes().unwrap();
        assert_eq!(
            single
                .patch()
                .inverse()
                .apply(single.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let mut set = BatchItem::new("set");
        set.path = Some(PAGE.into());
        set.props = Some(Props::from_wire([("text", "Résumé")]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = source.batch([&add, &set], mode).unwrap();
            assert!(commit.file().to_bytes().unwrap() == expected);
            let edited = open_bytes(expected.clone()).unwrap();
            assert_eq!(body(&edited, PAGE), "Résumé");
            assert_eq!(edited.query("notesMaster").unwrap().count(), 1);
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(&edited)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
            let slide = edited.add("/", NewNode::wire("slide")).unwrap();
            let other = slide
                .file
                .add(
                    &slide.path,
                    NewNode::wire("notes").prop(Key::wire("text"), "Other"),
                )
                .unwrap();
            assert_eq!(other.file.query("notesMaster").unwrap().count(), 1);
            assert_eq!(body(&other.file, PAGE), "Résumé");
            let removed = other.file.remove(PAGE).unwrap();
            assert_eq!(removed.get(PAGE).unwrap_err().code(), Code::PathNotFound);
            assert_eq!(body(&removed, &other.path.to_string()), "Other");
        }
    }
}
