//! Notes links in binary PowerPoint presentations.
use super::{PATH as SLIDE, patched};
use litchi_core::FileFormat;
use litchi_ops::batch::{ItemResult, Options, Unsupported};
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
        let extra = add.props.take().unwrap();
        add.props = Some(extra.with(Key::wire("NoTeSxyz"), "unsupported"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = source.batch_with([&add, &set], &options).unwrap();
            assert!(
                matches!(commit.value(),[ItemResult::Applied(item), ItemResult::Applied(next)]
                if item.changed && !next.changed && item.warnings[0].property_wire()==Some("NoTeSxyz"))
            );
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

#[test]
fn detach_either_link_to_the_same_page() {
    // Give the unnoted second slide the first slide's NotesId. The page
    // still has its original back-reference and native drawing.
    let input = include_bytes!(
        "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let bytes = patched(input, &[(58001, 0, 256)]);
    let file = open_bytes(bytes.clone()).unwrap();
    let original = body(&file, PAGE);
    let second = "/slide[2]/notes";
    for (removed, kept) in [(PAGE, second), (second, PAGE)] {
        let mut remove = BatchItem::new("remove");
        remove.path = Some(removed.into());
        use litchi_core::selector::{Path, Query, Scope};
        let slide = removed.strip_suffix("/notes").unwrap();
        let target = Query::parse("notes")
            .unwrap()
            .with_scope(Scope::Path(Box::new(Path::parse(slide).unwrap())));
        let single = file.remove(removed).unwrap();
        assert!(single.to_bytes().unwrap() == file.remove(target).unwrap().to_bytes().unwrap());
        assert_eq!(body(&single, kept), original);
        let added = single
            .add(
                slide,
                NewNode::wire("notes").prop(Key::wire("text"), "Separate"),
            )
            .unwrap();
        assert_eq!(body(&added.file, kept), original);
        assert_eq!(body(&added.file, removed), "Separate");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = file.batch_with([&remove], &options).unwrap();
            let before = single.to_bytes().unwrap();
            assert!(commit.file().to_bytes().unwrap() == before);
            let result = open_bytes(before).unwrap();
            assert_eq!(result.get(removed).unwrap_err().code(), Code::PathNotFound);
            assert_eq!(body(&result, kept), original);
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(&result)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}
