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

#[test]
fn removing_the_owner_transfers_the_page_until_its_last_link_goes() {
    let input = include_bytes!(
        "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let bytes = patched(input, &[(58001, 0, 256)]);
    let file = open_bytes(bytes.clone()).unwrap();
    let original = body(&file, PAGE);
    let mut remove = BatchItem::new("remove");
    remove.path = Some(SLIDE.into());
    let mut duplicate = BatchItem::new("add");
    duplicate.parent = Some("/".into());
    duplicate.kind = Some("slide".into());
    duplicate.props = Some(Props::from_wire([("duplicateFrom", "1")]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for items in [
            vec![&remove],
            vec![&duplicate, &remove],
            vec![&remove, &remove],
        ] {
            let commit = file.batch(items.iter().copied(), mode).unwrap();
            let result = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            if items.len() == 2 && items[0].kind.is_none() {
                assert_eq!(result.get(PAGE).unwrap_err().code(), Code::PathNotFound);
            } else {
                assert_eq!(body(&result, PAGE), original);
                if items.len() == 2 {
                    assert_eq!(body(&result, "/slide[3]/notes"), original);
                    assert_eq!(
                        body(&result.remove(PAGE).unwrap(), "/slide[3]/notes"),
                        original
                    );
                }
            }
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

#[test]
fn a_move_and_removal_use_the_final_order_and_keep_the_edited_page() {
    use litchi_core::Position;
    let input = include_bytes!(
        "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let bytes = patched(input, &[(58001, 0, 256)]);
    let source = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_notes_text(Position::new(0), "Revised").unwrap();
    edit.move_slide(Position::new(0), Position::new(2)).unwrap();
    edit.remove_slide(Position::new(2)).unwrap();
    let result = edit.commit().unwrap();
    let read = |deck: &litchi_ppt::Package| {
        let view = deck.presentation().unwrap();
        let slide = view.slide_at(0).unwrap().unwrap();
        let notes = slide.speaker_notes().unwrap().unwrap();
        assert_eq!(notes.slide_id_ref(), slide.slide_id());
        (notes.persist_id(), notes.text().unwrap().to_owned())
    };
    assert_eq!(read(result.package()), (read(&source).0, "Revised".into()));
    assert!(
        result
            .package()
            .apply(&result.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn moving_a_shared_page_past_other_links_keeps_it_on_the_original_slide() {
    use litchi_core::Position;
    let input = include_bytes!(
        "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let bytes = patched(input, &[(58001, 0, 256), (61651, 0, 256)]);
    let source = litchi_ppt::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(0), Position::new(2)).unwrap();
    let result = edit.commit().unwrap();
    let view = result.package().presentation().unwrap();
    let slides = view.slides().unwrap();
    assert!(slides[0].speaker_notes().unwrap().is_none());
    assert!(slides[1].speaker_notes().unwrap().is_none());
    let page = slides[2].speaker_notes().unwrap().unwrap();
    assert_eq!(page.slide_id_ref(), 256);
    assert!(page.text().unwrap().contains("PPT_NOTES_001"));
    assert!(
        result
            .package()
            .apply(&result.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap()
            == bytes
    );
}

#[test]
fn a_new_page_shows_the_slide_above_the_text_where_powerpoint_puts_them() {
    use litchi_ppt::{PlaceholderType as Kind, Shape as _};
    // PowerPoint's own placement on a portrait and a landscape notes page,
    // in units of 1/576 inch.
    for (source, image, text) in [
        (fresh(), (864, 720, 2592, 1944), (432, 2772, 3456, 2268)),
        (
            open_bytes(OFFICE).unwrap(),
            (1584, 540, 2592, 1458),
            (576, 2079, 4608, 1701),
        ),
    ] {
        let item = NewNode::wire("notes").prop(Key::wire("text"), "Spoken");
        let added = source.add(SLIDE, item).unwrap().file;
        let deck = litchi_ppt::Package::from_bytes(&added.to_bytes().unwrap()).unwrap();
        let reader = deck.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let page = slide.speaker_notes().unwrap().unwrap();
        assert_eq!(page.slide_id_ref(), slide.slide_id());
        let shapes = page.shapes().unwrap();
        assert_eq!(shapes.len(), 3);
        assert_eq!(shapes[2].text().unwrap(), "*");
        assert_eq!(page.text().unwrap(), "Spoken");
        let places: Vec<_> = shapes[..2]
            .iter()
            .map(|s| {
                let shape = s.as_placeholder().unwrap();
                let p = shape.properties();
                (shape.placeholder_type(), (p.x, p.y, p.width, p.height))
            })
            .collect();
        assert_eq!(
            places,
            [(Kind::NotesSlideImage, image), (Kind::NotesSlideText, text)]
        );
    }
}

#[test]
fn duplicating_a_later_link_does_not_copy_the_first_slides_notes() {
    let source = include_bytes!(
        "../../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt"
    );
    let bytes = patched(source, &[(58001, 0, 256)]);
    let file = open_bytes(bytes.clone()).unwrap();
    let mut copy = BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.kind = Some("slide".into());
    copy.props = Some(Props::from_wire([("duplicateFrom", "2")]));
    let single = file.apply(&copy).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = file.batch([&copy], mode).unwrap();
        assert!(single.file().to_bytes().unwrap() == changed.file().to_bytes().unwrap());
        assert_eq!(body(changed.file(), PAGE), body(&file, PAGE));
        assert_eq!(
            changed.file().get("/slide[4]/notes").unwrap_err().code(),
            Code::PathNotFound
        );
        assert!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn a_new_page_leaves_the_number_to_the_master_of_an_older_file() {
    let source = include_bytes!(
        "../../../../test-data/poi/test-data/slideshow/bug58144-headers-footers-2003.ppt"
    );
    let item = NewNode::wire("notes").prop(Key::wire("text"), "Spoken");
    let added = open_bytes(source).unwrap().add(SLIDE, item).unwrap().file;
    let deck = litchi_ppt::Package::from_bytes(&added.to_bytes().unwrap()).unwrap();
    let reader = deck.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let page = slide.speaker_notes().unwrap().unwrap();
    let texts: Vec<_> = page
        .shapes()
        .unwrap()
        .iter()
        .map(|s| s.text().unwrap())
        .collect();
    assert_eq!(texts, ["", "Spoken"]);
}
