//! Existing pictures in the main story and other Word stories.
use super::{
    BatchItem, BatchMode, FileFormat, ItemResult, Options, PATHS, PNG, Props, Unsupported, add,
    apply, batch, create, open_bytes, value,
};

const VISUALS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/word/word-visual-objects.doc");

fn picture_change(path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut set = BatchItem::new("set");
    set.path = Some(path.into());
    set.props = Some(props);
    set
}

#[test]
fn change_a_word_picture_and_restore_it_in_one_batch() {
    let file = open_bytes(VISUALS.to_vec()).unwrap();
    let parent = "/body/p[3]";
    let path = "/body/p[3]/picture[1]";
    let original = ["width", "height", "alt"].map(|key| value(&file, parent, key));
    let props = Props::from_wire([
        ("width", original[0].as_str()),
        ("height", original[1].as_str()),
        ("alt", original[2].as_str()),
    ]);
    assert!(file.set(path, props).unwrap().to_bytes().unwrap() == VISUALS);
    let changed = picture_change(
        path,
        Props::from_wire([
            ("width", "60pt"),
            ("height", "42pt"),
            ("alt", "Voilà"),
            ("crop", "60,0,10,0"),
            ("src", PNG),
        ]),
    );
    let jpeg = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/images/jpg/abstract1.jpg"
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let doc = apply(&file, std::slice::from_ref(&changed), mode);
        for (key, v) in [
            ("width", "60pt"),
            ("height", "42pt"),
            ("alt", "Voilà"),
            ("crop", "60,0,10,0"),
            ("format", "png"),
        ] {
            assert_eq!(value(&doc, parent, key), v);
        }
        let again = apply(&doc, std::slice::from_ref(&changed), mode);
        assert!(doc.to_bytes().unwrap() == again.to_bytes().unwrap());
        for edges in [
            [("cropRight", "60"), ("cropLeft", "0")],
            [("cropLeft", "0"), ("cropRight", "60")],
        ] {
            let edit = picture_change(path, Props::from_wire(edges));
            let checked = apply(&doc, &[edit], mode);
            assert_eq!(value(&checked, parent, "crop"), "0,0,60,0");
        }
        let back = picture_change(
            path,
            Props::from_wire([
                ("alt", "Original"),
                ("crop", "0"),
                ("width", "72pt"),
                ("height", "36pt"),
                ("src", jpeg),
            ]),
        );
        let staged = apply(&doc, &[back, changed.clone()], mode);
        assert_eq!(value(&staged, parent, "format"), "png");
        assert_eq!(value(&staged, parent, "crop"), "60,0,10,0");
        assert_eq!(value(&staged, parent, "alt"), "Voilà");
        assert_eq!(value(&staged, parent, "width"), "60pt");
        assert_eq!(value(&staged, parent, "height"), "42pt");
        assert_eq!(staged.query("picture").unwrap().count(), 4);
    }
}

#[test]
fn inline_picture_transfers_replay_and_release_unshared_bytes() {
    let blank = create(FileFormat::Doc).unwrap();
    let init = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"Body"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Next"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"Head"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let file = apply(&blank, &init, BatchMode::Atomic);
    let file = apply(
        &file,
        &[add(
            PATHS[0],
            Props::from_wire([("src", PNG), ("alt", "Original")]),
        )],
        BatchMode::Atomic,
    );
    let ops = batch::from_bytes(
        br#"[
        {"command":"add","parent":"/body/p[2]","from":"/body/p[1]/picture[1]"},
        {"command":"set","path":"/body/p[2]/picture[1]","props":{"alt":"Copy","cropLeft":"12"}},
        {"command":"move","path":"/body/p[1]/picture[1]","to":"/header[1]/p[1]"}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edited = apply(&file, &ops, mode);
        let restored = apply(&blank, edited.dump().unwrap().items(), mode);
        for doc in [&edited, &restored] {
            assert_eq!(value(doc, PATHS[2], "alt"), "Original");
            assert_eq!(value(doc, "/body/p[2]", "alt"), "Copy");
            assert_eq!(value(doc, "/body/p[2]", "crop"), "12,0,0,0");
        }
        let remove = batch::from_bytes(
            br#"[
            {"command":"remove","path":"/header[1]/p[1]/picture[1]"},
            {"command":"remove","path":"/body/p[2]/picture[1]"}
        ]"#,
            &batch::SourceLimits::default(),
        )
        .unwrap();
        let deleted = apply(&edited, &remove, mode);
        assert_eq!(deleted.query("picture").unwrap().count(), 0);
        assert!(
            !deleted
                .to_bytes()
                .unwrap()
                .windows(8)
                .any(|p| p == b"\x89PNG\r\n\x1a\n")
        );
    }
}

#[test]
fn floating_alt_is_independent_of_size_and_of_other_drawings() {
    let file = open_bytes(VISUALS.to_vec()).unwrap();
    let path = "/body/p[4]/picture[1]";
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let item = picture_change(path, Props::from_wire([("WiDth", "36pt"), ("alt", "New")]));
        let result = file.batch_with(&[item], &options).unwrap();
        let ItemResult::Applied(outcome) = &result.value()[0] else {
            panic!()
        };
        assert_eq!(outcome.warnings[0].property_wire(), Some("WiDth"));
        assert_eq!(value(result.file(), "/body/p[4]", "alt"), "New");
        assert_eq!(value(result.file(), "/body/p[4]", "width"), "5.08cm");
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.into());
        let removed = apply(result.file(), &[remove], mode);
        assert_eq!(removed.query("picture").unwrap().count(), 3);
        assert_eq!(value(&removed, "/body/p[3]", "format"), "jpg");
    }
}

#[test]
fn a_copy_beside_its_source_can_move_and_change_independently() {
    let file = create(FileFormat::Doc).unwrap();
    let file = apply(
        &file,
        &[add(
            PATHS[0],
            Props::from_wire([("src", PNG), ("alt", "Original")]),
        )],
        BatchMode::Atomic,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commands=batch::from_bytes(br#"[
            {"command":"add","parent":"/body/p[1]","from":"/body/p[1]/picture[1]","after":"/body/p[1]/picture[1]"},
            {"command":"set","path":"/body/p[1]/picture[2]","props":{"alt":"Copy"}},
            {"command":"move","path":"/body/p[1]/picture[2]","before":"/body/p[1]/picture[1]"}
        ]"#,&batch::SourceLimits::default()).unwrap();
        let doc = apply(&file, &commands, mode);
        assert_eq!(doc.query("picture").unwrap().count(), 2);
        assert_eq!(value(&doc, PATHS[0], "alt"), "Copy");
        let left = doc.remove("/body/p[1]/picture[1]").unwrap();
        assert_eq!(value(&left, PATHS[0], "alt"), "Original");
    }
}

#[test]
fn a_removed_picture_leaves_no_image_data_although_other_marks_name_its_place() {
    // Word stores the location of the first picture on field marks and
    // drawing anchors, too.
    let start = VISUALS
        .windows(3)
        .position(|bytes| bytes == [0xFF, 0xD8, 0xFF])
        .unwrap()
        + 2048;
    let sample = &VISUALS[start..start + 32];
    let holds = |bytes: &[u8]| bytes.windows(32).any(|part| part == sample);
    let file = open_bytes(VISUALS.to_vec()).unwrap();
    for path in ["/body/p[3]/picture[1]", "/body/p[3]"] {
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.into());
        let removed = apply(&file, &[remove], BatchMode::Atomic);
        assert!(!holds(&removed.to_bytes().unwrap()), "{path}");
    }
    let mut copy = BatchItem::new("add");
    copy.parent = Some("/body/p[2]".into());
    copy.from = Some("/body/p[3]/picture[1]".into());
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[3]/picture[1]".into());
    let kept = apply(&file, &[copy, remove], BatchMode::Atomic);
    assert!(holds(&kept.to_bytes().unwrap()));
}
