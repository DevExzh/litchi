//! Inline pictures in each editable Word story.
#![cfg(feature = "doc")]
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props,
    batch::{self, Options, Unsupported},
    create, open_bytes,
};

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
const PATHS: [&str; 4] = [
    "/body/p[1]",
    "/body/tbl[1]/tr[1]/tc[1]/p[1]",
    "/header[1]/p[1]",
    "/footnote[1]/p[1]",
];

fn add(parent: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.into());
    item.kind = Some("picture".into());
    item.props = Some(props);
    item
}

fn value(file: &File, parent: &str, key: &str) -> String {
    let path = format!("{parent}/picture[1]");
    file.get(path.as_str())
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn apply(file: &File, items: &[BatchItem<'_>], mode: BatchMode) -> File {
    let result = file.batch(items, mode).unwrap();
    for item in result.value() {
        assert!(matches!(item, ItemResult::Applied(_)), "{item:?}");
    }
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

#[test]
fn inline_pictures_replay_in_their_own_paragraphs() {
    let blank = create(FileFormat::Doc).unwrap();
    let init = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"First"}},
        {"command":"add","parent":"/body","type":"table","props":{"data":"Cell,Next"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"Head"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Note"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let doc = apply(&blank, &init, BatchMode::Atomic);
    let items = PATHS.map(|path| {
        add(
            path,
            Props::from_wire([
                ("src", PNG),
                ("alt", path),
                ("width", "72pt"),
                ("height", "36pt"),
                ("crop", "12.5,0,25,0"),
            ]),
        )
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edited = apply(&doc, &items, mode);
        let dump = edited.dump().unwrap();
        let copy = apply(&blank, dump.items(), mode);
        for file in [&edited, &copy] {
            for p in PATHS {
                assert_eq!(value(file, p, "alt"), p);
                assert_eq!(value(file, p, "width"), "2.54cm");
                assert_eq!(value(file, p, "height"), "1.27cm");
                assert_eq!(value(file, p, "crop"), "12.5,0,25,0");
            }
            assert_eq!(file.query("picture").unwrap().count(), 4);
        }
    }
}

#[test]
fn insert_into_word_files() {
    for (path, parent) in [
        ("microsoft-office/word/word-visual-objects.doc", PATHS[0]),
        ("ole/doc/commented-table.doc", PATHS[1]),
        ("ole/doc/ThreeColHead.doc", PATHS[2]),
        ("ole/doc/footnote.doc", PATHS[3]),
    ] {
        let file = open_bytes(
            std::fs::read(
                std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                    .join("../../test-data")
                    .join(path),
            )
            .unwrap(),
        )
        .unwrap();
        let original = file.query("picture").unwrap().count();
        let item = add(
            parent,
            Props::from_wire([("src", PNG), ("alt", "Test"), ("width", "1in")]),
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edited = apply(&file, std::slice::from_ref(&item), mode);
            assert_eq!(value(&edited, parent, "height"), "2.54cm", "{path}");
            assert_eq!(edited.query("picture").unwrap().count(), original + 1);
        }
    }
}

#[test]
fn conflicts_and_unsupported_keys_are_named_but_bad_dimensions_fail() {
    let doc = create(FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for (first, second) in [
            ("crop", "CropLeft"),
            ("CropLeft", "crop"),
            ("crop", "WrAP"),
            ("cropTop", "CROPTOP"),
        ] {
            let item = add(
                PATHS[0],
                Props::from_wire([("src", PNG), ("alt", "Logo"), (first, "5"), (second, "5")]),
            );
            let result = doc.batch_with(&[item], &options).unwrap();
            let ItemResult::Applied(outcome) = &result.value()[0] else {
                panic!("{second}")
            };
            assert_eq!(outcome.warnings[0].property_wire(), Some(second));
            assert_eq!(value(result.file(), PATHS[0], "alt"), "Logo");
        }
    }
    let bad = NewNode::wire("picture")
        .prop(Key::wire("src"), PNG)
        .prop(Key::wire("width"), "0pt");
    assert_eq!(
        doc.add(PATHS[0], bad).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn a_stored_rgb32_dib_replays_as_png() {
    let mut dib = vec![0; 44];
    dib[0] = 40;
    dib[4] = 1;
    dib[8] = 1;
    dib[12] = 1;
    dib[14] = 32;
    dib[42] = 255;
    let mut doc = litchi_doc::Builder::new();
    doc.insert_picture(litchi_doc::writer::Picture::new(dib).unwrap())
        .unwrap();
    let file = open_bytes(doc.build().unwrap().to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    let picture = dump
        .items()
        .iter()
        .find(|i| i.kind.as_deref() == Some("picture"))
        .unwrap();
    assert!(
        picture
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("src"))
            .unwrap()
            .as_text()
            .unwrap()
            .starts_with("data:image/png;base64,")
    );
    let replay = apply(
        &create(FileFormat::Doc).unwrap(),
        dump.items(),
        BatchMode::Atomic,
    );
    assert_eq!(value(&replay, PATHS[0], "format"), "png");
}
