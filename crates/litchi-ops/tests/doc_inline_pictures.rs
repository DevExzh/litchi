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

fn monochrome_bmp(width: u32, height: u32) -> String {
    use base64::Engine as _;
    let mut dib = vec![0; 48 + (width.div_ceil(32) * 4 * height) as usize];
    dib[0] = 40;
    dib[4..8].copy_from_slice(&width.to_le_bytes());
    dib[8..12].copy_from_slice(&height.to_le_bytes());
    dib[12] = 1;
    dib[14] = 1;
    dib[44..47].fill(255);
    let mut src = String::from("data:image/bmp;base64,");
    base64::engine::general_purpose::STANDARD.encode_string(dib, &mut src);
    src
}

#[test]
fn oversized_defaults_fit_the_printable_page_in_both_directions() {
    let doc = create(FileFormat::Doc).unwrap();
    for (w, h, width, height) in [
        (2400, 1200, "15.24cm", "7.62cm"),
        (1200, 2400, "11.43cm", "22.86cm"),
    ] {
        let src = monochrome_bmp(w, h);
        let item = add(PATHS[0], Props::from_wire([("src", src)]));
        let file = apply(&doc, &[item], BatchMode::Atomic);
        assert_eq!(value(&file, PATHS[0], "width"), width);
        assert_eq!(value(&file, PATHS[0], "height"), height);
    }
    let item = add(
        PATHS[0],
        Props::from_wire([
            ("src", monochrome_bmp(2400, 1200)),
            ("width", "8in".to_owned()),
        ]),
    );
    let file = apply(&doc, &[item], BatchMode::Atomic);
    assert_eq!(value(&file, PATHS[0], "width"), "20.32cm");
    assert_eq!(value(&file, PATHS[0], "height"), "10.16cm");
}

#[test]
fn refusals_explain_picture_placement_and_values() {
    let doc = create(FileFormat::Doc).unwrap();
    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    for (key, input, hint) in [
        ("height", "1twip", "pt"),
        ("width", "wrong", "cm"),
        ("crop", "1,2", "left"),
        ("cropTop", "-1", "100"),
    ] {
        let err = doc
            .add(PATHS[0], picture().prop(Key::wire(key), input))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains(hint), "{key}: {err}");
    }
    let field = doc
        .add(
            PATHS[0],
            NewNode::wire("field").prop(Key::wire("fieldType"), "page"),
        )
        .unwrap();
    let err = field
        .file
        .add(
            PATHS[0],
            picture().at(litchi_ops::Placement::Position(litchi_core::Position::new(
                1,
            ))),
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("field"), "{err}");
}

#[test]
fn crop_uses_the_shortest_percentage_that_keeps_the_stored_edge() {
    let blank = create(FileFormat::Doc).unwrap();
    for (input, expected) in [
        ("10", "10,10,10,10"),
        ("-10,20.2,33.33,0.003", "-10,20.2,33.33,0.003"),
    ] {
        let item = add(PATHS[0], Props::from_wire([("src", PNG), ("crop", input)]));
        let file = apply(&blank, &[item], BatchMode::Atomic);
        assert_eq!(value(&file, PATHS[0], "crop"), expected);
        let copy = apply(&blank, file.dump().unwrap().items(), BatchMode::BestEffort);
        assert_eq!(value(&copy, PATHS[0], "crop"), expected);
    }
}

#[test]
fn omitted_tables_name_their_pictures_once() {
    let mut builder = litchi_doc::Builder::new();
    let table = builder.add_table(1, 2).unwrap();
    builder.add_nested_table_in_cell(table, 0, 1, 1, 1).unwrap();
    for source in [
        builder.build().unwrap().to_bytes().unwrap(),
        include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.doc").to_vec(),
    ] {
        let doc = open_bytes(source).unwrap();
        let warnings = |file: &File| {
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .filter(|w| w.message().contains("picture"))
                .map(|w| w.message().to_owned())
                .collect::<Vec<_>>()
        };
        assert!(warnings(&doc).is_empty());
        let picture = add(PATHS[1], Props::from_wire([("src", PNG)]));
        let edited = apply(&doc, &[picture.clone(), picture], BatchMode::Atomic);
        let skipped = warnings(&edited);
        assert_eq!(skipped.len(), 1);
        assert!(
            skipped[0].contains("2 inline DOC pictures") && skipped[0].contains("/body/tbl[1]"),
            "{skipped:?}"
        );
    }
}

#[test]
fn source_limit_is_independent_of_display_size() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let blank = create(FileFormat::Doc).unwrap();
    for (w, h) in [(8193u16, 60u16), (60, 8193), (8000, 6000)] {
        // A one-pixel frame on a larger GIF logical screen.
        let mut gif = STANDARD
            .decode("R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==")
            .unwrap();
        gif[6..8].copy_from_slice(&w.to_le_bytes());
        gif[8..10].copy_from_slice(&h.to_le_bytes());
        let src = format!("data:image/gif;base64,{}", STANDARD.encode(gif));
        for sized in [true, false] {
            let mut node = NewNode::wire("picture").prop(Key::wire("Src"), src.as_str());
            if sized {
                node = node.prop(Key::wire("width"), "4cm");
            }
            let err = blank.add(PATHS[0], node).unwrap_err();
            assert_eq!(err.property_wire(), Some("Src"));
            assert_eq!(err.code(), Code::LimitExceeded);
            assert!(
                err.message().contains("8192") && err.message().contains("33554432"),
                "{err}"
            );
        }
    }
}

#[test]
fn picture_defaults_fit_the_page_on_both_sides_of_the_picf_limit() {
    let doc = create(FileFormat::Doc).unwrap();
    for width in [577, 2184, 2185] {
        let src = monochrome_bmp(width, 100);
        let file = apply(
            &doc,
            &[add(PATHS[0], Props::from_wire([("src", src)]))],
            BatchMode::Atomic,
        );
        assert_eq!(value(&file, PATHS[0], "width"), "15.24cm");
    }
    let portrait = add(
        PATHS[0],
        Props::from_wire([("src", monochrome_bmp(500, 1000))]),
    );
    let file = apply(&doc, &[portrait], BatchMode::Atomic);
    assert_eq!(value(&file, PATHS[0], "height"), "22.86cm");
    assert_eq!(value(&file, PATHS[0], "width"), "11.43cm");
}

#[test]
fn cell_pictures_use_the_addressed_column_and_padding() {
    let blank = create(FileFormat::Doc).unwrap();
    let table = blank
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([
                    ("data", "A,B"),
                    ("colWidths", "2880,4320"),
                    ("padding", "180"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let second = "/body/tbl[1]/tr[1]/tc[2]/p[1]";
    let items = [PATHS[1], second]
        .map(|path| add(path, Props::from_wire([("src", monochrome_bmp(800, 400))])));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let f = apply(&table, &items, mode);
        let replay = apply(&blank, f.dump().unwrap().items(), mode);
        for file in [&f, &replay] {
            assert_eq!(value(file, PATHS[1], "width"), "126pt");
            assert_eq!(value(file, second, "width"), "198pt");
            assert_eq!(value(file, second, "height"), "99pt");
        }
    }
}

#[test]
fn comments_keep_utf16_ranges_across_inline_pictures() {
    let blank = create(FileFormat::Doc).unwrap();
    let input = format!(
        r#"[
        {{"command":"set","path":"/body/p[1]","props":{{"text":"A😀"}}}},
        {{"command":"add","parent":"/body/p[1]","type":"picture","props":{{"src":"{PNG}"}}}},
        {{"command":"add","parent":"/body/p[1]","type":"run","props":{{"text":"after"}}}},
        {{"command":"add","parent":"/body/p[1]","type":"comment","props":{{"author":"Ann","text":"image","start":3,"end":4}}}},
        {{"command":"add","parent":"/body/p[1]","type":"comment","props":{{"author":"Ben","text":"after","start":5,"end":10}}}}
    ]"#
    );
    let items = batch::from_bytes(input.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let source = apply(&blank, &items, BatchMode::Atomic);
    let dump = source.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = apply(&blank, dump.items(), mode);
        let doc = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let comments = doc.document().comments().unwrap();
        assert_eq!(comments.len(), 2);
        assert_eq!(
            (comments[0].range_start, comments[0].range_end),
            (Some(3), Some(4))
        );
        assert_eq!(
            (comments[1].range_start, comments[1].range_end),
            (Some(5), Some(10))
        );
    }
}

#[test]
fn best_effort_replay_keeps_mixed_runs_and_pictures_under_the_history_limit() {
    let blank = create(FileFormat::Doc).unwrap();
    let mut items = Vec::new();
    for i in 0..20 {
        items.push(add(PATHS[0], Props::from_wire([("src", PNG)])));
        let mut run = BatchItem::new("add");
        run.parent = Some(PATHS[0].into());
        run.kind = Some("run".into());
        run.props = Some(Props::from_wire([("text", i.to_string())]));
        items.push(run);
    }
    let source = apply(&blank, &items, BatchMode::Atomic);
    let dump = source.dump().unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(640 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let done = blank.batch_with(dump.items(), &options).unwrap();
    assert!(
        done.value()
            .iter()
            .all(|v| matches!(v, ItemResult::Applied(_)))
    );
    assert_eq!(done.file().text().unwrap(), source.text().unwrap());
    assert_eq!(done.file().query("picture").unwrap().count(), 20);
    let undo = done.patch().inverse().apply(done.file()).unwrap();
    assert!(undo.to_bytes().unwrap() == blank.to_bytes().unwrap());
}

#[test]
fn pictures_use_only_the_history_left_after_tables_and_comments() {
    let blank = create(FileFormat::Doc).unwrap();
    let picture = add(
        "/body/p[3]",
        Props::from_wire([("src", monochrome_bmp(4096, 4096))]),
    );
    for (tables, comments) in [(24, 20), (48, 0)] {
        let mut commands = vec![
            r#"{"command":"add","parent":"/body","type":"p","props":{"text":"comment"}}"#
                .to_owned(),
            r#"{"command":"add","parent":"/body","type":"p","props":{"text":"picture"}}"#
                .to_owned(),
        ];
        commands.extend((0..tables).map(|_| {
            r#"{"command":"add","parent":"/body","type":"table","props":{"data":"a,b;c,d"}}"#
                .to_owned()
        }));
        commands.extend((0..comments).map(|i|format!(
            r#"{{"command":"add","parent":"/body/p[2]","type":"comment","props":{{"author":"A","text":"C{i}","start":0,"end":2}}}}"#
        )));
        let json = format!("[{}]", commands.join(","));
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let source = apply(&blank, &items, BatchMode::Atomic);
        let expected = source.dump().unwrap();
        let edited = apply(
            &source,
            &[picture.clone(), picture.clone()],
            BatchMode::Atomic,
        );
        let dump = edited.dump().unwrap();
        let plain = dump
            .items()
            .iter()
            .filter(|i| i.kind.as_deref() != Some("picture"));
        assert!(
            plain.eq(expected.items()),
            "{tables} tables and {comments} comments"
        );
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|e| e.message().contains("picture"))
        );
        if comments != 0 {
            // In the fallback the text on the two sides rejoins. A
            // picture between them must not turn into a trailing one.
            let middle = edited
                .add(
                    "/body/p[3]",
                    NewNode::wire("run").prop(Key::wire("text"), "tail"),
                )
                .unwrap();
            let dump = middle.file.dump().unwrap();
            assert!(
                !dump
                    .items()
                    .iter()
                    .any(|i| i.kind.as_deref() == Some("picture"))
            );
            assert!(
                dump.warnings()
                    .iter()
                    .any(|e| e.message().contains("2 inline DOC pictures")
                        && e.message().contains("/body/p[3]"))
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let file = apply(&blank, dump.items(), mode);
            assert_eq!(file.query("picture").unwrap().count(), 2);
            assert_eq!(file.query("table").unwrap().count(), tables);
            assert_eq!(file.query("comment").unwrap().count(), comments);
        }
    }
}

#[test]
fn omitted_pictures_do_not_change_the_next_runs_formatting() {
    use litchi_doc::CharacterFormatting as Style;
    let mut doc = litchi_doc::Builder::new();
    doc.add_paragraph("").unwrap();
    let mut runs = vec![(
        "before".into(),
        Style {
            bold: Some(true),
            color: Some((17, 136, 170)),
            font_size: Some(36),
            ..Default::default()
        },
    )];
    // Each subsequent run would retain the large bitmap in its history.
    for i in 0..90 {
        runs.push((
            format!("after{i}"),
            Style {
                italic: Some(i % 2 == 0),
                font_name: Some("Times New Roman".into()),
                font_size: Some(26),
                ..Default::default()
            },
        ));
    }
    doc.add_paragraph_runs(runs, Default::default()).unwrap();
    let file = open_bytes(doc.build().unwrap().to_bytes().unwrap()).unwrap();
    let mut first = add(
        "/body/p[2]",
        Props::from_wire([("src", monochrome_bmp(4096, 4096))]),
    );
    first.index = Some(1);
    let mut second = add("/body/p[2]", Props::from_wire([("src", PNG)]));
    second.index = Some(2);
    let file = apply(&file, &[first, second], BatchMode::Atomic);
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
    assert!(dump.warnings().iter().any(
        |w| w.message().contains("2 inline DOC pictures") && w.message().contains("/body/p[2]")
    ));
    let blank = create(FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = apply(&blank, dump.items(), mode);
        let run = copy.get("/body/p[2]/r[2]").unwrap();
        assert_eq!(run.view().text().unwrap().as_deref(), Some("after0"));
        let prop = |key: &str| {
            run.view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .map(|p| p.to_string())
        };
        assert_eq!(prop("bold").as_deref(), Some("false"));
        assert_eq!(prop("color"), None);
        assert_eq!(prop("size").as_deref(), Some("13pt"));
        assert_eq!(prop("font").as_deref(), Some("Times New Roman"));
        assert_eq!(prop("italic").as_deref(), Some("true"));
    }
}

#[test]
fn oversized_payloads_name_their_parent_in_the_warning() {
    let picture = add(
        PATHS[0],
        Props::from_wire([("src", monochrome_bmp(8192, 4096))]),
    );
    let doc = apply(
        &create(FileFormat::Doc).unwrap(),
        &[picture],
        BatchMode::Atomic,
    );
    let dump = doc.dump().unwrap();
    let warning = dump
        .warnings()
        .iter()
        .find(|w| w.message().contains("1 inline DOC picture"))
        .unwrap();
    assert!(warning.message().contains(PATHS[0]));
}

#[test]
fn invalid_bitmap_layout_explains_palette_and_row_requirements() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let file = create(FileFormat::Doc).unwrap();
    for compressed in [false, true] {
        let mut bmp = vec![0; 14 + 40 + 5 * 4 + 4];
        bmp[..2].copy_from_slice(b"BM");
        bmp[2] = bmp.len() as u8;
        bmp[10] = 74;
        bmp[14] = 40;
        bmp[18] = 1;
        bmp[22] = 1;
        bmp[26] = 1;
        bmp[28] = 8;
        if compressed {
            bmp[22..26].copy_from_slice(&(-1i32).to_le_bytes());
            bmp[30] = 1;
            bmp[34] = 4;
            bmp[46] = 5;
            bmp[74..].copy_from_slice(&[1, 0, 0, 1]);
        }
        let src = format!("data:image/bmp;base64,{}", STANDARD.encode(bmp));
        let node = NewNode::wire("picture").prop(Key::wire("Src"), src);
        let err = file.add(PATHS[0], node).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("Src"));
        assert!(
            err.message()
                .contains(if compressed { "bottom-up" } else { "palette" }),
            "{err}"
        );
    }
}

#[test]
fn text_after_a_leading_picture_keeps_its_font_on_replay() {
    use litchi_doc::CharacterFormatting as Style;
    let run = |text: &str, font: &str| {
        let style = Style {
            font_name: Some(font.into()),
            ..Default::default()
        };
        (text.to_owned(), style)
    };
    let mut doc = litchi_doc::Builder::new();
    doc.add_paragraph_runs(vec![run("first", "Georgia")], Default::default())
        .unwrap();
    let file = open_bytes(doc.build().unwrap().to_bytes().unwrap()).unwrap();
    let mut picture = add("/body/p[1]", Props::from_wire([("src", PNG)]));
    picture.index = Some(0);
    let file = apply(&file, &[picture], BatchMode::Atomic);
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replayed = apply(&blank, dump.items(), mode);
        let run = replayed.get("/body/p[1]/r[2]").unwrap();
        assert_eq!(run.view().text().unwrap().as_deref(), Some("first"));
        assert_eq!(
            run.view()
                .format()
                .unwrap()
                .find(|p| p.key() == "font")
                .unwrap()
                .to_string(),
            "Georgia"
        );
    }
}

#[test]
fn copied_pictures_replay_as_often_as_they_stand_in_the_text() {
    let blank = create(FileFormat::Doc).unwrap();
    let mut plan = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"First"}},
        {"command":"add","parent":"/body","type":"table","props":{"data":"Cell,Next;Low,End"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Last"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    plan.push(add("/body/p[1]", Props::from_wire([("src", PNG)])));
    // Replay converts this bitmap to PNG.
    plan.push(add(
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        Props::from_wire([("src", monochrome_bmp(64, 64))]),
    ));
    let doc = apply(&blank, &plan, BatchMode::Atomic);
    let copies = batch::from_bytes(
        br#"[
        {"command":"add","parent":"/body/tbl[1]","from":"/body/tbl[1]/tr[1]"},
        {"command":"add","parent":"/body","from":"/body/tbl[1]"},
        {"command":"add","parent":"/body","from":"/body/p[1]"}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let doc = apply(&doc, &copies, BatchMode::Atomic);
    let places = |file: &File| {
        file.query("picture")
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect::<Vec<_>>()
    };
    let expected = places(&doc);
    assert_eq!(expected.len(), 6);
    let dump = doc.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("picture")),
        "{:?}",
        dump.warnings()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        assert_eq!(places(&apply(&blank, dump.items(), mode)), expected);
    }
}

#[path = "doc_inline_pictures/edit.rs"]
mod edit;
