//! Text effects after whole-body and single-paragraph edits, and with
//! warnings for unsupported properties.
use super::{
    TEXT, open, props, set, text,
    timing::{BODY, ranges},
};
use litchi_ops::{
    BatchItem, Code, File, Key, NewNode, Placement, Props,
    batch::{BatchMode, ItemResult, Options, Unsupported},
};

fn body(file: &File) -> Vec<String> {
    text(file, BODY).split('\r').map(str::to_owned).collect()
}

fn paragraph(i: usize) -> String {
    format!("{BODY}/paragraph[{}]", i + 1)
}

/// Every effect is on exactly one whole paragraph.
fn check_places(file: &File) {
    let mut spans = Vec::new();
    let mut at = 0;
    for part in body(file) {
        let end = at + part.encode_utf16().count() as u32 + 1;
        spans.push((at, end));
        at = end;
    }
    for range in ranges(file) {
        assert!(spans.contains(&range), "{range:?} {spans:?}");
    }
}

#[test]
fn a_split_paragraph_leaves_its_effect_on_the_first_part() {
    let split = set(
        &open(TEXT),
        &paragraph(1),
        &["text=One\nTwo", "align=center"],
    );
    assert_eq!(ranges(&split), [(0, 21), (21, 25), (29, 47)]);
}

#[test]
fn body_and_paragraph_edits_give_the_same_targets() {
    let source = open(TEXT);
    let mut seed = 0x2545_f491_4f6c_dd1d_u64;
    let mut below = |n: usize| {
        seed ^= seed << 13;
        seed ^= seed >> 7;
        seed ^= seed << 17;
        (seed % n as u64) as usize
    };
    let mut refused = 0;
    for _ in 0..12 {
        let mut file = source.clone();
        for step in 0..6 {
            let parts = body(&file);
            let at = below(parts.len());
            let word = match below(3) {
                0 => parts[below(parts.len())].clone(),
                1 => "repeated".to_owned(),
                _ => format!("text {step}"),
            };
            let mut new = parts.clone();
            let edited = match below(5) {
                0 | 1 => {
                    new.insert(at, word.clone());
                    file.add(
                        BODY,
                        NewNode::wire("paragraph")
                            .prop(Key::wire("text"), word)
                            .at(Placement::Position(litchi_core::Position::new(at))),
                    )
                    .map(|added| added.file)
                },
                2 => {
                    new[at] = word.clone();
                    file.set(&paragraph(at), Props::from_wire([("text", word)]))
                },
                3 => {
                    new.splice(at..=at, [word.clone(), "tail".to_owned()]);
                    file.set(
                        &paragraph(at),
                        Props::from_wire([("text", format!("{word}\ntail"))]),
                    )
                },
                // A PPT paragraph is removed through the text of its shape.
                _ if parts.len() > 1 => {
                    new.remove(at);
                    let text = new.join("\r");
                    match file.set(BODY, Props::from_wire([("text", text)])) {
                        Ok(next) => file = next,
                        Err(error) => {
                            assert_eq!(error.code(), Code::UnsupportedProperty);
                            refused += 1;
                        },
                    }
                    check_places(&file);
                    continue;
                },
                _ => continue,
            };
            let whole = file.set(BODY, Props::from_wire([("text", new.join("\r"))]));
            let (edited, whole) = (edited.unwrap(), whole.unwrap());
            assert_eq!(body(&edited), new);
            assert_eq!(ranges(&edited), ranges(&whole), "{parts:?} {new:?}");
            check_places(&edited);
            file = edited;
        }
    }
    assert!(refused > 0);
}

#[test]
fn moved_paragraphs_keep_their_effects_beside_repeated_ones() {
    let source = open(TEXT);
    let extended = source
        .add(
            BODY,
            NewNode::wire("paragraph").prop(Key::wire("text"), "X\nX"),
        )
        .unwrap()
        .file;
    let moved = set(
        &extended,
        BODY,
        &["text=Third bullet: tea\rFirst bullet: apples\rSecond bullet: pears\rX\rX"],
    );
    assert_eq!(ranges(&moved), [(18, 39), (39, 60), (0, 18)]);
    let mixed = set(
        &source,
        BODY,
        &["text=First bullet: apples\rX\rSecond bullet: pears\rThird bullet: tea\rY"],
    );
    assert_eq!(ranges(&mixed), [(0, 21), (23, 44), (44, 62)]);
    let restored = set(
        &mixed,
        BODY,
        &["text=First bullet: apples\rSecond bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&restored), ranges(&source));
}

fn item(path: &str, fields: [(&'static str, &'static str); 2]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire(fields));
    item
}

#[test]
fn only_the_text_that_would_lose_an_effect_is_skipped() {
    const LOST: &str = "Second bullet: pears\rThird bullet: tea";
    const TITLE: &str = "/slide[2]/shape[1]";
    let source = open(TEXT);
    let original = text(&source, BODY);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, geometry) in [("TeXT", "x"), ("text", "width"), ("TeXT", "width")] {
        let expected = props(&set(&source, BODY, &[&format!("{geometry}=1cm")]), BODY);
        let mut fields = [(key, LOST), (geometry, "1cm")];
        for _ in 0..2 {
            fields.reverse();
            let item = item(BODY, fields);
            let error = source.apply(&item).unwrap_err();
            assert_eq!(error.property_wire(), Some(key));
            let one = source.apply_with(&item, &warn).unwrap();
            assert_eq!(one.value().warnings.len(), 1);
            assert_eq!(one.value().warnings[0].property_wire(), Some(key));
            assert_eq!(props(one.file(), BODY), expected);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = source.batch_with([&item], &warn.mode(mode)).unwrap();
                assert_eq!(text(batch.file(), BODY), original);
                assert!(batch.file().to_bytes().unwrap() == one.file().to_bytes().unwrap());
            }
        }
    }
    let moved = props(&set(&source, BODY, &["x=1cm"]), BODY);
    // The commands before and after it are kept.
    let items = [
        item(TITLE, [("text", "New title"), ("y", "1cm")]),
        item(BODY, [("TeXT", LOST), ("x", "1cm")]),
        item("/slide[3]/shape[1]", [("text", "Last"), ("x", "2cm")]),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = source.batch_with(&items, &warn.mode(mode)).unwrap();
        assert_eq!(text(batch.file(), TITLE), "New title");
        assert_eq!(text(batch.file(), BODY), original);
        assert_eq!(props(batch.file(), BODY), moved);
        assert_eq!(text(batch.file(), "/slide[3]/shape[1]"), "Last");
        let mut warnings = Vec::new();
        for result in batch.value() {
            let ItemResult::Applied(applied) = result else {
                panic!("not applied");
            };
            warnings.extend(applied.warnings.iter());
        }
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].item(), Some(1));
        assert_eq!(warnings[0].property_wire(), Some("TeXT"));
    }
    let error = source.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.item(), error.property_wire()),
        (Some(1), Some("TeXT"))
    );
}

#[test]
fn a_text_follows_the_earlier_text_of_the_same_batch() {
    let source = open(TEXT);
    // Against the opened file the second text would lose the first effect.
    let items = [
        item(BODY, [("text", "New"), ("x", "1cm")]),
        item(
            BODY,
            [
                ("text", "Second bullet: pears\rThird bullet: tea"),
                ("x", "2cm"),
            ],
        ),
    ];
    let batch = source.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(ranges(batch.file()), [(0, 21); 3]);
    assert_eq!(props(batch.file(), BODY)["x"], "56.75pt");
}

#[test]
fn preflight_uses_the_native_placeholder_with_its_blank_lines_and_tabs() {
    let source = open("poi/test-data/slideshow/45543.ppt");
    for slide in [1, 11] {
        let path = format!("/slide[{slide}]/shape[2]");
        for fields in [
            [("TeXt", "Filled"), ("x", "2cm")],
            [("x", "2cm"), ("TeXt", "Filled")],
        ] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let opts = Options::new().unsupported(Unsupported::Warn).mode(mode);
                let result = source.batch_with([item(&path, fields)], &opts).unwrap();
                assert_eq!(text(result.file(), &path), "Filled");
                let ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("expected the text edit");
                };
                assert!(applied.warnings.is_empty());
            }
        }
    }
}

#[test]
fn a_repeated_animated_text_includes_its_outer_whitespace() {
    for value in ["Filled ", "  Filled", "\r\r\t\t\t", "😀\t "] {
        let mut edit = BatchItem::new("set");
        edit.path = Some(BODY.into());
        edit.props = Some(Props::from_wire([("text", value)]));
        let first = open(TEXT).batch([&edit], BatchMode::Atomic).unwrap();
        let again = first.file().batch([&edit], BatchMode::Atomic).unwrap();
        assert!(again.file().to_bytes().unwrap() == first.file().to_bytes().unwrap());
    }
}

#[test]
fn assigning_the_display_text_preserves_hidden_paragraphs_even_in_a_compound_edit() {
    let placeholders = open("poi/test-data/slideshow/45543.ppt");
    for (source, path) in [
        (placeholders.clone(), "/slide[1]/shape[2]"),
        (placeholders, "/slide[11]/shape[2]"),
        (set(&open(TEXT), BODY, &["text=Filled  "]), BODY),
        (set(&open(TEXT), BODY, &["text=\rFirst\rLast\t"]), BODY),
    ] {
        let shown = text(&source, path);
        let name = props(&source, path)["name"].clone();
        let change = |fields: &[(&str, &str)]| {
            let mut request = BatchItem::new("set");
            request.path = Some(path.into());
            request.props = Some(Props::from_wire(fields.iter().copied()));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let expected = if fields.iter().any(|(k, _)| *k == "x") {
                    set(&source, path, &["x=2cm"])
                } else {
                    source.clone()
                };
                let result = source.batch([&request], mode).unwrap();
                assert!(
                    result.file().to_bytes().unwrap() == expected.to_bytes().unwrap(),
                    "{path} {fields:?}"
                );
                assert!(
                    result
                        .patch()
                        .inverse()
                        .apply(result.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == source.to_bytes().unwrap()
                );
            }
        };
        change(&[("text", &shown)]);
        for other in [("name", name.as_str()), ("x", "2cm")] {
            change(&[("TeXt", &shown), other]);
            change(&[other, ("TeXt", &shown)]);
        }
    }
}
