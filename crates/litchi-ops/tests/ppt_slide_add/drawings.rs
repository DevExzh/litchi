//! Dumps keep the shapes and connectors of a slide in their stacking order.

use super::fixture;
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Props};
use std::collections::BTreeMap;

fn add(parent: &str, kind: &'static str, props: &[(&'static str, &str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.to_owned().into());
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire(
        props.iter().map(|&(key, value)| (key, value.to_owned())),
    ));
    item
}

fn built(items: &[BatchItem<'static>]) -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .batch(items, BatchMode::Atomic)
        .unwrap_or_else(|error| panic!("{:?}: {error}", error.item()))
        .into_file()
}

/// The format of every drawing on every slide. Identifiers differ.
fn drawings(file: &File) -> Vec<(String, BTreeMap<String, String>)> {
    let mut found = Vec::new();
    for kind in ["shape", "connector"] {
        for node in file.query(kind).unwrap() {
            let node = node.unwrap();
            let format = node.view().format().unwrap();
            let format = format
                .filter(|p| !matches!(p.key(), "id" | "startShape" | "endShape"))
                .map(|p| (p.key().to_owned(), p.to_string()))
                .collect();
            found.push((node.positional_path().to_string(), format));
        }
    }
    found.sort();
    found
}

fn replayed(file: &File) -> File {
    let dump = file.dump().unwrap();
    let copy = built(dump.items());
    assert_eq!(copy.dump().unwrap().items(), dump.items());
    copy
}

fn box_at<'a>(name: &'a str, x: &'a str, y: &'a str) -> Vec<(&'static str, &'a str)> {
    vec![
        ("name", name),
        ("x", x),
        ("y", y),
        ("width", "90pt"),
        ("height", "40pt"),
    ]
}

#[test]
fn shapes_and_connectors_replay_with_their_ends_and_order() {
    let mut round = box_at("Round", "30pt", "200pt");
    round.extend([
        ("geometry", "ellipse"),
        ("fill", "#336699"),
        ("line", "#FF0000"),
        ("lineWidth", "3pt"),
        ("rotation", "30"),
        ("text", "One\nTwo"),
        ("bold", "true"),
        ("size", "20"),
        ("align", "center"),
    ]);
    let mut plain = box_at("Plain", "400pt", "300pt");
    plain.push(("fill", "none"));
    let items = [
        add("/", "slide", &[("title", "Head"), ("text", "Body")]),
        add("/", "slide", &[("layout", "Two Content")]),
        add("/", "slide", &[]),
        add("/slide[1]", "shape", &round),
        add("/slide[1]", "textbox", &plain),
        add(
            "/slide[1]",
            "connector",
            &[
                ("from", "/slide[1]/shape[3]"),
                ("to", "/slide[1]/shape[4]"),
                ("shape", "elbow"),
                ("tailEnd", "triangle"),
                ("color", "#008000"),
                ("name", "Link"),
                // Behind both shapes, in front of the body.
                ("zorder", "3"),
            ],
        ),
        add(
            "/slide[1]",
            "connector",
            &[
                ("from", "/slide[1]/shape[4]"),
                ("to", "/slide[1]/shape[1]"),
                ("fromSide", "top"),
            ],
        ),
        add("/slide[2]", "shape", &round),
        add(
            "/slide[3]",
            "connector",
            &[
                ("x", "300pt"),
                ("y", "20pt"),
                ("width", "50pt"),
                ("height", "60pt"),
                ("flipV", "true"),
                ("shape", "curve"),
            ],
        ),
    ];
    let source = built(&items);
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let copy = replayed(&source);
    assert_eq!(drawings(&copy), drawings(&source));
    // The ends are attached: they follow a shape.
    let mut item = BatchItem::new("set");
    item.path = Some("/slide[1]/shape[4]".into());
    item.props = Some(Props::from_wire([("y", "350pt")]));
    let moved = [&source, &copy].map(|file| file.apply(&item).unwrap().into_file());
    assert_eq!(drawings(&moved[1]), drawings(&moved[0]));
    assert_ne!(drawings(&moved[0]), drawings(&source));
}

#[test]
fn a_group_of_shapes_names_each_path_and_the_item_that_fails() {
    let mut shape = box_at("Box", "10pt", "10pt");
    shape.extend([("text", "A\nB"), ("bold", "true"), ("align", "center")]);
    let mut below = shape.clone();
    below.push(("zorder", "1"));
    let mut items = vec![
        add("/", "slide", &[]),
        add("/", "slide", &[]),
        add("/slide[1]", "shape", &shape),
        add("/slide[2]", "shape", &shape),
        add("/slide[1]", "shape", &below),
        add("/slide[1]", "connector", &[("width", "50pt")]),
        add("/slide[1]", "shape", &shape),
    ];
    let file = litchi_ops::create(FileFormat::Ppt).unwrap();
    let done = file.batch(&items, BatchMode::Atomic).unwrap();
    let paths: Vec<_> = done
        .value()
        .iter()
        .map(|result| match result {
            ItemResult::Applied(applied) => applied.path.as_ref().unwrap().to_string(),
            other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(
        paths[2..],
        [
            "/slide[1]/shape[1]",
            "/slide[2]/shape[1]",
            "/slide[1]/shape[1]",
            "/slide[1]/connector[1]",
            "/slide[1]/shape[3]",
        ]
    );
    // The same drawings as one at a time.
    let single = items.iter().fold(file.clone(), |file, item| {
        file.apply(item).unwrap().into_file()
    });
    assert_eq!(drawings(done.file()), drawings(&single));
    assert_eq!(
        done.file().dump().unwrap().items(),
        single.dump().unwrap().items()
    );
    let undone = done.patch().inverse().apply(done.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    items[4] = add("/slide[1]", "shape", &[("fill", "garbage")]);
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(4));
    let done = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(done.file().query("shape").unwrap().count(), 3);
}

#[test]
fn connections_to_drawings_that_a_dump_leaves_out_give_a_warning() {
    // A slide connector names the members before the replay groups them.
    let file = litchi_ops::open_bytes(fixture(
        "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
    ))
    .unwrap();
    let link = add(
        "/slide[5]",
        "connector",
        &[
            ("from", "/slide[5]/group[1]/shape[1]"),
            ("to", "/slide[5]/group[1]/shape[2]"),
        ],
    );
    let file = file.apply(&link).unwrap().into_file();
    let copy = built(file.dump().unwrap().items());
    let value = |path: &str, key: &str| {
        copy.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .unwrap()
            .to_string()
    };
    for (key, path) in [
        ("startShape", "/slide[5]/group[1]/shape[1]"),
        ("endShape", "/slide[5]/group[1]/shape[2]"),
    ] {
        assert_eq!(value("/slide[5]/connector[1]", key), value(path, "id"));
    }
    // A rotated group is still omitted. Its external connector keeps
    // its position and the missing attachments must be reported.
    let file = file
        .set("/slide[5]/group[1]", Props::from_wire([("rotation", "90")]))
        .unwrap();
    let dump = file.dump().unwrap();
    let warned = dump.warnings().iter().any(|warning| {
        warning.code() == Code::UnsupportedElement && warning.message().contains("connections")
    });
    assert!(warned, "{:?}", dump.warnings());
    let copy = built(dump.items());
    let frame = |file: &File| {
        let node = file.get("/slide[5]/connector[1]").unwrap();
        let format = node.view().format().unwrap();
        format
            .filter(|p| matches!(p.key(), "x" | "y" | "width" | "height" | "startShape"))
            .map(|p| p.to_string())
            .collect::<Vec<_>>()
    };
    assert_eq!(frame(&copy)[..], frame(&file)[1..]);
}

#[test]
fn many_shapes_stay_within_the_replay_limits() {
    let mut items = vec![add("/", "slide", &[]); 12];
    for slide in 1..=12 {
        for n in 0..25 {
            let (x, y) = (format!("{}pt", 10 * n), format!("{}pt", 15 * n));
            let mut shape = box_at("Box", &x, &y);
            shape.push(("text", "Some text"));
            items.push(add(&format!("/slide[{slide}]"), "shape", &shape));
        }
    }
    let source = built(&items);
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    assert_eq!(drawings(&replayed(&source)), drawings(&source));
}

/// Shapes and connectors of many slides share native edits. The result is
/// that of the commands one by one, also where a connector joins shapes of
/// the same edit, a shape goes behind others, or a command fails.
#[test]
fn mixed_additions_on_many_slides_equal_single_commands() {
    let slides = built(&[(); 5].map(|()| add("/", "slide", &[])));
    let mut items = Vec::new();
    for round in 0..5 {
        for slide in 1..=5 {
            let parent = format!("/slide[{slide}]");
            let ends = |n: usize| [n, n + 1].map(|n| format!("{parent}/shape[{n}]"));
            let x = format!("{}pt", 20 + 90 * round);
            let mut back = box_at("Back", &x, "300pt");
            back.push(("zorder", "1"));
            let mut typeface = box_at("Font", &x, "200pt");
            typeface.push(("text", "T"));
            if round == 2 {
                typeface.push(("font", "Arial"));
            }
            items.push(add(&parent, "shape", &box_at("First", &x, "10pt")));
            items.push(add(&parent, "textbox", &typeface));
            let [from, to] = ends(3 * round + 1);
            items.push(add(&parent, "connector", &[("from", &from), ("to", &to)]));
            items.push(add(&parent, "shape", &back));
            let [from, to] = ends(3 * round + 2);
            let turned = [("from", &*from), ("to", &*to), ("rotation", "90")];
            items.push(add(&parent, "connection", &turned));
            // No such shape yet.
            let [from, to] = ends(3 * round + 3);
            items.push(add(&parent, "connector", &[("from", &from), ("to", &to)]));
        }
    }
    let grouped = slides.batch(&items, BatchMode::BestEffort).unwrap();
    let mut single = slides;
    for (index, (item, result)) in items.iter().zip(grouped.value()).enumerate() {
        match (single.apply(item), result) {
            (Ok(done), ItemResult::Applied(applied)) => {
                assert_eq!(done.value().path, applied.path, "{index}");
                single = done.into_file();
            },
            (Err(expected), ItemResult::Failed(error)) => {
                assert_eq!(error.item(), Some(index));
                assert_eq!(error.code(), expected.code(), "{index}");
                assert_eq!(index % 6, 5, "{index} {error}");
            },
            (one, other) => panic!("{index}: {one:?} {other:?}"),
        }
    }
    let grouped = grouped.into_file();
    assert_eq!(drawings(&grouped), drawings(&single));
    assert_eq!(
        grouped.dump().unwrap().items(),
        single.dump().unwrap().items()
    );
}

/// A group keeps a value that equals the default of a new presentation but
/// not the one of the file.
#[test]
fn a_group_of_shapes_uses_the_defaults_and_fonts_of_the_file() {
    let file = litchi_ops::open_bytes(fixture("poi/test-data/slideshow/45543.ppt")).unwrap();
    let items: Vec<_> = [
        ("size", "18"),
        ("color", "#000000"),
        ("color", "#FFFFFF"),
        ("font", "Arial"),
        ("font", "Times New Roman"),
        ("font", "Wingdings"),
        ("align", "left"),
        ("fill", "#FFFFFF"),
        ("line", "#000000"),
    ]
    .map(|value| {
        let mut shape = box_at("Box", "10pt", "10pt");
        shape.extend([("text", "A"), value]);
        add("/slide[1]", "shape", &shape)
    })
    .into();
    let grouped = file.batch(&items, BatchMode::Atomic).unwrap().into_file();
    let single = items
        .iter()
        .fold(file, |file, item| file.apply(item).unwrap().into_file());
    assert_eq!(drawings(&grouped), drawings(&single));
    let last = drawings(&grouped);
    assert!(
        last.iter()
            .any(|(_, format)| format.get("font").is_some_and(|v| v == "Arial"))
    );
}

#[test]
fn hyperlink_arguments_stay_with_the_inserted_drawing() {
    let mut link = box_at("Linked", "0cm", "1cm");
    link.extend([("tooltip", "Click here"), ("link", "https://example.org/")]);
    for _ in 0..2 {
        link.reverse();
        let file = built(&[
            add("/", "slide", &[]),
            add("/slide[1]", "shape", &link),
            add("/slide[1]", "shape", &box_at("Next", "3cm", "2cm")),
        ]);
        let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        let items = drawings(&reopened);
        assert_eq!(items[0].1["tooltip"], "Click here");
        assert_eq!(items[0].1["link"], "https://example.org/");
        assert!(!items[1].1.contains_key("link"));
        assert_eq!(drawings(&replayed(&file)), items);
        let props = Props::from_wire([("link", "https://example.org/"), ("tooltip", "Click here")]);
        assert!(
            file.set("/slide[1]/shape[1]", props)
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
}
