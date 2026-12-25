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
    // A connector between two shapes of a group, which a dump leaves out.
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
