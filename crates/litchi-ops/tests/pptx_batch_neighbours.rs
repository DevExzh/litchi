//! An atomic PPTX batch keeps an edit of an effect, a picture fill or the
//! playback of a clip whatever kind of edit comes before or after it.
#![cfg(feature = "pptx")]

use litchi_ops::{
    BatchItem, BatchMode, Code, File, NewNode, OpenOptions, Props, SourceMode, create,
};

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const MP4: &str = "data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t";
const SHAPE: &str = "/slide[1]/shape[@name=Box]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";

type Pairs = &'static [(&'static str, &'static str)];

/// The command, its target or parent, the type of an added element and the
/// properties.
type Edit = (&'static str, &'static str, &'static str, Pairs);

/// One edit of each kind this file is about.
const EFFECTS: [Edit; 14] = [
    (
        "set",
        "BOX",
        "",
        &[("bevel", "circle-5"), ("lighting", "soft")],
    ),
    ("set", "BOX", "", &[("textWarp", "wave1")]),
    ("set", "BOX", "", &[("textFill", "FF0000-0000FF-45")]),
    ("set", "BOX", "", &[("textOutline", "1pt:FF0000")]),
    ("set", "BOX", "", &[("image", PNG)]),
    ("set", "BOX", "", &[("image", PNG), ("srcRect", "9,0,0,0")]),
    ("set", "BOX/paragraph[1]", "", &[("superscript", "true")]),
    (
        "set",
        "BOX/paragraph[1]/run[1]",
        "",
        &[("subscript", "true")],
    ),
    ("set", CELL, "", &[("fill", "FF0000"), ("opacity", "0.5")]),
    ("set", CELL, "", &[("bevel", "circle-5")]),
    ("set", CELL, "", &[("image", PNG)]),
    (
        "set",
        "/slide[1]/picture[1]",
        "",
        &[("shadow", "000000-4"), ("glow", "FF0000-5")],
    ),
    (
        "set",
        "/slide[1]/video[1]",
        "",
        &[("volume", "30"), ("autoPlay", "true"), ("trimEnd", "1s")],
    ),
    (
        "set",
        "/slide[1]/notes",
        "",
        &[("direction", "rtl"), ("lang", "ar-SA")],
    ),
];

/// One edit of every other kind.
const OTHERS: [Edit; 40] = [
    ("set", "BOX", "", &[("text", "new words")]),
    ("set", "BOX", "", &[("text", "two\nlines")]),
    ("set", "BOX", "", &[("x", "3cm"), ("width", "5cm")]),
    ("set", "BOX", "", &[("rotation", "30")]),
    ("set", "BOX", "", &[("name", "Other")]),
    ("set", "BOX", "", &[("alt", "described")]),
    ("set", "BOX", "", &[("zorder", "back")]),
    ("set", "BOX", "", &[("link", "https://example.org/")]),
    ("set", "BOX", "", &[("bold", "true"), ("size", "30")]),
    ("set", "BOX", "", &[("fill", "00FF00")]),
    ("set", "BOX", "", &[("gradient", "FF0000-00FF00")]),
    ("set", "BOX", "", &[("shadow", "000000-6-45-4-50")]),
    ("set", "BOX", "", &[("line", "FF0000:2pt")]),
    ("set", "BOX", "", &[("geometry", "ellipse")]),
    ("set", "BOX/paragraph[1]", "", &[("align", "center")]),
    ("set", "BOX/paragraph[1]", "", &[("list", "bullet")]),
    ("set", "BOX/paragraph[1]/run[1]", "", &[("italic", "true")]),
    ("set", CELL, "", &[("text", "cell")]),
    ("set", CELL, "", &[("valign", "middle")]),
    ("set", CELL, "", &[("border.left", "1pt solid FF0000")]),
    ("set", "/slide[1]/table[1]", "", &[("firstRow", "true")]),
    ("set", "/slide[1]/picture[1]", "", &[("width", "4cm")]),
    ("set", "/slide[1]/video[1]", "", &[("name", "Clip")]),
    ("set", "/slide[1]", "", &[("background", "FFEECC")]),
    ("set", "/slide[1]", "", &[("transition", "fade")]),
    ("set", "/slide[1]", "", &[("notes", "other notes")]),
    ("set", "/", "", &[("title", "A title")]),
    (
        "add",
        "/slide[1]",
        "shape",
        &[("text", "more"), ("width", "2cm"), ("height", "1cm")],
    ),
    ("add", "/slide[1]", "picture", &[("src", PNG)]),
    ("add", "/slide[1]", "table", &[("rows", "1"), ("cols", "1")]),
    ("add", "/slide[1]", "connector", &[]),
    (
        "add",
        "/slide[1]",
        "video",
        &[("src", MP4), ("poster", PNG)],
    ),
    (
        "add",
        "/slide[1]",
        "comment",
        &[("text", "remark"), ("author", "A")],
    ),
    (
        "add",
        "/slide[1]",
        "chart",
        &[("chartType", "column"), ("data", "S:1,2")],
    ),
    ("add", "BOX", "animation", &[("effect", "fade")]),
    ("add", "BOX", "paragraph", &[("text", "after")]),
    ("add", "/slide[1]/table[1]", "row", &[]),
    ("add", "/", "slide", &[]),
    ("remove", "/slide[2]", "", &[]),
    ("remove", "/slide[1]/connector[1]", "", &[]),
];

fn deck() -> File {
    let mut file = create(litchi_core::FileFormat::Pptx).unwrap();
    while file.query("slide").unwrap().count() < 2 {
        file = file.add("/", NewNode::wire("slide")).unwrap().file;
    }
    let parts: [(&'static str, Pairs); 6] = [
        (
            "shape",
            &[
                ("name", "Box"),
                ("text", "words"),
                ("width", "4cm"),
                ("height", "2cm"),
            ],
        ),
        ("table", &[("rows", "2"), ("cols", "2")]),
        ("picture", &[("src", PNG)]),
        ("video", &[("src", MP4), ("poster", PNG)]),
        ("connector", &[]),
        ("notes", &[("text", "spoken")]),
    ];
    for (kind, props) in parts {
        let mut node = NewNode::wire(kind);
        for (key, value) in props {
            node = node.prop(litchi_ops::Key::wire(*key), *value);
        }
        file = file.add("/slide[1]", node).unwrap().file;
    }
    file
}

fn item(edit: &Edit, shape: &str) -> BatchItem<'static> {
    let (command, path, kind, props) = *edit;
    let mut item = BatchItem::new(command);
    let path = path.replace("BOX", shape).into();
    if command == "add" {
        item.parent = Some(path);
        item.kind = Some(kind.into());
    } else {
        item.path = Some(path);
    }
    if command != "remove" {
        item.props = Some(Props::from_wire(props.iter().copied()));
    }
    item
}

fn apply(file: &File, edit: &Edit, shape: &str) -> litchi_ops::Result<File> {
    let commit = file.batch([&item(edit, shape)], BatchMode::Atomic)?;
    Ok(commit.file().clone())
}

/// `first` and `then` in one batch write what they write one after the other,
/// `alone` being the file after `first`.
fn check(file: &File, alone: &File, [first, then]: [&Edit; 2], shape: &str) {
    let what = [first, then].map(|edit| (edit.1, edit.2, edit.3.first().map(|p| p.0)));
    let items = [item(first, shape), item(then, shape)];
    let batch = match file.batch(&items, BatchMode::Atomic) {
        Ok(batch) => batch,
        // Slides that come or go beside some formats refuse the batch as a
        // whole: nothing is lost silently.
        Err(e) => {
            let slides = [first, then]
                .iter()
                .any(|edit| edit.0 != "set" && matches!(edit.1, "/" | "/slide[2]"));
            assert!(
                slides && e.code() == Code::UnsupportedCapability,
                "{what:?}: {e}"
            );
            return;
        },
    };
    let single = apply(alone, then, shape).unwrap();
    let equal = batch.file().to_bytes().unwrap() == single.to_bytes().unwrap();
    assert!(equal, "{what:?}");
}

fn no_edit_is_lost(mode: SourceMode) {
    let bytes = deck().to_bytes().unwrap();
    let options = OpenOptions::new().source_mode(mode);
    let file = litchi_ops::open_bytes_with(bytes, &options).unwrap();
    let position = file.get(SHAPE).unwrap().positional_path().to_string();
    // A shape keeps its position when it is renamed, and its name when it is
    // moved in the order of the slide.
    let shape = |other: &Edit| {
        let renames = other.3.iter().any(|(key, _)| *key == "name");
        if renames { position.as_str() } else { SHAPE }
    };
    let after = |edit: &Edit| apply(&file, edit, SHAPE).unwrap();
    let effects = EFFECTS.map(|effect| (after(&effect), effect));
    std::thread::scope(|scope| {
        for others in OTHERS.chunks(OTHERS.len().div_ceil(4)) {
            let (file, effects, shape) = (&file, &effects, &shape);
            scope.spawn(move || {
                for other in others {
                    let shape = shape(other);
                    let changed = apply(file, other, shape).unwrap();
                    for (affected, effect) in effects {
                        check(file, affected, [effect, other], shape);
                        check(file, &changed, [other, effect], shape);
                    }
                }
            });
        }
    });
}

#[test]
fn no_kind_of_edit_loses_its_neighbour() {
    no_edit_is_lost(SourceMode::Auto);
}

#[test]
fn no_kind_of_edit_loses_its_neighbour_in_an_eager_file() {
    no_edit_is_lost(SourceMode::Eager);
}
