//! An atomic batch gives the same slide as its commands one after another.
use super::{FLAT, presentations};
use litchi_ops::{BatchItem, BatchMode, File, Props};

/// A custom shape and a frame before the other objects of the first slide.
fn source() -> String {
    let shapes = r#"<d:custom-shape d:name="Arrow" svg:x="1cm" svg:y="1cm" svg:width="4cm" svg:height="2cm"><text:p>A<text:span>B</text:span></text:p><d:enhanced-geometry d:type="right-arrow"/></d:custom-shape><d:frame svg:x="6cm" svg:y="1cm" svg:width="4cm" svg:height="2cm"><d:text-box><text:p>C</text:p></d:text-box></d:frame>"#;
    FLAT.replacen(
        "<office:automatic-styles>",
        "<office:styles/><office:automatic-styles>",
        1,
    )
    .replacen(
        r#"<d:frame p:class="title">"#,
        &format!(r#"{shapes}<d:frame p:class="title">"#),
        1,
    )
}

fn wire(props: &[(&str, &str)]) -> Props<'static> {
    Props::from_wire(
        props
            .iter()
            .map(|(k, v)| ((*k).to_owned(), (*v).to_owned()))
            .collect::<Vec<_>>(),
    )
}

fn item(verb: &str, path: &str, kind: Option<&str>, props: &[(&str, &str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new(verb.to_owned());
    if verb == "add" {
        item.parent = Some(path.to_owned().into());
    } else {
        item.path = Some(path.to_owned().into());
    }
    item.kind = kind.map(|k| k.to_owned().into());
    if !props.is_empty() {
        item.props = Some(wire(props));
    }
    item
}

/// Every reported value of the slide's objects and their texts.
fn state(file: &File) -> Vec<String> {
    let mut out = Vec::new();
    for selector in ["slide", "shape", "picture", "paragraph", "run"] {
        for node in file.query(selector).unwrap() {
            let node = node.unwrap();
            let view = node.view();
            out.push(format!("{selector} {:?}", view.text()));
            for p in view.format().unwrap() {
                // Style names depend on how many copies were made on the way.
                if !matches!(p.key(), "style" | "styleName") {
                    out.push(format!("  {}={p}", p.key()));
                }
            }
        }
    }
    out
}

#[test]
fn shape_edits_survive_every_edit_that_follows() {
    let shape = "/slide[1]/shape[1]";
    let edits: [&[(&str, &str)]; 10] = [
        &[("rotation", "30")],
        &[("rotation", "45"), ("x", "4cm")],
        &[("flipH", "true")],
        &[("x", "2cm")],
        &[("height", "3cm")],
        &[("line", "#112233"), ("lineDash", "dash")],
        &[("fill", "#445566"), ("opacity", "0.5")],
        &[("tailEnd", "triangle"), ("lineWidth", "2pt")],
        &[("text", "New")],
        &[("name", "Renamed")],
    ];
    let add = [("width", "3cm"), ("height", "2cm"), ("rotation", "20")];
    let mut follow = edits
        .iter()
        .map(|p| item("set", shape, None, p))
        .collect::<Vec<_>>();
    follow.extend([
        item(
            "set",
            "/slide[1]/shape[2]",
            None,
            &[("rotation", "15"), ("fill", "#010203")],
        ),
        item(
            "set",
            "/slide[1]/shape[1]/paragraph[1]",
            None,
            &[("text", "Para"), ("align", "center")],
        ),
        item(
            "set",
            "/slide[1]/shape[1]/paragraph[1]/run[1]",
            None,
            &[("bold", "true")],
        ),
        item("set", "/slide[1]", None, &[("background", "#010203")]),
        item("add", "/slide[1]", Some("shape"), &add),
        item("add", "/slide[1]", Some("shape"), &add[..2]),
        item("add", shape, Some("paragraph"), &[("text", "More")]),
        item("add", "/", Some("slide"), &[("name", "Third")]),
        item("remove", "/slide[1]/shape[2]", None, &[]),
        item("remove", "/slide[2]", None, &[]),
    ]);
    for file in presentations(&source()) {
        for (i, first) in edits.iter().enumerate() {
            let first = item("set", shape, None, first);
            for (j, next) in follow.iter().enumerate() {
                let items = [first.clone(), next.clone()];
                let batch = file
                    .batch(&items, BatchMode::Atomic)
                    .unwrap_or_else(|e| panic!("{i} then {j}: {e}"));
                let one = file.apply(&first).unwrap();
                let two = one.file().apply(next).unwrap();
                assert_eq!(state(batch.file()), state(two.file()), "{i} then {j}");
            }
        }
    }
}
