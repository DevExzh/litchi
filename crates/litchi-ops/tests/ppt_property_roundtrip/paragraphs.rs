use super::{RECT, SHAPES, open, props, same, set, text};
use litchi_ops::props::wire_entries;

const FIRST: &str = "/slide[1]/shape[3]/paragraph[1]";
const SECOND: &str = "/slide[1]/shape[3]/paragraph[2]";

#[test]
fn formatted_text_uses_native_paragraph_marks_and_keeps_neighbors() {
    let original = set(&open(SHAPES), RECT, &["text=First\rSecond\rLast"]);
    let last = "/slide[1]/shape[3]/paragraph[3]";
    let moved = "/slide[1]/shape[3]/paragraph[5]";
    let before = set(&original, last, &["align=right", "size=24pt"]);
    let mut args = [
        "text=Two 📊\r\nThree\nFour",
        "bold=true",
        "align=center",
        "list=dash",
        "level=2",
        "size=22pt",
        "lineSpacing=120%",
        "marginLeft=18pt",
        "indent=-6pt",
    ];
    for _ in 0..2 {
        args.reverse();
        let edit = before
            .edit(|tx| tx.set(SECOND, wire_entries(&args[..])))
            .unwrap();
        let out = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        for (n, expected) in ["Two 📊", "Three", "Four"].iter().enumerate() {
            let path = format!("{RECT}/paragraph[{}]", n + 2);
            assert_eq!(text(&out, &path), *expected);
            let format = props(&out, &path);
            for arg in args {
                let (k, v) = arg.split_once('=').unwrap();
                if k != "text" {
                    assert_eq!(format[k], v, "{path} {k}");
                }
            }
        }
        assert_eq!(props(&out, FIRST), props(&before, FIRST));
        assert_eq!(props(&out, moved), props(&before, last));
        assert_eq!(text(&out, moved), "Last");
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(&out)
                .unwrap()
                .to_bytes()
                .unwrap(),
            before.to_bytes().unwrap()
        );
    }
}

#[test]
fn paragraph_ruler_text_and_style_share_an_edit() {
    let mut args = [
        "text=Updated",
        "tabs=720:center",
        "bold=true",
        "marginLeft=18pt",
        "indent=-6pt",
    ];
    let original = open(SHAPES);
    for _ in 0..2 {
        args.reverse();
        let out = set(&original, FIRST, &args);
        assert_eq!(text(&out, FIRST), "Updated");
        assert_eq!(props(&out, FIRST)["tabs"], "720:center");
        same(&out, FIRST, &args);
        let restored = out
            .edit(|edit| {
                edit.set(
                    FIRST,
                    wire_entries(
                        &[
                            "text=Next",
                            "bold=false",
                            "marginLeft=9pt",
                            "tabs=1440:right",
                        ][..],
                    ),
                )?;
                edit.set(FIRST, wire_entries(&args[..]))
            })
            .unwrap();
        assert_eq!(props(restored.file(), FIRST), props(&out, FIRST));
        assert_eq!(text(restored.file(), FIRST), "Updated");
    }
}

#[test]
fn paragraph_query_groups_the_text_across_different_format_masks() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let source = set(&open(SHAPES), RECT, &["text=Short\rKeep\rLong long\rSame"]);
    let source = set(&source, FIRST, &["align=right"]);
    let source = set(&source, SECOND, &["bold=true"]);
    let query = Query::parse("paragraph[text!=Keep]")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse(RECT).unwrap())));
    let args = ["align=right", "text=Same", "italic=true"];
    let out = source.set(query, wire_entries(&args[..])).unwrap();
    assert_eq!(props(&out, SECOND), props(&source, SECOND));
    assert_eq!(text(&out, SECOND), "Keep");
    for n in [1, 3, 4] {
        let path = format!("{RECT}/paragraph[{n}]");
        assert_eq!(text(&out, &path), "Same");
        assert_eq!(props(&out, &path)["align"], "right");
        assert_eq!(props(&out, &path)["italic"], "true");
        same(&out, &path, &args);
    }
}

#[test]
fn insertions_keep_repeated_text_and_neighboring_styles_at_native_boundaries() {
    use litchi_ops::{Key, NewNode, Placement};
    let original = set(&open(SHAPES), RECT, &["text=Alpha\rLast"]);
    let original = set(&original, FIRST, &["align=right", "size=28pt"]);
    let add = |file: &litchi_ops::File, at: Placement<'_>, value: &str| {
        let result = file
            .add(
                RECT,
                NewNode::wire("paragraph")
                    .prop(Key::wire("text"), value)
                    .prop(Key::wire("align"), "center")
                    .prop(Key::wire("bold"), true)
                    .prop(Key::wire("size"), "16pt")
                    .at(at),
            )
            .unwrap();
        (
            litchi_ops::open_bytes(result.file.to_bytes().unwrap()).unwrap(),
            result.path.to_string(),
        )
    };
    let (before, path) = add(&original, Placement::Start, "Alpha");
    assert_eq!(path, FIRST);
    assert_eq!(props(&before, SECOND), props(&original, FIRST));
    assert_eq!(props(&before, FIRST)["align"], "center");
    let (middle, path) = add(
        &before,
        Placement::after(SECOND).unwrap(),
        "First 📊\nSecond",
    );
    assert_eq!(path, format!("{RECT}/paragraph[3]"));
    let (end, path) = add(&middle, Placement::End, "Omega");
    assert_eq!(path, format!("{RECT}/paragraph[6]"));
    for (n, part) in ["Alpha", "Alpha", "First 📊", "Second", "Last", "Omega"]
        .iter()
        .enumerate()
    {
        let path = format!("{RECT}/paragraph[{}]", n + 1);
        assert_eq!(text(&end, &path), *part);
        let style = props(&end, &path);
        if n == 1 || n == 4 {
            assert_eq!(style, props(&original, if n == 1 { FIRST } else { SECOND }));
        } else {
            assert_eq!(style["align"], "center");
            assert_eq!(style["size"], "16pt");
            assert_eq!(style["bold"], "true");
        }
    }
}

#[test]
fn inserted_paragraph_uses_its_own_ruler_level() {
    use litchi_ops::{Key, NewNode};
    let source = open(SHAPES);
    let item = NewNode::wire("p")
        .prop(Key::wire("marginLeft"), "18pt")
        .prop(Key::wire("indent"), "-6pt")
        .prop(Key::wire("level"), 2)
        .prop(Key::wire("text"), "Next")
        .prop(Key::wire("lineSpacing"), "120%")
        .prop(Key::wire("list"), "dash");
    let added = source.add(RECT, item).unwrap();
    assert_eq!(added.path.to_string(), SECOND);
    let format = props(&added.file, SECOND);
    for (key, value) in [
        ("level", "2"),
        ("marginLeft", "18pt"),
        ("indent", "-6pt"),
        ("lineSpacing", "120%"),
        ("list", "dash"),
    ] {
        assert_eq!(format[key], value);
    }
    assert_eq!(props(&added.file, FIRST), props(&source, FIRST));
}

#[test]
fn field_refusal_preserves_text_and_applies_the_other_property() {
    use litchi_ops::{
        BatchItem, BatchMode, Code, Props,
        batch::{Options, Unsupported},
    };
    let source = open("poi/test-data/slideshow/datetime.ppt");
    let path = "/slide[1]/shape[1]/paragraph[1]";
    let original = text(&source, path);
    let mut fields = [("TeXT", "Prefix"), ("bold", "true")];
    for _ in 0..2 {
        fields.reverse();
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(fields));
        let error = source.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("TeXT"));
        let warn = Options::new().unsupported(Unsupported::Warn);
        let one = source.apply_with(&item, &warn).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some("TeXT"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = source.batch_with([&item], &warn.mode(mode)).unwrap();
            assert_eq!(text(batch.file(), path), original);
            assert_eq!(props(batch.file(), path)["bold"], "true");
            assert!(batch.file().to_bytes().unwrap() == one.file().to_bytes().unwrap());
        }
    }
}
