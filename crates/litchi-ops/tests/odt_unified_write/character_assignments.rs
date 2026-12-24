use super::{Code, File, prop, regressions::document};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Props};

const RUN: &str = "/body/p[1]/r[1]";
const P: &str = "/body/p[1]";
const H: &str = "/body/h[1]";

fn blank() -> File {
    document(
        "",
        "<text:p><text:span>x</text:span></text:p><text:h text:outline-level=\"1\">y</text:h>",
    )
}

fn assignment<'a>(target: &str, add: bool, props: Props<'a>) -> (BatchItem<'a>, &'static str) {
    let mut item = BatchItem::new(if add { "add" } else { "set" });
    item.props = Some(props);
    let (parent, kind, before, after) = match target {
        RUN => (P, "run", RUN, "/body/p[1]/r[2]"),
        P => ("/body", "paragraph", P, "/body/p[2]"),
        _ => ("/body", "heading", H, "/body/h[2]"),
    };
    if add {
        item.parent = Some(parent.into());
        item.kind = Some(kind.into());
        (item, after)
    } else {
        item.path = Some(before.into());
        (item, before)
    }
}

#[test]
fn repeated_run_properties_keep_the_last_assignment() {
    let file = blank();
    for (key, first, last) in [
        ("bold", "true", "false"),
        ("italic", "true", "false"),
        ("underline", "true", "false"),
        ("strike", "true", "false"),
        ("size", "10pt", "15pt"),
        ("color", "#123456", "#789ABC"),
        ("font", "Arial", "Calibri"),
        ("highlight", "#123456", "#789ABC"),
        ("superscript", "true", "false"),
        ("subscript", "true", "false"),
        ("caps", "true", "false"),
        ("smallcaps", "true", "false"),
    ] {
        let upper = key.to_ascii_uppercase();
        for add in [true, false] {
            for previous in [first, last] {
                let props = Props::from_wire([(key, previous), (upper.as_str(), last)]);
                let (item, path) = assignment(RUN, add, props);
                let edit = file.batch(&[item], BatchMode::Atomic).unwrap();
                assert_eq!(
                    prop(edit.file(), path, key).as_deref(),
                    Some(last),
                    "{key} {add}"
                );
            }
        }
    }
}

#[test]
fn equal_character_assignments_are_idempotent_and_conflicts_name_the_key() {
    let file = blank();
    for (key, a, b) in [
        ("font.latin", "Arial", "Calibri"),
        ("font.ea", "SimSun", "Noto"),
        ("font.cs", "Amiri", "Tahoma"),
        ("bold.cs", "true", "false"),
        ("italic.cs", "true", "false"),
        ("size.cs", "12pt", "13pt"),
        ("lang.latin", "fr", "en"),
        ("lang.ea", "zh-CN", "ko"),
        ("lang.cs", "ar", "he"),
        ("charSpacing", "1pt", "2pt"),
        ("dstrike", "true", "false"),
        ("vanish", "true", "false"),
        ("outline", "true", "false"),
        ("shadow", "true", "false"),
        ("emboss", "true", "false"),
        ("imprint", "true", "false"),
        ("vertAlign", "superscript", "subscript"),
        ("underline.color", "#123456", "#456789"),
        ("em", "dot", "circle"),
        ("fill", "#123456", "#456789"),
        ("shading", "#123456", "#456789"),
    ] {
        let upper = key.to_ascii_uppercase();
        for target in [RUN, P, H] {
            if target != RUN && matches!(key, "em" | "fill" | "shading") {
                continue;
            }
            for add in [false, true] {
                for value in [a, b] {
                    let props =
                        Props::from_wire([(key, a), (upper.as_str(), value), ("caps", "true")]);
                    let (item, path) = assignment(target, add, props);
                    let items = [item];
                    let result = file.batch(&items, BatchMode::Atomic);
                    if value != a {
                        let err = result.unwrap_err();
                        assert_eq!(err.code(), Code::UnsupportedProperty, "{target} {key}");
                        assert_eq!(err.property_wire(), Some(upper.as_str()));
                    } else {
                        assert_eq!(prop(result.unwrap().file(), path, key).as_deref(), Some(a));
                    }
                    let edit = file
                        .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
                        .unwrap();
                    assert_eq!(prop(edit.file(), path, "caps").as_deref(), Some("true"));
                    assert_eq!(
                        prop(edit.file(), path, key).as_deref(),
                        (value == a).then_some(a),
                        "{target} {key}"
                    );
                }
            }
        }
    }
}

#[test]
fn matching_typed_aliases_agree_in_either_order() {
    let file = blank();
    for pair in [
        [("size.cs", "12"), ("SIZE.CS", "12pt")],
        [("vertAlign", "super"), ("vertAlign", "superscript")],
        [("superscript", "true"), ("vertAlign", "superscript")],
        [("highlight", "#AABBCC"), ("fill", "aabbcc")],
        [("fill", "#AABBCC"), ("shading", "#aabbcc")],
    ] {
        for order in [pair, [pair[1], pair[0]]] {
            file.set(RUN, Props::from_wire(order)).unwrap();
        }
    }
}
