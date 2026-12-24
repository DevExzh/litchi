//! Eight-digit PPTX colors are `RRGGBBAA`: on borders, next to an explicit
//! opacity, and in paints that only hold opaque colors.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, File, Key, NewNode, OpenOptions, PropValue, SourceMode, props};

const SHAPE: &str = "/slide[1]/shape[1]";
const TABLE: &str = "/slide[1]/table[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";

fn open(bytes: Vec<u8>, mode: SourceMode) -> File {
    litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(mode)).unwrap()
}

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder
        .presentation()
        .unwrap()
        .add_slide()
        .unwrap()
        .add_text_box("alpha", 0, 0, 1_828_800, 914_400);
    let deck = open(
        builder.build().unwrap().to_bytes().unwrap(),
        SourceMode::Auto,
    );
    let table = NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d");
    deck.add("/slide[1]", table)
        .unwrap()
        .file
        .to_bytes()
        .unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn pairs(entries: [(&'static str, &'static str); 2]) -> [(Key<'static>, PropValue<'static>); 2] {
    let [(a, x), (b, y)] = entries;
    props! { Key::wire(a) => x, Key::wire(b) => y }
}

#[test]
fn borders_keep_the_opacity_of_their_color() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = open(fixture(), mode);
        for (target, key) in [
            (CELL, "border.left"),
            (CELL, "border.all"),
            (TABLE, "border.all"),
        ] {
            for value in ["2pt dash FF000080", "2pt dash #FF000080"] {
                let changed = file
                    .set(target, props! { Key::wire(key) => value })
                    .unwrap();
                let bytes = changed.to_bytes().unwrap();
                let read = open(bytes.clone(), mode);
                let reported = prop(&read, CELL, "border.left").unwrap();
                assert_eq!(reported, "2pt dash #FF000080");
                let again = read
                    .set(
                        CELL,
                        props! { Key::wire("border.left") => reported.as_str() },
                    )
                    .unwrap();
                assert_eq!(again.to_bytes().unwrap(), bytes);
                let opaque = read
                    .set(
                        CELL,
                        props! { Key::wire("border.left") => "2pt dash FF0000" },
                    )
                    .unwrap();
                assert_eq!(
                    prop(&opaque, CELL, "border.left").as_deref(),
                    Some("2pt dash #FF0000")
                );
            }
        }
    }
}

#[test]
fn an_opacity_next_to_a_color_with_alpha_is_the_refused_key() {
    let file = open(fixture(), SourceMode::Auto);
    for (paint, opacity) in [
        (("fill", "FF000080"), ("OpaCity", "0.2")),
        (("line", "#FF000080:2pt"), ("LineOpacity", "0.2")),
    ] {
        for entries in [[paint, opacity], [opacity, paint]] {
            let error = file.set(SHAPE, pairs(entries)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
            assert_eq!(error.property_wire(), Some(opacity.0));
        }
    }
    let error = file
        .set(SHAPE, pairs([("fill", "FF000080"), ("opacity", "7")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue, "{error}");

    // `get` reports the alpha of a fill as its opacity as well.
    let changed = file
        .set(SHAPE, props! { Key::wire("fill") => "FF000080" })
        .unwrap();
    let opacity = prop(&changed, SHAPE, "opacity").unwrap();
    let again = changed
        .set(
            SHAPE,
            props! { Key::wire("fill") => "#FF000080", Key::wire("opacity") => opacity.as_str() },
        )
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), changed.to_bytes().unwrap());
}

#[test]
fn gradients_and_patterns_name_the_key_with_a_translucent_color() {
    let file = open(fixture(), SourceMode::Auto);
    let before = file.to_bytes().unwrap();
    for (path, key, value) in [
        (SHAPE, "Gradient", "12345680-0000FF-45"),
        (SHAPE, "LineGradient", "#FF000080-#0000FF80"),
        (SHAPE, "Pattern", "pct50:12345680:FFFFFF"),
        (CELL, "Fill", "FF000080-0000FF-90"),
        (CELL, "Fill", "radial:FF0000-0000FF"),
        (CELL, "Fill", "FF0000-00FF00-0000FF"),
        ("/slide[1]", "Background", "FF000080-0000FF-45"),
    ] {
        let error = file
            .set(path, props! { Key::wire(key) => value })
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}: {error}");
        assert_eq!(error.property_wire(), Some(key));
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}
