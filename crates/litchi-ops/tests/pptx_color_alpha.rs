//! PPTX colors with an alpha, `#RRGGBBAA` or `AARRGGBB`: in every paint, next
//! to an explicit opacity, and in paints that only hold opaque colors.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, File, Key, NewNode, OpenOptions, PropValue, SourceMode, props};

const SHAPE: &str = "/slide[1]/shape[1]";
const RUN: &str = "/slide[1]/shape[1]/paragraph[1]/run[1]";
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
            for value in ["2pt dash 80FF0000", "2pt dash #FF000080"] {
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
        (("fill", "80FF0000"), ("OpaCity", "0.2")),
        (("fill", "#FF000080"), ("OpaCity", "0.2")),
        (("fill", "#F008"), ("OpaCity", "0.2")),
        (("fill", "rgba(255,0,0,0.5)"), ("OpaCity", "0.2")),
        (("line", "hsla(0,100%,50%,0.5):2pt"), ("LineOpacity", "0.2")),
        (("line", "#FF000080:2pt"), ("LineOpacity", "0.2")),
    ] {
        for entries in [[paint, opacity], [opacity, paint]] {
            let error = file.set(SHAPE, pairs(entries)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
            assert_eq!(error.property_wire(), Some(opacity.0));
        }
    }
    let error = file
        .set(SHAPE, pairs([("fill", "80FF0000"), ("opacity", "7")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue, "{error}");

    // `get` reports the alpha of a fill as its opacity as well.
    let changed = file
        .set(SHAPE, props! { Key::wire("fill") => "80FF0000" })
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
        (SHAPE, "Gradient", "80123456-0000FF-45"),
        (SHAPE, "Gradient", "rgba(255,0,0,0.5)-0000FF"),
        (SHAPE, "Fill", "#F008-0000FF"),
        (SHAPE, "Fill", "radial:FF0000-0000FF"),
        (SHAPE, "LineGradient", "#FF000080-#0000FF80"),
        (SHAPE, "Pattern", "pct50:80123456:FFFFFF"),
        (CELL, "Fill", "80FF0000-0000FF-90"),
        (CELL, "Fill", "rgba(255,0,0,0.5)-0000FF"),
        (CELL, "Fill", "radial:FF0000-0000FF"),
        (CELL, "Fill", "FF0000-00FF00-0000FF"),
        ("/slide[1]", "Background", "80FF0000-0000FF-45"),
        (TABLE, "Border.All", "1pt solid accent1"),
        (CELL, "Border.Left", "1pt solid accent1+lumMod50"),
    ] {
        let error = file
            .set(path, props! { Key::wire(key) => value })
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key}: {error}");
        assert_eq!(error.property_wire(), Some(key));
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn eight_bare_digits_start_with_the_alpha() {
    let file = open(fixture(), SourceMode::Auto);
    let ends = NewNode::wire("connector")
        .prop(Key::wire("from"), "")
        .prop(Key::wire("to"), "");
    let file = file.add("/slide[1]", ends).unwrap().file;
    for (path, key, read) in [
        (SHAPE, "fill", SHAPE),
        (SHAPE, "line", SHAPE),
        (RUN, "color", RUN),
        (RUN, "highlight", RUN),
        ("/slide[1]/connector[1]", "color", "/slide[1]/connector[1]"),
        (CELL, "fill", CELL),
        ("/slide[1]", "background", "/slide[1]"),
    ] {
        for (value, expected) in [
            ("FFFF0000", "#FF0000"),
            ("80FF0000", "#FF000080"),
            ("#FF000080", "#FF000080"),
        ] {
            let changed = file
                .set(path, props! { Key::wire(key) => value })
                .unwrap_or_else(|error| panic!("{path} {key}={value}: {error}"));
            assert_eq!(
                prop(&changed, read, key).as_deref(),
                Some(expected),
                "{path} {key}={value}"
            );
        }
    }
    for key in ["shadow", "innerShadow", "glow"] {
        for (value, percent) in [
            ("FFFF0000", "100"),
            ("80FF0000", "50.196"),
            ("#FF000080", "50.196"),
        ] {
            let changed = file.set(SHAPE, props! { Key::wire(key) => value }).unwrap();
            let shown = prop(&changed, SHAPE, key).unwrap();
            assert!(
                shown.starts_with("#FF0000") && shown.ends_with(&format!("-{percent}")),
                "{key}={value}: {shown}"
            );
        }
    }
}

#[test]
fn a_gradient_fill_matches_the_gradient_of_the_same_object() {
    let file = open(fixture(), SourceMode::Auto);
    let bytes = |path: &str, key: &str, value: &str| {
        let changed = file.set(path, props! { Key::wire(key) => value }).unwrap();
        changed.to_bytes().unwrap()
    };
    for value in [
        "FF0000-0000FF-45",
        "rgb(255,0,0)-blue",
        "FF0000@0,00FF00@30,0000FF@100",
    ] {
        assert_eq!(bytes(SHAPE, "fill", value), bytes(SHAPE, "gradient", value));
    }
    let added = file
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "New")
                .prop(Key::wire("fill"), "FF0000-0000FF")
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("height"), "1in"),
        )
        .unwrap()
        .file;
    assert_eq!(
        prop(&added, "/slide[1]/shape[2]", "gradient").as_deref(),
        Some("linear;FF0000;0000FF;0")
    );
    let table = |header: &'static str| {
        let node = NewNode::wire("table")
            .prop(Key::wire("data"), "a,b;c,d")
            .prop(Key::wire("HeaderFill"), header)
            .prop(Key::wire("bodyFill"), "80FF0000");
        file.add("/slide[1]", node)
    };
    let added = table("FF0000-0000FF-90").unwrap().file;
    for (row, expected) in [(1, "linear;FF0000;0000FF;90"), (2, "#FF000080")] {
        let cell = format!("/slide[1]/table[2]/tr[{row}]/tc[1]");
        assert_eq!(prop(&added, &cell, "fill").as_deref(), Some(expected));
    }
    for header in [
        "FF0000-00FF00-0000FF",
        "radial:FF0000-0000FF",
        "#F008-0000FF",
    ] {
        let error = table(header).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{header}: {error}");
        assert_eq!(error.property_wire(), Some("HeaderFill"));
    }
}

#[test]
fn a_batch_writes_gradient_fills_and_skips_refused_ones() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, Props};
    let file = open(fixture(), SourceMode::Auto);
    let item = |path: &'static str, entries: Vec<(&'static str, &'static str)>| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(entries));
        item
    };
    let batch = [
        item(SHAPE, vec![("fill", "FF0000-0000FF")]),
        item(SHAPE, vec![("line", "80FF0000")]),
        item(SHAPE, vec![("fill", "00FF00-0000FF-45")]),
    ];
    let warn = Options::new().unsupported(Unsupported::Warn);
    let changed = file.batch_with(&batch, &warn).unwrap();
    let mut single = open(fixture(), SourceMode::Auto);
    for step in &batch {
        single = single.apply(step).unwrap().file().clone();
    }
    assert_eq!(
        changed.file().to_bytes().unwrap(),
        single.to_bytes().unwrap()
    );
    for (path, kept, refused) in [
        (SHAPE, ("line", "FF0000"), ("Fill", "radial:FF0000-0000FF")),
        (
            CELL,
            ("border.right", "1pt solid #00FF00"),
            ("Border.Left", "1pt solid accent1"),
        ),
        (
            TABLE,
            ("border.right", "none"),
            ("Border.All", "1pt solid accent1+lumMod50"),
        ),
    ] {
        let step = item(path, vec![refused, kept]);
        let changed = file.apply_with(&step, &warn).unwrap();
        let warnings = &changed.value().warnings;
        assert_eq!(warnings.len(), 1, "{path}");
        assert_eq!(warnings[0].property_wire(), Some(refused.0));
        let alone = file.apply(&item(path, vec![kept])).unwrap();
        assert_eq!(
            changed.file().to_bytes().unwrap(),
            alone.file().to_bytes().unwrap()
        );
    }
}
