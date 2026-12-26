use super::{RECT, SHAPES, open, props, same, set};
use litchi_ops::{Code, props::wire_entries};

const PARA: &str = "/slide[1]/shape[3]/paragraph[1]";

#[test]
fn tab_stops_share_the_ruler_and_preserve_offsets() {
    let original = open(SHAPES);
    let mut args = [
        "tabs=720:center,1in:r,2in:decimal",
        "marginLeft=18pt",
        "indent=-6pt",
    ];
    let edit = original
        .edit(|tx| tx.set(PARA, wire_entries(&args[..])))
        .unwrap();
    let out = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
    let after = props(&out, PARA);
    assert_eq!(after["tabs"], "720:center, 1440:right, 2880:decimal");
    assert_eq!(after["marginLeft"], "18pt");
    assert_eq!(after["indent"], "-6pt");
    args.reverse();
    same(&out, PARA, &args);
    same(&out, PARA, &[&format!("tabs={}", after["tabs"])]);
    let changed = set(&out, PARA, &["marginLeft=9pt"]);
    assert_eq!(props(&changed, PARA)["tabs"], after["tabs"]);
    assert!(
        edit.patch()
            .inverse()
            .apply(&out)
            .unwrap()
            .to_bytes()
            .unwrap()
            == original.to_bytes().unwrap()
    );
}

#[test]
fn shared_rulers_and_invalid_tab_stops_are_not_written() {
    let one = open(SHAPES);
    let many = set(&one, RECT, &["text=First\rSecond"]);
    for (file, field, code) in [
        (&many, "TaBs=720:center", Code::UnsupportedProperty),
        (&one, "TaBs=1.0005in,1in", Code::UnsupportedProperty),
        (&one, "TaBs=720:nonsense", Code::InvalidValue),
        (&one, "TaBs=720,720:right", Code::InvalidValue),
    ] {
        let error = file
            .set(PARA, wire_entries(&["bold=true", field][..]))
            .unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some("TaBs"));
        if code == Code::UnsupportedProperty {
            if field == "TaBs=720:center" {
                assert!(error.message().contains("whole text box"), "{error}");
            }
            use litchi_ops::{
                BatchItem, Props,
                batch::{Options, Unsupported},
            };
            let mut item = BatchItem::new("set");
            item.path = Some(PARA.into());
            item.props = Some(Props::from_wire([
                ("bold", "true"),
                field.split_once('=').unwrap(),
            ]));
            let changed = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(changed.value().warnings[0].property_wire(), Some("TaBs"));
            assert_eq!(props(changed.file(), PARA)["bold"], "true");
            assert_eq!(
                props(changed.file(), PARA).get("tabs"),
                props(file, PARA).get("tabs")
            );
        }
    }
}

#[test]
fn slide_text_uses_the_legacy_master_fonts_and_native_ruler() {
    let deck = open(super::PREFS);
    let theme = props(&deck, "/theme");
    let root = props(&deck, "/");
    assert_eq!(theme["headingFont"], "Times New Roman");
    assert_eq!(theme["bodyFont.ea"], "Lucida Sans Unicode");
    assert_eq!(root["theme.font.major.latin"], theme["headingFont"]);
    assert_eq!(root["theme.font.minor.eastAsia"], theme["bodyFont.ea"]);
    let first = "/slide[1]/shape[1]/paragraph[1]";
    let tabs = &props(&deck, first)["tabs"];
    assert_eq!(
        tabs,
        "1140, 2280, 3420, 4560, 5700, 6840, 7980, 9120, 10260, 11400, 12540"
    );
    same(&deck, first, &[&format!("tabs={tabs}")]);
}

#[test]
fn a_new_group_of_paragraphs_owns_its_ruler_levels_together() {
    use litchi_ops::{Key, NewNode, Placement};
    let source = open(SHAPES);
    let mut fields = [
        ("text", "Prefix\nSecond"),
        ("level", "2"),
        ("marginLeft", "18pt"),
        ("indent", "-6pt"),
    ];
    for _ in 0..2 {
        fields.reverse();
        let mut item = NewNode::wire("paragraph").at(Placement::Start);
        for (name, v) in fields {
            item = item.prop(Key::wire(name), v);
        }
        let result = source.add(RECT, item).unwrap().file;
        for index in [1, 2] {
            let after = props(&result, &format!("{RECT}/paragraph[{index}]"));
            assert_eq!(after["marginLeft"], "18pt");
            assert_eq!(after["indent"], "-6pt");
        }
        assert_eq!(
            props(&result, &format!("{RECT}/paragraph[3]")),
            props(&source, PARA)
        );
    }
    let item = || {
        NewNode::wire("p")
            .prop(Key::wire("text"), "One\nTwo")
            .prop(Key::wire("tabs"), "720:center")
    };
    let empty = set(&source, RECT, &["text="]);
    let result = empty.add(RECT, item()).unwrap().file;
    for index in [1, 2] {
        assert_eq!(
            props(&result, &format!("{RECT}/paragraph[{index}]"))["tabs"],
            "720:center"
        );
    }
    let error = source.add(RECT, item()).unwrap_err();
    assert_eq!(error.property_wire(), Some("tabs"));
}

#[test]
fn new_paragraphs_reject_repeated_tab_keys_before_applying_text() {
    use litchi_ops::{Key, NewNode};
    let empty = set(&open(SHAPES), RECT, &["text="]);
    for second in ["720:center", "720:left"] {
        for (a, b) in [("tabs", "TaBs"), ("TaBs", "tabs")] {
            let item = NewNode::wire("p")
                .prop(Key::wire(a), "720:center")
                .prop(Key::wire("text"), "One\nTwo")
                .prop(Key::wire(b), second);
            let error = empty.add(RECT, item).unwrap_err();
            assert_eq!(error.code(), Code::InvalidArgument);
            assert_eq!(error.property_wire(), Some(b));
        }
    }
}
