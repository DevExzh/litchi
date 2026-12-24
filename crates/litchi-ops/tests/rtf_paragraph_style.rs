#![cfg(feature = "rtf")]

#[path = "rtf_paragraph_style/batches.rs"]
mod batches;
#[path = "rtf_paragraph_style/boundaries.rs"]
mod boundaries;
#[path = "rtf_paragraph_style/preservation.rs"]
mod preservation;
#[path = "rtf_paragraph_style/scripts.rs"]
mod scripts;
#[path = "rtf_paragraph_style/warnings.rs"]
mod warnings;

use litchi_ops::{File, Key, NewNode, PropValue, open_bytes, props};

const INPUT: &[u8] = br"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\qc\sb120\b\fs32 Heading;}{\s2\sbasedon1\b0\i Sub;}{\*\cs3 Char;}}\pard A\par B\par\pard C\par}";
const P: &str = "/body/p[1]";

fn get(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}
fn value(file: &File, path: &str, key: &str) -> String {
    get(file, path, key).unwrap_or_else(|| panic!("missing {key} on {path}"))
}

#[test]
fn assigns_existing_paragraph_style_and_materializes_inherited_properties() {
    let f = open_bytes(INPUT).unwrap();
    let styled = f.set(P, props! {Key::wire("style")=>"Sub"}).unwrap();
    let bytes = styled.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    assert!(text.contains(r"\s2\qc\sb120"), "{text}");
    let f = open_bytes(bytes.as_slice()).unwrap();
    for (k, v) in [
        ("style", "Sub"),
        ("align", "center"),
        ("spaceBefore", "6pt"),
    ] {
        assert_eq!(value(&f, P, k), v);
    }
    for (k, v) in [("bold", "false"), ("italic", "true"), ("size", "16pt")] {
        assert_eq!(value(&f, "/body/p[1]/r[1]", k), v);
    }
    assert_eq!(get(&f, "/body/p[2]", "style"), None);
    assert_eq!(value(&f, "/body/p[2]/r[1]", "italic"), "false");
    assert_eq!(
        bytes,
        f.set(P, props! {Key::wire("style")=>"2"})
            .unwrap()
            .to_bytes()
            .unwrap()
    );
    let cleared = f
        .set(P, props! {Key::wire("style")=>PropValue::Null})
        .unwrap();
    assert_eq!(get(&cleared, P, "style"), None);
    assert_eq!(value(&cleared, P, "align"), "center");
}

#[test]
fn explicit_overrides_win_in_both_orders() {
    let f = open_bytes(INPUT).unwrap();
    for props in [
        props! {Key::wire("style")=>"1",Key::wire("spaceBefore")=>"0pt",Key::wire("align")=>"left"},
        props! {Key::wire("align")=>"left",Key::wire("spaceBefore")=>"0pt",Key::wire("style")=>"1"},
    ] {
        let styled = f.set(P, props).unwrap();
        assert_eq!(value(&styled, P, "align"), "left");
        assert_eq!(value(&styled, P, "spaceBefore"), "0pt");
        assert_eq!(value(&styled, "/body/p[1]/r[1]", "bold"), "true");
    }
    for name in ["Char", "3", "absent"] {
        assert!(f.set(P, props! {Key::wire("style")=>name}).is_err());
    }
    assert!(
        f.set(
            P,
            props! {Key::wire("style")=>"Heading",Key::wire("style")=>"Sub"}
        )
        .is_err()
    );
    let added = f
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("style"), "Heading")
                .prop(Key::wire("text"), "New"),
        )
        .unwrap()
        .file;
    assert_eq!(value(&added, "/body/p[4]", "style"), "Heading");
    assert_eq!(value(&added, "/body/p[4]/r[1]", "bold"), "true");
}

fn replay(file: &File) {
    use litchi_ops::{BatchMode, create};
    let dump = file.dump().unwrap();
    let replay = create(litchi_core::FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(replay.dump().unwrap().items(), dump.items());
}

#[test]
fn shading_reuses_color_slots_and_survives_replay() {
    let f = open_bytes(INPUT).unwrap();
    let props = props! {Key::wire("shd")=>"pct20;226699;990011"};
    let changed = f.set(P, props).unwrap();
    let bytes = changed.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    for word in [r"\shading2000", r"\cbpat1", r"\cfpat2"] {
        assert!(text.contains(word), "{text}");
    }
    assert_eq!(value(&changed, P, "fill"), "#226699");
    assert_eq!(value(&changed, P, "shd"), "pct20;226699;990011");
    assert!(get(&changed, "/body/p[2]", "shd").is_none());
    for k in ["fill", "shd"] {
        assert_eq!(
            changed
                .set(P, props! {Key::wire(k)=>value(&changed,P,k)})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let fill = changed
        .set(P, props! {Key::wire("fill")=>"#990011"})
        .unwrap();
    assert_eq!(value(&fill, P, "shd"), "pct20;990011;990011");
    let clear = fill
        .set(P, props! {Key::wire("shd")=>PropValue::Null})
        .unwrap();
    assert!(get(&clear, P, "shd").is_none());
    let added = changed
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("fill"), "#226699")
                .prop(Key::wire("text"), "New"),
        )
        .unwrap()
        .file;
    assert_eq!(value(&added, "/body/p[4]", "fill"), "#226699");
    replay(&added);
    for props in [
        props! {Key::wire("shd")=>"123456",Key::wire("fill")=>"123456"},
        props! {Key::wire("fill")=>"123456",Key::wire("shd")=>"123456"},
    ] {
        assert!(f.set(P, props).is_err());
    }
}

#[test]
fn style_does_not_hide_explicit_fill_or_an_equal_value_on_another_target() {
    let f=open_bytes(br"{\rtf1{\colortbl;\red255;\blue255;}{\stylesheet{\s1\cbpat2 Shade;}}\pard\cbpat1 First\par\pard Second\par}".to_vec()).unwrap();
    for props in [
        props! {Key::wire("style")=>"Shade",Key::wire("fill")=>"FF0000"},
        props! {Key::wire("fill")=>"FF0000",Key::wire("style")=>"Shade"},
    ] {
        let changed = f.set(P, props).unwrap();
        assert_eq!(value(&changed, P, "fill"), "#FF0000");
        assert_eq!(value(&changed, P, "style"), "Shade");
        replay(&changed);
    }
}

#[test]
fn borders_round_trip_at_paragraph_scope() {
    let f = open_bytes(INPUT).unwrap();
    let changed = f
        .set(
            P,
            props! {
                Key::wire("border.top")=>"double;8;112233;2",Key::wire("border.left")=>"single",
                Key::wire("border.bottom")=>"dashed",Key::wire("border.right")=>"dotted",
                Key::wire("border.between")=>"triple",Key::wire("border.bar")=>"thick"
            },
        )
        .unwrap();
    let bytes = changed.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    for word in [
        r"\brdrt\brdrdb\brdrw20\brdrcf1\brsp40",
        r"\brdrl\brdrs",
        r"\brdrb\brdrdash",
        r"\brdrr\brdrdot",
        r"\brdrbtw\brdrtriple",
        r"\brdrbar\brdrth",
    ] {
        assert!(text.contains(word), "{text}");
    }
    let key = "border.top";
    assert_eq!(value(&changed, P, key), "double;8;112233;2");
    assert_eq!(
        bytes,
        changed
            .set(P, props! {Key::wire(key)=>value(&changed,P,key)})
            .unwrap()
            .to_bytes()
            .unwrap()
    );
    replay(&changed);
    let clear = changed
        .set(P, props! {Key::wire(key)=>PropValue::Null})
        .unwrap();
    assert_eq!(get(&clear, P, key), None);
    assert_eq!(value(&clear, P, "border.left"), "single;4;;0");
    assert!(clear.set(P, props! {Key::wire(key)=>"double;100"}).is_err());
}

#[test]
fn tab_stops_are_replayed_once_and_direction_stays_local() {
    let file = open_bytes(INPUT).unwrap();
    let changed=file.set(P,props!{Key::wire("tabs")=>"180,720:center:dot,1080:decimal:hyphen,1440:bar",Key::wire("direction")=>"rtl"}).unwrap();
    let bytes = changed.to_bytes().unwrap();
    let text = std::str::from_utf8(&bytes).unwrap();
    assert!(
        text.contains(r"\tx180\tqc\tldot\tx720\tqdec\tlhyph\tx1080\tb1440"),
        "{text}"
    );
    assert_eq!(value(&changed, P, "direction"), "rtl");
    assert_eq!(get(&changed, "/body/p[2]", "direction"), None);
    assert_eq!(value(&changed, "/body/p[1]/tab[2]", "leader"), "dot");
    replay(&changed);
    let clear = changed
        .set(
            P,
            props! {Key::wire("tabs")=>PropValue::Null,Key::wire("direction")=>"ltr"},
        )
        .unwrap();
    assert_eq!(get(&clear, P, "tabs"), None);
    assert!(clear.get("/body/p[1]/tab[1]").is_err());
    for s in [
        "720,720:right",
        "-1",
        "31700",
        "720:bad",
        "720:right:dot:bad",
    ] {
        assert!(file.set(P, props! {Key::wire("tabs")=>s}).is_err());
    }
}

#[test]
fn line_rule_uses_the_original_magnitude_and_explicit_units() {
    let file = open_bytes(br"{\rtf1\pard\sl-300 Line\par\pard Other\par}".to_vec()).unwrap();
    assert_eq!(value(&file, P, "lineRule"), "exact");
    assert_eq!(value(&file, P, "lineSpacing"), "15pt");
    let changed = file
        .set(P, props! {Key::wire("lineRule")=>"multiple"})
        .unwrap();
    assert_eq!(value(&changed, P, "lineSpacing"), "1.25x");
    assert!(
        String::from_utf8(changed.to_bytes().unwrap())
            .unwrap()
            .contains(r"\sl300\slmult1")
    );
    replay(&changed);
    for props in [
        props! {Key::wire("lineRule")=>"atLeast",Key::wire("lineSpacing")=>"14pt"},
        props! {Key::wire("lineSpacing")=>"14pt",Key::wire("lineRule")=>"atLeast"},
    ] {
        let next = changed.set(P, props).unwrap();
        assert_eq!(value(&next, P, "lineRule"), "atLeast");
        assert_eq!(value(&next, P, "lineSpacing"), "14pt");
        let original = next.to_bytes().unwrap();
        assert_eq!(
            next.set(P, props! {Key::wire("lineSpacing")=>"14pt"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        replay(&next);
    }
    assert!(
        file.set(
            P,
            props! {Key::wire("lineRule")=>"exact",Key::wire("lineSpacing")=>"2x"}
        )
        .is_err()
    );
}

#[test]
fn final_paragraph_without_a_mark_accepts_followup_edits() {
    let f =
        open_bytes(br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\qc\b\fs32 Heading;}}\pard A}".to_vec())
            .unwrap();
    let f = f
        .set(
            P,
            props! {Key::wire("style")=>"Heading",Key::wire("fill")=>"ABC123"},
        )
        .unwrap();
    let f = f
        .set(P, props! {Key::wire("fill")=>PropValue::Null})
        .unwrap();
    assert_eq!(get(&f, P, "fill"), None);
    let f = f.set(P, props! {Key::wire("style")=>"Normal"}).unwrap();
    assert_eq!(value(&f, P, "style"), "Normal");
    assert_eq!(value(&f, "/body/p[1]/r[1]", "bold"), "false");
    assert_eq!(value(&f, P, "align"), "left");
}

#[test]
fn style_resolves_inherited_layout_and_explicit_zero_indents() {
    let file=open_bytes(br"{\rtf1{\colortbl;\red255;}{\stylesheet{\s1\li360\ri240\rtlpar\sl360\slmult1\cbpat1\brdrt\brdrs\brdrw10\tqr\tx720 Base;}{\s2\sbasedon1\li0 Child;}}\pard A\par}".to_vec()).unwrap();
    let next = file.set(P, props! {Key::wire("style")=>"Child"}).unwrap();
    for (key, expected) in [
        ("rightIndent", "12pt"),
        ("indent", "0pt"),
        ("direction", "rtl"),
        ("lineSpacing", "1.5x"),
        ("fill", "#FF0000"),
        ("border.top", "single;4;;0"),
    ] {
        assert_eq!(value(&next, P, key), expected, "{key}");
    }
    assert_eq!(value(&next, "/body/p[1]/tab[1]", "pos"), "720");
    replay(&next);
}

#[test]
fn formatting_a_selection_preserves_each_equal_target_and_updates_the_rest() {
    let f=open_bytes(br"{\rtf1{\colortbl;\red255;\red255;\blue255;}\pard\cbpat2 First\par\pard\cbpat3 Second\par}".to_vec()).unwrap();
    let paragraphs = || {
        litchi_ops::query::Query::parse("p")
            .unwrap()
            .with_scope(litchi_ops::path::Scope::Path(Box::new(
                litchi_ops::path::Path::parse("/body").unwrap(),
            )))
    };
    let next = f
        .set(paragraphs(), props! {Key::wire("fill")=>"FF0000"})
        .unwrap();
    assert_eq!(value(&next, "/body/p[2]", "fill"), "#FF0000");
    let bytes = next.to_bytes().unwrap();
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains(r"\pard\cbpat2 First\par")
    );
    assert_eq!(
        next.set(paragraphs(), props! {Key::wire("fill")=>"FF0000"})
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn an_explicit_clear_pattern_survives_add_and_an_equal_followup() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("paragraph".into());
    add.props = Some(
        Props::new()
            .with(Key::wire("text"), "Fresh")
            .with(Key::wire("shd"), "clear;"),
    );
    let mut set = BatchItem::new("set");
    set.path = Some("/body/p[4]".into());
    set.props = Some(Props::new().with(Key::wire("shd"), "clear;"));
    let f = open_bytes(INPUT)
        .unwrap()
        .batch(&[add, set], BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(value(&f, "/body/p[4]", "shd"), "clear;");
    replay(&f);
}

#[test]
fn explicit_physical_indents_replace_a_styles_logical_indent_as_well() {
    let f =
        open_bytes(br"{\rtf1{\stylesheet{\s1\li720\lin720 List;}}\pard A\par}".to_vec()).unwrap();
    for props in [
        props! {Key::wire("style")=>"List",Key::wire("indent")=>"0pt"},
        props! {Key::wire("indent")=>"0pt",Key::wire("style")=>"List"},
    ] {
        let bytes = f.set(P, props).unwrap().to_bytes().unwrap();
        let text = std::str::from_utf8(&bytes).unwrap();
        assert!(text.contains(r"\lin0"), "{text}");
    }
}

#[test]
fn style_and_shading_preserve_the_document_widow_default_and_explicit_off() {
    let f = open_bytes(
        br"{\rtf1{\stylesheet{\s1\b Heading;}}\widowctrl\pard A\par\pard\nowidctlpar B\par}"
            .to_vec(),
    )
    .unwrap();
    let f = f.set(P, props! {Key::wire("style")=>"Heading"}).unwrap();
    let f = f
        .set("/body/p[2]", props! {Key::wire("fill")=>"438272"})
        .unwrap();
    assert_eq!(value(&f, P, "widowControl"), "true");
    assert_eq!(value(&f, "/body/p[2]", "widowControl"), "false");
    replay(&f);
}
