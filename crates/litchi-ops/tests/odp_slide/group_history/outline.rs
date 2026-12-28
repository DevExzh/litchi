//! The required commands retain preset names even when a later set can
//! restore a more specific dash or marker width.
use super::{BOX, FLAT, noisy_text};
use litchi_ops::{Key, NewNode, Props};

const DASHES: [(&str, &str); 10] = [
    ("dot", "100%,300%"),
    ("dash", "400%,300%"),
    ("lgDash", "800%,300%"),
    ("dashDot", "400%,300%,100%,300%"),
    ("lgDashDot", "800%,300%,100%,300%"),
    ("lgDashDotDot", "800%,300%,100%,300%,100%,300%"),
    ("sysDash", "300%,100%"),
    ("sysDot", "100%,100%"),
    ("sysDashDot", "300%,100%,100%,100%"),
    ("sysDashDotDot", "300%,100%,100%,100%,100%,100%"),
];

fn styled() -> String {
    let xml = FLAT.replace(
        "<office:automatic-styles>",
        "<office:styles/><office:automatic-styles>",
    );
    let mut file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let markers = ["triangle", "diamond", "stealth", "arrow", "oval"];
    let strokes = DASHES
        .iter()
        .map(|&(_, s)| ("lineDashPattern", s))
        .chain(DASHES.iter().map(|&(s, _)| ("lineDash", s)))
        .chain([
            ("lineDashPattern", "620%,150%,90%,150%"),
            ("lineDashPattern", "0.25in,0.1in"),
            ("lineDash", "solid"),
        ]);
    for (i, dash) in strokes.enumerate() {
        for (kind, stroke) in [("shape", "line"), ("connector", "color")] {
            let props = Props::from_wire([
                ("width", "5cm"),
                ("height", "2cm"),
                (stroke, "#ab1234"),
                ("lineWidth", "2pt"),
                ("lineOpacity", "0.6"),
                ("lineJoin", ["round", "bevel", "miter"][i % 3]),
                ("lineCap", ["square", "round", "flat"][i % 3]),
                ("headEnd", markers[i % 5]),
                ("tailEnd", markers[(i + 2) % 5]),
                ("headEndWidth", "5pt"),
                ("tailEndWidth", "7pt"),
                dash,
            ]);
            let node = NewNode::wire(kind)
                .with_props(props)
                .unwrap()
                .prop(Key::wire("name"), format!("{kind}{i}"));
            file = file.add("/slide[2]", node).unwrap().file;
        }
    }
    let disabled = NewNode::wire("shape")
        .with_props(Props::from_wire([
            ("line", "none"),
            ("headEnd", "none"),
            ("tailEnd", "none"),
            ("width", "3cm"),
            ("height", "1cm"),
        ]))
        .unwrap();
    file = file.add("/slide[2]", disabled).unwrap().file;
    file = file
        .set("/slide[2]/shape[1]", Props::from_wire([("zorder", "0")]))
        .unwrap();
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

fn source(body: &str) -> String {
    styled().replace(
        "</office:presentation>",
        &format!(r#"<d:page d:name="Limit">{body}</d:page></office:presentation>"#),
    )
}

fn operations() -> String {
    source(&format!(
        "{}{}",
        r#"<d:frame svg:width="1cm" svg:height="1cm"/>"#.repeat(9948),
        BOX.replace(">x<", ">EndMarker<")
    ))
}

fn history(story: &str) -> String {
    let arrow = r#"<d:connector d:start-shape="T" d:start-glue-point="1" svg:x1="2cm" svg:y1="5cm" svg:x2="14cm" svg:y2="8cm"/>"#;
    let target = BOX.replace("<d:frame ", r#"<d:frame d:id="T" "#);
    source(&format!(
        "{}{target}{}",
        arrow.repeat(163),
        BOX.replace(">x<", &format!(">{story}<"))
    ))
}

// Expected commands from the 247e2b618d CLI. The golden stores repeated
// padding and connectors once, and the deterministic story by reference.
fn compare(xml: String, story: Option<&str>) {
    let mut golden: serde_json::Value =
        serde_json::from_str(include_str!("../../golden/odp/outline_fallback.json")).unwrap();
    if let Some(text) = story {
        golden["history"][1]["props"]["text"] = text.into();
    }
    let mut required: Vec<_> = golden["common"].as_array().unwrap().iter().collect();
    if story.is_some() {
        let tail = &golden["history"];
        required.extend([&tail[0], &tail[1]]);
        required.extend(std::iter::repeat_n(&tail[2], 163));
    } else {
        let tail = &golden["operations"];
        required.extend(std::iter::repeat_n(&tail[0], 9948));
        required.push(&tail[1]);
    }
    let deck = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let dump = deck.dump().unwrap();
    let items = dump.items();
    assert!(items.len() >= required.len());
    for (i, item) in required.iter().enumerate() {
        assert_eq!(
            &serde_json::to_value(&items[i]).unwrap(),
            *item,
            "command {i}"
        );
    }
    if story.is_some() {
        for (i, (_, pattern)) in DASHES.iter().enumerate() {
            let path = format!("/slide[2]/shape[{}]", i + 1);
            let set = items[required.len()..]
                .iter()
                .find(|item| item.path.as_deref() == Some(&path))
                .unwrap();
            assert_eq!(
                set.props
                    .as_ref()
                    .unwrap()
                    .get(Key::wire("lineDashPattern"))
                    .unwrap()
                    .as_text(),
                Some(*pattern)
            );
        }
    } else {
        assert_eq!(items.len(), required.len());
    }
}

#[test]
fn required_outline_commands_at_the_operation_limit() {
    compare(operations(), None);
}

#[test]
fn required_outline_commands_at_the_history_limit() {
    let story = noisy_text(1_200_000);
    compare(history(&story), Some(&story));
}

#[test]
fn preset_matching_uses_exact_percentages_and_only_active_segments() {
    use litchi_odf_common::drawing::{GraphicAttribute::StrokeDash, resources::outline::Outline};
    let source = FLAT.replace("<office:automatic-styles>",r#"<office:styles>
        <d:stroke-dash d:name="Near" d:dots1="1" d:dots1-length="100.0000001%" d:distance="300%"/>
        <d:stroke-dash d:name="Dash" d:dots2-length="1in" d:dots1="1" d:dots1-length="400%" d:distance="300%"/>
        <d:stroke-dash d:name="Fraction" d:dots2="0.2" d:dots1="1" d:dots1-length="800%" d:distance="300%"/>
        </office:styles><office:automatic-styles>"#);
    let resources = Outline::read(&source).unwrap();
    assert_eq!(resources.matching_preset(StrokeDash, "Near"), None);
    assert_eq!(resources.matching_preset(StrokeDash, "Dash"), Some(2));
    assert_eq!(resources.matching_preset(StrokeDash, "Fraction"), None);
}

#[test]
fn full_dump_keeps_custom_patterns_without_conflicting_presets() {
    let file = litchi_ops::open_bytes(styled().into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    let mut custom = 0;
    for item in dump.items() {
        if let Some(props) = &item.props
            && props.get(Key::wire("lineDashPattern")).is_some()
        {
            assert!(props.get(Key::wire("lineDash")).is_none());
            custom += 1;
        }
    }
    assert_eq!(custom, 2 * (DASHES.len() + 2));
}
