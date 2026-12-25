use super::super::{paragraph, run, splice_paragraph, splice_run};
use super::*;
use crate::run_effects::{Color, Fill, Glow, RgbColor, TextFill};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SHADOW: &str = r#"<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>"#;
const LIGATURES: &str = r#"<w14:ligatures w14:val="none"/>"#;

fn scope(w14: Option<&str>) -> Vec<(Option<Vec<u8>>, Vec<u8>)> {
    let mut all = vec![(Some(b"w".to_vec()), W.into())];
    all.extend(w14.map(|prefix| (Some(prefix.into()), WORD_2010_NAMESPACE.into())));
    all
}

/// A part whose root binds what `scope` binds, and lists it as Word does.
fn part(scope: &[(Option<Vec<u8>>, Vec<u8>)]) -> String {
    let text = |bytes: &[u8]| String::from_utf8(bytes.to_vec()).unwrap();
    let named = scope.iter().map(|(prefix, namespace)| {
        let prefix = text(prefix.as_deref().unwrap());
        format!(r#" xmlns:{prefix}="{}""#, text(namespace))
    });
    let names = named.collect::<String>();
    format!(r#"<w:document{names}{IGNORABLE}/>"#)
}

fn red() -> Color {
    Color::Rgb(RgbColor::new([255, 0, 0]))
}

fn fill() -> Effect {
    Effect::TextFill(TextFill {
        fill: Some(Fill::Solid(Some(red()))),
    })
}

fn glow() -> Effect {
    Effect::Glow(Glow {
        color: Some(red()),
        radius: Some(63_500),
    })
}

fn edit(
    xml: &str,
    scope: &[(Option<Vec<u8>>, Vec<u8>)],
    change: impl FnOnce(&mut TextEffects),
) -> Option<String> {
    let current = run::parse(xml.as_bytes(), scope).unwrap();
    let mut target = current.clone();
    change(&mut target.text_effects);
    let output = splice_run(
        xml.as_bytes(),
        &current,
        &target,
        scope,
        part(scope).as_bytes(),
    )
    .unwrap();
    output.map(|xml| String::from_utf8(xml).unwrap())
}

#[test]
fn effects_take_their_place_between_the_properties_and_the_extensions() {
    let scope = scope(Some("w14"));
    let xml = format!("<w:r><w:rPr><w:b/>{SHADOW}{LIGATURES}</w:rPr><w:t>x</w:t></w:r>");
    let both = edit(&xml, &scope, |effects| {
        effects.set(fill()).unwrap();
        effects.set(glow()).unwrap();
    })
    .unwrap();
    let names: Vec<_> = both.split("<w14:").skip(1).map(|s| &s[..4]).collect();
    assert_eq!(
        names,
        [
            "glow", "srgb", "shad", "srgb", "alph", "text", "soli", "srgb", "liga"
        ]
    );
    assert!(!both.contains("xmlns"));
    let back = edit(&both, &scope, |effects| {
        effects.remove(EffectKind::Glow);
        effects.remove(EffectKind::TextFill);
    });
    assert_eq!(back.as_deref(), Some(xml.as_str()));
}

#[test]
fn an_effect_declares_its_prefix_where_the_part_does_not() {
    let xml = "<w:r><w:rPr><w:b/></w:rPr></w:r>";
    let added = edit(xml, &scope(None), |effects| effects.set(glow()).unwrap()).unwrap();
    assert!(added.contains(&format!("<w14:glow{DECLARATION}{IGNORABLE} w14:rad=")));
    let back = edit(&added, &scope(None), |effects| {
        effects.remove(EffectKind::Glow)
    });
    assert_eq!(back.as_deref(), Some(xml));
    // The same prefix can stand for something else in the part.
    let mut other = scope(None);
    other.push((Some(b"w14".to_vec()), b"urn:other".to_vec()));
    let added = edit(xml, &other, |effects| effects.set(glow()).unwrap()).unwrap();
    assert!(added.contains(DECLARATION));
}

#[test]
fn other_prefixes_are_read_and_an_equal_effect_changes_nothing() {
    let xml = r#"<w:r><w:rPr><x:glow x:rad="63500"> <x:srgbClr x:val="FF0000"/></x:glow><x:shadow bad="1"/></w:rPr></w:r>"#;
    let scope = scope(Some("x"));
    let effects = run::parse(xml.as_bytes(), &scope).unwrap().text_effects;
    assert_eq!(effects.get(EffectKind::Glow), Some(glow()));
    assert!(effects.states(EffectKind::Shadow));
    assert_eq!(effects.get(EffectKind::Shadow), None);
    assert_eq!(
        edit(xml, &scope, |effects| effects.set(glow()).unwrap()),
        None
    );
}

#[test]
fn a_property_edit_keeps_the_bytes_of_effects_and_the_mark_has_its_own() {
    let scope = scope(Some("w14"));
    let xml = format!("<w:p><w:pPr><w:rPr>{SHADOW}</w:rPr></w:pPr></w:p>");
    let current = paragraph::parse(xml.as_bytes(), &scope).unwrap();
    let mut target = current.clone();
    let mark = target.mark.as_mut().unwrap();
    assert!(mark.text_effects.states(EffectKind::Shadow));
    mark.bold = Some(true);
    mark.text_effects.set(fill()).unwrap();
    let output = splice_paragraph(
        xml.as_bytes(),
        &current,
        &target,
        false,
        &scope,
        part(&scope).as_bytes(),
    )
    .unwrap();
    let output = String::from_utf8(output.unwrap()).unwrap();
    assert!(output.contains(&format!("<w:b/>{SHADOW}<w14:textFill><w14:solidFill>")));
}

#[test]
fn an_element_is_read_by_its_local_names_and_written_with_the_usual_prefix() {
    let raw = SHADOW.replace("w14:", "x:");
    let element = EffectElement::parse(&raw).unwrap();
    assert_eq!(element, EffectElement::parse(SHADOW).unwrap());
    assert_eq!(element.children[0].children[0].get("val"), Some("60000"));
    let mut effects = TextEffects::default();
    effects.set_element(&element).unwrap();
    assert_eq!(effects.element(EffectKind::Shadow), Some(element.clone()));
    let xml = effects.raw(EffectKind::Shadow).unwrap();
    assert_eq!(xml.replacen(DECLARATION, "", 1), SHADOW);
    let mut other = element.clone();
    other.set("bad name", String::new());
    assert!(effects.set_element(&other).is_err());
    other = element;
    other.name = "ligatures".into();
    assert!(effects.set_element(&other).is_err());
    let deep = "<glow>".repeat(65) + &"</glow>".repeat(65);
    for bad in [
        "",
        "<glow>",
        "<glow>text</glow>",
        "<glow a='1' a='2'/>",
        "<w14:glow rad='1'/>",
        "<w14:glow><a:srgbClr/></w14:glow>",
        "<?xml version='1.0'?><glow/>",
        &deep,
    ] {
        assert_eq!(EffectElement::parse(bad), None, "{bad}");
    }
}

#[test]
fn a_prefix_that_the_part_does_not_let_readers_ignore_is_declared_again() {
    let scope = scope(Some("w14"));
    let listed = part(&scope);
    let xml = "<w:r><w:t>x</w:t></w:r>";
    let current = run::parse(xml.as_bytes(), &scope).unwrap();
    let mut target = current.clone();
    target.text_effects.set(glow()).unwrap();
    let write = |part: &str| {
        let output = splice_run(xml.as_bytes(), &current, &target, &scope, part.as_bytes());
        String::from_utf8(output.unwrap().unwrap()).unwrap()
    };
    assert!(!write(&listed).contains("xmlns"));
    let many = listed.replace(r#"Ignorable="w14""#, r#"Ignorable="w15 w14 wp14""#);
    assert!(!write(&many).contains("xmlns"));
    for part in [
        listed.replace(IGNORABLE, ""),
        listed.replace(r#"Ignorable="w14""#, r#"Ignorable="w15""#),
        listed.replace("mc:Ignorable", "w:Ignorable"),
        listed.replace("word/2010/wordml", "word/2012/wordml"),
        String::new(),
    ] {
        let output = write(&part);
        assert!(output.contains(DECLARATION), "{part}");
        assert!(output.contains(IGNORABLE), "{part}");
    }
}
