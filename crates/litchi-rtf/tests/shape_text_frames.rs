use std::borrow::Cow;

use litchi_rtf::raw::Tree;
use litchi_rtf::{Shape, ShapeType, write::Writer};

fn write(document: &Tree<'_>) -> Vec<u8> {
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(document).unwrap();
    output
}

#[test]
fn parses_real_libreoffice_text_frames_and_round_trips_canonically() {
    let source = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/relsize.rtf"
    );
    let producer = Tree::parse_bytes(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(producer.shapes().len(), 1);
    assert_eq!(producer.shapes()[0].text, "Textbox text.\n");
    assert!(producer.shapes()[0].text_destination_present);

    let mut document =
        Tree::parse(r"{\rtf1 Body}", litchi_rtf::read::OpenOptions::default()).unwrap();
    let shape = Shape::text_box(Cow::Borrowed("Line one\nTabbed\tUnicode 你"));
    document.set_background_shape(shape).unwrap();
    let output = write(&document);
    let serialized = String::from_utf8(output.clone()).unwrap();
    assert!(serialized.contains("{\\shptxt Line one\\par Tabbed\\tab Unicode "));
    let reparsed = Tree::parse_bytes(&output, litchi_rtf::read::OpenOptions::default()).unwrap();
    let text_frame = reparsed.background_shape().unwrap();
    assert_eq!(text_frame.text, "Line one\nTabbed\tUnicode 你");
    assert!(text_frame.text_destination_present);
    assert_eq!(reparsed.text(), "Body");
}

#[test]
fn preserves_empty_presence_and_supports_typed_set_and_clear() {
    let source = r"{\rtf1{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt}}}}";
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert!(document.shapes()[0].text.is_empty());
    assert!(document.shapes()[0].text_destination_present);

    let mut shape = Shape::new(ShapeType::TextBox);
    assert!(shape.set_text(Cow::Borrowed("value")).is_empty());
    assert!(shape.text_destination_present);
    assert_eq!(shape.clear_text(), "value");
    assert!(!shape.text_destination_present);
    assert!(shape.text.is_empty());
}

#[test]
fn retains_formatting_group_text_but_skips_nested_destinations_inertly() {
    let source = concat!(
        r#"{\rtf1 A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}"#,
        r#"{\shptxt before{\b bold}{\*\unknown LEAK}"#,
        r#"{\pict\pngblip 89504e470d0a1a0a}after\par end}}}B}"#,
    );
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(document.text(), "AB");
    assert_eq!(document.shapes()[0].text, "beforeboldafter\nend");
    assert!(document.pictures().is_empty());
}

#[test]
fn rejects_hostile_shape_text_grammar_and_resource_abuse() {
    for source in [
        r"{\rtf1{\shptxt x}}",
        r"{\rtf1{\*\shptxt x}}",
        r"{\rtf1{\shp{\*\shpinst{\shptxt1 x}}}}",
        r"{\rtf1{\shp\shptxt x}}",
        r"{\rtf1{\shp{{\shptxt x}}}}",
        r"{\rtf1{\shp{\*\shpinst{\shptxt x}{\sp{\sn shapeType}{\sv 202}}}}}",
        r"{\rtf1{\shp{\*\shpinst{\shptxt one}}{\shptxt two}}}",
        r"{\rtf1{\shp{\*\shprslt fallback}{\shptxt late}}}",
        "{\\rtf1{\\shp{\\*\\shpinst{\\shptxt\\bin1 x}}}}",
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted malformed {source}"
        );
    }

    let mut nested = r"{\rtf1{\shp{\*\shpinst{\shptxt ".to_string();
    nested.push_str(&"{".repeat(65));
    nested.push('x');
    nested.push_str(&"}".repeat(65));
    nested.push_str("}}}");
    assert!(Tree::parse(&nested, litchi_rtf::read::OpenOptions::default()).is_err());

    let mut document = Tree::parse(r"{\rtf1}", litchi_rtf::read::OpenOptions::default()).unwrap();
    let mut shape = Shape::new(ShapeType::TextBox);
    shape.set_text(Cow::Owned("x".repeat(16 * 1_048_576 + 1)));
    assert!(document.set_background_shape(shape).is_err());
}
#[test]
fn shape_text_baseline_controls_are_ignored() {
    // Shape text is read as plain text: baseline controls are ignored and
    // recorded, and every run's text is kept.
    for source in [
        r#"{\rtf1{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \super One\nosupersub Two}}}}"#,
        r#"{\rtf1{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \up2 One\dn2 Two}}}}"#,
        r#"{\rtf1{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \aup2 One\aup4 Two}}}}"#,
        r#"{\rtf1{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \adn2 One\adn4 Two}}}}"#,
    ] {
        let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
        assert_eq!(document.shapes()[0].text, "OneTwo");
        assert!(document.tolerance_report().iter().any(|tolerated| {
            tolerated.defect
                == litchi_rtf::leniency::Defect::from(
                    litchi_rtf::leniency::DestinationDefect::MixedStoryBaseline,
                )
        }));
    }
}
