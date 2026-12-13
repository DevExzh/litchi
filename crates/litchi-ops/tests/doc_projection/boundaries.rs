//! Writer treats word mode as a shared decoration attribute. The expected
//! strike and word flags come from importing the original DOCs. PDF exports
//! distinguish continuous strokes from strokes interrupted by spaces.
use super::fixtures::case;
use litchi_doc::body_text::Story;
use litchi_doc::formatting::{Assignment, RunValue};
use litchi_doc::parts::chp::UnderlineStyle;
use litchi_ops::{Code, Key, open_bytes, props};

const RUN: &str = "/body/p[1]/r[1]";

#[test]
fn generated_indexes_protect_the_preceding_paragraph_including_its_mark() {
    for row in include_str!("field_boundaries.cases").lines() {
        let (name, bytes) = case(row);
        let field = if name.starts_with("DocumentIndex") || name.starts_with("UserIndex") {
            "INDEX"
        } else {
            "TOC"
        };
        let doc = open_bytes(bytes.clone()).unwrap();
        for key in [
            "bold",
            "italic",
            "hidden",
            "underline",
            "highlight",
            "lang.latin",
        ] {
            let v = match key {
                "underline" => "double",
                "highlight" => "cyan",
                "lang.latin" => "fr-FR",
                _ => "false",
            };
            for address in [RUN, "/body/p[1]"] {
                let refused = doc.set(address, props! {Key::wire(key)=>v}).unwrap_err();
                assert_eq!(refused.code(), Code::UnsupportedCapability, "{name} {key}");
                assert!(refused.to_string().contains(field), "{name} {refused}");
            }
        }
        assert!(doc.to_bytes().unwrap() == bytes);
        let src = litchi_doc::Package::from_bytes(&bytes).unwrap();
        let target = src.story_paragraphs(Story::Main).unwrap()[0].target();
        let mut edit = src.edit().unwrap();
        let err = edit
            .set_character_value(target, litchi_doc::body_text::CharacterValue::Size(32))
            .unwrap_err();
        assert!(err.to_string().contains(field), "{name} {err}");
        let err = edit
            .set_paragraph_bold(litchi_core::Position::new(0), true)
            .unwrap_err();
        assert!(err.to_string().contains(field), "{name} {err}");
        assert!(edit.commit().unwrap().patch().is_noop());
        let result = src.edit_with_formatting(
            Default::default(),
            &[Assignment::Run(
                target,
                RunValue::Underline(UnderlineStyle::Double),
            )],
        );
        assert!(
            result.err().is_some_and(|e| e.to_string().contains(field)),
            "{name}"
        );
    }
}

#[test]
fn generated_fields_protect_text_in_the_same_and_preceding_paragraph() {
    // Keep the field structure of the fixture and vary the native FLD
    // type and instruction, as in the Writer-generated index controls.
    for (flt, name) in [
        (8u8, "INDEX"),
        (13, "TOC"),
        (73, "TOA"),
        (33, "PAGE"),
        (59, "MERGEFIELD"),
        (37, "PAGEREF"),
        (12, "SEQ"),
        (3, "REF"),
        (7, "IF"),
        (31, "DATE"),
        (99, "BIBLIOGRAPHY"),
    ] {
        for separator in [13, 11, 12, 32] {
            let mut bytes = include_bytes!("../../../../test-data/ole/doc/hyperlink.doc").to_vec();
            bytes[6872] = separator;
            bytes[3027] = flt;
            for (dest, unit) in bytes[6876..6940]
                .chunks_exact_mut(2)
                .zip(format!(" {name:<31}").encode_utf16())
            {
                dest.copy_from_slice(&unit.to_le_bytes());
            }
            let src = open_bytes(bytes.clone()).unwrap();
            let err = src
                .set(RUN, props! {Key::wire("italic")=>true})
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability, "{name}");
            assert!(err.to_string().contains(name), "{name} {err}");
            assert!(src.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn character_style_and_direct_underline_colour_are_not_independent() {
    for row in include_str!("switches.cases")
        .lines()
        .filter(|s| s.starts_with("switch-") || s.starts_with("order00-"))
    {
        let (name, bytes) = case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        for style in ["single", "double", "wave", "words"] {
            let err = file
                .set(RUN, props! {Key::wire("underline")=>style})
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability, "{name} {style}");
            assert!(
                matches!(
                    err.property_wire(),
                    Some("underlineColor" | "wordMode" | "underline")
                ),
                "{name} {style} {err}"
            );
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn word_mode_transitions_preserve_the_coverage_of_both_strike_types() {
    let mut blocked = 0;
    for row in include_str!("decorations.cases").lines() {
        let (name, bytes) = case(row);
        let mut fields = row.split('\t').skip(3);
        let strike = fields.next().unwrap() != "0";
        let words = fields.next().unwrap() == "1";
        let file = open_bytes(bytes.clone()).unwrap();
        for token in ["words", "single", "none"] {
            let assignment = props! {Key::wire("underline")=>token};
            let outcome = file.set(RUN, assignment.clone());
            if strike && words != (token == "words") {
                let err = outcome.unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedCapability, "{name} {token}");
                assert_eq!(err.property_wire(), Some("wordMode"));
                assert!(file.to_bytes().unwrap() == bytes);
                blocked += 1;
            } else {
                let output = outcome
                    .unwrap_or_else(|e| panic!("{name} {token} {e}"))
                    .to_bytes()
                    .unwrap();
                let opened = open_bytes(output.clone()).unwrap();
                assert!(opened.set(RUN, assignment).unwrap().to_bytes().unwrap() == output);
            }
        }
    }
    assert_eq!(blocked, 14);
}
