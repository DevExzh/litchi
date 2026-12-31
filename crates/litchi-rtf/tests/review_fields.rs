//! The instruction owns the field, independently of its cached result.
use litchi_rtf::Package;

#[test]
fn deleted_instructions_leave_no_live_fields_or_targets() {
    let deleted = r#"{\field{\*\fldinst {\deleted\revauthdel1 HYPERLINK "http://example.org/deleted"}}{\fldrslt {\deleted Old}}}"#;
    for story in [
        "A@B",
        r"{\header A@B}Body",
        r"{\footer A@B}Body",
        r"A{\footnote @}B",
        r"A{\footnote\ftnalt @}B",
        r"\trowd\cellx1200\pard\intbl A@B\cell\row",
    ] {
        let input = format!(r"{{\rtf1\ansi {}}}", story.replace('@', deleted));
        let p = Package::from_bytes(input.as_bytes()).unwrap();
        assert!(p.fields().is_empty(), "{story}");
        assert_eq!(p.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn a_deleted_field_owns_its_nested_results_and_payloads() {
    let s=br#"{\rtf1 A{\field{\*\fldinst {\deleted QUOTE value}}{\fldrslt {\field{\*\fldinst PAGE}{\fldrslt 99}}{\pict\pngblip 0011}{\object{\*\objclass P}{\result Old}}}}{\field{\*\fldinst {\deleted FORMTEXT}{\*\formfield\fftype0{\*\ffname Hidden}}}{\fldrslt Hidden}}B}"#;
    let p = Package::from_bytes(s).unwrap();
    assert_eq!(p.text(), "AB");
    assert!(p.fields().is_empty() && p.raw().form_fields().is_empty());
    assert!(p.pictures().is_empty() && p.objects().is_empty());
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn partial_instructions_and_nested_results_follow_their_own_scope() {
    let s=br#"{\rtf1 A{\field{\*\fldinst HYPERLINK "https://example.org/{\deleted Old}Keep"}{\fldrslt Link}}{\field{\*\fldinst {\deleted PAGE} NUMPAGES}{\fldrslt 99}}{\field{\*\fldinst QUOTE x}{\fldrslt X{\field{\*\fldinst {\deleted PAGE}}{\fldrslt 77}}Y}}B}"#;
    let p = Package::from_bytes(s).unwrap();
    assert_eq!(p.fields().len(), 2);
    assert_eq!(
        p.fields()[0].hyperlink().unwrap().external_target(),
        Some("https://example.org/Keep")
    );
    assert_eq!(p.fields()[1].result, "XY");
    assert!(p.fields()[1].result_events.is_empty());
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn link_text_uses_the_font_of_each_visible_and_removed_run() {
    let input=br#"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset204 Arial Cyr;}}A{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt {\f1 \'ff{\deleted \'fe}{\f0 \'ff}\'ff}}}B}"#;
    let file = Package::from_bytes(input).unwrap();
    assert_eq!(file.fields()[0].result, "яÿя");
    assert_eq!(
        file.story_deletions(litchi_rtf::review::DeletionStory::Field(0))[0].text,
        "ю"
    );
}

#[test]
fn a_late_deleted_instruction_cannot_publish_a_nested_link() {
    let s=br#"{\rtf1 A{\field{\fldrslt {\field{\*\fldinst HYPERLINK "https://example.org/Old"}{\fldrslt Gone}}}{\*\fldinst {\deleted QUOTE value}}}B}"#;
    let p = Package::from_bytes(s).unwrap();
    assert!(p.fields().is_empty());
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn deleted_fields_inside_an_instruction_cannot_contribute_cached_operands() {
    let s = br#"{\rtf1 A{\field{\*\fldinst HYPERLINK "https://example.org/{\field{\*\fldinst {\deleted DATE}}{\fldrslt Old}}Keep"}{\fldrslt Link}}B}"#;
    let file = Package::from_bytes(s).unwrap();
    assert_eq!(file.fields().len(), 1);
    assert_eq!(
        file.fields()[0].hyperlink().unwrap().external_target(),
        Some("https://example.org/Keep")
    );
    assert_eq!(file.to_bytes().unwrap(), s);
}

#[test]
fn a_missing_author_on_a_deleted_field_does_not_block_the_document() {
    let s = br"{\rtf1 A{\field{\*\fldinst {\deleted\revauthdel-1 DATE}}{\fldrslt Old}}B}";
    let p = Package::from_bytes(s).unwrap();
    assert_eq!(p.text(), "AB");
    assert_eq!(p.revisions()[0].content, "Old");
    assert!(!p.tolerance_report().is_clean());
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn passive_stories_do_not_publish_the_cache_of_a_deleted_field() {
    let field =
        r#"{\field{\*\fldinst {\deleted HYPERLINK "https://example.org"}}{\fldrslt Hidden}}"#;
    let source = concat!(
        r"{\rtf1 A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt One@Two}}}",
        r"{\*\do\dptxbx{\dptxbxtext Three@Four}}",
        r"{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation Five@Six}",
        r"{\deleted{\*\atnid B}{\*\atnauthor Bob}\chatn{\*\annotation {\field{\*\fldinst PAGE}{\fldrslt 9}}}}B}",
    )
    .replace('@', field);
    let p = Package::from_bytes(source.as_bytes()).unwrap();
    assert_eq!(p.shapes()[0].text, "OneTwo");
    assert_eq!(p.raw().legacy_text_boxes()[0].text, "ThreeFour");
    assert_eq!(p.annotations().len(), 1);
    assert_eq!(p.annotations()[0].text, "FiveSix");
    assert!(p.fields().is_empty());
    assert!(p.deletion_warning().is_some());
    assert_eq!(p.to_bytes().unwrap(), source.as_bytes());
}
