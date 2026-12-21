//! Behavioral tests for the paragraph and run facade.

use crate::UnderlineStyle;
use crate::color::Theme;
use litchi_core::VerticalPosition;

use super::*;

#[test]
fn test_run_text_extraction() {
    let xml = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:t>Hello, World!</w:t>
        </w:r>"#;

    let run = Run::new(xml.to_vec());
    let text = run.text().unwrap();
    assert_eq!(text, "Hello, World!");
}

#[test]
fn extracts_decoded_word_text_and_special_characters() {
    let xml = br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:r><w:t xml:space="preserve">  A &amp; B &lt; C &#x1F600;  </w:t></w:r>
            <w:r><w:tab/><w:t/><w:br/><w:cr/><w:noBreakHyphen/><w:softHyphen/><w:t>tail</w:t></w:r>
        </w:p>"#;
    let paragraph = Paragraph::new(xml.to_vec());
    assert_eq!(
        paragraph.text().unwrap(),
        "  A & B < C 😀  \t\n\n‑\u{00ad}tail"
    );
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs[0].text().unwrap(), "  A & B < C 😀  ");
    assert_eq!(runs[1].text().unwrap(), "\t\n\n‑\u{00ad}tail");
}

#[test]
fn runs_resolve_namespace_aliases_and_ignore_lookalikes() {
    let xml = br#"<wp:p xmlns:wp="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:false="urn:not-wordprocessingml">
            <false:r><false:t>ignored outer</false:t></false:r>
            <wp:r><false:t>ignored inner</false:t><false:tab/><false:br/><wp:t>kept</wp:t><wp:tab/></wp:r>
            <wp:r/>
        </wp:p>"#;

    let paragraph = Paragraph::new(xml.to_vec());
    assert_eq!(paragraph.text().unwrap(), "kept\t");
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].text().unwrap(), "kept\t");
    assert_eq!(runs[1].text().unwrap(), "");
}

#[test]
fn runs_accept_the_strict_wordprocessingml_namespace() {
    let xml = br#"<s:p xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main">
            <s:r><s:t>strict</s:t></s:r>
        </s:p>"#;

    let paragraph = Paragraph::new(xml.to_vec());
    assert_eq!(paragraph.text().unwrap(), "strict");
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs.len(), 1);
    assert_eq!(runs[0].text().unwrap(), "strict");
}

#[test]
fn runs_accept_fragments_with_an_inherited_namespace_binding() {
    let xml = br#"<wp:p><wp:r><wp:t>inherited</wp:t></wp:r></wp:p>"#;

    let paragraph = Paragraph::new(xml.to_vec());
    assert_eq!(paragraph.text().unwrap(), "inherited");
    let runs = paragraph.runs().unwrap();
    assert_eq!(runs.len(), 1);
    assert_eq!(runs[0].text().unwrap(), "inherited");
}

#[test]
fn inlines_preserve_every_direct_paragraph_child_in_order() {
    let xml = br#"<wp:p xmlns:wp="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:x="urn:future"><wp:pPr><wp:keepNext/></wp:pPr><wp:r><wp:t>typed</wp:t></wp:r><wp:hyperlink wp:anchor="target"><wp:r><wp:t>link</wp:t></wp:r></wp:hyperlink><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><x:future x:value="1"/></wp:p>"#;
    let paragraph = Paragraph::new(xml.to_vec());
    let inlines = paragraph.inlines().unwrap();

    assert_eq!(inlines.len(), 4);
    assert!(matches!(&inlines[0], Inline::Run(run) if run.text().unwrap() == "typed"));
    assert!(
        matches!(&inlines[1], Inline::Unknown(value) if value.xml_bytes() == br#"<wp:hyperlink wp:anchor="target"><wp:r><wp:t>link</wp:t></wp:r></wp:hyperlink>"#)
    );
    assert!(
        matches!(&inlines[2], Inline::Unknown(value) if value.xml_bytes() == br#"<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"#)
    );
    assert!(
        matches!(&inlines[3], Inline::Unknown(value) if value.xml_bytes() == br#"<x:future x:value="1"/>"#)
    );
}

#[test]
fn inlines_accept_strict_and_inherited_word_prefixes() {
    let strict = Paragraph::new(
        br#"<s:p xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main"><s:r/><s:fldSimple s:instr="DATE"/></s:p>"#
            .to_vec(),
    );
    let strict_inlines = strict.inlines().unwrap();
    assert!(matches!(strict_inlines[0], Inline::Run(_)));
    assert!(matches!(strict_inlines[1], Inline::Unknown(_)));

    let inherited = Paragraph::new(br#"<wp:p><wp:r/><wp:future/></wp:p>"#.to_vec());
    let inherited_inlines = inherited.inlines().unwrap();
    assert!(matches!(inherited_inlines[0], Inline::Run(_)));
    assert!(matches!(inherited_inlines[1], Inline::Unknown(_)));
}

#[test]
fn reads_nested_smart_tags_and_their_typed_metadata() {
    let xml = br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:false="urn:not-wordprocessingml">
            <w:smartTag w:uri="urn:contacts" w:element="person">
                <w:smartTagPr>
                    <w:attr w:uri="urn:meta" w:name="kind" w:val="friend &amp; peer"/>
                </w:smartTagPr>
                <w:r><w:t>A &amp; </w:t></w:r>
                <w:smartTag w:element="givenName">
                    <w:smartTagPr><w:attr w:name="language" w:val="en"/></w:smartTagPr>
                    <w:r><w:t>Bob</w:t></w:r>
                </w:smartTag>
            </w:smartTag>
            <false:smartTag false:element="ignored"><w:r><w:t>not a tag</w:t></w:r></false:smartTag>
            <w:smartTag w:element="empty"/>
        </w:p>"#;

    let paragraph = Paragraph::new(xml.to_vec());
    let tags = paragraph.smart_tags().unwrap();
    assert_eq!(tags.len(), 3);

    assert_eq!(tags[0].uri.as_deref(), Some("urn:contacts"));
    assert_eq!(tags[0].element, "person");
    assert_eq!(tags[0].attributes.len(), 1);
    assert_eq!(tags[0].attributes[0].uri.as_deref(), Some("urn:meta"));
    assert_eq!(tags[0].attributes[0].name, "kind");
    assert_eq!(tags[0].attributes[0].value, "friend & peer");
    assert_eq!(tags[0].text().unwrap(), "A & Bob");

    assert_eq!(tags[1].element, "givenName");
    assert_eq!(tags[1].attributes[0].name, "language");
    assert_eq!(tags[1].text().unwrap(), "Bob");
    assert_eq!(tags[2].element, "empty");
    assert_eq!(tags[2].text().unwrap(), "");

    assert_eq!(paragraph.runs().unwrap().len(), 3);
}

#[test]
fn smart_tags_require_schema_mandated_attributes() {
    let missing_element = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:smartTag><w:r><w:t>invalid</w:t></w:r></w:smartTag></w:p>"#
            .to_vec(),
    );
    assert!(missing_element.smart_tags().is_err());

    let missing_property_value = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:smartTag w:element="person"><w:smartTagPr><w:attr w:name="kind"/></w:smartTagPr></w:smartTag></w:p>"#
            .to_vec(),
    );
    assert!(missing_property_value.smart_tags().is_err());
}

#[test]
fn smart_tags_resolve_inherited_aliases_and_ignore_foreign_metadata() {
    for ns in [
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ] {
        let xml = format!(
            r#"<w:p xmlns:w="{ns}" xmlns:q="{ns}" xmlns:f="urn:foreign"><w:smartTag xmlns:element="urn:namespace" w:element="person" f:element="ignored"><f:smartTagPr><f:attr f:name="wrong" f:val="wrong"/></f:smartTagPr><w:smartTagPr><f:attr w:name="also-wrong" w:val="wrong"/><q:attr xmlns:val="urn:namespace" f:name="ignored" w:name="kind" q:val="correct"/></w:smartTagPr><q:r><q:t>Visible &amp; </q:t></q:r><f:r><f:t>not Word text</f:t></f:r><q:smartTag q:element="nested"><w:r><w:t>nested</w:t></w:r></q:smartTag></w:smartTag></w:p>"#
        );
        let paragraph = Paragraph::new(xml.into_bytes());
        let tags = paragraph.smart_tags().unwrap();
        assert_eq!(tags.len(), 2);
        assert_eq!(tags[0].element, "person");
        assert_eq!(tags[0].attributes.len(), 1);
        assert_eq!(tags[0].attributes[0].name, "kind");
        assert_eq!(tags[0].attributes[0].value, "correct");
        assert_eq!(tags[0].text().unwrap(), "Visible & nested");
        assert_eq!(tags[1].element, "nested");
        assert_eq!(tags[1].text().unwrap(), "nested");
    }
}

#[test]
fn smart_tag_namespace_capture_does_not_leak_empty_sibling_rebindings() {
    let p = Paragraph::new(br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:smartTag xmlns:q="urn:foreign" w:element="empty"/><q:smartTag q:element="real"><w:r><w:t>kept</w:t></w:r></q:smartTag></w:p>"#.to_vec());
    let tags = p.smart_tags().unwrap();
    assert_eq!(tags.len(), 2);
    assert_eq!(tags[0].element, "empty");
    assert_eq!(tags[0].text().unwrap(), "");
    assert_eq!(tags[1].element, "real");
    assert_eq!(tags[1].text().unwrap(), "kept");
}

#[test]
fn runs_reject_unterminated_run_xml() {
    let xml = br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>truncated</w:t>"#;
    let paragraph = Paragraph::new(xml.to_vec());
    assert!(paragraph.text().is_err());
    assert!(paragraph.runs().is_err());
}

#[test]
fn optimized_run_extraction_matches_text_and_reads_qualified_properties() {
    let run = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:rPr><w:b w:val="0"/><w:i w:val="on"/><w:strike/><w:u w:val="dashLongHeavy"/><w:vertAlign w:val="superscript"/></w:rPr>
                <w:t xml:space="preserve"> A &amp; <![CDATA[B < C]]> &#x1F600; </w:t><w:t/>
                <w:tab/><w:br/><w:cr/><w:noBreakHyphen/><w:softHyphen/><w:t>tail</w:t>
            </w:r>"#
            .to_vec(),
    );

    let expected_text = " A & B < C 😀 \t\n\n‑\u{00ad}tail";
    let (text, properties) = run.get_text_and_properties().unwrap();
    assert_eq!(text, expected_text);
    assert_eq!(text, run.text().unwrap());
    assert_eq!(properties.bold, Some(false));
    assert_eq!(properties.italic, Some(true));
    assert_eq!(properties.strikethrough, Some(true));
    assert_eq!(properties.underline, Some(UnderlineStyle::DashLongHeavy));
    assert_eq!(
        properties.vertical_position,
        Some(VerticalPosition::Superscript)
    );

    let properties_only = run.get_properties().unwrap();
    assert_eq!(properties_only.bold, properties.bold);
    assert_eq!(properties_only.italic, properties.italic);
    assert_eq!(properties_only.strikethrough, properties.strikethrough);
    assert_eq!(properties_only.underline, properties.underline);
    assert_eq!(
        properties_only.vertical_position,
        properties.vertical_position
    );
    assert_eq!(run.bold().unwrap(), Some(false));
    assert_eq!(run.italic().unwrap(), Some(true));
    assert_eq!(
        run.underline_style().unwrap(),
        Some(UnderlineStyle::DashLongHeavy)
    );
    assert_eq!(
        run.vertical_position().unwrap(),
        properties.vertical_position
    );
}

#[test]
fn reads_every_wordprocessingml_underline_pattern() {
    let patterns = [
        ("none", UnderlineStyle::None),
        ("single", UnderlineStyle::Single),
        ("words", UnderlineStyle::Words),
        ("double", UnderlineStyle::Double),
        ("thick", UnderlineStyle::Thick),
        ("dotted", UnderlineStyle::Dotted),
        ("dottedHeavy", UnderlineStyle::DottedHeavy),
        ("dash", UnderlineStyle::Dashed),
        ("dashedHeavy", UnderlineStyle::DashedHeavy),
        ("dashLong", UnderlineStyle::DashLong),
        ("dashLongHeavy", UnderlineStyle::DashLongHeavy),
        ("dotDash", UnderlineStyle::DotDash),
        ("dashDotHeavy", UnderlineStyle::DashDotHeavy),
        ("dotDotDash", UnderlineStyle::DotDotDash),
        ("dashDotDotHeavy", UnderlineStyle::DashDotDotHeavy),
        ("wave", UnderlineStyle::Wave),
        ("wavyHeavy", UnderlineStyle::WavyHeavy),
        ("wavyDouble", UnderlineStyle::WavyDouble),
    ];

    for (value, expected) in patterns {
        let run = Run::new(
            format!(
                r#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:val="{value}"/></w:rPr></w:r>"#
            )
            .into_bytes(),
        );
        assert_eq!(run.underline_style().unwrap(), Some(expected));
        assert_eq!(run.get_properties().unwrap().underline, Some(expected));
        assert_eq!(
            run.underline().unwrap(),
            Some(expected != UnderlineStyle::None)
        );
    }

    let implicit_single = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u/></w:rPr></w:r>"#
            .to_vec(),
    );
    assert_eq!(
        implicit_single.underline_style().unwrap(),
        Some(UnderlineStyle::Single)
    );
    let inherited = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr/></w:r>"#
            .to_vec(),
    );
    assert_eq!(inherited.underline().unwrap(), None);
}

#[test]
fn reads_complete_underline_metadata_namespace_aware() {
    let strict = Run::new(
        br#"<s:r xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:false="urn:not-wordprocessingml"><s:rPr><false:u false:val="double"/><s:u s:val="wavyDouble" s:color="A0b1C2" s:themeColor="accent4" s:themeTint="0a" s:themeShade="FF"/></s:rPr></s:r>"#
            .to_vec(),
    );
    assert_eq!(
        strict.underline_formatting().unwrap(),
        Some(RunUnderline {
            style: UnderlineStyle::WavyDouble,
            color: Some(RunUnderlineColor::Rgb([0xA0, 0xB1, 0xC2])),
            theme_color: Some(Theme::Accent4),
            theme_tint: Some(0x0A),
            theme_shade: Some(0xFF),
        })
    );

    let inherited =
        Run::new(br#"<q:r><q:rPr><q:u q:val="words" q:color="auto"/></q:rPr></q:r>"#.to_vec());
    assert_eq!(
        inherited.underline_formatting().unwrap(),
        Some(RunUnderline {
            style: UnderlineStyle::Words,
            color: Some(RunUnderlineColor::Auto),
            theme_color: None,
            theme_tint: None,
            theme_shade: None,
        })
    );
}

#[test]
fn rejects_invalid_or_duplicate_underline_properties() {
    for xml in [
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:val="triple"/></w:rPr></w:r>"#.as_slice(),
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:color="12345"/></w:rPr></w:r>"#.as_slice(),
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:themeColor="accent7"/></w:rPr></w:r>"#.as_slice(),
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u w:themeTint="000"/></w:rPr></w:r>"#.as_slice(),
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:u/><w:u/></w:rPr></w:r>"#.as_slice(),
    ] {
        assert!(Run::new(xml.to_vec()).underline_formatting().is_err());
    }
}

#[test]
fn rejects_unknown_entities_in_word_text() {
    let run = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:t>&unknown;</w:t></w:r>"#
            .to_vec(),
    );
    assert!(run.text().is_err());
    assert!(run.get_text_and_properties().is_err());
}

#[test]
fn omml_equations_preserve_inline_and_display_xml_exactly() {
    let xml = br#"<wp:p xmlns:wp="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:false="urn:not-omml">
            <wp:r>
                <m:oMath data-id="1"><m:r><wp:rPr/><m:t><![CDATA[x < y]]></m:t></m:r></m:oMath>
                <q:oMath q:id="2"/>
            </wp:r>
            <m:oMathPara><q:oMath><q:r/></q:oMath></m:oMathPara>
            <false:oMath>ignored</false:oMath>
        </wp:p>"#;
    let paragraph = Paragraph::new(xml.to_vec());

    assert_eq!(
        paragraph.omml_equations().unwrap(),
        vec![
            r#"<m:oMath data-id="1"><m:r><wp:rPr/><m:t><![CDATA[x < y]]></m:t></m:r></m:oMath>"#,
            r#"<q:oMath q:id="2"/>"#,
        ]
    );
    assert_eq!(
        paragraph.paragraph_level_equations().unwrap(),
        vec!["<q:oMath><q:r/></q:oMath>"]
    );
    assert_eq!(
        paragraph.runs().unwrap()[0].omml_equation().unwrap(),
        Some(
            r#"<m:oMath data-id="1"><m:r><wp:rPr/><m:t><![CDATA[x < y]]></m:t></m:r></m:oMath>"#
                .to_string()
        )
    );
    let inline = paragraph.inline_office_math().unwrap();
    assert_eq!(inline.len(), 2);
    // Typed fragments retain all source bindings, including the Word prefix
    // used by properties inside a math run. Raw getters above remain exact.
    assert!(
        inline[0]
            .xml()
            .contains(r#"xmlns:wp="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#)
    );
    for math in [&inline[1], &paragraph.display_office_math().unwrap()[0]] {
        assert!(
            math.xml().contains(
                r#"xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/math""#
            )
        );
        assert!(math.xml().starts_with("<q:oMath"));
    }
    assert!(inline[1].xml().contains(r#"q:id="2""#));
    assert!(
        paragraph.display_office_math().unwrap()[0]
            .xml()
            .ends_with("<q:r/></q:oMath>")
    );
}

#[test]
fn omml_equations_accept_strict_and_inherited_prefixes() {
    let strict = Paragraph::new(
        br#"<s:p xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:math="http://purl.oclc.org/ooxml/officeDocument/math"><s:r><math:oMath><math:r/></math:oMath></s:r></s:p>"#
            .to_vec(),
    );
    assert_eq!(
        strict.omml_equations().unwrap(),
        vec!["<math:oMath><math:r/></math:oMath>"]
    );

    let inherited = Run::new(br#"<w:r><m:oMath><m:r/></m:oMath></w:r>"#.to_vec());
    assert_eq!(
        inherited.omml_equation().unwrap().as_deref(),
        Some("<m:oMath><m:r/></m:oMath>")
    );

    let inherited_default = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:r><oMath><r/></oMath></w:r></w:p>"#
            .to_vec(),
    );
    let default_math = inherited_default.inline_office_math().unwrap();
    assert!(
        default_math[0]
            .xml()
            .contains(r#"xmlns="http://schemas.openxmlformats.org/officeDocument/2006/math""#)
    );
    assert!(default_math[0].xml().ends_with("<r/></oMath>"));
    assert!(
        strict.inline_office_math().unwrap()[0]
            .xml()
            .contains(r#"xmlns:math="http://purl.oclc.org/ooxml/officeDocument/math""#)
    );

    let foreign =
        Run::new(br#"<w:r xmlns:m="urn:not-omml"><m:oMath><m:r/></m:oMath></w:r>"#.to_vec());
    assert_eq!(foreign.omml_equation().unwrap(), None);
}

#[test]
fn omml_equations_reject_malformed_xml() {
    let paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:r><m:oMath><m:r/></w:r></w:p>"#
            .to_vec(),
    );
    assert!(paragraph.omml_equations().is_err());
    assert!(paragraph.paragraph_level_equations().is_err());
}

#[test]
fn omml_uses_math_paragraph_ancestry_and_retains_source_namespace_context() {
    let xml = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:q="http://purl.oclc.org/ooxml/officeDocument/math" xmlns:m="urn:foreign"><w:body><w:p><q:oMath/><w:ins><q:oMath><q:r/></q:oMath></w:ins><q:oMathPara><q:oMath/><q:oMath/></q:oMathPara><m:oMath/><m:oMathPara><q:oMath/></m:oMathPara></w:p></w:body></w:document>"#;
    let start = xml.windows(5).position(|bytes| bytes == b"<w:p>").unwrap();
    let end = xml.windows(6).position(|bytes| bytes == b"</w:p>").unwrap() + 6;
    let namespaces = std::sync::Arc::from([
        (
            Some(b"w".to_vec()),
            b"http://schemas.openxmlformats.org/wordprocessingml/2006/main".to_vec(),
        ),
        (
            Some(b"q".to_vec()),
            b"http://purl.oclc.org/ooxml/officeDocument/math".to_vec(),
        ),
        (Some(b"m".to_vec()), b"urn:foreign".to_vec()),
    ]);
    let paragraph = Paragraph::from_arc_range_with_context(
        std::sync::Arc::new(xml.to_vec()),
        start.try_into().unwrap(),
        (end - start).try_into().unwrap(),
        namespaces,
    );
    assert_eq!(
        paragraph.omml_equations().unwrap(),
        ["<q:oMath/>", "<q:oMath><q:r/></q:oMath>", "<q:oMath/>"]
    );
    assert_eq!(
        paragraph.paragraph_level_equations().unwrap(),
        ["<q:oMath/>", "<q:oMath/>"]
    );
    for equation in paragraph
        .inline_office_math()
        .unwrap()
        .into_iter()
        .chain(paragraph.display_office_math().unwrap())
    {
        assert!(
            equation
                .xml()
                .contains(r#"xmlns:q="http://purl.oclc.org/ooxml/officeDocument/math""#)
        );
        assert!(equation.xml().contains(r#"xmlns:m="urn:foreign""#));
    }
}

#[test]
fn omml_scan_handles_bom_and_bounds_nesting() {
    let paragraph = Paragraph::new(
        b"\xef\xbb\xbf<w:p><m:oMath/><m:oMathPara><m:oMath/></m:oMathPara></w:p>".to_vec(),
    );
    assert_eq!(paragraph.omml_equations().unwrap(), ["<m:oMath/>"]);
    assert_eq!(
        paragraph.paragraph_level_equations().unwrap(),
        ["<m:oMath/>"]
    );
    for xml in [
        format!(
            "<w:p>{}<m:oMath/>{}</w:p>",
            "<w:ins>".repeat(128),
            "</w:ins>".repeat(128)
        ),
        "<w:p><m:oMathPara><m:oMath/>".into(),
    ] {
        let paragraph = Paragraph::new(xml.into_bytes());
        assert!(paragraph.inline_office_math().is_err());
        assert!(paragraph.display_office_math().is_err());
    }
}

#[test]
fn test_run_bold() {
    let xml = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:rPr><w:b/></w:rPr>
            <w:t>Bold text</w:t>
        </w:r>"#;

    let run = Run::new(xml.to_vec());
    assert!(run.bold().unwrap().unwrap_or(false));
}

#[test]
fn test_run_italic() {
    let xml = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:rPr><w:i/></w:rPr>
            <w:t>Italic text</w:t>
        </w:r>"#;

    let run = Run::new(xml.to_vec());
    assert!(run.italic().unwrap().unwrap_or(false));
}

#[test]
fn parses_typed_run_breaks_and_rendered_hints() {
    let xml = br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:t>Before</w:t><w:br/><w:br w:type="page"/><w:br w:type="column" w:clear="all"/>
            <w:br w:type="textWrapping" w:clear="left"></w:br>
            <w:lastRenderedPageBreak/><w:lastRenderedPageBreak></w:lastRenderedPageBreak>
        </w:r>"#;
    let run = Run::new(xml.to_vec());
    assert_eq!(
        run.breaks().unwrap().as_slice(),
        [
            RunBreak::default(),
            RunBreak {
                break_type: RunBreakType::Page,
                clear: RunBreakClear::None,
            },
            RunBreak {
                break_type: RunBreakType::Column,
                clear: RunBreakClear::All,
            },
            RunBreak {
                break_type: RunBreakType::TextWrapping,
                clear: RunBreakClear::Left,
            },
        ]
    );
    assert_eq!(run.last_rendered_page_break_count().unwrap(), 2);
    assert_eq!(run.text().unwrap(), "Before\n\n\n\n");
}

#[test]
fn rejects_invalid_run_break_enums() {
    let invalid_type = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:br w:type="section"/></w:r>"#
            .to_vec(),
    );
    assert!(invalid_type.breaks().is_err());

    let invalid_clear = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:br w:clear="center"/></w:r>"#
            .to_vec(),
    );
    assert!(invalid_clear.breaks().is_err());
}

#[test]
fn reads_direct_paragraph_division_ids_namespace_aware() {
    let paragraph = Paragraph::new(
        br#"<q:p xmlns:q="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:false="urn:not-wordprocessingml"><q:pPr><false:divId false:val="9"/><q:divId q:val=" +123456789012345678901234567890 "/></q:pPr><q:r><q:t>text</q:t></q:r></q:p>"#
            .to_vec(),
    );
    assert_eq!(
        paragraph.division_id().unwrap().as_deref(),
        Some("+123456789012345678901234567890")
    );

    let inherited = Paragraph::new(br#"<q:p><q:pPr><q:divId q:val="-7"/></q:pPr></q:p>"#.to_vec());
    assert_eq!(inherited.division_id().unwrap().as_deref(), Some("-7"));

    let invalid = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:divId w:val="1.5"/></w:pPr></w:p>"#
            .to_vec(),
    );
    assert!(invalid.division_id().is_err());
}

#[test]
fn parses_typed_paragraph_spacing_attributes() {
    let paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:before="240" w:beforeLines="100" w:beforeAutospacing="off" w:after="120" w:afterLines="-25" w:afterAutospacing="on" w:line="-20" w:lineRule="exact"/></w:pPr><w:r><w:t>body</w:t></w:r></w:p>"#.to_vec(),
    );

    assert_eq!(
        paragraph.spacing().unwrap(),
        Some(ParagraphSpacing {
            before: Some(240),
            before_lines: Some(100),
            before_auto_spacing: Some(false),
            after: Some(120),
            after_lines: Some(-25),
            after_auto_spacing: Some(true),
            line: Some(-20),
            line_rule: Some(LineSpacingRule::Exact),
        })
    );
}

#[test]
fn rejects_invalid_paragraph_spacing_tokens_and_measurements() {
    for xml in [
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:before="-1"/></w:pPr></w:p>"#.as_slice(),
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:line="2147483648"/></w:pPr></w:p>"#.as_slice(),
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:lineRule="exactly"/></w:pPr></w:p>"#.as_slice(),
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing w:beforeAutospacing="maybe"/></w:pPr></w:p>"#.as_slice(),
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:spacing/><w:spacing/></w:pPr></w:p>"#.as_slice(),
    ] {
        assert!(Paragraph::new(xml.to_vec()).spacing().is_err());
    }
}

#[test]
fn edits_typed_spacing_preserving_runs_and_paragraph_properties() {
    let mut paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext/></w:pPr><w:r><w:t>body</w:t></w:r></w:p>"#.to_vec(),
    );

    paragraph
        .set_spacing(Some(ParagraphSpacing {
            before: Some(240),
            line: Some(276),
            line_rule: Some(LineSpacingRule::Auto),
            ..ParagraphSpacing::default()
        }))
        .unwrap();
    assert_eq!(paragraph.spacing().unwrap().unwrap().before, Some(240));
    assert_eq!(paragraph.spacing().unwrap().unwrap().line, Some(276));
    assert_eq!(paragraph.style_id().unwrap().as_deref(), Some("Heading1"));
    assert_eq!(paragraph.text().unwrap(), "body");
    assert_eq!(paragraph.runs().unwrap().len(), 1);

    paragraph.set_spacing(None).unwrap();
    assert_eq!(paragraph.spacing().unwrap(), None);
    assert_eq!(paragraph.style_id().unwrap().as_deref(), Some("Heading1"));
    assert_eq!(paragraph.text().unwrap(), "body");
}

#[test]
fn edits_spacing_in_inherited_namespace_fragments_without_copying_runs() {
    let mut paragraph = Paragraph::new(br#"<q:p><q:r><q:t>body</q:t></q:r></q:p>"#.to_vec());

    paragraph
        .set_spacing(Some(ParagraphSpacing {
            after: Some(120),
            ..ParagraphSpacing::default()
        }))
        .unwrap();
    assert_eq!(paragraph.spacing().unwrap().unwrap().after, Some(120));
    assert_eq!(paragraph.text().unwrap(), "body");

    paragraph.set_spacing(None).unwrap();
    assert_eq!(paragraph.spacing().unwrap(), None);
    assert_eq!(paragraph.text().unwrap(), "body");
}

#[test]
fn run_contents_preserve_source_order_and_unknown_xml() {
    let run = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:b/></w:rPr><w:t>A</w:t><w:tab/><w:br w:type="page"/><w:cr/><w:noBreakHyphen/><w:softHyphen/><w:drawing><wp:inline><wp:extent cx="100" cy="200"/><wp:docPr name="logo" descr="alt"/><pic:blipFill><a:blip r:embed="rId7"/></pic:blipFill></wp:inline></w:drawing><w:footnoteReference w:id="12"/><w:endnoteReference w:id="34"/><w:footnoteRef/><w:endnoteRef/><w:continuationSeparator/></w:r>"#
            .to_vec(),
    );

    let contents = run.contents().unwrap();
    assert_eq!(contents.len(), 12);
    assert!(matches!(&contents[0], RunContent::Text(text) if text == "A"));
    assert!(matches!(contents[1], RunContent::Tab));
    assert!(matches!(
        contents[2],
        RunContent::Break(RunBreak {
            break_type: RunBreakType::Page,
            clear: RunBreakClear::None
        })
    ));
    assert!(matches!(contents[3], RunContent::CarriageReturn));
    assert!(matches!(contents[4], RunContent::NoBreakHyphen));
    assert!(matches!(contents[5], RunContent::SoftHyphen));
    assert!(matches!(&contents[6], RunContent::Image(image) if image.r_embed() == "rId7"));
    assert!(matches!(contents[7], RunContent::FootnoteReference(12)));
    assert!(matches!(contents[8], RunContent::EndnoteReference(34)));
    assert!(matches!(contents[9], RunContent::FootnoteMark));
    assert!(matches!(contents[10], RunContent::EndnoteMark));
    assert!(matches!(
        &contents[11],
        RunContent::Unknown(unknown)
            if unknown.xml_bytes() == br#"<w:continuationSeparator/>"#
    ));
}

#[test]
fn run_contents_type_embedded_ole_objects() {
    let run = Run::new(
        br##"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:t>before</w:t><w:object><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" filled="f" stroked="f"/><v:shape id="_x0000_i1025" type="#_x0000_t75" alt="equation one" style="width:16.7pt;height:14pt" o:ole=""><v:imagedata r:id="rId7" o:title="equation title"/></v:shape><o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1468075725" r:id="rId8"/></w:object></w:r>"##
            .to_vec(),
    );

    let contents = run.contents().unwrap();
    assert_eq!(contents.len(), 2);
    assert!(matches!(&contents[0], RunContent::Text(text) if text == "before"));
    let RunContent::EmbeddedObject(object) = &contents[1] else {
        panic!("expected a typed embedded object");
    };
    assert_eq!(object.prog_id(), Some("Equation.DSMT4"));
    assert_eq!(object.object_type(), Some("Embed"));
    assert_eq!(object.draw_aspect(), Some("Content"));
    assert_eq!(object.ole_r_id(), Some("rId8"));
    let preview = object.preview_image().expect("preview image");
    assert_eq!(preview.r_embed(), "rId7");
    assert_eq!(preview.description(), "equation one");
    assert_eq!(preview.name(), "equation title");
}

#[test]
fn run_contents_keep_unmodeled_objects_opaque() {
    let run = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:object><v:shape id="plain"/></w:object></w:r>"#
            .to_vec(),
    );

    let contents = run.contents().unwrap();
    assert_eq!(contents.len(), 1);
    assert!(matches!(
        &contents[0],
        RunContent::Unknown(unknown)
            if unknown.xml_bytes() == br#"<w:object><v:shape id="plain"/></w:object>"#
    ));
}

#[test]
fn run_contents_type_floating_drawing_images() {
    let run = Run::new(
        br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:drawing><wp:anchor simplePos="0" behindDoc="0"><wp:extent cx="304800" cy="342900"/><wp:docPr id="1" name="logo"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
            .to_vec(),
    );

    let contents = run.contents().unwrap();
    assert_eq!(contents.len(), 1);
    assert!(matches!(
        &contents[0],
        RunContent::Image(image)
            if image.r_embed() == "rId5" && image.width_emu() == 304800 && image.name() == "logo"
    ));
}

#[test]
fn inlines_type_bookmark_boundaries() {
    let paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bookmarkStart w:id="0" w:name="_GoBack"></w:bookmarkStart><w:r><w:t>text</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>"#
            .to_vec(),
    );

    let inlines = paragraph.inlines().unwrap();
    assert_eq!(inlines.len(), 3);
    assert!(matches!(
        &inlines[0],
        Inline::BookmarkStart(bookmark) if bookmark.id() == 0 && bookmark.name() == "_GoBack"
    ));
    assert!(matches!(&inlines[1], Inline::Run(run) if run.text().unwrap() == "text"));
    assert!(matches!(inlines[2], Inline::BookmarkEnd(0)));
}

#[test]
fn inlines_keep_bookmarks_without_ids_opaque() {
    let paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bookmarkStart w:name="lonely"/><w:bookmarkEnd/></w:p>"#
            .to_vec(),
    );

    let inlines = paragraph.inlines().unwrap();
    assert_eq!(inlines.len(), 2);
    assert!(matches!(
        &inlines[0],
        Inline::Unknown(value)
            if value.xml_bytes() == br#"<w:bookmarkStart w:name="lonely"/>"#
    ));
    assert!(matches!(
        &inlines[1],
        Inline::Unknown(value) if value.xml_bytes() == br#"<w:bookmarkEnd/>"#
    ));
}

#[test]
fn nested_hyperlinks_keep_their_own_targets_and_edit_boundaries() {
    use crate::document::raw::{Limits, Tree};
    use litchi_core::Position;

    let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:hyperlink w:anchor="outer"><w:r><w:t>a</w:t></w:r>
            <w:hyperlink w:anchor="inner"><w:r><w:t>b</w:t></w:r></w:hyperlink>
            <w:r><w:t>c</w:t></w:r></w:hyperlink></w:p>"#;
    let paragraph = Paragraph::new(xml.as_bytes().to_vec());
    let relationships = litchi_opc::rel::Relationships::new("/word/document.xml".to_owned());
    let links = paragraph.hyperlinks(&relationships).unwrap();
    assert_eq!(links.len(), 2);
    assert_eq!(links[0].anchor(), Some("outer"));
    assert_eq!(links[0].text(), "ac");
    assert_eq!(links[1].anchor(), Some("inner"));
    assert_eq!(links[1].text(), "b");
    let inlines = paragraph
        .inlines_with_relationships(&relationships)
        .unwrap();
    let [Inline::Hyperlink(link)] = &inlines[..] else {
        panic!("expected one direct hyperlink")
    };
    assert_eq!(link.link().anchor(), Some("outer"));
    assert_eq!(link.runs().len(), 2);
    assert!(link.has_unmodeled_content());
    let [(1, nested)] = link.nested_hyperlinks() else {
        panic!("expected a child after the first run")
    };
    assert_eq!(nested.link().anchor(), Some("inner"));
    assert_eq!(nested.runs()[0].text().unwrap(), "b");

    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{xml}</w:body></w:document>"#
    );
    let limits = Limits::default();
    let mut edit = Tree::from_xml(document.as_bytes().to_vec(), limits).unwrap();
    assert!(
        edit.replace_hyperlink_text(Position::new(0), Position::new(0), "replacement")
            .is_err()
    );
    assert_eq!(edit.to_bytes(limits).unwrap(), document.as_bytes());
}

#[test]
fn relationship_projection_groups_hyperlink_runs_without_exposing_rids() {
    let paragraph = Paragraph::new(
        br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>before</w:t></w:r><w:hyperlink w:anchor="section" w:tooltip="jump" w:tgtFrame="_self" w:docLocation="part"><w:r><w:t>one</w:t></w:r><w:r><w:tab/><w:t>two</w:t></w:r></w:hyperlink><w:bookmarkStart w:id="1" w:name="section"/></w:p>"#
            .to_vec(),
    );
    let relationships = litchi_opc::rel::Relationships::new("/word/document.xml".to_owned());

    let raw = paragraph.inlines().unwrap();
    assert!(matches!(raw[1], Inline::Unknown(_)));
    let resolved = paragraph
        .inlines_with_relationships(&relationships)
        .unwrap();
    assert_eq!(resolved.len(), 3);
    let Inline::Hyperlink(hyperlink) = &resolved[1] else {
        panic!("expected typed hyperlink");
    };
    assert_eq!(hyperlink.link().anchor(), Some("section"));
    assert_eq!(hyperlink.link().tooltip(), Some("jump"));
    assert_eq!(hyperlink.target_frame(), Some("_self"));
    assert_eq!(hyperlink.document_location(), Some("part"));
    assert!(!hyperlink.has_unmodeled_content());
    assert_eq!(hyperlink.runs().len(), 2);
    assert_eq!(hyperlink.runs()[0].text().unwrap(), "one");
    assert!(matches!(
        hyperlink.runs()[1].contents().unwrap().as_slice(),
        [RunContent::Tab, RunContent::Text(text)] if text == "two"
    ));
    assert!(matches!(
        &resolved[2],
        Inline::BookmarkStart(bookmark) if bookmark.id() == 1 && bookmark.name() == "section"
    ));
}

/// ` n00000=""` to ` n19999=""`, then 20,000 repeats of the last name: a tag
/// quick-xml's checked iterator reads in `O(n²)` when every item is read.
fn repeated_attributes() -> String {
    let mut attributes = String::new();
    for index in 0..20_000 {
        attributes.push_str(&format!(" n{index:05}=\"\""));
    }
    for _ in 0..20_000 {
        attributes.push_str(" n19999=\"\"");
    }
    attributes
}

type RunSummary = (
    Option<bool>,
    Option<bool>,
    Option<bool>,
    Option<VerticalPosition>,
    Option<String>,
    Option<u32>,
);

fn run_properties(properties: &str) -> RunSummary {
    let run = Run::new(
        format!(
            r#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr>{properties}</w:rPr></w:r>"#
        )
        .into_bytes(),
    );
    (
        run.bold().unwrap(),
        run.italic().unwrap(),
        run.strikethrough().unwrap(),
        run.vertical_position().unwrap(),
        run.font_name().unwrap(),
        run.font_size().unwrap(),
    )
}

#[test]
fn repeated_run_property_attributes_keep_their_first_value() {
    let expected = (
        Some(false),
        Some(true),
        Some(false),
        Some(VerticalPosition::Subscript),
        Some("Kept".to_owned()),
        Some(24),
    );
    assert_eq!(
        run_properties(
            r#"<w:rFonts w:ascii="Kept"/><w:b w:val="0"/><w:i w:val="1"/><w:strike w:val="false"/><w:sz w:val="24"/><w:vertAlign w:val="subscript"/>"#
        ),
        expected
    );
    assert_eq!(
        run_properties(
            r#"<w:rFonts w:ascii="Kept" w:ascii="Dropped"/><w:b w:val="0" w:val="1"/><w:i w:val="1" w:val="0"/><w:strike w:val="false" w:val="true"/><w:sz w:val="24" w:val="48"/><w:vertAlign w:val="subscript" w:val="superscript"/>"#
        ),
        expected
    );
    // A first value that is not a vertical position still wins over a later
    // repeat that is one.
    assert_eq!(
        run_properties(r#"<w:vertAlign w:val="baseline" w:val="superscript"/>"#).3,
        None
    );

    let names = repeated_attributes();
    assert_eq!(
        run_properties(&format!(
            r#"<w:rFonts{names} w:ascii="Kept" w:ascii="Dropped"/><w:b{names} w:val="0" w:val="1"/><w:i{names} w:val="1"/><w:strike{names} w:val="false"/><w:sz{names} w:val="24" w:val="48"/><w:vertAlign{names} w:val="subscript" w:val="superscript"/>"#
        )),
        expected
    );
}

#[test]
fn run_property_lookups_without_a_value_read_every_repeated_name() {
    let names = repeated_attributes();
    assert_eq!(
        run_properties(&format!(
            r#"<w:rFonts{names}/><w:b{names}/><w:i{names}/><w:strike{names}/><w:sz{names}/><w:vertAlign{names}/>"#
        )),
        (Some(true), Some(true), Some(true), None, None, None)
    );
}

#[test]
fn retained_run_content_preserves_literal_and_structural_breaks_across_namespace_aliases() {
    let paragraph = Paragraph::new(br#"<a:p xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:foreign"><a:r><b:t>A&#10;B</b:t><b:br f:type="page" b:type="column" f:clear="all" b:clear="left"/><b:br/><b:cr/><f:br/></a:r></a:p>"#.to_vec());
    let runs = paragraph.runs().unwrap();
    let run = &runs[0];
    let contents = run.contents().unwrap();
    assert!(matches!(&contents[0], RunContent::Text(text) if text=="A\nB"));
    assert!(matches!(
        contents[1],
        RunContent::Break(RunBreak {
            break_type: RunBreakType::Column,
            clear: RunBreakClear::Left
        })
    ));
    assert!(matches!(
        contents[2],
        RunContent::Break(RunBreak {
            break_type: RunBreakType::TextWrapping,
            clear: RunBreakClear::None
        })
    ));
    assert!(matches!(contents[3], RunContent::CarriageReturn));
    assert!(matches!(contents[4], RunContent::Unknown(_)));
    let breaks = run.breaks().unwrap();
    assert_eq!(breaks.len(), 2);
    assert_eq!(breaks[0].break_type, RunBreakType::Column);
    assert_eq!(breaks[0].clear, RunBreakClear::Left);
}

#[test]
fn run_breaks_ignore_foreign_elements_and_attributes_and_refuse_duplicate_word_attributes() {
    let run = Run::new(br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:f="urn:foreign"><f:br f:type="not-a-word-value"/><w:br f:type="page" f:clear="all"/></w:r>"#.to_vec());
    assert_eq!(run.breaks().unwrap().as_slice(), &[RunBreak::default()]);
    let run = Run::new(br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:br w:type="page" a:type="column"/></w:r>"#.to_vec());
    assert!(run.breaks().is_err());
    assert!(run.contents().is_err());
}

#[test]
fn run_traversals_capture_and_share_namespace_context() {
    use std::sync::Arc;
    let paragraph = Paragraph::new(br#"<a:p xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><b:r><b:t>one</b:t></b:r><a:r><b:t>two</b:t></a:r><a:r xmlns:b="urn:foreign"><b:t>hidden</b:t><a:t>three</a:t></a:r><b:r/></a:p>"#.to_vec());
    let inline_runs: Vec<_> = paragraph
        .inlines()
        .unwrap()
        .into_iter()
        .filter_map(|inline| {
            if let Inline::Run(run) = inline {
                Some(*run)
            } else {
                None
            }
        })
        .collect();
    for runs in [
        paragraph.runs().unwrap().into_vec(),
        paragraph.addressable_runs().unwrap().into_vec(),
        inline_runs,
    ] {
        assert_eq!(runs.len(), 4);
        assert!(runs.iter().all(|run| run.namespaces.is_some()));
        assert!(Arc::ptr_eq(
            runs[0].namespaces.as_ref().unwrap(),
            runs[1].namespaces.as_ref().unwrap()
        ));
        assert!(!Arc::ptr_eq(
            runs[1].namespaces.as_ref().unwrap(),
            runs[2].namespaces.as_ref().unwrap()
        ));
        assert_eq!(
            runs.iter()
                .map(|run| run.text().unwrap())
                .collect::<Vec<_>>(),
            ["one", "two", "three", ""]
        );
        let clone = runs[0].clone();
        assert!(Arc::ptr_eq(
            clone.namespaces.as_ref().unwrap(),
            runs[0].namespaces.as_ref().unwrap()
        ));
    }
}

#[test]
fn runs_share_the_paragraph_scope_until_a_local_declaration() {
    use std::sync::Arc;

    let xml = Arc::new(br#"<w:p><w:r/><w:r xmlns:q="urn:other"/><w:r/></w:p>"#.to_vec());
    let inherited: crate::namespace::NamespaceBindings = Arc::from([(
        Some(b"w".to_vec()),
        crate::namespace::WORDPROCESSINGML_NAMESPACE.to_vec(),
    )]);
    let len = u32::try_from(xml.len()).unwrap();
    let paragraph = Paragraph::from_arc_range_with_context(xml, 0, len, inherited.clone());
    let runs = paragraph.runs().unwrap();
    assert!(Arc::ptr_eq(
        runs[0].namespaces.as_ref().unwrap(),
        &inherited
    ));
    assert_eq!(runs[1].namespaces.as_ref().unwrap().len(), 2);
    assert_eq!(runs[2].namespaces.as_ref().unwrap(), &inherited);
    let inlines = paragraph.inlines().unwrap();
    let Inline::Run(run) = &inlines[0] else {
        panic!("expected run")
    };
    assert!(Arc::ptr_eq(run.namespaces.as_ref().unwrap(), &inherited));
}

#[test]
fn nested_wrappers_reuse_the_paragraph_scope_until_a_prefix_is_rebound() {
    const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (attribute, expect_run) in [("", true), (" xmlns:q='urn:foreign'", false)] {
        let paragraph =
            format!("<w:p><w:ins><w:smartTag{attribute}><q:r/></w:smartTag></w:ins></w:p>");
        let root = format!("<w:document xmlns:w='{WORD}' xmlns:q='{WORD}'><w:body>");
        let xml = format!("{root}{paragraph}</w:body></w:document>");
        let paragraph = Paragraph::from_arc_range_with_context(
            std::sync::Arc::new(xml.into_bytes()),
            u32::try_from(root.len()).unwrap(),
            u32::try_from(paragraph.len()).unwrap(),
            std::sync::Arc::from([
                (Some(b"w".to_vec()), WORD.as_bytes().to_vec()),
                (Some(b"q".to_vec()), WORD.as_bytes().to_vec()),
            ]),
        );
        model::NAMESPACE_OWNER_SCANS.with(|count| count.set(0));
        let [Inline::Unknown(outer)] = &paragraph.inlines().unwrap()[..] else {
            panic!("expected insertion")
        };
        let [Inline::Unknown(inner)] = &outer.children().unwrap().unwrap()[..] else {
            panic!("expected smart tag")
        };
        assert_eq!(
            matches!(&inner.children().unwrap().unwrap()[..], [Inline::Run(_)]),
            expect_run
        );
        model::NAMESPACE_OWNER_SCANS.with(|count| assert_eq!(count.get() == 0, expect_run));
    }
}

#[test]
fn hyperlink_runs_reuse_only_an_unchanged_paragraph_scope() {
    const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let relationships = litchi_opc::rel::Relationships::new("/word/document.xml".to_owned());
    for (attribute, shared) in [("", true), (" xmlns:q='urn:foreign'", false)] {
        let root = format!("<w:document xmlns:w='{WORD}' xmlns:q='{WORD}'><w:body>");
        let body = format!(
            "<w:p><w:hyperlink w:anchor='a'{attribute}><w:r><q:t>one</q:t></w:r><w:r/></w:hyperlink></w:p>"
        );
        let xml = format!("{root}{body}</w:body></w:document>");
        let paragraph = Paragraph::from_arc_range_with_context(
            std::sync::Arc::new(xml.into_bytes()),
            u32::try_from(root.len()).unwrap(),
            u32::try_from(body.len()).unwrap(),
            std::sync::Arc::from([
                (Some(b"w".to_vec()), WORD.as_bytes().to_vec()),
                (Some(b"q".to_vec()), WORD.as_bytes().to_vec()),
            ]),
        );
        model::NAMESPACE_OWNER_SCANS.with(|count| count.set(0));
        let inlines = paragraph
            .inlines_with_relationships(&relationships)
            .unwrap();
        let [Inline::Hyperlink(link)] = &inlines[..] else {
            panic!("expected a hyperlink")
        };
        let runs = link.runs();
        assert_eq!(runs[0].text().unwrap(), if shared { "one" } else { "" });
        assert!(runs[1].contents().unwrap().is_empty());
        model::NAMESPACE_OWNER_SCANS.with(|count| assert_eq!(count.get() == 0, shared));
    }
}

#[test]
fn dense_run_text_reads_do_not_rescan_the_owner() {
    let xml = format!(
        "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{}</w:p>",
        "<w:r><w:t>text</w:t></w:r>".repeat(1_000)
    );
    let paragraph = Paragraph::new(xml.into_bytes());
    let groups = [
        paragraph.runs().unwrap(),
        paragraph.addressable_runs().unwrap(),
    ];
    drop(paragraph);
    for runs in groups {
        model::NAMESPACE_OWNER_SCANS.with(|count| count.set(0));
        for run in &runs {
            assert_eq!(run.text().unwrap(), "text");
        }
        model::NAMESPACE_OWNER_SCANS.with(|count| assert_eq!(count.get(), 0));
    }
}

#[test]
fn typed_scalar_children_are_empty_and_use_the_current_namespace_scope() {
    for child in [
        "br",
        "tab",
        "cr",
        "noBreakHyphen",
        "softHyphen",
        "footnoteRef",
        "endnoteRef",
        "footnoteReference",
        "endnoteReference",
    ] {
        for payload in ["<w:t>lost</w:t>", "lost", "<![CDATA[lost]]>", "&#65;"] {
            let xml = format!(
                "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:{child} w:id=\"7\">{payload}</w:{child}></w:r>"
            );
            assert!(
                Run::new(xml.into_bytes()).contents().is_err(),
                "{child}: {payload}"
            );
        }
    }
    let run = Run::new(br#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:b="urn:foreign"><w:br xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main" b:type="column"> <!-- inert --> </w:br><w:footnoteReference xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main" b:id="&#55;"></w:footnoteReference><w:endnoteReference w:id="9"/><b:br><b:t>opaque</b:t></b:br></w:r>"#.to_vec());
    let contents = run.contents().unwrap();
    assert!(matches!(
        contents[0],
        RunContent::Break(RunBreak {
            break_type: RunBreakType::Column,
            ..
        })
    ));
    assert!(matches!(contents[1], RunContent::FootnoteReference(7)));
    assert!(matches!(contents[2], RunContent::EndnoteReference(9)));
    assert!(matches!(contents[3], RunContent::Unknown(_)));
}

#[test]
fn dense_typed_break_and_note_reads_do_not_rescan_the_owner() {
    let xml = format!(
        "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r>{}</w:r></w:p>",
        "<w:br/><w:footnoteReference w:id=\"7\"/><w:endnoteReference w:id=\"9\"/>".repeat(1_000)
    );
    let paragraph = Paragraph::new(xml.into_bytes());
    let run = paragraph.runs().unwrap().remove(0);
    drop(paragraph);
    model::NAMESPACE_OWNER_SCANS.with(|count| count.set(0));
    assert_eq!(run.contents().unwrap().len(), 3_000);
    model::NAMESPACE_OWNER_SCANS.with(|count| assert_eq!(count.get(), 0));
}
