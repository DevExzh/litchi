//! Fidelity assertions at the public Word conversion boundary.
#![cfg(all(feature = "odt", feature = "rtf"))]

use litchi_convert::{Category, Error, FileFormat as F, OnLoss, Options, convert};
use litchi_docx::Package;

const OPEN: &str = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:c="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">"#;

fn odt(styles: &str, body: &str) -> Vec<u8> {
    format!("{OPEN}{styles}<o:body><o:text>{body}</o:text></o:body></o:document>").into_bytes()
}

fn loss(input: &[u8], target: F, category: Category) {
    let converted = convert(input, target, &Options::new()).unwrap();
    assert!(
        converted.report.findings_in(category).next().is_some(),
        "{target:?} {category:?} {:?}",
        String::from_utf8_lossy(&input[..input.len().min(180)])
    );
    assert!(matches!(
        convert(input, target, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { .. })
    ));
}

// These mapped features can be inspected after permissive conversion.
// A change in the actual mapping must still fail the test even when the
// rendering contract independently calls for strict refusal.
fn mapped(input: &[u8], target: F) -> litchi_convert::Converted<Vec<u8>> {
    let out = convert(input, target, &Options::new()).unwrap();
    assert!(!out.report.findings().is_empty());
    assert!(
        out.report
            .findings()
            .iter()
            .all(|f| f.reason == litchi_convert::Reason::UnverifiedRendering),
        "{:?}",
        out.report.findings()
    );
    assert!(
        matches!(convert(input,target,&Options::new().on_loss(OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.reason == litchi_convert::Reason::UnverifiedRendering)
    );
    out
}

fn xml(input: &[u8], part: &str) -> String {
    let output = convert(input, F::Docx, &Options::new()).unwrap().output;
    let pkg = Package::from_bytes(&output).unwrap();
    String::from_utf8(pkg.part_xml(part).unwrap().unwrap().as_ref().clone()).unwrap()
}

#[test]
fn deleted_tables_and_lists_are_accounted_as_revision_content() {
    for inner in [
        "<c:table><c:table-row><c:table-cell><t:p>Berry</t:p></c:table-cell></c:table-row></c:table>",
        "<t:list><t:list-item><t:p>Berry</t:p></t:list-item></t:list>",
    ] {
        let input = odt(
            "",
            &format!(
                r#"<t:tracked-changes><t:changed-region xml:id="r"><t:deletion><o:change-info><dc:creator>Lee</dc:creator></o:change-info>{inner}</t:deletion></t:changed-region></t:tracked-changes><t:p>A<t:change t:change-id="r"/>Z</t:p>"#
            ),
        );
        for target in [F::Doc, F::Docx] {
            loss(&input, target, Category::TrackedChanges);
        }
    }
}
#[test]
fn revision_explanation_has_a_tracked_changes_finding() {
    let input = odt(
        "",
        r#"<t:tracked-changes><t:changed-region xml:id="r"><t:insertion><o:change-info><dc:creator>Lee</dc:creator><t:p>Check cultivar</t:p></o:change-info></t:insertion></t:changed-region></t:tracked-changes><t:p><t:change-start t:change-id="r"/>Berry<t:change-end t:change-id="r"/></t:p>"#,
    );
    for target in [F::Doc, F::Docx] {
        loss(&input, target, Category::TrackedChanges);
    }
}
#[test]
fn doc_bookmarks_outside_main_paragraphs_have_a_finding() {
    let p =
        r#"<t:p><t:bookmark-start t:name="Harvest"/>Berry<t:bookmark-end t:name="Harvest"/></t:p>"#;
    let table = odt(
        "",
        &format!("<c:table><c:table-row><c:table-cell>{p}</c:table-cell></c:table-row></c:table>"),
    );
    loss(&table, F::Doc, Category::Bookmarks);
    for k in ["header", "footer"] {
        let styles = format!(
            r#"<o:master-styles><s:master-page s:name="Default"><s:{k}>{p}</s:{k}></s:master-page></o:master-styles>"#
        );
        loss(
            &odt(&styles, "<t:p>body</t:p>"),
            F::Doc,
            Category::Bookmarks,
        );
    }
}
#[test]
fn one_sided_wrap_is_reported() {
    for side in ["left", "right"] {
        let styles = format!(
            r#"<o:automatic-styles><s:style s:name="G" s:family="graphic"><s:graphic-properties s:wrap="{side}"/></s:style></o:automatic-styles>"#
        );
        let input = image(&styles, r#"t:anchor-type="paragraph" d:style-name="G""#, "");
        for target in [F::Doc, F::Docx] {
            loss(&input, target, Category::Shapes);
        }
    }
}
#[test]
fn valid_review_destinations_have_typed_unsupported_refusals() {
    for input in [br"{\rtf1\ansi Body{\*\atnauthor Lee}\chatn{\*\annotation 27\super th\nosupersub day}}".as_slice(),br"{\rtf1\ansi {\*\revtbl {Lee;}}A{\revised\revauth0 {\field{\*\fldinst AUTHOR}{\fldrslt Lee}}}Z}"] {
        assert!(matches!(litchi_rtf::Package::from_bytes(input), Err(litchi_rtf::Error::UnsupportedContent(_))));
    }
}
#[test]
fn review_text_limits_identify_the_exhausted_resource() {
    let limit = 4 * 1024 * 1024;
    let note = format!(
        r"{{\rtf1 Body{{\footnote {}}}}}",
        format!(r"{}\par ", "A".repeat(32768)).repeat(128)
    );
    let rev = format!(
        r"{{\rtf1{{\*\revtbl {{Lee;}}}}Body{{\revised\revauth0 {}}}}}",
        "A".repeat(limit + 1)
    );
    for input in [note, rev] {
        assert!(
            matches!(litchi_rtf::Package::from_bytes(input.as_bytes()), Err(litchi_rtf::Error::LimitExceeded{observed,limit:l,..}) if observed>l && l==limit)
        );
    }
}
#[test]
fn manual_comment_break_is_accounted_separately_from_paragraphs() {
    let input = br"{\rtf1\ansi Body{\*\atnauthor Lee}\chatn{\*\annotation Plum\line Berry}}";
    loss(input, F::Docx, Category::ParagraphFormatting);
}
fn image(styles: &str, attrs: &str, metadata: &str) -> Vec<u8> {
    odt(
        styles,
        &format!(
            r#"<t:p><d:frame {attrs} v:width="2in" v:height="1in"><d:image><o:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aRZkAAAAASUVORK5CYII=</o:binary-data></d:image>{metadata}</d:frame></t:p>"#
        ),
    )
}

#[test]
fn picture_title_and_description_survive_docx_and_are_audited_for_doc() {
    let input = image(
        "",
        r#"t:anchor-type="as-char""#,
        "<v:title>Cultivar</v:title><v:desc>Red apple</v:desc>",
    );
    let content = xml(&input, "/word/document.xml");
    let dom = roxmltree::Document::parse(&content).unwrap();
    let props = dom
        .descendants()
        .find(|n| n.tag_name().name() == "docPr")
        .unwrap();
    assert_eq!(props.attribute("title"), Some("Cultivar"));
    assert_eq!(props.attribute("descr"), Some("Red apple"));
    let converted = mapped(&input, F::Docx);
    let package = Package::from_bytes(&converted.output).unwrap();
    let (_, extra, notices) =
        litchi_docx::compose::read_with_resources(&package, &Default::default()).unwrap();
    assert_eq!(
        extra.picture_titles.get(&0).map(String::as_str),
        Some("Cultivar")
    );
    assert!(notices.is_empty());
    for metadata in ["<v:title>Cultivar</v:title>", "<v:desc>Red apple</v:desc>"] {
        loss(
            &image("", r#"t:anchor-type="as-char""#, metadata),
            F::Doc,
            Category::Images,
        );
    }
}
#[test]
fn deleted_rtf_text_keeps_italics() {
    let content = xml(
        br"{\rtf1\ansi {\*\revtbl {Unknown;}{Lee;}}A{\deleted\revauth1\i Berry}Z}",
        "/word/document.xml",
    );
    let dom = roxmltree::Document::parse(&content).unwrap();
    let run = dom
        .descendants()
        .find(|n| n.tag_name().name() == "delText" && n.text() == Some("Berry"))
        .unwrap()
        .parent()
        .unwrap();
    assert!(run.descendants().any(|n| n.tag_name().name() == "i"));
}
#[test]
fn equal_offset_rtf_events_preserve_their_source_order() {
    let field = r"{\field{\*\fldinst AUTHOR}{\fldrslt Lee}}";
    let note = r"{\footnote Note}";
    for (items, expected) in [
        (
            format!(r"{{\*\bkmkstart Fruit}}{field}{{\*\bkmkend Fruit}}"),
            vec!["bookmarkStart", "instrText", "bookmarkEnd"],
        ),
        (
            format!("{field}{note}"),
            vec!["instrText", "footnoteReference"],
        ),
        (
            format!("{note}{field}"),
            vec!["footnoteReference", "instrText"],
        ),
    ] {
        let input = format!(r"{{\rtf1\ansi A{items}Z}}");
        let doc = xml(input.as_bytes(), "/word/document.xml");
        let dom = roxmltree::Document::parse(&doc).unwrap();
        let order: Vec<_> = dom
            .descendants()
            .filter_map(|n| {
                let key = n.tag_name().name();
                expected.contains(&key).then_some(key)
            })
            .collect();
        assert_eq!(order, expected);
    }
}

#[test]
fn rtf_font_definitions_round_trip_through_both_word_tables() {
    let input = br"{\rtf1\ansi{\fonttbl{\f0\fswiss\fcharset0\fprq2 Orchard;}}\f0 Pear}";
    let output = mapped(input, F::Docx);
    let pkg = Package::from_bytes(&output.output).unwrap();
    let fonts = pkg.fonts().unwrap().unwrap();
    let face = fonts.get("Orchard").unwrap().unwrap();
    assert_eq!(face.family(), Some(litchi_docx::font::Family::Swiss));
    assert_eq!(face.pitch(), Some(litchi_docx::font::Pitch::Variable));
    let out = convert(input, F::Doc, &Options::new()).unwrap();
    let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
    let doc = pkg.document();
    let face = doc
        .font_table()
        .unwrap()
        .unwrap()
        .iter()
        .find(|f| f.name() == "Orchard")
        .unwrap();
    assert_eq!(face.family(), litchi_doc::parts::fonts::FontFamily::Swiss);
    assert_eq!(face.pitch(), litchi_doc::parts::fonts::FontPitch::Variable);
}

#[test]
fn rtf_latent_style_defaults_and_exceptions_have_a_docx_representation() {
    let input=br"{\rtf1{\*\latentstyles\lsdstimax156\lsdlockeddef0\lsdsemihiddendef1\lsdunhideuseddef1\lsdqformatdef0\lsdprioritydef99{\lsdlockedexcept \lsdqformat1\lsdpriority0 Normal;}}Body}";
    let out = mapped(input, F::Docx);
    let pkg = Package::from_bytes(&out.output).unwrap();
    let styles = pkg.part_xml("/word/styles.xml").unwrap().unwrap();
    let tree = roxmltree::Document::parse(std::str::from_utf8(&styles).unwrap()).unwrap();
    let latent = tree
        .descendants()
        .find(|n| n.tag_name().name() == "latentStyles")
        .unwrap();
    let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    assert_eq!(latent.attribute((ns, "defSemiHidden")), Some("1"));
    let exception = latent.first_element_child().unwrap();
    assert_eq!(exception.attribute((ns, "name")), Some("Normal"));
    assert_eq!(exception.attribute((ns, "uiPriority")), Some("0"));
    loss(input, F::Doc, Category::Styles);
}

#[test]
fn unvisited_source_items_cannot_pass_strict_conversion() {
    for input in [
        odt(
            r#"<o:meta><dc:extension>custodian</dc:extension></o:meta>"#,
            "<t:p>Body</t:p>",
        ),
        odt(
            r#"<o:settings><t:unknown/></o:settings>"#,
            "<t:p>Body</t:p>",
        ),
        odt(
            r#"<o:automatic-styles><s:style s:name="G" s:family="graphic"><s:graphic-properties s:unhandled="yes"/></s:style></o:automatic-styles>"#,
            "<t:p>Body</t:p>",
        ),
        odt("", "<t:p xmlns:ext='urn:test' ext:hidden='true'>Body</t:p>"),
        br"{\rtf1\ansi Before{\*\futurecontrol1 data}After}".to_vec(),
    ] {
        let out = convert(&input, F::Docx, &Options::new()).unwrap();
        assert!(
            out.report
                .findings()
                .iter()
                .any(|f| matches!(f.reason, litchi_convert::Reason::UnmappedSourceItem { .. }))
        );
        assert!(matches!(
            convert(&input, F::Docx, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn common_rtf_controls_reach_the_output_with_a_rendering_warning() {
    let input =
        br"{\rtf1\ansi\deflang1033\pard\lin720\rin360\sbauto1\contextualspace Hello\emdash World}";
    let converted = mapped(input, F::Docx);
    let pkg = Package::from_bytes(&converted.output).unwrap();
    let model = litchi_docx::compose::read(&pkg).unwrap().0;
    assert_eq!(model.defaults.run.language.latin, Some(1033));
    let litchi_docx::compose::Block::Paragraph(p) = &model.body[0] else {
        panic!()
    };
    assert_eq!(p.props.indent_left, Some(720));
    assert_eq!(p.props.indent_right, Some(360));
    assert_eq!(p.props.space_before_auto, Some(true));
    assert_eq!(p.props.contextual_spacing, Some(true));
    assert!(
        pkg.document()
            .unwrap()
            .text()
            .unwrap()
            .contains("Hello—World")
    );
}

#[test]
fn odt_tab_interval_and_script_languages_survive_in_docx() {
    let styles = r#"<o:styles><s:default-style s:family="paragraph"><s:paragraph-properties s:tab-stop-distance="0.5in"/><s:text-properties s:language-asian="ja" s:country-asian="JP" s:language-complex="ar" s:country-complex="SA"/></s:default-style></o:styles>"#;
    let converted = mapped(&odt(styles, "<t:p>Text</t:p>"), F::Docx);
    let pkg = Package::from_bytes(&converted.output).unwrap();
    let model = litchi_docx::compose::read(&pkg).unwrap().0;
    assert_eq!(model.settings.default_tab_stop, Some(720));
    assert_eq!(model.defaults.run.language.east_asia, Some(0x411));
    assert_eq!(model.defaults.run.language.bidi, Some(0x401));
}

#[test]
fn nested_groups_restore_the_control_owner_and_binary_payloads_are_not_controls() {
    let input =
        br"{\rtf1\ansi {\header Header}Body{\field{\*\fldinst AUTHOR}{\fldrslt Plain}}\b Bold}";
    let out = mapped(input, F::Docx);
    assert!(!out.output.is_empty());
    let mut names = Vec::new();
    let input = br"{\rtf1\ansi\bin7 \future\par}";
    let _pkg =
        litchi_rtf::Package::from_bytes_with_control_visitor(input, Default::default(), |t| {
            if let litchi_rtf::read::SourceToken::Word { name, .. } = t {
                names.push(name.to_owned());
            }
        })
        .unwrap();
    assert_eq!(names, ["rtf", "ansi", "bin", "par"]);
}

#[test]
fn packaged_metadata_settings_and_styles_are_audited_independently() {
    use litchi_odf_common::core::writer::PackageWriter;
    let mut pkg = PackageWriter::new(Default::default());
    pkg.set_mimetype("application/vnd.oasis.opendocument.text")
        .unwrap();
    let ns = r#"xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:cfg="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:x="urn:extension" o:version="1.3""#;
    for (part, body) in [
        (
            "content",
            r#"<o:body><o:text><t:p>Body</t:p></o:text></o:body>"#,
        ),
        ("styles", r#"<o:styles><x:foreign-style/></o:styles>"#),
        (
            "meta",
            r#"<o:meta><x:private-meta>value</x:private-meta></o:meta>"#,
        ),
        (
            "settings",
            r#"<o:settings><cfg:config-item-set cfg:name="Writer"><cfg:config-item cfg:name="ForeignSetting" cfg:type="boolean">true</cfg:config-item></cfg:config-item-set></o:settings>"#,
        ),
    ] {
        let data = format!("<o:document-{part} {ns}>{body}</o:document-{part}>");
        pkg.add_file(&format!("{part}.xml"), data.as_bytes())
            .unwrap();
    }
    let input = pkg.finish_to_bytes().unwrap();
    let out = convert(&input, F::Docx, &Options::new()).unwrap();
    for what in ["foreign-style", "private-meta", "ForeignSetting"] {
        assert!(out.report.findings().iter().any(|finding|matches!(&finding.reason,litchi_convert::Reason::UnmappedSourceItem{name} if name.contains(what))),"{what}");
    }
    let options = Options::new()
        .limits(litchi_convert::Limits::default().max_findings(0))
        .on_loss(OnLoss::Fail);
    assert!(matches!(
        convert(&input, F::Docx, &options),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn a_bookmark_enclosing_an_rtf_field_has_nonempty_binary_word_positions() {
    let input=br"{\rtf1\ansi A{\*\bkmkstart Fruit}{\field{\*\fldinst AUTHOR}{\fldrslt Lee}}{\*\bkmkend Fruit}Z}";
    let converted = mapped(input, F::Doc);
    let doc = litchi_doc::Package::from_bytes(&converted.output)
        .unwrap()
        .document();
    let marks = doc.bookmarks().unwrap();
    assert_eq!(marks[0].name, "Fruit");
    assert_eq!(marks[0].start, 1);
    assert!(marks[0].end > marks[0].start);
}

#[test]
fn a_large_font_catalog_preserves_text_and_fits_the_native_docx_limit() {
    use std::fmt::Write;
    let mut input = String::from(r"{\rtf1\ansi{\fonttbl");
    for index in 0..660 {
        write!(
            input,
            r"{{\f{index}\fswiss\fcharset0\fprq2 Orchard international {index:03};}}"
        )
        .unwrap();
    }
    input.push_str(r"}\f659 Fruit}");
    let out = convert(input.as_bytes(), F::Docx, &Options::new()).unwrap();
    assert!(out.report.findings_in(Category::Fonts).next().is_some());
    let pkg = Package::from_bytes(&out.output).unwrap();
    let fonts = pkg.fonts().unwrap().unwrap();
    assert!(!fonts.is_empty() && fonts.len() < 660);
    assert!(pkg.document().unwrap().text().unwrap().contains("Fruit"));
    let xml = pkg.part_xml("/word/document.xml").unwrap().unwrap();
    assert!(
        std::str::from_utf8(&xml)
            .unwrap()
            .contains("Orchard international 659")
    );
    assert!(matches!(
        convert(
            input.as_bytes(),
            F::Docx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn hidden_field_occurrences_cannot_expose_text_in_strict_output() {
    for instruction in ["AUTHOR", r#"HYPERLINK "https://example.org""#] {
        let field = format!(r"{{\field{{\*\fldinst {instruction}}}{{\fldrslt Private}}}}");
        for prefix in ["", r"\header ", r"\footer "] {
            let input = format!(r"{{\rtf1\ansi {{{prefix}A{{\v{field}}}Z}}Body}}");
            for target in [F::Docx, F::Doc] {
                loss(input.as_bytes(), target, Category::Fields);
            }
        }
        for reset in [r"\v0", r"\plain"] {
            let input = format!(r"{{\rtf1\ansi A{{\v{reset}{field}}}Z}}");
            mapped(input.as_bytes(), F::Docx);
        }
    }
}

#[test]
fn deleted_breaks_require_a_revision_finding() {
    for kind in ["page", "column", "par"] {
        let rtf = format!(
            r"{{\rtf1\ansi {{\*\revtbl {{Unknown;}}{{Lee;}}}}A{{\deleted\revauthdel1 B\{kind} C}}Z}}"
        );
        for target in [F::Docx, F::Doc] {
            loss(rtf.as_bytes(), target, Category::TrackedChanges);
        }
    }
}

#[test]
fn binary_word_reports_inline_page_breaks_that_may_not_paginate() {
    let input = br"{\rtf1\ansi Apple\page Berry\page Cherry}";
    loss(input, F::Doc, Category::ParagraphFormatting);
    assert_eq!(
        xml(input, "/word/document.xml")
            .matches("w:type=\"page\"")
            .count(),
        2
    );
}

#[test]
fn facing_pages_is_independent_of_available_header_slots() {
    for (control, alternating) in [("", false), (r"\facingp0", false), (r"\facingp", true)] {
        for slot in ["", r"{\headerl Even}", r"{\footerl Even}{\footerr Odd}"] {
            let rtf = format!(r"{{\rtf1\ansi{control}{slot} Body}}");
            let settings = xml(rtf.as_bytes(), "/word/settings.xml");
            assert_eq!(settings.contains("evenAndOddHeaders"), alternating, "{rtf}");
            if control.is_empty() && slot.is_empty() {
                convert(
                    rtf.as_bytes(),
                    F::Docx,
                    &Options::new().on_loss(OnLoss::Fail),
                )
                .unwrap();
            } else {
                mapped(rtf.as_bytes(), F::Docx);
            }
        }
    }
}

#[test]
fn embedded_equations_audit_each_mathml_occurrence() {
    use litchi_odf_common::core::writer::PackageWriter;
    for (attrs, expr, lost) in [
        ("", "<mi>x</mi>", false),
        (r#" alttext="Yield per hectare""#, "<mi>x</mi>", true),
        ("", r#"<mi mathcolor="blue">x</mi>"#, true),
        (
            "",
            r#"<semantics><mi>x</mi><annotation encoding="application/x-tex">x</annotation><annotation encoding="private">y</annotation></semantics>"#,
            true,
        ),
    ] {
        let mut pkg = PackageWriter::new(Default::default());
        pkg.set_mimetype("application/vnd.oasis.opendocument.text")
            .unwrap();
        let input = odt(
            "",
            r#"<t:p><d:frame t:anchor-type="as-char"><d:object xmlns:x="http://www.w3.org/1999/xlink" x:href="./Formula"/></d:frame></t:p>"#,
        );
        let content = String::from_utf8(input)
            .unwrap()
            .replace("o:document", "o:document-content")
            .replace(
                r#" o:mimetype="application/vnd.oasis.opendocument.text""#,
                "",
            );
        pkg.add_file("content.xml", content.as_bytes()).unwrap();
        pkg.add_file(
            "Formula/content.xml",
            format!(r#"<math xmlns="http://www.w3.org/1998/Math/MathML"{attrs}>{expr}</math>"#)
                .as_bytes(),
        )
        .unwrap();
        let input = pkg.finish_to_bytes().unwrap();
        if lost {
            loss(&input, F::Docx, Category::Equations);
        } else {
            let doc = xml(&input, "/word/document.xml");
            assert!(doc.contains(">x<"));
            // Presentation survives, but baseline alignment varies.
            loss(&input, F::Docx, Category::Equations);
        }
    }
}

#[test]
fn physical_alignment_obeys_direct_and_inherited_writing_directions() {
    for (physical, logical) in [
        ("right", "left"),
        ("left", "right"),
        ("start", "left"),
        ("end", "right"),
    ] {
        for (parent, local) in [("lr-tb", r#"s:writing-mode="rl-tb""#), ("rl-tb", "")] {
            let styles = format!(
                r#"<o:styles><s:style s:name="Base" s:family="paragraph"><s:paragraph-properties s:writing-mode="{parent}"/></s:style></o:styles><o:automatic-styles><s:style s:name="Line" s:family="paragraph" s:parent-style-name="Base"><s:paragraph-properties xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" f:text-align="{physical}" {local}/></s:style></o:automatic-styles>"#
            );
            let input = odt(&styles, r#"<t:p t:style-name="Line">Berry</t:p>"#);
            let result = xml(&input, "/word/document.xml");
            assert!(
                result.contains(&format!(r#"<w:jc w:val="{logical}""#)),
                "{result}"
            );
        }
    }
}

#[test]
fn related_style_properties_are_order_independent_and_loss_aware() {
    let make = |run: &str, para: &str| {
        odt(
            &format!(
                r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Line" s:family="paragraph"><s:text-properties {run}/><s:paragraph-properties {para}/></s:style></o:automatic-styles>"#
            ),
            r#"<t:p t:style-name="Line">Berry</t:p>"#,
        )
    };
    for attrs in [
        r#"s:text-underline-type="double" s:text-underline-style="wave""#,
        r#"s:text-underline-style="wave" s:text-underline-type="double""#,
    ] {
        assert!(xml(&make(attrs, ""), "/word/document.xml").contains("wavyDouble"));
    }
    for attr in [
        r##"f:text-shadow="#0000ff 1pt 1pt""##,
        r#"s:text-underline-type="double" s:text-underline-style="dotted""#,
    ] {
        loss(&make(attr, ""), F::Docx, Category::CharacterFormatting);
    }
    let a = make("", r#"f:widows="2" f:orphans="1""#);
    let b = make("", r#"f:orphans="1" f:widows="2""#);
    assert_eq!(xml(&a, "/word/document.xml"), xml(&b, "/word/document.xml"));
    loss(&a, F::Docx, Category::ParagraphFormatting);
}

#[test]
fn header_columns_are_not_just_column_containers() {
    let input = odt(
        "",
        r#"<c:table><c:table-header-columns><c:table-column/></c:table-header-columns><c:table-row><c:table-cell><t:p>Header</t:p></c:table-cell></c:table-row></c:table>"#,
    );
    for target in [F::Doc, F::Docx] {
        loss(&input, target, Category::Tables);
    }
}

#[test]
fn only_typed_view_settings_in_the_view_group_are_exempt() {
    for (group, ty, value, exempt) in [
        ("Writer", "short", "100", false),
        ("ooo:view-settings", "string", "100", false),
        ("ooo:view-settings", "short", "bad", false),
        ("ooo:view-settings", "short", "100", true),
    ] {
        let input = odt(
            &format!(
                r#"<o:settings xmlns:g="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><g:config-item-set g:name="{group}"><g:config-item g:name="ZoomFactor" g:type="{ty}">{value}</g:config-item></g:config-item-set></o:settings>"#
            ),
            "<t:p>Body</t:p>",
        );
        if exempt {
            mapped(&input, F::Docx);
        } else {
            loss(&input, F::Docx, Category::Settings);
        }
    }
}

#[test]
fn hidden_note_references_cannot_appear_in_strict_output() {
    for input in [
        br"{\rtf1\ansi A{\v{\footnote Private}}Z}".as_slice(),
        br"{\rtf1\ansi A{\v\chftn{\footnote\chftn Private}}Z}",
    ] {
        for target in [F::Docx, F::Doc] {
            loss(input, target, Category::FootnotesEndnotes);
        }
    }
}

#[test]
fn alternating_rtf_pages_without_even_stories_still_report_a_binary_setting_loss() {
    loss(br"{\rtf1\ansi\facingp Body}", F::Doc, Category::Settings);
}

#[test]
fn dormant_even_rtf_headers_are_reported_before_binary_publication() {
    let input = br"{\rtf1\ansi {\headerl OnlyEven}{\headerr OnlyOdd}Body}";
    loss(input, F::Doc, Category::HeadersFooters);
    let output = convert(input, F::Doc, &Options::new()).unwrap();
    let readback = xml(&output.output, "/word/header1.xml");
    assert!(readback.contains("OnlyOdd") && !readback.contains("OnlyEven"));
}

fn tracked_odt(kind: &str, content: &str) -> Vec<u8> {
    let (deleted, body) = if kind == "deletion" {
        (
            format!("<t:p>{content}</t:p>"),
            r#"<t:change t:change-id="a"/>"#.to_owned(),
        )
    } else {
        (
            String::new(),
            format!(r#"<t:change-start t:change-id="a"/>{content}<t:change-end t:change-id="a"/>"#),
        )
    };
    odt(
        "",
        &format!(
            r#"<t:tracked-changes><t:changed-region xml:id="a"><t:{kind}><o:change-info><dc:creator>Lee</dc:creator></o:change-info>{deleted}</t:{kind}></t:changed-region></t:tracked-changes><t:p>Prefix{body}Suffix</t:p>"#
        ),
    )
}

fn decide(input: &[u8], accept: bool) -> String {
    let output = convert(input, F::Docx, &Options::new()).unwrap();
    let package = Package::from_bytes(&output.output).unwrap();
    let mut changes = package.edit_tracked_revisions();
    if accept {
        changes.accept_all().unwrap();
    } else {
        changes.reject_all().unwrap();
    }
    let committed = changes.commit().unwrap();
    let xml = committed
        .package()
        .part_xml("/word/document.xml")
        .unwrap()
        .unwrap();
    String::from_utf8(xml.as_ref().clone()).unwrap()
}

#[test]
fn ending_an_insertion_inside_a_span_releases_following_text_and_fields() {
    for after in ["KEEP", "<t:page-number>1</t:page-number>KEEP"] {
        let input = odt(
            "",
            &format!(
                r#"<t:tracked-changes><t:changed-region xml:id="a"><t:insertion><o:change-info><dc:creator>Lee</dc:creator></o:change-info></t:insertion></t:changed-region></t:tracked-changes><t:p>Prefix<t:change-start t:change-id="a"/>Add<t:span>More<t:change-end t:change-id="a"/>{after}</t:span>Suffix</t:p>"#
            ),
        );
        for accept in [true, false] {
            let result = decide(&input, accept);
            assert!(
                result.contains("KEEP") && result.contains("Prefix") && result.contains("Suffix"),
                "{result}"
            );
            assert_eq!(result.contains("More"), accept);
            assert_eq!(result.contains("PAGE"), after.starts_with('<'));
        }
    }
}

#[test]
fn binary_word_nested_fields_publish_only_the_cached_result() {
    for story in ["", r"\header ", r"\footer "] {
        let rtf = format!(
            r#"{{\rtf1\ansi {{{story}A{{\field{{\*\fldinst AUTHOR}}{{\fldrslt X{{\field{{\*\fldinst HYPERLINK "https://example.org/private"}}{{\fldrslt Click}}}}Y}}}}B}}Main}}"#
        );
        loss(rtf.as_bytes(), F::Doc, Category::Fields);
        let output = convert(rtf.as_bytes(), F::Doc, &Options::new())
            .unwrap()
            .output;
        for instruction in ["HYPERLINK", "example.org/private"] {
            let utf16 = instruction
                .encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>();
            assert!(!output.windows(utf16.len()).any(|w| w == utf16));
            assert!(
                !output
                    .windows(instruction.len())
                    .any(|w| w == instruction.as_bytes())
            );
        }
    }
}

#[test]
fn explicit_paragraph_border_sides_override_shorthand_in_either_order() {
    let all = r##"f:border="1pt solid #00ff00""##;
    let top = r##"f:border-top="2pt dashed #ff0000""##;
    let mut outputs = Vec::new();
    for attrs in [format!("{all} {top}"), format!("{top} {all}")] {
        let style = format!(
            r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="P" s:family="paragraph"><s:paragraph-properties {attrs}/></s:style></o:automatic-styles>"#
        );
        let input = odt(&style, r#"<t:p t:style-name="P">Body</t:p>"#);
        let output = xml(&input, "/word/document.xml");
        assert!(
            output.contains("dashed") && output.contains("FF0000"),
            "{output}"
        );
        outputs.push(output);
    }
    assert_eq!(outputs[0], outputs[1]);
}

#[test]
fn tracked_notes_and_pictures_are_typed_unsupported_content() {
    for change in [r"\revised\revauth0", r"\deleted\revauthdel0"] {
        for object in [
            r"{\footnote Citation}",
            r"{\footnote\ftnalt End}",
            r"{\pict\pngblip 00}",
        ] {
            let data = format!(
                r"{{\rtf1\ansi{{\*\revtbl {{Lee;}}}}Start{{{change} Before{object}After}}End}}"
            );
            let result = litchi_rtf::Package::from_bytes(data.as_bytes());
            if change.starts_with(r"\deleted") && object.starts_with(r"{\footnote") {
                let package = result.unwrap();
                assert_eq!(package.text(), "StartEnd");
                assert!(package.notes().is_empty());
                assert_eq!(package.to_bytes().unwrap(), data.as_bytes());
                continue;
            }
            assert!(
                matches!(result, Err(litchi_rtf::Error::UnsupportedContent(_))),
                "{data} {:?}",
                result.err()
            );
        }
    }
}

#[test]
fn stale_equation_annotations_cannot_replace_presentation_content() {
    let input = odt(
        "",
        r#"<t:p><d:frame t:anchor-type="as-char"><d:object><math xmlns="http://www.w3.org/1998/Math/MathML"><semantics><mi>x</mi><annotation encoding="application/x-tex">z</annotation></semantics></math></d:object></d:frame></t:p>"#,
    );
    let out = xml(&input, "/word/document.xml");
    assert!(out.contains(">x<") && !out.contains(">z<"), "{out}");
    for target in [F::Docx, F::Doc] {
        loss(&input, target, Category::Equations);
    }
}

#[test]
fn field_results_keep_character_formatting_in_every_story() {
    for (story, part) in [
        ("", "document"),
        (r"\header ", "header1"),
        (r"\footer ", "footer1"),
    ] {
        for (control, element, value) in [
            ("fs48", "sz", "48"),
            ("b", "b", "1"),
            ("strike", "strike", "1"),
            ("super", "vertAlign", "superscript"),
            ("sub", "vertAlign", "subscript"),
            ("i", "i", "1"),
        ] {
            let input = format!(
                r"{{\rtf1\ansi {{{story}Begin{{\{control}{{\field{{\*\fldinst AUTHOR}}{{\fldrslt Blue}}}}}}End}}Main}}"
            );
            let text = xml(input.as_bytes(), &format!("/word/{part}.xml"));
            let tree = roxmltree::Document::parse(&text).unwrap();
            let run = tree
                .descendants()
                .find(|n| n.is_text() && n.text() == Some("Blue"))
                .unwrap()
                .ancestors()
                .find(|n| n.tag_name().name() == "r")
                .unwrap();
            assert!(
                run.descendants().any(|n| n.tag_name().name() == element
                    && n.attribute((
                        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                        "val"
                    ))
                    .unwrap_or("1")
                        == value),
                "{input} {text}"
            );
        }
    }
}

#[test]
fn a_header_does_not_switch_binary_page_numbers_to_roman() {
    let data = br"{\rtf1\ansi {\header Page {\field{\*\fldinst PAGE}{\fldrslt 1}}}One\sect Two}";
    let output = convert(data, F::Doc, &Options::new()).unwrap();
    let package = litchi_doc::Package::from_bytes(&output.output).unwrap();
    let doc = package.document();
    assert_eq!(
        doc.sections()[0].page_numbering.number_format,
        litchi_doc::parts::numbering::NumberFormat::Arabic
    );
}

#[test]
fn physical_rtf_alignment_is_resolved_with_the_final_direction() {
    for (side, expect) in [("ql", "right"), ("qr", "left")] {
        for controls in [format!(r"\rtlpar\{side}"), format!(r"\{side}\rtlpar")] {
            let rtf = format!(r"{{\rtf1\ansi {controls} \u1508?\u1512?\u1497?}}");
            let result = xml(rtf.as_bytes(), "/word/document.xml");
            assert!(
                result.contains(&format!(r#"<w:jc w:val="{expect}""#)),
                "{result}"
            );
        }
    }
}

#[test]
fn rtl_logical_indents_and_tab_stops_stay_in_word_coordinates() {
    let source = br"{\rtf1\rtlpar\qr\lin720\rin1440\tx1200\tqr\tx2000 First\tab Second}";
    let result = xml(source, "/word/document.xml");
    for expected in [
        r#"w:left="720""#,
        r#"w:right="1440""#,
        r#"w:pos="1200""#,
        r#"w:pos="2000""#,
    ] {
        assert!(result.contains(expected), "{result}");
    }
    let styles = r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="P" s:family="paragraph"><s:paragraph-properties f:margin-left="0.5in" s:writing-mode="rl-tb"><s:tab-stops><s:tab-stop s:position="1in" s:type="right"/></s:tab-stops></s:paragraph-properties></s:style></o:automatic-styles>"#;
    let output = xml(
        &odt(styles, r#"<t:p t:style-name="P">A<t:tab/>B</t:p>"#),
        "/word/document.xml",
    );
    assert!(output.contains(r#"w:pos="2160""#), "{output}");
}

#[test]
fn revision_boundaries_own_inline_breaks_and_report_paragraph_marks() {
    for kind in ["page", "column", "line", "tab"] {
        let rtf = format!(
            r"{{\rtf1\ansi {{\*\revtbl {{Unknown;}}{{Lee;}}}}Apple{{\revised\revauth1 B\{kind} C}}Berry}}"
        );
        let tag = if kind == "tab" { "<w:tab" } else { "<w:br" };
        for accept in [true, false] {
            let result = decide(rtf.as_bytes(), accept);
            assert_eq!(result.contains(tag), accept, "{kind} {result}");
        }
    }
    let input = tracked_odt("insertion", "</t:p><t:p>");
    for source in [
        input.as_slice(),
        br"{\rtf1\ansi {\*\revtbl {Lee;}}Apple{\revised\revauth0 B\par C}Berry}",
    ] {
        for format in [F::Docx, F::Doc] {
            loss(source, format, Category::TrackedChanges);
        }
    }
}

#[test]
fn accepting_or_rejecting_owned_content_keeps_unmodified_neighbours() {
    for kind in ["insertion", "deletion"] {
        for (item, tag) in [
            ("Middle", "Middle"),
            ("<t:tab/>", "<w:tab"),
            ("<t:line-break/>", "<w:br"),
            ("<t:page-number>2</t:page-number>", "PAGE"),
            (
                r#"<d:frame t:anchor-type="as-char" v:width="2in" v:height="1in"><d:image><o:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aRZkAAAAASUVORK5CYII=</o:binary-data></d:image></d:frame>"#,
                "<w:drawing",
            ),
            (
                r#"<t:note t:note-class="footnote"><t:note-citation>1</t:note-citation><t:note-body><t:p>Note</t:p></t:note-body></t:note>"#,
                "<w:footnoteReference",
            ),
        ] {
            let input = tracked_odt(kind, item);
            for accept in [true, false] {
                let result = if matches!(tag, "PAGE" | "<w:drawing" | "<w:footnoteReference") {
                    // Dependency-bearing changes cannot be edited in-place.
                    // Reopen and project the entire range for either decision.
                    loss(&input, F::Docx, Category::TrackedChanges);
                    let converted = convert(&input, F::Docx, &Options::new()).unwrap();
                    let source = Package::from_bytes(&converted.output).unwrap();
                    let (mut doc, _) = litchi_docx::compose::read(&source).unwrap();
                    for block in &mut doc.body {
                        if let litchi_docx::compose::Block::Paragraph(p) = block {
                            p.inlines = p
                                .revision_ranges()
                                .filter(|r| r.retained(accept))
                                .flat_map(|r| r.inlines.iter().cloned())
                                .collect();
                            for i in &mut p.inlines {
                                i.set_revision(None);
                            }
                        }
                    }
                    let published = litchi_docx::compose::write(&doc).unwrap().package;
                    String::from_utf8(
                        published
                            .part_xml("/word/document.xml")
                            .unwrap()
                            .unwrap()
                            .as_ref()
                            .clone(),
                    )
                    .unwrap()
                } else {
                    decide(&input, accept)
                };
                assert!(
                    result.contains("Prefix") && result.contains("Suffix"),
                    "{result}"
                );
                assert_eq!(
                    result.contains(tag),
                    accept == (kind == "insertion"),
                    "{kind} {item} {result}"
                );
            }
            loss(&input, F::Doc, Category::TrackedChanges);
        }
    }
}

#[test]
fn paragraph_marks_and_break_only_changes_are_not_claimed_as_plain_text() {
    let input = tracked_odt("insertion", "</t:p><t:p>");
    let output = xml(&input, "/word/document.xml");
    let parsed = roxmltree::Document::parse(&output).unwrap();
    assert!(parsed.descendants().any(|n| n.tag_name().name() == "ins"
        && n.parent().is_some_and(|p| p.tag_name().name() == "rPr")));
    for control in ["page", "column", "par"] {
        let input =
            format!(r"{{\rtf1\ansi {{\*\revtbl {{Lee;}}}}A{{\revised\revauth0\{control}}}Z}}");
        loss(input.as_bytes(), F::Docx, Category::TrackedChanges);
    }
}

#[test]
fn adjacent_and_terminal_manual_pages_have_distinct_paragraphs() {
    for (body, count) in [
        (r"A\par\page\page B", 3),
        (r"A\page", 2),
        (r"A\par\page", 2),
        (r"A\page\page B", 3),
    ] {
        let s = format!(r"{{\rtf1\ansi {body}}}");
        let result = xml(s.as_bytes(), "/word/document.xml");
        let tree = roxmltree::Document::parse(&result).unwrap();
        let paragraphs = tree
            .descendants()
            .filter(|p| p.tag_name().name() == "p")
            .collect::<Vec<_>>();
        assert_eq!(paragraphs.len(), count, "{body} {result}");
        assert!(
            paragraphs.iter().take(count - 1).all(|p| p
                .descendants()
                .filter(|n| n.tag_name().name() == "br")
                .count()
                == 1),
            "{body} {result}"
        );
    }
}

#[test]
fn binary_manual_page_approximation_starts_a_paragraph_per_page() {
    for body in [r"A\par\page\page B", r"A\page\page"] {
        let rtf = format!(r"{{\rtf1\ansi {body}}}");
        loss(rtf.as_bytes(), F::Doc, Category::ParagraphFormatting);
        let binary = convert(rtf.as_bytes(), F::Doc, &Options::new()).unwrap();
        let content = xml(&binary.output, "/word/document.xml");
        assert_eq!(
            content.matches("<w:pageBreakBefore/>").count(),
            2,
            "{content}"
        );
    }
}

#[test]
fn dropping_nested_instructions_does_not_displace_note_anchors() {
    let input = include_bytes!("../../../test-data/odf/odt/note-hyperlink-host.fodt");
    let output = convert(input, F::Doc, &Options::new()).unwrap();
    let doc = litchi_doc::Package::from_bytes(&output.output)
        .unwrap()
        .document();
    assert_eq!(doc.footnotes().unwrap().len(), 1);
    loss(input, F::Doc, Category::Fields);
}

#[test]
fn style_chains_report_consumer_dependent_visibility_and_direction() {
    let styles = r#"<o:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Base" s:family="paragraph"><s:paragraph-properties f:text-align="right"/></s:style><s:style s:name="Child" s:family="paragraph" s:parent-style-name="Base"><s:paragraph-properties s:writing-mode="rl-tb"/></s:style><s:style s:name="Fixed" s:family="text"><s:text-properties t:display="none"/></s:style><s:style s:name="Title" s:family="text" s:parent-style-name="Fixed"/></o:styles>"#;
    let input = odt(
        styles,
        r#"<t:p t:style-name="Child"><t:span t:style-name="Title">Berry</t:span></t:p>"#,
    );
    loss(&input, F::Docx, Category::CharacterFormatting);
    loss(&input, F::Docx, Category::ParagraphFormatting);
}

#[test]
fn implicit_math_rows_report_grouping_approximations() {
    let input = odt(
        "",
        r#"<t:p><d:frame t:anchor-type="as-char"><d:object><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>+</mo><mi>y</mi></math></d:object></d:frame></t:p>"#,
    );
    loss(&input, F::Docx, Category::Equations);
}

#[test]
fn endnote_contents_do_not_imply_identical_pagination() {
    let input=br"{\rtf1\ansi {\*\revtbl {Lee;}}Start{ Before{\super\chftn}{\footnote\ftnalt\pard\plain {\super\chftn} Citation}After}End}";
    loss(input, F::Docx, Category::FootnotesEndnotes);
    assert!(xml(input, "/word/endnotes.xml").contains("Citation"));
}

#[test]
fn deleted_manual_breaks_are_owned_at_the_deleted_text_offset() {
    for kind in ["page", "column"] {
        let rtf = format!(
            r"{{\rtf1\ansi {{\*\revtbl {{Lee;}}}}Apple{{\deleted\revauthdel0 B\{kind} C}}Berry}}"
        );
        for accept in [true, false] {
            let result = decide(rtf.as_bytes(), accept);
            let parsed = roxmltree::Document::parse(&result).unwrap();
            let items: Vec<_> = parsed
                .descendants()
                .filter_map(|n| match n.tag_name().name() {
                    "t" => n.text(),
                    "br" => Some("break"),
                    _ => None,
                })
                .collect();
            let expected: &[&str] = if accept {
                &["Apple", "Berry"]
            } else {
                &["Apple", "B", "break", "C", "Berry"]
            };
            assert_eq!(items, expected, "{result}");
        }
    }
}

#[test]
fn page_start_requires_an_active_restart() {
    for (restart, expected) in [("", false), (r"\pgncont", false), (r"\pgnrestart", true)] {
        let source = format!(
            r"{{\rtf1\ansi \sectd\pgnstarts5{restart}{{\header Page {{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}}}One\page Two}}"
        );
        let out = xml(source.as_bytes(), "/word/document.xml");
        assert_eq!(out.contains("w:start=\"5\""), expected, "{restart} {out}");
        if !expected {
            loss(source.as_bytes(), F::Docx, Category::Sections);
        }
    }
}

#[test]
fn tracked_blank_pages_and_section_adjacent_breaks_have_pagination_findings() {
    for body in [
        r"Before{\revised\revauth1 B\page\page C}After",
        r"Before{\revised\revauth1 B\page}",
    ] {
        let rtf = format!(
            r"{{\rtf1\ansi {{\*\revtbl {{Unknown;}}{{Lee;}}}}{{\header Page {{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}}}{body}}}"
        );
        loss(rtf.as_bytes(), F::Docx, Category::TrackedChanges);
        assert!(!decide(rtf.as_bytes(), false).contains("<w:br"));
        assert!(decide(rtf.as_bytes(), true).contains("<w:br"));
    }
    loss(
        br"{\rtf1\ansi Before\page\sect After}",
        F::Docx,
        Category::ParagraphFormatting,
    );
}

#[test]
fn positioned_fields_retain_the_story_paragraph_alignment() {
    for story in ["header", "footer"] {
        for (control, value) in [("qr", "right"), ("qc", "center")] {
            let rtf = format!(
                r"{{\rtf1\ansi {{\{story}\{control} {{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}}}Story}}"
            );
            let result = xml(rtf.as_bytes(), &format!("/word/{story}1.xml"));
            assert!(
                result.contains(&format!(r#"<w:jc w:val="{value}""#)),
                "{result}"
            );
        }
    }
}

#[test]
fn implicit_rtl_odt_alignment_resolves_to_physical_left() {
    let input = odt(
        r#"<o:automatic-styles><s:style s:name="Leaf" s:family="paragraph"><s:paragraph-properties s:writing-mode="rl-tb"/></s:style></o:automatic-styles>"#,
        r#"<t:p t:style-name="Leaf">פרי</t:p>"#,
    );
    let result = xml(&input, "/word/document.xml");
    assert!(result.contains(r#"<w:jc w:val="right""#), "{result}");
}

#[test]
fn cleared_inherited_paragraph_borders_override_the_parent() {
    for attr in ["border", "border-top"] {
        let styles = format!(
            r##"<o:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Base" s:family="paragraph"><s:paragraph-properties f:border="1pt solid #00ff00"/></s:style></o:styles><o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Leaf" s:family="paragraph" s:parent-style-name="Base"><s:paragraph-properties f:{attr}="none"/></s:style></o:automatic-styles>"##
        );
        let input = odt(&styles, r#"<t:p t:style-name="Leaf">Edges</t:p>"#);
        let result = xml(&input, "/word/document.xml");
        assert!(
            result.contains(r#"<w:top w:val="none""#) || result.contains(r#"<w:top w:val="nil""#),
            "{result}"
        );
        assert_eq!(result.contains("<w:bottom "), attr == "border");
    }
}

#[test]
fn source_page_and_type_defaults_are_explicit() {
    let rtf = format!(
        r"{{\rtf1\ansi\sectd{{\header Page {{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}} of {{\field{{\*\fldinst NUMPAGES}}{{\fldrslt 1}}}}}}{}}}",
        "Table ".repeat(650)
    );
    let input = odt("", "<t:p>Apple</t:p>".repeat(50).as_str());
    for (data, margin) in [(rtf.as_bytes(), "1440"), (input.as_slice(), "1134")] {
        let out = xml(data, "/word/document.xml");
        let styles = xml(data, "/word/styles.xml");
        assert!(
            out.contains(&format!("w:left=\"{margin}\""))
                && out.contains(&format!("w:right=\"{margin}\""))
        );
        assert!(styles.contains(r#"<w:sz w:val="24""#), "{styles}");
    }
    let explicit = xml(
        br"{\rtf1\ansi\margl1800\margr1800\sectd Body}",
        "/word/document.xml",
    );
    assert!(explicit.contains("w:left=\"1800\""));
}

#[test]
fn pending_inline_content_at_table_entry_is_not_silently_reordered() {
    for prefix in [
        "X",
        r"A{\field{\*\fldinst AUTHOR}{\fldrslt Lee}}",
        r"{\field{\*\fldinst PAGE}{\fldrslt 1}}",
    ] {
        let rtf =
            format!(r"{{\rtf1\ansi {prefix}\trowd\cellx2160\pard\intbl Berry\cell\row\pard Z}}");
        for target in [F::Docx, F::Doc] {
            loss(rtf.as_bytes(), target, Category::Tables);
        }
    }
}

#[test]
fn escaped_text_and_control_characters_set_the_pending_table_prefix() {
    for prefix in [
        r"\'53\'61\'6c\'61\'72\'79\'20\'24\'34\'30\'30\'30",
        r"\\",
        r"\{",
        r"\}",
        r"\~",
        r"\_",
        r"\-",
        r"\emdash",
        r"\bullet",
        r"\tab",
        r"\u233?",
        r"{\i \'41}",
        r"\lquote",
        r"\enspace",
    ] {
        let input = format!(
            r"{{\rtf1\ansi {prefix}\trowd\cellx2400\cellx4800\pard\intbl Invoice\cell 3491\cell\row }}"
        );
        for target in [F::Docx, F::Doc] {
            let output = convert(input.as_bytes(), target, &Options::new()).unwrap();
            assert!(
                output
                    .report
                    .findings_in(Category::Tables)
                    .any(|finding| finding.reason == litchi_convert::Reason::Approximated),
                "{prefix}"
            );
            loss(input.as_bytes(), target, Category::Tables);
        }
    }
}

#[test]
fn narrow_grid_cells_do_not_inherit_word_padding() {
    let input=br"{\rtf1\ansi \trowd\cellx120\cellx240\cellx360\cellx480\pard\intbl A\cell A\cell A\cell A\cell \row\pard End}";
    let sheet = odt(
        r#"<o:automatic-styles><s:style s:name="Thin" s:family="table-column"><s:table-column-properties s:column-width="10.5pt"/></s:style></o:automatic-styles>"#,
        r#"<c:table><c:table-column c:style-name="Thin" c:number-columns-repeated="20"/><c:table-row><c:table-cell c:number-columns-repeated="20"><t:p>A</t:p></c:table-cell></c:table-row></c:table><t:p>End</t:p>"#,
    );
    for source in [input.as_slice(), &sheet] {
        let out = xml(source, "/word/document.xml");
        let tree = roxmltree::Document::parse(&out).unwrap();
        let margins = tree
            .descendants()
            .find(|n| n.tag_name().name() == "tblCellMar")
            .expect("explicit table defaults");
        for side in ["left", "right"] {
            assert_eq!(
                margins
                    .children()
                    .find(|n| n.tag_name().name() == side)
                    .and_then(|n| n.attribute((
                        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                        "w"
                    ))),
                Some("0")
            );
        }
    }
    for source in [
        input.as_slice(),
        br"{\rtf1\ansi \trowd\cellx4\pard\intbl A\cell\row\pard End}",
    ] {
        loss(source, F::Docx, Category::Tables);
    }
}

#[test]
fn inherited_tab_leaders_and_dense_notes_report_layout_approximations() {
    let tabs =
        br"{\rtf1\ansi {\stylesheet{\s0 Normal;}{\s1\tqr\tldot\tx1440 Invoice;}}\s1 Item\tab 10}";
    loss(tabs, F::Docx, Category::ParagraphFormatting);
    let notes = format!(r"{{\rtf1\ansi {}}}", r"X{\footnote Citation}".repeat(40));
    loss(notes.as_bytes(), F::Docx, Category::FootnotesEndnotes);
}

#[test]
fn binary_column_break_and_bidi_indent_layout_are_audited() {
    for input in [
        br"{\rtf1\ansi\sectd\cols2 Left\column Right}".as_slice(),
        br"{\rtf1\ansi \rtlpar\qr\li2160 \u1508?\u1512?\u1497?}",
    ] {
        loss(input, F::Doc, Category::ParagraphFormatting);
    }
}

#[test]
fn binary_header_capacity_is_a_typed_publication_bound() {
    let rtf = format!(
        r"{{\rtf1\ansi {{\header Block{}}}Body}}",
        r"\par Block".repeat(65_535)
    );
    assert!(
        matches!(convert(rtf.as_bytes(),F::Doc,&Options::new()),Err(Error::Budget(b)) if b.limit==65535 && b.observed==65536)
    );
}

#[test]
fn a_wide_binary_table_keeps_its_cells_and_borders() {
    use litchi_docx::compose::Block;
    use std::fmt::Write;
    let mut input = String::from(r"{\rtf1\ansi \trowd");
    for i in 1..=40 {
        write!(input, r"\clbrdrt\brdrs\brdrw10\cellx{}", i * 240).unwrap();
    }
    input.push_str(r"\intbl ");
    input.push_str(&r"A\cell ".repeat(40));
    input.push_str(r"\row}");
    let out = convert(input.as_bytes(), F::Doc, &Options::new()).unwrap();
    assert!(
        out.report
            .findings_in(Category::Tables)
            .all(|f| f.reason == litchi_convert::Reason::UnverifiedRendering)
    );
    let docx = convert(&out.output, F::Docx, &Options::new())
        .unwrap()
        .output;
    let (document, _) = litchi_docx::compose::read(&Package::from_bytes(&docx).unwrap()).unwrap();
    let Block::Table(table) = &document.body[0] else {
        panic!("the table was lost");
    };
    assert_eq!(table.rows[0].cells.len(), 40);
    assert!(
        table.rows[0]
            .cells
            .iter()
            .all(|cell| cell.props.borders.top.is_some())
    );
}

#[test]
fn rtf_control_delimiters_do_not_consume_visible_whitespace() {
    for target in [F::Docx, F::Doc] {
        for delimiter in ["", " "] {
            let input = format!(r"{{\rtf1\ansi{delimiter}\qr Berry}}");
            convert(
                input.as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            )
            .unwrap();
        }
        for input in [
            br"{\rtf1\ansi  Berry}".as_slice(),
            br"{\rtf1\ansi \qr  Berry}",
            br"{\rtf1\ansi \qr Berry }",
            br"{\rtf1\ansi \qr{\qc Berry}}",
        ] {
            loss(input, target, Category::ParagraphFormatting);
        }
    }
}

#[test]
fn rendered_word_contracts_distinguish_decoding_from_layout() {
    let simple = format!(
        "<?xml version=\"1.0\"?>{}",
        String::from_utf8(odt("", "<t:p>Apple</t:p>"))
            .unwrap()
            .replace("o:", "office:")
            .replace("xmlns:o=", "xmlns:office=")
    );
    let wide = odt("", &format!("<t:p>{}</t:p>", "Apple ".repeat(800)));
    for target in [F::Docx, F::Doc] {
        require_default_refusal(
            simple.as_bytes(),
            target,
            litchi_convert::Reason::ImplicitPageSize,
        );
        let explicit = odt_with_declared_defaults("Apple");
        for accepted in [br"{\rtf1\ansi Apple}".as_slice(), explicit.as_bytes()] {
            let clean = convert(accepted, target, &Options::new().on_loss(OnLoss::Fail)).unwrap();
            assert_eq!(
                clean.output,
                convert(accepted, target, &Options::new()).unwrap().output
            );
        }
        for uncertain in [
            br"{\rtf1\ansi\rtlpar\qr \u1508?\u1512?\u1497?}".as_slice(),
            &wide,
        ] {
            loss(uncertain, target, Category::ParagraphFormatting);
            let strict = Options::new()
                .limits(litchi_convert::Limits::default().max_findings(0))
                .on_loss(OnLoss::Fail);
            assert!(matches!(
                convert(uncertain, target, &strict),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn bookmarks_do_not_split_collapsible_whitespace() {
    let input = odt(
        "",
        r#"<t:p>A <t:bookmark-start t:name="Item"/> Berry <t:bookmark-end t:name="Item"/> Z</t:p>"#,
    );
    let result = xml(&input, "/word/document.xml");
    let doc = roxmltree::Document::parse(&result).unwrap();
    let text: String = doc
        .descendants()
        .filter(|n| n.tag_name().name() == "t")
        .filter_map(|n| n.text())
        .collect();
    assert_eq!(text, "A Berry Z");
}

#[test]
fn an_unreferenced_master_does_not_pass_the_rendering_contract() {
    let input = odt(
        r#"<o:master-styles><s:master-page s:name="Page"><s:header><t:p>Extra</t:p></s:header></s:master-page></o:master-styles>"#,
        "<t:p>Body</t:p>",
    );
    for target in [F::Doc, F::Docx] {
        loss(&input, target, Category::HeadersFooters);
    }
}

#[test]
fn unicode_fallback_counts_controls_and_stops_at_group_boundaries() {
    for (input, part) in [
        (
            br"{\rtf1\ansi\uc2\u233?\b Plain}".as_slice(),
            "/word/document.xml",
        ),
        (
            br"{\rtf1\ansi{\header\uc2\u233?\b Plain}Body}",
            "/word/header1.xml",
        ),
        (
            br"{\rtf1\ansi Body{\footnote\uc2\u233?\b Plain}}",
            "/word/footnotes.xml",
        ),
    ] {
        let out = xml(input, part);
        assert!(
            out.contains("é") && out.contains("Plain") && !out.contains("<w:b/>"),
            "{out}"
        );
    }
    let out = xml(
        br"{\rtf1\ansi\uc1\u233{\b Bold}Plain{\i\u233}End}",
        "/word/document.xml",
    );
    assert!(
        out.contains("<w:b/>")
            && out.contains("Bold")
            && out.contains("Plain")
            && out.contains("End"),
        "{out}"
    );
}

#[test]
fn nonpositive_picture_goals_use_intrinsic_dimensions_per_axis() {
    let original = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/n192129.rtf"
    );
    let source = std::str::from_utf8(original).unwrap();
    for (goals, expected) in [
        (r"\picwgoal0 \pichgoal0", (152400, 152400)),
        (r"\picwgoal-1 \pichgoal1440", (152400, 914400)),
        (r"\picwgoal720 \pichgoal0", (457200, 152400)),
    ] {
        let data = source.replace(r"\picwgoal0 \pichgoal0", goals);
        let out = xml(data.as_bytes(), "/word/document.xml");
        let doc = roxmltree::Document::parse(&out).unwrap();
        let extent = doc
            .descendants()
            .find(|n| n.tag_name().name() == "extent")
            .unwrap();
        let axis = |key| extent.attribute(key).unwrap().parse::<i64>().unwrap();
        assert_eq!((axis("cx"), axis("cy")), expected);
        loss(data.as_bytes(), F::Docx, Category::Images);
    }
}

#[test]
fn page_break_before_obeys_explicit_zero() {
    for (control, enabled) in [
        (r"\pagebb0", false),
        (r"\pagebb\pagebb0", false),
        (r"\pagebb", true),
        (r"\pagebb1", true),
    ] {
        let input = format!(r"{{\rtf1\ansi {control} One\par Two\par Three}}");
        assert_eq!(
            xml(input.as_bytes(), "/word/document.xml").contains("<w:pageBreakBefore/>"),
            enabled,
            "{control}"
        );
    }
}

#[test]
fn default_character_style_does_not_recolor_unstyled_paragraphs() {
    let input = odt(
        r##"<o:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:default-style s:family="text"><s:text-properties f:color="#ffffff"/></s:default-style></o:styles>"##,
        "<t:p>Amount due</t:p><t:p>USD 3500</t:p>",
    );
    assert!(
        !xml(&input, "/word/styles.xml")
            .to_lowercase()
            .contains("ffffff")
    );
    for target in [F::Docx, F::Doc] {
        loss(&input, target, Category::CharacterFormatting);
    }
}

#[test]
fn nested_named_character_styles_retain_enclosing_color() {
    let input = odt(
        r##"<o:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Outer" s:family="text"><s:text-properties f:color="#ffffff"/></s:style><s:style s:name="Inner" s:family="text"><s:text-properties f:font-style="italic"/></s:style></o:styles>"##,
        r#"<t:p><t:span t:style-name="Outer">Pre <t:span t:style-name="Inner">USD 3500</t:span> Post</t:span></t:p>"#,
    );
    let out = xml(&input, "/word/document.xml");
    let doc = roxmltree::Document::parse(&out).unwrap();
    let run = doc
        .descendants()
        .find(|node| node.text() == Some("USD 3500"))
        .unwrap()
        .parent()
        .unwrap();
    assert!(
        run.descendants().any(|n| n.tag_name().name() == "color"
            && n.attributes()
                .any(|a| a.value().eq_ignore_ascii_case("ffffff"))),
        "{out}"
    );
    assert!(run.descendants().any(|n| n.tag_name().name() == "i"));
    for target in [F::Docx, F::Doc] {
        loss(&input, target, Category::CharacterFormatting);
    }
}

#[test]
fn rendering_contract_excludes_context_sensitive_rtf() {
    use Category::*;
    for (control, category) in [
        (r"{\uc1 A\u233\v HiddenText}Visible", CharacterFormatting),
        (r"\uc1 \u233\b Bold", CharacterFormatting),
        (r"\pagebb0 One\par Two\par Three", ParagraphFormatting),
        (r"\pagebb One\par Two", ParagraphFormatting),
        (r"\sbauto1 One\par Two", ParagraphFormatting),
        (r"\saauto1 One\par Two", ParagraphFormatting),
        (r"One\par\fs48\par Two", ParagraphFormatting),
        (r"One\par\v\par\v0 Two", ParagraphFormatting),
        (r"Alpha{\qr Beta}Delta\par End", ParagraphFormatting),
        (r"Alpha{\qc Beta\par Delta}End", ParagraphFormatting),
        (
            r"{\header \qr \super {\field{\*\fldinst PAGE}{\fldrslt 1}}}One\page Two",
            HeadersFooters,
        ),
        (r"{\footer \qr \sub Footer}Body", HeadersFooters),
        (
            r"\deff1{\fonttbl{\f0 Arial;}{\f1 Courier New;}}Implicit",
            Fonts,
        ),
        (
            r"\deff1{\fonttbl{\f0 Arial;}{\f1 Courier New;}}\f0 First\plain Reset",
            Fonts,
        ),
        (
            r#"{\info{\title Fruit}}Pre {\field{\*\fldinst TITLE "Spring"}{\fldrslt Stored}} Post"#,
            Fields,
        ),
        (r"{\field{\*\fldinst PAGE \\* ROMAN}{\fldrslt 1}}", Fields),
        (r"\qj Before\line End", ParagraphFormatting),
        (
            r"{\colortbl;\red255\green0\blue0;}\ul\ulc1 Underlined",
            CharacterFormatting,
        ),
    ] {
        let input = format!(r"{{\rtf1\ansi {control}}}");
        for target in [F::Docx, F::Doc] {
            loss(input.as_bytes(), target, category);
        }
    }
}

#[test]
fn rendering_contract_excludes_relative_sizes_implicit_anchors_and_aligned_spaces() {
    let relative = odt(
        r#"<o:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:family="paragraph" s:name="Parent"><s:text-properties f:font-size="20pt"/></s:style><s:style s:family="paragraph" s:name="Child" s:parent-style-name="Parent"><s:text-properties f:font-size="50%"/></s:style></o:styles>"#,
        r#"<t:p t:style-name="Child">Berry</t:p>"#,
    );
    let trailing = odt(
        r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:family="paragraph" s:name="Right"><s:paragraph-properties f:text-align="right"/></s:style></o:automatic-styles>"#,
        r#"<t:p t:style-name="Right">Price<t:s t:c="6"/></t:p>"#,
    );
    let implicit = image("", "", "");
    assert!(xml(&implicit, "/word/document.xml").contains("<wp:anchor"));
    for target in [F::Docx, F::Doc] {
        loss(&relative, target, Category::CharacterFormatting);
        loss(&implicit, target, Category::Images);
        loss(&trailing, target, Category::ParagraphFormatting);
    }
}

#[test]
fn source_pair_kerning_is_explicit_in_word_defaults() {
    for input in [
        br"{\rtf1\ansi Word Two}".as_slice(),
        &odt("", "<t:p>Word Two</t:p>"),
    ] {
        let styles = xml(input, "/word/styles.xml");
        assert!(styles.contains(r#"<w:kern w:val="1""#), "{styles}");
    }
    let setting = xml(br"{\rtf1\ansi\kerning24 Word}", "/word/document.xml");
    assert!(setting.contains(r#"<w:kern w:val="24""#));
}

#[test]
fn unicode_fallback_controls_have_a_distinct_permissive_warning() {
    use litchi_convert::Reason;
    for control in [r"\v", r"\b", r"\page", r"\emdash"] {
        let input = format!(r"{{\rtf1\ansi {{\uc1 A\u233{control} HiddenText}}Visible}}");
        for target in [F::Docx, F::Doc] {
            let result = convert(input.as_bytes(), target, &Options::new()).unwrap();
            assert!(
                result
                    .report
                    .findings_in(Category::CharacterFormatting)
                    .any(|f| f.reason == Reason::AmbiguousUnicodeFallback)
            );
            assert!(matches!(
                convert(
                    input.as_bytes(),
                    target,
                    &Options::new().on_loss(OnLoss::Fail)
                ),
                Err(Error::LossRefused { .. })
            ));
        }
    }
    for input in [
        br"{\rtf1\ansi {\uc2 A\u233?\v HiddenText}Visible}".as_slice(),
        br"{\rtf1\ansi {\header\uc2 A\u233?\b Text}Body}",
        br"{\rtf1\ansi Body{\footnote\uc2 A\u233?\i Text}}",
    ] {
        let source = litchi_rtf::Package::from_bytes(input).unwrap();
        assert!(source.has_unicode_fallback_control());
        let result = convert(input, F::Docx, &Options::new()).unwrap();
        assert!(
            result
                .report
                .findings()
                .iter()
                .any(|f| f.reason == Reason::AmbiguousUnicodeFallback)
        );
    }
    for input in [
        br"{\rtf1\ansi\uc1 Caf\u233? noir}".as_slice(),
        br"{\rtf1\ansi\uc0 Caf\u233  noir}",
    ] {
        for target in [F::Docx, F::Doc] {
            let result = convert(input, target, &Options::new().on_loss(OnLoss::Fail)).unwrap();
            assert!(result.report.findings().is_empty());
        }
    }
}

#[test]
fn strict_rtf_text_requires_matching_readback() {
    for input in [
        r"{\rtf1\ansi Dear Taylor,\par This is a longer paragraph with punctuation. Word, April and May.\par Regular text.}",
        r"{\rtf1\ansi\b1 Bold\b0  and \i1 italic\i0 .\par\pard\qc Center}",
        r"{\rtf1\ansi\deff0{\fonttbl{\f0\fnil\fcharset0 Arial;}}\pard\f0\fs22 Typed\par Second}",
        r"{\rtf1\ansi {\colortbl;\red200\green0\blue0;}\cf1 Red\cf0  default}",
        r"{\rtf1\ansi\pard\li720\ri360\fi180\sa120 Text.\par\pard\tx1440 First\tab Last}",
        r"{\rtf1\ansi\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440 Letter}",
        r"{\rtf1\ansi \trowd\cellx2400\cellx4800\pard\intbl One\cell Two\cell\row}",
    ] {
        for target in [F::Docx, F::Doc] {
            if input.contains(r"\fonttbl") || (target == F::Doc && input.contains(r"\trowd")) {
                require_readback_refusal(input.as_bytes(), target);
                continue;
            }
            let result = convert(
                input.as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            );
            assert!(result.is_ok(), "{input} {target:?} {:?}", result.err());
        }
    }
    // A new DOC has the default tab distance of RTF, half an inch.
    loss(
        br"{\rtf1\ansi\deftab1440 First\tab Last}",
        F::Doc,
        Category::ParagraphFormatting,
    );
}

#[test]
fn rtf_mark_state_survives_groups_and_late_paragraph_controls_are_refused() {
    for body in [
        r"\fs48 {\plain X}\par\par\plain Next",
        r"\b {\plain X}\par\par\plain Next",
        r"First\li1440\par\pard Last",
        r"{\i First}\sa240\par\pard Last",
        r"\'41\sl480\par\pard Last",
        r"\bullet\fi360 Last",
    ] {
        let input = format!(r"{{\rtf1\ansi {body}}}");
        for target in [F::Docx, F::Doc] {
            loss(input.as_bytes(), target, Category::ParagraphFormatting);
        }
    }
}

#[test]
fn independent_lists_and_formatted_labels_require_numbering_findings() {
    let styles = r##"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><t:list-style s:name="Steps"><t:list-level-style-number t:level="1" s:num-format="1" s:num-suffix="."><s:list-level-properties t:list-level-position-and-space-mode="label-alignment"><s:list-level-label-alignment t:label-followed-by="listtab" t:list-tab-stop-position="0.5in" f:margin-left="0.5in" f:text-indent="-0.5in"/></s:list-level-properties></t:list-level-style-number></t:list-style><s:style s:name="White" s:family="paragraph"><s:text-properties f:color="#ffffff"/></s:style></o:automatic-styles>"##;
    let list =
        r#"<t:list t:style-name="Steps"><t:list-item><t:p>Fruit</t:p></t:list-item></t:list>"#;
    let formatted = list.replace("<t:p>", r#"<t:p t:style-name="White">"#);
    for body in [
        list.repeat(2),
        format!("{list}<t:p>Next</t:p>{list}"),
        formatted,
    ] {
        for target in [F::Docx, F::Doc] {
            loss(&odt(styles, &body), target, Category::Numbering);
        }
    }
    let input=br"{\rtf1\ansi {\*\listtable{\list\listtemplateid1\listsimple{\listlevel\levelnfc0\leveljc0\levelfollow0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}\li720\fi-720}\listid1}}{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\pard\li720\fi-720\ls1\ilvl0 \fs48 First\par}";
    for target in [F::Docx, F::Doc] {
        loss(input, target, Category::Numbering);
    }
}

#[test]
fn cell_layout_tabs_and_empty_marks_are_checked_in_their_own_context() {
    let styles = r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:name="Break" s:family="paragraph"><s:paragraph-properties f:break-before="page"/></s:style><s:style s:name="Indent" s:family="paragraph"><s:paragraph-properties f:margin-left="0.25in"/></s:style><s:style s:name="Large" s:family="paragraph"><s:text-properties f:font-size="24pt"/></s:style></o:automatic-styles>"#;
    let table = r#"<c:table><c:table-column/><c:table-column/><c:table-row><c:table-cell><t:p t:style-name="Break">A</t:p></c:table-cell><c:table-cell><t:p>B</t:p></c:table-cell></c:table-row></c:table>"#;
    loss(&odt(styles, table), F::Docx, Category::Tables);
    for body in [
        r#"<t:p t:style-name="Indent">A<t:tab/>B</t:p>"#,
        r#"<t:p t:style-name="Large"/>"#,
    ] {
        for target in [F::Docx, F::Doc] {
            loss(&odt(styles, body), target, Category::ParagraphFormatting);
        }
    }
    let local=br#"{\rtf1\ansi {\field{\*\fldinst HYPERLINK \\l "Here"}{\fldrslt First}}\par {\*\bkmkstart Here}Next{\*\bkmkend Here}}"#;
    loss(local, F::Doc, Category::Fields);
}

#[test]
fn individually_verified_properties_do_not_authorize_unverified_combinations() {
    for target in [F::Docx, F::Doc] {
        for body in [
            r"\qc\fs36 Enlarged center",
            r"\li720\tx1440 First\tab Last",
            r"\qr One\tab Two",
        ] {
            let data = format!(r"{{\rtf1\ansi {body}}}");
            loss(data.as_bytes(), target, Category::ParagraphFormatting);
        }
        let original = String::from_utf8(image("", r#"t:anchor-type="as-char""#, "")).unwrap();
        let small = original
            .replace("2in", "0.1in")
            .replace("height=\"1in\"", "height=\"0.1in\"");
        loss(small.as_bytes(), target, Category::Images);
    }
}

#[test]
fn literal_family_is_independent_of_font_face_ids() {
    let make = |attr: &str| {
        odt(
            &format!(
                r#"<o:font-face-decls><s:font-face s:name="Courier New" v:font-family="Arial"/></o:font-face-decls><o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><s:style s:family="text" s:name="T"><s:text-properties {attr}/></s:style></o:automatic-styles>"#
            ),
            r#"<t:p><t:span t:style-name="T">Wide type</t:span></t:p>"#,
        )
    };
    for (attr, face) in [
        (r#"f:font-family="Courier New""#, "Courier New"),
        (r#"s:font-name="Courier New""#, "Arial"),
    ] {
        let data = xml(&make(attr), "/word/document.xml");
        assert!(data.contains(&format!(r#"w:ascii="{face}""#)), "{data}");
    }
    for target in [F::Docx, F::Doc] {
        loss(&make(r#"s:font-name="Unknown""#), target, Category::Fonts);
    }
}

#[test]
fn implicit_color_is_independent_of_concrete_entry_zero() {
    let input=br"{\rtf1\ansi {\colortbl\red255\green255\blue255;\red0\green0\blue0;}{\cf1 USD }-{\cf1 7400.00}{\cf0 White{\plain Black}White}End}";
    let data = xml(input, "/word/document.xml");
    let doc = roxmltree::Document::parse(&data).unwrap();
    let styles = xml(input, "/word/styles.xml");
    let defaults = roxmltree::Document::parse(&styles).unwrap();
    let color = |node: roxmltree::Node<'_, '_>| {
        node.descendants()
            .find(|n| n.tag_name().name() == "color")
            .and_then(|c| c.attributes().find(|a| a.name() == "val"))
            .map(|a| a.value().to_ascii_uppercase())
    };
    let default = color(defaults.root_element()).unwrap();
    for node in doc.descendants().filter(|n| n.tag_name().name() == "t") {
        let value = color(node.parent().unwrap()).unwrap_or_else(|| default.clone());
        assert_eq!(
            value,
            if node.text() == Some("White") {
                "FFFFFF"
            } else {
                "000000"
            },
            "{data}"
        );
    }
}

fn odt_with_declared_defaults(text: &str) -> String {
    let props = r#"<o:automatic-styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <s:style s:name="Body" s:family="paragraph">
          <s:paragraph-properties f:widows="2" f:orphans="2" f:text-align="left" s:writing-mode="lr-tb"/>
          <s:text-properties s:letter-kerning="true" f:font-family="Times New Roman" f:font-size="12pt" f:language="en" f:country="US"/>
        </s:style>
        <s:page-layout s:name="Sheet"><s:page-layout-properties f:page-width="8.5in" f:page-height="11in" f:margin="56.7pt" s:writing-mode="lr-tb"/></s:page-layout>
        </o:automatic-styles>
        <o:master-styles><s:master-page s:name="Standard" s:page-layout-name="Sheet"/></o:master-styles>"#;
    let src = odt(props, &format!(r#"<t:p t:style-name="Body">{text}</t:p>"#));
    format!(
        "<?xml version=\"1.0\"?>{}",
        String::from_utf8(src)
            .unwrap()
            .replace("o:", "office:")
            .replace("xmlns:o=", "xmlns:office=")
    )
}

fn require_readback_refusal(input: &[u8], target: F) {
    require_default_refusal(input, target, litchi_convert::Reason::OutputNotEquivalent);
}

fn require_default_refusal(input: &[u8], target: F, reason: litchi_convert::Reason) {
    let normal = convert(input, target, &Options::new()).unwrap();
    assert!(
        normal.report.findings().is_empty(),
        "{:?}",
        normal.report.findings()
    );
    for verify in [false, true] {
        let options = Options::new().verify_output(verify).on_loss(OnLoss::Fail);
        let err = convert(input, target, &options).unwrap_err();
        assert!(
            matches!(&err,Error::LossRefused{finding} if finding.reason == reason),
            "{err}"
        );
    }
}

#[test]
fn strict_readback_resolves_tabs_gutters_and_item_spaces() {
    for target in [F::Doc, F::Docx] {
        require_readback_refusal(br"{\rtf1\ansi \gutter720\sectd Invoice}", target);
        require_default_refusal(
            br"{\rtf1\ansi \trowd\cellx2400\cellx4800\pard\intbl 0          1\cell Next\cell\row}",
            target,
            litchi_convert::Reason::ImplicitLanguage,
        );
        require_readback_refusal(
            br"{\rtf1\ansi \trowd\cellx2400\cellx4800\pard\intbl X          1\cell Next\cell\row}",
            target,
        );
        require_readback_refusal(
            odt_with_declared_defaults("Left<t:tab/>Right").as_bytes(),
            target,
        );
        let dir = tempfile::tempdir().unwrap();
        let input = dir.path().join("in.rtf");
        let output = dir.path().join(if target == F::Docx {
            "out.docx"
        } else {
            "out.doc"
        });
        std::fs::write(&input, br"{\rtf1\ansi \gutter720\sectd Invoice}").unwrap();
        std::fs::write(&output, b"untouched").unwrap();
        let options = Options::new()
            .on_loss(OnLoss::Fail)
            .verify_output(false)
            .limits(litchi_convert::Limits::new().max_findings(0));
        assert!(matches!(
            litchi_convert::convert_file(&input, &output, &options),
            Err(Error::LossRefused { .. })
        ));
        assert_eq!(std::fs::read(&output).unwrap(), b"untouched");
    }
}

#[test]
fn an_additional_automatic_palette_slot_is_ambiguous_for_consumers() {
    let input =
        br"{\rtf1\ansi {\colortbl;\red255\green255\blue255;;\red0\green0\blue0;}{\cf1 {Rate 479}}}";
    for target in [F::Doc, F::Docx] {
        loss(input, target, Category::CharacterFormatting);
    }
    assert!(xml(input, "/word/document.xml").contains("FFFFFF"));
}

#[test]
fn strict_odt_defaults_must_come_from_the_selected_layout_and_paragraph() {
    use litchi_convert::Reason;
    let explicit = odt_with_declared_defaults("AVAV To Wo");
    for target in [F::Docx, F::Doc] {
        for (property, why) in [
            (r#"f:page-width="8.5in""#, Reason::ImplicitPageSize),
            (r#"f:page-height="11in""#, Reason::ImplicitPageSize),
            (
                r#"s:writing-mode="lr-tb""#,
                Reason::ImplicitWritingDirection,
            ),
            (r#"s:letter-kerning="true""#, Reason::ImplicitKerning),
            (r#"f:margin="56.7pt""#, Reason::ImplicitPageMargins),
            (r#"f:text-align="left""#, Reason::ImplicitParagraphAlignment),
            (
                r#"f:font-family="Times New Roman""#,
                Reason::ImplicitFontFamily,
            ),
            (r#"f:font-size="12pt""#, Reason::ImplicitFontSize),
            (
                r#"f:language="en" f:country="US""#,
                Reason::ImplicitLanguage,
            ),
        ] {
            let input = explicit.replace(property, "");
            assert_ne!(input, explicit);
            require_default_refusal(input.as_bytes(), target, why);
        }
        let mixed = explicit.replace("</t:p>", "</t:p><t:p>Unstyled</t:p>");
        require_default_refusal(mixed.as_bytes(), target, Reason::ImplicitKerning);
    }
}

#[test]
fn asian_type_size_is_scoped_even_when_the_value_equals_the_western_default() {
    use litchi_convert::Reason;
    let control = r"{\rtf1\ansi{\fonttbl{\f0\fnil\fcharset128 Arial Unicode MS;}}{\f0\fs24\lang1033 \u26085?\u26412?}\par}";
    // The explicit size resolves this property, but the Japanese-only
    // paragraph still lacks a complete declaration for both scripts.
    require_default_refusal(control.as_bytes(), F::Docx, Reason::ImplicitLanguage);
    for replacement in ["", r"{\fs24}", r"\fs24\plain\f0"] {
        let source = control.replace(r"\fs24", replacement);
        require_default_refusal(source.as_bytes(), F::Docx, Reason::ImplicitEastAsianSize);
    }
}

#[test]
fn only_the_master_selected_by_the_first_paragraph_supplies_the_page() {
    let standard = odt_with_declared_defaults("Body text");
    let unused = standard.replace(r#"s:name="Standard""#, r#"s:name="Other""#);
    let named = unused.replace(
        r#"s:family="paragraph""#,
        r#"s:family="paragraph" s:master-page-name="Other""#,
    );
    let unresolved = named.replace(
        r#"s:master-page-name="Other""#,
        r#"s:master-page-name="Missing""#,
    );
    let options = Options::new().on_loss(OnLoss::Fail);
    for target in [F::Docx, F::Doc] {
        for source in [&unused, &unresolved] {
            require_default_refusal(
                source.as_bytes(),
                target,
                litchi_convert::Reason::ImplicitPageSize,
            );
        }
        for source in [&standard, &named] {
            convert(source.as_bytes(), target, &options).unwrap();
        }
    }
}

#[test]
fn end_spaces_affect_the_position_of_right_and_centered_paragraphs() {
    for side in ["right", "center"] {
        for target in [F::Docx, F::Doc] {
            let text = odt_with_declared_defaults("Amount 1").replace(
                r#"f:text-align="left""#,
                &format!(r#"f:text-align="{side}""#),
            );
            convert(
                text.as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            )
            .unwrap();
            for suffix in [" ", "\t \n", "<t:span> </t:span>"] {
                let input = text.replace("</t:p>", &format!("{suffix}</t:p>"));
                require_readback_refusal(input.as_bytes(), target);
            }
        }
    }
}

#[test]
fn page_margins_require_shorthand_alone_or_a_complete_set_of_sides() {
    use litchi_convert::Reason;
    let input = odt_with_declared_defaults("Line of text");
    let shorthand = r#"f:margin="56.7pt""#;
    let all =
        r#"f:margin-left="2in" f:margin-right="1in" f:margin-top="1in" f:margin-bottom="1in""#;
    for target in [F::Docx, F::Doc] {
        let options = Options::new().on_loss(OnLoss::Fail);
        for valid in [shorthand, all] {
            let src = input.replace(shorthand, valid);
            convert(src.as_bytes(), target, &options).unwrap();
        }
        for side in ["left", "right", "top", "bottom"] {
            let item = format!(r#"f:margin-{side}="2in""#);
            for attrs in [
                item.clone(),
                format!("{item} {shorthand}"),
                format!("{shorthand} {item}"),
            ] {
                let src = input.replace(shorthand, &attrs);
                require_default_refusal(src.as_bytes(), target, Reason::ImplicitPageMargins);
            }
        }
        let mixed = input.replace(shorthand, &format!("{all} {shorthand}"));
        require_default_refusal(mixed.as_bytes(), target, Reason::ImplicitPageMargins);
    }
}

#[test]
fn a_strong_letter_must_occur_in_each_visible_paragraph() {
    use litchi_convert::Reason;
    for target in [F::Docx, F::Doc] {
        for (xml, rtf) in [
            ("€", r"\u8364?"),
            ("———", r"\emdash\emdash\emdash"),
            ("• • •", r"\bullet  \bullet  \bullet"),
            ("123.00", "123.00"),
            ("---", "---"),
        ] {
            let source = odt_with_declared_defaults(&format!(
                r#"Heading</t:p><t:p t:style-name="Body">{xml}</t:p><t:p t:style-name="Body">End"#
            ));
            require_default_refusal(source.as_bytes(), target, Reason::ImplicitLanguage);
            let source = format!(r"{{\rtf1\ansi Heading\par {rtf}\par End}}");
            require_default_refusal(source.as_bytes(), target, Reason::ImplicitLanguage);
        }
        let options = Options::new().on_loss(OnLoss::Fail);
        for source in [
            r"{\rtf1\ansi \u8364?A}",
            r"{\rtf1\ansi \u937?}",
            r"{\rtf1\ansi \u1046?}",
        ] {
            convert(source.as_bytes(), target, &options).unwrap();
        }
        // PAGE's instruction is not visible text. Nor does a strong
        // letter in one cell supply a script for the adjacent cell.
        require_default_refusal(
            br"{\rtf1\ansi {\field{\*\fldinst PAGE}{\fldrslt 1}}}",
            target,
            Reason::ImplicitLanguage,
        );
        require_default_refusal(
            br"{\rtf1\ansi \trowd\cellx2400\cellx4800\pard\intbl One\cell 123\cell\row}",
            target,
            Reason::ImplicitLanguage,
        );
    }
}

#[test]
fn odt_uses_the_original_lexical_form_for_strict_layout_admission() {
    let src = odt_with_declared_defaults("Words on the page");
    let sides = src.replace(
        r#"f:margin="56.7pt""#,
        r#"f:margin-top="1in" f:margin-bottom="1in" f:margin-left="1in" f:margin-right="1in""#,
    );
    for target in [F::Doc, F::Docx] {
        for (original, key) in [
            (&src, "margin"),
            (&src, "page-width"),
            (&src, "page-height"),
            (&sides, "margin-left"),
            (&sides, "margin-right"),
            (&sides, "margin-top"),
            (&sides, "margin-bottom"),
            (&src, "font-size"),
        ] {
            let attr = format!("f:{key}=\"");
            let malformed = original.replace(&attr, &format!("{attr}+"));
            assert_ne!(&malformed, original);
            let normal = mapped(malformed.as_bytes(), target);
            assert_eq!(
                normal.output,
                convert(original.as_bytes(), target, &Options::new())
                    .unwrap()
                    .output,
                "permissive layout changed for {key}"
            );
        }
        for value in [
            "1.in",
            ".5in",
            "01.0000in",
            "0in",
            "72pt",
            "2.54cm",
            "25.4mm",
        ] {
            let input = src.replace("56.7pt", value);
            convert(
                input.as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            )
            .unwrap();
        }
    }
}

#[test]
fn overlong_rtf_arguments_cannot_masquerade_as_verified_values() {
    let digits = "0".repeat(100);
    for arg in [
        format!(r"\fs{digits}24 Text"),
        format!(r"\margl{digits}1440 Text"),
        format!(r"\u{digits}233? Text"),
        format!(r"{{\colortbl;\red{digits}255\green0\blue0;}}\cf1 Red\cf0 Text"),
        format!(r"\trowd\cellx{digits}2400\cellx4800\pard\intbl One\cell Two\cell\row"),
    ] {
        let src = format!(r"{{\rtf1\ansi {arg}}}");
        for target in [F::Docx, F::Doc] {
            mapped(src.as_bytes(), target);
        }
    }
}

#[test]
fn signed_zero_respects_the_margin_type_and_styles_cannot_combine_duplicate_properties() {
    let src = odt_with_declared_defaults("Word");
    let sides = src.replace(
        r#"f:margin="56.7pt""#,
        r#"f:margin-top="1in" f:margin-bottom="1in" f:margin-left="-0in" f:margin-right="1in""#,
    );
    for target in [F::Docx, F::Doc] {
        convert(
            sides.as_bytes(),
            target,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        for invalid in [
            src.replace("56.7pt", "-0in"),
            sides.replace(r#"f:margin-top="1in""#, r#"f:margin-top="-0in""#),
            src.replace(
                r#" f:language="en" f:country="US""#,
                r#"/><s:text-properties f:language="en" f:country="US""#,
            ),
            src.replacen(
                r#" s:writing-mode="lr-tb"/>"#,
                r#"/><s:paragraph-properties s:writing-mode="lr-tb"/>"#,
                1,
            ),
        ] {
            assert_ne!(invalid, src);
            mapped(invalid.as_bytes(), target);
        }
    }
}

#[test]
fn repeated_style_names_are_scoped_by_family_and_part() {
    use litchi_convert::Reason;

    let document = odt_with_declared_defaults("Apple");
    let insert = |other: &str| {
        document.replacen(
            r#"<s:style s:name="Body""#,
            &format!(r#"{other}<s:style s:name="Body""#),
            1,
        )
    };
    let first = r#"<s:style s:name="Body" s:family="paragraph"><s:text-properties f:font-size="20pt"/></s:style>"#;
    let duplicate = insert(first);
    let different_family = insert(&first.replace("paragraph", "text"));
    for target in [F::Doc, F::Docx] {
        require_default_refusal(duplicate.as_bytes(), target, Reason::DuplicateStyleName);
        let normal = |s: &str| {
            convert(s.as_bytes(), target, &Options::new())
                .unwrap()
                .output
        };
        assert_eq!(normal(&document), normal(&duplicate));
        convert(
            different_family.as_bytes(),
            target,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
    }
}

#[test]
fn repeated_list_style_and_font_face_names_are_ambiguous_even_when_unused() {
    use litchi_convert::Reason;
    let document = odt_with_declared_defaults("Apple");
    let list = r#"<t:list-style s:name="L"><t:list-level-style-number t:level="1" s:num-format="1" s:num-suffix="."/></t:list-style>"#;
    let face = r#"<s:font-face s:name="Face" v:font-family="Arial"/>"#;
    let lists = document.replace(
        "</office:automatic-styles>",
        &format!("{list}{list}</office:automatic-styles>"),
    );
    let faces = document.replace(
        "<office:automatic-styles",
        &format!(
            "<office:font-face-decls>{face}{face}</office:font-face-decls><office:automatic-styles"
        ),
    );
    for (src, category) in [(lists, Category::Numbering), (faces, Category::Fonts)] {
        let error = convert(
            src.as_bytes(),
            F::Docx,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap_err();
        assert!(
            matches!(&error, Error::LossRefused { finding } if finding.category == category && finding.reason == Reason::DuplicateStyleName),
            "{error}"
        );
    }
}

#[test]
fn unterminated_colour_entries_are_retained_only_for_permissive_import() {
    use litchi_convert::Reason;
    for (entry, index) in [
        (r"\red255\green0\blue0", 1),
        // The missing delimiter is a property of the table even when
        // the visible run selects an earlier entry.
        (r"\red255\green0\blue0;\red0\green0\blue255", 1),
        (r"\red255\green0\blue0;\red0\green0\blue255", 2),
    ] {
        let source = |end: &str| {
            format!(r"{{\rtf1\ansi {{\colortbl;{entry}{end}}}Alpha {{\cf{index} beta}} gamma}}")
        };
        for target in [F::Docx, F::Doc] {
            let good = convert(
                source(";").as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            )
            .unwrap();
            for end in ["", " ", "\r\n"] {
                let incomplete = source(end);
                require_default_refusal(
                    incomplete.as_bytes(),
                    target,
                    Reason::UnterminatedColorEntry,
                );
                assert_eq!(
                    convert(incomplete.as_bytes(), target, &Options::new())
                        .unwrap()
                        .output,
                    good.output
                );
            }
        }
    }
}

#[test]
fn strict_page_geometry_requires_an_inch_after_both_margins() {
    use litchi_convert::Reason;
    let base = odt_with_declared_defaults("A").replace("56.7pt", "36pt");
    for target in [F::Docx, F::Doc] {
        for side in ["8.5in", "11in"] {
            let boundary = base.replace(side, "144pt");
            convert(
                boundary.as_bytes(),
                target,
                &Options::new().on_loss(OnLoss::Fail),
            )
            .unwrap();
            for size in ["143.95pt", "84pt", "72pt", "40pt"] {
                let narrow = base.replace(side, size);
                require_default_refusal(narrow.as_bytes(), target, Reason::InsufficientTextArea);
            }
        }
    }
}
