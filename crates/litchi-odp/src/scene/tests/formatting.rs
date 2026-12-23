use super::*;
use litchi_odf_common::value::{Length, LengthOrPercent, LengthUnit, RGBColor};

/// The sample with style and fo bindings and two automatic styles: the
/// title paragraph's `P1` (no text properties) and the span's `T1` (bold).
fn styled() -> String {
    sample()
        .replacen(
            r#"xmlns:table="#,
            concat!(
                r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
                r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
                r#"xmlns:table="#
            ),
            1,
        )
        .replacen(
            "<office:body>",
            concat!(
                r#"<office:automatic-styles>"#,
                r#"<style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>"#,
                r##"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#112233"/></style:style>"##,
                r#"</office:automatic-styles><office:body>"#
            ),
            1,
        )
}

fn edit(build: impl FnOnce(&mut TextPropertyUpdate)) -> TextPropertyUpdate {
    let mut properties = TextPropertyUpdate::new();
    build(&mut properties);
    properties
}

#[test]
fn automatic_styles_are_indexed() {
    let xml = styled();
    let scene = Scene::parse(&xml).unwrap();
    let styles = scene.automatic_styles(&xml).unwrap();
    assert_eq!(styles.as_slice().len(), 2);
    let span = &scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0].runs()[1];
    let properties = styles.run_text_properties(span).unwrap();
    assert_eq!(properties.bold(), Some(true));
    assert_eq!(properties.color(), Some(RGBColor::new(0x11, 0x22, 0x33)));
    assert_eq!(properties.italic(), None);
    let paragraph = &scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0];
    let local = styles.paragraph_text_properties(paragraph).unwrap();
    assert_eq!(
        styles
            .resolve_paragraph(&CommonStyles::default(), paragraph)
            .align(),
        Some(litchi_odf_common::value::TextAlign::Center)
    );
    assert_eq!(local.bold(), None);
    assert_eq!(local.size(), None);
    assert!(styles.get("text", "P1").is_none());
}

#[test]
fn span_formatting_derives_a_new_style() {
    let xml = styled();
    let changed = apply(
        &xml,
        &[Change::SetTextProperties {
            story: title(0),
            paragraph: 0,
            run: Some(1),
            properties: edit(|properties| {
                properties.italic = Some(true);
                properties.size = Some(points(24.0));
            }),
        }],
    );
    let scene = Scene::parse(&changed).unwrap();
    let styles = scene.automatic_styles(&changed).unwrap();
    let span = &scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0].runs()[1];
    assert_ne!(span.style_name(), Some("T1"));
    let properties = styles.run_text_properties(span).unwrap();
    // Kept from T1, and added.
    assert_eq!(properties.bold(), Some(true));
    assert_eq!(properties.color(), Some(RGBColor::new(0x11, 0x22, 0x33)));
    assert_eq!(properties.italic(), Some(true));
    assert_eq!(
        properties.size(),
        Some(LengthOrPercent::Length(points(24.0)))
    );
    // T1 itself is unchanged.
    assert_eq!(
        styles.get("text", "T1").unwrap().text_properties().italic(),
        None
    );
    assert_eq!(scene.pages()[0].objects()[0].text(), "Hello big world");
}

#[test]
fn plain_text_runs_are_wrapped_and_paragraphs_restyled() {
    let xml = styled();
    let changed = apply(
        &xml,
        &[
            Change::SetTextProperties {
                story: title(0),
                paragraph: 0,
                run: Some(0),
                properties: edit(|properties| properties.underline = Some(true)),
            },
            Change::SetRunText {
                story: title(0),
                paragraph: 0,
                run: 0,
                text: "Hi".into(),
            },
            Change::SetTextProperties {
                story: title(0),
                paragraph: 0,
                run: None,
                properties: edit(|properties| properties.font = Some("Liberation Sans".into())),
            },
            Change::SetTextProperties {
                story: title(1),
                paragraph: 0,
                run: None,
                properties: edit(|properties| properties.bold = Some(true)),
            },
        ],
    );
    let scene = Scene::parse(&changed).unwrap();
    let styles = scene.automatic_styles(&changed).unwrap();
    let title_story = scene.pages()[0].objects()[0].story().unwrap();
    let paragraph = &title_story.paragraphs()[0];
    let first = &paragraph.runs()[0];
    assert_eq!(first.text(), "Hi");
    assert_eq!(first.kind(), RunKind::Span);
    assert_eq!(
        styles.run_text_properties(first).unwrap().underline(),
        Some(true)
    );
    let restyled = styles.paragraph_text_properties(paragraph).unwrap();
    assert_eq!(restyled.font(), Some("Liberation Sans"));
    // The derived paragraph style keeps P1's paragraph properties.
    let derived = styles
        .get("paragraph", paragraph.style_name().unwrap())
        .unwrap();
    assert!(changed[derived.range()].contains(r#"fo:text-align="center""#));
    // A paragraph with no style gets one with no parent.
    let body = &scene.pages()[0].objects()[1].story().unwrap().paragraphs()[0];
    let style = styles.get("paragraph", body.style_name().unwrap()).unwrap();
    assert_eq!(style.parent(), None);
    assert_eq!(style.text_properties().bold(), Some(true));
}

#[test]
fn formatting_no_ops_and_refusals() {
    let xml = styled();
    let scene = Scene::parse(&xml).unwrap();
    // The first edit supplies the missing Asian and complex-script weights.
    let bold = [Change::SetTextProperties {
        story: title(0),
        paragraph: 0,
        run: Some(1),
        properties: edit(|properties| properties.bold = Some(true)),
    }];
    let updated = apply(&xml, &bold);
    assert!(updated.contains(r#"style:font-weight-asian="bold""#));
    assert!(updated.contains(r#"style:font-weight-complex="bold""#));
    let parsed = Scene::parse(&updated).unwrap();
    assert!(plan(&updated, &parsed, &bold).unwrap().is_empty());
    let invalid = plan(
        &xml,
        &scene,
        &[Change::SetTextProperties {
            story: title(0),
            paragraph: 0,
            run: None,
            properties: edit(|properties| {
                properties.size = Some(Length::new(1.0, LengthUnit::Centimeter));
            }),
        }],
    );
    assert!(matches!(invalid, Err(litchi_core::Error::InvalidFormat(_))));
    // Content without automatic styles gains the element before the body.
    let bare = sample().replacen(
        r#"xmlns:table="#,
        concat!(
            r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
            r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
            r#"xmlns:table="#
        ),
        1,
    );
    let changed = apply(
        &bare,
        &[Change::SetTextProperties {
            story: title(0),
            paragraph: 0,
            run: Some(1),
            properties: edit(|properties| properties.bold = Some(true)),
        }],
    );
    // T1 is already referenced, even though its definition is external.
    assert!(changed.contains("<office:automatic-styles><style:style style:name=\"T2\""));
    assert!(changed.contains("style:parent-style-name=\"T1\""));
    // Without the style namespace bound on the root, the edit is refused.
    let unbound = Scene::parse(&sample()).unwrap();
    let refused = plan(
        &sample(),
        &unbound,
        &[Change::SetTextProperties {
            story: title(0),
            paragraph: 0,
            run: Some(1),
            properties: edit(|properties| properties.bold = Some(true)),
        }],
    );
    assert!(matches!(
        refused,
        Err(litchi_core::Error::Unsupported(_) | litchi_core::Error::Refused(_))
    ));
}

/// A styled page whose one text box holds a link and a page-number field.
fn links_and_fields() -> String {
    styled().replacen(
        r#"<draw:custom-shape draw:name="Star""#,
        concat!(
            r#"<draw:frame draw:name="Links"><draw:text-box><text:p>"#,
            r#"<text:a xlink:href="https://example.com" text:style-name="Internet_20_link">site</text:a>"#,
            r#" page <text:page-number>4</text:page-number>"#,
            r#"</text:p></draw:text-box></draw:frame>"#,
            r#"<draw:custom-shape draw:name="Star""#,
        ),
        1,
    )
}

fn links(object: usize) -> StoryRef {
    StoryRef::object(ObjectRef::new(0, object))
}

#[test]
fn link_and_field_runs_take_formatting() {
    let xml = links_and_fields();
    let scene = Scene::parse(&xml).unwrap();
    let story = scene.story(&links(2)).unwrap();
    let kinds: Vec<_> = story.paragraphs()[0].runs().iter().map(Run::kind).collect();
    assert_eq!(kinds, [RunKind::Link, RunKind::Text, RunKind::Field]);
    let bold = edit(|properties| properties.bold = Some(true));
    let changed = apply(
        &xml,
        &[
            Change::SetTextProperties {
                story: links(2),
                paragraph: 0,
                run: Some(0),
                properties: bold.clone(),
            },
            Change::SetTextProperties {
                story: links(2),
                paragraph: 0,
                run: Some(2),
                properties: bold.clone(),
            },
        ],
    );
    // The link keeps its link style; a span inside it formats the text,
    // and a span around the field formats the field.
    assert!(
        changed.contains(r#"text:style-name="Internet_20_link"><text:span text:style-name="T3">site</text:span></text:a>"#),
        "{changed}"
    );
    assert!(
        changed.contains(
            r#"<text:span text:style-name="T3"><text:page-number>4</text:page-number></text:span>"#
        ),
        "{changed}"
    );
    let scene = Scene::parse(&changed).unwrap();
    let styles = scene.automatic_styles(&changed).unwrap();
    let common = CommonStyles::default();
    let runs = scene.story(&links(2)).unwrap().paragraphs()[0]
        .runs()
        .to_vec();
    assert_eq!(runs[0].kind(), RunKind::Link);
    assert_eq!(runs[0].href(), Some("https://example.com"));
    assert_eq!(runs[0].link_text_style_name(), Some("T3"));
    assert_eq!(runs[2].kind(), RunKind::Field);
    assert_eq!(runs[2].style_name(), Some("T3"));
    for run in [&runs[0], &runs[2]] {
        assert_eq!(styles.resolve_run(&common, run).bold(), Some(true));
    }
    // The formatted field still refreshes, inside its span.
    let refreshed = apply(
        &changed,
        &[Change::SetFieldText {
            story: links(2),
            paragraph: 0,
            run: 2,
            text: "5".into(),
        }],
    );
    assert!(refreshed.contains(
        r#"<text:span text:style-name="T3"><text:page-number>5</text:page-number></text:span>"#
    ));
    // A second format derives from the link's text span.
    let italic = apply(
        &changed,
        &[Change::SetTextProperties {
            story: links(2),
            paragraph: 0,
            run: Some(0),
            properties: edit(|properties| properties.italic = Some(true)),
        }],
    );
    let scene = Scene::parse(&italic).unwrap();
    let styles = scene.automatic_styles(&italic).unwrap();
    let link = &scene.story(&links(2)).unwrap().paragraphs()[0].runs()[0];
    let resolved = styles.resolve_run(&common, link);
    assert_eq!(
        (resolved.bold(), resolved.italic()),
        (Some(true), Some(true))
    );
    assert_eq!(
        italic.matches("<text:span").count(),
        changed.matches("<text:span").count()
    );
}

#[test]
fn formatting_resolves_through_common_styles() {
    let styles_xml = concat!(
        r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
        r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles>"#,
        r#"<style:default-style style:family="paragraph"><style:text-properties fo:font-size="18pt"/></style:default-style>"#,
        r#"<style:style style:name="Base" style:family="paragraph"><style:text-properties fo:font-style="italic" style:font-name="Liberation Sans"/></style:style>"#,
        r#"<style:style style:name="Heading" style:family="paragraph" style:parent-style-name="Base"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"<style:style style:name="Loop" style:family="paragraph" style:parent-style-name="Loop"/>"#,
        r#"</office:styles></office:document-styles>"#,
    );
    let common = CommonStyles::parse(styles_xml).unwrap();
    // A byte-order mark is skipped; the styles are the same.
    let marked = CommonStyles::parse(&format!("\u{feff}{styles_xml}")).unwrap();
    let none = AutomaticStyles::default();
    assert_eq!(
        none.resolve(&marked, "paragraph", Some("Heading")),
        none.resolve(&common, "paragraph", Some("Heading"))
    );
    let xml = styled().replacen(
        r#"<style:style style:name="P1" style:family="paragraph">"#,
        r#"<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Heading">"#,
        1,
    );
    let scene = Scene::parse(&xml).unwrap();
    let styles = scene.automatic_styles(&xml).unwrap();
    let paragraph = &scene.story(&title(0)).unwrap().paragraphs()[0];
    let resolved = styles.resolve_paragraph(&common, paragraph);
    // Heading's bold, Base's italic and font, the default size.
    assert_eq!(resolved.bold(), Some(true));
    assert_eq!(resolved.italic(), Some(true));
    assert_eq!(resolved.font(), Some("Liberation Sans"));
    assert_eq!(resolved.size(), Some(LengthOrPercent::Length(points(18.0))));
    // The local properties alone are unchanged.
    let local = styles.paragraph_text_properties(paragraph).unwrap();
    assert_eq!(
        styles
            .resolve_paragraph(&CommonStyles::default(), paragraph)
            .align(),
        Some(litchi_odf_common::value::TextAlign::Center)
    );
    assert_eq!(local.bold(), None);
    assert_eq!(local.size(), None);
    // A cycle ends; a missing style resolves to the defaults.
    assert_eq!(
        styles.resolve(&common, "paragraph", Some("Loop")).size(),
        Some(LengthOrPercent::Length(points(18.0)))
    );
    assert_eq!(
        styles.resolve(&common, "paragraph", Some("Missing")).bold(),
        None
    );
    // A document without office:styles has none.
    assert_eq!(CommonStyles::parse(&xml).unwrap(), CommonStyles::default());
}

fn points(value: f64) -> Length {
    Length::new(value, LengthUnit::Point)
}
