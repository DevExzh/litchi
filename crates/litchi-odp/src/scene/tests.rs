use super::change::plan;
use super::*;

mod formatting;

const HEAD: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?>"#,
    r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" "#,
    r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
    r#"xmlns:xlink="http://www.w3.org/1999/xlink" "#,
    r#"xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0">"#,
    r#"<office:body><office:presentation>"#,
);
const TAIL: &str = "</office:presentation></office:body></office:document-content>";

fn document(pages: &str) -> String {
    format!("{HEAD}{pages}{TAIL}")
}

fn sample() -> String {
    document(concat!(
        r#"<draw:page draw:name="page1" draw:master-page-name="Default" presentation:presentation-page-layout-name="AL1T0">"#,
        r#"<draw:frame presentation:class="title" draw:name="Title" svg:x="2cm" svg:y="1cm" svg:width="20cm" svg:height="3cm">"#,
        r#"<draw:text-box><text:p text:style-name="P1">Hello <text:span text:style-name="T1">big</text:span> world</text:p></draw:text-box></draw:frame>"#,
        r#"<draw:frame presentation:class="outline" draw:name="Body"><draw:text-box>"#,
        r#"<text:list text:style-name="L1"><text:list-item><text:p>First</text:p></text:list-item>"#,
        r#"<text:list-item><text:p>Second<text:s text:c="2"/>gap<text:tab/>tab</text:p></text:list-item></text:list>"#,
        r#"</draw:text-box></draw:frame>"#,
        r#"<draw:custom-shape draw:name="Star" draw:id="id9"><text:p>Shape text</text:p><draw:enhanced-geometry draw:type="star5"/></draw:custom-shape>"#,
        r#"<draw:frame draw:name="Pic"><draw:image xlink:href="Pictures/a.png"><text:p/></draw:image><svg:title>Alt</svg:title></draw:frame>"#,
        r#"<draw:frame draw:name="Grid"><table:table table:name="T"><table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell><text:p>A1</text:p></table:table-cell><table:table-cell><text:p>B1</text:p></table:table-cell></table:table-row>"#,
        r#"</table:table></draw:frame>"#,
        r#"<draw:g><draw:rect draw:name="R"/><draw:ellipse draw:name="E"><text:p>Oval</text:p></draw:ellipse></draw:g>"#,
        r#"<presentation:notes><draw:page-thumbnail draw:page-number="1"/><draw:frame presentation:class="notes"><draw:text-box><text:p>Note one</text:p><text:p>Note two</text:p></draw:text-box></draw:frame></presentation:notes>"#,
        r#"</draw:page>"#,
        r#"<draw:page draw:name="page2" draw:master-page-name="Default"/>"#,
    ))
}

#[test]
fn indexes_pages_objects_and_stories() {
    let xml = sample();
    let scene = Scene::parse(&xml).unwrap();
    assert_eq!(scene.pages().len(), 2);
    let page = &scene.pages()[0];
    assert_eq!(page.name(), Some("page1"));
    assert_eq!(page.master_page(), Some("Default"));
    assert_eq!(page.layout(), Some("AL1T0"));
    assert_eq!(page.title().as_deref(), Some("Hello big world"));
    let objects = page.objects();
    assert_eq!(objects.len(), 6);
    let title = &objects[0];
    assert_eq!(title.class(), Some("title"));
    assert_eq!(title.content(), FrameContent::TextBox);
    assert_eq!(title.x(), Some("2cm"));
    let story = title.story().unwrap();
    assert!(story.replaceable);
    let paragraph = &story.paragraphs()[0];
    let runs: Vec<_> = paragraph
        .runs()
        .iter()
        .map(|run| (run.kind(), run.text()))
        .collect();
    assert_eq!(
        runs,
        [
            (RunKind::Text, "Hello"),
            (RunKind::Span, "big"),
            (RunKind::Text, "world"),
        ]
    );
    assert_eq!(&xml[paragraph.runs()[1].content.clone()], "big");

    let body = objects[1].story().unwrap();
    assert_eq!(body.paragraphs().len(), 2);
    assert_eq!(body.paragraphs()[0].level(), 1);
    assert_eq!(body.paragraphs()[1].text(), "Second  gap\ttab");
    assert!(xml[body.paragraphs()[0].removal.clone()].starts_with("<text:list-item>"));
    assert_eq!(body.text(), "First\nSecond  gap\ttab");

    let star = &objects[2];
    assert_eq!(star.kind(), ObjectKind::CustomShape);
    assert_eq!(star.id(), Some("id9"));
    assert_eq!(star.text(), "Shape text");
    assert_eq!(
        &xml[star.story().unwrap().range()],
        "<text:p>Shape text</text:p>"
    );

    let picture = &objects[3];
    assert_eq!(picture.content(), FrameContent::Image);
    assert_eq!(picture.href(), Some("Pictures/a.png"));
    assert_eq!(picture.title(), Some("Alt"));
    assert!(picture.story().is_none());

    let table = objects[4].table().unwrap();
    assert_eq!(table.columns(), 2);
    assert_eq!(table.rows()[0].cells()[1].text(), "B1");

    let group = &objects[5];
    assert_eq!(group.kind(), ObjectKind::Group);
    assert_eq!(group.children().len(), 2);
    assert_eq!(group.children()[1].text(), "Oval");

    let notes = page.notes().unwrap();
    assert_eq!(notes.objects().len(), 2);
    assert_eq!(notes.text().as_deref(), Some("Note one\nNote two"));

    assert!(scene.pages()[1].objects().is_empty());
    assert_eq!(scene.pages()[1].insertion, None);
}

fn apply(xml: &str, changes: &[Change]) -> String {
    let scene = Scene::parse(xml).unwrap();
    plan(xml, &scene, changes)
        .unwrap()
        .assemble(xml, &mut Default::default())
        .unwrap()
}

fn title(object: usize) -> StoryRef {
    StoryRef::object(ObjectRef::new(0, object))
}

#[test]
fn removing_a_span_escapes_only_a_new_character_data_delimiter() {
    let xml = sample()
        .replace("Hello ", "<![CDATA[Hello]]>]]")
        .replace(" world", "> world<!-- ]]> -->");
    let saved = apply(
        &xml,
        &[Change::RemoveRun {
            story: title(0),
            paragraph: 0,
            run: 1,
        }],
    );
    assert_eq!(
        saved,
        xml.replace(
            r#"<text:span text:style-name="T1">big</text:span>>"#,
            "&gt;"
        )
    );
    let _ = xml_minifier::audit::verify_source(saved.as_bytes(), Default::default()).unwrap();
}

#[test]
fn text_changes_splice_only_their_ranges() {
    let xml = sample();
    let changed = apply(
        &xml,
        &[
            Change::SetRunText {
                story: title(0),
                paragraph: 0,
                run: 1,
                text: "small".into(),
            },
            Change::SetParagraphText {
                story: title(1),
                paragraph: 1,
                text: "  lead and  double ".into(),
            },
            Change::SetStoryText {
                story: title(2),
                text: "One\nTwo".into(),
            },
        ],
    );
    let scene = Scene::parse(&changed).unwrap();
    let objects = scene.pages()[0].objects();
    assert_eq!(objects[0].text(), "Hello small world");
    assert_eq!(
        objects[1].story().unwrap().paragraphs()[1].text(),
        "  lead and  double "
    );
    assert_eq!(objects[2].text(), "One\nTwo");
    // Everything before the first change is untouched.
    let first = xml.find("big").unwrap();
    assert_eq!(&changed[..first], &xml[..first]);
}

#[test]
fn story_text_keeps_list_wrappers() {
    let xml = sample();
    let changed = apply(
        &xml,
        &[Change::SetStoryText {
            story: title(1),
            text: "a\nb\nc".into(),
        }],
    );
    let scene = Scene::parse(&changed).unwrap();
    let story = scene.pages()[0].objects()[1].story().unwrap();
    assert_eq!(story.paragraphs().len(), 3);
    assert!(
        story
            .paragraphs()
            .iter()
            .all(|paragraph| paragraph.level() == 1)
    );
    assert!(changed.contains(
        r#"<text:list text:style-name="L1"><text:list-item><text:p>a</text:p></text:list-item>"#
    ));
}

#[test]
fn paragraphs_insert_and_remove_with_their_list_items() {
    let xml = sample();
    let changed = apply(
        &xml,
        &[Change::InsertParagraph {
            story: title(1),
            index: 1,
            text: "Middle".into(),
        }],
    );
    let scene = Scene::parse(&changed).unwrap();
    let texts: Vec<_> = scene.pages()[0].objects()[1]
        .story()
        .unwrap()
        .paragraphs()
        .iter()
        .map(|paragraph| (paragraph.text().to_owned(), paragraph.level()))
        .collect();
    assert_eq!(
        texts,
        [
            ("First".to_owned(), 1),
            ("Middle".to_owned(), 1),
            ("Second  gap\ttab".to_owned(), 1)
        ]
    );
    let removed = apply(
        &changed,
        &[Change::RemoveParagraph {
            story: title(1),
            paragraph: 0,
        }],
    );
    let scene = Scene::parse(&removed).unwrap();
    assert_eq!(
        scene.pages()[0].objects()[1].text(),
        "Middle\nSecond  gap\ttab"
    );
    assert!(!removed.contains("<text:list-item><text:p>First"));
}

#[test]
fn attributes_merge_into_one_start_tag() {
    let xml = sample();
    let object = ObjectRef::new(0, 0);
    let changed = apply(
        &xml,
        &[
            Change::SetAttribute {
                object: object.clone(),
                attribute: Attribute::X,
                value: Some("3cm".into()),
            },
            Change::SetAttribute {
                object: object.clone(),
                attribute: Attribute::Name,
                value: Some("Renamed".into()),
            },
            Change::SetAttribute {
                object: ObjectRef::new(0, 3),
                attribute: Attribute::Width,
                value: Some("5cm".into()),
            },
        ],
    );
    let scene = Scene::parse(&changed).unwrap();
    let objects = scene.pages()[0].objects();
    assert_eq!(objects[0].x(), Some("3cm"));
    assert_eq!(objects[0].name(), Some("Renamed"));
    assert_eq!(objects[3].width(), Some("5cm"));
}

#[test]
fn objects_and_pages_move_remove_and_insert() {
    let xml = sample();
    let changed = apply(
        &xml,
        &[
            Change::InsertTextBox {
                page: 0,
                text_box: NewTextBox {
                    name: Some("New".into()),
                    geometry: ["1cm".into(), "1cm".into(), "4cm".into(), "2cm".into()],
                    text: "Fresh".into(),
                },
            },
            Change::RemoveObject {
                object: ObjectRef::new(0, 3),
            },
        ],
    );
    let scene = Scene::parse(&changed).unwrap();
    let objects = scene.pages()[0].objects();
    assert_eq!(objects.len(), 6);
    assert_eq!(objects[5].name(), Some("New"));
    assert_eq!(objects[5].text(), "Fresh");
    assert!(objects.iter().all(|object| object.name() != Some("Pic")));

    let moved = apply(
        &xml,
        &[Change::MoveObject {
            object: ObjectRef::new(0, 0),
            to: 2,
        }],
    );
    let scene = Scene::parse(&moved).unwrap();
    let names: Vec<_> = scene.pages()[0]
        .objects()
        .iter()
        .map(|object| object.name().unwrap_or(""))
        .collect();
    assert_eq!(names, ["Body", "Star", "Title", "Pic", "Grid", ""]);

    let pages = apply(
        &xml,
        &[Change::InsertPage {
            index: 0,
            page: NewPage::default(),
        }],
    );
    let scene = Scene::parse(&pages).unwrap();
    assert_eq!(scene.pages().len(), 3);
    assert_eq!(scene.pages()[0].name(), Some("page3"));
    assert_eq!(scene.pages()[0].master_page(), Some("Default"));

    let swapped = apply(
        &xml,
        &[Change::SwapPages {
            first: 0,
            second: 1,
        }],
    );
    let scene = Scene::parse(&swapped).unwrap();
    assert_eq!(scene.pages()[0].name(), Some("page2"));
    assert_eq!(scene.pages()[1].name(), Some("page1"));

    let removed = apply(&xml, &[Change::RemovePage { page: 1 }]);
    assert_eq!(Scene::parse(&removed).unwrap().pages().len(), 1);
}

#[test]
fn references_and_overlaps_are_refused() {
    let xml = document(concat!(
        r#"<draw:page draw:name="A" draw:master-page-name="M"><draw:frame draw:name="Link"><draw:text-box>"#,
        r##"<text:p><text:a xlink:href="#B">go</text:a></text:p></draw:text-box></draw:frame>"##,
        r#"<draw:frame draw:name="Plain"><draw:text-box><text:p>plain</text:p></draw:text-box></draw:frame></draw:page>"#,
        r#"<draw:page draw:name="B" draw:master-page-name="M"/>"#,
    ));
    let scene = Scene::parse(&xml).unwrap();
    // A text set over the link would drop it.
    let error = plan(
        &xml,
        &scene,
        &[Change::SetStoryText {
            story: StoryRef::object(ObjectRef::new(0, 0)),
            text: "x".into(),
        }],
    )
    .unwrap_err();
    assert!(
        matches!(&error, litchi_core::Error::Refused(_)),
        "{error:?}"
    );
    let removed = apply(&xml, &[Change::RemovePage { page: 1 }]);
    assert!(removed.contains("<text:p>go</text:p>"));
    assert!(!removed.contains("#B"));
    let error = plan(
        &xml,
        &scene,
        &[
            Change::SetStoryText {
                story: StoryRef::object(ObjectRef::new(0, 1)),
                text: "x".into(),
            },
            Change::SetParagraphText {
                story: StoryRef::object(ObjectRef::new(0, 1)),
                paragraph: 0,
                text: "y".into(),
            },
        ],
    )
    .unwrap_err();
    assert!(
        matches!(error, litchi_core::Error::InvalidFormat(_)),
        "{error:?}"
    );
    // An exact no-op plans nothing.
    let noop = plan(
        &xml,
        &scene,
        &[Change::SetStoryText {
            story: StoryRef::object(ObjectRef::new(0, 0)),
            text: "go".into(),
        }],
    )
    .unwrap();
    assert!(noop.is_empty());
}

#[test]
fn byte_order_mark_offsets_ranges() {
    let xml = format!("\u{feff}{}", sample());
    let scene = Scene::parse(&xml).unwrap();
    let paragraph = &scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0];
    assert!(xml[paragraph.range()].starts_with("<text:p"));
}

/// A field run's displayed text is replaced in place, its element and
/// attributes kept; a text run, and a run that does not exist (bookmarks are
/// not runs), are refused.
#[test]
fn field_text_keeps_the_field_element() {
    let xml = document(concat!(
        r#"<draw:page draw:name="p">"#,
        r#"<draw:frame draw:name="F"><draw:text-box><text:p>No. <text:page-number text:select-page="current">7</text:page-number><text:page-count>2</text:page-count><text:bookmark text:name="b"/></text:p></draw:text-box></draw:frame>"#,
        r#"</draw:page>"#,
    ));
    let changed = apply(
        &xml,
        &[
            Change::SetFieldText {
                story: title(0),
                paragraph: 0,
                run: 1,
                text: "1".into(),
            },
            Change::SetFieldText {
                story: title(0),
                paragraph: 0,
                run: 2,
                text: "3".into(),
            },
        ],
    );
    assert!(
        changed.contains(r#"<text:page-number text:select-page="current">1</text:page-number><text:page-count>3</text:page-count>"#),
        "{changed}"
    );
    let scene = Scene::parse(&xml).unwrap();
    for run in [0, 3] {
        assert!(
            plan(
                &xml,
                &scene,
                &[Change::SetFieldText {
                    story: title(0),
                    paragraph: 0,
                    run,
                    text: "x".into(),
                }],
            )
            .is_err(),
            "run {run}"
        );
    }
}

/// A page with these elements: a link run, line breaks, a click listener, a
/// `draw:a` link, a plain shape, declared columns, a plugin and an inline formula.
fn elements() -> String {
    let head = HEAD.replace(
        "xmlns:presentation=",
        concat!(
            r#"xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" "#,
            r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
            r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
            r#"xmlns:presentation="#
        ),
    );
    let head = head.replace(
        "<office:body>",
        concat!(
            r#"<office:automatic-styles><style:style style:name="co1" style:family="table-column">"#,
            r#"<style:table-column-properties style:column-width="3cm"/></style:style></office:automatic-styles>"#,
            r#"<office:body>"#
        ),
    );
    format!(
        "{head}{}{TAIL}",
        concat!(
            r#"<draw:page draw:name="One">"#,
            r#"<draw:frame draw:name="Text"><draw:text-box>"#,
            r#"<text:p>See <text:a xlink:type="simple" xlink:href="https://a.example/" office:title="A">a</text:a> and b</text:p>"#,
            r#"<text:p>One<text:line-break/>Two<text:span>x<text:line-break/>y</text:span></text:p>"#,
            r#"</draw:text-box></draw:frame>"#,
            r#"<draw:custom-shape draw:name="Button"><office:event-listeners><presentation:event-listener script:event-name="dom:click" presentation:action="show" xlink:href="https://b.example/"/></office:event-listeners><text:p>Go</text:p></draw:custom-shape>"#,
            r#"<draw:a xlink:type="simple" xlink:href="https://c.example/"><draw:frame draw:name="Linked"><draw:text-box><text:p>Box</text:p></draw:text-box></draw:frame></draw:a>"#,
            r#"<draw:custom-shape draw:name="Plain"><svg:title>Alt</svg:title><text:p>Plain</text:p></draw:custom-shape>"#,
            r#"<draw:frame draw:name="Grid"><table:table><table:table-column table:style-name="co1" table:number-columns-repeated="2"/><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table></draw:frame>"#,
            r#"<draw:frame draw:name="Movie"><draw:plugin xlink:href="Media/m.webm" draw:mime-type="application/vnd.sun.star.media"><draw:param draw:name="Loop" draw:value="true"/></draw:plugin></draw:frame>"#,
            r#"<draw:frame draw:name="F"><draw:object><math xmlns="http://www.w3.org/1998/Math/MathML"><semantics><mi>z</mi><annotation encoding="StarMath 5.0">z</annotation></semantics></math></draw:object></draw:frame>"#,
            r#"</draw:page><draw:page draw:name="Two"/>"#,
        )
    )
}

#[test]
fn parts_read_links_breaks_columns_media_and_formulas() {
    let xml = elements();
    let scene = Scene::parse(&xml).unwrap();
    let objects = scene.pages()[0].objects();
    let story = objects[0].story().unwrap();
    let link = &story.paragraphs()[0].runs()[1];
    assert_eq!(link.kind(), RunKind::Link);
    assert_eq!(parts::link_title(&xml, link).as_deref(), Some("A"));
    // Breaks inside the span count; the paragraph has two.
    assert_eq!(parts::line_breaks(&xml, &story.paragraphs()[1]).len(), 2);
    let click = parts::shape_click(&xml, &objects[1]).unwrap();
    assert_eq!(click.action(), Some("show"));
    assert_eq!(click.href(), Some("https://b.example/"));
    let wrapped = parts::shape_click(&xml, &objects[2]).unwrap();
    assert!(wrapped.is_wrapper());
    assert_eq!(wrapped.href(), Some("https://c.example/"));
    assert!(parts::shape_click(&xml, &objects[3]).is_none());
    let table = objects[4].table().unwrap();
    let columns = parts::table_columns(&xml, table);
    assert_eq!(columns.len(), 1);
    assert_eq!(columns[0].repeat(), 2);
    let styles = scene.automatic_styles(&xml).unwrap();
    assert_eq!(columns[0].width(&xml, &styles).as_deref(), Some("3cm"));
    let plugin = parts::plugin(&xml, &objects[5]).unwrap();
    assert_eq!(plugin.media_kind(), Some(parts::MediaKind::Video));
    assert_eq!(plugin.parameter("loop"), Some("true"));
    let math = parts::inline_math(&xml, &objects[6]).unwrap();
    assert_eq!(parts::formula_text(math).as_deref(), Some("z"));
}

#[test]
fn link_click_and_line_break_changes_splice_their_markup() {
    let xml = elements();
    let story = StoryRef::object(ObjectRef::new(0, 0));
    // Retarget a link and drop its title.
    let retargeted = apply(
        &xml,
        &[Change::SetRunLink {
            story: story.clone(),
            paragraph: 0,
            run: 1,
            href: Some("https://d.example/".to_owned()),
            title: Some(None),
        }],
    );
    assert!(
        retargeted
            .contains(r#"<text:a xlink:type="simple" xlink:href="https://d.example/">a</text:a>"#)
    );
    // Unwrap it.
    let unwrapped = apply(
        &xml,
        &[Change::SetRunLink {
            story: story.clone(),
            paragraph: 0,
            run: 1,
            href: None,
            title: None,
        }],
    );
    assert!(unwrapped.contains("<text:p>See a and b</text:p>"));
    // Link a plain run.
    let linked = apply(
        &xml,
        &[Change::LinkRun {
            story: story.clone(),
            paragraph: 0,
            run: 0,
            href: "https://e.example/".to_owned(),
            title: None,
        }],
    );
    assert!(linked.contains(
        r#"<text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:href="https://e.example/">See </text:a>"#
    ));
    // Line breaks.
    let added = apply(
        &xml,
        &[Change::InsertLineBreak {
            story: story.clone(),
            paragraph: 0,
        }],
    );
    assert!(added.contains("and b<text:line-break/></text:p>"));
    let removed = apply(
        &xml,
        &[Change::RemoveLineBreak {
            story: story.clone(),
            paragraph: 1,
            index: 1,
        }],
    );
    assert!(removed.contains("<text:span>xy</text:span>"));
    // Click actions: retarget a listener, add one after the title, remove a
    // draw:a link.
    let retargeted = apply(
        &xml,
        &[Change::SetShapeClick {
            object: ObjectRef::new(0, 1),
            click: Some(ShapeAction::Page("Two".to_owned())),
        }],
    );
    assert!(retargeted.contains(r##"presentation:action="show" xlink:href="#Two""##));
    let added = apply(
        &xml,
        &[Change::SetShapeClick {
            object: ObjectRef::new(0, 3),
            click: Some(ShapeAction::NextPage),
        }],
    );
    assert!(added.contains(concat!(
        r#"<svg:title>Alt</svg:title><office:event-listeners><presentation:event-listener "#,
        r#"script:event-name="dom:click" presentation:action="next-page" xmlns:dom="http://www.w3.org/2001/xml-events"/></office:event-listeners><text:p>Plain"#
    )));
    let removed = apply(
        &xml,
        &[Change::SetShapeClick {
            object: ObjectRef::new(0, 1),
            click: None,
        }],
    );
    assert!(removed.contains(r#"<draw:custom-shape draw:name="Button"><text:p>Go</text:p>"#));
    let unwrapped = apply(
        &xml,
        &[Change::SetShapeClick {
            object: ObjectRef::new(0, 2),
            click: None,
        }],
    );
    assert!(!unwrapped.contains("<draw:a"));
    assert!(unwrapped.contains(r#"<draw:frame draw:name="Linked">"#));
    // The same target is an exact no-op.
    let scene = Scene::parse(&xml).unwrap();
    let noop = plan(
        &xml,
        &scene,
        &[Change::SetShapeClick {
            object: ObjectRef::new(0, 1),
            click: Some(ShapeAction::Url("https://b.example/".to_owned())),
        }],
    )
    .unwrap();
    assert!(noop.is_empty());
}

/// Runs `run` over the XML envelope orderings built around one root element
/// and compares each `label => outcome` line with the frozen expectation.
fn assert_envelope_matrix(
    open: &str,
    close: &str,
    empty: &str,
    expected: &[&str],
    run: impl Fn(&str) -> String,
) {
    const DECL: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;
    let doc = format!("{open}{close}");
    let rows = [
        ("empty input", String::new()),
        ("whitespace only", " \n".to_owned()),
        ("declaration only", DECL.to_owned()),
        ("empty-element root", empty.to_owned()),
        ("start and end root", doc.clone()),
        ("declaration then root", format!("{DECL}{doc}")),
        ("declaration, whitespace, root", format!("{DECL}\n{doc}")),
        ("root then whitespace", format!("{doc}\n ")),
        ("root then comment", format!("{doc}<!--c-->")),
        ("root then PI", format!("{doc}<?pi x?>")),
        ("root then text", format!("{doc}text")),
        ("root then second root", format!("{doc}{doc}")),
        (
            "root then foreign start",
            format!("{doc}<foreign></foreign>"),
        ),
        ("root then foreign empty", format!("{doc}<foreign/>")),
        (
            "empty-element root then second root",
            format!("{empty}{doc}"),
        ),
        ("empty-element root then text", format!("{empty}text")),
        ("declaration after root", format!("{doc}{DECL}")),
        ("two declarations", format!("{DECL}{DECL}{doc}")),
        ("comment before declaration", format!("<!--c-->{DECL}{doc}")),
        ("comment before root", format!("<!--c-->{doc}")),
        ("PI before root", format!("<?pi x?>{doc}")),
        ("text before root", format!("text{doc}")),
        ("whitespace before declaration", format!(" {DECL}{doc}")),
        ("unterminated root", open.to_owned()),
        ("stray end tag", format!("{doc}</stray>")),
        ("DOCTYPE", format!("{DECL}<!DOCTYPE r>{doc}")),
        ("DOCTYPE after root", format!("{doc}<!DOCTYPE r>")),
        ("top-level CDATA", format!("<![CDATA[x]]>{doc}")),
        ("CDATA after root", format!("{doc}<![CDATA[x]]>")),
        ("entity reference before root", format!("&amp;{doc}")),
        ("entity reference after root", format!("{doc}&amp;")),
    ];
    let actual: Vec<String> = rows
        .iter()
        .map(|(label, xml)| format!("{label} => {}", run(xml)))
        .collect();
    let listing: Vec<String> = actual.iter().map(|line| format!("{line:?},")).collect();
    assert!(
        actual
            .iter()
            .map(String::as_str)
            .eq(expected.iter().copied()),
        "actual envelope matrix:\n{}",
        listing.join("\n")
    );
}

#[test]
fn scene_scan_envelope_matrix() {
    let root = "office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\"";
    assert_envelope_matrix(
        &format!(
            "<{root}><office:body><office:presentation><draw:page draw:name=\"p\"></draw:page></office:presentation></office:body>"
        ),
        "</office:document-content>",
        &format!("<{root}/>"),
        &[
            "empty input => Ok(pages=0, draw_prefix=None, body_end=None, len=0)",
            "whitespace only => Ok(pages=0, draw_prefix=None, body_end=None, len=2)",
            "declaration only => Ok(pages=0, draw_prefix=None, body_end=None, len=38)",
            "empty-element root => Ok(pages=0, draw_prefix=Some(\"draw\"), body_end=None, len=229)",
            "start and end root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=361)",
            "declaration then root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(337), len=399)",
            "declaration, whitespace, root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(338), len=400)",
            "root then whitespace => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=363)",
            "root then comment => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=369)",
            "root then PI => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=369)",
            "root then text => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=365)",
            "root then second root => Ok(pages=2, draw_prefix=Some(\"draw\"), body_end=Some(660), len=722)",
            "root then foreign start => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=380)",
            "root then foreign empty => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=371)",
            "empty-element root then second root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(528), len=590)",
            "empty-element root then text => Ok(pages=0, draw_prefix=Some(\"draw\"), body_end=None, len=233)",
            "declaration after root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=399)",
            "two declarations => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(375), len=437)",
            "comment before declaration => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(345), len=407)",
            "comment before root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(307), len=369)",
            "PI before root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(307), len=369)",
            "text before root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(303), len=365)",
            "whitespace before declaration => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(338), len=400)",
            "unterminated root => InvalidFormat(\"ODP content ends inside an element\")",
            "stray end tag => InvalidFormat(\"invalid ODP content XML: ill-formed document: close tag `</stray>` does not match any open tag\")",
            "DOCTYPE => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(349), len=411)",
            "DOCTYPE after root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=373)",
            "top-level CDATA => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(312), len=374)",
            "CDATA after root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=374)",
            "entity reference before root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(304), len=366)",
            "entity reference after root => Ok(pages=1, draw_prefix=Some(\"draw\"), body_end=Some(299), len=366)",
        ],
        |xml| match scan::scan(xml) {
            Ok(value) => format!(
                "Ok(pages={}, draw_prefix={:?}, body_end={:?}, len={})",
                value.pages.len(),
                value.prefixes.draw,
                value.body_end,
                value.len
            ),
            Err(error) => format!("{error:?}"),
        },
    );
}

#[test]
fn repeated_link_targets_share_storage_and_titles_stay_local() {
    let xml=elements().replace(r#"<text:a xlink:type="simple" xlink:href="https://a.example/" office:title="A">a</text:a>"#,
    r#"<text:a xlink:href="https://a.example/" office:title="A">a</text:a><text:span><text:a xlink:href="https://a.example/" office:title="B &amp; C">b</text:a></text:span>"#);
    let scene = Scene::parse(&xml).unwrap();
    let runs = scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0].runs();
    assert_eq!(parts::link_title(&xml, &runs[1]).as_deref(), Some("A"));
    assert_eq!(parts::link_title(&xml, &runs[2]).as_deref(), Some("B & C"));
    assert!(std::ptr::eq(
        runs[1].href().unwrap(),
        runs[2].href().unwrap()
    ));
}

#[test]
fn plain_text_maps_contiguous_words_without_a_piece_per_space() {
    let text = "word ".repeat(30_000) + "end";
    let xml = elements().replace(" and b</text:p>", &format!("{text}</text:p>"));
    let scene = Scene::parse_for_find(&xml).unwrap();
    let para = &scene.pages()[0].objects()[0].story().unwrap().paragraphs()[0];
    let run = para.runs().last().unwrap();
    assert_eq!(run.text(), text);
    let pieces = scene.sources(run);
    assert_eq!(pieces.len(), 1);
    assert_eq!(
        &xml[pieces[0].source.clone()],
        &para.text()[pieces[0].display.clone()]
    );
}

#[test]
fn numbered_lists_restart_at_the_first_remaining_item() {
    let xml = document(concat!(
        r#"<draw:page draw:name="Page"><draw:frame><draw:text-box><text:list>"#,
        r#"<text:list-item text:start-value="7"><text:p>A</text:p></text:list-item>"#,
        "<text:list-item><text:p>B</text:p></text:list-item>",
        "<text:list-item><text:p>C</text:p></text:list-item>",
        "</text:list></draw:text-box></draw:frame></draw:page>"
    ));
    let remove = |paragraph| Change::RemoveParagraph {
        story: StoryRef::object(ObjectRef::new(0, 0)),
        paragraph,
    };
    let changed = apply(&xml, &[remove(1), remove(0)]);
    assert!(changed.contains(r#"<text:list-item text:start-value="7"><text:p>C</text:p>"#));
}
