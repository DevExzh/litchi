//! Speaker notes stay apart from slide text.
//!
//! A slide's `presentation:notes` page is read through `Slide::notes`; its
//! text never appears in `Slide::text`, `Slide::all_text` or the
//! presentation-wide text projections.

use std::sync::Arc;

use litchi_core::{OwnedSource, TextOutputOptions};
use litchi_odp::{Package, SourceBackedPresentation};

const MIME: &str = "application/vnd.oasis.opendocument.presentation";

/// The slide LibreOffice writes for a Pandoc deck with a `::: notes` block,
/// with an entity and character reference in every text run.
const SLIDE: &str = concat!(
    r#"<draw:page draw:name="page1">"#,
    r#"<draw:frame presentation:class="title"><draw:text-box><text:p>Title &amp; more</text:p></draw:text-box></draw:frame>"#,
    r#"<draw:frame presentation:class="outline"><draw:text-box><text:p>Body caf&#233;</text:p></draw:text-box></draw:frame>"#,
    r#"<presentation:notes><draw:page-thumbnail draw:page-number="1"/>"#,
    r#"<draw:frame presentation:class="notes"><draw:text-box><text:p>Speaker notes &lt;here&gt;</text:p></draw:text-box></draw:frame>"#,
    r#"</presentation:notes></draw:page>"#,
    r#"<draw:page draw:name="page2"><draw:frame><draw:text-box><text:p>No notes</text:p></draw:text-box></draw:frame></draw:page>"#,
);

fn package() -> Vec<u8> {
    package_with(SLIDE)
}

fn package_with(slide: &str) -> Vec<u8> {
    let content = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:presentation>{slide}</office:presentation></office:body></office:document-content>"#
    );
    let mut writer =
        litchi_odp::core::PackageWriter::new(litchi_odp::core::StreamingArchiveLimits::default());
    writer.set_mimetype(MIME).unwrap();
    writer.add_file("content.xml", content.as_bytes()).unwrap();
    writer.finish_to_bytes().unwrap()
}

#[test]
fn powerpoint_notes_geometry_stays_with_its_shape() {
    let labels = "<svg:title>Title</svg:title><svg:desc/>";
    let empty = r#"<draw:enhanced-geometry draw:type="non-primitive"/>"#;
    let equations = r#"<draw:enhanced-geometry><draw:equation draw:name="a" draw:formula="width"/></draw:enhanced-geometry>"#;
    let deck = |notes: &str| {
        package_with(&format!(
            "<draw:page xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\">\
            <presentation:notes>{notes}<text:p>Speaker</text:p></presentation:notes>\
            <draw:custom-shape>{labels}<text:p>Visible</text:p>{empty}</draw:custom-shape>\
            </draw:page>"
        ))
    };
    for children in [
        format!("{labels}{empty}"),
        format!("{labels}{equations}"),
        format!("{empty}{labels}"),
    ] {
        let bytes = deck(&format!(
            "<draw:g><draw:custom-shape>{children}</draw:custom-shape></draw:g>"
        ));
        let eager = Package::from_bytes(&bytes).unwrap().presentation().unwrap();
        let source =
            SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
        for slide in [
            eager.slides().unwrap()[0].clone(),
            source.slide(0).unwrap().unwrap(),
        ] {
            assert_eq!(slide.notes().unwrap(), Some("Speaker"));
            assert_eq!(slide.all_text(), "Visible");
            assert_eq!(slide.shapes().unwrap().len(), 1);
            assert!(slide.shapes().unwrap()[0].enhanced_geometry().is_some());
        }
    }
    for invalid in [
        empty.to_owned(),
        format!("<draw:custom-shape>{empty}{equations}</draw:custom-shape>"),
        format!("<draw:custom-shape></draw:custom-shape><draw:rect>{empty}</draw:rect>"),
        "<draw:custom-shape><draw:enhanced-geometry><text:p/></draw:enhanced-geometry></draw:custom-shape>".to_owned(),
    ] {
        let package = Package::from_bytes(&deck(&invalid)).unwrap();
        let slides = package.presentation().and_then(|p| p.slides());
        assert!(slides.is_err(), "{invalid}");
    }
}

#[test]
fn notes_listeners_belong_to_their_own_drawings() {
    let events = r#"<office:event-listeners><presentation:event-listener xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" script:event-name="dom:click" presentation:action="next-page"/></office:event-listeners>"#;
    let deck = |notes: &str| {
        let xml = SLIDE.replace(
            "<presentation:notes>",
            &format!("<presentation:notes>{notes}"),
        );
        Package::from_bytes(&package_with(&xml))
            .unwrap()
            .presentation()
            .and_then(|p| p.slides())
    };
    let slides = deck(&format!(
        "<draw:g><draw:rect>{events}</draw:rect>{events}</draw:g>"
    ))
    .unwrap();
    assert_eq!(slides[0].shapes().unwrap().len(), 2);
    assert_eq!(slides[0].notes().unwrap(), Some("Speaker notes <here>"));
    for bad in [
        events.to_owned(),
        format!("<draw:rect/>{events}"),
        format!("<draw:rect><text:p>{events}</text:p></draw:rect>"),
        format!("<draw:rect><office:event-listeners/>{events}</draw:rect>"),
        format!("<draw:rect>{events}<office:event-listeners/></draw:rect>"),
        "<draw:frame><office:event-listeners><text:p/></office:event-listeners></draw:frame>"
            .to_owned(),
    ] {
        assert!(deck(&bad).is_err(), "{bad}");
    }
}

#[test]
fn notes_are_read_separately_from_slide_text() {
    let presentation = Package::from_bytes(&package())
        .unwrap()
        .presentation()
        .unwrap();
    let slides = presentation.slides().unwrap();
    assert_eq!(slides.len(), 2);

    assert_eq!(slides[0].title().unwrap(), Some("Title & more"));
    assert_eq!(slides[0].text().unwrap(), "Body café");
    assert_eq!(slides[0].notes().unwrap(), Some("Speaker notes <here>"));
    assert_eq!(slides[0].all_text(), "Title & more\nBody café");
    assert_eq!(slides[1].notes().unwrap(), None);

    let text = presentation.text().unwrap();
    assert_eq!(text, "Title & more\nBody café\n\nNo notes");
    assert!(!text.contains("Speaker notes"));

    let mut output = Vec::new();
    presentation
        .write_text_to(&mut output, TextOutputOptions::default())
        .unwrap();
    assert_eq!(String::from_utf8(output).unwrap(), text);
}

#[test]
fn source_backed_text_leaves_notes_out() {
    let bytes = package();
    let eager = Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap()
        .text()
        .unwrap();
    let source = SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    assert_eq!(source.text().unwrap(), eager);
    assert!(!eager.contains("Speaker notes"));
}
