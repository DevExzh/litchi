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
    let content = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:presentation>{SLIDE}</office:presentation></office:body></office:document-content>"#
    );
    let mut writer =
        litchi_odp::core::PackageWriter::new(litchi_odp::core::StreamingArchiveLimits::default());
    writer.set_mimetype(MIME).unwrap();
    writer.add_file("content.xml", content.as_bytes()).unwrap();
    writer.finish_to_bytes().unwrap()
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
