//! Navigation actions in presentations with nonsequential slide part names.

use super::*;
use litchi_convert::Category;

fn deck(name: &str) -> Vec<u8> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/pptx/clicks")
        .join(format!("{name}.pptx"));
    std::fs::read(path).unwrap()
}

fn binary(name: &str) -> litchi_convert::Converted<Vec<u8>> {
    convert(&deck(name), FileFormat::Ppt, &Options::new()).unwrap()
}

fn reopen(bytes: &[u8]) -> (Deck, authoring::MediaAssets) {
    let back = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    authoring::read_slide_content_with_media(&package).unwrap()
}

#[test]
fn skipped_slide_never_redirects_clicks_or_tips() {
    let result = binary("skip");
    let (deck, media) = reopen(&result.output);
    assert_eq!(deck.slides.len(), 3);
    let shape = &deck.slides[0].shapes[0];
    assert_eq!(shape.click, Some(Link::Slide(1)));
    check_text(shape.text.as_ref().unwrap(), "GO 2", Link::Slide(1));
    for (slide, tip) in [(1, "two"), (2, "four")] {
        let site = authoring::ClickSite::shape(slide, deck.slides[slide].shapes[0].id);
        assert_eq!(media.screen_tips[&site], tip);
    }
    let losses: Vec<_> = result.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 1);
    assert!(losses[0].to_string().contains("slide3.xml"));
}
