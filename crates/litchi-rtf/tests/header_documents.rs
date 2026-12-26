//! Headers and footers as documents of their own.
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_rtf::Package;
use litchi_rtf::edit::{StoryId, StoryPlaces};

#[test]
fn a_header_for_reading_borrows_the_tables_of_its_document() {
    let source = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1\fcharset161 Greek;}}{\colortbl;\red255\green0\blue0;}{\stylesheet{\s1 Head;}}\sectd{\header\pard\s1\f1\cf1 \'e1\par}{\footer\pard\f0 b\par}\pard A\par}";
    let package = Package::from_bytes(source).unwrap();
    let places = StoryPlaces::new(&package).unwrap();
    for (story, text) in [(0, "α"), (1, "b")] {
        let id = StoryId::HeaderFooter(0, story);
        let (view, whole) = (places.view(id).unwrap(), places.document(id, None).unwrap());
        assert_eq!(view.text().trim_end(), text);
        assert_eq!(view.text(), whole.text());
        assert!(std::ptr::eq(view.styles(), package.styles()));
        assert!(!std::ptr::eq(whole.styles(), package.styles()));
        assert_eq!(view.fonts().len(), package.fonts().len());
        assert_eq!(view.colors().len(), package.colors().len());
    }
}
