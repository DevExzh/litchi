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
        let file = tempfile::NamedTempFile::new().unwrap();
        std::fs::write(file.path(), b"unchanged").unwrap();
        assert!(view.save(file.path()).is_err());
        assert_eq!(std::fs::read(file.path()).unwrap(), b"unchanged");
        assert_eq!(
            view.to_bytes().unwrap_err().kind(),
            std::io::ErrorKind::InvalidInput
        );
        let mut output = Vec::new();
        let error = view.write_to(&mut output).unwrap_err();
        assert_eq!(error.kind(), std::io::ErrorKind::InvalidInput);
        assert!(output.is_empty());
        whole.write_to(&mut output).unwrap();
        assert_eq!(output, whole.to_bytes().unwrap());
        whole.save(file.path()).unwrap();
        let saved = Package::open(file.path()).unwrap();
        assert_eq!(saved.text(), whole.text());
        assert_eq!(saved.styles().len(), package.styles().len());
    }
}
