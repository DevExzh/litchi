//! RTF section layout and section-specific stories in replay.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, create, open_bytes};

#[test]
fn replay_keeps_each_sections_own_header() {
    let input=br"{\rtf1\ansi\sectd\cols2{\header\pard One\par}\pard First\par\sect\sectd\sbknone\marglsxn900{\header\pard Two\par}{\footer\pard Last\par}\pard Next\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{e}"));
    let bytes = result.file().to_bytes().unwrap();
    let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    assert_eq!(package.sections().len(), 2);
    let [a, b] = package.sections() else {
        panic!("two sections")
    };
    assert_eq!(a.properties.columns.count, 2);
    assert_eq!(a.headers_footers[0].text(), "One");
    assert_eq!(b.properties.margin_left, 900);
    assert_eq!(b.headers_footers[0].text(), "Two");
    assert_eq!(b.headers_footers[1].text(), "Last");
    assert_eq!(
        package.raw().section_breaks().next().unwrap().position,
        "First\n".len()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}
