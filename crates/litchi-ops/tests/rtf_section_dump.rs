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

#[test]
fn a_table_at_a_section_boundary_never_changes_sections_silently() {
    let input=br"{\rtf1\ansi\sectd\cols2{\header\pard Head\par}\pard A\par\trowd\trgaph108\trleft0\cellx2300\pard\intbl Cell\cell\row\pard\sect\sectd{\header\pard HeadB\par}\pard Next\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = replay.file().to_bytes().unwrap();
    let raw = String::from_utf8_lossy(&bytes);
    let row = raw.find(r"\row").unwrap();
    if let Some(boundary) = raw.find(r"\sect\sectd") {
        assert!(row < boundary, "{raw}");
    } else {
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("section"))
        );
    }
}

#[test]
fn invalid_source_values_do_not_make_a_dump_unreplayable() {
    for bad in [
        r"\pgwsxn0",
        r"\pgnstarts-1\pgnrestart",
        r"\pghsxn0",
        r"\pghsxn-30",
        r"\marglsxn-10",
    ] {
        let input =
            format!(r"{{\rtf1\ansi\sectd\cols2{bad}\pard First\par\sect\sectd\pard Second\par}}");
        let dump = open_bytes(input.into_bytes()).unwrap().dump().unwrap();
        let result = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("section"))
        );
        let doc = litchi_rtf::Package::from_bytes(&result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(doc.sections()[0].properties.columns.count, 2);
    }
}

#[test]
fn replayable_page_numbering_needs_no_section_warning() {
    let file =
        open_bytes(br"{\rtf1\ansi\sectd\pgnstarts4\pgnrestart\pard A\par}".to_vec()).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("section"))
    );
    create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
}

#[test]
fn the_table_after_a_break_stays_in_the_next_section() {
    let input = br"{\rtf1\ansi\sectd\cols2\pard A\par\sect\sectd{\header\pard HeadB\par}\trowd\trgaph108\trleft0\cellx2300\pard\intbl Cell\cell\row\pard Next\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = replay.file().to_bytes().unwrap();
    let raw = String::from_utf8_lossy(&bytes);
    assert!(raw.find(r"\sect\sectd").unwrap() < raw.find(r"\trowd").unwrap());
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    assert_eq!(doc.sections()[1].headers_footers[0].text(), "HeadB");
}
