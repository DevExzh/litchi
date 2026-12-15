//! Presentation text, masters and formatting in pre-97 files.

use litchi_ppt::master::Kind;
use litchi_ppt::powerpoint95::Presentation;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/ppt")
            .join(name),
    )
    .unwrap()
}

#[test]
fn title_master_prompts_are_separate_from_slide_text() {
    let source = fixture("405073.ppt");
    let deck = Presentation::from_bytes(&source).unwrap();
    assert_eq!(deck.slide_count(), 8);
    assert_eq!(deck.slides()[0].title(), Some("Health Cards in France"));
    let title = deck
        .masters()
        .iter()
        .find(|page| page.kind() == Kind::Title)
        .unwrap();
    assert!(title.shape_count() >= title.texts().len());
    let prompt = title
        .texts()
        .iter()
        .find(|shape| shape.placeholder_name() == Some("CenterTitle"))
        .unwrap();
    assert_eq!(prompt.text(), "Click to edit Master title style");
    assert!(!deck.text().contains(prompt.text()));
    assert_eq!(deck.to_bytes().unwrap(), source);
}

#[test]
fn windows_and_macintosh_fonts_and_master_pages() {
    for file in ["435894.ppt", "922301.ppt", "666436.ppt"] {
        let deck = Presentation::from_bytes(&fixture(file)).unwrap();
        for kind in [Kind::Main, Kind::Notes, Kind::Handout] {
            assert!(
                deck.masters().iter().any(|m| m.kind() == kind),
                "{file} {kind:?}"
            );
        }
        let title = &deck.slides()[0].texts()[0];
        let first = &title.runs()[0];
        match file {
            "435894.ppt" => {
                assert_eq!(first.font_name(), Some("Arial Black"));
                assert_eq!(first.font_size(), Some(44));
                let second = &title.runs()[1];
                assert_eq!(second.font_size(), Some(36));
                assert_eq!(
                    &title.text()[second.range()],
                    "Registration and Executive Summary Module"
                );
            },
            "922301.ppt" => {
                assert!(first.bold() && first.underline() && !first.italic());
                assert_eq!(first.font_name(), Some("Arial"));
            },
            _ => assert!(
                deck.slides()
                    .iter()
                    .flat_map(|s| s.notes())
                    .any(|n| !n.runs().is_empty())
            ),
        }
    }
}

#[test]
fn a_real_dual_document_selects_the_97_copy() {
    let source = fixture("758901.ppt");
    assert!(matches!(
        Presentation::from_bytes(&source),
        Err(litchi_ppt::Error::InvalidFormat(_))
    ));
    let package = litchi_ppt::Package::from_bytes(&source).unwrap();
    let native = package.presentation().unwrap();
    assert!(native.text().unwrap().contains("HHS Procurement"));
    assert_eq!(package.to_bytes().unwrap(), source);
}

#[test]
fn both_legacy_readers_enforce_record_and_payload_limits() {
    use litchi_ppt::{Error, OpenOptions, SourceLimitKind, SourceLimits};
    for name in ["435894.ppt", "922301.ppt", "405073.ppt"] {
        let bytes = fixture(name);
        for (limits, expected) in [
            (
                SourceLimits::builder().max_record_bytes(1),
                SourceLimitKind::RecordBytes,
            ),
            (
                SourceLimits::builder().max_record_payload_bytes(1),
                SourceLimitKind::RecordPayloadBytes,
            ),
            (
                SourceLimits::builder().max_aggregate_payload_bytes(1),
                SourceLimitKind::AggregatePayloadBytes,
            ),
        ] {
            let options = OpenOptions::new().source_limits(limits.unwrap().build().unwrap());
            let err = Presentation::from_bytes_with_options(&bytes, options).unwrap_err();
            assert!(
                matches!(err, Error::Limit{kind, maximum: 1, ..} if kind == expected),
                "{name} {err:?}"
            );
        }
    }
}
