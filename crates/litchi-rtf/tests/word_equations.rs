//! Native equations saved by Microsoft Word.
use litchi_rtf::{MathObject, MathStructureKind as Kind, MathZoneKind, Package};

const FORMS: &[u8] = include_bytes!("../../../test-data/equations/word/forms.rtf");
const STORIES: &[u8] = include_bytes!("../../../test-data/equations/word/stories.rtf");

#[test]
fn word_character_sets_wrap_runs_and_arguments() {
    let doc = Package::from_bytes(FORMS).unwrap();
    assert_eq!(doc.to_bytes().unwrap(), FORMS);
    let zones = doc.raw().math_zones();
    assert_eq!(zones.len(), 9);
    assert_eq!(zones[0].kind, MathZoneKind::Inline);
    assert_eq!(zones[0].position, "Inline  ".len());
    let runs = zones[0].content.iter().map(|object| match object {
        MathObject::Run(run) => run.text.as_ref(),
        _ => panic!("expected an inline run"),
    });
    assert_eq!(runs.collect::<String>(), "x+1");
    for (zone, expected) in zones[1..].iter().zip([
        Kind::Fraction,
        Kind::Radical,
        Kind::Nary,
        Kind::Matrix,
        Kind::LimitLower,
        Kind::Delimiter,
        Kind::Accent,
        Kind::EquationArray,
    ]) {
        assert_eq!(zone.kind, MathZoneKind::Display);
        let MathObject::Structure(structure) = &zone.content[0] else {
            panic!("expected {expected:?}")
        };
        assert_eq!(structure.kind, expected);
    }
}

#[test]
fn word_equations_in_other_stories_do_not_enter_the_body() {
    let doc = Package::from_bytes(STORIES).unwrap();
    assert_eq!(doc.to_bytes().unwrap(), STORIES);
    assert_eq!(doc.text().trim(), "Footnote");
    assert_eq!(doc.notes()[0].content.trim(), "Note    end");
}
