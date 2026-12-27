use super::{parts, replay, sample};
#[test]
fn strict_drawing_namespace_still_replays_its_relationship() {
    let source = sample("libreoffice-core/sw/qa/extras/ooxmlexport/data/strict.docx");
    let copy = replay(&source);
    for part in ["word/media/", "word/header"] {
        assert!(!parts(&copy, part).is_empty(), "{part}");
    }
}
