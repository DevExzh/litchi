//! Word keeps the host reference and the number in the note in different stories.
#![cfg(feature = "word")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_doc::body_text::Story;

#[test]
fn doc_note_marks_take_their_own_styles_and_sizes() {
    for (source, story) in [
        ("word-layout-extensions", Story::Footnote),
        ("word-tables-layout", Story::Endnote),
    ] {
        let input = std::fs::read(format!(
            "../../test-data/microsoft-office/word/{source}.docx"
        ))
        .unwrap();
        let bytes = convert(&input, FileFormat::Doc, &Options::new())
            .unwrap()
            .output;
        let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        for (part, size) in [(Story::Main, 24), (story, 20)] {
            let mark = doc
                .story_paragraphs(part)
                .unwrap()
                .iter()
                .flat_map(|p| p.runs().unwrap())
                .find(|r| r.text().unwrap().contains('\u{2}'))
                .expect("automatic note mark");
            assert!(mark.is_superscript(), "{source} {part:?}");
            assert_eq!(mark.font_size(), Some(size), "{source} {part:?}");
        }
    }
}

#[test]
#[cfg(feature = "rtf")]
fn rtf_uses_footnotes_by_default_and_marks_endnotes_as_alternate() {
    for (source, alternate) in [
        ("word-layout-extensions", false),
        ("word-tables-layout", true),
    ] {
        let input = std::fs::read(format!(
            "../../test-data/microsoft-office/word/{source}.docx"
        ))
        .unwrap();
        let rtf = String::from_utf8(
            convert(&input, FileFormat::Rtf, &Options::new())
                .unwrap()
                .output,
        )
        .unwrap();
        let (before, after) = rtf.split_once(r"\chftn{\footnote").unwrap();
        assert!(before.contains(r"\ftnbj"));
        assert_eq!(after.starts_with(r"\ftnalt"), alternate);
    }
}
