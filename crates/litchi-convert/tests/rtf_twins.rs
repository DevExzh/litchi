//! Compare both adapters with the Word-saved RTF and DOCX versions of each document.
#![cfg(feature = "rtf")]

mod common;

use common::word::word_snapshot;
use litchi_convert::{FileFormat, Options, convert};

fn converted(bytes: &[u8], target: FileFormat) -> Vec<u8> {
    convert(bytes, target, &Options::new()).unwrap().output
}

// Each exception applies to one Word-saved twin, one direction and one
// snapshot field. A disappearing difference must be removed from this list.
const EXCEPTIONS: &[(&str, &str, &str, &str)] = &[
    (
        "word-layout-extensions",
        "read",
        "fields",
        "Word stores the RTF symbol as a SYMBOL field and the DOCX symbol as a run.",
    ),
    (
        "word-mailmerge-fields",
        "read",
        "fields",
        "The RTF IF instruction contains a nested merge field within its instruction.",
    ),
    (
        "word-math-navigation",
        "read",
        "body",
        "The RTF stores the table-of-contents title and cached entries in the body.",
    ),
    (
        "word-math-navigation",
        "read",
        "hyperlinks",
        "The DOCX contents entries have generated bookmark links.",
    ),
    (
        "word-math-navigation",
        "write",
        "body",
        "The RTF writer emits the LaTeX text of Office Math equations.",
    ),
    (
        "word-tables-layout",
        "read",
        "footers",
        "The RTF cached PAGE result has a separating space in the footer.",
    ),
    (
        "word-tables-layout",
        "write",
        "footers",
        "The DOCX cached PAGE result abuts the footer text.",
    ),
    (
        "word-tables-layout",
        "write",
        "body",
        "Nested RTF table cells are flattened inside the outer cell.",
    ),
    (
        "word-tracked-moves",
        "read",
        "body",
        "The RTF move range omits the DOCX source paragraph's duplicate text.",
    ),
    (
        "word-vector-diagram",
        "read",
        "fields",
        "The RTF vector group is wrapped in a SHAPE field.",
    ),
    (
        "word-vector-diagram",
        "read",
        "images",
        "The RTF includes separate compatibility preview pictures.",
    ),
    (
        "word-vector-diagram",
        "read",
        "body",
        "The RTF SHAPE result exposes drawing properties in place of the SVG label.",
    ),
    (
        "word-vector-diagram",
        "write",
        "fields",
        "The DOCX drawing has no SHAPE field wrapper.",
    ),
    (
        "word-vector-diagram",
        "write",
        "images",
        "The DOCX drawing supplies a single compatible preview.",
    ),
    (
        "word-vector-diagram",
        "write",
        "body",
        "The DOCX vector-group label differs from the RTF cached SHAPE result.",
    ),
    (
        "word-visual-objects",
        "read",
        "body",
        "The RTF text-box contents have spaces at their anchors.",
    ),
    (
        "word-visual-objects",
        "read",
        "images",
        "The floating picture's alternate representation has no body picture anchor.",
    ),
    (
        "word-visual-objects",
        "write",
        "body",
        "DOCX text-box anchors abut their surrounding text.",
    ),
    (
        "word-visual-objects",
        "write",
        "images",
        "The DOCX includes a third picture placement.",
    ),
];

#[test]
fn word_saved_twins_preserve_their_stories_and_structure() {
    let mut differences = Vec::new();
    let mut remaining = EXCEPTIONS.to_vec();
    for pair in common::pairs(FileFormat::Rtf, FileFormat::Docx) {
        let native = pair.twin_bytes();
        let from_rtf = word_snapshot(
            &converted(&pair.source_bytes(), FileFormat::Docx),
            FileFormat::Docx,
        );
        let original = word_snapshot(&native, FileFormat::Docx);
        let roundtrip = word_snapshot(
            &converted(&converted(&native, FileFormat::Rtf), FileFormat::Docx),
            FileFormat::Docx,
        );
        for (direction, actual, expected) in [
            ("read", &from_rtf, &original),
            ("write", &roundtrip, &from_rtf),
        ] {
            for (field, left, right) in actual.fields_differing(expected) {
                if let Some(i) = remaining.iter().position(|&(stem, way, name, _)| {
                    stem == pair.stem && way == direction && name == field
                }) {
                    remaining.swap_remove(i);
                } else {
                    differences.push(format!(
                        "{} {direction} {field}: {left} vs {right}",
                        pair.stem
                    ));
                }
            }
        }
    }
    assert!(
        remaining.is_empty(),
        "obsolete twin exceptions: {remaining:?}"
    );
    assert!(differences.is_empty(), "{}", differences.join("\n"));
}
