//! Oracle tests of DOC to DOCX conversion: every fixture Microsoft Office
//! saved in both formats is converted, and the result must match the
//! document Office itself wrote, up to the differences listed per fixture.

#![cfg(feature = "word")]

mod common;

use common::word::{WordSnapshot, word_snapshot};
use litchi_convert::{FileFormat, Options, convert};

/// Differences between a converted document and its native twin that are
/// expected, with the reason. Each entry names the fixture and the snapshot
/// field that may differ.
const EXPECTED_DOC_TO_DOCX: &[(&str, &str, &str)] = &[
    (
        "word-mailmerge-fields",
        "fields",
        "Word writes a field nested in another field's code as w:fldSimple, which the field reader counts; the converter writes it as a nested complex field, which it does not",
    ),
    (
        "word-math-navigation",
        "body",
        "Word wraps the table of contents in a content control the body walk skips; the DOC source has the plain TOC field",
    ),
    (
        "word-math-navigation",
        "fields",
        "the DOC stores an Equation Editor object as an EQ/QUOTE field; Word writes OMML instead",
    ),
    (
        "word-math-navigation",
        "hyperlinks",
        "one TOC entry hyperlink lives inside the content control the snapshot skips",
    ),
    (
        "word-tracked-moves",
        "body",
        "DOC has no move revisions: a tracked move reads as a deletion and an insertion, and the paragraph text omits the deleted copy",
    ),
    (
        "word-vector-diagram",
        "body",
        "drawing text is flattened into the DOC story while vector shapes remain bounded findings",
    ),
    (
        "word-vector-diagram",
        "fields",
        "the DOC keeps the drawing canvas behind a SHAPE field with a picture result",
    ),
    (
        "word-vector-diagram",
        "images",
        "the SHAPE field's fallback picture is carried; Word writes the drawing instead",
    ),
    (
        "word-visual-objects",
        "body",
        "text-box content is flattened into the DOC story while the surrounding drawing is reported",
    ),
    (
        "word-visual-objects",
        "fields",
        "embedded OLE objects stay EMBED fields with their picture result (reported as degraded)",
    ),
];

/// Fixtures whose converted document holds more pictures than its native
/// twin: how many more, exactly, and why.
const EXTRA_DOC_TO_DOCX_IMAGES: &[(&str, usize, &str)] = &[
    (
        "word-math-navigation",
        2,
        "the DOC shows each equation through a QUOTE field whose result is an EMF picture, which the converter carries; Word writes OMML instead",
    ),
    (
        "word-visual-objects",
        1,
        "an embedded object's EMF result picture in the DOC is carried as a picture; Word writes the object with its own preview",
    ),
];

fn allowed(table: &[(&str, &str, &str)], stem: &str, field: &str) -> bool {
    table
        .iter()
        .any(|(fixture, name, _)| *fixture == stem && *name == field)
}

fn compare(
    stem: &str,
    converted: &WordSnapshot,
    twin: &WordSnapshot,
    table: &[(&str, &str, &str)],
    failures: &mut Vec<String>,
) {
    for (field, left, right) in converted.fields_differing(twin) {
        if !allowed(table, stem, field) {
            failures.push(format!(
                "{stem} {field}:\n  converted: {left}\n  native:    {right}"
            ));
        }
    }
}

#[test]
fn doc_to_docx_matches_native_twins() {
    let pairs = common::pairs(FileFormat::Doc, FileFormat::Docx);
    assert!(pairs.len() >= 10, "fixture pairs: {}", pairs.len());
    let mut failures = Vec::new();
    for pair in pairs {
        let converted = convert(&pair.source_bytes(), FileFormat::Docx, &Options::new())
            .unwrap_or_else(|error| panic!("{}: {error}", pair.stem));
        let ours = word_snapshot(&converted.output, FileFormat::Docx);
        let native = word_snapshot(&pair.twin_bytes(), FileFormat::Docx);
        let mut table = EXPECTED_DOC_TO_DOCX.to_vec();
        if let Some((_, extra, _)) = EXTRA_DOC_TO_DOCX_IMAGES
            .iter()
            .find(|(stem, _, _)| *stem == pair.stem)
        {
            if ours.images != native.images + extra {
                failures.push(format!(
                    "{} images: converted {}, native {} plus {extra}",
                    pair.stem, ours.images, native.images
                ));
            }
            table.push((pair.stem.as_str(), "images", "counted above"));
        }
        compare(&pair.stem, &ours, &native, &table, &mut failures);
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

/// Differences between a DOC converted from DOCX and the DOC Office wrote.
const EXPECTED_DOCX_TO_DOC: &[(&str, &str, &str)] = &[
    (
        "word-math-navigation",
        "body",
        "OMML equations are flattened to their text (reported); Office writes Equation Editor objects",
    ),
    (
        "word-math-navigation",
        "fields",
        "Office keeps each equation behind a QUOTE/EMBED field",
    ),
    (
        "word-math-navigation",
        "images",
        "Office stores equation pictures; the converter writes the equation text",
    ),
    (
        "word-tables-layout",
        "body",
        "the DOC reader skips nested-table cells, so the native snapshot lacks the nested rows the converter flattens into the cell (reported)",
    ),
    (
        "word-tables-layout",
        "sections",
        "the DOC writer produces one section; later sections are reported as degraded",
    ),
    (
        "word-vector-diagram",
        "body",
        "drawing text is flattened into the DOC story while vector shapes remain bounded findings",
    ),
    (
        "word-vector-diagram",
        "fields",
        "Office stores the drawing behind a SHAPE field; drawings are reported as dropped",
    ),
    (
        "word-vector-diagram",
        "images",
        "DrawingML shapes and SmartArt are dropped with findings",
    ),
    (
        "word-visual-objects",
        "body",
        "text-box content is flattened into the DOC story while the surrounding drawing is reported",
    ),
    (
        "word-visual-objects",
        "fields",
        "embedded objects and charts become their pictures or are dropped, with findings",
    ),
    (
        "word-visual-objects",
        "images",
        "the chart has no picture to carry and is dropped with a finding",
    ),
];

#[test]
fn docx_to_doc_matches_native_twins() {
    let pairs = common::pairs(FileFormat::Docx, FileFormat::Doc);
    assert!(pairs.len() >= 10, "fixture pairs: {}", pairs.len());
    let mut failures = Vec::new();
    for pair in pairs {
        let converted = convert(&pair.source_bytes(), FileFormat::Doc, &Options::new())
            .unwrap_or_else(|error| panic!("{}: {error:?}", pair.stem));
        let ours = word_snapshot(&converted.output, FileFormat::Doc);
        let native = word_snapshot(&pair.twin_bytes(), FileFormat::Doc);
        compare(
            &pair.stem,
            &ours,
            &native,
            EXPECTED_DOCX_TO_DOC,
            &mut failures,
        );
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}
