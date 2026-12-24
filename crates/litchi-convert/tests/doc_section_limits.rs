//! Page settings that DOCX and RTF allow and a DOC section cannot hold are
//! written as the nearest value, with a finding.
#![cfg(feature = "rtf")]

use litchi_convert::{Category, FileFormat as F, Options, Reason, convert};
use litchi_doc::section::{Section, columns::Layout};

/// Converts to DOC. Returns the first section and whether the report says
/// that its settings were approximated.
fn section(input: &[u8]) -> (Section, bool) {
    let out = convert(input, F::Doc, &Options::new()).unwrap();
    let reported = out
        .report
        .findings_in(Category::Sections)
        .any(|finding| finding.reason == Reason::Approximated);
    let doc = litchi_doc::Package::from_bytes(&out.output)
        .unwrap()
        .document();
    (doc.sections()[0].clone(), reported)
}

/// The RTF source, and the DOCX file made from it.
fn sources(controls: &str) -> [Vec<u8>; 2] {
    let rtf = format!(r"{{\rtf1\ansi\sectd{controls} Text\par}}").into_bytes();
    let docx = convert(&rtf, F::Docx, &Options::new()).unwrap().output;
    [rtf, docx]
}

#[test]
fn vertical_margins_stop_at_the_doc_limit() {
    for (margin, stored) in [
        (31_665, 31_665),
        (31_666, 31_665),
        (31_680, 31_665),
        (-31_680, -31_665),
    ] {
        for input in sources(&format!(r"\margtsxn{margin}\margbsxn{margin}")) {
            let (section, reported) = section(&input);
            for side in [section.page.margins.top, section.page.margins.bottom] {
                assert_eq!(side.signed_twips(), stored);
            }
            assert_eq!(reported, margin != stored, "{margin}");
        }
    }
}

#[test]
fn columns_stop_at_the_doc_limit() {
    for (count, space, columns, spacing) in [
        (44, 720, 44, 720),
        (45, 720, 44, 720),
        (64, 720, 44, 720),
        (2, 31_680, 2, 31_680),
    ] {
        for input in sources(&format!(r"\cols{count}\colsx{space}")) {
            let (section, reported) = section(&input);
            assert_eq!(
                section.columns,
                Layout::even(columns, spacing, false).unwrap()
            );
            assert_eq!(
                reported,
                (count, space) != (i32::from(columns), i32::from(spacing))
            );
        }
    }
}
