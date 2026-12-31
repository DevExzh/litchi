//! DOC equation warnings share a count and the first source paragraph.
use super::{Category, Finding, Location, Reason, Severity};
use litchi_core::FileFormat;
use std::io::{self, Write};

pub(super) fn failed(f: &Finding) -> bool {
    f.category == Category::Equations
        && f.severity == Severity::Dropped
        && f.reason == Reason::EquationConversionFailed
        && matches!(f.location, Location::Paragraph { .. })
}

pub(super) fn summary(target: FileFormat, findings: &[Finding]) -> Option<(&Finding, u64)> {
    if target != FileFormat::Doc {
        return None;
    }
    // Small sets of equations are inserted from the end of the document.
    let mut failures = findings.iter().filter(|f| failed(f));
    let first = failures.next()?;
    Some(failures.fold((first, 1), |(first, count), next| {
        (
            if next.location < first.location {
                next
            } else {
                first
            },
            count + 1,
        )
    }))
}

pub(super) fn write(out: &mut dyn Write, warning: &Finding, count: u64) -> io::Result<()> {
    let Location::Paragraph { index, .. } = warning.location else {
        return writeln!(out, "warning {warning}");
    };
    let paragraph = index + 1;
    if count == 1 {
        writeln!(
            out,
            "warning The equation in paragraph {paragraph} of the body was left out because the DOC writer could not encode it."
        )
    } else {
        writeln!(
            out,
            "warning {count} equations were left out because the DOC writer could not encode them, starting in paragraph {paragraph} of the body."
        )
    }
}
