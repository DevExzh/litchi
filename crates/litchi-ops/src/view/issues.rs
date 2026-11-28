//! The `issues` view: [`File::validate`]'s report, rendered.
//!
//! Every format with a structural validator renders it: OOXML, the legacy
//! binary formats, RTF and every OpenDocument format. iWork packages have
//! no validator (their owners validate on open), so their `issues` view is
//! a capability gap.

use std::fmt::Write as _;

use litchi_core::{FileFormat, IssueSeverity, ValidationIssue};

use super::mode::Options;
use crate::raw::Validation;
use crate::{Code, Error, File, Result};

/// Whether `file`'s format renders the `issues` view. A locked file is
/// refused by the view as by every read.
pub(crate) fn renders(file: &File) -> bool {
    if matches!(file, File::Locked(_)) {
        return false;
    }
    file.format().is_some_and(|format| {
        !matches!(
            format,
            FileFormat::Pages | FileFormat::Keynote | FileFormat::Numbers
        )
    })
}

/// Refuse the worksheet selections, which select no findings.
fn check(options: &Options) -> Result<()> {
    if options.columns.is_some() || options.range.is_some() {
        return Err(Error::new(
            Code::InvalidArgument,
            "columns and ranges select worksheet cells; the issues view lists findings",
        )
        .with_suggestion("use start, end or max_lines to page the findings"));
    }
    Ok(())
}

/// The findings `options` shows: a window of findings, counted from 1.
fn window<'v>(
    validation: &'v Validation,
    options: &Options,
) -> impl Iterator<Item = &'v ValidationIssue> {
    let start = options.start.unwrap_or(1).max(1) as usize;
    let end = options.end.map_or(usize::MAX, |end| end as usize);
    let shown = end.saturating_sub(start - 1);
    let max = options.max_lines.map_or(usize::MAX, |max| max as usize);
    validation
        .report()
        .issues()
        .iter()
        .skip(start - 1)
        .take(shown.min(max))
}

fn severity(severity: IssueSeverity) -> &'static str {
    match severity {
        IssueSeverity::Info => "info",
        IssueSeverity::Warning => "warning",
        IssueSeverity::Error => "error",
        IssueSeverity::Fatal => "fatal",
        _ => "unknown",
    }
}

fn sink(_: std::fmt::Error) -> Error {
    Error::new(Code::IoError, "the view sink rejected output")
}

/// Render the findings of `file` as text: a summary line, then one line per
/// finding with its severity, code, message and first location.
pub(crate) fn view_to(
    file: &File,
    options: &Options,
    out: &mut impl std::fmt::Write,
) -> Result<()> {
    check(options)?;
    let validation = file.validate()?;
    let report = validation.report();
    writeln!(
        out,
        "Validation: {} ({}), {} checks, {} issues",
        if validation.is_valid() {
            "valid"
        } else {
            "invalid"
        },
        if report.is_complete() {
            "complete"
        } else {
            "incomplete"
        },
        report.checks().len(),
        report.issues().len(),
    )
    .map_err(sink)?;
    for issue in window(&validation, options) {
        let mut line = format!(
            "[{}] {}: {}",
            severity(issue.severity()),
            issue.code(),
            issue.message()
        );
        if let Some(location) = issue.locations().first() {
            match (location.part(), location.path()) {
                (Some(part), Some(path)) => {
                    let _ = write!(line, " ({part} {path})");
                },
                (Some(place), None) | (None, Some(place)) => {
                    let _ = write!(line, " ({place})");
                },
                (None, None) => {},
            }
        }
        writeln!(out, "{line}").map_err(sink)?;
    }
    Ok(())
}

/// The findings of `file` as JSON: the whole [`Validation`] report, which
/// the text view pages.
pub(crate) fn view_json(file: &File, options: &Options) -> Result<Validation> {
    check(options)?;
    if !options.is_unbounded() {
        return Err(Error::new(
            Code::InvalidArgument,
            "the issues JSON view carries the whole validation report",
        )
        .with_suggestion("page the findings in the text issues view"));
    }
    file.validate()
}
