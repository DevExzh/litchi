//! OpenDocument Spreadsheet output from the authoring workbook.
mod formula;
pub(super) mod read;
pub(super) mod source;
mod write;

pub(super) use write::write;

/// Source details outside the common workbook model that the ODS writer can preserve.
#[derive(Default)]
pub(super) struct SourceDetails {
    pub(super) iso_dates: std::collections::HashSet<u32>,
    pub(super) hidden_rows: std::collections::HashSet<usize>,
}

/// Excel to ODS already has a strict export policy. Its callers rely
/// on the original loss categories and rejection order. The supplemental
/// source audits and display fallbacks apply to ordinary exports.
pub(super) fn extended_export(rec: &crate::report::Recorder<'_>) -> bool {
    rec.options().on_loss != crate::OnLoss::Fail
}
