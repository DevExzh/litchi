//! Application-dependent defaults in the strict rendering profiles.
//!
//! * Calc's implicit cell style and digit metrics are application choices.
//!   An explicit cell font alone does not define the width of a column.
//! * Decimal punctuation, General rounding and local date patterns depend
//!   on the locale. Only plain text, small integers, explicit integral
//!   formats and numeric ISO dates are independent of those choices.
//! * Paper dimensions and margins need a referenced page layout, even
//!   when the sheet happens to fit on one page on this machine.
//! * Impress needs a fixed canvas, an explicit background and explicit
//!   shape paint. Text leading depends on the installed fonts and renderer.
//!
//! Source checks complement the vocabulary in `verified`. Target defaults
//! are checked on readback, independently of the optional integrity check.

use crate::{Category, Error, Location, Options, Reason, Result, report::Recorder};

pub(crate) type Check<T> = std::result::Result<T, Category>;

pub(crate) fn require(known: bool, category: Category) -> Check<()> {
    if known { Ok(()) } else { Err(category) }
}

/// Reopening can itself expose an unsupported property. Preserve hard
/// resource limits, and turn a loss on readback into a comparison failure.
pub(crate) fn verify(
    options: &Options,
    check: impl FnOnce(&mut Recorder<'_>) -> Result<Check<()>>,
) -> Result<()> {
    let category = match check(&mut Recorder::new(options)) {
        Ok(Ok(())) => return Ok(()),
        Ok(Err(category)) => category,
        Err(Error::LossRefused { finding }) => finding.category,
        Err(e) => return Err(e),
    };
    Recorder::new(options).degraded(category, Location::Document, Reason::OutputNotEquivalent)
}

#[cfg(feature = "ods")]
pub(crate) fn sheet_defaults(
    styles: &super::read::Styles<'_>,
    fixed: bool,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    use litchi_odf_common::namespace::FONS;
    if rec.options().on_loss != crate::OnLoss::Fail {
        return Ok(());
    }
    let field = |name| styles.property("table-cell", "Default", "text-properties", FONS, name);
    let missing = if !fixed {
        Category::PrintSettings
    } else if styles.get("table-cell", "Default").is_none() {
        Category::CellStyles
    } else if !matches!(field("font-family"), Some("Arial" | "Liberation Sans"))
        || !matches!(field("font-size"), Some("8pt" | "9pt" | "10pt"))
        || field("font-weight") != Some("normal")
        || field("font-style") != Some("normal")
        || field("color").is_none()
    {
        Category::Fonts
    } else {
        return Ok(());
    };
    rec.degraded(missing, Location::Document, Reason::OutputNotEquivalent)
}

#[cfg(feature = "ods")]
pub(crate) fn locale_independent(code: &str, value: &litchi_core::sheet::CellValue) -> bool {
    use litchi_core::sheet::CellValue;
    match value {
        CellValue::Empty | CellValue::String(_) => matches!(code, "General" | "0" | "yyyy-mm-dd"),
        CellValue::Float(v) if v.is_finite() && v.fract() == 0.0 => match code {
            "General" | "0" => v.abs() < 1_000_000_000.0,
            "yyyy-mm-dd" => (367.0..=2_958_465.0).contains(v),
            _ => false,
        },
        _ => false,
    }
}

#[cfg(feature = "odp")]
pub(crate) fn slide_defaults(fixed: bool, visible_text: bool) -> Check<()> {
    require(fixed, Category::MastersLayouts)?;
    require(!visible_text, Category::ParagraphFormatting)
}
