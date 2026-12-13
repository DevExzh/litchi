//! Infrastructure shared by the `OpenDocument` readers and writers: package
//! writing, `meta.xml`, XML escaping, length units and style names.

#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod consumption;
#[cfg(any(feature = "ods", feature = "odp"))]
mod consumption_values;
pub(crate) mod meta;
pub(crate) mod names;
#[cfg(any(feature = "ods", feature = "odp"))]
mod owners;
pub(crate) mod package;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod read;
pub(crate) mod units;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod verified;
pub(crate) mod xml;

/// The rendering diagnostics use the same representation as the writer.
/// They cannot authorize strict publication. Call only for routes without
/// an independent source verifier, before entering either reader.
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) fn require_permissive(
    source: litchi_core::FileFormat,
    target: litchi_core::FileFormat,
    recorder: &mut crate::report::Recorder<'_>,
) -> crate::Result<()> {
    if recorder.options().on_loss == crate::OnLoss::Fail {
        recorder.degraded(
            crate::Category::Other,
            crate::Location::Document,
            crate::Reason::IndependentSourceVerificationUnavailable {
                source: format!("{source:?}"),
                target: format!("{target:?}"),
            },
        )?;
    }
    Ok(())
}
