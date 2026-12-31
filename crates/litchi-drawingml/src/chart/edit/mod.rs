//! Source-preserving, host-neutral chart edits.
//!
//! The editor owns only the chart-space XML grammar. It deliberately does
//! not inspect or mutate package relationships, cached external data, chart
//! parts, or host placement. Transactions validate candidates through the
//! ordinary chart reader. Worksheet hosts can validate a local axis patch
//! with their own plot reader before publication.

mod axis;
pub(crate) mod codec;
pub use axis::AxisChange;
use codec::axis::set as set_axis_change;
pub mod formatting;
mod model;
mod transaction;
mod validation;

#[cfg(test)]
mod tests;

pub use crate::Error;
pub use codec::layout::LayoutReset;
pub use codec::reference::{ReferenceLine, ReferenceSlot, SavedLine};
pub use codec::series::format_worksheet_series;
pub use model::{DataLabelFlag, SeriesData, SeriesFormat};
pub use transaction::{
    Commit, Diagnostics, Edit, LimitKind, Package, Patch, apply_axis_changes,
    apply_worksheet_axis_changes,
};

/// Prepare independent axis fields for a worksheet's plot reader.
///
/// The host must check ownership and validate the resulting plot before
/// publishing. Returns `None` for edits that need the full chart transaction
/// in [`apply_worksheet_axis_changes`].
///
/// # Errors
/// Returns an error for an invalid field, ambiguous axis or malformed XML.
pub fn worksheet_axis_fields(
    xml: &[u8],
    changes: &[(u32, AxisChange)],
) -> crate::Result<Option<Vec<u8>>> {
    codec::axis::fields(xml, changes, true)
}
