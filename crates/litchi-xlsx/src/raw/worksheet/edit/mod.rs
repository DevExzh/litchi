//! Layered, lossless worksheet XML edits.
//!
//! The facade keeps the workbook snapshot editor's crate-visible surface
//! stable while the implementation is divided by semantic ownership:
//! selector/edit models, XML codecs, validation, and package orchestration.
mod codec;
mod model;
mod package;
pub(crate) mod sort;
mod validation;

#[cfg(test)]
mod tests;

#[cfg(test)]
pub(crate) use codec::codec_sizes;
#[cfg(test)]
pub(crate) use codec::writer_fault;
pub(crate) use codec::{EventSpan, FactsBuilder, SourceFacts};
#[allow(
    unused_imports,
    reason = "the raw edit facade retains the complete crate-visible effect vocabulary"
)]
pub(crate) use model::{
    Action, ColumnAction, DefaultsAction, DefaultsEffects, DescentEffect, HeightEffect, MergePlan,
    OptionalEffect, Payload, Plan, RowAction, StyleEffect, WidthEffect,
};
#[cfg(test)]
pub(crate) use package::route;
pub(crate) use package::{
    MAX_REPLACEMENT_SPANS, OmittedCells, ValueOnlyRewrite, reduced_readback, rewrite,
    rewrite_merges, rewrite_range, rewrite_value_only_with_provenance,
};

/// Apply ordinary edit-layout validation to the row-header/metadata projection.
pub(super) fn validate_scalar_layout(xml: &[u8]) -> crate::Result<()> {
    codec::scan(xml).map(drop)
}
