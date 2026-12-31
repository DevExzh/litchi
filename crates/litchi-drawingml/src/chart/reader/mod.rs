//! `DrawingML` chart XML reader facade.
//!
//! The public reader path remains [`crate::chart::reader`]. Namespace-aware
//! stream state lives in `model`, XML conversion lives in `codec`, and the
//! focused conformance suite stays in `tests`.

mod codec;
mod model;

#[cfg(test)]
mod tests;

pub use codec::{read, read_with_header};

/// Source formatting that the chart model otherwise defaults or flattens.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Header {
    /// Explicit corner rounding, including an explicit false value.
    pub rounded_corners: Option<bool>,
    /// The chart title has no text source and can follow the series name.
    pub automatic_title: bool,
    /// First title run with its paragraph defaults, when formatted.
    pub title_font: Option<Box<crate::chart::edit::formatting::Font>>,
    /// The stored text of each series name that refers to a cell, with the
    /// index (`c:idx`) of its series. The chart model keeps the reference.
    pub series_names: Vec<(u32, String)>,
}
