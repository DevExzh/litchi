//! Helpers shared by the word, sheet and slide converters.
//!
//! Every helper here is format-neutral: it maps a value between the OLE2,
//! OOXML and `OpenDocument` representations and records any loss through a
//! [`Recorder`](crate::report::Recorder).

pub(crate) mod color;
#[cfg(feature = "equations")]
pub(crate) mod equation;
#[cfg(feature = "images")]
pub(crate) mod image;
#[cfg(any(feature = "odt", feature = "ods", feature = "odp"))]
pub(crate) mod odf;
pub(crate) mod units;

#[cfg(any(feature = "slide", feature = "sheet"))]
pub(crate) mod presets;
