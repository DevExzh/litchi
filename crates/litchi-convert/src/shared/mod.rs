//! Helpers shared by the word, sheet and slide converters.
//!
//! Every helper here is format-neutral: it maps a value between the OLE2 and
//! OOXML representations and records any loss through a
//! [`Recorder`](crate::report::Recorder).

pub(crate) mod color;
pub(crate) mod equation;
pub(crate) mod image;
pub(crate) mod units;
