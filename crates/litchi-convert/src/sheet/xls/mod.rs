//! BIFF8 (XLS) reading and writing.

pub(super) mod pivots;
pub(crate) mod read;
pub(crate) mod write;

pub(super) mod visual;

pub(super) mod binary;
pub(super) mod binary_styles;
mod charts;
mod drawings;
mod external;
