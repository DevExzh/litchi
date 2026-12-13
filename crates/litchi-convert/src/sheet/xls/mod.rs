//! BIFF8 (XLS) reading and writing.

pub(super) mod pivots;
pub(crate) mod read;
pub(crate) mod write;

mod visual;

pub(super) mod binary;
mod charts;
mod drawings;
mod external;
