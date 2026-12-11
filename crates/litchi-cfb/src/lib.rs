//! Microsoft Compound File Binary (CFB / OLE2) container parser and writer.
//!
//! This crate provides the CFB substrate consumed by the legacy Office binary
//! format crates (`litchi-doc`, `litchi-ppt`, and `litchi-xls`) and by
//! encrypted OOXML package support.
//!
//! See `[MS-CFB]: Compound File Binary File Format` for the format spec.

#![cfg_attr(docsrs, feature(doc_cfg))]
#![allow(
    non_ascii_idents,
    reason = "zerocopy's RawDirectoryEntry derive expansion emits internal identifiers outside this crate's source"
)]

pub mod atomic;
pub mod consts;
mod directory_name;
mod file;
pub mod leniency;
mod overlay;
mod root_scan;
mod shared;
mod shared_bulk;
mod splice;
mod stream_move;
mod validation;
pub mod writer;

pub use directory_name::{DirectoryNameKey, directory_names_equal, validate_directory_name};
pub use file::{DirectoryEntry, OleError, OleFile, OleFileLimits, OpenFailure, is_ole_file};
pub use leniency::{
    AllocationDefect, Defect, DirectoryDefect, HeaderDefect, Leniency, StreamChainFault,
    ToleranceReport, ToleratedDefect,
};
pub use overlay::{
    ArtifactFingerprint, ComposedOverlaySource, OutputProgress, OverlayError, OverlayLimits,
    OverlayOperationShape, OverlaySourceMode, PublishReport, SameLengthStreamOverlay,
    ValidatedOverlayPlan,
};
pub use root_scan::{scan_root_stream_names, scan_root_stream_names_at};
pub use shared::{
    BufferedOleStreamCursor, ContiguousStream, SharedOleFile, SharedOleFileLimits,
    SharedOleStreamCursor, StreamChainCheckpoint, StreamChainHint,
};
pub use shared_bulk::{SharedOleBulkError, SharedOleBulkRead};
pub use splice::{SameLengthStreamSplice, StreamSpliceLimits};
pub use stream_move::{ExistingStreamMove, StreamMoveLimits, ValidatedStreamMovePlan};
pub use validation::{CfbValidationError, validate_source};
pub use writer::{
    OleWriter, SectorLayoutFallback, SectorLayoutPolicy, SectorLayoutReport, SequentialOleWriter,
    SequentialWriteError, SequentialWriteProgress, SequentialWriteReport, SequentialWriterLimits,
    SequentialWriterOptions,
};

#[cfg(test)]
mod allocation_validation_tests;
#[cfg(test)]
mod directory_validation_tests;
#[cfg(test)]
mod overlay_tests;
#[cfg(test)]
mod publish_tests;
#[cfg(test)]
mod splice_tests;
#[cfg(test)]
mod stream_compare_tests;
#[cfg(test)]
mod stream_move_tests;
#[cfg(test)]
mod tolerance_tests;
#[cfg(test)]
mod validation_tests;
