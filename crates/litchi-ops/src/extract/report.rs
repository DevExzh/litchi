//! Outcomes of picture and attachment extraction.

use crate::Code;
use serde::Serialize;
use std::path::PathBuf;

/// Default cumulative output limit for extraction, in bytes (512 MiB).
pub const DEFAULT_MAX_BYTES: u64 = 512 * 1024 * 1024;

/// Each node written to disk and any problems encountered in document order.
#[derive(Debug, Default, PartialEq, Eq, Serialize)]
pub struct Report {
    /// Files already published, each paired with its node.
    pub saved: Vec<Saved>,
    /// Nodes with no readable content or a conflicting destination.
    pub skipped: Vec<Issue>,
    /// A failure that prevented processing the remaining matches.
    pub stopped: Option<Issue>,
}

/// A successfully published file.
#[derive(Debug, PartialEq, Eq, Serialize)]
pub struct Saved {
    /// Canonical path in the document.
    pub node: String,
    /// Output file on disk.
    pub path: PathBuf,
}

/// Why a node could not be extracted.
#[derive(Debug, PartialEq, Eq, Serialize)]
pub struct Issue {
    /// Canonical node path, or the selector when navigation failed.
    pub node: String,
    /// Machine-readable error code.
    #[serde(serialize_with = "wire")]
    pub code: Code,
    /// Diagnostic for the caller.
    pub reason: String,
}

fn wire<S: serde::Serializer>(code: &Code, serializer: S) -> Result<S::Ok, S::Error> {
    serializer.serialize_str(code.as_str())
}
