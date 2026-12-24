//! Strict raw-preserving codec for `TP.SectionArchive.background_fill`.
//!
//! Handwritten canonical wire routing owns validation and publication. The
//! hidden Buffa lazy projection is used only as an independent borrowed
//! semantic parity oracle after that preflight succeeds.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
pub use read::decode_section_background_with_report;
use read::{SectionInspection, cross_check_buffa, inspect_section};

mod rewrite;
pub use rewrite::rewrite_section_background_with_report;
#[cfg(test)]
use rewrite::{append_bytes_field, append_fixed32_field, append_varint_field, encode_solid_fill};

mod wire;
use wire::{Budget, Field, encoded_varint_len, next_field};

const SECTION_BACKGROUND_FIELD: u32 = 30;
const FILL_COLOR_FIELD: u32 = 1;
const FILL_GRADIENT_FIELD: u32 = 2;
const FILL_IMAGE_FIELD: u32 = 3;
const COLOR_MODEL_FIELD: u32 = 1;
const COLOR_RED_FIELD: u32 = 3;
const COLOR_GREEN_FIELD: u32 = 4;
const COLOR_BLUE_FIELD: u32 = 5;
const COLOR_ALPHA_FIELD: u32 = 6;
const COLOR_CYAN_FIELD: u32 = 7;
const COLOR_MAGENTA_FIELD: u32 = 8;
const COLOR_YELLOW_FIELD: u32 = 9;
const COLOR_BLACK_FIELD: u32 = 10;
const COLOR_WHITE_FIELD: u32 = 11;
const COLOR_SPACE_FIELD: u32 = 12;
const RGB_MODEL: u64 = 1;
const SRGB_SPACE: u64 = 1;
const P3_SPACE: u64 = 2;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;

/// Finite aggregate policy for one strict decode or rewrite/readback cycle.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
        }
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Supported native RGB color spaces.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RgbSpace {
    Srgb,
    DisplayP3,
}

/// Borrow-free semantic classification of one section background.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum BackgroundSnapshot {
    None,
    Solid {
        red: f32,
        green: f32,
        blue: f32,
        alpha: f32,
        rgb_space: RgbSpace,
    },
    Unsupported,
}

/// Typed mutation accepted by the raw-preserving codec.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum BackgroundWrite {
    Clear,
    Solid {
        red: f32,
        green: f32,
        blue: f32,
        alpha: f32,
        rgb_space: RgbSpace,
    },
}

/// Exact finite consumption of one strict decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    pub input_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
}

/// Exact finite consumption of one rewrite including strict readback.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub changed: bool,
    pub allocations: usize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum LimitKind {
    InputBytes { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    WorkBytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    Allocation { requested: usize },
}

/// Strict wire, resource, or projection failure.
#[derive(Debug)]
pub struct Error {
    kind: ErrorKind,
}

#[derive(Debug)]
enum ErrorKind {
    Invalid,
    Limited(LimitKind),
    Projection(buffa::DecodeError),
    ProjectionMismatch,
}

impl Error {
    #[must_use]
    pub const fn limit(&self) -> Option<LimitKind> {
        match self.kind {
            ErrorKind::Limited(limit) => Some(limit),
            ErrorKind::Invalid | ErrorKind::Projection(_) | ErrorKind::ProjectionMismatch => None,
        }
    }

    const fn invalid() -> Self {
        Self {
            kind: ErrorKind::Invalid,
        }
    }

    const fn limited(limit: LimitKind) -> Self {
        Self {
            kind: ErrorKind::Limited(limit),
        }
    }
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            ErrorKind::Projection(error) => error.fmt(formatter),
            ErrorKind::ProjectionMismatch => formatter.write_str(
                "Pages section-background strict preflight disagrees with Buffa projection",
            ),
            ErrorKind::Invalid | ErrorKind::Limited(_) => {
                formatter.write_str("invalid Pages section-background payload")
            },
        }
    }
}

impl std::error::Error for Error {}

impl From<buffa::DecodeError> for Error {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: ErrorKind::Projection(error),
        }
    }
}

#[cfg(test)]
mod tests;
