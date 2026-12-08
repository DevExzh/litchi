//! Conversion between the OLE2 and OOXML Office formats: DOC and DOCX; XLS,
//! XLSX and XLSB; PPT and PPTX.
//!
//! Each family is behind a Cargo feature: `word`, `sheet` and `slide`. The
//! features `odt` and `rtf` (word), `ods` (sheet) and `odp` (slide) add the
//! `OpenDocument` and RTF formats to the recognized sources, targets and
//! pairs of their family; their converters are not implemented yet, so
//! such a pair fails with [`Unsupported::NotImplemented`]. A converter
//! reads the typed source package of its leaf crate and builds the target
//! from scratch with the target crate's writer. Constructs that the
//! target cannot represent exactly are recorded as [`Finding`] values in the
//! [`Report`], or refused under [`OnLoss::Fail`]. Source content outside the
//! modeled conversion surface can still be preserved only when the target
//! format and writer provide an appropriate opaque or inert representation.
//!
//! ```no_run
//! use litchi_convert::{Options, convert_file};
//!
//! let converted = convert_file("report.doc", "report.docx", &Options::default())?;
//! println!("{} conversion findings", converted.report.findings().len());
//! # Ok::<(), litchi_convert::Error>(())
//! ```

#![forbid(unsafe_code)]

mod convert;
mod detect;
mod error;
mod options;
mod report;
mod route;
#[allow(
    dead_code,
    reason = "the family converters call these helpers as they land"
)]
mod shared;

#[cfg(feature = "sheet")]
pub mod sheet;
#[cfg(feature = "slide")]
pub mod slide;
#[cfg(feature = "word")]
pub mod word;

pub use convert::{convert, convert_file, format_for_extension, is_supported};
pub use error::{Error, LeafError, LimitKind, Result, Unsupported};
pub use litchi_core::FileFormat;
pub use options::{ImagePolicy, Limits, OnLoss, Options, ReopenLimits};
pub use report::{
    Category, Converted, Finding, ImageKind, Location, PropertyGroup, Reason, Report, Severity,
    ShapeContainer, Story, TargetLimit,
};
