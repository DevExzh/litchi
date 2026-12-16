//! Errors of a conversion.

use std::path::PathBuf;

use litchi_core::FileFormat;

use crate::report::Finding;

/// Result of a conversion.
pub type Result<T> = std::result::Result<T, Error>;

/// Why a format pair has no converter.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Unsupported {
    /// The two formats belong to different families (for example DOC to
    /// XLSX), or one of them is no format this build converts.
    NotAPair,
    /// The pair exists, but this build was compiled without its Cargo feature
    /// (`word`, `sheet` or `slide`).
    FeatureDisabled,
    /// The pair exists, but its converter is not implemented yet.
    NotImplemented,
    /// Source and target are the same format.
    SameFormat,
    /// A BIFF8 upgrade was requested for a pair other than XLS to XLS.
    Biff8UpgradeRequiresXls,
    /// The target names the flat XML or the template form of an
    /// `OpenDocument` format (`.fodt`, `.fods`, `.fodp`, `.ott`, `.ots` or
    /// `.otp`); a conversion writes only the packaged document form
    /// (`.odt`, `.ods` or `.odp`).
    TargetVariant,
}

/// A conversion ceiling, as named in [`Error::LimitExceeded`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// [`Limits::max_input_bytes`](crate::Limits::max_input_bytes).
    InputBytes,
    /// [`Limits::max_output_bytes`](crate::Limits::max_output_bytes).
    OutputBytes,
    /// Aggregate attributes in a generated XML member.
    XmlAttributes,
    /// Uncompressed bytes in one package member. A target reader can impose
    /// a lower ceiling than [`ReopenLimits::max_entry_bytes`](crate::ReopenLimits::max_entry_bytes).
    EntryBytes,
}

/// The error of a leaf format crate, with the crate it came from.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum LeafError {
    /// A `litchi-doc` error.
    #[cfg(feature = "word")]
    #[error(transparent)]
    Doc(#[from] litchi_doc::Error),
    /// A `litchi-docx` error.
    #[cfg(feature = "word")]
    #[error(transparent)]
    Docx(#[from] litchi_docx::Error),
    /// A `litchi-xls` package error.
    #[cfg(feature = "sheet")]
    #[error(transparent)]
    Xls(#[from] litchi_xls::package::Error),
    /// A `litchi-xls` record-reader error.
    #[cfg(feature = "sheet")]
    #[error(transparent)]
    XlsReader(#[from] litchi_xls::Error),
    /// A `litchi-xlsx` error.
    #[cfg(feature = "sheet")]
    #[error(transparent)]
    Xlsx(#[from] litchi_xlsx::Error),
    /// A `litchi-xlsb` package error.
    #[cfg(feature = "sheet")]
    #[error(transparent)]
    Xlsb(#[from] litchi_xlsb::package::error::Error),
    /// A `litchi-ppt` error.
    #[cfg(feature = "slide")]
    #[error(transparent)]
    Ppt(#[from] litchi_ppt::Error),
    /// A `litchi-pptx` error.
    #[cfg(feature = "slide")]
    #[error(transparent)]
    Pptx(#[from] litchi_pptx::Error),
    /// A `litchi-odt`, `litchi-ods`, `litchi-odp` or `litchi-odf-common`
    /// error; the `OpenDocument` crates share one error type.
    #[cfg(any(feature = "odt", feature = "ods", feature = "legacy-odp"))]
    #[error(transparent)]
    Odf(#[from] litchi_odf_common::Error),
    /// A `litchi-rtf` error.
    #[cfg(feature = "rtf")]
    #[error(transparent)]
    Rtf(#[from] litchi_rtf::Error),
    /// An error assembling a compound file.
    #[error(transparent)]
    Cfb(#[from] litchi_cfb::OleError),
    /// A shared Litchi error (image codec, I/O or parsing helpers).
    #[error(transparent)]
    Core(#[from] litchi_core::Error),
}

impl LeafError {
    fn read_message(&self, format: FileFormat) -> std::borrow::Cow<'_, str> {
        #[cfg(feature = "odt")]
        if format == FileFormat::Odt
            && let Self::Odf(error @ litchi_odf_common::Error::Limit { .. }) = self
        {
            return error.to_string().into();
        }
        #[cfg(feature = "sheet")]
        if let Self::Xls(litchi_xls::package::Error::Reader(
            litchi_xls::Error::UnsupportedFeature(reason),
        )) = self
        {
            return reason.as_str().into();
        }
        format!("cannot read the {format:?} source").into()
    }
}

/// The error of a conversion.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum Error {
    /// The source is a password-protected OOXML package wrapped in OLE2.
    #[error("the source is encrypted and requires a password or decryption support")]
    PasswordRequired,
    /// The source format could not be recognized as a document this build
    /// converts.
    #[error("the source is not a recognized document of a format this build converts")]
    UnknownSource,
    /// The target path has no extension naming a supported format.
    #[error("cannot infer the target format from {}", path.display())]
    UnknownTarget {
        /// The target path.
        path: PathBuf,
    },
    /// No converter exists for the pair.
    #[error("no converter from {from:?} to {to:?}: {reason:?}")]
    Unsupported {
        /// The source format.
        from: FileFormat,
        /// The target format.
        to: FileFormat,
        /// Why.
        reason: Unsupported,
    },
    /// The source could not be read by its leaf crate.
    #[error("{}", .source.read_message(*.format))]
    Read {
        /// The source format.
        format: FileFormat,
        /// The leaf crate's error.
        #[source]
        source: LeafError,
    },
    /// The target could not be built or serialized by its leaf crate.
    #[error("cannot write the {format:?} target")]
    Write {
        /// The target format.
        format: FileFormat,
        /// The leaf crate's error.
        #[source]
        source: LeafError,
    },
    /// A construct would be degraded or dropped under
    /// [`OnLoss::Fail`](crate::OnLoss::Fail).
    #[error("conversion refused a loss: {finding}")]
    LossRefused {
        /// The construct that would have been lost.
        finding: Box<Finding>,
    },
    /// A conversion ceiling was exceeded.
    #[error("{limit:?} limit exceeded: {observed} > {maximum}")]
    LimitExceeded {
        /// The ceiling.
        limit: LimitKind,
        /// The observed amount.
        observed: u64,
        /// The ceiling's value.
        maximum: u64,
    },
    /// The shared [`Budget`](litchi_core::Budget) refused a charge.
    #[error(transparent)]
    Budget(#[from] litchi_core::ResourceLimit),
    /// A file could not be read or written.
    #[error("I/O error on {}", path.display())]
    Io {
        /// The file.
        path: PathBuf,
        /// The I/O error.
        #[source]
        source: std::io::Error,
    },
}

#[cfg_attr(
    not(any(feature = "word", feature = "sheet", feature = "slide")),
    allow(
        dead_code,
        reason = "only the family converters read and write leaf packages"
    )
)]
impl Error {
    /// An [`Error::Read`] for `format`.
    pub(crate) fn read(format: FileFormat, source: impl Into<LeafError>) -> Self {
        Self::Read {
            format,
            source: source.into(),
        }
    }

    /// An [`Error::Write`] for `format`.
    pub(crate) fn write(format: FileFormat, source: impl Into<LeafError>) -> Self {
        Self::Write {
            format,
            source: source.into(),
        }
    }

    /// An [`Error::Unsupported`] with [`Unsupported::NotImplemented`].
    #[allow(
        dead_code,
        reason = "only the stubs of enabled families construct it; each disappears as its converter lands"
    )]
    pub(crate) const fn not_implemented(from: FileFormat, to: FileFormat) -> Self {
        Self::Unsupported {
            from,
            to,
            reason: Unsupported::NotImplemented,
        }
    }
}
