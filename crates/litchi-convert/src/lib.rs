//! Conversion within the Word, Excel and PowerPoint document families.
//!
//! Each family feature (`word`, `sheet` or `slide`) enables `images` for
//! picture conversion. Both `word` and `slide` also enable `equations`.
//! Enable these media features directly to configure their limits on
//! [`Options`] without enabling a family.
//!
//! The features `odt` and `rtf` (word), `ods` (sheet) and `odp` (slide) add the
//! `OpenDocument` and RTF formats to the recognized sources, targets and
//! pairs of their family. The narrower `legacy-odp` feature enables text
//! export from `PowerPoint` 4.0 and 95 without enabling ODP input or other
//! ODP conversion pairs. With `odt`, DOC and DOCX can be converted to ODT,
//! and with `ods`, XLS, XLSX and XLSB to ODS. Ordinary conversions awaiting
//! an adapter return [`Unsupported::NotImplemented`]. With [`OnLoss::Fail`],
//! enabled ODS imports and conversions to or from ODP instead return
//! [`Error::LossRefused`] before reading the document. A converter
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
#[cfg(feature = "rtf-equations")]
#[doc(hidden)]
pub mod rtf_equation;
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
    Category, ChartFeature, Converted, Finding, ImageKind, Location, PropertyGroup, Reason, Report,
    Severity, ShapeContainer, Story, TargetLimit,
};

/// Integration with the unified file handle. Callers must check the source and
/// target as `check_pair` does and enforce the input byte limit. They must charge
/// the shared budget for input bytes before dispatch and output bytes on success.
#[doc(hidden)]
#[cfg(any(feature = "word", feature = "sheet", feature = "slide"))]
pub mod opened {
    use super::{Converted, Error, FileFormat, Options, Result, Unsupported};
    use crate::convert::write_limited;

    /// A native source admitted under the converter's reader policy.
    pub enum Package<'a> {
        /// A Word document.
        #[cfg(feature = "word")]
        Doc(&'a litchi_doc::Package),
        /// An Excel workbook with an eager BIFF reader.
        #[cfg(feature = "sheet")]
        Xls(&'a litchi_xls::Package),
        /// A PowerPoint 97 or later presentation.
        #[cfg(feature = "slide")]
        Ppt(&'a litchi_ppt::Package),
        /// An Office Open XML Word document.
        #[cfg(feature = "word")]
        Docx(&'a litchi_docx::Package),
        /// An Office Open XML workbook.
        #[cfg(feature = "sheet")]
        Xlsx(&'a litchi_xlsx::Package),
        /// A binary Excel workbook in an OPC package.
        #[cfg(feature = "sheet")]
        Xlsb(&'a litchi_xlsb::Package),
        /// An Office Open XML presentation.
        #[cfg(feature = "slide")]
        Pptx(&'a litchi_pptx::Package),
        /// A PowerPoint 4 or 95 presentation.
        #[cfg(feature = "slide")]
        PowerPoint95(&'a litchi_ppt::powerpoint95::Presentation),
    }

    impl Package<'_> {
        fn format(&self) -> FileFormat {
            match self {
                #[cfg(feature = "word")]
                Self::Docx(_) => FileFormat::Docx,
                #[cfg(feature = "sheet")]
                Self::Xlsx(_) => FileFormat::Xlsx,
                #[cfg(feature = "sheet")]
                Self::Xlsb(_) => FileFormat::Xlsb,
                #[cfg(feature = "slide")]
                Self::Pptx(_) => FileFormat::Pptx,
                #[cfg(feature = "word")]
                Self::Doc(_) => FileFormat::Doc,
                #[cfg(feature = "sheet")]
                Self::Xls(_) => FileFormat::Xls,
                #[cfg(feature = "slide")]
                Self::Ppt(_) | Self::PowerPoint95(_) => FileFormat::Ppt,
            }
        }

        /// Converts the admitted source and bounds publication of the output.
        pub fn convert(self, target: FileFormat, options: &Options) -> Result<Converted<Vec<u8>>> {
            macro_rules! publish {
                ($converted:expr) => {
                    $converted?.try_map(|output| {
                        write_limited(
                            options,
                            |sink| output.write_to(sink),
                            |error| Error::write(target, error),
                        )
                    })
                };
            }
            if options.upgrade_biff8 {
                #[cfg(feature = "sheet")]
                if let (Self::Xls(book), FileFormat::Xls) = (&self, target) {
                    let upgraded = book
                        .upgrade_to_biff8()
                        .map_err(|error| Error::read(target, error))?;
                    return crate::sheet::upgrade::finish(upgraded, options);
                }
                return Err(Error::Unsupported {
                    from: self.format(),
                    to: target,
                    reason: Unsupported::Biff8UpgradeRequiresXls,
                });
            }
            match (self, target) {
                #[cfg(feature = "word")]
                (Self::Doc(doc), FileFormat::Docx) => {
                    publish!(crate::word::doc_to_docx(doc, options))
                },
                #[cfg(feature = "odt")]
                (Self::Doc(doc), FileFormat::Odt) => {
                    crate::word::convert_open_doc(doc, target, options)
                },
                #[cfg(feature = "rtf")]
                (Self::Doc(doc), FileFormat::Rtf) => {
                    crate::word::convert_open_doc(doc, target, options)
                },
                #[cfg(feature = "sheet")]
                (Self::Xls(book), FileFormat::Xlsb) => {
                    publish!(crate::sheet::xls_to_xlsb(book, options))
                },
                #[cfg(feature = "sheet")]
                (Self::Xls(book), FileFormat::Xlsx) => {
                    crate::sheet::xls_to_xlsx_bytes(book, options)
                },
                #[cfg(feature = "slide")]
                (Self::Ppt(ppt), FileFormat::Pptx) => {
                    publish!(crate::slide::ppt_to_pptx(ppt, options))
                },
                #[cfg(feature = "slide")]
                (Self::PowerPoint95(ppt), FileFormat::Pptx) => {
                    crate::slide::legacy_pptx_bytes(ppt, options)
                },
                #[cfg(feature = "legacy-odp")]
                (Self::PowerPoint95(ppt), FileFormat::Odp) => {
                    crate::slide::legacy_odp::convert(ppt, options)
                },
                #[cfg(feature = "word")]
                (Self::Docx(doc), FileFormat::Doc) => {
                    publish!(crate::word::docx_to_doc(doc, options))
                },
                #[cfg(feature = "sheet")]
                (Self::Xlsx(book), FileFormat::Xlsb) => {
                    publish!(crate::sheet::xlsx_to_xlsb(book, options))
                },
                #[cfg(feature = "sheet")]
                (Self::Xlsx(book), FileFormat::Xls) => {
                    crate::sheet::xlsx_to_xls_bytes(book, options)
                },
                #[cfg(feature = "sheet")]
                (Self::Xlsb(book), FileFormat::Xlsx) => {
                    publish!(crate::sheet::xlsb_to_xlsx(book, options))
                },
                #[cfg(feature = "sheet")]
                (Self::Xlsb(book), FileFormat::Xls) => {
                    publish!(crate::sheet::xlsb_to_xls(book, options))
                },
                #[cfg(feature = "slide")]
                (Self::Pptx(ppt), FileFormat::Ppt) => {
                    publish!(crate::slide::pptx_to_ppt(ppt, options))
                },
                (source, to) => Err(Error::Unsupported {
                    from: source.format(),
                    to,
                    reason: Unsupported::NotAPair,
                }),
            }
        }
    }
}
