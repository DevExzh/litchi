//! DOC <-> DOCX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

#![allow(dead_code, reason = "the DOCX to DOC direction uses the rest as it lands")]

mod from_doc;
mod lang;
mod model;
mod to_docx;
mod vocab;

use litchi_core::FileFormat;

use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

/// Converts a DOC document into a DOCX package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn doc_to_docx(
    source: &litchi_doc::Package,
    options: &Options,
) -> Result<Converted<litchi_docx::Package>> {
    let mut recorder = Recorder::new(options);
    let document = from_doc::read(source, &mut recorder)?;
    let package = to_docx::write(&document, &mut recorder)?;
    Ok(recorder.finish(package))
}

/// Converts a DOCX package into a DOC document.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn docx_to_doc(
    source: &litchi_docx::Package,
    options: &Options,
) -> Result<Converted<litchi_doc::Package>> {
    let _ = (source, options);
    Err(Error::not_implemented(FileFormat::Docx, FileFormat::Doc))
}

/// Reads `input` as `source`, converts it and serializes it as `target`.
pub(crate) fn convert_bytes(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    match (source, target) {
        (FileFormat::Doc, FileFormat::Docx) => {
            let package = litchi_doc::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            doc_to_docx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Docx, FileFormat::Doc) => {
            let package = litchi_docx::Package::from_bytes(input)
                .map_err(|error| Error::read(source, error))?;
            docx_to_doc(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        _ => Err(Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::NotAPair,
        }),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn assert_not_implemented<T>(result: Result<T>, from: FileFormat, to: FileFormat) {
        assert!(matches!(
            result,
            Err(Error::Unsupported { from: f, to: t, reason: Unsupported::NotImplemented })
                if f == from && t == to
        ));
    }

    #[test]
    fn doc_to_docx_is_not_implemented_yet() {
        let source = litchi_doc::Package::new().unwrap();
        assert_not_implemented(
            doc_to_docx(&source, &Options::new()),
            FileFormat::Doc,
            FileFormat::Docx,
        );
    }

    #[test]
    fn docx_to_doc_is_not_implemented_yet() {
        let source = litchi_docx::Package::new().unwrap();
        assert_not_implemented(
            docx_to_doc(&source, &Options::new()),
            FileFormat::Docx,
            FileFormat::Doc,
        );
    }
}
