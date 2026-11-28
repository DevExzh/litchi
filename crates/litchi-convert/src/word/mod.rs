//! DOC <-> DOCX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod bridge;
mod from_doc;
mod to_doc;

/// The neutral word-processing model: the leaf crate's composition model.
mod model {
    pub(crate) use litchi_docx::compose::*;
}

use litchi_core::FileFormat;

use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

fn bounded_usize(value: u64) -> Result<usize> {
    usize::try_from(value).map_err(|_| {
        Error::read(
            FileFormat::Doc,
            litchi_doc::Error::InvalidFormat(
                "reopen limit exceeds the platform addressable range".to_owned(),
            ),
        )
    })
}

fn doc_open_options(options: &Options) -> Result<litchi_doc::OpenOptions> {
    let limits = &options.reopen_limits;
    let limits = litchi_doc::SourceLimits::builder()
        .max_input_bytes(bounded_usize(limits.max_input_bytes)?)
        .map_err(|error| Error::read(FileFormat::Doc, error))?
        .max_entry_bytes(bounded_usize(limits.max_entry_bytes)?)
        .map_err(|error| Error::read(FileFormat::Doc, error))?
        .max_aggregate_bytes(bounded_usize(limits.max_aggregate_bytes)?)
        .map_err(|error| Error::read(FileFormat::Doc, error))?
        .build()
        .map_err(|error| Error::read(FileFormat::Doc, error))?;
    Ok(litchi_doc::OpenOptions::default().source_limits(limits))
}

fn docx_open_options(options: &Options) -> Result<litchi_docx::OpenOptions> {
    let limits = &options.reopen_limits;
    let limits = litchi_docx::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)
        .map_err(|error| Error::read(FileFormat::Docx, litchi_docx::Error::from(error)))?
        .max_entry_bytes(limits.max_entry_bytes)
        .map_err(|error| Error::read(FileFormat::Docx, litchi_docx::Error::from(error)))?
        .max_aggregate_bytes(limits.max_aggregate_bytes)
        .map_err(|error| Error::read(FileFormat::Docx, litchi_docx::Error::from(error)))?
        .build()
        .map_err(|error| Error::read(FileFormat::Docx, litchi_docx::Error::from(error)))?;
    Ok(litchi_docx::OpenOptions::default().source_limits(limits))
}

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
    let mut document = from_doc::read(source, &mut recorder)?;
    prepare_images(&mut document, &mut recorder)?;
    // A part too large for the package's own reader is refused here, as
    // `litchi_docx::Error::ComposeLimit`, before any output exists.
    let written = litchi_docx::compose::write(&document)
        .map_err(|error| Error::write(FileFormat::Docx, error))?;
    bridge::record(&written.notices, &mut recorder)?;
    audit_compose_shape(&document, &written.package, &mut recorder)?;
    Ok(recorder.finish(written.package))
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
    let mut recorder = Recorder::new(options);
    let (document, notices) =
        litchi_docx::compose::read(source).map_err(|error| Error::read(FileFormat::Docx, error))?;
    bridge::record(&notices, &mut recorder)?;
    bridge::count(&document, &mut recorder);
    let package = to_doc::write(&document, &mut recorder)?;
    audit_doc_shape(&document, &package, &mut recorder)?;
    Ok(recorder.finish(package))
}

fn audit_compose_shape(
    source: &model::Document,
    package: &litchi_docx::Package,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    let (target, notices) = litchi_docx::compose::read(package)
        .map_err(|error| Error::read(FileFormat::Docx, error))?;
    bridge::record(&notices, recorder)?;
    if target.sections.len() < source.sections.len() {
        recorder.degraded(
            crate::report::Category::Sections,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    if target.footnotes.len() < source.footnotes.len()
        || target.endnotes.len() < source.endnotes.len()
    {
        recorder.degraded(
            crate::report::Category::FootnotesEndnotes,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    if target.comments.len() < source.comments.len() {
        recorder.degraded(
            crate::report::Category::Comments,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

fn audit_doc_shape(
    source: &model::Document,
    package: &litchi_doc::Package,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    let document = package.document();
    if document.sections().len() < source.sections.len() {
        recorder.degraded(
            crate::report::Category::Sections,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    if document.footnote_count() + document.endnote_count()
        < source.footnotes.len() + source.endnotes.len()
    {
        recorder.degraded(
            crate::report::Category::FootnotesEndnotes,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    if document.comment_count() < source.comments.len() {
        recorder.degraded(
            crate::report::Category::Comments,
            crate::report::Location::Document,
            crate::report::Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

/// Re-encodes every picture a DOCX package cannot hold, or empties it so
/// the writer leaves it out; each is reported.
fn prepare_images(document: &mut model::Document, recorder: &mut Recorder<'_>) -> Result<()> {
    for (index, image) in document.images.iter_mut().enumerate() {
        let kind = bridge::report_kind(image.kind);
        let location = crate::report::Location::Image { index };
        let prepared = crate::shared::image::prepare(
            &image.bytes,
            kind,
            FileFormat::Docx,
            location,
            recorder,
        )?;
        match prepared {
            Some(picture) => {
                let new_kind = bridge::model_kind(picture.kind);
                if let std::borrow::Cow::Owned(bytes) = picture.bytes {
                    image.bytes = bytes;
                }
                image.kind = new_kind;
            },
            None => {
                image.bytes.clear();
                image.kind = model::ImageKind::Other;
            },
        }
    }
    Ok(())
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
            let package =
                litchi_doc::Package::from_bytes_with_options(input, doc_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            doc_to_docx(&package, options)?.try_map(|output| {
                output
                    .to_bytes()
                    .map_err(|error| Error::write(target, error))
            })
        },
        (FileFormat::Docx, FileFormat::Doc) => {
            let package =
                litchi_docx::Package::from_bytes_with_options(input, docx_open_options(options)?)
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

    #[test]
    fn empty_doc_converts_to_docx() {
        let source = litchi_doc::Package::new().unwrap();
        let converted = doc_to_docx(&source, &Options::new()).unwrap();
        assert!(converted.output.document().is_ok());
    }

    #[test]
    fn empty_docx_converts_to_doc() {
        let source = litchi_docx::Package::new().unwrap();
        let converted = docx_to_doc(&source, &Options::new()).unwrap();
        let bytes = converted.output.to_bytes().unwrap();
        assert!(litchi_doc::Package::from_bytes(&bytes).is_ok());
    }

    #[test]
    fn reopen_limits_reach_the_doc_reader() {
        let source = litchi_doc::Package::new().unwrap();
        let bytes = source.to_bytes().unwrap();
        let options = Options::new().reopen_limits(crate::ReopenLimits::new().max_entry_bytes(1));
        let error = convert_bytes(FileFormat::Doc, FileFormat::Docx, &bytes, &options)
            .expect_err("the selected DOC entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Doc,
                ..
            }
        ));
    }

    #[test]
    fn reopen_limits_reach_the_docx_reader() {
        let source = litchi_docx::Package::new().unwrap();
        let bytes = source.to_bytes().unwrap();
        let options = Options::new().reopen_limits(crate::ReopenLimits::new().max_entry_bytes(1));
        let error = convert_bytes(FileFormat::Docx, FileFormat::Doc, &bytes, &options)
            .expect_err("the selected DOCX entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Docx,
                ..
            }
        ));
    }
}
