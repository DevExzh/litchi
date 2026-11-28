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
use crate::report::{Category, Converted, Location, Reason, Recorder, Story};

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
    for story in [Story::Main, Story::Footnote, Story::Endnote, Story::Comment] {
        record_text_loss(
            story,
            compose_story_text(source, story),
            compose_story_text(&target, story),
            recorder,
        )?;
    }
    let source_header = compose_header_footer_text(source);
    let target_header = compose_header_footer_text(&target);
    record_text_loss(Story::Header, source_header, target_header, recorder)?;
    if target.sections.len() < source.sections.len() {
        recorder.degraded(
            Category::Sections,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if target.footnotes.len() < source.footnotes.len()
        || target.endnotes.len() < source.endnotes.len()
    {
        recorder.degraded(
            Category::FootnotesEndnotes,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if target.comments.len() < source.comments.len() {
        recorder.degraded(
            Category::Comments,
            Location::Document,
            Reason::NotRepresentable,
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
    for story in [Story::Main, Story::Footnote, Story::Endnote, Story::Comment] {
        let source_len = compose_story_text(source, story);
        let target_story = match story {
            Story::Main => litchi_doc::body_text::Story::Main,
            Story::Footnote => litchi_doc::body_text::Story::Footnote,
            Story::Endnote => litchi_doc::body_text::Story::Endnote,
            Story::Comment => litchi_doc::body_text::Story::Comment,
            _ => continue,
        };
        record_text_loss(
            story,
            source_len,
            doc_story_text(&document, target_story),
            recorder,
        )?;
    }
    record_text_loss(
        Story::Header,
        compose_header_footer_text(source),
        doc_story_text(&document, litchi_doc::body_text::Story::Header),
        recorder,
    )?;
    if document.sections().len() < source.sections.len() {
        recorder.degraded(
            Category::Sections,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if document.footnote_count() + document.endnote_count()
        < source.footnotes.len() + source.endnotes.len()
    {
        recorder.degraded(
            Category::FootnotesEndnotes,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if document.comment_count() < source.comments.len() {
        recorder.degraded(
            Category::Comments,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

fn record_text_loss(
    story: Story,
    source: usize,
    target: usize,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if source > target && source - target > 2 {
        recorder.degraded(
            Category::Text,
            Location::Paragraph { story, index: 0 },
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

fn compose_story_text(document: &model::Document, story: Story) -> usize {
    let blocks = match story {
        Story::Main => &document.body,
        Story::Footnote => {
            return document
                .footnotes
                .iter()
                .map(|n| compose_blocks_text(&n.blocks))
                .sum();
        },
        Story::Endnote => {
            return document
                .endnotes
                .iter()
                .map(|n| compose_blocks_text(&n.blocks))
                .sum();
        },
        Story::Comment => {
            return document
                .comments
                .iter()
                .map(|n| compose_blocks_text(&n.blocks))
                .sum();
        },
        _ => return 0,
    };
    compose_blocks_text(blocks)
}

fn compose_header_footer_text(document: &model::Document) -> usize {
    document
        .sections
        .iter()
        .map(|section| {
            [&section.headers, &section.footers]
                .into_iter()
                .map(|set| {
                    [&set.default, &set.first, &set.even]
                        .into_iter()
                        .flatten()
                        .map(|blocks| compose_blocks_text(blocks))
                        .sum::<usize>()
                })
                .sum::<usize>()
        })
        .sum::<usize>()
}

fn compose_blocks_text(blocks: &[model::Block]) -> usize {
    blocks
        .iter()
        .map(|block| match block {
            model::Block::Paragraph(paragraph) => paragraph
                .inlines
                .iter()
                .map(|inline| match inline {
                    model::Inline::Text { text, .. }
                    | model::Inline::FieldCode { code: text, .. } => text.encode_utf16().count(),
                    model::Inline::Symbol { .. }
                    | model::Inline::Tab(_)
                    | model::Inline::Break { .. } => 1,
                    model::Inline::Equation { .. } => 1,
                    model::Inline::TextBox { text, .. } => text.encode_utf16().count(),
                    _ => 0,
                })
                .sum::<usize>(),
            model::Block::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| row.cells.iter())
                .map(|cell| compose_blocks_text(&cell.blocks))
                .sum::<usize>(),
        })
        .sum()
}

fn doc_story_text(document: &litchi_doc::Document, story: litchi_doc::body_text::Story) -> usize {
    document
        .story_paragraphs(story)
        .map(|paragraphs| {
            paragraphs
                .iter()
                .filter_map(|p| p.text().ok())
                .map(|text| text.encode_utf16().count())
                .sum::<usize>()
        })
        .unwrap_or(0)
}

/// Re-encodes every picture a DOCX package cannot hold, or empties it so
/// the writer leaves it out; each is reported.
fn prepare_images(document: &mut model::Document, recorder: &mut Recorder<'_>) -> Result<()> {
    for (index, image) in document.images.iter_mut().enumerate() {
        let kind = bridge::report_kind(image.kind);
        let location = Location::Image { index };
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
