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

use crate::convert::write_limited;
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
    audit_source_doc_shape(source, &document, &mut recorder)?;
    prepare_images(&mut document, &mut recorder)?;
    // A part too large for the package's own reader is refused here, as
    // `litchi_docx::Error::ComposeLimit`, before any output exists.
    let compose_options = litchi_docx::compose::Options::new()
        .max_xml_attributes(recorder.options().limits.max_xml_attributes)
        .map_err(|error| Error::write(FileFormat::Docx, error))?;
    let written = litchi_docx::compose::write_with_options(&document, compose_options)
        .map_err(|error| Error::write(FileFormat::Docx, error))?;
    bridge::record(&written.notices, &mut recorder)?;
    audit_compose_shape(&document, &written.package, &mut recorder)?;
    Ok(recorder.finish(written.package))
}

fn audit_source_doc_shape(
    package: &litchi_doc::Package,
    target: &model::Document,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    let source = package.document();
    for story in [Story::Main, Story::Footnote, Story::Endnote, Story::Comment] {
        let target_content = compose_story_content(target, story);
        let source_story = match story {
            Story::Main => litchi_doc::body_text::Story::Main,
            Story::Footnote => litchi_doc::body_text::Story::Footnote,
            Story::Endnote => litchi_doc::body_text::Story::Endnote,
            Story::Comment => litchi_doc::body_text::Story::Comment,
            _ => continue,
        };
        record_text_loss(
            story,
            doc_story_content(&source, source_story),
            target_content,
            recorder,
        )?;
    }
    let source_header_footer = doc_story_content(&source, litchi_doc::body_text::Story::Header);
    let mut target_header_footer = compose_header_footer_content(target, Story::Header);
    target_header_footer.push_str(&compose_header_footer_content(target, Story::Footer));
    record_text_loss(
        Story::Header,
        source_header_footer,
        target_header_footer,
        recorder,
    )?;
    record_text_loss(
        Story::TextBox,
        doc_main_textbox_content(&source),
        compose_main_textbox_content(target),
        recorder,
    )?;
    record_text_loss(
        Story::TextBox,
        doc_header_textbox_content(&source),
        compose_header_textbox_content(target),
        recorder,
    )?;
    Ok(())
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
        litchi_docx::compose::read_with_limits(source, &recorder.options().equation_limits)
            .map_err(|error| Error::read(FileFormat::Docx, error))?;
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
    let (target, notices) =
        litchi_docx::compose::read_with_limits(package, &recorder.options().equation_limits)
            .map_err(|error| Error::read(FileFormat::Docx, error))?;
    bridge::record(&notices, recorder)?;
    for story in [Story::Main, Story::Footnote, Story::Endnote, Story::Comment] {
        record_text_loss(
            story,
            compose_story_content(source, story),
            compose_story_content(&target, story),
            recorder,
        )?;
    }
    for story in [Story::Header, Story::Footer] {
        record_text_loss(
            story,
            compose_header_footer_content(source, story),
            compose_header_footer_content(&target, story),
            recorder,
        )?;
    }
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
        let source_content = compose_story_content(source, story);
        let target_story = match story {
            Story::Main => litchi_doc::body_text::Story::Main,
            Story::Footnote => litchi_doc::body_text::Story::Footnote,
            Story::Endnote => litchi_doc::body_text::Story::Endnote,
            Story::Comment => litchi_doc::body_text::Story::Comment,
            _ => continue,
        };
        record_text_loss(
            story,
            source_content,
            doc_story_content(&document, target_story),
            recorder,
        )?;
    }
    let mut source_header_footer = compose_header_footer_content(source, Story::Header);
    source_header_footer.push_str(&compose_header_footer_content(source, Story::Footer));
    record_text_loss(
        Story::Header,
        source_header_footer,
        doc_story_content(&document, litchi_doc::body_text::Story::Header),
        recorder,
    )?;
    record_text_loss(
        Story::TextBox,
        compose_main_textbox_content(source),
        doc_main_textbox_content(&document),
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
    source: String,
    target: String,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if source != target {
        recorder.degraded(
            Category::Text,
            Location::Paragraph { story, index: 0 },
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

fn compose_story_content(document: &model::Document, story: Story) -> String {
    let blocks = match story {
        Story::Main => &document.body,
        Story::Footnote => {
            return document
                .footnotes
                .iter()
                .fold(String::new(), |mut content, note| {
                    content.push_str(&compose_blocks_content(&note.blocks, false));
                    content
                });
        },
        Story::Endnote => {
            return document
                .endnotes
                .iter()
                .fold(String::new(), |mut content, note| {
                    content.push_str(&compose_blocks_content(&note.blocks, false));
                    content
                });
        },
        Story::Comment => {
            return document
                .comments
                .iter()
                .fold(String::new(), |mut content, comment| {
                    content.push_str(&compose_blocks_content(&comment.blocks, false));
                    content
                });
        },
        _ => return String::new(),
    };
    compose_blocks_content(blocks, true)
}

fn compose_header_footer_content(document: &model::Document, story: Story) -> String {
    let mut content = String::new();
    for section in &document.sections {
        let set = match story {
            Story::Header => &section.headers,
            Story::Footer => &section.footers,
            _ => continue,
        };
        for blocks in [&set.default, &set.first, &set.even].into_iter().flatten() {
            content.push_str(&compose_blocks_content(blocks, false));
        }
    }
    content
}

fn compose_blocks_content(blocks: &[model::Block], main_story: bool) -> String {
    let mut content = String::new();
    let mut in_field_code = Vec::new();
    append_model_blocks(blocks, main_story, &mut in_field_code, &mut content);
    content
}

fn append_model_blocks(
    blocks: &[model::Block],
    main_story: bool,
    in_field_code: &mut Vec<bool>,
    content: &mut String,
) {
    for block in blocks {
        match block {
            model::Block::Paragraph(paragraph) => {
                for inline in &paragraph.inlines {
                    match inline {
                        model::Inline::FieldBegin(_) => in_field_code.push(true),
                        model::Inline::FieldSeparator(_) => {
                            if let Some(code) = in_field_code.last_mut() {
                                *code = false;
                            }
                        },
                        model::Inline::FieldEnd(_) => {
                            in_field_code.pop();
                        },
                        model::Inline::Text { text, .. } => {
                            if !in_field_code.iter().any(|code| *code) {
                                content.push_str(text);
                            }
                        },
                        model::Inline::Tab(_) if !in_field_code.iter().any(|code| *code) => {
                            content.push('\t');
                        },
                        model::Inline::NoBreakHyphen(_)
                            if !in_field_code.iter().any(|code| *code) =>
                        {
                            content.push('\u{2011}');
                        },
                        model::Inline::SoftHyphen(_) if !in_field_code.iter().any(|code| *code) => {
                            content.push('\u{ad}');
                        },
                        model::Inline::TextBox { text, .. }
                            if !in_field_code.iter().any(|code| *code) =>
                        {
                            if main_story {
                                // Main-story text boxes are compared through their
                                // dedicated textbox story below.
                            } else {
                                content.push_str(text);
                            }
                        },
                        _ => {},
                    }
                }
            },
            model::Block::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        append_model_blocks(&cell.blocks, main_story, in_field_code, content);
                    }
                }
            },
        }
    }
}

fn doc_story_content(
    document: &litchi_doc::Document,
    story: litchi_doc::body_text::Story,
) -> String {
    let mut content = String::new();
    match story {
        litchi_doc::body_text::Story::Footnote => {
            if let Ok(notes) = document.footnotes() {
                for note in notes {
                    append_doc_text(note.text(), &mut Vec::new(), &mut content);
                }
                return content;
            }
        },
        litchi_doc::body_text::Story::Endnote => {
            if let Ok(notes) = document.endnotes() {
                for note in notes {
                    append_doc_text(note.text(), &mut Vec::new(), &mut content);
                }
                return content;
            }
        },
        litchi_doc::body_text::Story::Comment => {
            if let Ok(comments) = document.comments() {
                for comment in comments {
                    append_doc_text(comment.text(), &mut Vec::new(), &mut content);
                }
                return content;
            }
        },
        _ => {},
    }
    let mut in_field_code = Vec::new();
    if let Ok(paragraphs) = document.story_paragraphs(story) {
        for paragraph in paragraphs {
            if let Ok(runs) = paragraph.runs() {
                for run in runs {
                    if run.properties().symbol.is_some() {
                        continue;
                    }
                    if let Ok(text) = run.text() {
                        append_doc_text(text, &mut in_field_code, &mut content);
                    }
                }
            }
        }
    }
    content
}

fn append_doc_text(text: &str, in_field_code: &mut Vec<bool>, content: &mut String) {
    for character in text.chars() {
        match character {
            '\u{13}' => in_field_code.push(true),
            '\u{14}' => {
                if let Some(code) = in_field_code.last_mut() {
                    *code = false;
                }
            },
            '\u{15}' => {
                in_field_code.pop();
            },
            '\u{1e}' if !in_field_code.iter().any(|code| *code) => content.push('\u{2011}'),
            '\u{1f}' if !in_field_code.iter().any(|code| *code) => content.push('\u{ad}'),
            '\u{9}' if !in_field_code.iter().any(|code| *code) => content.push('\t'),
            character if character >= ' ' && !in_field_code.iter().any(|code| *code) => {
                content.push(character);
            },
            _ => {},
        }
    }
}

fn compose_main_textbox_content(document: &model::Document) -> String {
    let mut content = String::new();
    append_model_textboxes(&document.body, &mut content);
    content
}

fn append_model_textboxes(blocks: &[model::Block], content: &mut String) {
    for block in blocks {
        match block {
            model::Block::Paragraph(paragraph) => {
                for inline in &paragraph.inlines {
                    if let model::Inline::TextBox { text, .. } = inline {
                        content.push_str(text);
                    }
                }
            },
            model::Block::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        append_model_textboxes(&cell.blocks, content);
                    }
                }
            },
        }
    }
}

fn doc_main_textbox_content(document: &litchi_doc::Document) -> String {
    document
        .text_boxes()
        .into_iter()
        .map(|textbox| textbox.text.trim_end_matches('\r').to_owned())
        .collect()
}

fn doc_header_textbox_content(document: &litchi_doc::Document) -> String {
    document
        .header_text_boxes()
        .into_iter()
        .map(|textbox| textbox.text.trim_end_matches('\r').to_owned())
        .collect()
}

fn compose_header_textbox_content(document: &model::Document) -> String {
    let mut content = String::new();
    for section in &document.sections {
        for set in [&section.headers, &section.footers] {
            for blocks in [&set.default, &set.first, &set.even].into_iter().flatten() {
                append_model_textboxes(blocks, &mut content);
            }
        }
    }
    content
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
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        (FileFormat::Docx, FileFormat::Doc) => {
            let package =
                litchi_docx::Package::from_bytes_with_options(input, docx_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            docx_to_doc(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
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

    #[test]
    fn text_audit_reports_short_drops_and_substitutions() {
        for (source, target) in [("A", ""), ("😀", ""), ("A", "B")] {
            let options = Options::new();
            let mut recorder = Recorder::new(&options);
            record_text_loss(
                Story::Main,
                source.to_owned(),
                target.to_owned(),
                &mut recorder,
            )
            .unwrap();
            let report = recorder.finish(()).report;
            assert_eq!(report.findings_in(Category::Text).count(), 1);

            let options = Options::new().on_loss(crate::OnLoss::Fail);
            let mut recorder = Recorder::new(&options);
            let error = record_text_loss(
                Story::Main,
                source.to_owned(),
                target.to_owned(),
                &mut recorder,
            )
            .expect_err("short authored text changes must be refused");
            assert!(matches!(error, Error::LossRefused { .. }));
        }
    }

    #[test]
    fn text_audit_ignores_word_control_markers() {
        let mut source = String::new();
        let mut target = String::new();
        let mut source_fields = Vec::new();
        let mut target_fields = Vec::new();
        append_doc_text(
            "\u{2}\u{5}\u{8}\u{13} FIELD \u{14}value\u{15}\u{1e}\u{1f}",
            &mut source_fields,
            &mut source,
        );
        append_doc_text("value\u{1e}\u{1f}", &mut target_fields, &mut target);
        assert_eq!(source, target);
    }
}
