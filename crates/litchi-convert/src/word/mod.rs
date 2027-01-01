//! DOC <-> DOCX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod bridge;
mod cascade;
#[cfg(any(feature = "rtf", feature = "odt"))]
mod cells;
#[cfg(any(feature = "rtf", feature = "odt"))]
mod direction;
#[cfg(any(feature = "rtf", feature = "odt"))]
mod equivalence;
mod from_doc;
#[cfg(any(feature = "rtf", feature = "odt"))]
mod highlight;
mod loss;
mod note_order;
#[cfg(feature = "odt")]
mod odt;
#[cfg(any(feature = "odt", feature = "rtf"))]
mod picture;
#[cfg(any(feature = "odt", feature = "rtf"))]
mod retained;
#[cfg(any(feature = "odt", feature = "rtf"))]
mod revision;
#[cfg(feature = "rtf")]
mod rtf;
mod table_format;
mod table_text;
mod to_doc;
#[cfg(any(feature = "odt", feature = "rtf"))]
mod verified;

/// The neutral word-processing model: the leaf crate's composition model.
mod model {
    pub(crate) use litchi_docx::compose::*;
    pub(crate) type Composition = (Document, CompositionResources);
}

use litchi_core::FileFormat;

use crate::convert::write_limited;
use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Category, Converted, Location, Reason, Recorder, Story};

/// [MS-OSHARED] 2.3.3.2.3.2 gives these dictionary names specific
/// representations or semantics. A scalar custom property cannot claim
/// them, even when it happens to have the same storage type.
fn reserved_custom_name(name: &str) -> bool {
    use litchi_ole_common::property_set::user_defined::{HYPERLINKS, LINK_BASE};
    const NAMES: &[&str] = &[
        "_PID_GUID",
        LINK_BASE,
        HYPERLINKS,
        "_MarkAsFinal",
        "Microsoft Theme",
        "Presentation",
        "SlideDescription",
        "_AllowSignedDocumentWithoutReadOnly",
        "_TemplateID",
        "_SourceUrl",
        "_CheckOutSrcUrl",
        "_LiveCopyIndex",
        "Solution ID",
        "Solution URL",
        "Solution Template ID",
        "Other Solution ID",
        "_ReviewCycleID",
        "_TentativeReviewCycleID",
        "_ReviewingToolsShownOnce",
        "_NewReviewCycle",
        "_AuthorEmail",
        "_AuthorEmailDisplayName",
        "_EmailSubject",
        "_AdHocReviewCycleID",
        "_PreviousAdHocReviewCycleID",
    ];
    const SEGMENTED: &[&str] = &[
        "_SharedFileIndex",
        "_AssemblyLocation",
        "_AssemblyFile",
        "_EmailStoreID",
        "_EmailEntryID",
    ];
    NAMES
        .iter()
        .any(|reserved| name.eq_ignore_ascii_case(reserved))
        || SEGMENTED.iter().any(|root| {
            name.split_at_checked(root.len())
                .is_some_and(|(prefix, suffix)| {
                    prefix.eq_ignore_ascii_case(root)
                        && suffix.bytes().all(|byte| byte.is_ascii_digit())
                })
        })
}

#[cfg(any(feature = "odt", feature = "rtf"))]
fn inline_props(inline: &model::Inline) -> Option<&model::RunProps> {
    inline.run_properties()
}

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
    let (document, text) = from_doc::read(source, &mut recorder, true)?;
    audit_source_doc_shape(source, &document.0, text, &mut recorder)?;
    let package = write_docx(document, &mut recorder)?;
    Ok(recorder.finish(package))
}

fn write_docx(
    (mut document, mut resources): model::Composition,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_docx::Package> {
    prepare_images(&mut document, &resources, recorder)?;
    // A part too large for the package's own reader is refused here, as
    // `litchi_docx::Error::ComposeLimit`, before any output exists.
    let compose_options = litchi_docx::compose::Options::new()
        .max_xml_attributes(recorder.options().limits.max_xml_attributes)
        .map_err(|error| Error::write(FileFormat::Docx, error))?;
    let written =
        match litchi_docx::compose::write_with_resources(&document, compose_options, &resources) {
            Err(litchi_docx::Error::FontLimit {
                kind: litchi_docx::font::LimitKind::XmlAttributeBytes,
                actual,
                maximum,
            }) if !resources.font_faces.is_empty() => {
                recorder.degraded(
                    Category::Fonts,
                    Location::Document,
                    Reason::ExceedsTargetLimit {
                        limit: crate::report::TargetLimit::RecordSize,
                        value: actual as u64,
                        maximum: maximum as u64,
                    },
                )?;
                fit_font_table(&mut resources.font_faces)?;
                litchi_docx::compose::write_with_resources(&document, compose_options, &resources)
            },
            result => result,
        }
        .map_err(|error| Error::write(FileFormat::Docx, error))?;
    bridge::record(&written.notices, recorder)?;
    audit_compose_shape(document, &written.package, recorder)?;
    Ok(written.package)
}

// Font names are part of the runs. Only the optional classification and
// substitution table is trimmed when its own attribute budget is exhausted.
fn fit_font_table(table: &mut litchi_docx::font::Table) -> Result<()> {
    use litchi_docx::font::{Conformance, LimitKind, Limits};
    let mut accepted = 0;
    let mut rejected = table.len();
    while accepted + 1 < rejected {
        let count = accepted + (rejected - accepted) / 2;
        let mut candidate = table.clone();
        while candidate.len() > count {
            candidate
                .remove(candidate.len() - 1)
                .map_err(|e| Error::write(FileFormat::Docx, e))?;
        }
        match candidate.xml(Conformance::Transitional, &Limits::DEFAULT) {
            Ok(_) => accepted = count,
            Err(litchi_docx::Error::FontLimit {
                kind: LimitKind::XmlAttributeBytes,
                ..
            }) => rejected = count,
            Err(error) => return Err(Error::write(FileFormat::Docx, error)),
        }
    }
    while table.len() > accepted {
        table
            .remove(table.len() - 1)
            .map_err(|e| Error::write(FileFormat::Docx, e))?;
    }
    Ok(())
}

#[cfg(any(feature = "odt", feature = "rtf"))]
fn read_doc(
    package: &litchi_doc::Package,
    recorder: &mut Recorder<'_>,
) -> Result<model::Composition> {
    let (model, main_source_text) = from_doc::read(package, recorder, false)?;
    audit_source_doc_shape(package, &model.0, main_source_text, recorder)?;
    Ok(model)
}

fn audit_source_doc_shape(
    package: &litchi_doc::Package,
    target: &model::Document,
    main_source_text: Option<String>,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    use litchi_doc::body_text::Story as DocStory;

    let source = package.document();
    for (story, source_story, cached_text) in [
        (Story::Main, DocStory::Main, main_source_text),
        (Story::Footnote, DocStory::Footnote, None),
        (Story::Endnote, DocStory::Endnote, None),
        (Story::Comment, DocStory::Comment, None),
    ] {
        let target_content = if matches!(story, Story::Footnote | Story::Endnote) {
            // Native cell and row marks are present even in a note. A table
            // inside a note does not have a writer-added host paragraph.
            compose_story_content_as(target, story, Form::DocCell)
        } else {
            compose_story_content(target, story)
        };
        let source_content =
            cached_text.unwrap_or_else(|| doc_story_content(&source, source_story));
        if matches!(story, Story::Footnote | Story::Endnote) {
            record_text_loss(story, source_content, target_content, recorder)?;
        } else {
            record_story_loss(story, &source_content, &target_content, recorder)?;
        }
    }
    let mut target_header_footer = compose_header_footer_content(target, Story::Header);
    target_header_footer.push_str(&compose_header_footer_content(target, Story::Footer));
    record_story_loss(
        Story::Header,
        &doc_header_footer_content(&source),
        &target_header_footer,
        recorder,
    )?;
    record_story_loss(
        Story::TextBox,
        &doc_textbox_content(source.text_boxes()),
        &compose_main_textbox_content(target),
        recorder,
    )?;
    record_story_loss(
        Story::TextBox,
        &doc_textbox_content(source.header_text_boxes()),
        &compose_header_textbox_content(target),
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
    let document = read_docx_for_doc(source, &mut recorder)?;
    finish_doc(document, recorder)
}

fn read_docx_for_doc(
    source: &litchi_docx::Package,
    recorder: &mut Recorder<'_>,
) -> Result<model::Composition> {
    let (mut document, resources) = read_docx(source, recorder)?;
    table_text::apply(&mut document);
    match litchi_ooxml_common::properties::app::read(source.opc_package()) {
        Ok(Some(app)) => document.metadata.hyperlink_base = app.hyperlink_base,
        Ok(None) => {},
        Err(litchi_ooxml_common::Error::Xml(_) | litchi_ooxml_common::Error::Invalid(_)) => {
            recorder.dropped(
                Category::Metadata,
                Location::Document,
                Reason::UnreadableSource,
            )?;
        },
        Err(error) => {
            return Err(Error::read(
                FileFormat::Docx,
                litchi_docx::Error::from(error),
            ));
        },
    }
    Ok((document, resources))
}

fn read_docx(
    source: &litchi_docx::Package,
    recorder: &mut Recorder<'_>,
) -> Result<model::Composition> {
    let (mut document, resources, notices) =
        litchi_docx::compose::read_with_resources(source, &recorder.options().equation_limits)
            .map_err(|error| Error::read(FileFormat::Docx, error))?;
    bridge::record(&notices, recorder)?;
    note_order::order(&mut document, &notices, recorder)?;
    bridge::count(&document, recorder);
    Ok((document, resources))
}

fn finish_doc(
    document: model::Composition,
    mut recorder: Recorder<'_>,
) -> Result<Converted<litchi_doc::Package>> {
    let package = write_doc(document, &mut recorder)?;
    Ok(recorder.finish(package))
}

fn write_doc(
    (mut document, resources): model::Composition,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_doc::Package> {
    to_doc::revisions::prepare(&mut document, recorder)?;
    let expected = recorder
        .options()
        .verify_output
        .then(|| DocContent::from_model(&document));
    let package = to_doc::write(document, resources, recorder)?;
    if let Some(expected) = expected {
        audit_doc_shape(expected, &package, recorder)?;
    }
    Ok(package)
}

#[cfg(test)]
std::thread_local! { static OUTPUT_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) }; }

fn audit_compose_shape(
    source: model::Document,
    package: &litchi_docx::Package,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if !recorder.options().verify_output {
        return Ok(());
    }
    let stories = [
        Story::Main,
        Story::Footnote,
        Story::Endnote,
        Story::Comment,
        Story::Header,
        Story::Footer,
    ];
    let written_text = |document: &model::Document, story| match story {
        Story::Header | Story::Footer => {
            compose_header_footer_content_as(document, story, Form::Written)
        },
        _ => compose_story_content_as(document, story, Form::Written),
    };
    // Keep only the used bytes of each story while the entire output is
    // reopened for verification. The source model is released below.
    let expected = stories.map(|story| written_text(&source, story).into_boxed_str());
    let sections = source.sections.len();
    let footnotes = source.footnotes.len();
    let endnotes = source.endnotes.len();
    let comments = source.comments.len();
    drop(source);

    #[cfg(test)]
    OUTPUT_READS.with(|reads| reads.set(reads.get() + 1));
    let (mut target, notices) =
        litchi_docx::compose::read_for_verification(package, &recorder.options().equation_limits)
            .map_err(|error| Error::read(FileFormat::Docx, error))?;
    bridge::record(&notices, recorder)?;
    note_order::order(&mut target, &notices, recorder)?;
    for (story, text) in stories.into_iter().zip(expected) {
        record_written_loss(story, &text, &written_text(&target, story), recorder)?;
    }
    if target.sections.len() < sections {
        recorder.degraded(
            Category::Sections,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if target.footnotes.len() < footnotes || target.endnotes.len() < endnotes {
        recorder.degraded(
            Category::FootnotesEndnotes,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if target.comments.len() < comments {
        recorder.degraded(
            Category::Comments,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

const DOC_STORIES: [Story; 4] = [Story::Main, Story::Footnote, Story::Endnote, Story::Comment];

/// The source content needed to check a finished DOC after releasing its model.
struct DocContent {
    stories: [String; 4],
    headers_footers: Vec<(usize, litchi_doc::HeaderFooterType, String)>,
    text_boxes: String,
    sections: usize,
    notes: usize,
    comments: usize,
}

impl DocContent {
    fn from_model(source: &model::Document) -> Self {
        use litchi_doc::HeaderFooterType as Slot;

        // PlcfHdd interleaves headers and footers in a different order from
        // the composition model. Keep each supplied slot's identity.
        let mut headers_footers = Vec::new();
        for (index, section) in source.sections.iter().enumerate() {
            for (kind, blocks) in [
                (Slot::OddPageHeader, &section.headers.default),
                (Slot::FirstPageHeader, &section.headers.first),
                (Slot::EvenPageHeader, &section.headers.even),
                (Slot::OddPageFooter, &section.footers.default),
                (Slot::FirstPageFooter, &section.footers.first),
                (Slot::EvenPageFooter, &section.footers.even),
            ] {
                if let Some(blocks) = blocks {
                    let mut text = compose_blocks_content(blocks, false, Form::DocBody);
                    // A written slot ends with an additional guard paragraph.
                    if blocks.is_empty() {
                        text.push('\r');
                    }
                    text.push('\r');
                    headers_footers.push((index, kind, text));
                }
            }
        }
        Self {
            stories: DOC_STORIES.map(|story| match story {
                Story::Main if source.body.is_empty() => "\r".into(), // DOC needs a final paragraph.
                Story::Main => compose_blocks_content(&source.body, true, Form::DocBody),
                _ => compose_story_content(source, story),
            }),
            headers_footers,
            text_boxes: compose_main_textbox_content(source)
                .replace("\r\n", "\r")
                .replace('\n', "\r"),
            sections: source.sections.len(),
            notes: source.footnotes.len() + source.endnotes.len(),
            comments: source.comments.len(),
        }
    }
}

fn audit_doc_shape(
    source: DocContent,
    package: &litchi_doc::Package,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    let document = package.document();
    for (story, source_content) in DOC_STORIES.into_iter().zip(source.stories) {
        let target_story = match story {
            Story::Main => litchi_doc::body_text::Story::Main,
            Story::Footnote => litchi_doc::body_text::Story::Footnote,
            Story::Endnote => litchi_doc::body_text::Story::Endnote,
            Story::Comment => litchi_doc::body_text::Story::Comment,
            _ => continue,
        };
        let actual = if story == Story::Main
            && source.notes != 0
            && let Ok(Some(range)) = document.story_range(target_story)
            && let text = document.text_in_range(range)
            && !text.contains(to_doc::SYMBOL_PLACEHOLDER)
        {
            // Note references are control characters in the stored text.
            // Only symbols need run properties to exclude placeholders.
            let mut content = String::new();
            append_doc_text(text, &mut Vec::new(), &mut content);
            content
        } else {
            doc_story_content(&document, target_story)
        };
        if matches!(story, Story::Footnote | Story::Endnote)
            && source_content != actual
            && note_order::same_bodies(&document, target_story, &source_content, &actual)
        {
            continue;
        }
        record_text_loss(story, source_content, actual, recorder)?;
    }
    for (section, kind, expected) in source.headers_footers {
        let mut actual = String::new();
        if let Some(slot) = document
            .section_header_footer(litchi_core::Position::new(section), kind)
            .map_err(|error| Error::read(FileFormat::Doc, error))?
        {
            append_doc_paragraphs(&slot.paragraphs, &mut actual);
        }
        let story = if kind.is_header() {
            Story::Header
        } else {
            Story::Footer
        };
        record_text_loss(story, expected, actual, recorder)?;
    }
    record_text_loss(
        Story::TextBox,
        source.text_boxes,
        doc_main_textbox_content(&document),
        recorder,
    )?;
    if document.sections().len() < source.sections {
        recorder.degraded(
            Category::Sections,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if document.footnote_count() + document.endnote_count() < source.notes {
        recorder.degraded(
            Category::FootnotesEndnotes,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if document.comment_count() < source.comments {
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

/// Records a text loss when the package written from a model does not read
/// back as the same text, in the same order. Compare notes exactly,
/// including each body delimiter and empty paragraph. Other stories use
/// [`text_tokens`]: a paragraph mark that the writer turns into a line
/// break, or a run of white space it reflows, is the same word break.
fn record_written_loss(
    story: Story,
    source: &str,
    target: &str,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if source != target
        && (matches!(story, Story::Footnote | Story::Endnote)
            || !text_tokens(source).eq(text_tokens(target)))
    {
        recorder.degraded(
            Category::Text,
            Location::Paragraph { story, index: 0 },
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

/// Records a text loss when `target` lacks text of `source`: some shown
/// character, or a word break, occurs more often in `source` than in
/// `target`.
///
/// The order of the text is not compared. A DOC story and its converted
/// form hold the same text in a different order wherever a construct moves:
/// the reader writes headers before footers, and a text box or a frame
/// joins the story at its anchor. Moves and flattening are reported by the
/// construct's own findings. The converted model and the package written
/// from it are compared in order, by [`record_written_loss`].
fn record_story_loss(
    story: Story,
    source: &str,
    target: &str,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    if text_lost(source, target) {
        recorder.degraded(
            Category::Text,
            Location::Paragraph { story, index: 0 },
            Reason::NotRepresentable,
        )?;
    }
    Ok(())
}

/// Whether a token of `source` occurs more often than in `target`. The
/// tokens are the shown characters and the word breaks: a run of white
/// space between two shown characters counts once, whatever it holds, so a
/// line break that becomes a space is kept but a lost space is not. Other
/// control characters are not text.
fn text_lost(source: &str, target: &str) -> bool {
    if source == target {
        return false;
    }
    let mut ascii = [0usize; 128];
    let mut other = std::collections::HashMap::<char, usize>::new();
    for token in text_tokens(target) {
        if token.is_ascii() {
            ascii[token as usize] += 1;
        } else {
            *other.entry(token).or_default() += 1;
        }
    }
    text_tokens(source).any(|token| {
        let remaining = if token.is_ascii() {
            Some(&mut ascii[token as usize])
        } else {
            other.get_mut(&token)
        };
        match remaining {
            Some(count) if *count > 0 => {
                *count -= 1;
                false
            },
            _ => true,
        }
    })
}

/// The shown characters of `text`, with `' '` for each word break.
fn text_tokens(text: &str) -> impl Iterator<Item = char> + '_ {
    let mut shown = false;
    let mut pending = false;
    text.chars().flat_map(move |character| {
        let mut tokens = [None, None];
        if character.is_whitespace() {
            pending = shown;
        } else if !character.is_control() {
            if pending {
                tokens[0] = Some(' ');
                pending = false;
            }
            tokens[1] = Some(character);
            shown = true;
        }
        tokens.into_iter().flatten()
    })
}

/// How model text is collected for an audit.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Form {
    /// Each story's own text: main-story text boxes are audited as their
    /// own story.
    Story,
    /// The DOC main story, including table terminators.
    DocBody,
    /// A DOC table cell has no extra paragraph after its tables.
    DocCell,
    /// The text as the DOCX writer lays it out: a text box joins the story
    /// at its anchor.
    Written,
    /// Only current text is copied into a plain RTF comment.
    #[cfg(feature = "rtf")]
    Comment,
}

fn compose_story_content(document: &model::Document, story: Story) -> String {
    compose_story_content_as(document, story, Form::Story)
}

fn compose_story_content_as(document: &model::Document, story: Story, form: Form) -> String {
    let blocks = match story {
        Story::Main => &document.body,
        Story::Footnote | Story::Endnote => {
            let notes = if story == Story::Footnote {
                &document.footnotes
            } else {
                &document.endnotes
            };
            let mut content = String::new();
            for note in notes {
                // Keep each note's own paragraph boundaries. The reference
                // delimiter cannot occur as literal XML text.
                content.push('\u{2}');
                append_model_blocks(&note.blocks, false, form, &mut Vec::new(), &mut content);
            }
            return content;
        },
        Story::Comment => {
            return document
                .comments
                .iter()
                .fold(String::new(), |mut content, comment| {
                    content.push_str(&compose_blocks_content(&comment.blocks, false, form));
                    content
                });
        },
        _ => return String::new(),
    };
    compose_blocks_content(blocks, true, form)
}

fn compose_header_footer_content(document: &model::Document, story: Story) -> String {
    compose_header_footer_content_as(document, story, Form::Story)
}

fn compose_header_footer_content_as(
    document: &model::Document,
    story: Story,
    form: Form,
) -> String {
    let mut content = String::new();
    for section in &document.sections {
        let set = match story {
            Story::Header => &section.headers,
            Story::Footer => &section.footers,
            _ => continue,
        };
        for blocks in [&set.default, &set.first, &set.even].into_iter().flatten() {
            content.push_str(&compose_blocks_content(blocks, false, form));
        }
    }
    content
}

fn compose_blocks_content(blocks: &[model::Block], main_story: bool, form: Form) -> String {
    let mut content = String::new();
    let mut in_field_code = Vec::new();
    append_model_blocks(blocks, main_story, form, &mut in_field_code, &mut content);
    content
}

fn append_model_blocks(
    blocks: &[model::Block],
    main_story: bool,
    form: Form,
    in_field_code: &mut Vec<bool>,
    content: &mut String,
) {
    for block in blocks {
        match block {
            model::Block::Paragraph(paragraph) => {
                if main_story && form == Form::DocBody {
                    // Floating text boxes are anchored in separate paragraphs
                    // emitted immediately before the host's own text.
                    for item in &paragraph.inlines {
                        if matches!(item, model::Inline::TextBox { .. }) {
                            content.push('\r');
                        }
                    }
                }
                for inline in &paragraph.inlines {
                    #[cfg(feature = "rtf")]
                    if form == Form::Comment && revision::deleted(inline) {
                        continue;
                    }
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
                        model::Inline::Symbol { character, .. }
                            if form != Form::Written && !in_field_code.contains(&true) =>
                        {
                            content.push(symbol_character(*character));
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
                            if main_story && form != Form::Written {
                                // Main-story text boxes are compared through their
                                // dedicated textbox story below.
                            } else {
                                content.push_str(text);
                            }
                        },
                        model::Inline::Break { .. } if !in_field_code.iter().any(|code| *code) => {
                            content.push('\r');
                        },
                        _ => {},
                    }
                }
                content.push('\r');
            },
            model::Block::Table(table) => {
                if matches!(form, Form::DocBody | Form::DocCell) {
                    to_doc::append_table_text(table, main_story, form, in_field_code, content);
                } else {
                    for row in &table.rows {
                        for cell in &row.cells {
                            append_model_blocks(
                                &cell.blocks,
                                main_story,
                                form,
                                in_field_code,
                                content,
                            );
                        }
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
    use litchi_doc::body_text::Story as DocStory;
    match story {
        DocStory::Footnote | DocStory::Endnote => {
            for (index, (_, text)) in document.note_texts_for_conversion(story).enumerate() {
                content.push('\u{2}');
                // Most notes need no materialized runs. A literal parenthesis
                // and a symbol placeholder can only be distinguished by CHPX.
                if text.contains(to_doc::SYMBOL_PLACEHOLDER) {
                    let position = litchi_core::Position::new(index);
                    let note = if story == DocStory::Footnote {
                        document.footnote(position)
                    } else {
                        document.endnote(position)
                    };
                    if let Ok(Some(note)) = note {
                        append_doc_paragraphs(&note.paragraphs, &mut content);
                        continue;
                    }
                }
                append_doc_text(text, &mut Vec::new(), &mut content);
            }
            return content;
        },
        DocStory::Comment => {
            if let Ok(comments) = document.comments() {
                for comment in comments {
                    append_doc_paragraphs(&comment.paragraphs, &mut content);
                }
                return content;
            }
        },
        _ => {},
    }
    if let Ok(paragraphs) = document.story_paragraphs(story) {
        append_doc_paragraphs(&paragraphs, &mut content);
    }
    content
}

fn symbol_character(character: u16) -> char {
    char::from_u32(u32::from(character)).unwrap_or(char::REPLACEMENT_CHARACTER)
}

/// The text of `paragraphs`, without field instructions.
fn append_doc_paragraphs(paragraphs: &[litchi_doc::Paragraph], content: &mut String) {
    let mut in_field_code = Vec::new();
    for paragraph in paragraphs {
        for run in paragraph.iter_runs() {
            if let Ok(text) = run.text() {
                if let Some(symbol) = run.properties().symbol {
                    if !in_field_code.contains(&true) {
                        content.extend(text.chars().map(|_| symbol_character(symbol.character)));
                    }
                } else {
                    append_doc_text(text, &mut in_field_code, content);
                }
            }
        }
        // The run iterator excludes the paragraph or cell mark.
        if paragraph.content_cp_range() != paragraph.cp_range() {
            content.push('\r');
        }
    }
}

/// The text of every header and footer story a section slot holds. The
/// separator stories that share the header story hold no section's text.
fn doc_header_footer_content(document: &litchi_doc::Document) -> String {
    let ranges: Vec<_> = document
        .header_footer_slots()
        .iter()
        .filter_map(litchi_doc::HeaderFooterSlot::cp_range)
        .collect();
    let mut content = String::new();
    if ranges.is_empty() {
        return content;
    }
    if let Ok(paragraphs) = document.story_paragraphs(litchi_doc::body_text::Story::Header) {
        let held: Vec<litchi_doc::Paragraph> = paragraphs
            .into_iter()
            .filter(|paragraph| {
                paragraph.cp_range().is_some_and(|range| {
                    ranges
                        .iter()
                        .any(|slot| range.start() >= slot.start() && range.start() < slot.end())
                })
            })
            .collect();
        append_doc_paragraphs(&held, &mut content);
    }
    content
}

/// The shown text of DOC text boxes, without field instructions.
fn doc_textbox_content(text_boxes: Vec<litchi_doc::parts::textbox::TextBox>) -> String {
    let mut content = String::new();
    for textbox in text_boxes {
        append_doc_text(&textbox.text, &mut Vec::new(), &mut content);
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
            // Paragraph, line, page, section and cell marks end a word.
            '\r' | '\u{7}' | '\u{b}' | '\u{c}' | '\u{e}'
                if !in_field_code.iter().any(|code| *code) =>
            {
                content.push('\r');
            },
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
        // The reader already excludes the box guard. The writer terminates
        // the last paragraph even when the supplied string has no line ending.
        .map(|textbox| {
            textbox
                .text
                .strip_suffix('\r')
                .unwrap_or(&textbox.text)
                .to_owned()
        })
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
fn prepare_images(
    document: &mut model::Document,
    resources: &model::CompositionResources,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    for (index, image) in document.images.iter_mut().enumerate() {
        if resources.picture_crops.resolve(index).0 != index {
            continue;
        }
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

#[cfg(any(feature = "odt", feature = "rtf"))]
fn doc_composition(
    package: &litchi_doc::Package,
    recorder: &mut Recorder<'_>,
) -> Result<model::Composition> {
    let document = read_doc(package, recorder)?;
    // The DOC reader counts paragraphs, styles, lists and tables while
    // lowering them. Include its field and drawing placements as well.
    let mut counts = Recorder::new(recorder.options());
    bridge::count(&document.0, &mut counts);
    let counts = counts.finish(()).report;
    for category in [Category::Fields, Category::Images, Category::Shapes] {
        recorder.converted(category, counts.converted(category));
    }
    Ok(document)
}

#[cfg(any(feature = "odt", feature = "rtf"))]
pub(crate) fn convert_open_doc(
    package: &litchi_doc::Package,
    target: FileFormat,
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    let mut recorder = Recorder::new(options);
    let document = doc_composition(package, &mut recorder)?;
    let output = write_ir(document, FileFormat::Doc, target, &mut recorder)?;
    Ok(recorder.finish(output))
}

#[cfg(any(feature = "odt", feature = "rtf"))]
fn read_ir(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    recorder: &mut Recorder<'_>,
) -> Result<model::Composition> {
    match source {
        FileFormat::Doc => {
            let package = litchi_doc::Package::from_bytes_with_options(
                input,
                doc_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            doc_composition(&package, recorder)
        },
        FileFormat::Docx => {
            let package = litchi_docx::Package::from_bytes_with_options(
                input,
                docx_open_options(recorder.options())?,
            )
            .map_err(|error| Error::read(source, error))?;
            let (mut document, resources) = read_docx(&package, recorder)?;
            table_text::apply(&mut document);
            Ok((document, resources))
        },
        #[cfg(feature = "odt")]
        FileFormat::Odt => odt::read::read(input, target, recorder),
        #[cfg(feature = "rtf")]
        FileFormat::Rtf => rtf::read::read(input, target, recorder),
        _ => Err(Error::not_implemented(source, target)),
    }
}

#[cfg(any(feature = "odt", feature = "rtf"))]
pub(crate) fn convert_ir(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let model = read_ir(source, target, input, recorder)?;
    let output = write_ir(model, source, target, recorder)?;
    if recorder.options().on_loss == crate::OnLoss::Fail
        && matches!(source, FileFormat::Rtf | FileFormat::Odt)
        && matches!(target, FileFormat::Docx | FileFormat::Doc)
    {
        // The writer consumes the composition and can synthesize defaults.
        // Reopen the actual bounded bytes before any publication, even
        // when the optional output checks have been disabled.
        equivalence::verify(source, target, input, &output, recorder)?;
    }
    Ok(output)
}

#[cfg(any(feature = "odt", feature = "rtf"))]
fn write_ir(
    document: model::Composition,
    source: FileFormat,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    match target {
        #[cfg(feature = "odt")]
        FileFormat::Odt => odt::write::write(&document.0, &document.1, recorder),
        #[cfg(feature = "rtf")]
        FileFormat::Rtf => rtf::write::write(&document.0, &document.1, recorder),
        FileFormat::Docx => {
            let options = recorder.options();
            let output = write_docx(document, recorder)?;
            let bytes = write_limited(
                options,
                |sink| output.write_to(sink),
                |e| Error::write(target, e),
            )?;
            if options.reopen_limits != crate::ReopenLimits::default() {
                litchi_docx::Package::from_bytes_with_options(&bytes, docx_open_options(options)?)
                    .map_err(|e| Error::write(target, e))?;
            }
            Ok(bytes)
        },
        FileFormat::Doc => {
            let (mut model, resources) = document;
            // Keep the interchange routes' visibility checks separate from
            // native DOCX, which can store the setting and the slots independently.
            if model.settings.even_and_odd_headers
                && !model
                    .sections
                    .iter()
                    .any(|s| s.headers.even.is_some() || s.footers.even.is_some())
            {
                recorder.degraded(
                    Category::Settings,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
            // Dormant RTF stories must not become visible in binary Word.
            if source == FileFormat::Rtf && !model.settings.even_and_odd_headers {
                for (index, section) in model.sections.iter_mut().enumerate() {
                    for set in [&mut section.headers, &mut section.footers] {
                        if set.even.take().is_some() {
                            recorder.dropped(
                                Category::HeadersFooters,
                                Location::Section { index },
                                Reason::NotRepresentable,
                            )?;
                        }
                    }
                }
            }
            let output = write_doc((model, resources), recorder)?;
            write_limited(
                recorder.options(),
                |sink| output.write_to(sink),
                |e| Error::write(target, e),
            )
        },
        _ => Err(Error::not_implemented(source, target)),
    }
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
            let mut recorder = Recorder::new(options);
            let document = read_docx_for_doc(&package, &mut recorder)?;
            drop(package);
            finish_doc(document, recorder)?.try_map(|output| {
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
    fn explicit_unrepresentable_page_settings_report_section_loss() {
        for attributes in [
            r#"w:start="7" w:fmt="dollarText""#,
            r#"w:start="7" w:fmt="bahtText""#,
            r#"w:fmt="custom" w:format="0001""#,
            r#"w:start="4294967296""#,
            r#"w:start="-1""#,
            r#"w:start="invalid""#,
            r#"w:fmt="""#,
        ] {
            let mut opc = litchi_docx::Package::new().unwrap().opc_package().clone();
            let main = litchi_opc::PackURI::new("/word/document.xml").unwrap();
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                <w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p/>
                <w:sectPr><w:pgNumType {attributes}/></w:sectPr></w:body></w:document>"#
            );
            opc.get_part_mut(&main).unwrap().set_blob(xml.into_bytes());
            let source = litchi_docx::Package::from_opc_package(opc).unwrap();
            let options = Options::new().verify_output(false);
            let converted = docx_to_doc(&source, &options).unwrap();
            let lost = |finding: &crate::Finding| {
                finding.category == Category::Sections
                    && finding.location == Location::Section { index: 1 }
                    && finding.reason == Reason::NotRepresentable
            };
            assert!(converted.report.findings().iter().any(lost), "{attributes}");
            let strict = options.on_loss(crate::OnLoss::Fail);
            assert!(
                matches!(
                    docx_to_doc(&source, &strict),
                    Err(Error::LossRefused { finding }) if lost(&finding)
                ),
                "{attributes}"
            );
        }
    }

    #[test]
    fn strict_doc_readback_matches_header_and_footer_slots_individually() {
        let story = |text: &str| {
            Some(vec![model::Block::Paragraph(model::Paragraph {
                inlines: vec![model::Inline::Text {
                    text: text.to_string(),
                    props: Default::default(),
                }],
                ..Default::default()
            })])
        };
        let mut source = model::Document::default();
        source
            .body
            .push(model::Block::Paragraph(Default::default()));
        source.sections.push(model::Section {
            end: 1,
            props: model::SectionProps {
                title_page: true,
                page_number_start: Some(7),
                ..Default::default()
            },
            headers: model::HeaderFooterSet {
                first: story("First header"),
                ..Default::default()
            },
            footers: model::HeaderFooterSet {
                default: story("Default footer"),
                ..Default::default()
            },
        });
        let strict = Options::new().on_loss(crate::OnLoss::Fail);
        let docx = model::write(&source).unwrap().package;
        let output = docx_to_doc(&docx, &strict).unwrap().output;
        let expected = DocContent::from_model(&source);
        audit_doc_shape(expected, &output, &mut Recorder::new(&strict)).unwrap();

        // Exchanging the two labels leaves the same words but changes their slots.
        let section = &mut source.sections[0];
        std::mem::swap(&mut section.headers.first, &mut section.footers.default);
        let wrong = DocContent::from_model(&source);
        assert!(matches!(
            audit_doc_shape(wrong, &output, &mut Recorder::new(&strict)),
            Err(Error::LossRefused { finding }) if finding.category == Category::Text
        ));
    }

    #[test]
    fn page_restart_with_header_defaults_to_decimal() {
        let mut document = model::Document::default();
        document
            .body
            .push(model::Block::Paragraph(Default::default()));
        document.sections.push(model::Section {
            end: 1,
            props: model::SectionProps {
                page_number_start: Some(7),
                ..Default::default()
            },
            headers: model::HeaderFooterSet {
                default: Some(vec![model::Block::Paragraph(model::Paragraph {
                    inlines: vec![model::Inline::Text {
                        text: "Header".into(),
                        props: Default::default(),
                    }],
                    ..Default::default()
                })]),
                ..Default::default()
            },
            footers: Default::default(),
        });
        let source = model::write(&document).unwrap().package;
        let options = Options::new().on_loss(crate::OnLoss::Fail);
        let converted = docx_to_doc(&source, &options).unwrap();
        let bytes = converted.output.to_bytes().unwrap();
        let reopened = litchi_doc::Package::from_bytes(&bytes).unwrap();
        let doc = reopened.document();
        let numbering = &doc.sections()[0].page_numbering;
        assert!(numbering.restart);
        assert_eq!(numbering.start_at, 7);
        assert_eq!(
            numbering.number_format,
            litchi_doc::parts::numbering::NumberFormat::Arabic
        );
    }

    #[test]
    fn a_page_restart_beyond_word97_is_a_section_finding() {
        let mut model = model::Document::default();
        model.sections.push(model::Section {
            end: 0,
            props: model::SectionProps {
                page_number_start: Some(32_767),
                ..Default::default()
            },
            headers: Default::default(),
            footers: Default::default(),
        });
        let source = litchi_docx::compose::write(&model).unwrap().package;
        let converted = docx_to_doc(&source, &Options::new()).unwrap();
        assert!(
            converted
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::Sections && f.reason == Reason::NotRepresentable)
        );
        assert!(matches!(
            docx_to_doc(&source, &Options::new().on_loss(crate::OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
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
    fn output_check_detects_a_missing_paragraph_and_can_be_skipped() {
        let mut source = model::Document::default();
        source.body.push(model::Block::Paragraph(model::Paragraph {
            inlines: vec![model::Inline::Text {
                text: "omitted".into(),
                props: Default::default(),
            }],
            ..Default::default()
        }));
        let empty_output = litchi_docx::Package::new().unwrap();
        OUTPUT_READS.with(|n| n.set(0));
        let options = Options::new();
        let mut recorder = Recorder::new(&options);
        audit_compose_shape(source.clone(), &empty_output, &mut recorder).unwrap();
        assert_eq!(
            recorder
                .finish(())
                .report
                .findings_in(Category::Text)
                .count(),
            1
        );
        let strict = options.on_loss(crate::OnLoss::Fail);
        assert!(matches!(
            audit_compose_shape(source.clone(), &empty_output, &mut Recorder::new(&strict)),
            Err(Error::LossRefused { .. })
        ));
        let unchecked = strict.verify_output(false);
        audit_compose_shape(source, &empty_output, &mut Recorder::new(&unchecked)).unwrap();
        assert_eq!(OUTPUT_READS.with(std::cell::Cell::get), 2);
    }

    #[test]
    fn output_verification_keeps_picture_indices_kinds_and_missing_part_notices() {
        use model::{Block, ImageData, ImageKind, Inline, Paragraph, Picture};

        let mut source = model::Document::default();
        for (kind, bytes) in [
            (ImageKind::Png, b"\x89PNG\r\n\x1a\n".as_slice()),
            (ImageKind::Jpeg, &[0xff, 0xd8, 0xff]),
            (ImageKind::Gif, b"GIF89a"),
        ] {
            source.images.push(ImageData {
                kind,
                bytes: bytes.to_vec(),
            });
        }
        let pictures = [0, 1, 0, 2, 1].map(|image| {
            Inline::Picture(Picture {
                image,
                width: 914_400,
                height: 914_400,
                floating: None,
                description: None,
                props: Default::default(),
            })
        });
        source.body.push(Block::Paragraph(Paragraph {
            inlines: pictures.into(),
            ..Default::default()
        }));
        let mut resources = model::CompositionResources::default();
        resources.picture_titles.insert(0, "Shared picture".into());
        let written =
            model::write_with_resources(&source, model::Options::new(), &resources).unwrap();
        let mut opc = written.package.opc_package().clone();
        assert!(opc.remove_part(&litchi_opc::PackURI::new("/word/media/image2.jpeg").unwrap()));
        let package = litchi_docx::Package::from_opc_package(opc).unwrap();
        let limits = litchi_equation::Limits::DEFAULT;
        let (owned, retained, notices) = model::read_with_resources(&package, &limits).unwrap();
        assert_eq!(retained.picture_titles, resources.picture_titles);
        let (checked, findings) = model::read_for_verification(&package, &limits).unwrap();
        assert_eq!(checked.body, owned.body);
        let indices: Vec<_> = inlines(&checked)
            .into_iter()
            .filter_map(|item| match item {
                Inline::Picture(picture) => Some(picture.image),
                _ => None,
            })
            .collect();
        assert_eq!(indices, [0, 0, 1]);
        assert_eq!(checked.images.len(), 2);
        for (index, original) in [0, 2].into_iter().enumerate() {
            assert_eq!(owned.images[index], source.images[original]);
            assert_eq!(checked.images[index].kind, owned.images[index].kind);
            assert_eq!(checked.images[index].bytes.capacity(), 0);
        }
        assert_eq!(findings, notices);
        assert_eq!(findings.len(), 2);
        assert!(
            findings
                .iter()
                .all(|n| n.aspect == model::Aspect::Images && n.cause == model::Cause::Unreadable)
        );
        let strict = Options::new().on_loss(crate::OnLoss::Fail);
        assert!(matches!(
            audit_compose_shape(source, &package, &mut Recorder::new(&strict)),
            Err(Error::LossRefused { finding })
                if finding.category == Category::Images && finding.reason == Reason::UnreadableSource
        ));
    }

    #[test]
    fn strict_loss_policy_refuses_an_unreadable_docx_part_unless_readback_is_skipped() {
        let mut opc = litchi_docx::Package::new().unwrap().opc_package().clone();
        let main = litchi_opc::PackURI::new("/word/document.xml").unwrap();
        opc.get_part_mut(&main)
            .unwrap()
            .set_blob(b"<document></invalid>".to_vec());
        let output = litchi_docx::Package::from_opc_package(opc).unwrap();
        let check = |verify| {
            let options = Options::new()
                .on_loss(crate::OnLoss::Fail)
                .verify_output(verify);
            audit_compose_shape(
                model::Document::default(),
                &output,
                &mut Recorder::new(&options),
            )
        };
        assert!(matches!(check(true), Err(Error::LossRefused { finding })
            if finding.category == Category::Text && finding.reason == Reason::UnreadableSource));
        check(false).unwrap();
    }

    #[test]
    fn text_audit_reports_short_drops_and_substitutions() {
        for (source, target) in [
            ("A", ""),
            ("😀", ""),
            ("A", "B"),
            ("One\rTwo\r", "OneTwo\r"),
            ("A\r\r", "A\r"),
        ] {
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

    #[test]
    fn story_audit_ignores_order_and_breaks_but_not_lost_text() {
        assert!(!text_lost("Header\rFooter", "Footer Header"));
        assert!(!text_lost("line\rnext", "line\nnext"));
        assert!(!text_lost("a \r\t b", "a b"));
        assert!(text_lost("New York", "NewYork"));
        assert!(!text_lost(" lead and trail\r", "lead and trail"));
        assert!(!text_lost("kept", "kept and more"));
        assert!(text_lost("Page 2", "Page "));
        assert!(text_lost("aa", "a"));
        assert!(!text_lost("猫 a α猫", "猫猫 α a"));
        assert!(text_lost("猫 a α猫", "猫a αα"));
    }

    #[test]
    fn a_table_story_audit_keeps_the_entire_native_text() {
        let source = fixture("commented-table.doc");
        let options = Options::new();
        let ((mut model, _), cached) =
            from_doc::read(&source, &mut Recorder::new(&options), false).unwrap();
        let text = cached.expect("the table required the complete main story");
        assert!(!text.is_empty());
        assert_eq!(
            text,
            doc_story_content(&source.document(), litchi_doc::body_text::Story::Main)
        );
        model.body.clear();
        let strict = options.on_loss(crate::OnLoss::Fail);
        assert!(matches!(
            audit_source_doc_shape(&source, &model, Some(text), &mut Recorder::new(&strict)),
            Err(Error::LossRefused { .. })
        ));
    }

    fn fixture(name: &str) -> litchi_doc::Package {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/doc")
            .join(name);
        litchi_doc::Package::from_bytes(&std::fs::read(path).unwrap()).unwrap()
    }

    fn converted_images(name: &str) -> (Vec<model::ImageData>, crate::report::Report) {
        let converted = doc_to_docx(&fixture(name), &Options::new()).unwrap();
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        (document.images, converted.report)
    }

    /// Word stores these metafile pictures deflated, and the WMF without its
    /// placeable header; the DOCX part must be the standalone file.
    #[test]
    fn compressed_metafile_pictures_become_standalone_files() {
        for (name, kind) in [
            ("testPictures.doc", model::ImageKind::Wmf),
            ("FloatingPictures.doc", model::ImageKind::Emf),
        ] {
            let (images, report) = converted_images(name);
            let metafiles = images
                .iter()
                .filter(|image| image.kind == kind)
                .collect::<Vec<_>>();
            assert!(!metafiles.is_empty(), "{name}");
            for image in metafiles {
                let magic: &[u8] = match kind {
                    model::ImageKind::Wmf => &[0xD7, 0xCD, 0xC6, 0x9A],
                    _ => &[1, 0, 0, 0],
                };
                assert!(image.bytes.starts_with(magic), "{name}");
            }
            assert!(
                !report.findings_in(Category::Images).any(|finding| matches!(
                    finding.reason,
                    Reason::ImageConversionFailed { .. }
                ) || finding.reason
                    == Reason::NotRepresentable),
                "{name}"
            );
        }
    }

    fn note_texts(document: &model::Document) -> (Vec<String>, Vec<String>) {
        let text = |blocks: &[model::Block]| compose_blocks_content(blocks, false, Form::Story);
        (
            document
                .footnotes
                .iter()
                .map(|note| text(&note.blocks))
                .collect(),
            document
                .comments
                .iter()
                .map(|comment| text(&comment.blocks))
                .collect(),
        )
    }

    /// Each note and comment keeps its own text, including the first
    /// paragraph, which starts at the story's mark character.
    #[test]
    fn doc_notes_and_comments_keep_their_own_text() {
        let mut builder = litchi_doc::Builder::new();
        builder.add_paragraph("first second third").unwrap();
        builder.add_footnote(litchi_doc::writer::FootnoteEntry::new(5, "note one", 1));
        builder.add_footnote(litchi_doc::writer::FootnoteEntry::new(12, "note two", 2));
        builder.add_comment(litchi_doc::writer::CommentEntry::new(
            17, "remark", "Author", "A",
        ));
        let source = builder.build().unwrap();
        let converted = doc_to_docx(&source, &Options::new()).unwrap();
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        let (notes, comments) = note_texts(&document);
        assert_eq!(notes.len(), 2);
        assert!(
            notes[0].contains("note one") && !notes[0].contains("two"),
            "{notes:?}"
        );
        assert!(notes[1].contains("note two"), "{notes:?}");
        assert_eq!(comments.len(), 1);
        assert!(comments[0].contains("remark"), "{comments:?}");
        assert_eq!(converted.report.findings_in(Category::Text).count(), 0);
    }

    /// Bits written least significant first, as DEFLATE packs them.
    #[derive(Default)]
    struct Bits {
        bytes: Vec<u8>,
        used: u32,
    }

    impl Bits {
        fn push(&mut self, value: u32, count: u32) {
            for bit in 0..count {
                if self.used % 8 == 0 {
                    self.bytes.push(0);
                }
                let last = self.bytes.len() - 1;
                self.bytes[last] |= u8::from(value >> bit & 1 == 1) << (self.used % 8);
                self.used += 1;
            }
        }

        /// A fixed Huffman code, sent most significant bit first.
        fn code(&mut self, code: u32, length: u32) {
            self.push(code.reverse_bits() >> (32 - length), length);
        }
    }

    /// A zlib stream of `head` followed by `zeros` zero bytes, in one fixed
    /// Huffman block: literals for `head`, then runs of 258 zeros.
    fn zlib_of_zeros(head: &[u8], zeros: usize) -> Vec<u8> {
        let mut bits = Bits::default();
        bits.push(1, 1);
        bits.push(1, 2);
        let literal = |bits: &mut Bits, value: u8| match value {
            0..=143 => bits.code(0x30 + u32::from(value), 8),
            _ => bits.code(0x190 + u32::from(value) - 144, 9),
        };
        for &byte in head {
            literal(&mut bits, byte);
        }
        literal(&mut bits, 0);
        let mut left = zeros - 1;
        while left >= 258 {
            bits.code(0xC5, 8);
            bits.code(0, 5);
            left -= 258;
        }
        for _ in 0..left {
            literal(&mut bits, 0);
        }
        bits.code(0, 7);
        let (mut a, mut b) = (1u32, 0u32);
        for byte in head.iter().copied().chain(std::iter::repeat_n(0, zeros)) {
            a = (a + u32::from(byte)) % 65_521;
            b = (b + a) % 65_521;
        }
        let mut stream = vec![0x78, 0x01];
        stream.extend_from_slice(&bits.bytes);
        stream.extend_from_slice(&(b << 16 | a).to_be_bytes());
        stream
    }

    /// An EMF header record that `litchi-doc` and the sniffer accept.
    fn emf_header(total: usize) -> Vec<u8> {
        let mut header = vec![0u8; 108];
        header[0] = 1;
        header[4] = 108;
        header[40..44].copy_from_slice(b" EMF");
        header[44..48].copy_from_slice(&0x0001_0000u32.to_le_bytes());
        header[48..52].copy_from_slice(&u32::try_from(total).unwrap().to_le_bytes());
        header
    }

    const SHARED_PICTURES: usize = 20;
    const INFLATED_BYTES: usize = 2 << 20;

    /// A DOC whose inline pictures all store one deflated EMF BLIP that
    /// inflates to [`INFLATED_BYTES`]. The writer stores metafiles
    /// uncompressed, so each placeholder payload is replaced by the zlib
    /// stream of the same length and marked compressed.
    fn shared_compressed_emf_doc() -> litchi_doc::Package {
        let header = emf_header(INFLATED_BYTES);
        shared_emf_doc(&zlib_of_zeros(&header, INFLATED_BYTES - header.len()))
    }

    /// A DOC whose inline pictures all store `stream` as one deflated EMF.
    fn shared_emf_doc(stream: &[u8]) -> litchi_doc::Package {
        let mut placeholder = emf_header(stream.len());
        while placeholder.len() < stream.len() {
            placeholder.push(b"LITCHI-PAD"[placeholder.len() % 10]);
        }
        let mut builder = litchi_doc::Builder::new();
        for _ in 0..SHARED_PICTURES {
            let picture =
                litchi_doc::writer::Picture::from_parts(placeholder.clone(), 1440, 1440).unwrap();
            builder.insert_picture(picture).unwrap();
        }
        let mut bytes = builder.build().unwrap().to_bytes().unwrap();
        let mut patched = 0;
        let mut at = 0;
        while let Some(found) = bytes[at..]
            .windows(placeholder.len())
            .position(|window| window == placeholder.as_slice())
        {
            let start = at + found;
            assert_eq!(bytes[start - 2], 0xFE, "uncompressed metafile marker");
            bytes[start - 2] = 0x00;
            bytes[start..start + stream.len()].copy_from_slice(stream);
            patched += 1;
            at = start + stream.len();
        }
        assert_eq!(patched, SHARED_PICTURES);
        litchi_doc::Package::from_bytes(&bytes).unwrap()
    }

    fn picture_count(blocks: &[model::Block]) -> usize {
        blocks
            .iter()
            .filter_map(|block| match block {
                model::Block::Paragraph(paragraph) => Some(paragraph),
                model::Block::Table(_) => None,
            })
            .flat_map(|paragraph| &paragraph.inlines)
            .filter(|inline| matches!(inline, model::Inline::Picture(_)))
            .count()
    }

    /// Pictures that store one BLIP share one decoded image, so a budget
    /// that holds the BLIP once keeps every picture.
    #[test]
    fn a_blip_shared_by_many_pictures_is_decoded_once() {
        let source = shared_compressed_emf_doc();
        let limits = crate::Limits::new().max_output_bytes(2 * INFLATED_BYTES as u64);
        from_doc::BLIP_DECODES.with(|count| count.set(0));
        let converted = doc_to_docx(&source, &Options::new().limits(limits)).unwrap();
        assert_eq!(from_doc::BLIP_DECODES.with(std::cell::Cell::get), 1);
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        assert_eq!(document.images.len(), 1);
        assert_eq!(document.images[0].bytes.len(), INFLATED_BYTES);
        assert_eq!(picture_count(&document.body), SHARED_PICTURES);
    }

    /// A picture the decoded-picture budget cannot hold is dropped with a
    /// finding, and the conversion goes on.
    #[test]
    fn pictures_past_the_decoding_budget_are_dropped_with_findings() {
        let source = shared_compressed_emf_doc();
        let limits = crate::Limits::new().max_output_bytes(INFLATED_BYTES as u64 / 2);
        let converted = doc_to_docx(&source, &Options::new().limits(limits)).unwrap();
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        assert!(document.images.is_empty());
        let dropped = converted
            .report
            .findings_in(Category::Images)
            .filter(|finding| {
                finding.reason
                    == Reason::ImageConversionFailed {
                        from: crate::report::ImageKind::Emf,
                    }
            })
            .count();
        assert_eq!(dropped, SHARED_PICTURES);
    }

    fn inlines(document: &model::Document) -> Vec<&model::Inline> {
        document
            .body
            .iter()
            .filter_map(|block| match block {
                model::Block::Paragraph(paragraph) => Some(paragraph),
                model::Block::Table(_) => None,
            })
            .flat_map(|paragraph| &paragraph.inlines)
            .collect()
    }

    /// A note whose reference is a custom mark keeps the mark's text and
    /// gets an automatic reference in front of it.
    #[test]
    fn a_custom_mark_note_keeps_its_mark_and_is_referenced() {
        let mut builder = litchi_doc::Builder::new();
        builder.add_paragraph("Seehere").unwrap();
        builder.add_footnote(litchi_doc::writer::FootnoteEntry::new(7, "the note", 1));
        let mut bytes = builder.build().unwrap().to_bytes().unwrap();
        // The writer marks the reference with the automatic mark character;
        // a custom mark is ordinary text at the reference position.
        let automatic = "Seehere\u{2}"
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>();
        let at = bytes
            .windows(automatic.len())
            .position(|window| window == automatic.as_slice())
            .expect("the main text");
        bytes[at + 14] = b'*';
        let source = litchi_doc::Package::from_bytes(&bytes).unwrap();
        let converted = doc_to_docx(&source, &Options::new()).unwrap();
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        assert_eq!(
            compose_story_content(&document, Story::Main).trim(),
            "Seehere*"
        );
        let inlines = inlines(&document);
        let reference = inlines
            .iter()
            .position(|inline| matches!(inline, model::Inline::NoteReference { .. }))
            .expect("the note is referenced");
        let after = inlines[reference + 1..]
            .iter()
            .find_map(|inline| match inline {
                model::Inline::Text { text, .. } => Some(text.as_str()),
                _ => None,
            })
            .expect("text follows the reference");
        assert!(after.starts_with('*'), "{after:?}");
        assert_eq!(note_texts(&document).0.len(), 1);
        assert_eq!(
            converted
                .report
                .findings_in(Category::FootnotesEndnotes)
                .filter(|finding| finding.reason == Reason::Approximated)
                .count(),
            1
        );
    }

    /// A header the last header group inherits from an earlier section is
    /// kept when the section table cannot be read.
    #[test]
    fn an_inherited_header_survives_an_unreadable_section_table() {
        let mut builder = litchi_doc::Builder::new();
        builder.add_paragraph("one").unwrap();
        builder.add_section_break_at_cp(4).unwrap();
        builder.add_paragraph("two").unwrap();
        builder
            .set_section_header_footer(
                0,
                litchi_doc::writer::SectionHeaderFooterKind::OddHeader,
                vec![litchi_doc::writer::HeaderFooterParagraph::plain(
                    "inherited",
                )],
            )
            .unwrap();
        let mut bytes = builder.build().unwrap().to_bytes().unwrap();
        // Zero lcbPlcfSed ([MS-DOC] 2.5.6 FibRgFcLcb97) in the FIB, which
        // starts the WordDocument stream at a sector boundary.
        let fib = (512..bytes.len())
            .step_by(512)
            .find(|&at| bytes[at..at + 2] == [0xEC, 0xA5])
            .expect("FIB");
        bytes[fib + 206..fib + 210].fill(0);
        let source = litchi_doc::Package::from_bytes(&bytes).unwrap();
        assert!(source.document().sections().is_empty());
        let converted = doc_to_docx(&source, &Options::new()).unwrap();
        let (document, _) = litchi_docx::compose::read(&converted.output).unwrap();
        let headers = compose_header_footer_content(&document, Story::Header);
        assert!(headers.contains("inherited"), "{headers:?}");
    }

    /// A BLIP that cannot be decoded is tried once, however many pictures
    /// store it.
    #[test]
    fn an_undecodable_blip_shared_by_many_pictures_is_tried_once() {
        let header = emf_header(INFLATED_BYTES);
        let mut stream = zlib_of_zeros(&header, INFLATED_BYTES - header.len());
        // A wrong Adler-32 checksum: the stream inflates, then fails.
        let last = stream.len() - 1;
        stream[last] ^= 0xFF;
        let source = shared_emf_doc(&stream);
        from_doc::BLIP_DECODES.with(|count| count.set(0));
        let converted = doc_to_docx(&source, &Options::new()).unwrap();
        assert_eq!(from_doc::BLIP_DECODES.with(std::cell::Cell::get), 1);
        let unreadable = converted
            .report
            .findings_in(Category::Images)
            .filter(|finding| finding.reason == Reason::UnreadableSource)
            .count();
        assert_eq!(unreadable, SHARED_PICTURES);
    }
}
