//! Package-aware DOCX inline projection built on typed source-order APIs,
//! over the `view::document` elements, reporting
//! the typed [`Error`].

use std::collections::BTreeMap;

use litchi_markdown::{MarkdownOptions, escape};

use super::inline::{EmbeddedImage, NoteKey};
use super::writer::MarkdownWriter;
use super::{allocation, invariant, unrepresentable};
use crate::view::document::{DocumentElement, Paragraph};
use crate::{Code, Error, Result};

#[derive(Clone, Debug)]
pub(super) struct Link {
    pub(super) start_run: usize,
    pub(super) end_run: usize,
    pub(super) destination: String,
    pub(super) title: Option<String>,
}

#[derive(Clone, Debug)]
pub(super) enum RunProjection {
    Ordinary,
    Images(Vec<EmbeddedImage>),
    Note(NoteKey),
    /// A run whose text the writer builds piece by piece: it holds a page
    /// or column break, a symbol or a positional tab.
    Pieces(Vec<RunPiece>),
    /// A run of a tracked deletion, which the document no longer shows.
    Deleted,
}

/// One piece of a [`RunProjection::Pieces`] run.
#[derive(Clone, Debug)]
pub(super) enum RunPiece {
    /// Shown text, with the run's formatting.
    Text(String),
    /// A page or column break: the paragraph's text continues in a new
    /// Markdown paragraph.
    ParagraphBreak,
}

#[derive(Clone, Debug)]
pub(super) struct ParagraphProjection {
    pub(super) runs: Vec<RunProjection>,
    pub(super) links: Vec<Link>,
    /// The paragraph's inline equations (`m:oMath` children beside its
    /// runs or inside a hyperlink).
    pub(super) equations: Vec<Equation>,
}

/// An inline equation of a projected paragraph.
#[derive(Clone, Debug)]
pub(super) struct Equation {
    /// The number of the paragraph's projected runs before it.
    pub(super) before: usize,
    /// Whether it sits inside the hyperlink whose runs surround it.
    pub(super) in_link: bool,
    pub(super) omml: String,
}

impl ParagraphProjection {
    pub(super) fn has_non_text_content(&self) -> bool {
        !self.links.is_empty()
            || !self.equations.is_empty()
            || self.runs.iter().any(|run| {
                !matches!(
                    run,
                    RunProjection::Ordinary | RunProjection::Pieces(_) | RunProjection::Deleted
                )
            })
    }
}

pub(super) struct Bundle {
    pub(super) paragraphs: Vec<Option<ParagraphProjection>>,
    notes: BTreeMap<NoteKey, litchi_docx::footnote::Note>,
    used_notes: Vec<NoteKey>,
}

impl Bundle {
    #[allow(
        unreachable_patterns,
        reason = "DOCX is the only paragraph variant in a docx-only feature build"
    )]
    pub(super) fn build(
        elements: &[DocumentElement],
        document: &litchi_docx::Document,
    ) -> Result<Self> {
        let main_part = document.opc_package().main_document_part()?;
        let relationships = main_part.rels();
        let opc = document.opc_package();
        let mut paragraphs = Vec::new();
        paragraphs
            .try_reserve_exact(elements.len())
            .map_err(|source| allocation("Markdown DOCX inline projection", source))?;
        let mut used_notes = Vec::new();

        for element in elements {
            let projection = match element {
                DocumentElement::Paragraph(paragraph) => match paragraph.as_ref() {
                    Paragraph::Docx(paragraph) => {
                        let projection = project_paragraph(paragraph, relationships, opc)?;
                        for run in &projection.runs {
                            if let RunProjection::Note(key) = run
                                && !used_notes.contains(key)
                            {
                                used_notes.push(*key);
                            }
                        }
                        Some(projection)
                    },
                    _ => None,
                },
                _ => None,
            };
            paragraphs.push(projection);
        }

        let mut notes = BTreeMap::new();
        for note in document.footnotes()? {
            notes.insert(NoteKey::Footnote(note.id()), note);
        }
        for note in document.endnotes()? {
            notes.insert(NoteKey::Endnote(note.id()), note);
        }
        for key in &used_notes {
            if !notes.contains_key(key) {
                return Err(missing_note(*key));
            }
        }

        Ok(Self {
            paragraphs,
            notes,
            used_notes,
        })
    }

    pub(super) fn render_note_definitions(&self, options: &MarkdownOptions) -> Result<String> {
        let mut output = String::new();
        for key in &self.used_notes {
            let note = self.notes.get(key).ok_or_else(|| missing_note(*key))?;
            let paragraphs = note.paragraphs()?;
            if paragraphs.is_empty() {
                return Err(unrepresentable(format!(
                    "DOCX {} has no paragraph content for Markdown",
                    key.label()
                )));
            }
            let mut bodies = Vec::new();
            bodies
                .try_reserve_exact(paragraphs.len())
                .map_err(|source| allocation("Markdown DOCX note paragraphs", source))?;
            for paragraph in paragraphs {
                validate_note_paragraph(&paragraph)?;
                let mut writer = MarkdownWriter::new(*options);
                writer.write_paragraph(&Paragraph::Docx(paragraph))?;
                bodies.push(writer.finish().trim_end().to_owned());
            }
            super::inline::append_note_definition(&mut output, *key, &bodies.join("\n\n"));
        }
        Ok(output)
    }
}

/// The body references a note the package does not define.
fn missing_note(key: NoteKey) -> Error {
    Error::new(
        Code::CorruptFile,
        format!("the DOCX body references the missing note {}", key.label()),
    )
}

fn project_paragraph(
    paragraph: &litchi_docx::Paragraph,
    relationships: &litchi_opc::rel::Relationships,
    opc: &litchi_opc::OpcPackage,
) -> Result<ParagraphProjection> {
    let inlines = paragraph.inlines_with_relationships(relationships)?;
    let mut projection = ParagraphProjection {
        runs: Vec::new(),
        links: Vec::new(),
        equations: Vec::new(),
    };
    project_inlines(inlines, false, relationships, opc, &mut projection)?;

    let wrapper_run_count = paragraph.runs()?.len();
    if wrapper_run_count != projection.runs.len() {
        return Err(invariant(
            "the DOCX typed inline projection is not aligned with the paragraph runs",
        ));
    }
    Ok(projection)
}

/// Project paragraph children in order, the children of wrappers among
/// them. Inside a tracked deletion (`deleted`), runs are projected as
/// deleted.
fn project_inlines(
    inlines: Vec<litchi_docx::Inline>,
    deleted: bool,
    relationships: &litchi_opc::rel::Relationships,
    opc: &litchi_opc::OpcPackage,
    projection: &mut ParagraphProjection,
) -> Result<()> {
    use litchi_docx::InlineKind;

    for inline in inlines {
        match inline {
            litchi_docx::Inline::Run(run) => {
                projection.runs.push(if deleted {
                    RunProjection::Deleted
                } else {
                    project_run(&run, relationships, opc)?
                });
            },
            litchi_docx::Inline::Hyperlink(hyperlink) => {
                if deleted {
                    projection
                        .runs
                        .extend(hyperlink.runs().iter().map(|_| RunProjection::Deleted));
                    continue;
                }
                if hyperlink.has_unmodeled_content_besides_equations() {
                    return Err(unrepresentable(
                        "Markdown export cannot preserve unmodeled DOCX hyperlink children",
                    ));
                }
                if hyperlink.target_frame().is_some() {
                    return Err(unrepresentable(
                        "Markdown export cannot preserve DOCX hyperlink attribute w:tgtFrame",
                    ));
                }
                if hyperlink.runs().is_empty() {
                    return Err(unrepresentable(
                        "Markdown export cannot place a DOCX hyperlink with no runs",
                    ));
                }
                let start_run = projection.runs.len();
                for (before, omml) in hyperlink.equations() {
                    projection.equations.push(Equation {
                        before: start_run + before,
                        in_link: true,
                        omml: omml.clone(),
                    });
                }
                for run in hyperlink.runs() {
                    let projected = project_run(run, relationships, opc)?;
                    if matches!(projected, RunProjection::Note(_)) {
                        return Err(unrepresentable(
                            "Markdown export cannot nest a DOCX note reference inside a hyperlink",
                        ));
                    }
                    if matches!(projected, RunProjection::Pieces(ref pieces)
                        if pieces.iter().any(|piece| matches!(piece, RunPiece::ParagraphBreak)))
                    {
                        return Err(unrepresentable(
                            "Markdown export cannot break a DOCX hyperlink across paragraphs",
                        ));
                    }
                    projection.runs.push(projected);
                }
                let end_run = projection.runs.len();
                projection.links.push(Link {
                    start_run,
                    end_run,
                    destination: hyperlink_destination(
                        hyperlink.link(),
                        hyperlink.document_location(),
                    )?,
                    title: hyperlink.link().tooltip().map(str::to_owned),
                });
            },
            litchi_docx::Inline::BookmarkStart(_) | litchi_docx::Inline::BookmarkEnd(_) => {
                // Bookmark boundaries are invisible anchors with no Markdown
                // representation; dropping them loses no content.
            },
            // Display math is written by the display-equation paragraph
            // writer, which reads the paragraph's math paragraphs itself.
            litchi_docx::Inline::Unknown(child) if child.kind() == InlineKind::MathParagraph => {},
            // Inline math beside the runs, as Word writes it.
            litchi_docx::Inline::Unknown(child) if child.kind() == InlineKind::Math => {
                if deleted {
                    continue;
                }
                let omml = String::from_utf8(child.self_contained_xml()?.into_owned())
                    .map_err(|_| invariant("a DOCX equation is not UTF-8"))?;
                projection.equations.push(Equation {
                    before: projection.runs.len(),
                    in_link: false,
                    omml,
                });
            },
            // Proofing, permission, comment, move and custom-XML range
            // markers, and unreadable bookmark boundaries, are empty
            // anchors; Markdown has nothing to place for them.
            litchi_docx::Inline::Unknown(child) if is_empty_marker(child.kind()) => {},
            // Wrappers show their children: smart tags, custom XML, the
            // cached result of a simple field, tracked insertions and moves
            // and bidirectional embeddings. A tracked deletion or the
            // source of a move is no longer shown.
            litchi_docx::Inline::Unknown(child) => {
                let removed =
                    deleted || matches!(child.kind(), InlineKind::Deletion | InlineKind::MoveFrom);
                match child.children_with_relationships(relationships)? {
                    Some(children) => {
                        project_inlines(children, removed, relationships, opc, projection)?;
                    },
                    None => return Err(refused_child(child.kind())),
                }
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a future DOCX paragraph child",
                ));
            },
        }
    }
    Ok(())
}

/// Whether a paragraph child of `kind` is an empty range marker.
fn is_empty_marker(kind: litchi_docx::InlineKind) -> bool {
    use litchi_docx::InlineKind;

    matches!(
        kind,
        InlineKind::ProofError
            | InlineKind::PermissionStart
            | InlineKind::PermissionEnd
            | InlineKind::BookmarkStart
            | InlineKind::BookmarkEnd
            | InlineKind::CommentRangeStart
            | InlineKind::CommentRangeEnd
            | InlineKind::MoveFromRangeStart
            | InlineKind::MoveFromRangeEnd
            | InlineKind::MoveToRangeStart
            | InlineKind::MoveToRangeEnd
            | InlineKind::CustomXmlInsertionRangeStart
            | InlineKind::CustomXmlInsertionRangeEnd
            | InlineKind::CustomXmlDeletionRangeStart
            | InlineKind::CustomXmlDeletionRangeEnd
            | InlineKind::CustomXmlMoveFromRangeStart
            | InlineKind::CustomXmlMoveFromRangeEnd
            | InlineKind::CustomXmlMoveToRangeStart
            | InlineKind::CustomXmlMoveToRangeEnd
    )
}

/// The refusal of a paragraph child of `kind` that Markdown cannot hold.
fn refused_child(kind: litchi_docx::InlineKind) -> Error {
    use litchi_docx::InlineKind;

    unrepresentable(match kind {
        InlineKind::SubDocument => "Markdown export cannot preserve a DOCX subdocument anchor",
        InlineKind::ContentControl => {
            "Markdown export cannot preserve an inline DOCX content control"
        },
        InlineKind::AlternateContent => {
            "Markdown export cannot preserve unprocessed DOCX alternate content"
        },
        _ => "Markdown export cannot preserve an unmodeled DOCX paragraph child",
    })
}

fn project_run(
    run: &litchi_docx::Run,
    relationships: &litchi_opc::rel::Relationships,
    opc: &litchi_opc::OpcPackage,
) -> Result<RunProjection> {
    let contents = run.contents()?;
    let mut images = Vec::new();
    let mut note = None;
    let mut has_visible_text = false;
    let mut unknown_count = 0usize;
    // The run's text piece by piece, kept only when the run needs it.
    let mut pieces = vec![RunPiece::Text(String::new())];
    let mut needs_pieces = false;
    let push_text = |pieces: &mut Vec<RunPiece>, text: &str| match pieces.last_mut() {
        Some(RunPiece::Text(current)) => current.push_str(text),
        _ => pieces.push(RunPiece::Text(text.to_owned())),
    };

    for content in contents {
        match content {
            litchi_docx::RunContent::Text(text) => {
                has_visible_text |= !text.is_empty();
                push_text(&mut pieces, &text);
            },
            litchi_docx::RunContent::Tab => {
                has_visible_text = true;
                push_text(&mut pieces, "\t");
            },
            litchi_docx::RunContent::CarriageReturn => {
                has_visible_text = true;
                push_text(&mut pieces, "\n");
            },
            litchi_docx::RunContent::NoBreakHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{2011}");
            },
            litchi_docx::RunContent::SoftHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{ad}");
            },
            litchi_docx::RunContent::Break(run_break) => {
                has_visible_text = true;
                if matches!(
                    run_break.break_type,
                    litchi_docx::RunBreakType::TextWrapping
                ) {
                    push_text(&mut pieces, "\n");
                } else {
                    // A page or column break ends the Markdown paragraph;
                    // the text after it starts a new one.
                    needs_pieces = true;
                    pieces.push(RunPiece::ParagraphBreak);
                }
            },
            litchi_docx::RunContent::Image(image) => {
                let bytes = image.data(opc, relationships)?;
                let format = image.format(opc, relationships)?;
                images.push(EmbeddedImage::new(
                    image.description().to_owned(),
                    (!image.name().is_empty()).then(|| image.name().to_owned()),
                    format.mime_type(),
                    &bytes,
                ));
            },
            litchi_docx::RunContent::EmbeddedObject(object) => {
                let preview = object.preview_image();
                let resolved = preview.and_then(|preview| {
                    preview
                        .data(opc, relationships)
                        .and_then(|bytes| {
                            preview
                                .format(opc, relationships)
                                .map(|format| (bytes, format))
                        })
                        .ok()
                        .map(|(bytes, format)| {
                            EmbeddedImage::new(
                                preview.description().to_owned(),
                                (!preview.name().is_empty()).then(|| preview.name().to_owned()),
                                format.mime_type(),
                                &bytes,
                            )
                        })
                });
                // An object whose preview cannot be resolved degrades to an
                // alt-text placeholder rather than failing the export.
                images.push(resolved.unwrap_or_else(|| {
                    EmbeddedImage::placeholder(
                        preview
                            .map(|preview| preview.description().to_owned())
                            .filter(|alt| !alt.is_empty())
                            .or_else(|| object.prog_id().map(str::to_owned))
                            .unwrap_or_default(),
                    )
                }));
            },
            litchi_docx::RunContent::FootnoteReference(id) => {
                set_note(&mut note, NoteKey::Footnote(id))?;
            },
            litchi_docx::RunContent::EndnoteReference(id) => {
                set_note(&mut note, NoteKey::Endnote(id))?;
            },
            litchi_docx::RunContent::Unknown(child) if child.legacy_picture()?.is_some() => {
                let picture = child
                    .legacy_picture()?
                    .ok_or_else(|| invariant("a DOCX VML picture was not read twice alike"))?;
                if picture.has_text() {
                    return Err(unrepresentable(
                        "Markdown export cannot place the text of a DOCX VML text box or WordArt",
                    ));
                }
                // A shape with no picture and no text (a line, a filled
                // rectangle) shows no content Markdown can hold.
                for image in picture.images() {
                    images.push(resolved_image(image, relationships, opc));
                }
            },
            litchi_docx::RunContent::Unknown(child) => match run_child(child.xml_bytes()) {
                RunChild::Silent => {},
                RunChild::Shown(text) => {
                    has_visible_text = true;
                    needs_pieces = true;
                    push_text(&mut pieces, &text);
                },
                RunChild::Unmodeled => {
                    unknown_count = unknown_count
                        .checked_add(1)
                        .ok_or_else(|| invariant("the DOCX run-content counter overflowed"))?;
                },
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a future DOCX run child",
                ));
            },
        }
    }

    if unknown_count > 0 {
        let one_equation = unknown_count == 1 && run.omml_equation()?.is_some();
        if !one_equation {
            return Err(unrepresentable(
                "Markdown export cannot preserve an unmodeled DOCX run child",
            ));
        }
        if needs_pieces {
            return Err(unrepresentable(
                "Markdown export cannot place a DOCX equation beside breaks or symbols in one run",
            ));
        }
    }
    if (!images.is_empty() || note.is_some()) && has_visible_text {
        return Err(unrepresentable(
            "Markdown export cannot preserve interleaved DOCX text and embedded semantics in one run",
        ));
    }
    if !images.is_empty() && note.is_some() {
        return Err(unrepresentable(
            "Markdown export cannot combine a DOCX note reference and image in one run",
        ));
    }
    if !images.is_empty() {
        Ok(RunProjection::Images(images))
    } else if let Some(note) = note {
        Ok(RunProjection::Note(note))
    } else if needs_pieces {
        pieces.retain(|piece| !matches!(piece, RunPiece::Text(text) if text.is_empty()));
        Ok(RunProjection::Pieces(pieces))
    } else {
        Ok(RunProjection::Ordinary)
    }
}

/// The image `image` shows, or its alternative-text placeholder when its
/// bytes cannot be read (a linked or missing part).
fn resolved_image(
    image: &litchi_docx::image::InlineImage,
    relationships: &litchi_opc::rel::Relationships,
    opc: &litchi_opc::OpcPackage,
) -> EmbeddedImage {
    image
        .data(opc, relationships)
        .and_then(|bytes| {
            image
                .format(opc, relationships)
                .map(|format| (bytes, format))
        })
        .map_or_else(
            |_| EmbeddedImage::placeholder(image.description().to_owned()),
            |(bytes, format)| {
                EmbeddedImage::new(
                    image.description().to_owned(),
                    (!image.name().is_empty()).then(|| image.name().to_owned()),
                    format.mime_type(),
                    &bytes,
                )
            },
        )
}

/// What a run child the typed model does not cover shows.
enum RunChild {
    /// Nothing: field characters and instructions (a field shows its cached
    /// result, which the following runs hold), deleted text, the last
    /// rendered page break, comment anchors and the page number block.
    Silent,
    /// Text: a symbol's character or a positional tab.
    Shown(String),
    /// Something Markdown cannot place.
    Unmodeled,
}

/// Classify the run child `xml` by its WordprocessingML local name.
fn run_child(xml: &[u8]) -> RunChild {
    let Some(name) = element_name(xml) else {
        return RunChild::Unmodeled;
    };
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    match local {
        b"fldChar"
        | b"instrText"
        | b"delInstrText"
        | b"delText"
        | b"lastRenderedPageBreak"
        | b"commentReference"
        | b"annotationRef"
        | b"pgNum" => RunChild::Silent,
        b"ptab" => RunChild::Shown("\t".to_owned()),
        b"sym" => symbol(xml).map_or(RunChild::Unmodeled, |character| {
            RunChild::Shown(character.to_string())
        }),
        _ => RunChild::Unmodeled,
    }
}

/// The qualified name of the element `xml` starts with.
fn element_name(xml: &[u8]) -> Option<&[u8]> {
    let start = xml.iter().position(|byte| *byte == b'<')? + 1;
    let rest = xml.get(start..)?;
    let end = rest
        .iter()
        .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'/' | b'>'))
        .unwrap_or(rest.len());
    (end > 0).then(|| &rest[..end])
}

/// The character of a `w:sym` element ([ECMA-376] 17.3.3.30): its `w:char`
/// code in its symbol font. A code in `F000`-`F0FF` is the private-use
/// form Word stores for a symbol-font character.
fn symbol(xml: &[u8]) -> Option<char> {
    let text = std::str::from_utf8(xml).ok()?;
    let at = text.find(":char=").or_else(|| text.find(" char="))?;
    let rest = &text[at..];
    let quote_at = rest.find(['"', '\''])?;
    let quote = rest[quote_at..].chars().next()?;
    let value = &rest[quote_at + 1..];
    let value = &value[..value.find(quote)?];
    char::from_u32(u32::from_str_radix(value, 16).ok()?)
}

fn set_note(slot: &mut Option<NoteKey>, key: NoteKey) -> Result<()> {
    if slot.replace(key).is_some() {
        return Err(unrepresentable(
            "Markdown export cannot preserve multiple DOCX note references in one run",
        ));
    }
    Ok(())
}

fn hyperlink_destination(
    link: &litchi_docx::Hyperlink,
    document_location: Option<&str>,
) -> Result<String> {
    if document_location.is_some() && link.anchor().is_some() {
        return Err(unrepresentable(
            "Markdown export cannot combine DOCX hyperlink anchor and document location",
        ));
    }
    let mut destination = match (link.url(), link.anchor()) {
        (Some(url), _) => url.to_owned(),
        (None, Some(anchor)) => format!("#{anchor}"),
        (None, None) if document_location.is_some() => String::new(),
        (None, None) => {
            return Err(unrepresentable(
                "Markdown export cannot resolve a DOCX hyperlink target",
            ));
        },
    };
    if link.url().is_some()
        && let Some(anchor) = link.anchor()
    {
        destination.push('#');
        destination.push_str(anchor);
    }
    if let Some(location) = document_location {
        destination.push('#');
        destination.push_str(location);
    }
    Ok(escape::link_destination(&destination).into_owned())
}

pub(super) fn requires_package_context(paragraph: &litchi_docx::Paragraph) -> Result<bool> {
    for inline in paragraph.inlines()? {
        match inline {
            litchi_docx::Inline::Run(run) => {
                let contents = run.contents()?;
                let unknowns = contents
                    .iter()
                    .filter(|content| matches!(content, litchi_docx::RunContent::Unknown(_)))
                    .count();
                if contents.iter().any(|content| {
                    matches!(
                        content,
                        litchi_docx::RunContent::Image(_)
                            | litchi_docx::RunContent::EmbeddedObject(_)
                            | litchi_docx::RunContent::FootnoteReference(_)
                            | litchi_docx::RunContent::EndnoteReference(_)
                    )
                }) || (unknowns > 0 && !(unknowns == 1 && run.omml_equation()?.is_some()))
                {
                    return Ok(true);
                }
            },
            litchi_docx::Inline::Unknown(_) | litchi_docx::Inline::Hyperlink(_) => return Ok(true),
            _ => return Ok(true),
        }
    }
    Ok(false)
}

fn validate_note_paragraph(paragraph: &litchi_docx::Paragraph) -> Result<()> {
    validate_note_inlines(paragraph.inlines()?)
}

/// Accept note content the plain paragraph writer shows completely: runs of
/// text, empty range markers, and wrappers of such content.
fn validate_note_inlines(inlines: Vec<litchi_docx::Inline>) -> Result<()> {
    for inline in inlines {
        let run = match inline {
            litchi_docx::Inline::Run(run) => run,
            litchi_docx::Inline::BookmarkStart(_) | litchi_docx::Inline::BookmarkEnd(_) => {
                continue;
            },
            litchi_docx::Inline::Unknown(child) if is_empty_marker(child.kind()) => continue,
            litchi_docx::Inline::Unknown(child)
                if !matches!(
                    child.kind(),
                    litchi_docx::InlineKind::Deletion | litchi_docx::InlineKind::MoveFrom
                ) =>
            {
                match child.children()? {
                    Some(children) => {
                        validate_note_inlines(children)?;
                        continue;
                    },
                    None => {
                        return Err(unrepresentable(
                            "Markdown export cannot preserve a non-run DOCX note child",
                        ));
                    },
                }
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a non-run DOCX note child",
                ));
            },
        };
        for content in run.contents()? {
            match content {
                litchi_docx::RunContent::Text(_)
                | litchi_docx::RunContent::Tab
                | litchi_docx::RunContent::CarriageReturn
                | litchi_docx::RunContent::NoBreakHyphen
                | litchi_docx::RunContent::SoftHyphen
                | litchi_docx::RunContent::FootnoteMark
                | litchi_docx::RunContent::EndnoteMark => {},
                litchi_docx::RunContent::Break(run_break)
                    if matches!(
                        run_break.break_type,
                        litchi_docx::RunBreakType::TextWrapping
                    ) => {},
                litchi_docx::RunContent::Unknown(child)
                    if matches!(run_child(child.xml_bytes()), RunChild::Silent) => {},
                litchi_docx::RunContent::Unknown(_) => {
                    return Err(unrepresentable(
                        "Markdown export cannot preserve an unmodeled DOCX note run child",
                    ));
                },
                _ => {
                    return Err(unrepresentable(
                        "Markdown export cannot preserve rich DOCX note content",
                    ));
                },
            }
        }
    }
    Ok(())
}
